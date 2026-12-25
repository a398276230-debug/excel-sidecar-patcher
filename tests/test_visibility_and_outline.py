#!/usr/bin/env python3
"""
tests/test_visibility_and_outline.py

Real .xlsx integration & unit tests for Phase 2 Excel visibility, hidden rows/columns,
outline grouping (`outlineLevel` / `collapsed`), `ColumnDimension` `min..max` spans,
`outlinePr` (`summaryBelow` / `summaryRight`), `auto_filter`, zero-noise normal sheets,
and lossless `apply_patch_ops` preservation.
"""

from __future__ import annotations

from contextlib import redirect_stderr, redirect_stdout
import io
import json
from pathlib import Path
import sys
import tempfile
import unittest

_PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(_PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(_PROJECT_ROOT))

from openpyxl import Workbook, load_workbook  # noqa: E402
from openpyxl.worksheet.dimensions import ColumnDimension  # noqa: E402
from openpyxl.worksheet.filters import CustomFilter, CustomFilters, FilterColumn  # noqa: E402
from openpyxl.worksheet.properties import Outline  # noqa: E402

import excel_sidecar_patcher as patcher  # noqa: E402


class VisibilityAndOutlineTest(unittest.TestCase):
    def test_zero_noise_on_completely_normal_sheet(self) -> None:
        """Normal sheets without hidden/grouped/filtered state must emit zero extra tokens."""
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "normal.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.title = "Normal"
            ws["A1"] = "姓名"
            ws["B1"] = "得分"
            ws["A2"] = "张三"
            ws["B2"] = 95
            wb.save(path)
            wb.close()

            sc = patcher.extract_sidecar(path)
            self.assertNotIn("visibility", sc)
            self.assertEqual(
                set(sc.keys()),
                {"sheet", "dimensions", "merges", "fills", "fonts"},
            )

            md = patcher.export_clean_table(path)
            self.assertNotIn("[visibility]", md)
            self.assertEqual(
                md.splitlines(),
                [
                    "| 姓名 | 得分 |",
                    "| --- | --- |",
                    "| 张三 | 95 |",
                ],
            )
            # Alias `clean_table` behaves identically
            self.assertEqual(patcher.clean_table(path), md)

    def test_hidden_and_very_hidden_worksheets(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "sheets_vis.xlsx"
            wb = Workbook()
            s_vis = wb.active
            s_vis.title = "VisibleMain"
            s_vis["A1"] = "公开数据"

            s_hid = wb.create_sheet("DraftHidden")
            s_hid.sheet_state = "hidden"
            s_hid["A1"] = "隐藏草稿"
            s_hid["A2"] = "不用处理"

            s_vhid = wb.create_sheet("SystemVeryHidden")
            s_vhid.sheet_state = "veryHidden"
            s_vhid["A1"] = "底层参数"

            wb.save(path)
            wb.close()

            all_sc = patcher.extract_all_sidecars(path)
            self.assertNotIn("visibility", all_sc["VisibleMain"])
            self.assertEqual(all_sc["DraftHidden"]["visibility"], {"sheet_state": "hidden"})
            self.assertEqual(all_sc["SystemVeryHidden"]["visibility"], {"sheet_state": "veryHidden"})

            # CLI `sidecar --all-sheets`
            out_buf = io.StringIO()
            with redirect_stdout(out_buf):
                rc = patcher.main(["sidecar", str(path), "--all-sheets"])
            self.assertEqual(rc, 0)
            cli_all = json.loads(out_buf.getvalue())
            self.assertEqual(cli_all["SystemVeryHidden"]["visibility"]["sheet_state"], "veryHidden")

            # clean-table default (`auto`) warns about hidden/veryHidden sheet_state
            md_hid = patcher.export_clean_table(path, sheet_name="DraftHidden")
            self.assertTrue(md_hid.startswith("# [visibility] sheet_state=hidden | range=A1:A2\n"))
            self.assertIn("| 隐藏草稿 |", md_hid)

            md_vhid = patcher.export_clean_table(path, sheet_name="SystemVeryHidden")
            self.assertTrue(md_vhid.startswith("# [visibility] sheet_state=veryHidden | range=A1:A1\n"))

            # clean-table `skip` (`--skip-hidden`) skips hidden & veryHidden sheets completely
            self.assertEqual(
                patcher.export_clean_table(path, sheet_name="DraftHidden", visibility_mode="skip"),
                "",
            )
            self.assertEqual(
                patcher.clean_table(path, sheet_name="SystemVeryHidden", skip_hidden=True),
                "",
            )

    def test_single_and_contiguous_hidden_rows(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "hidden_rows.xlsx"
            wb = Workbook()
            ws = wb.active
            for r in range(1, 11):
                ws.cell(row=r, column=1, value=f"Item-{r}")
            for r in (2, 3, 4, 5, 9):
                ws.row_dimensions[r].hidden = True
            wb.save(path)
            wb.close()

            sc = patcher.extract_sidecar(path)
            self.assertEqual(sc["visibility"], {"hidden_rows": ["2-5", "9"]})

            filtered = patcher.export_clean_table(path, visibility_mode="skip")
            for hidden_r in (2, 3, 4, 5, 9):
                self.assertNotIn(f"Item-{hidden_r}", filtered)
            for visible_r in (1, 6, 7, 8, 10):
                self.assertIn(f"Item-{visible_r}", filtered)

    def test_single_and_min_max_span_hidden_columns(self) -> None:
        """
        Verify openpyxl's `<col min="3" max="5" hidden="1"/>` trap where 'D' and 'E'
        are NOT dictionary keys in `ws.column_dimensions`.
        """
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "hidden_cols.xlsx"
            wb = Workbook()
            ws = wb.active
            headers = ["A_ID", "B_HideSingle", "C_Span1", "D_Span2", "E_Span3", "F_Keep", "G_Tail"]
            for idx, h in enumerate(headers, start=1):
                ws.cell(row=1, column=idx, value=h)
                ws.cell(row=2, column=idx, value=f"v{idx}")

            # Single column B hidden
            ws.column_dimensions["B"].hidden = True
            # Explicit min..max span C..E (3..5) stored ONLY under key 'C'
            ws.column_dimensions["C"] = ColumnDimension(
                ws, index="C", min=3, max=5, hidden=True, outline_level=1, collapsed=True
            )
            # Tail span H..XFD (8..16384) hidden
            ws.column_dimensions.group("H", "XFD", outline_level=0, hidden=True)

            wb.save(path)
            wb.close()

            # Confirm openpyxl really omitted 'D' and 'E' from column_dimensions keys on reload
            wb_check = load_workbook(path)
            try:
                self.assertNotIn("D", wb_check.active.column_dimensions)
                self.assertNotIn("E", wb_check.active.column_dimensions)
            finally:
                wb_check.close()

            sc = patcher.extract_sidecar(path)
            vis = sc["visibility"]
            # B (2) + C..E (3..5) merge into B-E! Plus H-XFD!
            self.assertEqual(vis["hidden_cols"], ["B-E", "H-XFD"])
            self.assertEqual(vis["col_outline_levels"], {"1": ["C-E"]})
            self.assertEqual(vis["collapsed_cols"], ["C-E"])

            # `--skip-hidden` must exclude B, C, D, AND E (even though D & E had no dict key!)
            skipped_tsv = patcher.export_clean_table(path, format="tsv", visibility_mode="skip")
            self.assertEqual(
                skipped_tsv.splitlines(),
                [
                    "A_ID\tF_Keep\tG_Tail",
                    "v1\tv6\tv7",
                ],
            )

    def test_row_col_outline_levels_collapsed_and_outline_pr(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "outline.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.title = "Budget"
            for r in range(1, 7):
                for c in range(1, 6):
                    ws.cell(row=r, column=c, value=f"R{r}C{c}")

            # Non-default outlinePr: summary above & summary left
            ws.sheet_properties.outlinePr = Outline(summaryBelow=False, summaryRight=False)

            # Row 1 is collapsed summary above rows 2..4 (L1), with row 3 nested (L2)
            ws.row_dimensions[1].collapsed = True
            ws.row_dimensions[2].outlineLevel = 1
            ws.row_dimensions[2].hidden = True
            ws.row_dimensions[3].outlineLevel = 2
            ws.row_dimensions[3].hidden = True
            ws.row_dimensions[4].outlineLevel = 1
            ws.row_dimensions[4].hidden = True

            # Col B is collapsed summary left of C..D (L1)
            ws.column_dimensions["B"].collapsed = True
            ws.column_dimensions.group("C", "D", outline_level=1, hidden=True)

            wb.save(path)
            wb.close()

            sc = patcher.extract_sidecar(path)
            vis = sc["visibility"]
            self.assertEqual(vis["hidden_rows"], ["2-4"])
            self.assertEqual(vis["hidden_cols"], ["C-D"])
            self.assertEqual(vis["row_outline_levels"], {"1": ["2", "4"], "2": ["3"]})
            self.assertEqual(vis["col_outline_levels"], {"1": ["C-D"]})
            self.assertEqual(vis["collapsed_rows"], ["1"])
            self.assertEqual(vis["collapsed_cols"], ["B"])
            self.assertEqual(
                vis["outlinePr"],
                {"summaryBelow": False, "summaryRight": False},
            )

    def test_auto_filter_with_offset_range_and_hidden_filtered_rows(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "autofilter.xlsx"
            wb = Workbook()
            ws = wb.active
            # Table starts at column B (col 2) to verify relative colId -> Excel column mapping
            ws["B1"] = "Region"
            ws["C1"] = "Sales"
            ws["B2"] = "East"
            ws["C2"] = 50
            ws["B3"] = "West"
            ws["C3"] = 5
            ws["B4"] = "East"
            ws["C4"] = 80

            ws.auto_filter.ref = "B1:C4"
            # colId=0 -> B, colId=1 -> C
            ws.auto_filter.add_filter_column(0, ["East"])
            ws.auto_filter.filterColumn.append(
                FilterColumn(
                    colId=1,
                    customFilters=CustomFilters(
                        customFilter=[CustomFilter(operator="greaterThan", val="10")]
                    ),
                )
            )
            # Excel marks filtered-out rows as hidden="1" when saved
            ws.row_dimensions[3].hidden = True

            wb.save(path)
            wb.close()

            sc = patcher.extract_sidecar(path)
            vis = sc["visibility"]
            self.assertEqual(vis["hidden_rows"], ["3"])
            self.assertEqual(
                vis["auto_filter"],
                {"ref": "B1:C4", "filtered_cols": ["B", "C"]},
            )

    def test_mixed_clean_table_modes_and_merged_anchor_preservation(self) -> None:
        """
        Mixed scenario testing `auto` (default), `skip` (`--skip-hidden`),
        `mark` (`--show-hidden-state`), and `raw` (`--include-hidden`), including a
        merged cell `A2:A3` whose anchor row 2 is hidden while row 3 remains visible.
        """
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "mixed.xlsx"
            wb = Workbook()
            ws = wb.active
            ws["A1"] = "片区"
            ws["B1"] = "子项"
            ws["C1"] = "内部底稿"
            ws["D1"] = "金额"

            ws.merge_cells("A2:A3")
            ws["A2"] = "华东区"
            ws["B2"] = "历史旧项"
            ws["C2"] = "废弃"
            ws["D2"] = 10
            ws["B3"] = "当前有效项"
            ws["C3"] = "内部注记"
            ws["D3"] = 90

            ws["A4"] = "小计"
            ws["B4"] = ""
            ws["C4"] = ""
            ws["D4"] = "=SUM(D2:D3)"

            # Hide row 2 (grouped L1) & mark row 4 collapsed; hide col C..C
            ws.row_dimensions[2].hidden = True
            ws.row_dimensions[2].outlineLevel = 1
            ws.row_dimensions[4].collapsed = True
            ws.column_dimensions["C"].hidden = True

            wb.save(path)
            wb.close()

            # 1. Default (`auto`): has 1-line `# [visibility]` banner + full table
            out_auto = patcher.export_clean_table(path)
            auto_lines = out_auto.splitlines()
            self.assertTrue(auto_lines[0].startswith("# [visibility] "))
            self.assertIn("hidden_rows=2", auto_lines[0])
            self.assertIn("hidden_cols=C", auto_lines[0])
            self.assertIn("row_outline=L1:2", auto_lines[0])
            self.assertIn("collapsed_rows=4", auto_lines[0])
            self.assertEqual(len(auto_lines), 1 + 5)  # 1 banner + header + sep + 3 data rows

            # 2. `skip` (`--skip-hidden`): hides row 2 and col C, AND preserves merged '华东区' on row 3!
            buf_skip = io.StringIO()
            with redirect_stdout(buf_skip):
                rc_skip = patcher.main(["clean-table", str(path), "--skip-hidden"])
            self.assertEqual(rc_skip, 0)
            skip_lines = buf_skip.getvalue().strip().splitlines()
            self.assertEqual(
                skip_lines,
                [
                    "| 片区 | 子项 | 金额 |",
                    "| --- | --- | --- |",
                    "| 华东区 | 当前有效项 | 90 |",
                    "| 小计 |  | =SUM(D2:D3) |",
                ],
            )

            # 3. `mark` (`--show-hidden-state`): inline coordinate & state tags on rows and cols
            buf_mark = io.StringIO()
            with redirect_stdout(buf_mark):
                rc_mark = patcher.main(["clean-table", str(path), "--show-hidden-state"])
            self.assertEqual(rc_mark, 0)
            mark_text = buf_mark.getvalue().strip()
            self.assertIn("| _row | A | B | C [hidden] | D |", mark_text)
            self.assertIn("| R2 [hidden,L1] | 华东区 | 历史旧项 | 废弃 | 10 |", mark_text)
            self.assertIn("| R4 [collapsed] | 小计 |  |  | =SUM(D2:D3) |", mark_text)

            # 4. `raw` (`--include-hidden`): zero banner, zero filtering, zero `_row` column
            buf_raw = io.StringIO()
            with redirect_stdout(buf_raw):
                rc_raw = patcher.main(["clean-table", str(path), "--include-hidden"])
            self.assertEqual(rc_raw, 0)
            raw_text = buf_raw.getvalue().strip()
            self.assertNotIn("[visibility]", raw_text)
            self.assertNotIn("_row", raw_text)
            self.assertIn("内部底稿", raw_text)
            self.assertIn("历史旧项", raw_text)

            # 5. Conflicting CLI flags return exit code 1
            err_buf = io.StringIO()
            with redirect_stderr(err_buf):
                rc_conflict = patcher.main(
                    ["clean-table", str(path), "--skip-hidden", "--include-hidden"]
                )
            self.assertEqual(rc_conflict, 1)
            self.assertIn("Conflicting visibility flags", err_buf.getvalue())

    def test_patch_preserves_hidden_and_outline_attributes(self) -> None:
        """
        Regression test: `apply_patch_ops` must not corrupt hidden/veryHidden sheets,
        hidden rows, `min..max` hidden column spans, outline levels, collapsed flags,
        or `outlinePr` on either untouched or patched worksheets.
        """
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "before_patch.xlsx"
            dst = Path(tmp) / "after_patch.xlsx"

            wb = Workbook()
            ws1 = wb.active
            ws1.title = "ActiveSheet"
            for r in range(1, 6):
                for c in range(1, 6):
                    ws1.cell(row=r, column=c, value=r * 10 + c)
            ws1.row_dimensions[2].hidden = True
            ws1.row_dimensions[2].outlineLevel = 1
            ws1.row_dimensions[3].collapsed = True
            ws1.column_dimensions.group("C", "D", outline_level=1, hidden=True)
            ws1.sheet_properties.outlinePr = Outline(summaryBelow=False, summaryRight=True)

            ws2 = wb.create_sheet("UntouchedHidden")
            ws2.sheet_state = "hidden"
            ws2["A1"] = "keep_me"
            ws2.row_dimensions[5].hidden = True
            ws2.column_dimensions.group("B", "E", outline_level=2, hidden=True)

            ws3 = wb.create_sheet("UntouchedVeryHidden")
            ws3.sheet_state = "veryHidden"
            ws3["A1"] = "=1+1"

            wb.save(src)
            wb.close()

            before_all = patcher.extract_all_sidecars(src)

            patcher.apply_patch_ops(
                src,
                ops=[
                    {"op": "set_value", "sheet": "ActiveSheet", "cell": "A1", "value": "Updated"},
                    {"op": "set_style", "sheet": "ActiveSheet", "cell": "E5", "fill": "黄荧光"},
                ],
                output_path=dst,
            )

            after_all = patcher.extract_all_sidecars(dst)
            self.assertEqual(
                after_all["ActiveSheet"]["visibility"],
                before_all["ActiveSheet"]["visibility"],
            )
            self.assertEqual(after_all["UntouchedHidden"], before_all["UntouchedHidden"])
            self.assertEqual(after_all["UntouchedVeryHidden"], before_all["UntouchedVeryHidden"])


if __name__ == "__main__":
    unittest.main()
