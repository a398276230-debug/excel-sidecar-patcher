#!/usr/bin/env python3
"""
tests/test_core_and_cli.py

Unit tests covering clean-table, sidecar, patch, CLI subcommands, and Phase 1
bug fixes (batch_update/set_value fill clearing, duplicate set_style guard,
unset solid fill 00000000 handling, CSV newline normalization, UTF-8 BOM &
Windows special-char inline JSON --ops parsing, error exit codes).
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
from openpyxl.styles import Font, PatternFill  # noqa: E402
from openpyxl.styles.colors import Color  # noqa: E402

import excel_sidecar_patcher as patcher  # noqa: E402


class CleanTableAndSidecarTest(unittest.TestCase):
    def test_empty_worksheet_returns_empty_table_and_clean_sidecar(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "empty.xlsx"
            wb = Workbook()
            wb.save(path)
            wb.close()

            self.assertEqual(patcher.export_clean_table(path, format="markdown"), "")
            self.assertEqual(patcher.export_clean_table(path, format="tsv"), "")
            self.assertEqual(patcher.export_clean_table(path, format="csv"), "")

            sidecar = patcher.extract_sidecar(path)
            self.assertEqual(sidecar["merges"], [])
            self.assertEqual(sidecar["fills"], {})
            self.assertEqual(sidecar["fonts"], {})

    def test_clean_table_formats_escaping_and_csv_newlines(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "table.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.title = "数据"
            ws["A1"] = "列A|管道"
            ws["B1"] = "数值"
            ws["A2"] = "第一行\n换行\t制表"
            ws["B2"] = 42.0
            ws["A3"] = "公式回退"
            ws["B3"] = "=SUM(B2:B2)"
            wb.save(path)
            wb.close()

            md = patcher.export_clean_table(path, format="markdown")
            self.assertIn("列A\\|管道", md)
            self.assertIn("第一行<br>换行\t制表", md)
            self.assertIn("| 公式回退 | =SUM(B2:B2) |", md)

            tsv = patcher.export_clean_table(path, format="tsv")
            self.assertEqual(len(tsv.splitlines()), 3)
            self.assertIn("第一行 换行 制表\t42", tsv)

            csv_out = patcher.export_clean_table(path, format="csv")
            # Must not contain '\r\r\n' or '\r\n' before file writing
            self.assertNotIn("\r", csv_out)
            out_file = Path(tmp) / "sub" / "exported.csv"
            rc = patcher.main(["clean-table", str(path), "--format", "csv", "--out", str(out_file)])
            self.assertEqual(rc, 0)
            raw_bytes = out_file.read_bytes()
            self.assertNotIn(b"\r\r\n", raw_bytes)

    def test_clean_table_no_fill_merges(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "merge_nofill.xlsx"
            wb = Workbook()
            ws = wb.active
            ws["A1"] = "组别"
            ws["B1"] = "成员"
            ws.merge_cells("A2:A3")
            ws["A2"] = "一班"
            ws["B2"] = "甲"
            ws["B3"] = "乙"
            wb.save(path)
            wb.close()

            md = patcher.export_clean_table(path, format="markdown", fill_merges=False)
            lines = md.splitlines()
            self.assertEqual(lines[2], "| 一班 | 甲 |")
            self.assertEqual(lines[3], "|  | 乙 |")

    def test_solid_empty_fill_not_misclassified_as_black(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "solid_empty.xlsx"
            wb = Workbook()
            ws = wb.active
            ws["A1"] = "default solid without fg"
            ws["A1"].fill = PatternFill(fill_type="solid")
            ws["A2"] = "explicit black"
            ws["A2"].fill = PatternFill(
                fill_type="solid", start_color="FF000000", end_color="FF000000"
            )
            ws["A3"] = "indexed red"
            ws["A3"].fill = PatternFill(
                fill_type="solid",
                start_color=Color(indexed=2),
                end_color=Color(indexed=2),
            )
            wb.save(path)
            wb.close()

            sidecar = patcher.extract_sidecar(path)
            self.assertEqual(sidecar["fills"].get("#000000"), ["A2"])
            self.assertEqual(sidecar["fills"].get("红底"), ["A3"])

    def test_extract_all_sidecars_multi_sheet(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "multi.xlsx"
            wb = Workbook()
            s1 = wb.active
            s1.title = "S1"
            s1["A1"] = "Header"
            s1["A1"].font = Font(bold=True, italic=True, strike=True)

            s2 = wb.create_sheet("S2")
            s2["B2"] = "Warn"
            s2["B2"].fill = PatternFill(
                fill_type="solid", start_color="FFFFFF00", end_color="FFFFFF00"
            )
            wb.save(path)
            wb.close()

            all_sc = patcher.extract_all_sidecars(path)
            self.assertEqual(set(all_sc.keys()), {"S1", "S2"})
            self.assertEqual(all_sc["S1"]["fonts"]["加粗"], ["A1"])
            self.assertEqual(all_sc["S1"]["fonts"]["斜体"], ["A1"])
            self.assertEqual(all_sc["S1"]["fonts"]["删除线"], ["A1"])
            self.assertEqual(all_sc["S2"]["fills"]["黄荧光"], ["B2"])


class PatchOpsAndCliTest(unittest.TestCase):
    def test_batch_update_and_set_value_clear_fill_and_compound_styles(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "styles.xlsx"
            wb = Workbook()
            ws = wb.active
            for col in ("A", "B", "C", "D"):
                ws[f"{col}1"] = "old"
                ws[f"{col}1"].fill = PatternFill(
                    fill_type="solid", start_color="FFFFFF00", end_color="FFFFFF00"
                )
            wb.save(path)
            wb.close()

            ops = [
                # Clear fill in batch_update via dict
                {
                    "op": "batch_update",
                    "cell": "A1",
                    "value": "done_a",
                    "style": {"fill": "clear"},
                },
                # Clear fill in batch_update via shorthand string
                {
                    "op": "batch_update",
                    "cell": "B1",
                    "value": "done_b",
                    "style": "clear",
                },
                # Clear fill in set_value via None
                {
                    "op": "set_value",
                    "range": "C1",
                    "value": "done_c",
                    "style": {"fill": None, "font": "红字+加粗+删除线"},
                },
                # Combined fill + font in a single shorthand string
                {
                    "op": "batch_update",
                    "cell": "D1",
                    "value": "done_d",
                    "style": "绿底+蓝字+斜体",
                },
            ]
            patcher.apply_patch_ops(path, ops)

            sidecar = patcher.extract_sidecar(path)
            self.assertNotIn("黄荧光", sidecar["fills"])
            self.assertEqual(sidecar["fills"].get("绿底"), ["D1"])
            self.assertEqual(sidecar["fonts"].get("红字"), ["C1"])
            self.assertEqual(sidecar["fonts"].get("加粗"), ["C1"])
            self.assertEqual(sidecar["fonts"].get("删除线"), ["C1"])
            self.assertEqual(sidecar["fonts"].get("蓝字"), ["D1"])
            self.assertEqual(sidecar["fonts"].get("斜体"), ["D1"])

    def test_cli_patch_inline_special_chars_and_utf8_bom_and_ops_envelope(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "cli.xlsx"
            wb = Workbook()
            ws = wb.active
            ws["A1"] = "init"
            wb.save(src)
            wb.close()

            # 1. Inline JSON containing Windows invalid path chars (: * ? < > |)
            inline_ops = json.dumps(
                [{"op": "set_value", "cell": "A1", "value": "ratio 1:2 *ok* <tag>?|yes"}]
            )
            buf_out = io.StringIO()
            with redirect_stdout(buf_out):
                rc1 = patcher.main(["patch", str(src), "--ops", inline_ops])
            self.assertEqual(rc1, 0)

            # 2. UTF-8 BOM JSON file with {"ops": [...]} envelope and @file prefix
            ops_file = Path(tmp) / "bom_ops.json"
            envelope = {
                "ops": [
                    {"op": "set_value", "cell": "B1", "value": "from_bom"},
                    {"op": "set_style", "cell": "B1", "fill": "#D9D9D9", "font": {"bold": True, "color": "#FF0000"}},
                ]
            }
            ops_file.write_bytes(b"\xef\xbb\xbf" + json.dumps(envelope).encode("utf-8"))

            buf_out2 = io.StringIO()
            with redirect_stdout(buf_out2):
                rc2 = patcher.main(["patch", str(src), "--ops", f"@{ops_file}"])
            self.assertEqual(rc2, 0)

            wb2 = load_workbook(src)
            try:
                self.assertEqual(wb2.active["A1"].value, "ratio 1:2 *ok* <tag>?|yes")
                self.assertEqual(wb2.active["B1"].value, "from_bom")
            finally:
                wb2.close()

    def test_cli_and_api_error_handling(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "err.xlsx"
            wb = Workbook()
            wb.active.title = "OnlySheet"
            wb.save(src)
            wb.close()

            # Missing sheet raises ValueError across all 3 APIs
            with self.assertRaises(ValueError):
                patcher.extract_sidecar(src, sheet_name="Missing")
            with self.assertRaises(ValueError):
                patcher.export_clean_table(src, sheet_name="Missing")
            with self.assertRaises(ValueError):
                patcher.apply_patch_ops(
                    src, [{"op": "set_value", "sheet": "Missing", "cell": "A1", "value": 1}]
                )

            # Invalid fill style raises ValueError instead of failing silently
            with self.assertRaises(ValueError):
                patcher.apply_patch_ops(
                    src, [{"op": "set_style", "cell": "A1", "fill": "不存在的颜色"}]
                )

            # Invalid append_row values type raises ValueError
            with self.assertRaises(ValueError):
                patcher.apply_patch_ops(
                    src, [{"op": "append_row", "values": "not_a_list"}]  # type: ignore[dict-item]
                )

            # CLI returns exit code 1 with message on stderr for missing file / ops
            err_buf = io.StringIO()
            with redirect_stderr(err_buf):
                rc = patcher.main(["sidecar", str(Path(tmp) / "nonexistent.xlsx")])
            self.assertEqual(rc, 1)
            self.assertIn("Error:", err_buf.getvalue())

            err_buf2 = io.StringIO()
            with redirect_stderr(err_buf2):
                rc2 = patcher.main(["patch", str(src), "--ops", str(Path(tmp) / "no_ops.json")])
            self.assertEqual(rc2, 1)
            self.assertIn("Error:", err_buf2.getvalue())


if __name__ == "__main__":
    unittest.main()
