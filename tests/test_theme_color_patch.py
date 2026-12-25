#!/usr/bin/env python3
"""
tests/test_theme_color_patch.py

End-to-end tests for the Office Theme Color (DrawingML) resolution in
``excel_sidecar_patcher.py``.

Covered:
  1. Office default theme palette (theme index 0..11) and HLS tint algorithm.
  2. theme1.xml parsing from a real workbook + custom-theme fallback.
  3. Colour resolver for theme / rgb / indexed / auto colour objects.
  4. Fill & font classification: themed greys -> 灰底 / 灰字.
  5. Sidecar extraction of themed fills with 2-D range compression.
  6. Regression guards for pre-existing features:
       - compress_cells_to_ranges (2-D rectangle compression)
       - export_clean_table merged-cell forward fill
       - apply_patch_ops declarative JSON Patch Ops + formula preservation
  7. Full pipeline: build -> extract -> patch -> re-extract -> assert.

Run with unittest: python -m unittest discover -s tests -v
Or with pytest:    pytest -v
Or directly:       python tests/test_theme_color_patch.py
"""

from __future__ import annotations

import colorsys
from pathlib import Path
import sys
import tempfile
import unittest
import zipfile

_PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(_PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(_PROJECT_ROOT))

from openpyxl import Workbook, load_workbook  # noqa: E402
from openpyxl.styles import Font, PatternFill  # noqa: E402
from openpyxl.styles.colors import Color  # noqa: E402

import excel_sidecar_patcher as patcher  # noqa: E402


def _theme_fill(theme: int, tint: float = 0.0) -> PatternFill:
    color = Color(theme=theme, tint=tint)
    return PatternFill(fill_type="solid", start_color=color, end_color=color)


def _inject_custom_theme(src: Path, dst: Path, replacements: dict[str, str]) -> Path:
    """Rewrite xl/theme/theme1.xml inside an xlsx (zip) with colour replacements."""
    with zipfile.ZipFile(src) as zin:
        theme_xml = zin.read("xl/theme/theme1.xml").decode("utf-8")
    for old, new in replacements.items():
        assert old in theme_xml, f"theme placeholder not found: {old}"
        theme_xml = theme_xml.replace(old, new)

    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/theme/theme1.xml":
                data = theme_xml.encode("utf-8")
            zout.writestr(item, data)
    return dst


class ThemeColorPatchTest(unittest.TestCase):
    # 1. Theme palette + HLS tint algorithm
    def test_default_theme_palette_office_indices(self) -> None:
        p = patcher.load_theme_palette(None)
        self.assertEqual(p[0], "FFFFFF")
        self.assertEqual(p[1], "000000")
        self.assertEqual(p[2], "EEECE1")
        self.assertEqual(p[3], "1F497D")
        self.assertEqual(
            [p[i] for i in range(4, 10)],
            ["4F81BD", "C0504D", "9BBB59", "8064A2", "4BACC6", "F79646"],
        )

    def test_hls_tint_matches_microsoft_algorithm(self) -> None:
        self.assertEqual(patcher._apply_theme_tint("FFFFFF", -0.15), "D9D9D9")
        self.assertEqual(patcher._apply_theme_tint("FFFFFF", -0.25), "BFBFBF")
        self.assertEqual(patcher._apply_theme_tint("FFFFFF", -0.50), "808080")
        self.assertEqual(patcher._apply_theme_tint("000000", 0.50), "808080")
        self.assertEqual(patcher._apply_theme_tint("000000", 0.15), "262626")
        self.assertEqual(patcher._apply_theme_tint("4F81BD", 0.40), "95B3D7")
        self.assertEqual(patcher._apply_theme_tint("123456", 0.0), "123456")
        self.assertEqual(patcher._apply_theme_tint("123456", None), "123456")
        self.assertIsNone(patcher._apply_theme_tint(None, 0.5))
        self.assertEqual(patcher._apply_theme_tint("ZZZZZZ", 0.5), "ZZZZZZ")

    def test_hls_tint_formula_directly(self) -> None:
        base = "4F81BD"
        tint = 0.40
        r = int(base[0:2], 16) / 255.0
        g = int(base[2:4], 16) / 255.0
        b = int(base[4:6], 16) / 255.0
        h, l, s = colorsys.rgb_to_hls(r, g, b)
        l = l * (1.0 - tint) + tint
        r2, g2, b2 = colorsys.hls_to_rgb(h, l, s)
        expected = "{:02X}{:02X}{:02X}".format(
            round(r2 * 255), round(g2 * 255), round(b2 * 255)
        )
        self.assertEqual(expected, "95B3D7")
        self.assertEqual(patcher._apply_theme_tint(base, tint), expected)

    # 2. theme1.xml parsing + workbook fallback
    def test_parse_theme_xml_remaps_clrscheme_order(self) -> None:
        xml = (
            '<?xml version="1.0"?>'
            '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<a:themeElements><a:clrScheme name="Office">'
            '<a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1>'
            '<a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>'
            '<a:dk2><a:srgbClr val="1F497D"/></a:dk2>'
            '<a:lt2><a:srgbClr val="EEECE1"/></a:lt2>'
            '<a:accent1><a:srgbClr val="4F81BD"/></a:accent1>'
            '<a:hlink><a:srgbClr val="0000FF"/></a:hlink>'
            '</a:clrScheme></a:themeElements></a:theme>'
        ).encode("utf-8")
        palette = patcher._parse_theme_xml(xml)
        self.assertEqual(palette[0], "FFFFFF")
        self.assertEqual(palette[1], "000000")
        self.assertEqual(palette[2], "EEECE1")
        self.assertEqual(palette[3], "1F497D")
        self.assertEqual(palette[4], "4F81BD")
        self.assertEqual(palette[10], "0000FF")

    def test_load_theme_palette_reads_embedded_theme_and_falls_back(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "theme.xlsx"
            wb = Workbook()
            wb.active["A1"] = "x"
            wb.save(path)

            wb2 = load_workbook(path)
            try:
                self.assertTrue(wb2.loaded_theme)
                palette = patcher.load_theme_palette(wb2)
                self.assertEqual(palette[0], "FFFFFF")
                self.assertEqual(palette[4], "4F81BD")
            finally:
                wb2.close()

        self.assertEqual(patcher.load_theme_palette(None)[3], "1F497D")
        self.assertEqual(patcher.load_theme_palette(object())[9], "F79646")

    # 3. Colour resolver
    def test_resolve_color_hex_all_types(self) -> None:
        palette = patcher.load_theme_palette(None)
        self.assertEqual(patcher._resolve_color_hex(Color(rgb="FF123456"), palette), "123456")
        self.assertEqual(patcher._resolve_color_hex("FF00FF00", palette), "00FF00")
        self.assertEqual(patcher._resolve_color_hex(Color(theme=0, tint=-0.15), palette), "D9D9D9")
        self.assertEqual(patcher._resolve_color_hex(Color(theme=4), palette), "4F81BD")
        self.assertIsNone(patcher._resolve_color_hex(Color(auto=True), palette))
        self.assertIsNone(patcher._resolve_color_hex(None, palette))
        self.assertIsNone(patcher._resolve_color_hex(Color(theme=99), palette))

    def test_resolve_color_hex_honours_custom_palette(self) -> None:
        custom = {0: "7F7F7F"}
        self.assertEqual(patcher._resolve_color_hex(Color(theme=0), custom), "7F7F7F")

    # 4. Classification
    def test_classifier_themed_greys_become_grey_fill(self) -> None:
        palette = patcher.load_theme_palette(None)
        cases = [
            (0, -0.15, "D9D9D9"),
            (0, -0.25, "BFBFBF"),
            (0, -0.50, "808080"),
            (1, 0.50, "808080"),
            (1, 0.25, "404040"),
        ]
        for theme, tint, expected_hex in cases:
            hexv = patcher._resolve_color_hex(Color(theme=theme, tint=tint), palette)
            self.assertEqual(hexv, expected_hex)
            self.assertEqual(patcher.classify_fill_color(hexv), "灰底")

    def test_classifier_themed_font_grey_becomes_grey_font(self) -> None:
        palette = patcher.load_theme_palette(None)
        hexv = patcher._resolve_color_hex(Color(theme=1, tint=0.5), palette)
        self.assertEqual(hexv, "808080")
        self.assertEqual(patcher.classify_font_color(hexv), "灰字")

    def test_classifier_non_grey_theme_colors_unchanged(self) -> None:
        palette = patcher.load_theme_palette(None)
        self.assertEqual(
            patcher.classify_fill_color(patcher._resolve_color_hex(Color(theme=4), palette)),
            "蓝底",
        )
        self.assertEqual(
            patcher.classify_fill_color(patcher._resolve_color_hex(Color(rgb="FFFFFF00"), palette)),
            "黄荧光",
        )
        self.assertIsNone(
            patcher.classify_fill_color(patcher._resolve_color_hex(Color(theme=0), palette))
        )

    # 5. Sidecar extraction of themed cells (integration)
    def test_extract_sidecar_detects_themed_grey_block(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "themed.xlsx"
            wb = Workbook()
            ws = wb.active

            for r in (1, 2, 3):
                for c in ("A", "B"):
                    ws[f"{c}{r}"] = f"{c}{r}"
                    ws[f"{c}{r}"].fill = _theme_fill(0, -0.15)

            ws["D1"] = "accent"
            ws["D1"].fill = _theme_fill(4)
            ws["D2"] = "white-tint-50"
            ws["D2"].fill = _theme_fill(0, -0.50)
            ws["E1"] = "grey text"
            ws["E1"].font = Font(color=Color(theme=1, tint=0.5))
            ws["E2"] = "plain"

            wb.save(path)
            wb.close()

            sidecar = patcher.extract_sidecar(path)
            fills = sidecar["fills"]
            self.assertIn("灰底", fills)
            self.assertIn("A1:B3", fills["灰底"])
            self.assertIn("D2", fills["灰底"])
            self.assertEqual(fills.get("蓝底"), ["D1"])
            self.assertEqual(sidecar["fonts"].get("灰字"), ["E1"])

    def test_extract_sidecar_uses_workbook_custom_theme(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "src.xlsx"
            dst = Path(tmp) / "custom.xlsx"

            wb = Workbook()
            ws = wb.active
            ws["A1"] = "custom accent5 grey"
            ws["A1"].fill = _theme_fill(8)
            wb.save(src)
            wb.close()

            _inject_custom_theme(src, dst, {'val="4BACC6"': 'val="7F7F7F"'})

            loaded = load_workbook(dst)
            try:
                palette = patcher.load_theme_palette(loaded)
            finally:
                loaded.close()
            self.assertEqual(palette[8], "7F7F7F")

            sidecar = patcher.extract_sidecar(dst)
            self.assertEqual(sidecar["fills"].get("灰底"), ["A1"])

    # 6. Regression guards for pre-existing features
    def test_regression_2d_range_compression(self) -> None:
        self.assertEqual(
            patcher.compress_cells_to_ranges(["B3", "B4", "B5", "C3", "C4", "C5"]),
            ["B3:C5"],
        )
        self.assertEqual(patcher.compress_cells_to_ranges(["E10"]), ["E10"])
        self.assertEqual(
            patcher.compress_cells_to_ranges(["B3", "B4", "B5", "C3", "C4", "C5", "E10"]),
            ["B3:C5", "E10"],
        )
        self.assertEqual(
            patcher.compress_cells_to_ranges(["A1", "B1", "A2", "B2", "D1"]),
            ["A1:B2", "D1"],
        )
        self.assertEqual(patcher.compress_cells_to_ranges([]), [])

    def test_regression_clean_table_forward_fills_merges(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "merged.xlsx"
            wb = Workbook()
            ws = wb.active
            ws["A1"] = "项目"
            ws["B1"] = "负责人"
            ws.merge_cells("A2:A3")
            ws["A2"] = "东南片区"
            ws["B2"] = "张三"
            ws["B3"] = "李四"
            wb.save(path)
            wb.close()

            md = patcher.export_clean_table(path, format="markdown", fill_merges=True)
            lines = md.splitlines()
            self.assertEqual(lines[0], "| 项目 | 负责人 |")
            self.assertEqual(lines[3], "| 东南片区 | 李四 |")

    def test_regression_apply_patch_ops_and_formula_preservation(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "patch_src.xlsx"
            wb = Workbook()
            ws = wb.active
            ws["A1"] = "名称"
            ws["B1"] = "数量"
            ws["A2"] = "甲"
            ws["B2"] = 10
            ws["A3"] = "乙"
            ws["B3"] = 20
            ws["B4"] = "=SUM(B2:B3)"
            wb.save(src)
            wb.close()

            ops = [
                {"op": "set_value", "cell": "A4", "value": "合计"},
                {"op": "set_style", "cell": "D1", "fill": "灰底", "font": "灰字"},
                {
                    "op": "batch_update",
                    "cell": "E2:E3",
                    "value": "待核查",
                    "style": {"fill": "灰底", "font": "加粗"},
                },
                {"op": "append_row", "values": ["丙", 30]},
                {"op": "merge_cells", "range": "A6:A7"},
            ]
            result = patcher.apply_patch_ops(src, ops, output_path=Path(tmp) / "out.xlsx")
            self.assertTrue(result["success"])
            self.assertEqual(result["applied_count"], 5)

            wb2 = load_workbook(result["output_path"], data_only=False)
            try:
                ws2 = wb2.active
                self.assertEqual(ws2["B4"].value, "=SUM(B2:B3)")
                self.assertEqual(ws2["A4"].value, "合计")
                self.assertEqual(ws2["E2"].value, "待核查")
                self.assertEqual(ws2["A5"].value, "丙")
                self.assertIn("A6:A7", [str(r) for r in ws2.merged_cells.ranges])
            finally:
                wb2.close()

            sidecar = patcher.extract_sidecar(result["output_path"])
            self.assertIn("D1", sidecar["fills"].get("灰底", []))
            self.assertIn("E2:E3", sidecar["fills"].get("灰底", []))

    # 7. Full pipeline: build -> extract -> patch -> re-extract
    def test_full_pipeline_theme_grey_roundtrip(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / "pipeline.xlsx"

            wb = Workbook()
            ws = wb.active
            ws["A1"] = "片区"
            ws["B1"] = "金额"
            ws["A1"].fill = _theme_fill(1)
            ws["A2"] = "东南"
            ws["B2"] = 100
            ws["A2"].fill = _theme_fill(0, -0.15)
            ws["A3"] = "西北"
            ws["B3"] = 200
            ws["A3"].fill = _theme_fill(0, -0.15)
            ws["B4"] = "=SUM(B2:B3)"
            wb.save(src)
            wb.close()

            before = patcher.extract_sidecar(src)
            self.assertIn("A2:A3", before["fills"].get("灰底", []))

            ops = [
                {"op": "set_style", "cell": "A4", "fill": "灰底"},
                {"op": "set_value", "cell": "A4", "value": "合计"},
            ]
            out = Path(tmp) / "pipeline_out.xlsx"
            patcher.apply_patch_ops(src, ops, output_path=out)

            after = patcher.extract_sidecar(out)
            self.assertIn("A2:A4", after["fills"].get("灰底", []))

            wb2 = load_workbook(out, data_only=False)
            try:
                self.assertEqual(wb2.active["B4"].value, "=SUM(B2:B3)")
            finally:
                wb2.close()


if __name__ == "__main__":
    unittest.main()
