"""
excel_sidecar_patcher.py - Production-ready Excel sidecar style/visibility extraction and declarative JSON Patch Ops engine.

Core Capabilities:
1. Style & Visibility Sidecar Extraction (extract_sidecar / extract_all_sidecars):
   - Scans cell fills, fonts, merges, dimensions, and folding/hidden states.
   - Built-in 2D contiguous rectangle range compression algorithm (e.g. ['B3','B4','B5','C3','C4','C5'] -> 'B3:C5')
     plus 1D row/column interval compression (e.g. hidden_rows=['2-5', '9'], hidden_cols=['C-E']).
   - Reads worksheet visibility (`sheet_state`: visible / hidden / veryHidden), row/column `hidden`,
     `outlineLevel`, `collapsed`, `sheet_properties.outlinePr` (`summaryBelow`, `summaryRight`),
     and `auto_filter` metadata (correctly expanding `ColumnDimension.min..max` spans).
   - Zero-noise guarantee: `visibility` is omitted when a sheet has no hidden/grouped/filtered state.
   - HLS-based semantic color recognition + full Office Theme Color (`theme1.xml` + HLS tint) resolution.

2. Clean Table Export (export_clean_table / clean_table):
   - Clean Markdown / TSV / CSV table output without inline style pollution.
   - Handles merged cells gracefully with forward-fill or raw top-left mode.
   - Supports visibility modes (`auto`, `skip`, `mark`, `raw`) via `--visibility-mode`,
     `--skip-hidden`, `--show-hidden-state`, and `--include-hidden`.

3. Standard Declarative JSON Patch Ops Applier (apply_patch_ops):
   - Supports atomic operations: set_value, set_style, batch_update, append_row, merge_cells.
   - Non-destructive execution: data_only=False preservation of formulas, hidden states, and outlines.
"""

from __future__ import annotations

import argparse
import colorsys
from copy import copy
import csv
import io
import json
from pathlib import Path
import re
import sys
from typing import Any, Iterable, Optional, Sequence, Union
from xml.etree import ElementTree as ET

import openpyxl
from openpyxl.cell import Cell
from openpyxl.styles import Font, PatternFill
from openpyxl.styles.colors import COLOR_INDEX, Color
from openpyxl.utils import (
    column_index_from_string,
    coordinate_to_tuple,
    get_column_letter,
    range_boundaries,
)
from openpyxl.worksheet.worksheet import Worksheet


# ---------------------------------------------------------------------------
# Color and Style Recognition Rules
# ---------------------------------------------------------------------------

# Rule format: (name, hue_ranges (min_deg, max_deg), min_saturation, max_lightness)
_FILL_HUE_RULES: tuple[tuple[str, tuple[tuple[float, float], ...], float, float], ...] = (
    ("黄荧光", ((35.0, 70.0),), 0.25, 1.0),
    ("绿底", ((70.0, 175.0),), 0.15, 1.0),
    ("红底", ((320.0, 360.0), (0.0, 20.0)), 0.20, 1.0),
    ("蓝底", ((175.0, 260.0),), 0.15, 1.0),
    ("橙底", ((20.0, 35.0),), 0.25, 1.0),
)

_FONT_HUE_RULES: tuple[tuple[str, tuple[tuple[float, float], ...], float, float], ...] = (
    ("红字", ((320.0, 360.0), (0.0, 20.0)), 0.25, 0.85),
    ("绿字", ((70.0, 175.0),), 0.25, 0.85),
    ("蓝字", ((175.0, 260.0),), 0.25, 0.85),
    ("黄字", ((35.0, 70.0),), 0.30, 0.85),
)

# Standard preset hex mapping for applying styles (ARGB 8-digit)
STYLE_PRESET_FILLS: dict[str, str] = {
    "黄荧光": "FFFFFF00",
    "黄底": "FFFFFF00",
    "黄色": "FFFFFF00",
    "红底": "FFFFC7CE",
    "红色": "FFFF0000",
    "绿底": "FFC6EFCE",
    "绿色": "FF00B050",
    "蓝底": "FFBDD7EE",
    "蓝色": "FF4472C4",
    "橙底": "FFF8CBAD",
    "橙色": "FFED7D31",
    "灰底": "FFF2F2F2",
    "灰色": "FFD9D9D9",
}

STYLE_PRESET_FONTS: dict[str, str] = {
    "红字": "FFFF0000",
    "红色": "FFFF0000",
    "绿字": "FF00B050",
    "绿色": "FF00B050",
    "蓝字": "FF002060",
    "蓝色": "FF0000FF",
    "黄字": "FFFFC000",
    "黄色": "FFFFC000",
    "黑字": "FF000000",
    "黑色": "FF000000",
    "白字": "FFFFFFFF",
    "白色": "FFFFFFFF",
    "灰字": "FF808080",
}

_CLEAR_TOKENS: frozenset[str] = frozenset({"none", "clear"})
_FONT_FLAG_TOKENS: frozenset[str] = frozenset({"加粗", "斜体", "删除线"})
VALID_VISIBILITY_MODES: tuple[str, ...] = ("auto", "skip", "mark", "raw")


def _clean_hex(value: Any) -> Optional[str]:
    """Extract a 6-digit uppercase RGB hex string from openpyxl color or string."""
    if value is None:
        return None
    if isinstance(value, str):
        v = value.strip().upper()
        if v.startswith("#"):
            v = v[1:]
        if len(v) == 8:
            v = v[2:]
        if len(v) == 6 and all(c in "0123456789ABCDEF" for c in v):
            return v
        return None

    color_type = getattr(value, "type", None)
    if color_type == "rgb":
        rgb = getattr(value, "rgb", None)
        if isinstance(rgb, str) and rgb.strip().upper() == "00000000":
            return None
        return _clean_hex(rgb)
    if color_type == "indexed":
        idx = getattr(value, "indexed", None)
        if isinstance(idx, int) and 0 <= idx < len(COLOR_INDEX):
            return _clean_hex(COLOR_INDEX[idx])
        return None
    if hasattr(value, "rgb"):
        rgb = getattr(value, "rgb", None)
        if isinstance(rgb, str) and rgb.strip().upper() == "00000000":
            return None
        return _clean_hex(rgb)
    return None


def _match_hue_marker(
    rgb_hex: Optional[str],
    rules: tuple[tuple[str, tuple[tuple[float, float], ...], float, float], ...],
) -> Optional[str]:
    """Classify RGB hex string into a human-readable marker via HLS color space."""
    if not rgb_hex:
        return None
    try:
        r = int(rgb_hex[0:2], 16) / 255.0
        g = int(rgb_hex[2:4], 16) / 255.0
        b = int(rgb_hex[4:6], 16) / 255.0
    except (ValueError, IndexError):
        return None

    h, l, s = colorsys.rgb_to_hls(r, g, b)
    hue = h * 360.0

    for name, hue_ranges, min_s, max_l in rules:
        if s >= min_s and l <= max_l:
            for low, high in hue_ranges:
                if low <= hue <= high:
                    return name
    return None


def classify_fill_color(rgb_hex: Optional[str]) -> Optional[str]:
    """Return friendly name for a fill color or '#RRGGBB' if custom, None if transparent/white."""
    if not rgb_hex:
        return None
    r = int(rgb_hex[0:2], 16) / 255.0
    g = int(rgb_hex[2:4], 16) / 255.0
    b = int(rgb_hex[4:6], 16) / 255.0
    _, l, s = colorsys.rgb_to_hls(r, g, b)

    # Near white / transparent default background
    if l >= 0.98 and s <= 0.05:
        return None

    # Grey fill, including themed greys produced from white/black + tint
    # (e.g. lt1 #FFFFFF @ tint -0.15 -> #D9D9D9, dk1 #000000 @ tint 0.5 -> #808080).
    if s < 0.12 and 0.15 <= l < 0.98:
        return "灰底"

    # Known business hues
    matched = _match_hue_marker(rgb_hex, _FILL_HUE_RULES)
    if matched:
        return matched

    # Fallback to standard hex
    return f"#{rgb_hex}"


def classify_font_color(rgb_hex: Optional[str]) -> Optional[str]:
    """Return friendly name for a font color or '#RRGGBB字' if custom, None if default/black."""
    if not rgb_hex:
        return None
    r = int(rgb_hex[0:2], 16) / 255.0
    g = int(rgb_hex[2:4], 16) / 255.0
    b = int(rgb_hex[4:6], 16) / 255.0
    _, l, s = colorsys.rgb_to_hls(r, g, b)

    # Near black default font
    if l <= 0.18 and s <= 0.20:
        return None

    # Grey font (including theme greys such as "Text 1, Lighter 50%" -> #808080)
    if s < 0.12 and 0.18 < l < 0.98:
        return "灰字"

    # Known font colors
    matched = _match_hue_marker(rgb_hex, _FONT_HUE_RULES)
    if matched:
        return matched

    return f"#{rgb_hex}字"


# ---------------------------------------------------------------------------
# Office Theme Color Resolution (DrawingML / SpreadsheetML theme indices)
# ---------------------------------------------------------------------------

# Standard Office 2007+ default theme palette, keyed by the *SpreadsheetML*
# theme index used in `<color theme="N"/>`.
#
# NOTE: the theme index order is NOT the element order inside theme1.xml.
# Reference: Apache POI `ThemesTable.ThemeElement` ->
#   LT1(0), DK1(1), LT2(2), DK2(3), ACCENT1..6(4..9), HLINK(10), FOLHLINK(11).
# The `<a:clrScheme>` element instead lists dk1, lt1, dk2, lt2, accent1..6, ...
# so `_THEME_TAG_INDEX` re-maps the XML tags onto the spreadsheet indices.
DEFAULT_THEME_PALETTE: dict[int, str] = {
    0: "FFFFFF",   # lt1  / Background 1
    1: "000000",   # dk1  / Text 1
    2: "EEECE1",   # lt2  / Background 2 (Office 2007 default; modern themes use E7E6E6)
    3: "1F497D",   # dk2  / Text 2
    4: "4F81BD",   # accent1
    5: "C0504D",   # accent2
    6: "9BBB59",   # accent3
    7: "8064A2",   # accent4
    8: "4BACC6",   # accent5
    9: "F79646",   # accent6
    10: "0000FF",  # hlink
    11: "800080",  # folHlink
}

_DRAWINGML_NS = "{http://schemas.openxmlformats.org/drawingml/2006/main}"

_THEME_TAG_INDEX: dict[str, int] = {
    "lt1": 0,
    "dk1": 1,
    "lt2": 2,
    "dk2": 3,
    "accent1": 4,
    "accent2": 5,
    "accent3": 6,
    "accent4": 7,
    "accent5": 8,
    "accent6": 9,
    "hlink": 10,
    "folHlink": 11,
}


def _apply_theme_tint(rgb_hex: Optional[str], tint: Any) -> Optional[str]:
    """
    Apply the Microsoft HLS theme tint/brightness algorithm to a base RGB hex.

    Excel stores a themed color as (theme index, tint) where tint is a float in
    [-1.0, 1.0]. The real color is derived as follows:

        RGB -> HLS, keep H and S, take L
        if tint > 0: L = L * (1.0 - tint) + tint   (lighten)
        if tint < 0: L = L * (1.0 + tint)          (darken)
        HLS -> RGB
    """
    if not rgb_hex:
        return None
    try:
        t = float(tint) if tint is not None else 0.0
    except (TypeError, ValueError):
        t = 0.0

    if abs(t) < 1e-9:
        return rgb_hex

    try:
        r = int(rgb_hex[0:2], 16) / 255.0
        g = int(rgb_hex[2:4], 16) / 255.0
        b = int(rgb_hex[4:6], 16) / 255.0
    except (ValueError, IndexError):
        return rgb_hex

    h, l, s = colorsys.rgb_to_hls(r, g, b)

    if t > 0:
        l = l * (1.0 - t) + t
    else:
        l = l * (1.0 + t)
    l = max(0.0, min(1.0, l))

    r2, g2, b2 = colorsys.hls_to_rgb(h, l, s)
    return "{:02X}{:02X}{:02X}".format(
        min(255, max(0, int(round(r2 * 255)))),
        min(255, max(0, int(round(g2 * 255)))),
        min(255, max(0, int(round(b2 * 255)))),
    )


def _parse_theme_xml(theme_bytes: Any) -> dict[int, str]:
    """Parse a DrawingML theme1.xml blob into a {theme_index: RRGGBB} palette."""
    if not theme_bytes:
        return {}
    try:
        root = ET.fromstring(theme_bytes)
    except Exception:
        return {}

    clr_scheme = root.find(f".//{_DRAWINGML_NS}clrScheme")
    if clr_scheme is None:
        return {}

    palette: dict[int, str] = {}
    for child in clr_scheme:
        tag = child.tag
        if isinstance(tag, str) and tag.startswith(_DRAWINGML_NS):
            tag = tag[len(_DRAWINGML_NS):]
        idx = _THEME_TAG_INDEX.get(tag)
        if idx is None:
            continue

        srgb = child.find(f".//{_DRAWINGML_NS}srgbClr")
        if srgb is not None:
            hexv = _clean_hex(srgb.get("val"))
            if hexv:
                palette[idx] = hexv
                continue

        sysclr = child.find(f".//{_DRAWINGML_NS}sysClr")
        if sysclr is not None:
            hexv = _clean_hex(sysclr.get("lastClr"))
            if not hexv:
                val = sysclr.get("val")
                if val == "windowText":
                    hexv = "000000"
                elif val == "window":
                    hexv = "FFFFFF"
            if hexv:
                palette[idx] = hexv

    return palette


def load_theme_palette(wb: Any) -> dict[int, str]:
    """
    Build the effective {theme_index: RRGGBB} palette for a loaded workbook.

    Uses the workbook's own embedded theme1.xml when available (openpyxl exposes
    it as `wb.loaded_theme`), and falls back to the standard Office default
    palette for any missing / unparsable index.
    """
    palette: dict[int, str] = dict(DEFAULT_THEME_PALETTE)
    theme_bytes = getattr(wb, "loaded_theme", None)
    if theme_bytes:
        try:
            parsed = _parse_theme_xml(theme_bytes)
            if parsed:
                palette.update(parsed)
        except Exception:
            pass
    return palette


def _resolve_color_hex(value: Any, theme_palette: Optional[dict[int, str]] = None) -> Optional[str]:
    """
    Resolve any openpyxl Color (rgb / indexed / theme / auto) or raw string into
    a 6-digit uppercase RRGGBB hex string.

    Theme colors (`type == "theme"`) are resolved through `theme_palette` (or the
    built-in Office default) and then adjusted by the HLS tint algorithm.
    Unset openpyxl default RGB (`00000000`, alpha 00) returns None.
    """
    if value is None:
        return None
    if isinstance(value, str):
        return _clean_hex(value)

    color_type = getattr(value, "type", None)

    if color_type == "theme":
        idx = getattr(value, "theme", None)
        tint = getattr(value, "tint", 0.0)
        base: Optional[str] = None
        if isinstance(idx, int):
            if theme_palette is not None:
                base = theme_palette.get(idx)
            if base is None:
                base = DEFAULT_THEME_PALETTE.get(idx)
        if base is None:
            return None
        return _apply_theme_tint(base, tint)

    if color_type == "indexed":
        idx = getattr(value, "indexed", None)
        if isinstance(idx, int) and 0 <= idx < len(COLOR_INDEX):
            return _clean_hex(COLOR_INDEX[idx])
        return None

    if color_type == "auto":
        return None

    if color_type == "rgb":
        raw_rgb = getattr(value, "rgb", None)
        if isinstance(raw_rgb, str) and raw_rgb.strip().upper() == "00000000":
            return None
        return _clean_hex(raw_rgb)

    raw_rgb = getattr(value, "rgb", None)
    if isinstance(raw_rgb, str) and raw_rgb.strip().upper() == "00000000":
        return None
    return _clean_hex(raw_rgb)


# ---------------------------------------------------------------------------
# Worksheet & Visibility / Outline Inspection Helpers
# ---------------------------------------------------------------------------

def _resolve_worksheet(wb: openpyxl.Workbook, sheet_name: Optional[str] = None) -> Worksheet:
    """Resolve target worksheet safely, falling back gracefully if wb.active is None."""
    if not wb.sheetnames:
        raise ValueError("Workbook contains no worksheets.")
    if sheet_name is not None:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"Sheet '{sheet_name}' not found. Available: {wb.sheetnames}")
        return wb[sheet_name]

    ws = wb.active
    if ws is not None:
        return ws
    for name in wb.sheetnames:
        candidate = wb[name]
        if getattr(candidate, "sheet_state", "visible") == "visible":
            return candidate
    return wb[wb.sheetnames[0]]


def _is_empty_worksheet(ws: Worksheet, ws_formulas: Optional[Worksheet] = None) -> bool:
    """Return True when a worksheet has no merges and no populated cells."""
    if ws.merged_cells.ranges:
        return False
    max_r = ws.max_row or 1
    max_c = ws.max_column or 1
    if max_r > 1 or max_c > 1:
        return False
    if ws.cell(row=1, column=1).value is not None:
        return False
    if ws_formulas is not None and ws_formulas.cell(row=1, column=1).value is not None:
        return False
    return True


def _merge_int_intervals(intervals: Iterable[tuple[int, int]]) -> list[tuple[int, int]]:
    """Sort and merge overlapping or contiguous 1-based integer intervals."""
    valid = sorted((lo, hi) for lo, hi in intervals if lo >= 1 and hi >= lo)
    if not valid:
        return []
    merged: list[tuple[int, int]] = [valid[0]]
    for lo, hi in valid[1:]:
        prev_lo, prev_hi = merged[-1]
        if lo <= prev_hi + 1:
            merged[-1] = (prev_lo, max(prev_hi, hi))
        else:
            merged.append((lo, hi))
    return merged


def compress_row_indices(rows: Iterable[int]) -> list[str]:
    """Compress 1-based row numbers into sorted range tokens (e.g. [2,3,4,5,9] -> ['2-5', '9'])."""
    intervals = _merge_int_intervals((int(r), int(r)) for r in rows if int(r) >= 1)
    return [f"{lo}" if lo == hi else f"{lo}-{hi}" for lo, hi in intervals]


def _format_col_intervals(intervals: Iterable[tuple[int, int]]) -> list[str]:
    """Format 1-based column intervals into Excel column range tokens (e.g. [(3,5),(8,8)] -> ['C-E', 'H'])."""
    merged = _merge_int_intervals(intervals)
    out: list[str] = []
    for lo, hi in merged:
        c_lo = get_column_letter(lo)
        if lo == hi:
            out.append(c_lo)
        else:
            out.append(f"{c_lo}-{get_column_letter(hi)}")
    return out


def compress_col_indices(cols: Iterable[Union[int, str]]) -> list[str]:
    """Compress 1-based column indices or column letters into sorted Excel column ranges."""
    raw: list[tuple[int, int]] = []
    for c in cols:
        if isinstance(c, int) and c >= 1:
            raw.append((c, c))
        elif isinstance(c, str) and c.strip():
            idx = column_index_from_string(c.strip().upper())
            raw.append((idx, idx))
    return _format_col_intervals(raw)


def _interval_contains(intervals: Sequence[tuple[int, int]], target: int) -> bool:
    """Return True if 1-based index `target` falls within any `(lo, hi)` interval."""
    for lo, hi in intervals:
        if lo <= target <= hi:
            return True
        if lo > target:
            return False
    return False


def _resolve_col_dim_bounds(key: Any, col_dim: Any) -> Optional[tuple[int, int]]:
    """
    Resolve `(min_col, max_col)` 1-based indices for an openpyxl `ColumnDimension`.

    Critical openpyxl quirk:
      - In loaded workbooks, `<col min="3" max="5" hidden="1"/>` produces a SINGLE
        entry `ws.column_dimensions['C']` with `min=3, max=5` (columns 'D' and 'E'
        are NOT separate keys in `column_dimensions`).
      - In unsaved in-memory workbooks, `ws.column_dimensions['C'].hidden = True`
        can leave `min=None, max=None` while setting `index='C'`.
    """
    c_min = getattr(col_dim, "min", None)
    c_max = getattr(col_dim, "max", None)
    if isinstance(c_min, int) and isinstance(c_max, int) and c_min >= 1 and c_max >= c_min:
        return (c_min, c_max)

    raw_idx = getattr(col_dim, "index", None) or key
    if isinstance(raw_idx, int) and raw_idx >= 1:
        return (raw_idx, raw_idx)
    if isinstance(raw_idx, str) and raw_idx.strip():
        try:
            idx = column_index_from_string(raw_idx.strip().upper())
            return (idx, idx)
        except ValueError:
            return None
    return None


def _inspect_worksheet_visibility(ws: Worksheet) -> dict[str, Any]:
    """
    Inspect worksheet visibility, row/column hidden states, outline levels,
    collapsed flags, outlinePr, and auto_filter.

    Returns an internal bundle with both raw interval/set lookups (for clean-table)
    and compact JSON-serializable `public` metadata (for sidecar).
    """
    sheet_state = str(getattr(ws, "sheet_state", "visible") or "visible")

    # 1. Row dimensions
    hidden_rows: set[int] = set()
    row_outline_by_idx: dict[int, int] = {}
    row_levels_buckets: dict[int, list[int]] = {}
    collapsed_rows: set[int] = set()

    for rk, rd in ws.row_dimensions.items():
        try:
            r_idx = int(rk)
        except (TypeError, ValueError):
            continue
        if r_idx < 1:
            continue
        if bool(getattr(rd, "hidden", False)):
            hidden_rows.add(r_idx)
        lvl = int(getattr(rd, "outlineLevel", None) or getattr(rd, "outline_level", 0) or 0)
        if lvl > 0:
            row_outline_by_idx[r_idx] = lvl
            row_levels_buckets.setdefault(lvl, []).append(r_idx)
        if bool(getattr(rd, "collapsed", False)):
            collapsed_rows.add(r_idx)

    # 2. Column dimensions (coordinate-compressed across `min..max` spans so both
    #    multi-column XML `<col min="3" max="5"/>` and tail `G..XFD` spans are exact
    #    in O(K) without expanding 16,384 columns).
    col_records: list[tuple[int, int, bool, int, bool]] = []
    for ck, cd in ws.column_dimensions.items():
        bounds = _resolve_col_dim_bounds(ck, cd)
        if bounds is None:
            continue
        c_lo, c_hi = bounds
        is_hidden = bool(getattr(cd, "hidden", False))
        lvl = int(getattr(cd, "outlineLevel", None) or getattr(cd, "outline_level", 0) or 0)
        is_collapsed = bool(getattr(cd, "collapsed", False))
        col_records.append((c_lo, c_hi, is_hidden, max(0, lvl), is_collapsed))

    hidden_col_raw: list[tuple[int, int]] = []
    col_level_raw: dict[int, list[tuple[int, int]]] = {}
    collapsed_col_raw: list[tuple[int, int]] = []
    elementary_col_segments: list[tuple[int, int, bool, int, bool]] = []

    if col_records:
        breakpoints = sorted(
            {lo for lo, _, _, _, _ in col_records}
            | {hi + 1 for _, hi, _, _, _ in col_records}
        )
        for i in range(len(breakpoints) - 1):
            seg_lo = breakpoints[i]
            seg_hi = breakpoints[i + 1] - 1
            eff_hidden = False
            eff_lvl = 0
            eff_collapsed = False
            for r_lo, r_hi, r_hid, r_lvl, r_col in col_records:
                if r_lo <= seg_lo and seg_hi <= r_hi:
                    eff_hidden = r_hid
                    eff_lvl = r_lvl
                    eff_collapsed = r_col
            if eff_hidden or eff_lvl > 0 or eff_collapsed:
                elementary_col_segments.append((seg_lo, seg_hi, eff_hidden, eff_lvl, eff_collapsed))
            if eff_hidden:
                hidden_col_raw.append((seg_lo, seg_hi))
            if eff_lvl > 0:
                col_level_raw.setdefault(eff_lvl, []).append((seg_lo, seg_hi))
            if eff_collapsed:
                collapsed_col_raw.append((seg_lo, seg_hi))

    hidden_col_intervals = _merge_int_intervals(hidden_col_raw)
    collapsed_col_intervals = _merge_int_intervals(collapsed_col_raw)
    merged_col_levels: dict[int, list[tuple[int, int]]] = {
        lvl: _merge_int_intervals(spans) for lvl, spans in sorted(col_level_raw.items())
    }

    # 3. sheet_properties.outlinePr
    outline_pr_obj = getattr(getattr(ws, "sheet_properties", None), "outlinePr", None)
    summary_below = (
        True
        if outline_pr_obj is None or getattr(outline_pr_obj, "summaryBelow", True) is not False
        else False
    )
    summary_right = (
        True
        if outline_pr_obj is None or getattr(outline_pr_obj, "summaryRight", True) is not False
        else False
    )
    has_outline_activity = bool(
        row_levels_buckets
        or merged_col_levels
        or collapsed_rows
        or collapsed_col_intervals
        or (not summary_below)
        or (not summary_right)
    )

    # 4. auto_filter
    auto_filter_public: Optional[dict[str, Any]] = None
    af = getattr(ws, "auto_filter", None)
    af_ref = getattr(af, "ref", None) if af is not None else None
    if isinstance(af_ref, str) and af_ref.strip():
        clean_ref = af_ref.strip().upper()
        base_col = 1
        try:
            min_c, _, _, _ = range_boundaries(clean_ref)
            if isinstance(min_c, int) and min_c >= 1:
                base_col = min_c
        except Exception:
            base_col = 1

        filtered_col_indices: set[int] = set()
        for fc in getattr(af, "filterColumn", []) or []:
            filters_obj = getattr(fc, "filters", None)
            has_std_filters = bool(
                filters_obj is not None
                and (
                    bool(getattr(filters_obj, "filter", None))
                    or bool(getattr(filters_obj, "blank", None))
                    or bool(getattr(filters_obj, "dateGroupItem", None))
                )
            )
            has_other_filters = any(
                getattr(fc, attr, None) is not None
                for attr in ("customFilters", "dynamicFilter", "top10", "colorFilter", "iconFilter")
            )
            col_id = getattr(fc, "colId", None)
            if (has_std_filters or has_other_filters) and isinstance(col_id, int) and col_id >= 0:
                filtered_col_indices.add(base_col + col_id)

        auto_filter_public = {"ref": clean_ref}
        if filtered_col_indices:
            auto_filter_public["filtered_cols"] = [
                get_column_letter(i) for i in sorted(filtered_col_indices)
            ]

    # 5. Assemble compact public dictionary (omitting default/empty entries for zero noise)
    public: dict[str, Any] = {}
    if sheet_state != "visible":
        public["sheet_state"] = sheet_state
    if hidden_rows:
        public["hidden_rows"] = compress_row_indices(hidden_rows)
    if hidden_col_intervals:
        public["hidden_cols"] = _format_col_intervals(hidden_col_intervals)
    if row_levels_buckets:
        public["row_outline_levels"] = {
            str(lvl): compress_row_indices(r_list)
            for lvl, r_list in sorted(row_levels_buckets.items())
        }
    if merged_col_levels:
        public["col_outline_levels"] = {
            str(lvl): _format_col_intervals(spans)
            for lvl, spans in merged_col_levels.items()
        }
    if collapsed_rows:
        public["collapsed_rows"] = compress_row_indices(collapsed_rows)
    if collapsed_col_intervals:
        public["collapsed_cols"] = _format_col_intervals(collapsed_col_intervals)
    if has_outline_activity:
        public["outlinePr"] = {
            "summaryBelow": summary_below,
            "summaryRight": summary_right,
        }
    if auto_filter_public is not None:
        public["auto_filter"] = auto_filter_public

    return {
        "sheet_state": sheet_state,
        "hidden_rows": hidden_rows,
        "row_outline_by_idx": row_outline_by_idx,
        "collapsed_rows": collapsed_rows,
        "hidden_col_intervals": hidden_col_intervals,
        "collapsed_col_intervals": collapsed_col_intervals,
        "elementary_col_segments": elementary_col_segments,
        "public": public,
    }


def _col_state_at(
    elementary_col_segments: Sequence[tuple[int, int, bool, int, bool]],
    col_idx: int,
) -> tuple[bool, int, bool]:
    """Return `(is_hidden, outline_level, is_collapsed)` for 1-based `col_idx`."""
    for lo, hi, hid, lvl, col_flag in elementary_col_segments:
        if lo <= col_idx <= hi:
            return (hid, lvl, col_flag)
        if lo > col_idx:
            break
    return (False, 0, False)


def _format_visibility_banner(
    public_vis: dict[str, Any],
    coord_range: Optional[str] = None,
) -> str:
    """Format a compact 1-line visibility header for clean-table output."""
    parts: list[str] = []
    if "sheet_state" in public_vis:
        parts.append(f"sheet_state={public_vis['sheet_state']}")
    if coord_range:
        parts.append(f"range={coord_range}")
    if "hidden_rows" in public_vis:
        parts.append(f"hidden_rows={','.join(public_vis['hidden_rows'])}")
    if "hidden_cols" in public_vis:
        parts.append(f"hidden_cols={','.join(public_vis['hidden_cols'])}")
    if "row_outline_levels" in public_vis:
        segs = [f"L{k}:{','.join(v)}" for k, v in public_vis["row_outline_levels"].items()]
        parts.append(f"row_outline={';'.join(segs)}")
    if "col_outline_levels" in public_vis:
        segs = [f"L{k}:{','.join(v)}" for k, v in public_vis["col_outline_levels"].items()]
        parts.append(f"col_outline={';'.join(segs)}")
    if "collapsed_rows" in public_vis:
        parts.append(f"collapsed_rows={','.join(public_vis['collapsed_rows'])}")
    if "collapsed_cols" in public_vis:
        parts.append(f"collapsed_cols={','.join(public_vis['collapsed_cols'])}")
    if "outlinePr" in public_vis:
        op = public_vis["outlinePr"]
        if not op.get("summaryBelow", True) or not op.get("summaryRight", True):
            parts.append(
                f"outlinePr=summaryBelow:{int(bool(op.get('summaryBelow', True)))},"
                f"summaryRight:{int(bool(op.get('summaryRight', True)))}"
            )
    if "auto_filter" in public_vis:
        af = public_vis["auto_filter"]
        if "filtered_cols" in af:
            parts.append(f"auto_filter={af['ref']}(cols:{','.join(af['filtered_cols'])})")
        else:
            parts.append(f"auto_filter={af['ref']}")
    return "# [visibility] " + " | ".join(parts)


# ---------------------------------------------------------------------------
# 2D Contiguous Rectangle Range Compression Algorithm
# ---------------------------------------------------------------------------

def compress_cells_to_ranges(cells: Iterable[str]) -> list[str]:
    """
    Greedily partition a set of cell coordinates into maximal contiguous 2D rectangles.

    Transforms scattered cell lists like:
      ['B3', 'B4', 'B5', 'C3', 'C4', 'C5', 'E10']
    into canonical range representations:
      ['B3:C5', 'E10']

    Ordering:
      Primary: starting row
      Secondary: starting column
    """
    points: set[tuple[int, int]] = set()
    for c in cells:
        if not c or not isinstance(c, str):
            continue
        c_str = c.strip().upper()
        try:
            row, col = coordinate_to_tuple(c_str)
            points.add((col, row))
        except Exception:
            continue

    if not points:
        return []

    ranges: list[tuple[int, int, int, int]] = []  # (c_start, r_start, c_end, r_end)

    while points:
        c0, r0 = min(points, key=lambda p: (p[1], p[0]))

        w_max = 0
        while (c0 + w_max, r0) in points:
            w_max += 1

        best_rect: tuple[int, int, int] = (1, 1, 1)  # area, width, height

        for w in range(1, w_max + 1):
            h = 0
            while True:
                r_check = r0 + h
                if all((c0 + dx, r_check) in points for dx in range(w)):
                    h += 1
                else:
                    break
            area = w * h
            if area > best_rect[0] or (area == best_rect[0] and w > best_rect[1]):
                best_rect = (area, w, h)

        h_max = 0
        while (c0, r0 + h_max) in points:
            h_max += 1
        for h in range(1, h_max + 1):
            w = 0
            while True:
                c_check = c0 + w
                if all((c_check, r0 + dy) in points for dy in range(h)):
                    w += 1
                else:
                    break
            area = w * h
            if area > best_rect[0] or (area == best_rect[0] and w > best_rect[1]):
                best_rect = (area, w, h)

        _, bw, bh = best_rect
        for dy in range(bh):
            for dx in range(bw):
                points.discard((c0 + dx, r0 + dy))

        c_end = c0 + bw - 1
        r_end = r0 + bh - 1
        ranges.append((c0, r0, c_end, r_end))

    ranges.sort(key=lambda r: (r[1], r[0]))

    formatted: list[str] = []
    for c_start, r_start, c_end, r_end in ranges:
        start_cell = f"{get_column_letter(c_start)}{r_start}"
        if c_start == c_end and r_start == r_end:
            formatted.append(start_cell)
        else:
            end_cell = f"{get_column_letter(c_end)}{r_end}"
            formatted.append(f"{start_cell}:{end_cell}")

    return formatted


# ---------------------------------------------------------------------------
# Style & Visibility Sidecar Extraction
# ---------------------------------------------------------------------------

def _extract_worksheet_sidecar(
    ws: Worksheet,
    theme_palette: dict[int, str],
    include_visibility: bool = True,
) -> dict[str, Any]:
    """Extract sidecar metadata from an already-loaded openpyxl Worksheet."""
    actual_sheet_name = ws.title
    merges = sorted([str(r) for r in ws.merged_cells.ranges])

    fill_buckets: dict[str, list[str]] = {}
    font_buckets: dict[str, list[str]] = {}

    min_row = ws.min_row or 1
    max_row = ws.max_row or 1
    min_col = ws.min_column or 1
    max_col = ws.max_column or 1

    for row in ws.iter_rows(min_row=min_row, max_row=max_row, min_col=min_col, max_col=max_col):
        for cell in row:
            coord = cell.coordinate

            # Check Fill
            fill = cell.fill
            if fill is not None and getattr(fill, "patternType", None) == "solid":
                fg = (
                    _resolve_color_hex(getattr(fill, "fgColor", None), theme_palette)
                    or _resolve_color_hex(getattr(fill, "start_color", None), theme_palette)
                )
                fill_name = classify_fill_color(fg)
                if fill_name:
                    fill_buckets.setdefault(fill_name, []).append(coord)

            # Check Font
            font = cell.font
            if font is not None:
                if getattr(font, "bold", False):
                    font_buckets.setdefault("加粗", []).append(coord)
                if getattr(font, "italic", False):
                    font_buckets.setdefault("斜体", []).append(coord)
                if getattr(font, "strike", False):
                    font_buckets.setdefault("删除线", []).append(coord)

                font_hex = _resolve_color_hex(getattr(font, "color", None), theme_palette)
                font_color_name = classify_font_color(font_hex)
                if font_color_name:
                    font_buckets.setdefault(font_color_name, []).append(coord)

    compressed_fills: dict[str, list[str]] = {}
    for style_name, coords in fill_buckets.items():
        comp = compress_cells_to_ranges(coords)
        if comp:
            compressed_fills[style_name] = comp

    compressed_fonts: dict[str, list[str]] = {}
    for style_name, coords in font_buckets.items():
        comp = compress_cells_to_ranges(coords)
        if comp:
            compressed_fonts[style_name] = comp

    dimensions = ws.dimensions or f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{max_row}"

    result: dict[str, Any] = {
        "sheet": actual_sheet_name,
        "dimensions": dimensions,
        "merges": merges,
        "fills": compressed_fills,
        "fonts": compressed_fonts,
    }

    if include_visibility:
        vis_bundle = _inspect_worksheet_visibility(ws)
        if vis_bundle["public"]:
            result["visibility"] = vis_bundle["public"]

    return result


def extract_sidecar(
    xlsx_path: Union[str, Path],
    sheet_name: Optional[str] = None,
    include_visibility: bool = True,
) -> dict[str, Any]:
    """
    Extract sidecar style, layout, and (when non-default) visibility/outline metadata
    from an Excel worksheet.

    On a completely normal worksheet (visible sheet, no hidden rows/cols, no outline
    groups or active auto-filters), `"visibility"` is omitted for zero token noise.
    """
    xlsx_file = Path(xlsx_path)
    if not xlsx_file.exists():
        raise FileNotFoundError(f"Excel file not found: {xlsx_file}")

    wb = openpyxl.load_workbook(xlsx_file, data_only=False)
    try:
        ws = _resolve_worksheet(wb, sheet_name)
        theme_palette = load_theme_palette(wb)
        return _extract_worksheet_sidecar(ws, theme_palette, include_visibility=include_visibility)
    finally:
        wb.close()


def extract_all_sidecars(
    xlsx_path: Union[str, Path],
    include_visibility: bool = True,
) -> dict[str, dict[str, Any]]:
    """Extract sidecar metadata for all worksheets (including hidden/veryHidden) in a single load."""
    xlsx_file = Path(xlsx_path)
    if not xlsx_file.exists():
        raise FileNotFoundError(f"Excel file not found: {xlsx_file}")

    wb = openpyxl.load_workbook(xlsx_file, data_only=False)
    try:
        theme_palette = load_theme_palette(wb)
        return {
            name: _extract_worksheet_sidecar(
                wb[name], theme_palette, include_visibility=include_visibility
            )
            for name in wb.sheetnames
        }
    finally:
        wb.close()


# ---------------------------------------------------------------------------
# Clean Table Export (Markdown / TSV / CSV)
# ---------------------------------------------------------------------------

def _build_merge_map(ws: Worksheet) -> dict[tuple[int, int], tuple[int, int]]:
    """Map each cell in a merged range (col, row) to its top-left anchor cell (anchor_col, anchor_row)."""
    merge_map: dict[tuple[int, int], tuple[int, int]] = {}
    for r in ws.merged_cells.ranges:
        min_col, min_row, max_col, max_row = r.bounds
        for c in range(min_col, max_col + 1):
            for row in range(min_row, max_row + 1):
                merge_map[(c, row)] = (min_col, min_row)
    return merge_map


def _cell_text(val: Any) -> str:
    """Format cell value for text tables."""
    if val is None:
        return ""
    if isinstance(val, bool):
        return str(val)
    if isinstance(val, float):
        if val.is_integer():
            return str(int(val))
        return f"{val:.6g}"
    return str(val)


def _format_grid(grid: Sequence[Sequence[str]], fmt: str) -> str:
    """Serialize a 2D string grid as Markdown, TSV, or CSV."""
    if not grid:
        return ""

    if fmt == "markdown":
        header = grid[0]
        rows = grid[1:] if len(grid) > 1 else []

        def escape_md(t: str) -> str:
            return t.replace("|", "\\|").replace("\r\n", "<br>").replace("\n", "<br>")

        lines: list[str] = [
            "| " + " | ".join(escape_md(h) for h in header) + " |",
            "| " + " | ".join("---" for _ in header) + " |",
        ]
        for row in rows:
            lines.append("| " + " | ".join(escape_md(c) for c in row) + " |")
        return "\n".join(lines)

    if fmt == "tsv":
        lines = []
        for row in grid:
            clean_row = [c.replace("\t", " ").replace("\r\n", " ").replace("\n", " ") for c in row]
            lines.append("\t".join(clean_row))
        return "\n".join(lines)

    # fmt == "csv": force '\n' record terminator so Windows text write does not emit '\r\r\n'
    buf = io.StringIO()
    writer = csv.writer(buf, lineterminator="\n")
    for row in grid:
        writer.writerow(row)
    csv_text = buf.getvalue()
    return csv_text[:-1] if csv_text.endswith("\n") else csv_text


def export_clean_table(
    xlsx_path: Union[str, Path],
    sheet_name: Optional[str] = None,
    format: str = "markdown",
    fill_merges: bool = True,
    data_only: bool = True,
    visibility_mode: str = "auto",
    skip_hidden: bool = False,
) -> str:
    """
    Export worksheet data as a clean, style-free text table with optional visibility handling.

    Args:
        xlsx_path: Path to Excel file.
        sheet_name: Target sheet name (defaults to active sheet).
        format: 'markdown', 'tsv', or 'csv'.
        fill_merges: If True, forward-fills merged values across member cells for LLM readability.
        data_only: If True, displays calculated values; if formula not evaluated, falls back to formula.
        visibility_mode:
            - 'auto' (default): Zero extra noise on normal sheets; prepends a 1-line
              `# [visibility] ...` summary banner only when hidden/outline/filter state exists.
            - 'skip': Excludes hidden/veryHidden worksheets (returns ''), hidden rows, and
              hidden columns while preserving merged values on remaining visible cells.
            - 'mark': Keeps all rows/columns, prepends `# [visibility] ...` (when non-default),
              and adds inline Excel coordinates + tags (`_row` column `R2 [hidden,L1]`, column
              headers `C [hidden,L1]`).
            - 'raw': Legacy raw table output of all cells with no visibility banner or filtering.
        skip_hidden: Convenience boolean; when True (and visibility_mode=='auto'), acts as
            `visibility_mode='skip'`.
    """
    xlsx_file = Path(xlsx_path)
    if not xlsx_file.exists():
        raise FileNotFoundError(f"Excel file not found: {xlsx_file}")

    fmt = format.lower().strip()
    if fmt not in ("markdown", "tsv", "csv"):
        raise ValueError(f"Unsupported format: {format}. Use 'markdown', 'tsv', or 'csv'.")

    mode = visibility_mode.lower().strip()
    if skip_hidden and mode == "auto":
        mode = "skip"
    if mode not in VALID_VISIBILITY_MODES:
        raise ValueError(
            f"Unsupported visibility_mode: {visibility_mode!r}. Choose from {VALID_VISIBILITY_MODES}."
        )

    wb = openpyxl.load_workbook(xlsx_file, data_only=data_only)
    wb_formulas = None
    if data_only:
        try:
            wb_formulas = openpyxl.load_workbook(xlsx_file, data_only=False)
        except Exception:
            wb_formulas = None

    try:
        ws = _resolve_worksheet(wb, sheet_name)
        ws_formulas = wb_formulas[ws.title] if wb_formulas and ws.title in wb_formulas.sheetnames else None

        vis_bundle = _inspect_worksheet_visibility(ws) if mode != "raw" else None
        if mode == "skip" and vis_bundle is not None and vis_bundle["sheet_state"] != "visible":
            return ""

        is_empty = _is_empty_worksheet(ws, ws_formulas)
        if is_empty:
            if mode in ("auto", "mark") and vis_bundle is not None and vis_bundle["public"]:
                return _format_visibility_banner(vis_bundle["public"], coord_range=None)
            return ""

        min_row = ws.min_row or 1
        max_row = ws.max_row or 1
        min_col = ws.min_column or 1
        max_col = ws.max_column or 1
        coord_range = f"{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{max_row}"

        merge_map = _build_merge_map(ws) if fill_merges else {}

        # Resolve cell values (including formula fallback and merge forward-fill) BEFORE
        # filtering hidden rows/columns so visible members of a partially-hidden merge keep values.
        row_indices = list(range(min_row, max_row + 1))
        col_indices = list(range(min_col, max_col + 1))

        full_values: dict[tuple[int, int], str] = {}
        for r in row_indices:
            for c in col_indices:
                val = ws.cell(row=r, column=c).value

                if val is None and ws_formulas is not None:
                    form_val = ws_formulas.cell(row=r, column=c).value
                    if isinstance(form_val, str) and form_val.startswith("="):
                        val = form_val

                if val is None and fill_merges and (c, r) in merge_map:
                    top_c, top_r = merge_map[(c, r)]
                    val = ws.cell(row=top_r, column=top_c).value
                    if val is None and ws_formulas is not None:
                        form_val = ws_formulas.cell(row=top_r, column=top_c).value
                        if isinstance(form_val, str) and form_val.startswith("="):
                            val = form_val

                full_values[(r, c)] = _cell_text(val)

        if mode == "skip" and vis_bundle is not None:
            hidden_rows_set: set[int] = vis_bundle["hidden_rows"]
            hidden_col_iv: list[tuple[int, int]] = vis_bundle["hidden_col_intervals"]
            active_rows = [r for r in row_indices if r not in hidden_rows_set]
            active_cols = [c for c in col_indices if not _interval_contains(hidden_col_iv, c)]
            if not active_rows or not active_cols:
                return ""
            grid = [[full_values[(r, c)] for c in active_cols] for r in active_rows]
            return _format_grid(grid, fmt)

        if mode == "mark" and vis_bundle is not None:
            elem_cols = vis_bundle["elementary_col_segments"]
            hidden_rows_set = vis_bundle["hidden_rows"]
            row_lvl_map: dict[int, int] = vis_bundle["row_outline_by_idx"]
            collapsed_rows_set: set[int] = vis_bundle["collapsed_rows"]

            col_header = ["_row"]
            for c in col_indices:
                c_hid, c_lvl, c_col = _col_state_at(elem_cols, c)
                tags: list[str] = []
                if c_hid:
                    tags.append("hidden")
                if c_lvl > 0:
                    tags.append(f"L{c_lvl}")
                if c_col:
                    tags.append("collapsed")
                c_label = get_column_letter(c)
                if tags:
                    c_label = f"{c_label} [{','.join(tags)}]"
                col_header.append(c_label)

            marked_grid: list[list[str]] = [col_header]
            for r in row_indices:
                r_tags: list[str] = []
                if r in hidden_rows_set:
                    r_tags.append("hidden")
                if r in row_lvl_map:
                    r_tags.append(f"L{row_lvl_map[r]}")
                if r in collapsed_rows_set:
                    r_tags.append("collapsed")
                r_label = f"R{r}" if not r_tags else f"R{r} [{','.join(r_tags)}]"
                marked_grid.append([r_label] + [full_values[(r, c)] for c in col_indices])

            table_body = _format_grid(marked_grid, fmt)
            if vis_bundle["public"]:
                banner = _format_visibility_banner(vis_bundle["public"], coord_range=coord_range)
                return f"{banner}\n{table_body}"
            return table_body

        # mode in ('auto', 'raw')
        grid = [[full_values[(r, c)] for c in col_indices] for r in row_indices]
        table_body = _format_grid(grid, fmt)
        if mode == "auto" and vis_bundle is not None and vis_bundle["public"]:
            banner = _format_visibility_banner(vis_bundle["public"], coord_range=coord_range)
            return f"{banner}\n{table_body}"
        return table_body

    finally:
        wb.close()
        if wb_formulas:
            wb_formulas.close()


# Convenient Python function alias matching CLI subcommand `clean-table`
clean_table = export_clean_table


# ---------------------------------------------------------------------------
# Declarative JSON Patch Ops Applier
# ---------------------------------------------------------------------------

def _is_clear_spec(spec: Any) -> bool:
    """Return True if a fill/font style value explicitly requests clearing."""
    if spec is None or spec == "":
        return True
    if isinstance(spec, str) and spec.strip().lower() in _CLEAR_TOKENS:
        return True
    return False


def _resolve_fill_argb(fill_spec: Any) -> Optional[str]:
    """Resolve a fill spec (e.g. '黄荧光', '#FFFF00', 'FFFF00') to an 8-char ARGB string."""
    if _is_clear_spec(fill_spec):
        return None
    if isinstance(fill_spec, str):
        spec = fill_spec.strip()
        if spec in STYLE_PRESET_FILLS:
            return STYLE_PRESET_FILLS[spec]
        raw_hex = _clean_hex(spec)
        if raw_hex:
            return f"FF{raw_hex}"
    return None


def _apply_font_style(existing_font: Optional[Font], font_spec: Any) -> Font:
    """Non-destructively apply font color and attributes onto an existing Font object."""
    if _is_clear_spec(font_spec):
        return Font()

    font = copy(existing_font) if existing_font else Font()

    if isinstance(font_spec, str):
        tokens = [t.strip() for t in re.split(r"[,+/\s]+", font_spec) if t.strip()]
        for tok in tokens:
            if tok.lower() in _CLEAR_TOKENS:
                font = Font()
            elif tok == "加粗":
                font.bold = True
            elif tok == "斜体":
                font.italic = True
            elif tok == "删除线":
                font.strike = True
            elif tok in STYLE_PRESET_FONTS:
                font.color = Color(rgb=STYLE_PRESET_FONTS[tok])
            else:
                clean = _clean_hex(tok[:-1] if tok.endswith("字") else tok)
                if clean:
                    font.color = Color(rgb=f"FF{clean}")
                else:
                    raise ValueError(f"Unrecognized font style token: {tok!r}")
    elif isinstance(font_spec, dict):
        if "bold" in font_spec:
            font.bold = bool(font_spec["bold"])
        if "italic" in font_spec:
            font.italic = bool(font_spec["italic"])
        if "strike" in font_spec:
            font.strike = bool(font_spec["strike"])
        if "name" in font_spec and font_spec["name"]:
            font.name = str(font_spec["name"])
        if "size" in font_spec and font_spec["size"] is not None:
            font.size = float(font_spec["size"])
        if "color" in font_spec:
            c = font_spec["color"]
            if _is_clear_spec(c):
                font.color = None
            elif isinstance(c, str) and c in STYLE_PRESET_FONTS:
                font.color = Color(rgb=STYLE_PRESET_FONTS[c])
            else:
                c_str = str(c).strip()
                clean = _clean_hex(c_str[:-1] if c_str.endswith("字") else c_str)
                if clean:
                    font.color = Color(rgb=f"FF{clean}")
                else:
                    raise ValueError(f"Unrecognized font color: {c!r}")
    else:
        raise ValueError(f"Unsupported font specification type: {type(font_spec).__name__}")
    return font


def _extract_op_styles(op: dict[str, Any]) -> tuple[bool, Any, bool, Any]:
    """
    Normalize top-level 'fill'/'font' and 'style' (dict or shorthand str) from a patch op.

    Returns:
        (has_fill, fill_spec, has_font, font_spec)
    """
    has_fill = "fill" in op
    fill_spec: Any = op.get("fill")
    has_font = "font" in op
    font_spec: Any = op.get("font")

    if "style" in op and op["style"] is not None:
        style = op["style"]
        if isinstance(style, dict):
            if "fill" in style and not has_fill:
                has_fill = True
                fill_spec = style.get("fill")
            elif "fill" in style:
                fill_spec = op.get("fill", style.get("fill"))
            if "font" in style and not has_font:
                has_font = True
                font_spec = style.get("font")
            elif "font" in style:
                font_spec = op.get("font", style.get("font"))
        elif isinstance(style, str):
            s_str = style.strip()
            if s_str.lower() in _CLEAR_TOKENS:
                if not has_fill:
                    has_fill = True
                    fill_spec = "clear"
            else:
                tokens = [t.strip() for t in re.split(r"[,+/\s]+", s_str) if t.strip()]
                font_tokens: list[str] = []
                for tok in tokens:
                    if tok in STYLE_PRESET_FILLS or tok.endswith("底") or tok.endswith("荧光"):
                        if not has_fill:
                            has_fill = True
                            fill_spec = tok
                    elif (
                        tok in STYLE_PRESET_FONTS
                        or tok.endswith("字")
                        or tok in _FONT_FLAG_TOKENS
                    ):
                        font_tokens.append(tok)
                    else:
                        if not has_fill:
                            has_fill = True
                            fill_spec = tok
                if font_tokens and not has_font:
                    has_font = True
                    font_spec = "+".join(font_tokens)
        else:
            raise ValueError(f"Unsupported 'style' value type: {type(style).__name__}")

    return has_fill, fill_spec, has_font, font_spec


def _apply_styles_to_cells(
    cells: Sequence[Cell],
    has_fill: bool,
    fill_spec: Any,
    has_font: bool,
    font_spec: Any,
) -> None:
    """Apply normalized fill and font changes onto target cells in a single pass."""
    target_fill: Optional[PatternFill] = None
    if has_fill:
        if _is_clear_spec(fill_spec):
            target_fill = PatternFill(fill_type=None)
        else:
            argb = _resolve_fill_argb(fill_spec)
            if not argb:
                raise ValueError(f"Unrecognized fill style: {fill_spec!r}")
            target_fill = PatternFill(fill_type="solid", start_color=argb, end_color=argb)

    for c in cells:
        if target_fill is not None:
            c.fill = copy(target_fill)
        if has_font:
            c.font = _apply_font_style(c.font, font_spec)


def _iter_target_cells(ws: Worksheet, cell_ref: Any) -> list[Cell]:
    """Parse single cell ('F4') or bounded range ('B3:C5') into a flat list of Cell objects."""
    if not isinstance(cell_ref, str) or not cell_ref.strip():
        raise ValueError(f"Invalid cell or range reference: {cell_ref!r}")
    ref = cell_ref.strip().upper()
    try:
        min_col, min_row, max_col, max_row = range_boundaries(ref)
    except Exception as exc:
        raise ValueError(f"Invalid cell or range reference '{cell_ref}': {exc}") from exc

    if None in (min_col, min_row, max_col, max_row):
        raise ValueError(
            f"Unbounded row/column reference '{cell_ref}' is not supported; use bounded coordinates like 'A1:C10'."
        )

    cells: list[Cell] = []
    for r in range(min_row, max_row + 1):
        for c in range(min_col, max_col + 1):
            cells.append(ws.cell(row=r, column=c))
    return cells


def apply_patch_ops(
    xlsx_path: Union[str, Path],
    ops: Sequence[dict[str, Any]],
    output_path: Optional[Union[str, Path]] = None,
    default_sheet: Optional[str] = None,
) -> dict[str, Any]:
    """
    Apply standard declarative JSON Patch Ops to an Excel workbook safely and losslessly.

    Guarantees:
      - Uses data_only=False: untouched formulas, sheet visibility, and row/column
        outline/hidden properties are preserved perfectly.
      - Supports ops:
        * {"op": "set_value", "cell": "F4", "value": "xxx"}
        * {"op": "set_style", "cell": "F4", "fill": "黄荧光", "font": "红字"}
        * {"op": "batch_update", "cell": "F4", "value": "xxx", "style": "黄荧光"}
        * {"op": "append_row", "values": ["a", "b", "c"]}
        * {"op": "merge_cells", "range": "A1:B2"}
    """
    xlsx_file = Path(xlsx_path)
    if not xlsx_file.exists():
        raise FileNotFoundError(f"Source file not found: {xlsx_file}")

    target_path = Path(output_path) if output_path else xlsx_file

    wb = openpyxl.load_workbook(xlsx_file, data_only=False)
    applied_ops_log: list[dict[str, Any]] = []

    try:
        for idx, op in enumerate(ops):
            if not isinstance(op, dict):
                raise ValueError(f"Op #{idx} must be a dictionary, got: {type(op).__name__}")

            op_name = str(op.get("op", "")).strip()
            sheet_name = op.get("sheet") or default_sheet
            ws = _resolve_worksheet(wb, sheet_name)

            if op_name == "set_value":
                cell_ref = op.get("cell") or op.get("range")
                if not cell_ref:
                    raise KeyError(f"Op #{idx} (set_value) missing 'cell' or 'range'")
                if "value" not in op:
                    raise KeyError(f"Op #{idx} (set_value) missing 'value'")
                val = op["value"]
                cells = _iter_target_cells(ws, cell_ref)
                for c in cells:
                    c.value = val

                has_fill, fill_spec, has_font, font_spec = _extract_op_styles(op)
                if has_fill or has_font:
                    _apply_styles_to_cells(cells, has_fill, fill_spec, has_font, font_spec)

                applied_ops_log.append({"index": idx, "op": "set_value", "cell": cell_ref, "value": val})

            elif op_name == "set_style":
                cell_ref = op.get("cell") or op.get("range")
                if not cell_ref:
                    raise KeyError(f"Op #{idx} (set_style) missing 'cell' or 'range'")
                cells = _iter_target_cells(ws, cell_ref)
                has_fill, fill_spec, has_font, font_spec = _extract_op_styles(op)
                _apply_styles_to_cells(cells, has_fill, fill_spec, has_font, font_spec)
                applied_ops_log.append(
                    {"index": idx, "op": "set_style", "cell": cell_ref, "fill": fill_spec, "font": font_spec}
                )

            elif op_name == "batch_update":
                cell_ref = op.get("cell") or op.get("range")
                if not cell_ref:
                    raise KeyError(f"Op #{idx} (batch_update) missing 'cell' or 'range'")
                val = op.get("value")
                cells = _iter_target_cells(ws, cell_ref)
                if "value" in op:
                    for c in cells:
                        c.value = val

                has_fill, fill_spec, has_font, font_spec = _extract_op_styles(op)
                if has_fill or has_font:
                    _apply_styles_to_cells(cells, has_fill, fill_spec, has_font, font_spec)

                applied_ops_log.append(
                    {
                        "index": idx,
                        "op": "batch_update",
                        "cell": cell_ref,
                        "value": val,
                        "fill": fill_spec,
                        "font": font_spec,
                    }
                )

            elif op_name == "append_row":
                if "values" not in op:
                    raise KeyError(f"Op #{idx} (append_row) missing 'values'")
                values = op["values"]
                if not isinstance(values, (list, tuple)):
                    raise ValueError(
                        f"Op #{idx} (append_row) 'values' must be a list or tuple, got: {type(values).__name__}"
                    )
                ws.append(list(values))
                applied_ops_log.append({"index": idx, "op": "append_row", "row_length": len(values)})

            elif op_name == "merge_cells":
                rng = op.get("range") or op.get("cell")
                if not rng or not isinstance(rng, str):
                    raise ValueError(f"merge_cells op #{idx} requires 'range' or 'cell'")
                _iter_target_cells(ws, rng)
                ws.merge_cells(rng.strip().upper())
                applied_ops_log.append({"index": idx, "op": "merge_cells", "range": rng.strip().upper()})

            else:
                raise ValueError(f"Unsupported op: '{op_name}' in op #{idx}")

        target_path.parent.mkdir(parents=True, exist_ok=True)
        wb.save(target_path)

        return {
            "success": True,
            "applied_count": len(applied_ops_log),
            "output_path": str(target_path),
            "log": applied_ops_log,
        }
    finally:
        wb.close()


# ---------------------------------------------------------------------------
# CLI Interface
# ---------------------------------------------------------------------------

def _load_ops_arg(raw_ops: str) -> list[dict[str, Any]]:
    """
    Parse `--ops` argument from inline JSON, `@file.json`, or a JSON file path.

    Handles Windows special path characters safely (never calls `Path.is_file()`
    on inline JSON strings) and decodes files with `utf-8-sig` for BOM tolerance.
    """
    ops_input = raw_ops.strip()
    if not ops_input:
        raise ValueError("--ops cannot be empty.")

    if ops_input.startswith("@"):
        file_path = Path(ops_input[1:].strip())
        if not file_path.is_file():
            raise FileNotFoundError(f"Patch ops file not found: {file_path}")
        parsed = json.loads(file_path.read_text(encoding="utf-8-sig"))
    elif ops_input[0] in ("[", "{"):
        parsed = json.loads(ops_input)
    else:
        is_existing_file = False
        file_path = Path(ops_input)
        try:
            is_existing_file = file_path.is_file()
        except (OSError, ValueError):
            is_existing_file = False

        if is_existing_file:
            parsed = json.loads(file_path.read_text(encoding="utf-8-sig"))
        else:
            raise FileNotFoundError(f"Patch ops file not found (or invalid JSON): {ops_input}")

    if isinstance(parsed, dict):
        if "ops" in parsed and "op" not in parsed and isinstance(parsed["ops"], list):
            return parsed["ops"]
        return [parsed]
    if isinstance(parsed, list):
        return parsed
    raise ValueError("Patch ops JSON must be an array of op objects, an {'ops': [...]} object, or a single op object.")


def _resolve_cli_visibility_mode(args: argparse.Namespace) -> str:
    """Resolve mutually-compatible CLI visibility flags into a single canonical mode."""
    selected: list[str] = []
    if getattr(args, "visibility_mode", None):
        selected.append(args.visibility_mode)
    if getattr(args, "skip_hidden", False):
        selected.append("skip")
    if getattr(args, "show_hidden_state", False):
        selected.append("mark")
    if getattr(args, "include_hidden", False):
        selected.append("raw")

    unique = set(selected)
    if len(unique) > 1:
        raise ValueError(
            f"Conflicting visibility flags ({sorted(unique)}). Choose one of "
            "--visibility-mode {auto,skip,mark,raw}, --skip-hidden, --show-hidden-state, or --include-hidden."
        )
    return selected[0] if selected else "auto"


def _write_text_output(content: str, out_path: Optional[str]) -> None:
    """Write CLI output to file (creating parent dirs) or stdout."""
    if out_path:
        target = Path(out_path)
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(content, encoding="utf-8")
    else:
        print(content)


def _build_cli() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        description="Production-grade Excel Sidecar style/visibility extractor & JSON Patch Ops engine."
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    # Subcommand: sidecar
    p_sidecar = subparsers.add_parser("sidecar", help="Extract style & visibility sidecar JSON from workbook")
    p_sidecar.add_argument("xlsx", help="Path to .xlsx file")
    p_sidecar.add_argument("--sheet", help="Worksheet name (default: active sheet)")
    p_sidecar.add_argument(
        "--all-sheets",
        action="store_true",
        help="Extract sidecar JSON for all worksheets in workbook (including hidden/veryHidden)",
    )
    p_sidecar.add_argument(
        "--no-visibility",
        action="store_true",
        help="Omit hidden/outline/filter visibility metadata from sidecar output",
    )
    p_sidecar.add_argument("--out", help="Output JSON file path (default: stdout)")

    # Subcommand: clean-table
    p_clean = subparsers.add_parser("clean-table", help="Export clean plain text table (Markdown/TSV/CSV)")
    p_clean.add_argument("xlsx", help="Path to .xlsx file")
    p_clean.add_argument("--sheet", help="Worksheet name (default: active sheet)")
    p_clean.add_argument("--format", choices=["markdown", "tsv", "csv"], default="markdown", help="Output format")
    p_clean.add_argument("--no-fill-merges", action="store_true", help="Do not forward-fill merged cell values")
    p_clean.add_argument(
        "--visibility-mode",
        choices=list(VALID_VISIBILITY_MODES),
        default=None,
        help=(
            "How hidden/folded rows, columns, and sheets are handled: "
            "'auto' (default: 1-line summary banner only when hidden/folded items exist, zero noise otherwise), "
            "'skip' (exclude hidden sheets/rows/cols), "
            "'mark' (keep all and tag each row/col inline with coordinates & state), "
            "'raw' (legacy raw table with no banner or filtering)."
        ),
    )
    p_clean.add_argument(
        "--skip-hidden",
        action="store_true",
        help="Exclude hidden worksheets, hidden rows, and hidden columns (shorthand for --visibility-mode skip)",
    )
    p_clean.add_argument(
        "--show-hidden-state",
        action="store_true",
        help="Keep all rows/cols and annotate inline with coordinates and hidden/outline tags (shorthand for --visibility-mode mark)",
    )
    p_clean.add_argument(
        "--include-hidden",
        action="store_true",
        help="Export raw table including hidden items without visibility banner (shorthand for --visibility-mode raw)",
    )
    p_clean.add_argument("--out", help="Output file path (default: stdout)")

    # Subcommand: patch
    p_patch = subparsers.add_parser("patch", help="Apply declarative JSON Patch Ops to workbook")
    p_patch.add_argument("xlsx", help="Path to source .xlsx file")
    p_patch.add_argument(
        "--ops",
        required=True,
        help="Path to JSON file with ops (@file.json or file.json), or inline JSON string",
    )
    p_patch.add_argument("--out", help="Target .xlsx output path (overwrites source if omitted)")
    p_patch.add_argument("--sheet", help="Default worksheet name for ops")

    return parser


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = _build_cli()
    args = parser.parse_args(argv)

    try:
        if args.command == "sidecar":
            if args.all_sheets and args.sheet:
                raise ValueError("Cannot combine --all-sheets with --sheet.")
            include_vis = not args.no_visibility
            if args.all_sheets:
                data: Any = extract_all_sidecars(args.xlsx, include_visibility=include_vis)
            else:
                data = extract_sidecar(args.xlsx, sheet_name=args.sheet, include_visibility=include_vis)
            output_json = json.dumps(data, ensure_ascii=False, indent=2)
            _write_text_output(output_json, args.out)
            return 0

        if args.command == "clean-table":
            vis_mode = _resolve_cli_visibility_mode(args)
            table_str = export_clean_table(
                args.xlsx,
                sheet_name=args.sheet,
                format=args.format,
                fill_merges=not args.no_fill_merges,
                visibility_mode=vis_mode,
            )
            _write_text_output(table_str, args.out)
            return 0

        if args.command == "patch":
            ops_list = _load_ops_arg(args.ops)
            result = apply_patch_ops(
                args.xlsx,
                ops=ops_list,
                output_path=args.out,
                default_sheet=args.sheet,
            )
            print(json.dumps(result, ensure_ascii=False, indent=2))
            return 0

    except (FileNotFoundError, ValueError, KeyError, json.JSONDecodeError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 1

    return 0


if __name__ == "__main__":
    sys.exit(main())
