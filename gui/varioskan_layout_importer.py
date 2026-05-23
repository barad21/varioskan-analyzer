"""
Varioskan Layout Sheet Importer
================================

Reads the per-well annotations that the SkanIt software writes into the
Varioskan .xls export and converts them into the GUI's plate layout format.

SkanIt actually distributes the layout information across two places:

* The dedicated ``Layout`` sheet, which contains four parallel 8x12 blocks --
  ``Sample``, ``Type``, ``Conc/Dil`` and ``Unit`` -- one block per attribute.
  Each block has a header row whose columns 1..12 are the labels 1..12, then
  eight rows for plate rows A..H. The cell value is the *value of that
  attribute* for the corresponding well.

* The measurement sheets (``Fl_Scanning1``, ``LU_Scanning1``,
  ``Photometric1``) repeat the ``Sample`` block at the start of each
  wavelength sub-block, which is useful as a fallback when the Layout sheet
  is empty.

Because legacy .xls files have a quirky binary format, calamine drops every
string cell silently. We use ``varioskan_xls_reader.read_sheet`` (which
overlays our own BIFF8 string extraction) to actually see the labels.

Public API
----------
``import_varioskan_layout(path)``  ->  ``{plate_key: {well_id: {...}}}``
``has_filled_layout(path)``        ->  ``bool``
"""

from __future__ import annotations

import os
import re
from typing import Dict, List, Optional, Tuple

import pandas as pd

from .varioskan_xls_reader import list_sheets, read_sheet

ROW_LETTERS = list("ABCDEFGH")
COL_NUMBERS = list(range(1, 13))

# Section names found in the Layout sheet, in the order SkanIt writes them.
SECTION_LABELS = ("Sample", "Type", "Conc/Dil", "Unit")

# Used by the inline-Sample fallback to identify the relevant measurement sheet.
DATA_SHEET_PREFERENCE = ("Fl_Scanning1", "LU_Scanning1", "Photometric1")


# ---------------------------------------------------------------- text helpers
def _norm(v) -> str:
    """Strip + None/NaN-safe text."""
    if v is None:
        return ""
    if isinstance(v, float) and pd.isna(v):
        return ""
    return str(v).strip()


def _strip_sample_suffix(sample_id: str) -> str:
    """
    Convert a SkanIt sample identifier into a human-readable material name.

    SkanIt writes things like ``PCA1_0001``, ``AgInS2_0007 1/1`` or
    ``Un_0017 3/8``. The trailing ``_NNNN`` index and the ``M/N`` replicate
    counter aren't informative for a layout, so we strip them. ``Un`` (the
    SkanIt default for "Unknown") is treated as no-name.
    """
    s = sample_id.strip()
    if not s:
        return ""
    # Drop the "<rep>/<total>" suffix (e.g. " 1/8")
    s = re.sub(r"\s*\d+\s*/\s*\d+\s*$", "", s)
    # Drop the "_NNNN" trailing index (e.g. "PCA1_0001" -> "PCA1")
    s = re.sub(r"_\d+\s*$", "", s)
    if s.lower() == "un":
        return ""
    return s.strip()


# ---------------------------------------------------------------- block finder
def _find_section_headers(df: pd.DataFrame) -> Dict[str, int]:
    """
    Locate the row indices of the ``Sample`` / ``Type`` / ``Conc/Dil`` /
    ``Unit`` block headers inside the Layout sheet.

    The header row is identified by its first column matching one of the
    section labels and by columns 1..12 containing the labels 1..12 (either
    as numbers or as strings).
    """
    found: Dict[str, int] = {}
    n_rows, n_cols = df.shape
    if n_cols < 13:
        return found

    for r in range(n_rows):
        c0 = _norm(df.iat[r, 0])
        if c0 not in SECTION_LABELS:
            continue
        # Verify columns 1..12 are 1..12.
        ok = True
        for col in range(1, 13):
            v = df.iat[r, col]
            try:
                if int(float(v)) != col:
                    ok = False
                    break
            except (TypeError, ValueError):
                if _norm(v) != str(col):
                    ok = False
                    break
        if ok:
            found.setdefault(c0, r)
    return found


def _read_section_block(df: pd.DataFrame, header_row: int) -> Dict[Tuple[str, int], str]:
    """
    Read the 8-row section that follows a header.

    Each data row is anchored by the row-letter label in column 0 (``A``..``H``)
    rather than by relative offset, so blank rows at the top or bottom of a
    block (e.g. row A unused on a measurement) don't shift the rest of the
    block. If column 0 doesn't contain a recognisable row letter, we fall back
    to the legacy "first non-empty row = A" behaviour.

    Returns ``{(row_letter, col): text}`` for non-empty wells only.
    """
    n_rows = df.shape[0]

    # Try the row-letter-anchored path first (handles SkanIt files where the
    # sample/value block has empty leading rows).
    letter_block: Dict[Tuple[str, int], str] = {}
    saw_any_letter = False
    for off in range(1, 12):
        idx = header_row + off
        if idx >= n_rows:
            break
        c0 = _norm(df.iat[idx, 0]).upper()
        if c0 in ROW_LETTERS:
            saw_any_letter = True
            for col in COL_NUMBERS:
                text = _norm(df.iat[idx, col])
                if text:
                    letter_block[(c0, col)] = text
            if c0 == "H":
                break
    if saw_any_letter:
        return letter_block

    # Fallback: SkanIt occasionally exports without the leading row letters.
    # Find the first row that has any data in cols 1..12 and treat it as A.
    data_start: Optional[int] = None
    for off in range(1, 6):
        if header_row + off >= n_rows:
            return {}
        row = df.iloc[header_row + off]
        if any(_norm(row.iloc[c]) for c in range(1, 13)):
            data_start = off
            break
    if data_start is None:
        return {}

    block: Dict[Tuple[str, int], str] = {}
    for ridx, letter in enumerate(ROW_LETTERS):
        df_row = header_row + data_start + ridx
        if df_row >= n_rows:
            break
        for col in COL_NUMBERS:
            text = _norm(df.iat[df_row, col])
            if text:
                block[(letter, col)] = text
    return block


# --------------------------------------------------------- Conc/Dil parsing
_CONC_RE = re.compile(r"(\d+(?:[.,]\d+)?)")


def _parse_concentration(conc_text: str) -> float:
    """
    Turn the Conc/Dil cell into a numeric concentration. SkanIt accepts
    free text -- typical values are ``"1024"``, ``"256 ug/mL"``, ``"1:2"``,
    ``"1:1"``. ``"1:1"`` means undiluted, so we report 1.0; for any other
    ratio we keep the numerator (the user can edit afterwards). For pure
    numbers we just return the float.
    """
    s = _norm(conc_text)
    if not s:
        return 0.0
    if ":" in s:
        # Treat 1:1 as 1.0; for other ratios fall back to numerator.
        a, _, b = s.partition(":")
        try:
            num = float(a.replace(",", "."))
            den = float(b.replace(",", "."))
            if den == 0:
                return num
            return num if num == den else num
        except ValueError:
            return 0.0
    m = _CONC_RE.search(s)
    if m:
        try:
            return float(m.group(1).replace(",", "."))
        except ValueError:
            return 0.0
    return 0.0


def _classify_content(type_text: str, sample_text: str) -> str:
    """Map SkanIt Type + Sample text to one of the GUI content categories."""
    t = type_text.lower().strip()
    s = sample_text.lower().strip()
    if not s and not t:
        return "Empty"
    if any(k in s for k in ("mhb", "sterility")):
        return "MHB Only (Sterility Ctrl)"
    if any(k in s for k in ("nt", "untreated", "non-treated")):
        return "NT (Growth Ctrl)"
    if t in ("blank", "blk"):
        return "MHB Only (Sterility Ctrl)"
    if t in ("standard", "std", "control", "ctrl"):
        return "Material Only"
    return "Material Only"


# --------------------------------------------------------- Layout-sheet path
def _layout_from_layout_sheet(path: str) -> Optional[Dict[str, Dict[str, dict]]]:
    """
    Try to build the layout from the dedicated ``Layout`` sheet. Returns
    ``None`` if the sheet is missing or contains no usable data.
    """
    try:
        sheets = list_sheets(path)
    except Exception:
        return None
    if "Layout" not in sheets:
        return None

    df = read_sheet(path, "Layout")
    if df is None or df.empty:
        return None

    headers = _find_section_headers(df)
    if "Sample" not in headers:
        return None

    sample_block = _read_section_block(df, headers["Sample"])
    if not sample_block:
        return None

    type_block = _read_section_block(df, headers["Type"]) if "Type" in headers else {}
    conc_block = _read_section_block(df, headers["Conc/Dil"]) if "Conc/Dil" in headers else {}

    return _wells_to_plate_layout(sample_block, type_block, conc_block)


# --------------------------------------------------------- Inline-block path
def _layout_from_data_sheet(path: str) -> Optional[Dict[str, Dict[str, dict]]]:
    """
    Fallback: pull Sample IDs from the inline ``Sample`` block at the top of
    each measurement sheet (``Fl_Scanning1`` / ``LU_Scanning1`` /
    ``Photometric1``). We only use the *first* such block so we don't end up
    with one plate per wavelength.
    """
    try:
        sheets = list_sheets(path)
    except Exception:
        return None

    target = next((s for s in DATA_SHEET_PREFERENCE if s in sheets), None)
    if target is None:
        return None

    df = read_sheet(path, target)
    if df is None or df.empty:
        return None

    n_rows, n_cols = df.shape
    if n_cols < 13:
        return None

    # Find the first row with column header "Sample" in col 0 and 1..12 in 1..12.
    for r in range(n_rows):
        if _norm(df.iat[r, 0]) != "Sample":
            continue
        ok = True
        for col in range(1, 13):
            try:
                if int(float(df.iat[r, col])) != col:
                    ok = False
                    break
            except (TypeError, ValueError):
                if _norm(df.iat[r, col]) != str(col):
                    ok = False
                    break
        if ok:
            sample_block = _read_section_block(df, r)
            if sample_block:
                return _wells_to_plate_layout(sample_block, {}, {})
            return None
    return None


# --------------------------------------------------------- Common assembler
def _wells_to_plate_layout(sample_block: Dict[Tuple[str, int], str],
                           type_block: Dict[Tuple[str, int], str],
                           conc_block: Dict[Tuple[str, int], str]
                           ) -> Dict[str, Dict[str, dict]]:
    """
    Combine the three SkanIt blocks into the GUI's plate layout structure.
    Always returns one plate (``x1``) -- the file format does not encode a
    multi-plate concept on its own; users can duplicate/rename in the GUI.
    """
    plate: Dict[str, dict] = {}
    for letter in ROW_LETTERS:
        for col in COL_NUMBERS:
            sample_text = sample_block.get((letter, col), "")
            type_text = type_block.get((letter, col), "")
            conc_text = conc_block.get((letter, col), "")

            material = _strip_sample_suffix(sample_text)
            concentration = _parse_concentration(conc_text)
            content = _classify_content(type_text, sample_text)

            if not material and content == "Material Only":
                content = "Empty"

            plate[f"{letter}{col}"] = {
                "material": material,
                "concentration": concentration,
                "content": content,
            }
    return {"x1": plate}


# --------------------------------------------------------- Public entry points
def _annotated_well_count(layout: Dict[str, Dict[str, dict]]) -> int:
    return sum(
        1 for plate in layout.values() for w in plate.values()
        if w.get("material") or w.get("content", "Empty") != "Empty"
    )


def _layout_well_positions(layout):
    """Set of well_ids that have a non-empty material in ``layout``."""
    return {
        well_id
        for plate in layout.values()
        for well_id, w in plate.items()
        if w.get("material")
    }


def import_varioskan_layout(path: str) -> Dict[str, Dict[str, dict]]:
    """
    Build a plate layout dict from a Varioskan / SkanIt .xls file.

    Strategy:
      1. Read the inline ``Sample`` block at the top of the first measurement
         sheet (``Fl_Scanning1`` / ``LU_Scanning1`` / ``Photometric1``). This
         is what SkanIt actually saw at the wells during measurement, so
         positions here always match the data.
      2. Read the dedicated ``Layout`` sheet (which has richer metadata --
         Type and Conc/Dil) if present.
      3. Use the data-sheet Sample positions whenever they disagree with the
         Layout sheet (the inline block is the ground truth for "what well
         was measured"). The Layout sheet supplies concentration/type
         metadata for those wells.
      4. If only one of the two sources has any annotated wells, use that one.
      5. If both are empty, return an empty plate so the GUI can still load
         the file.

    Always returns a dict in the GUI's layout format
    (``{plate_key: {well_id: {material, concentration, content}}}``).
    """
    if not os.path.isfile(path):
        raise FileNotFoundError(path)

    inline_layout = _layout_from_data_sheet(path)
    layout_sheet_layout = _layout_from_layout_sheet(path)

    inline_n = _annotated_well_count(inline_layout) if inline_layout else 0
    layout_n = _annotated_well_count(layout_sheet_layout) if layout_sheet_layout else 0

    if inline_n == 0 and layout_n == 0:
        return _empty_plate()
    if inline_n == 0:
        return layout_sheet_layout
    if layout_n == 0:
        return inline_layout

    # Both populated: trust the inline (data-sheet) positions, but enrich
    # them with concentration / content from the Layout sheet *for the same
    # wells*. If the Layout sheet's positions disagree (e.g. it lists row A
    # but the actual measurement was in row B), the disagreement is silently
    # resolved in favour of the inline data because that's where the
    # numbers actually live.
    inline_pos = _layout_well_positions(inline_layout)
    layout_pos = _layout_well_positions(layout_sheet_layout)

    merged: Dict[str, Dict[str, dict]] = {}
    for plate_key, plate in inline_layout.items():
        merged_plate = {}
        for well_id, info in plate.items():
            new_info = dict(info)
            # If the same well exists in the Layout sheet, copy across its
            # concentration / content. We never overwrite the inline material.
            for ls_plate in layout_sheet_layout.values():
                ls_well = ls_plate.get(well_id)
                if not ls_well:
                    continue
                ls_conc = ls_well.get("concentration") or 0
                ls_content = ls_well.get("content")
                if not new_info.get("concentration") and ls_conc:
                    new_info["concentration"] = ls_conc
                if (new_info.get("content", "Material Only") == "Material Only"
                        and ls_content and ls_content != "Empty"):
                    new_info["content"] = ls_content
                break
            merged_plate[well_id] = new_info
        merged[plate_key] = merged_plate

    if inline_pos != layout_pos:
        shifted = layout_pos - inline_pos
        if shifted:
            print(f"  [layout-import] Note: ignored {len(shifted)} Layout "
                  "sheet entries that don't correspond to measured wells "
                  f"(e.g. {sorted(shifted)[:5]}...). The inline Sample "
                  "block is treated as authoritative.")

    return merged


def has_filled_layout(path: str) -> bool:
    """Quick check: True if either the Layout or first measurement sheet
    contains any non-empty Sample IDs."""
    layout = _layout_from_data_sheet(path) or _layout_from_layout_sheet(path)
    if not layout:
        return False
    return _annotated_well_count(layout) > 0


def _empty_plate() -> Dict[str, Dict[str, dict]]:
    plate = {f"{r}{c}": {"material": "", "concentration": 0.0, "content": "Empty"}
             for r in ROW_LETTERS for c in COL_NUMBERS}
    return {"x1": plate}


__all__ = ["import_varioskan_layout", "has_filled_layout"]
