"""
xls_string_reader -- minimal BIFF8 string extractor for legacy Excel .xls files.

Why this exists
---------------
The Varioskan / SkanIt instrument exports its results as legacy BIFF8 .xls files.
Modern readers behave inconsistently with these files:

* python-calamine reads numeric cells just fine, but **silently drops every
  string cell**, so sheet titles like ``Sample`` / ``Value`` and well-content
  labels like ``AgInS2_0001 1/1`` never appear in the resulting DataFrame.
* xlrd (any version) crashes on these particular files with an
  ``IndexError: array index out of range`` inside ``compdoc._locate_stream``
  because the SkanIt export uses an unusual SAT layout.
* MS Excel blocks the files outright via the FileBlock policy.

The BIFF8 format is well-documented though, so we extract the strings ourselves.
We only care about *string-like* records and the sheet table-of-contents:

    BOUNDSHEET8 (0x0085)  -- sheet name + offset to its BOF
    BOF         (0x0809)  -- start of a sheet substream
    EOF         (0x000A)  -- end of a sheet substream
    SST         (0x00FC)  -- shared string table (may span CONTINUE records)
    CONTINUE    (0x003C)
    LABELSST    (0x00FD)  -- cell whose value is an SST-indexed string
    LABEL       (0x0204)  -- cell whose value is an inline string
    RSTRING     (0x00D6)  -- cell whose value is an inline rich-text string

This is enough to reconstruct the (sheet, row, col) -> str map that the
Varioskan layout / sample-id parsing code needs.

Public API
----------
    read_strings(path)
        -> dict[str, dict[(row, col), str]]

The function is intentionally tolerant: malformed records are skipped rather
than raising, so a corrupted SST never prevents the rest of the file from
being read.
"""

from __future__ import annotations

import struct
from typing import Dict, List, Tuple

import olefile


# ---------------------------------------------------------------- BIFF record IDs
BOF = 0x0809
EOF = 0x000A
BOUNDSHEET = 0x0085
SST = 0x00FC
CONTINUE = 0x003C
LABELSST = 0x00FD
LABEL = 0x0204
RSTRING = 0x00D6


def _iter_records(stream: bytes):
    """Yield (record_id, payload_bytes, file_offset) for every BIFF record."""
    pos = 0
    n = len(stream)
    while pos + 4 <= n:
        rec_id, rec_len = struct.unpack_from("<HH", stream, pos)
        rec_start = pos
        pos += 4
        if pos + rec_len > n:
            break
        payload = stream[pos:pos + rec_len]
        pos += rec_len
        yield rec_id, payload, rec_start


def _parse_unicode_string(buf: bytes, offset: int, cch: int, stream: bytes,
                          continue_offsets: List[int]) -> Tuple[str, int]:
    """
    Decode a BIFF8 XLUnicodeRichExtendedString that begins at ``buf[offset]``
    where ``buf`` is the in-progress concatenation of the SST and any
    CONTINUE payloads. The grbit byte is the first byte at ``offset``.

    ``cch`` is the character count (already known from the cch field that
    immediately precedes ``offset`` in the caller).

    Returns (decoded_str, new_offset).

    Strings may be split across CONTINUE record boundaries, even mid-character
    in uncompressed mode -- in that case the next CONTINUE starts with a fresh
    grbit byte that overrides the compression mode. ``continue_offsets`` is
    the list of byte positions inside ``buf`` at which a CONTINUE payload
    begins (i.e. where the grbit-override convention applies).
    """
    if offset >= len(buf):
        return "", offset

    grbit = buf[offset]
    offset += 1
    is_uncompressed = bool(grbit & 0x01)
    has_far_east = bool(grbit & 0x04)
    has_rich_text = bool(grbit & 0x08)

    c_run = 0
    cb_ext_rst = 0
    if has_rich_text:
        if offset + 2 > len(buf):
            return "", len(buf)
        c_run = struct.unpack_from("<H", buf, offset)[0]
        offset += 2
    if has_far_east:
        if offset + 4 > len(buf):
            return "", len(buf)
        cb_ext_rst = struct.unpack_from("<I", buf, offset)[0]
        offset += 4

    chars: List[str] = []
    remaining = cch
    cont_set = set(continue_offsets)

    while remaining > 0:
        # Consume up to the next CONTINUE boundary in current mode.
        next_boundary = len(buf)
        for co in continue_offsets:
            if co > offset and co < next_boundary:
                next_boundary = co

        if is_uncompressed:
            # 2 bytes per char.
            avail_bytes = next_boundary - offset
            avail_chars = avail_bytes // 2
            take = min(remaining, avail_chars)
            if take > 0:
                chars.append(buf[offset:offset + take * 2].decode(
                    "utf-16-le", errors="replace"))
                offset += take * 2
                remaining -= take

            # Did we land exactly on the boundary, or did one byte spill?
            if offset == next_boundary:
                pass
            elif offset == next_boundary - 1 and remaining > 0:
                # Half a char straddles the CONTINUE -- BIFF says: the next
                # CONTINUE's grbit overrides compression for the rest. The
                # first byte of the following CONTINUE is grbit; the half-
                # char's low byte stays where it is and the high byte comes
                # from after the grbit. To stay simple and tolerant we just
                # skip the dangling low byte.
                offset = next_boundary
        else:
            avail_bytes = next_boundary - offset
            take = min(remaining, avail_bytes)
            if take > 0:
                chars.append(buf[offset:offset + take].decode(
                    "latin-1", errors="replace"))
                offset += take
                remaining -= take

        if remaining > 0:
            # Cross the CONTINUE boundary: pick up the new grbit override.
            if offset in cont_set:
                if offset >= len(buf):
                    break
                new_grbit = buf[offset]
                offset += 1
                is_uncompressed = bool(new_grbit & 0x01)
            else:
                # Out of buffer -- bail.
                break

    if has_rich_text:
        offset += 4 * c_run
    if has_far_east:
        offset += cb_ext_rst

    return "".join(chars), offset


def _parse_short_xl_unicode_string(payload: bytes, offset: int) -> Tuple[str, int]:
    """
    Decode a ShortXLUnicodeString (used by LABEL/RSTRING):
        2 bytes cch, 1 byte grbit, then cch chars.
    Returns (string, new_offset).
    """
    if offset + 3 > len(payload):
        return "", len(payload)
    cch = struct.unpack_from("<H", payload, offset)[0]
    grbit = payload[offset + 2]
    offset += 3
    is_uncompressed = bool(grbit & 0x01)

    if is_uncompressed:
        nbytes = cch * 2
        if offset + nbytes > len(payload):
            nbytes = len(payload) - offset
            nbytes -= nbytes % 2
        s = payload[offset:offset + nbytes].decode("utf-16-le", errors="replace")
        offset += nbytes
    else:
        if offset + cch > len(payload):
            cch = len(payload) - offset
        s = payload[offset:offset + cch].decode("latin-1", errors="replace")
        offset += cch
    return s, offset


def _read_workbook_stream(path: str) -> bytes:
    """Pull the 'Workbook' (or legacy 'Book') stream out of the OLE container."""
    ole = olefile.OleFileIO(path)
    try:
        for sname in (["Workbook"], ["Book"]):
            if ole.exists(sname):
                with ole.openstream(sname) as fh:
                    return fh.read()
        raise ValueError(f"No Workbook stream found in {path!r}")
    finally:
        ole.close()


def _build_sst(stream: bytes) -> List[str]:
    """Locate the SST record + any trailing CONTINUE records and decode all strings."""
    # First pass: find SST and the CONTINUE records that immediately follow it.
    sst_payload = b""
    continue_offsets: List[int] = []
    sst_started = False
    sst_done = False
    after_sst_buf = bytearray()
    cumulative_offset = 0

    cstUnique = 0

    for rec_id, payload, _ in _iter_records(stream):
        if rec_id == SST and not sst_started:
            sst_started = True
            if len(payload) < 8:
                return []
            cstUnique = struct.unpack_from("<I", payload, 4)[0]
            after_sst_buf += payload[8:]      # skip cstTotal + cstUnique header
            cumulative_offset = 8
            continue
        if sst_started and not sst_done:
            if rec_id == CONTINUE:
                continue_offsets.append(len(after_sst_buf))
                after_sst_buf += payload
            else:
                sst_done = True
        if sst_done:
            break

    if not sst_started:
        return []

    buf = bytes(after_sst_buf)
    strings: List[str] = []
    offset = 0
    cont_set = continue_offsets[:]

    for _ in range(cstUnique):
        if offset + 2 > len(buf):
            break
        cch = struct.unpack_from("<H", buf, offset)[0]
        offset += 2
        s, offset = _parse_unicode_string(buf, offset, cch, buf, cont_set)
        strings.append(s)

    return strings


def _scan_records(stream: bytes):
    """
    Yield ('boundsheet', name, bof_offset)
       or ('cell', sheet_idx, row, col, value)
    so the caller can group cell strings under the correct sheet.
    """
    sheets: List[Tuple[str, int]] = []
    cell_records: List[Tuple[int, int, int, int]] = []

    # First pass: discover BOUNDSHEETs to map BOF offsets to sheet names.
    for rec_id, payload, _ in _iter_records(stream):
        if rec_id == BOUNDSHEET and len(payload) >= 8:
            bof_off = struct.unpack_from("<I", payload, 0)[0]
            cch = payload[6]
            grbit = payload[7]
            is_uncompressed = bool(grbit & 0x01)
            if is_uncompressed:
                name = payload[8:8 + cch * 2].decode("utf-16-le", errors="replace")
            else:
                name = payload[8:8 + cch].decode("latin-1", errors="replace")
            sheets.append((name, bof_off))
    return sheets


def _sheet_for_offset(sheets_sorted: List[Tuple[str, int]], rec_off: int) -> str:
    """Return the sheet whose BOF offset is the largest one <= rec_off."""
    chosen = ""
    for name, bof in sheets_sorted:
        if bof <= rec_off:
            chosen = name
        else:
            break
    return chosen


def read_strings(path: str) -> Dict[str, Dict[Tuple[int, int], str]]:
    """
    Extract all string cells from a BIFF8 .xls file.

    Returns a dict ``{sheet_name: {(row, col): "text", ...}, ...}``
    where row/col are 0-indexed. Sheets without any string cells are still
    present in the result (with an empty inner dict) so callers can iterate
    over the full sheet list reported by the file.
    """
    stream = _read_workbook_stream(path)
    sheets = sorted(_scan_records(stream), key=lambda kv: kv[1])
    sst = _build_sst(stream)

    result: Dict[str, Dict[Tuple[int, int], str]] = {name: {} for name, _ in sheets}

    for rec_id, payload, rec_off in _iter_records(stream):
        if rec_id not in (LABELSST, LABEL, RSTRING):
            continue
        if len(payload) < 6:
            continue

        row, col = struct.unpack_from("<HH", payload, 0)

        if rec_id == LABELSST:
            if len(payload) < 10:
                continue
            isst = struct.unpack_from("<I", payload, 6)[0]
            if 0 <= isst < len(sst):
                value = sst[isst]
            else:
                continue
        else:
            value, _ = _parse_short_xl_unicode_string(payload, 6)

        if not value:
            continue
        sheet = _sheet_for_offset(sheets, rec_off)
        if not sheet:
            continue
        result.setdefault(sheet, {})[(row, col)] = value

    return result


# ---------------------------------------------------------------- DataFrame helper
def merge_strings_into_dataframe(df, strings_for_sheet):
    """
    Overlay string cells (from ``read_strings``) onto a calamine-produced
    DataFrame in-place. Missing/empty cells in ``df`` are filled with the
    string value.

    Parameters
    ----------
    df : pandas.DataFrame
        DataFrame produced by ``pd.read_excel(..., engine='calamine', header=None)``.
    strings_for_sheet : dict[(row, col), str]
        Output of ``read_strings(path)[sheet_name]``.

    Returns
    -------
    pandas.DataFrame
        The same DataFrame (mutated) with string cells filled in.
    """
    import pandas as pd

    if df is None or df.empty or not strings_for_sheet:
        return df

    n_rows, n_cols = df.shape
    max_col = max((c for (_, c) in strings_for_sheet.keys()), default=-1)
    if max_col >= n_cols:
        for new_c in range(n_cols, max_col + 1):
            df[new_c] = None

    max_row = max((r for (r, _) in strings_for_sheet.keys()), default=-1)
    if max_row >= n_rows:
        new_index = list(df.index) + list(range(n_rows, max_row + 1))
        df = df.reindex(new_index)

    # Any column that will receive a string gets cast to object first; this
    # avoids the pandas FutureWarning that fires when text is written into a
    # float64 column (calamine's default for numeric-only columns).
    cast_map = {c: object for (_, c) in strings_for_sheet.keys()
                if c < df.shape[1] and df.dtypes.iloc[c] != object}
    if cast_map:
        df = df.astype(cast_map)

    for (r, c), s in strings_for_sheet.items():
        try:
            existing = df.iat[r, c]
        except IndexError:
            continue
        if pd.isna(existing) or existing == "" or existing is None:
            df.iat[r, c] = s

    return df


__all__ = ["read_strings", "merge_strings_into_dataframe"]
