"""
varioskan_xls_reader -- unified reader for SkanIt-exported BIFF8 .xls files.

The Varioskan / SkanIt instrument exports legacy .xls files where:

  * numeric cells are read correctly by ``python-calamine`` (the engine pandas
    uses by default), but
  * every string cell is silently dropped, so labels like ``Sample`` /
    ``PCA1_0001 1/8`` / row letters ``A``..``H`` never reach the DataFrame.

``xlrd`` cannot open these files at all (raises ``IndexError`` inside
``compdoc._locate_stream``), and Excel blocks them via Office FileBlock.

The fix this module provides: keep using calamine for the numbers, but
overlay the strings extracted by our pure-Python BIFF8 reader (see
``xls_string_reader.read_strings``). The result is a DataFrame that
contains *both* the numeric measurements and the string labels at the
correct cell coordinates, so existing analysis code keeps working unchanged.

Public API
----------
    read_sheet(path, sheet_name) -> pandas.DataFrame
    read_all_sheets(path)        -> dict[str, pandas.DataFrame]
    list_sheets(path)            -> list[str]
"""

from __future__ import annotations

import os
from typing import Dict, List, Optional

import pandas as pd

from .xls_string_reader import read_strings, merge_strings_into_dataframe


def list_sheets(path: str) -> List[str]:
    """Return the sheet names found in the file (in workbook order)."""
    xls = pd.ExcelFile(path, engine="calamine")
    return list(xls.sheet_names)


def _read_sheet_calamine(path: str, sheet_name: str) -> pd.DataFrame:
    """Read numeric data via calamine. Strings appear as NaN here."""
    return pd.read_excel(path, sheet_name=sheet_name, header=None, engine="calamine")


def read_sheet(path: str, sheet_name: str,
               strings_cache: Optional[Dict[str, Dict]] = None) -> pd.DataFrame:
    """
    Read one sheet from a Varioskan .xls and return a DataFrame that contains
    both numeric values (from calamine) and string labels (from our BIFF8
    string extractor).

    Parameters
    ----------
    path : str
        Path to the .xls file.
    sheet_name : str
        Name of the sheet to read.
    strings_cache : dict, optional
        If you already called ``read_strings(path)`` for the same file, pass
        the result here to avoid re-parsing the workbook stream.
    """
    df = _read_sheet_calamine(path, sheet_name)
    if df is None or df.empty:
        return df

    if strings_cache is None:
        strings_cache = read_strings(path)

    sheet_strings = strings_cache.get(sheet_name, {})
    if sheet_strings:
        df = merge_strings_into_dataframe(df, sheet_strings)
    return df


def read_all_sheets(path: str) -> Dict[str, pd.DataFrame]:
    """
    Read every sheet from the file and return ``{sheet_name: DataFrame}``.
    The string table is decoded once and reused across sheets.
    """
    if not os.path.isfile(path):
        raise FileNotFoundError(path)
    strings = read_strings(path)
    out: Dict[str, pd.DataFrame] = {}
    for sheet in list_sheets(path):
        out[sheet] = read_sheet(path, sheet, strings_cache=strings)
    return out


__all__ = ["read_sheet", "read_all_sheets", "list_sheets"]
