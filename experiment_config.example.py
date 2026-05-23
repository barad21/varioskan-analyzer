"""
Experiment Configuration -- EXAMPLE TEMPLATE
=============================================

This file is normally **auto-generated** by the Varioskan Analyzer GUI every
time you click "Run analysis" on any of the analysis pages. You should NOT
need to edit it by hand under normal use; the GUI maintains it for you.

It is shipped here only so you can:
  1. See what fields the analysis scripts expect, and
  2. Run the analysis scripts headlessly (without the GUI) by copying this
     file to ``experiment_config.py`` and filling in the placeholders.

Layout
------
SECTION 1: INSTRUMENT CONSTANTS  -- Varioskan plate geometry. Do NOT edit.
SECTION 2: EXPERIMENT-SPECIFIC   -- file paths, plate layouts, plot toggles.
                                    UPDATE EVERY TIME NEW DATA ARRIVES.
"""

import os

# ======================================================================
# SECTION 1: INSTRUMENT CONSTANTS  (do NOT edit)
# ======================================================================

# Folder containing the Varioskan .xls files. The GUI fills this in; if the
# saved path no longer exists (e.g. config copied to another machine), the
# scripts fall back to the parent of this file's folder.
_GUI_DATA_DIR = ""
if _GUI_DATA_DIR and os.path.isdir(_GUI_DATA_DIR):
    DATA_DIR = _GUI_DATA_DIR
else:
    DATA_DIR = os.path.dirname(os.path.abspath(__file__))

# Where analysis scripts write their result files (Excel + PNG plots).
_GUI_OUTPUT_DIR = ""
if _GUI_OUTPUT_DIR:
    try:
        os.makedirs(_GUI_OUTPUT_DIR, exist_ok=True)
    except OSError:
        pass
    OUTPUT_DIR = _GUI_OUTPUT_DIR if os.path.isdir(_GUI_OUTPUT_DIR) else DATA_DIR
else:
    OUTPUT_DIR = DATA_DIR

ROW_OFFSETS = {"A": 1, "B": 2, "C": 3, "D": 4, "E": 5, "F": 6, "G": 7, "H": 8}
PHOTOMETRIC_ROW_BASE = 16

MATERIAL_CONC_COLUMNS = {2: 0, 3: 16, 4: 32, 5: 64, 6: 128, 7: 256, 8: 512, 9: 1024}
CONCENTRATIONS = [16, 32, 64, 128, 256, 512, 1024]
CONCENTRATIONS_WITH_MHB = [0, 16, 32, 64, 128, 256, 512, 1024]

ECOLI_CONC_COLUMNS = {4: 16, 5: 32, 6: 64, 7: 128, 8: 256, 9: 512, 10: 1024}
ECOLI_MHB_COL = 2
ECOLI_NT_COL = 3


# ======================================================================
# SECTION 2: EXPERIMENT-SPECIFIC  (update for each dataset)
# ======================================================================
#
# MATERIAL_PLATES describes every plate you measured. The GUI builds this
# from the interactive 96-well plate editor; for headless use, fill it in
# manually. ``wells`` is the canonical per-well layout used by the
# fluorimetric / luminometric pipelines; ``materials`` is a legacy convenience
# mapping kept for the MIC pipeline.
#
# Example (one plate, one material with a 6-point dose response in column 2):
#
#   "x1": {
#       "file": "Materyal 0h incubation 1 OD600 ... .xls",
#       "wells": [
#           {"well": "B2", "row": "B", "col": 2, "material": "CQD",   "concentration": 1000},
#           {"well": "C2", "row": "C", "col": 2, "material": "CQD",   "concentration":  500},
#           {"well": "D2", "row": "D", "col": 2, "material": "CQD",   "concentration":  250},
#           {"well": "E2", "row": "E", "col": 2, "material": "CQD",   "concentration":  125},
#           {"well": "F2", "row": "F", "col": 2, "material": "CQD",   "concentration":   62.5},
#           {"well": "G2", "row": "G", "col": 2, "material": "CQD",   "concentration":    0},
#       ],
#       "materials": {"B": "CQD"},  # legacy MIC mapping
#   },

MATERIAL_PLATES = {}

MATERIAL_ORDER = []

# Optional named overlay groups for the "plot groups" feature. Each entry is
# {"name": "...", "members": ["material1", "material2", ...]}.
PLOT_GROUPS = []

MIC_CONFIG = {
    "ecoli_plate_file": "",
    "ecoli_plate_sheet": "Data",
    "ecoli_row_map": {2: ("A", "EMPTY"), 3: ("B", "EMPTY"), 4: ("C", "EMPTY"),
                      5: ("D", "EMPTY"), 6: ("E", "EMPTY"), 7: ("F", "EMPTY"),
                      8: ("G", "EMPTY"), 9: ("H", "EMPTY")},
    "material_od_files": {},
    "output_prefix": "E.coli_MIC_QD_Calculated",
    "plots": {
        "per_material_dose_response": True,
        "combined_dose_response": True,
        "per_material_pct_growth": False,
        "combined_pct_growth": False,
        "heatmap": True,
        "plot_groups": True,
    },
}

FLUORIMETRIC_CONFIG = {
    "emission_files": {},
    "excitation_wl": None,    # None = auto-read from the file's Steps_Data sheet
    "emission_start": None,
    "emission_end": None,
    "emission_step": None,
    # peak_search_min_wl: lowest wavelength (nm) the script will look at when
    # finding each spectrum's peak. Anything below this is treated as
    # stray-light / Raman scatter. None = auto (excitation_wl + 70 nm).
    "peak_search_min_wl": None,
    "peak_search_max_wl": None,
    # subtract_blank_concentration: when set to a numeric concentration
    # (typically 0), the spectrum at that concentration is subtracted from
    # every other concentration of the same material before peak detection
    # and plotting. None = off.
    "subtract_blank_concentration": None,
    "output_prefix": "Fluorimetric_QD_Analysis",
    "plots": {
        "per_material_spectra": True,
        "per_material_normalized": True,
        "combined_overview": False,
        "concentration_response": True,
        "per_material_concentration_response": False,
        "plot_groups": True,
    },
}

LUMINOMETRIC_CONFIG = {
    "emission_files": {},
    "emission_start": None,
    "emission_end": None,
    "emission_step": None,
    "integration_time_ms": None,
    "peak_search_min_wl": None,
    "peak_search_max_wl": None,
    "subtract_blank_concentration": None,
    "output_prefix": "Luminometric_QD_Analysis",
    "plots": {
        "per_material_spectra": True,
        "per_material_normalized": True,
        "combined_overview": False,
        "concentration_response": True,
        "per_material_concentration_response": False,
        "plot_groups": True,
    },
}
