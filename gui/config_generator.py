"""
Generates experiment_config.py from the GUI plate layout and analysis settings.
"""

import os
import json
from datetime import datetime

ROW_LETTERS = list("ABCDEFGH")


# ---------------------------------------------------------------- Plot defaults
# Default plot toggles for fluorimetric and luminometric analyses. They share
# the same set because both deal with emission spectra. Each key controls
# whether one specific plot type is generated.
DEFAULT_EMISSION_PLOTS = {
    # One PNG per material with all of its concentrations overlaid.
    "per_material_spectra": True,
    # Same as above but with each spectrum normalized so peak intensity = 1.0;
    # makes spectral *shape* easy to compare across concentrations.
    "per_material_normalized": True,
    # Single multi-row PNG containing every material -- the legacy default,
    # kept available for users who like the bird's-eye view.
    "combined_overview": False,
    # Peak intensity & AUC vs. concentration scatter, only meaningful when
    # at least one material has more than one concentration.
    "concentration_response": True,
    # One PNG per multi-conc material with its own peak/AUC vs. conc charts.
    "per_material_concentration_response": False,
}

DEFAULT_MIC_PLOTS = {
    # 4PL dose-response curve, one PNG per material (current default).
    "per_material_dose_response": True,
    # Single overlay of every material's dose-response curve.
    "combined_dose_response": True,
    # Raw % growth vs. concentration without the 4PL fit, one PNG per material.
    "per_material_pct_growth": False,
    # Raw % growth overlay of every material in one figure.
    "combined_pct_growth": False,
    # NetGrowth heatmap (rows = materials, cols = concentrations).
    "heatmap": False,
    # One PNG per user-defined PLOT_GROUP overlaying every member's curve.
    # Useful for comparing related materials (e.g. doping variants of the
    # same QD) without dragging in the rest of the dataset.
    "plot_groups": True,
}

# Plot-group support is shared across all three analyses; we add the toggle
# to the emission defaults too. Falls through harmlessly (no PLOT_GROUPS = no
# extra plots).
DEFAULT_EMISSION_PLOTS["plot_groups"] = True


def layout_to_material_plates(layout: dict) -> dict:
    """
    Convert the per-well plate layout JSON into the ``MATERIAL_PLATES`` format
    consumed by the analysis scripts.

    Two views of the same data are emitted side-by-side so each script can
    pick whichever shape is most convenient:

    ``materials``
        Legacy view: ``{material_name: [row_letters]}``. Used by
        ``mic_analysis.py``, which assumes a fixed concentration-per-column
        mapping (cols 2..9 = 0/16/32/.../1024 µg/mL).

    ``wells``
        New, layout-driven view: a list of one dict per annotated well,
        ``[{"well": "B2", "row": "B", "col": 2, "material": "PCA1",
        "concentration": 1.0}, ...]``. Used by the fluorimetric and
        luminometric analyses, which can group replicates by the actual
        ``(material, concentration)`` defined in the plate editor instead
        of guessing based on column index.

    Wells outside columns 2..9 are still kept in ``wells`` (so spectra-only
    workflows that use cols 1..12 are supported) but the legacy
    ``materials`` mapping continues to ignore them, matching the old
    behaviour MIC analysis depends on.
    """
    plates_config = {}
    for plate_key, wells in layout.get("plates", {}).items():
        mat_rows = {}  # material -> set of row letters (legacy view, cols 2..9)
        well_entries = []  # full per-well list (any column)

        for well_id, info in wells.items():
            mat = (info.get("material") or "").strip()
            if not mat:
                continue
            row_letter = well_id[0]
            try:
                col = int(well_id[1:])
            except ValueError:
                continue

            try:
                conc = float(info.get("concentration", 0) or 0)
            except (TypeError, ValueError):
                conc = 0.0

            well_entries.append({
                "well": well_id,
                "row": row_letter,
                "col": col,
                "material": mat,
                "concentration": conc,
                "content": info.get("content", "Material Only"),
            })

            if 2 <= col <= 9:
                mat_rows.setdefault(mat, set()).add(row_letter)

        if mat_rows or well_entries:
            materials = {
                mat: sorted(rows, key=lambda r: ROW_LETTERS.index(r))
                for mat, rows in mat_rows.items()
            }
            # Sort wells deterministically: row letter then column number.
            well_entries.sort(key=lambda w: (ROW_LETTERS.index(w["row"]), w["col"]))
            plates_config[plate_key] = {
                "materials": materials,
                "wells": well_entries,
            }

    return plates_config


def derive_ecoli_row_map(layout: dict) -> dict:
    """
    Derive the E. coli plate row mapping from the plate layout.

    For MIC analysis, the E. coli plate has bacteria treated with each material.
    The row map tells which Data-sheet row index corresponds to which material.

    Standard E. coli plate layout: rows 2-9 in the Data sheet = rows A-H on plate.
    """
    # Collect all unique materials across all plates
    all_materials = set()
    for plate_key, wells in layout.get("plates", {}).items():
        for well_id, info in wells.items():
            mat = info.get("material", "").strip()
            if mat:
                all_materials.add(mat)

    # The E. coli plate row map uses Data sheet row indices 2-9 (A-H).
    # We can't auto-detect which row has which material on the E. coli plate
    # (that depends on the physical plate setup), so we provide a template
    # with all materials listed, that the user can adjust.
    ecoli_map = {}
    for i, letter in enumerate(ROW_LETTERS):
        row_idx = i + 2  # Data sheet row index (A=2, B=3, ..., H=9)
        ecoli_map[row_idx] = (letter, "EMPTY")
    return ecoli_map


def extract_material_order(layout: dict) -> list:
    """Extract unique materials in the order they first appear."""
    seen = []
    for plate_key in sorted(layout.get("plates", {}).keys()):
        wells = layout["plates"][plate_key]
        for row in ROW_LETTERS:
            for col in range(1, 13):
                well_id = f"{row}{col}"
                mat = wells.get(well_id, {}).get("material", "").strip()
                if mat and mat not in seen:
                    seen.append(mat)
    return seen


def generate_config(
    layout: dict,
    data_dir: str,
    mic_settings: dict = None,
    fluor_settings: dict = None,
    lumin_settings: dict = None,
    output_path: str = None,
    output_dir: str = None,
) -> str:
    """
    Generate and write experiment_config.py from the current GUI state.

    Parameters:
        layout: plate layout dict from PlateEditorPage.get_layout()
        data_dir: path to the Varioskan data directory (where input .xls files live)
        mic_settings: MIC-specific settings (ecoli_plate_file, material_od_files, ecoli_row_map)
        fluor_settings: fluorimetric settings (emission_files, scan param overrides)
        lumin_settings: luminometric settings (emission_files, scan param overrides)
        output_path: where to write experiment_config.py (defaults to Scripts/experiment_config.py)
        output_dir: folder where analysis result files (Excel + plots) should be written.
            Pass ``None`` (or an empty string) to fall back to ``data_dir``.

    Returns:
        The path to the written config file.
    """
    if output_path is None:
        scripts_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        output_path = os.path.join(scripts_dir, "experiment_config.py")

    material_plates = layout_to_material_plates(layout)
    material_order = layout.get("material_order", []) or extract_material_order(layout)
    plot_groups_raw = layout.get("plot_groups") or []

    mic = mic_settings or {}
    fluor = fluor_settings or {}
    lumin = lumin_settings or {}

    data_dir_abs = os.path.abspath(data_dir) if data_dir else ""
    data_dir_repr = repr(data_dir_abs)

    output_dir_abs = os.path.abspath(output_dir) if output_dir else ""
    output_dir_repr = repr(output_dir_abs)

    # Format MATERIAL_PLATES dict as Python code
    mp_lines = _format_material_plates(material_plates)
    mo_line = repr(material_order)

    # Format MIC config
    ecoli_row_map = mic.get("ecoli_row_map", derive_ecoli_row_map(layout))
    ecoli_row_map_str = _format_ecoli_row_map(ecoli_row_map)
    mic_od_files = mic.get("material_od_files", {})
    mic_od_str = _format_dict_str(mic_od_files, indent=8)

    # Format fluorimetric config
    fluor_files = fluor.get("emission_files", {})
    fluor_files_str = _format_dict_str(fluor_files, indent=8)

    # Format luminometric config
    lumin_files = lumin.get("emission_files", {})
    lumin_files_str = _format_dict_str(lumin_files, indent=8)

    timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    config_text = f'''"""
Experiment Configuration for Varioskan Analysis Scripts
========================================================
Auto-generated by Varioskan Analyzer GUI on {timestamp}.

This file has two sections:

  1. INSTRUMENT CONSTANTS  -- Varioskan plate geometry, column mappings, etc.
     These never change between experiments. Do NOT edit.

  2. EXPERIMENT-SPECIFIC   -- File paths, plate layouts, material names.
     >>> UPDATE THIS SECTION EVERY TIME NEW DATA ARRIVES. <<<

The analysis scripts (mic_analysis.py, fluorimetric_analysis.py,
luminometric_analysis.py) import everything they need from this file.
"""

import os

# ======================================================================
# SECTION 1: INSTRUMENT CONSTANTS  (do NOT edit)
# ======================================================================

# Set by the GUI to the folder containing the Varioskan .xls files.
# Falls back to the parent of the Scripts/ folder if the saved path no longer exists
# (e.g. config copied to a different machine).
_GUI_DATA_DIR = {data_dir_repr}
if _GUI_DATA_DIR and os.path.isdir(_GUI_DATA_DIR):
    DATA_DIR = _GUI_DATA_DIR
else:
    DATA_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# Folder where analysis scripts write their result files (Excel + PNG plots).
# Selected on each analysis page in the GUI. If unset (or the saved path no
# longer exists), outputs are written next to the input files in DATA_DIR --
# preserving the original behaviour for users who don't pick a custom folder.
_GUI_OUTPUT_DIR = {output_dir_repr}
if _GUI_OUTPUT_DIR:
    # Auto-create the folder if the GUI user typed a name that does not exist
    # yet -- the GUI also calls os.makedirs, but doing it here keeps the config
    # robust when run standalone (e.g. re-running the script after the folder
    # was deleted manually).
    try:
        os.makedirs(_GUI_OUTPUT_DIR, exist_ok=True)
    except OSError:
        pass
    OUTPUT_DIR = _GUI_OUTPUT_DIR if os.path.isdir(_GUI_OUTPUT_DIR) else DATA_DIR
else:
    OUTPUT_DIR = DATA_DIR

ROW_OFFSETS = {{"A": 1, "B": 2, "C": 3, "D": 4, "E": 5, "F": 6, "G": 7, "H": 8}}
PHOTOMETRIC_ROW_BASE = 16

MATERIAL_CONC_COLUMNS = {{2: 0, 3: 16, 4: 32, 5: 64, 6: 128, 7: 256, 8: 512, 9: 1024}}
CONCENTRATIONS = [16, 32, 64, 128, 256, 512, 1024]
CONCENTRATIONS_WITH_MHB = [0, 16, 32, 64, 128, 256, 512, 1024]

ECOLI_CONC_COLUMNS = {{4: 16, 5: 32, 6: 64, 7: 128, 8: 256, 9: 512, 10: 1024}}
ECOLI_MHB_COL = 2
ECOLI_NT_COL = 3


# ======================================================================
# SECTION 2: EXPERIMENT-SPECIFIC  (update for each dataset)
# ======================================================================

MATERIAL_PLATES = {mp_lines}

MATERIAL_ORDER = {mo_line}

PLOT_GROUPS = {_format_plot_groups(plot_groups_raw)}

MIC_CONFIG = {{
    "ecoli_plate_file": {repr(mic.get("ecoli_plate_file", ""))},
    "ecoli_plate_sheet": "Data",
    "ecoli_row_map": {ecoli_row_map_str},
    "material_od_files": {mic_od_str},
    "output_prefix": {repr(mic.get("output_prefix", "E.coli_MIC_QD_Calculated"))},
    "plots": {_format_plots_dict(mic.get("plots"), DEFAULT_MIC_PLOTS)},
}}

FLUORIMETRIC_CONFIG = {{
    "emission_files": {fluor_files_str},
    "excitation_wl": {repr(fluor.get("excitation_wl"))},
    "emission_start": {repr(fluor.get("emission_start"))},
    "emission_end": {repr(fluor.get("emission_end"))},
    "emission_step": {repr(fluor.get("emission_step"))},
    # peak_search_min_wl: lowest wavelength (nm) the script will look at when
    # finding each spectrum's peak. Anything below this is treated as
    # stray-light / Raman scatter. None = auto (excitation_wl + 70 nm).
    "peak_search_min_wl": {repr(fluor.get("peak_search_min_wl"))},
    "peak_search_max_wl": {repr(fluor.get("peak_search_max_wl"))},
    # subtract_blank_concentration: when set to a numeric concentration
    # (typically 0), the spectrum at that concentration is subtracted from
    # every other concentration of the same material before peak detection
    # and plotting. Use this when you have buffer-only wells whose stray
    # light / Raman background dominates the dim sample emission. None = off.
    "subtract_blank_concentration": {repr(fluor.get("subtract_blank_concentration"))},
    "output_prefix": {repr(fluor.get("output_prefix", "Fluorimetric_QD_Analysis"))},
    "plots": {_format_plots_dict(fluor.get("plots"), DEFAULT_EMISSION_PLOTS)},
}}

LUMINOMETRIC_CONFIG = {{
    "emission_files": {lumin_files_str},
    "emission_start": {repr(lumin.get("emission_start"))},
    "emission_end": {repr(lumin.get("emission_end"))},
    "emission_step": {repr(lumin.get("emission_step"))},
    "integration_time_ms": {repr(lumin.get("integration_time_ms"))},
    # peak_search_min_wl / peak_search_max_wl: optional wavelength bounds
    # for peak detection (None = full scan range). Mostly useful when the
    # detector floor at one end of the scan introduces a sharp spike.
    "peak_search_min_wl": {repr(lumin.get("peak_search_min_wl"))},
    "peak_search_max_wl": {repr(lumin.get("peak_search_max_wl"))},
    "subtract_blank_concentration": {repr(lumin.get("subtract_blank_concentration"))},
    "output_prefix": {repr(lumin.get("output_prefix", "Luminometric_QD_Analysis"))},
    "plots": {_format_plots_dict(lumin.get("plots"), DEFAULT_EMISSION_PLOTS)},
}}
'''

    with open(output_path, "w", encoding="utf-8") as f:
        f.write(config_text)

    return output_path


# ---------------------------------------------------------------- Formatters

def _format_material_plates(mp: dict) -> str:
    """Format MATERIAL_PLATES dict as Python code, including both the legacy
    ``materials`` view and the per-well ``wells`` list."""
    if not mp:
        return "{}"
    lines = ["{"]
    for plate_key, plate_cfg in mp.items():
        lines.append(f'    {repr(plate_key)}: {{')
        lines.append('        "materials": {')
        for mat, rows in plate_cfg.get("materials", {}).items():
            lines.append(f'            {repr(mat)}: {repr(rows)},')
        lines.append('        },')
        lines.append('        "wells": [')
        for w in plate_cfg.get("wells", []):
            # One well per line for readability.
            lines.append(
                f'            {{"well": {repr(w["well"])}, '
                f'"row": {repr(w["row"])}, "col": {w["col"]}, '
                f'"material": {repr(w["material"])}, '
                f'"concentration": {w["concentration"]!r}, '
                f'"content": {repr(w.get("content", "Material Only"))}}},'
            )
        lines.append('        ],')
        lines.append('    },')
    lines.append("}")
    return "\n".join(lines)


def _format_ecoli_row_map(row_map: dict) -> str:
    """Format the E. coli row map dict."""
    lines = ["{"]
    for row_idx in sorted(row_map.keys()):
        letter, mat = row_map[row_idx]
        lines.append(f'        {row_idx}: ({repr(letter)}, {repr(mat)}),')
    lines.append("    }")
    return "\n".join(lines)


def _format_plots_dict(user: dict | None, defaults: dict) -> str:
    """
    Render a plots dict (boolean toggles) as inline Python code, taking
    ``defaults`` as the baseline and overlaying any user-supplied overrides.
    Always emits all known keys so analysis scripts can read them with
    ``.get(key, default)`` confidently.
    """
    merged = dict(defaults)
    if user:
        for k, v in user.items():
            merged[k] = bool(v)
    parts = [f"{repr(k)}: {repr(v)}" for k, v in merged.items()]
    return "{" + ", ".join(parts) + "}"


def _format_plot_groups(groups) -> str:
    """Render the user-defined PLOT_GROUPS list as inline Python code.

    Output shape: ``[{"name": "...", "members": [...]}, ...]``. Empty input
    becomes ``[]``. Used by the analysis scripts to produce one combined PNG
    per group when the ``plot_groups`` plot toggle is enabled.
    """
    if not groups:
        return "[]"
    lines = ["["]
    for g in groups:
        name = g.get("name") if isinstance(g, dict) else None
        members = g.get("members") if isinstance(g, dict) else None
        if not name or not members:
            continue
        members_repr = ", ".join(repr(m) for m in members)
        lines.append(
            f"    {{\"name\": {repr(name)}, \"members\": [{members_repr}]}},"
        )
    lines.append("]")
    return "\n".join(lines)


def _format_dict_str(d: dict, indent: int = 8) -> str:
    """Format a simple dict as Python code."""
    if not d:
        return "{}"
    pad = " " * indent
    lines = ["{"]
    for k, v in d.items():
        lines.append(f'{pad}{repr(k)}: {repr(v)},')
    lines.append(" " * (indent - 4) + "}")
    return "\n".join(lines)
