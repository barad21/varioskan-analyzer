"""
Luminometric Emission Spectrum Analysis
========================================

Analyzes luminescence emission spectra from a Varioskan plate reader.
Unlike fluorimetric measurements, luminometric scanning records light emitted
by the sample without an external excitation source (chemiluminescence,
phosphorescence or delayed luminescence).

Workflow
--------
1. Read scan parameters (emission range, step, integration time) from the
   first input file's ``Steps_Data`` sheet, with optional overrides from
   ``experiment_config.LUMINOMETRIC_CONFIG``.
2. Parse every wavelength block of ``LU_Scanning1`` and record the value at
   every well as ``(row_letter, col) -> intensity``. Row letters are anchored
   by the column-0 labels recovered via the BIFF8 string overlay
   (``gui.varioskan_xls_reader``), so files where rows A or H are blank still
   line up correctly.
3. Look up each annotated well in ``MATERIAL_PLATES[plate]["wells"]`` (the
   per-well layout written by the GUI). Replicate wells -- same
   ``(material, concentration)`` -- are averaged.
4. For every (material, concentration) pair compute the emission peak
   wavelength, peak intensity and FWHM, and the integrated AUC. If a material
   has more than one concentration, also report the concentration-response.
5. Generate emission-spectra and concentration-response plots, then write a
   multi-sheet Excel report.

What this script intentionally does NOT do
------------------------------------------
* No MHB / blank subtraction. Pure broth doesn't luminesce in a meaningful
  way, so subtracting an "MHB only" well would only add noise. Use the MIC
  analysis script for OD600-based bacterial-growth experiments where
  background subtraction is appropriate.
* No assumption that columns 2..9 map to concentrations 0/16/32/.../1024;
  concentrations come from the plate editor.

All experiment-specific settings are imported from ``experiment_config.py``.
"""

import pandas as pd
import numpy as np
import os
import warnings
from datetime import datetime
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

warnings.filterwarnings("ignore")

from experiment_config import (
    DATA_DIR,
    OUTPUT_DIR,
    MATERIAL_PLATES,
    MATERIAL_ORDER,
    LUMINOMETRIC_CONFIG,
)

try:
    from experiment_config import PLOT_GROUPS  # type: ignore
except ImportError:
    PLOT_GROUPS = []

TIMESTAMP = datetime.now()
TIMESTAMP_STR = TIMESTAMP.strftime("%Y-%m-%d %H:%M:%S")
TIMESTAMP_FILE = TIMESTAMP.strftime("%d.%m.%y")

ROW_LETTERS = ["A", "B", "C", "D", "E", "F", "G", "H"]


# ============================================================
# HELPER: Auto-read scan parameters
# ============================================================
def read_scan_params(fpath):
    """Read luminometric scan parameters from the Steps_Data sheet.

    Varioskan luminometric Steps_Data layout (column index 5):
      Row 18 = integration time (ms)
      Row 20 = emission start wavelength (nm)
      Row 21 = emission end wavelength (nm, inclusive)
      Row 22 = emission step (nm)
    """
    xls = pd.ExcelFile(fpath, engine="calamine")
    df = pd.read_excel(xls, sheet_name="Steps_Data", header=None)
    integration_time = int(df.iloc[18, 5])
    em_start = int(df.iloc[20, 5])
    em_end = int(df.iloc[21, 5])
    em_step = int(df.iloc[22, 5])
    wavelengths = list(range(em_start, em_end + 1, em_step))
    return em_start, em_end, em_step, integration_time, wavelengths


# ============================================================
# 1. PARSE LUMINOMETRIC EMISSION DATA
# ============================================================
print("=" * 100)
print("STEP 1: Parsing luminometric emission data")
print("=" * 100)

emission_files = {
    plate_key: os.path.join(DATA_DIR, fname)
    for plate_key, fname in LUMINOMETRIC_CONFIG["emission_files"].items()
}
if not emission_files:
    raise SystemExit(
        "No luminometric input files configured. Use the GUI to assign a "
        "Varioskan .xls file to each imported plate, then re-run the analysis."
    )

first_file = next(iter(emission_files.values()))
auto_start, auto_end, auto_step, auto_int, auto_wls = read_scan_params(first_file)

EMISSION_START = LUMINOMETRIC_CONFIG.get("emission_start") or auto_start
EMISSION_END = LUMINOMETRIC_CONFIG.get("emission_end") or auto_end
EMISSION_STEP = LUMINOMETRIC_CONFIG.get("emission_step") or auto_step
INTEGRATION_TIME = LUMINOMETRIC_CONFIG.get("integration_time_ms") or auto_int

if LUMINOMETRIC_CONFIG.get("emission_start") or LUMINOMETRIC_CONFIG.get("emission_step"):
    WAVELENGTHS = list(range(EMISSION_START, EMISSION_END + 1, EMISSION_STEP))
else:
    WAVELENGTHS = auto_wls

N_WAVELENGTHS = len(WAVELENGTHS)
print(f"  Scan parameters: Em={EMISSION_START}-{WAVELENGTHS[-1]} nm, "
      f"step={EMISSION_STEP} nm ({N_WAVELENGTHS} points), "
      f"integration={INTEGRATION_TIME} ms")


# ------------------------------------------------------ Peak search window
#
# Luminometric scans don't have an excitation light to scatter, so the
# stray-light / Raman concerns are far weaker than for fluorimetry.
# Still, the dark-current floor at the very ends of the scan can produce
# spurious sharp peaks if a single point happens to be elevated, so we
# expose the same configurable peak-search window for parity with the
# fluorimetric pipeline. By default the entire scan range is used.
PEAK_SEARCH_MIN_WL = LUMINOMETRIC_CONFIG.get("peak_search_min_wl") or WAVELENGTHS[0]
PEAK_SEARCH_MAX_WL = LUMINOMETRIC_CONFIG.get("peak_search_max_wl") or WAVELENGTHS[-1]

PEAK_IDX_LO = next((i for i, wl in enumerate(WAVELENGTHS)
                    if wl >= PEAK_SEARCH_MIN_WL), 0)
PEAK_IDX_HI = next((i for i in range(len(WAVELENGTHS) - 1, -1, -1)
                    if WAVELENGTHS[i] <= PEAK_SEARCH_MAX_WL), len(WAVELENGTHS) - 1)
if PEAK_IDX_LO > PEAK_IDX_HI:
    PEAK_IDX_LO, PEAK_IDX_HI = 0, len(WAVELENGTHS) - 1
PEAK_SEARCH_RANGE = (WAVELENGTHS[PEAK_IDX_LO], WAVELENGTHS[PEAK_IDX_HI])
if (PEAK_SEARCH_RANGE[0] != WAVELENGTHS[0]
        or PEAK_SEARCH_RANGE[1] != WAVELENGTHS[-1]):
    print(f"  Peak search window: {PEAK_SEARCH_RANGE[0]}-"
          f"{PEAK_SEARCH_RANGE[1]} nm")


def _argmax_in_window(arr):
    """Return the index of the maximum of ``arr`` within the peak-search
    window, or ``-1`` if every value in that window is NaN."""
    a = np.asarray(arr, dtype=float)
    sliced = a[PEAK_IDX_LO:PEAK_IDX_HI + 1]
    if np.all(np.isnan(sliced)):
        return -1
    return PEAK_IDX_LO + int(np.nanargmax(sliced))


# ------------------------------------------------------ Sheet parsing helpers
def _row_letter_at(df, row_idx):
    if row_idx < 0 or row_idx >= len(df):
        return None
    v = df.iloc[row_idx, 0] if df.shape[1] > 0 else None
    if v is None or (isinstance(v, float) and pd.isna(v)):
        return None
    s = str(v).strip().upper()
    return s if s in ROW_LETTERS else None


def _locate_data_rows(df, h_row):
    """Anchor A..H rows after a column-header row using column-0 row letters
    (made visible by the BIFF8 string overlay)."""
    mapping = {}
    for off in range(1, 12):
        idx = h_row + off
        if idx >= len(df):
            break
        letter = _row_letter_at(df, idx)
        if letter is not None:
            mapping[letter] = idx
            if letter == "H":
                break
    if mapping:
        return mapping
    return {ROW_LETTERS[i]: h_row + 1 + i for i in range(8)}


def parse_lu_scanning(fpath):
    """Parse the ``LU_Scanning1`` sheet of a Varioskan luminometric file.

    Returns ``{wavelength_nm: {(row_letter, col): intensity}}`` -- a direct
    well-to-value map for every well that has a numeric reading.
    """
    try:
        from gui.varioskan_xls_reader import read_sheet as _read_with_strings
        df = _read_with_strings(fpath, "LU_Scanning1")
    except Exception:
        xls = pd.ExcelFile(fpath, engine="calamine")
        df = pd.read_excel(xls, sheet_name="LU_Scanning1", header=None)

    header_rows = []
    for r in range(len(df)):
        try:
            v1 = float(df.iloc[r, 1]) if pd.notna(df.iloc[r, 1]) else None
            v12 = float(df.iloc[r, 12]) if pd.notna(df.iloc[r, 12]) else None
        except (TypeError, ValueError):
            continue
        if v1 == 1.0 and v12 == 12.0:
            header_rows.append(r)

    data_headers = header_rows[1::2]
    if len(data_headers) != N_WAVELENGTHS:
        print(f"  WARNING: expected {N_WAVELENGTHS} wavelength blocks, "
              f"found {len(data_headers)}; using whichever count is smaller.")

    n_blocks = min(len(data_headers), N_WAVELENGTHS)
    n_cols = df.shape[1]

    wl_data = {}
    for i in range(n_blocks):
        h_row = data_headers[i]
        wl = WAVELENGTHS[i]
        row_map = _locate_data_rows(df, h_row)
        well_values = {}
        for letter, row_idx in row_map.items():
            if row_idx >= len(df):
                continue
            for col in range(1, min(13, n_cols)):
                val = df.iloc[row_idx, col]
                if pd.notna(val):
                    try:
                        well_values[(letter, col)] = float(val)
                    except (TypeError, ValueError):
                        pass
        wl_data[wl] = well_values

    return wl_data


parsed_data = {}
for plate_key, fpath in emission_files.items():
    print(f"  Parsing {plate_key}: {os.path.basename(fpath)}")
    parsed_data[plate_key] = parse_lu_scanning(fpath)
    print(f"    Parsed {len(parsed_data[plate_key])} wavelength blocks")


# ============================================================
# 2. GROUP REPLICATES BY (MATERIAL, CONCENTRATION)
# ============================================================
print("\n" + "=" * 100)
print("STEP 2: Grouping wells by material and concentration")
print("=" * 100)


def _wells_iter(plate_cfg):
    """Yield ``(well_id, row, col, material, concentration)`` for each
    annotated well, with a fallback for the legacy ``materials``-only format."""
    wells = plate_cfg.get("wells")
    if wells:
        for w in wells:
            yield (w["well"], w["row"], w["col"], w["material"],
                   float(w.get("concentration", 0)))
        return
    legacy_cols = {2: 0, 3: 16, 4: 32, 5: 64, 6: 128, 7: 256, 8: 512, 9: 1024}
    for mat, rows in plate_cfg.get("materials", {}).items():
        for letter in rows:
            for col, conc in legacy_cols.items():
                yield (f"{letter}{col}", letter, col, mat, float(conc))


spectra_raw = {}
well_counts = {}
# Per-well record so we can dump a RawWellData sheet (helps the user verify
# the GUI plate layout matches what was actually pipetted).
per_well_records = []

for plate_key, plate_cfg in MATERIAL_PLATES.items():
    if plate_key not in parsed_data:
        print(f"  Skipping plate {plate_key!r}: no input file assigned.")
        continue
    plate_wl_data = parsed_data[plate_key]
    for well_id, row_letter, col, material, conc in _wells_iter(plate_cfg):
        key = (material, conc)
        well_counts[key] = well_counts.get(key, 0) + 1
        spectra = spectra_raw.setdefault(key, {wl: [] for wl in WAVELENGTHS})
        well_spectrum = []
        n_finite = 0
        for wl in WAVELENGTHS:
            wl_block = plate_wl_data.get(wl, {})
            v = wl_block.get((row_letter, col))
            if v is not None and not (isinstance(v, float) and np.isnan(v)):
                spectra[wl].append(v)
                well_spectrum.append(v)
                n_finite += 1
            else:
                well_spectrum.append(np.nan)
        per_well_records.append({
            "Plate": plate_key,
            "Well": well_id,
            "Row": row_letter,
            "Col": col,
            "Material": material,
            "Concentration": conc,
            "spectrum": well_spectrum,
            "n_finite": n_finite,
        })

if not spectra_raw:
    raise SystemExit(
        "No annotated wells in MATERIAL_PLATES could be matched to "
        "measurements. Check that the plate layout in the GUI uses the same "
        "well positions as the input files."
    )

# Diagnostic printout: list each annotated well's GUI label so the user can
# spot-check that the plate editor agrees with the physical experiment. An
# inverted concentration-response curve almost always traces back to a
# layout/lab mismatch (e.g. high concentration at the BOTTOM of the plate
# but labeled at the TOP in the GUI), and seeing the labels up front makes
# that easy to catch.
print("\nPer-well GUI labels (sorted by plate, row, col):")
print(f"  {'Plate':10} {'Well':5} {'Material':20} {'Concentration':>14}")
for rec in sorted(per_well_records,
                  key=lambda r: (r["Plate"], r["Row"], r["Col"])):
    print(f"  {rec['Plate']:10} {rec['Well']:5} {rec['Material']:20} "
          f"{rec['Concentration']:>14g}")

spectra_avg = {}
for key, wl_lists in spectra_raw.items():
    means, stds = [], []
    for wl in WAVELENGTHS:
        vals = wl_lists[wl]
        if vals:
            means.append(float(np.mean(vals)))
            stds.append(float(np.std(vals, ddof=1)) if len(vals) > 1 else 0.0)
        else:
            means.append(np.nan)
            stds.append(np.nan)
    spectra_avg[key] = {"mean": means, "std": stds}


# ----------------------------------- Optional buffer-baseline subtraction
# Some experiments have a "0 µg/mL" / blank well at every replicate position
# whose signal is entirely instrument background. Setting
# ``LUMINOMETRIC_CONFIG["subtract_blank_concentration"]`` to a numeric
# concentration tells us to subtract that concentration's averaged
# spectrum from every other concentration of the same material BEFORE
# peak detection and plotting. Off by default.
BLANK_CONC = LUMINOMETRIC_CONFIG.get("subtract_blank_concentration")
if BLANK_CONC is not None:
    try:
        BLANK_CONC = float(BLANK_CONC)
    except (TypeError, ValueError):
        BLANK_CONC = None

if BLANK_CONC is not None:
    print(f"\n  Buffer-baseline subtraction: subtracting "
          f"{BLANK_CONC:g} µg/mL spectrum from every other concentration "
          f"of the same material.")
    blank_means_by_mat = {}
    materials_with_blank = set()
    for (mat, conc), avg in list(spectra_avg.items()):
        if conc == BLANK_CONC:
            blank_means_by_mat[mat] = np.array(avg["mean"], dtype=float)
            materials_with_blank.add(mat)
    if not blank_means_by_mat:
        print(f"  WARNING: subtract_blank_concentration={BLANK_CONC} but no "
              "(material, conc) group matched. Skipping subtraction.")
    else:
        for (mat, conc), avg in list(spectra_avg.items()):
            if conc == BLANK_CONC or mat not in blank_means_by_mat:
                continue
            blank = blank_means_by_mat[mat]
            mean_arr = np.array(avg["mean"], dtype=float)
            avg["mean"] = (mean_arr - blank).tolist()
        for mat in materials_with_blank:
            spectra_avg.pop((mat, BLANK_CONC), None)
        per_well_records = [
            r for r in per_well_records
            if not (r["Concentration"] == BLANK_CONC
                    and r["Material"] in materials_with_blank)
        ]
        for mat in materials_with_blank:
            well_counts.pop((mat, BLANK_CONC), None)
        print(f"  Subtracted blank from {len(blank_means_by_mat)} "
              f"material(s): {sorted(blank_means_by_mat)}")

materials_seen = []
for m in MATERIAL_ORDER:
    if any(k[0] == m for k in spectra_avg) and m not in materials_seen:
        materials_seen.append(m)
for k in spectra_avg:
    if k[0] not in materials_seen:
        materials_seen.append(k[0])

# Concentrations per material, preserving the order they appear on the plate
# (row-major: A2..A9, B2..B9, ...). This means the SpectraWide sheet and
# per-material plot legends follow the user's typed concentration series --
# e.g. typing "1024, 512, ..., 0" in the GUI and applying it left-to-right
# produces an xlsx with columns in that same order.
material_concs = {m: [] for m in materials_seen}
for plate_key, plate_cfg in MATERIAL_PLATES.items():
    for w in plate_cfg.get("wells", []):
        m = w["material"]
        if m not in material_concs:
            continue
        conc = float(w.get("concentration", 0))
        if (m, conc) in spectra_avg and conc not in material_concs[m]:
            material_concs[m].append(conc)
# Defensive fallback for any material that ended up empty (e.g. when the
# wells list is missing): fall back to the legacy ascending order.
for m in materials_seen:
    if not material_concs[m]:
        material_concs[m] = sorted({k[1] for k in spectra_avg if k[0] == m})

for m in materials_seen:
    n_concs = len(material_concs[m])
    n_wells = sum(well_counts.get((m, c), 0) for c in material_concs[m])
    print(f"  {m}: {n_wells} well(s) across {n_concs} concentration(s) "
          f"({material_concs[m]})")


rows_long = []
for (material, conc), avg in spectra_avg.items():
    for i, wl in enumerate(WAVELENGTHS):
        rows_long.append({
            "Material": material,
            "Concentration": conc,
            "Wavelength_nm": wl,
            "MeanIntensity": avg["mean"][i],
            "StdDev": avg["std"][i],
        })
df_spectra = pd.DataFrame(rows_long)
print(f"\n  Combined spectra DataFrame: {df_spectra.shape[0]} rows")


# ============================================================
# 3. PEAK EMISSION ANALYSIS
# ============================================================
print("\n" + "=" * 100)
print("STEP 3: Peak emission analysis")
print("=" * 100)


def estimate_fwhm(wavelengths, intensities):
    int_arr = np.asarray(intensities, dtype=float)
    wl_arr = np.asarray(wavelengths, dtype=float)
    peak_idx = _argmax_in_window(int_arr)
    if peak_idx < 0:
        return np.nan
    peak_val = int_arr[peak_idx]
    if not np.isfinite(peak_val) or peak_val <= 0:
        return np.nan
    half_max = peak_val / 2.0

    left_wl = wl_arr[0]
    for i in range(peak_idx, -1, -1):
        if not np.isfinite(int_arr[i]):
            continue
        if int_arr[i] < half_max:
            if i + 1 <= peak_idx and int_arr[i + 1] != int_arr[i]:
                frac = (half_max - int_arr[i]) / (int_arr[i + 1] - int_arr[i])
                left_wl = wl_arr[i] + frac * (wl_arr[i + 1] - wl_arr[i])
            break

    right_wl = wl_arr[-1]
    for i in range(peak_idx, len(int_arr)):
        if not np.isfinite(int_arr[i]):
            continue
        if int_arr[i] < half_max:
            if i - 1 >= peak_idx and int_arr[i] != int_arr[i - 1]:
                frac = (half_max - int_arr[i - 1]) / (int_arr[i] - int_arr[i - 1])
                right_wl = wl_arr[i - 1] + frac * (wl_arr[i] - wl_arr[i - 1])
            break

    return right_wl - left_wl


peak_results = []
for (material, conc), avg in spectra_avg.items():
    means = np.array(avg["mean"], dtype=float)
    if np.all(np.isnan(means)):
        continue
    peak_idx = _argmax_in_window(means)
    if peak_idx < 0:
        continue
    peak_wl = WAVELENGTHS[peak_idx]
    peak_int = float(means[peak_idx])
    fwhm = estimate_fwhm(WAVELENGTHS, means)
    auc = float(np.trapz(np.nan_to_num(means, nan=0.0), WAVELENGTHS))
    peak_results.append({
        "Material": material,
        "Concentration": conc,
        "PeakWavelength_nm": peak_wl,
        "PeakIntensity": peak_int,
        "FWHM_nm": round(fwhm, 1) if np.isfinite(fwhm) else np.nan,
        "AUC": auc,
        "NumWells": well_counts.get((material, conc), 0),
    })

df_peaks = pd.DataFrame(peak_results).sort_values(
    ["Material", "Concentration"]).reset_index(drop=True)

print("\nPeak Emission Summary:")
if not df_peaks.empty:
    print(df_peaks.to_string(index=False, float_format="%.2f"))
else:
    print("  (no spectra to summarize)")


# Per-well peak summary -- one row per physical well, no averaging. This is
# the easiest sheet to use to verify the GUI layout matches the actual plate.
def _well_peak_metrics(spectrum):
    arr = np.asarray(spectrum, dtype=float)
    pidx = _argmax_in_window(arr)
    if pidx < 0:
        return (np.nan, np.nan, np.nan)
    return (
        float(WAVELENGTHS[pidx]),
        float(arr[pidx]),
        float(np.trapz(np.nan_to_num(arr, nan=0.0), WAVELENGTHS)),
    )


well_peak_rows = []
for rec in per_well_records:
    pwl, pint, auc = _well_peak_metrics(rec["spectrum"])
    well_peak_rows.append({
        "Plate": rec["Plate"],
        "Well": rec["Well"],
        "Row": rec["Row"],
        "Col": rec["Col"],
        "Material": rec["Material"],
        "Concentration": rec["Concentration"],
        "PeakWavelength_nm": pwl,
        "PeakIntensity": pint,
        "AUC": auc,
        "PointsRead": rec["n_finite"],
    })
df_well_peaks = pd.DataFrame(well_peak_rows).sort_values(
    ["Plate", "Row", "Col"]).reset_index(drop=True)

# Sanity check: warn loudly when peak intensity DECREASES with concentration
# for any material -- the canonical fingerprint of a layout/lab mismatch.
inverted_materials = []
for m in materials_seen:
    sub = df_peaks[df_peaks["Material"] == m]
    if len(sub) < 2:
        continue
    sub_sorted = sub.sort_values("Concentration")
    concs_asc = sub_sorted["Concentration"].tolist()
    peaks_asc = sub_sorted["PeakIntensity"].tolist()
    if concs_asc[0] == concs_asc[-1]:
        continue
    p_lo, p_hi = peaks_asc[0], peaks_asc[-1]
    if not (np.isfinite(p_lo) and np.isfinite(p_hi) and p_hi > 0):
        continue
    # >= 20 % drop from lowest-conc peak to highest-conc peak.
    if p_lo > p_hi * 1.20:
        inverted_materials.append((m, concs_asc[0], p_lo,
                                   concs_asc[-1], p_hi))

if inverted_materials:
    print("\n" + "!" * 100)
    print("LAYOUT SANITY WARNING: Concentration-response is INVERTED")
    print("!" * 100)
    for m, c_lo, p_lo, c_hi, p_hi in inverted_materials:
        print(f"  {m}: peak at {c_lo:g} ug/mL = {p_lo:.2f}, "
              f"peak at {c_hi:g} ug/mL = {p_hi:.2f}")
    print("\n  For luminescent samples, peak signal should USUALLY")
    print("  INCREASE with concentration. The opposite trend almost always")
    print("  means one of:")
    print("    1. The plate layout in the GUI does NOT match how the plate")
    print("       was physically pipetted -- e.g. the dilution series runs")
    print("       BOTTOM->TOP in the lab but the GUI was filled TOP->BOTTOM,")
    print("       or it runs RIGHT->LEFT but was filled LEFT->RIGHT.")
    print("       Use the RawWellData sheet (or the 'Per-well GUI labels'")
    print("       printout above) to verify which physical well got which")
    print("       label, then either adjust the GUI labels OR re-fill the")
    print("       concentration series in the OTHER direction.")
    print("    2. The high-concentration wells are quenched (inner filter")
    print("       effect / aggregation-induced quenching).")
    print("    3. The blank/buffer wells were contaminated.")
    print("!" * 100)


# ============================================================
# 4. CONCENTRATION-RESPONSE
# ============================================================
print("\n" + "=" * 100)
print("STEP 4: Concentration-response analysis")
print("=" * 100)

multi_conc_materials = [m for m in materials_seen if len(material_concs[m]) >= 2]

if multi_conc_materials:
    print("\nMaterials with concentration series:")
    for m in multi_conc_materials:
        sub = df_peaks[df_peaks["Material"] == m].sort_values("Concentration")
        print(f"\n  {m}:")
        print(sub[["Concentration", "PeakWavelength_nm",
                   "PeakIntensity", "AUC"]].to_string(index=False, float_format="%.2f"))
else:
    print("\n  No materials had more than one concentration -- skipping "
          "concentration-response section.")


# ============================================================
# 5. PLOTS
# ============================================================
# Plot generation is fully driven by the boolean toggles in
# ``LUMINOMETRIC_CONFIG['plots']``. Each helper below produces one PNG and
# returns its path; helpers are only called when their toggle is on.
print("\n" + "=" * 100)
print("STEP 5: Generating plots")
print("=" * 100)

PLOT_FLAGS = LUMINOMETRIC_CONFIG.get("plots") or {}

_BASE_COLORS = ["#1f77b4", "#ff7f0e", "#2ca02c", "#d62728", "#9467bd",
                "#8c564b", "#e377c2", "#7f7f7f", "#bcbd22", "#17becf",
                "#3498DB", "#E91E63"]


def _color_for_conc(conc, all_concs):
    """Pick a color for ``conc`` consistently across plots by sorting
    ``all_concs`` ascending before indexing -- so the same numeric
    concentration always gets the same color regardless of the order the
    user typed the series in the GUI."""
    sorted_concs = sorted(set(all_concs))
    idx = sorted_concs.index(conc) if conc in sorted_concs else 0
    return _BASE_COLORS[idx % len(_BASE_COLORS)]


def _safe_filename(name):
    return "".join(c if c.isalnum() or c in "._-" else "_" for c in str(name))


generated_plots = []


def plot_per_material_spectra(normalized=False):
    out = []
    for mat in materials_seen:
        concs = material_concs[mat]
        fig, ax = plt.subplots(figsize=(9, 5.5))
        any_drawn = False
        for conc in concs:
            avg = spectra_avg[(mat, conc)]
            means = np.array(avg["mean"], dtype=float)
            stds = np.array(avg["std"], dtype=float)
            if np.all(np.isnan(means)):
                continue
            color = _color_for_conc(conc, concs)
            if normalized:
                peak = np.nanmax(means)
                if not np.isfinite(peak) or peak <= 0:
                    continue
                y = means / peak
                y_err = stds / peak if np.any(np.isfinite(stds)) else None
            else:
                y = means
                y_err = stds
            label = f"{conc:g} \u00b5g/mL" if len(concs) > 1 else f"{mat}"
            ax.plot(WAVELENGTHS, y, color=color, linewidth=1.6, label=label)
            if y_err is not None and np.any(y_err > 0):
                lo = y - np.nan_to_num(y_err)
                hi = y + np.nan_to_num(y_err)
                ax.fill_between(WAVELENGTHS, lo, hi, color=color, alpha=0.15)
            any_drawn = True
        if not any_drawn:
            plt.close(fig)
            continue
        ax.set_xlabel("Emission Wavelength (nm)")
        ax.set_ylabel("Normalized Intensity (peak = 1.0)" if normalized
                      else "Luminescence Intensity (a.u.)")
        title_kind = "Normalized Luminescence" if normalized else "Luminescence Spectrum"
        ax.set_title(f"{mat} - {title_kind}\nIntegration: {INTEGRATION_TIME} ms")
        ax.grid(True, alpha=0.3)
        if len(concs) > 1:
            ax.legend(loc="upper right", fontsize=9, title="Concentration")
        fig.tight_layout()

        suffix = "Normalized" if normalized else "Spectrum"
        path = os.path.join(
            OUTPUT_DIR,
            f"Luminometric_{suffix}_{_safe_filename(mat)}_{TIMESTAMP_FILE}.png",
        )
        fig.savefig(path, dpi=200, bbox_inches="tight")
        plt.close(fig)
        out.append(path)
    return out


def plot_combined_overview():
    if not materials_seen:
        return None
    fig, axes = plt.subplots(len(materials_seen), 1,
                             figsize=(12, 4 * max(1, len(materials_seen))),
                             sharex=True)
    if len(materials_seen) == 1:
        axes = [axes]
    for ax_idx, mat in enumerate(materials_seen):
        ax = axes[ax_idx]
        concs = material_concs[mat]
        for conc in concs:
            avg = spectra_avg[(mat, conc)]
            means = avg["mean"]
            stds = avg["std"]
            color = _color_for_conc(conc, concs)
            label = f"{conc:g} \u00b5g/mL" if len(concs) > 1 else f"{mat}"
            ax.plot(WAVELENGTHS, means, color=color, linewidth=1.4, label=label)
            if any((s or 0) > 0 for s in stds):
                lo = [m - (s or 0) for m, s in zip(means, stds)]
                hi = [m + (s or 0) for m, s in zip(means, stds)]
                ax.fill_between(WAVELENGTHS, lo, hi, color=color, alpha=0.15)
        ax.set_ylabel("Luminescence Intensity (a.u.)")
        ax.set_title(f"{mat} - Luminescence Spectrum")
        ax.grid(True, alpha=0.3)
        if len(concs) > 1:
            ax.legend(loc="upper right", fontsize=8, ncol=2, title="Concentration")
    axes[-1].set_xlabel("Emission Wavelength (nm)")
    fig.suptitle(f"Luminometric Emission Spectra\n"
                 f"Integration: {INTEGRATION_TIME} ms | Generated: {TIMESTAMP_STR}",
                 fontsize=13, fontweight="bold", y=1.01)
    plt.tight_layout()
    path = os.path.join(OUTPUT_DIR,
                        f"Luminometric_Emission_Combined_{TIMESTAMP_FILE}.png")
    fig.savefig(path, dpi=200, bbox_inches="tight")
    plt.close(fig)
    return path


def plot_concentration_response_combined():
    if not multi_conc_materials:
        return None
    fig, axes = plt.subplots(1, 2, figsize=(14, 6))
    for ax, ycol, title in [
        (axes[0], "PeakIntensity",
         "Peak Luminescence Intensity vs. Concentration"),
        (axes[1], "AUC",
         "Integrated Luminescence (AUC) vs. Concentration"),
    ]:
        for mat in multi_conc_materials:
            sub = df_peaks[df_peaks["Material"] == mat].sort_values("Concentration")
            ax.plot(sub["Concentration"], sub[ycol], "o-",
                    linewidth=1.5, markersize=6, label=mat)
        all_concs = sorted({c for m in multi_conc_materials for c in material_concs[m]})
        if len(all_concs) > 1 and all_concs[0] > 0 and all_concs[-1] / all_concs[0] >= 4:
            ax.set_xscale("log")
        ax.set_xlabel("Concentration")
        ax.set_ylabel(ycol)
        ax.set_title(title)
        ax.grid(True, alpha=0.3)
        ax.legend(fontsize=8)
    fig.suptitle(f"Concentration-Dependent Luminescence\n"
                 f"Integration: {INTEGRATION_TIME} ms | Generated: {TIMESTAMP_STR}",
                 fontsize=13, fontweight="bold")
    plt.tight_layout()
    path = os.path.join(
        OUTPUT_DIR, f"Luminometric_ConcentrationResponse_{TIMESTAMP_FILE}.png")
    fig.savefig(path, dpi=200, bbox_inches="tight")
    plt.close(fig)
    return path


def plot_concentration_response_per_material():
    out = []
    for mat in multi_conc_materials:
        sub = df_peaks[df_peaks["Material"] == mat].sort_values("Concentration")
        if len(sub) < 2:
            continue
        fig, axes = plt.subplots(1, 2, figsize=(13, 5))
        axes[0].plot(sub["Concentration"], sub["PeakIntensity"], "o-",
                     linewidth=2, markersize=7, color="#1f77b4")
        axes[0].set_xlabel("Concentration")
        axes[0].set_ylabel("Peak Luminescence Intensity (a.u.)")
        axes[0].set_title("Peak Intensity")
        axes[0].grid(True, alpha=0.3)

        axes[1].plot(sub["Concentration"], sub["AUC"], "s-",
                     linewidth=2, markersize=7, color="#d62728")
        axes[1].set_xlabel("Concentration")
        axes[1].set_ylabel("Integrated AUC")
        axes[1].set_title("Total Luminescence (AUC)")
        axes[1].grid(True, alpha=0.3)

        if (sub["Concentration"].min() > 0
                and sub["Concentration"].max() / sub["Concentration"].min() >= 4):
            axes[0].set_xscale("log")
            axes[1].set_xscale("log")

        fig.suptitle(f"{mat} - Concentration-Response\n"
                     f"Integration: {INTEGRATION_TIME} ms",
                     fontsize=13, fontweight="bold")
        plt.tight_layout()
        path = os.path.join(
            OUTPUT_DIR,
            f"Luminometric_ConcResponse_{_safe_filename(mat)}_{TIMESTAMP_FILE}.png",
        )
        fig.savefig(path, dpi=200, bbox_inches="tight")
        plt.close(fig)
        out.append(path)
    return out


def plot_group_overlays():
    """One PNG per user-defined plot group, overlaying every member's
    averaged luminescence spectrum at its highest concentration on a
    single axis. Members with no data in this run are skipped silently.
    """
    out = []
    if not PLOT_GROUPS:
        return out

    _GROUP_COLORS = ["#1f77b4", "#ff7f0e", "#2ca02c", "#d62728", "#9467bd",
                     "#8c564b", "#e377c2", "#7f7f7f", "#bcbd22", "#17becf"]

    for group in PLOT_GROUPS:
        name = group.get("name") or ""
        members = [m for m in (group.get("members") or []) if m in materials_seen]
        if not members:
            continue

        fig, ax = plt.subplots(figsize=(10, 6))
        plotted = 0
        for i, mat in enumerate(members):
            concs = material_concs.get(mat) or []
            if not concs:
                continue
            ref_conc = max(concs)
            spec = spectra_avg.get((mat, ref_conc), {}).get("mean")
            if not spec or all(np.isnan(s) for s in spec):
                continue
            color = _GROUP_COLORS[i % len(_GROUP_COLORS)]
            ax.plot(
                WAVELENGTHS, spec, color=color, linewidth=2.0,
                label=f"{mat} @ {ref_conc:g} \u00B5g/mL",
            )
            plotted += 1

        if plotted == 0:
            plt.close(fig)
            continue

        ax.set_xlabel("Emission Wavelength (nm)")
        ax.set_ylabel("Mean Intensity (a.u.)")
        ax.grid(True, alpha=0.3)
        ax.legend(loc="best", fontsize=10)
        ax.set_title(
            f"Plot Group: {name}\n"
            f"Integration: {INTEGRATION_TIME} ms | Generated: {TIMESTAMP_STR}",
            fontsize=13, fontweight="bold",
        )
        fig.tight_layout()
        path = os.path.join(
            OUTPUT_DIR,
            f"Luminometric_PlotGroup_{_safe_filename(name)}_{TIMESTAMP_FILE}.png",
        )
        fig.savefig(path, dpi=200, bbox_inches="tight")
        plt.close(fig)
        out.append(path)
    return out


# ---- Dispatch based on toggles ----
if PLOT_FLAGS.get("per_material_spectra", True):
    paths = plot_per_material_spectra(normalized=False)
    generated_plots.extend(paths)
    if paths:
        print(f"  Per-material spectra: {len(paths)} PNG(s) saved.")
    else:
        print("  Per-material spectra: nothing to plot.")

if PLOT_FLAGS.get("per_material_normalized", True):
    paths = plot_per_material_spectra(normalized=True)
    generated_plots.extend(paths)
    if paths:
        print(f"  Per-material normalized: {len(paths)} PNG(s) saved.")
    else:
        print("  Per-material normalized: nothing to plot.")

if PLOT_FLAGS.get("combined_overview", False):
    path = plot_combined_overview()
    if path:
        generated_plots.append(path)
        print(f"  Combined overview: {os.path.basename(path)}")

if PLOT_FLAGS.get("concentration_response", True):
    path = plot_concentration_response_combined()
    if path:
        generated_plots.append(path)
        print(f"  Concentration response (combined): {os.path.basename(path)}")
    else:
        print("  Concentration response (combined): skipped (no multi-conc materials).")

if PLOT_FLAGS.get("per_material_concentration_response", False):
    paths = plot_concentration_response_per_material()
    generated_plots.extend(paths)
    if paths:
        print(f"  Per-material concentration response: {len(paths)} PNG(s) saved.")
    else:
        print("  Per-material concentration response: skipped (no multi-conc materials).")

if PLOT_FLAGS.get("plot_groups", True):
    paths = plot_group_overlays()
    generated_plots.extend(paths)
    if paths:
        print(f"  Plot groups overlay: {len(paths)} PNG(s) saved.")
    elif PLOT_GROUPS:
        print("  Plot groups overlay: groups defined but no members had "
              "data in this run.")
    else:
        print("  Plot groups overlay: skipped (no PLOT_GROUPS defined).")

if not generated_plots:
    print("  (no plots generated -- all toggles disabled?)")


# ============================================================
# 6. EXCEL OUTPUT
# ============================================================
print("\n" + "=" * 100)
print("STEP 6: Writing Excel output")
print("=" * 100)

output_file = os.path.join(
    OUTPUT_DIR,
    f"{LUMINOMETRIC_CONFIG.get('output_prefix', 'Luminometric_QD_Analysis')}_"
    f"{TIMESTAMP_FILE}.xlsx",
)


def _desc_block(rows):
    return pd.DataFrame([[r] for r in rows])


with pd.ExcelWriter(output_file, engine="openpyxl") as writer:

    desc = _desc_block([
        f"AvgSpectra - Averaged Luminescence Spectra | Generated: {TIMESTAMP_STR}",
        "Averaged emission spectra for each (Material, Concentration) "
        "group defined in the plate layout.",
        f"Emission scan: {EMISSION_START}-{WAVELENGTHS[-1]} nm, step {EMISSION_STEP} nm; "
        f"integration time {INTEGRATION_TIME} ms.",
        "Replicates with the same (material, concentration) are averaged; "
        "StdDev shows inter-replicate variability.",
        "Columns: Material | Concentration | Wavelength_nm | MeanIntensity | StdDev.",
        "",
    ])
    desc.to_excel(writer, sheet_name="AvgSpectra", index=False, header=False, startrow=0)
    df_spectra.to_excel(writer, sheet_name="AvgSpectra", index=False, startrow=len(desc))

    desc = _desc_block([
        f"PeakAnalysis - Emission Peak Characterization | Generated: {TIMESTAMP_STR}",
        "Per (Material, Concentration) emission peak summary.",
        "Columns:",
        "  Material         - material name from the plate layout.",
        "  Concentration    - concentration set in the plate layout.",
        "  PeakWavelength_nm - lambda_max of the averaged emission spectrum.",
        "  PeakIntensity    - intensity at lambda_max (a.u.).",
        "  FWHM_nm          - full width at half maximum (nm), linear interpolation.",
        "  AUC              - integrated area under the emission curve.",
        "  NumWells         - number of replicate wells averaged.",
        "Shifts in PeakWavelength with concentration may indicate aggregation, "
        "self-absorption or excited-state interactions.",
        "",
    ])
    desc.to_excel(writer, sheet_name="PeakAnalysis", index=False, header=False, startrow=0)
    df_peaks.to_excel(writer, sheet_name="PeakAnalysis", index=False, startrow=len(desc))

    if multi_conc_materials:
        # Order rows the way concentrations are laid out on the plate, so the
        # xlsx mirrors the user's typed series. Within each material we walk
        # ``material_concs[m]`` (already in plate-spatial order) and pick the
        # matching peak row.
        cr_blocks = []
        for m in multi_conc_materials:
            sub = df_peaks[df_peaks["Material"] == m]
            for c in material_concs[m]:
                cr_blocks.append(sub[sub["Concentration"] == c])
        cr_rows = pd.concat(cr_blocks, ignore_index=True) if cr_blocks else df_peaks.iloc[0:0]
        desc = _desc_block([
            f"ConcentrationResponse - Concentration vs. Peak Output | "
            f"Generated: {TIMESTAMP_STR}",
            "Materials measured at multiple concentrations only.",
            "PeakIntensity and AUC are reported per concentration so a "
            "concentration-response curve can be plotted.",
            "Increasing intensity with concentration is expected for emissive NPs; "
            "decreases or plateaus at high concentrations suggest self-absorption "
            "or aggregation-induced quenching.",
            "",
        ])
        desc.to_excel(writer, sheet_name="ConcentrationResponse",
                      index=False, header=False, startrow=0)
        cr_rows.to_excel(writer, sheet_name="ConcentrationResponse",
                         index=False, startrow=len(desc))

    # --- RawWellData (per-well peak summary, no averaging) ---
    # First stop when something looks wrong with the concentration-response.
    # Every annotated well shows up exactly once, so it is trivial to
    # spot-check whether the GUI's "1024 ug/mL" wells actually read brighter
    # than the GUI's "0 ug/mL" wells.
    rw_desc = _desc_block([
        f"RawWellData - Per-Well Peak Summary | Generated: {TIMESTAMP_STR}",
        "One row per physical well, with the GUI-assigned material/concentration.",
        "Use this sheet to verify the plate layout in the GUI matches what was",
        "actually pipetted: sort by Concentration and check that PeakIntensity",
        "trends the way you expect. If the highest-concentration wells read",
        "lower than the blanks, the layout is likely flipped vs. the lab.",
        "",
    ])
    rw_desc.to_excel(writer, sheet_name="RawWellData",
                     index=False, header=False, startrow=0)
    df_well_peaks.to_excel(writer, sheet_name="RawWellData",
                           index=False, startrow=len(rw_desc))

    wide_desc = _desc_block([
        f"SpectraWide - Wide-Format Emission Spectra | Generated: {TIMESTAMP_STR}",
        "Wavelength (rows) by Concentration (columns), one block per material. "
        "Designed for direct charting in Excel.",
        "",
    ])
    current = 0
    wide_desc.to_excel(writer, sheet_name="SpectraWide",
                       index=False, header=False, startrow=0)
    current = len(wide_desc)

    for mat in materials_seen:
        concs = material_concs[mat]
        block = {"Wavelength_nm": WAVELENGTHS}
        for conc in concs:
            block[f"{conc:g}"] = spectra_avg[(mat, conc)]["mean"]
        df_block = pd.DataFrame(block)

        header_df = pd.DataFrame([[mat]])
        header_df.to_excel(writer, sheet_name="SpectraWide",
                           index=False, header=False, startrow=current)
        current += 1
        df_block.to_excel(writer, sheet_name="SpectraWide",
                          index=False, startrow=current)
        current += len(df_block) + 2

print(f"\n  Output saved: {os.path.basename(output_file)}")


# ============================================================
# FINAL SUMMARY
# ============================================================
print("\n" + "=" * 100)
print("ANALYSIS COMPLETE")
print("=" * 100)
print(f"  Generated: {TIMESTAMP_STR}")
print(f"  Excel:     {os.path.basename(output_file)}")
if generated_plots:
    print(f"  Plots ({len(generated_plots)}):")
    for p in generated_plots:
        print(f"    - {os.path.basename(p)}")
else:
    print("  Plots:     (none -- all plot toggles disabled)")

print("\nKey findings:")
for mat in materials_seen:
    sub = df_peaks[df_peaks["Material"] == mat].sort_values("Concentration")
    if sub.empty:
        continue
    if len(sub) == 1:
        row = sub.iloc[0]
        print(f"  {mat} @ {row['Concentration']:g}: lambda_max = "
              f"{row['PeakWavelength_nm']:.0f} nm, "
              f"intensity = {row['PeakIntensity']:.1f}, "
              f"FWHM = {row['FWHM_nm']} nm")
    else:
        lo, hi = sub.iloc[0], sub.iloc[-1]
        print(f"  {mat}: at {lo['Concentration']:g} -> "
              f"{lo['PeakWavelength_nm']:.0f} nm / {lo['PeakIntensity']:.1f}; "
              f"at {hi['Concentration']:g} -> "
              f"{hi['PeakWavelength_nm']:.0f} nm / {hi['PeakIntensity']:.1f}")

print("\nDone!")
