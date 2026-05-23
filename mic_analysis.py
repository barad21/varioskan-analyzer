"""
MIC (Minimum Inhibitory Concentration) Analysis
================================================

Calculates MIC values for nanoparticle materials against bacteria using
OD600 absorbance data from a Varioskan plate reader.

Validated against the standard broth microdilution MIC workflow:
  - BMG LABTECH Application Note #407 (OD600-based MIC determination)
  - Kowalska-Krochmal & Dudek-Wicher (2021), Pathogens, 10(2), 165
  - Wiegand et al. (2008), Nature Protocols, 3(2), 163-175

Standard formula:
  % Growth = [(OD_test - OD_blank) / (OD_GrowthControl - OD_SterilityControl)] x 100

Adapted for nanoparticle OD600 interference:
  - OD_test           = Raw bacteria plate reading (Bacteria + NP + MHB at conc C)
  - OD_blank          = Material-only plate average at conc C (NP + MHB, no bacteria)
  - OD_GrowthControl  = NT column on bacteria plate (Bacteria + MHB, no NP)
  - OD_SterilityControl = MHB column on bacteria plate (MHB only)

  => Net = OD_test - OD_blank  (isolates bacterial signal)
  => NT_net = OD_GrowthControl - OD_SterilityControl  (untreated growth baseline)
  => PctGrowth = Net / NT_net  (fractional growth vs untreated)

MIC thresholds:
  - MIC90: PctGrowth <= 0.10  (>=90% inhibition, clinical standard)
  - MIC70: PctGrowth <= 0.30  (>=70% inhibition, common for nanoparticle studies)
  - MIC50: PctGrowth <= 0.50  (>=50% inhibition)

Workflow:
  1. Read bacteria plate data from a pre-calculated Excel file (Data sheet)
  2. Read material-only OD600 data from material background plates
  3. Average material readings across replicates per material per concentration
  4. Net Growth = Raw_bacteria - Blank_Material
  5. NT_net = NT_value - MHB_value from bacteria plate
  6. PctGrowth = Net / NT_net
  7. Determine MIC at 90%, 70%, and 50% inhibition thresholds
  7.5 Fit 4-Parameter Logistic (Hill) dose-response curve per material
      → Predict IC50, IC70, IC90 by model inversion (with 95% CI)
  7.6 Generate dose-response plots (individual + combined overlay)

All experiment-specific settings (file paths, plate layouts, material names)
are imported from experiment_config.py.
"""

import pandas as pd
import numpy as np
import os
import warnings
from datetime import datetime
from scipy.optimize import curve_fit
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

warnings.filterwarnings("ignore")

# Import configuration
from experiment_config import (
    DATA_DIR,
    OUTPUT_DIR,
    ROW_OFFSETS,
    PHOTOMETRIC_ROW_BASE,
    MATERIAL_CONC_COLUMNS,
    CONCENTRATIONS,
    ECOLI_CONC_COLUMNS,
    ECOLI_MHB_COL,
    ECOLI_NT_COL,
    MATERIAL_PLATES,
    MATERIAL_ORDER,
    MIC_CONFIG,
)

try:
    from experiment_config import PLOT_GROUPS  # type: ignore
except ImportError:
    PLOT_GROUPS = []

# Timestamp for file naming and sheet headers
TIMESTAMP = datetime.now()
TIMESTAMP_STR = TIMESTAMP.strftime("%Y-%m-%d %H:%M:%S")
TIMESTAMP_FILE = TIMESTAMP.strftime("%d.%m.%y")

# ============================================================
# 1. Read Bacteria Plate Data
# ============================================================
calc_file = os.path.join(DATA_DIR, MIC_CONFIG["ecoli_plate_file"])
df_data = pd.read_excel(calc_file, sheet_name=MIC_CONFIG["ecoli_plate_sheet"],
                        header=None, engine="openpyxl")

ecoli_row_map = MIC_CONFIG["ecoli_row_map"]

# Extract raw bacteria plate values for each material at each concentration
ecoli_plate = {}
for row_idx, (row_letter, mat_name) in ecoli_row_map.items():
    if mat_name == "EMPTY":
        continue
    ecoli_plate[mat_name] = {
        "MHB": float(df_data.iloc[row_idx, ECOLI_MHB_COL]),
        "NT": float(df_data.iloc[row_idx, ECOLI_NT_COL]),
    }
    for col_idx, conc in ECOLI_CONC_COLUMNS.items():
        ecoli_plate[mat_name][conc] = float(df_data.iloc[row_idx, col_idx])

print("Bacteria Plate Data loaded successfully.")
print(f"Materials on plate: {list(ecoli_plate.keys())}")
for mat, vals in ecoli_plate.items():
    conc_str = ", ".join(f"{c}={vals[c]:.6f}" for c in CONCENTRATIONS)
    print(f"  {mat}: MHB={vals['MHB']:.6f}, NT={vals['NT']:.6f}, {conc_str}")

# ============================================================
# 2. Read Material-Only OD600 Background Data
# ============================================================
mat_od_files = MIC_CONFIG["material_od_files"]


def read_photometric_calamine(fpath):
    """Read Photometric1 sheet from a Varioskan .xls file."""
    xls = pd.ExcelFile(fpath, engine="calamine")
    df = pd.read_excel(xls, sheet_name="Photometric1", header=None)
    return df


# Load all material OD600 plates
mat_dfs = {}
for plate_key, fname in mat_od_files.items():
    fpath = os.path.join(DATA_DIR, fname)
    mat_dfs[plate_key] = read_photometric_calamine(fpath)
    print(f"\n  {plate_key} loaded: {os.path.basename(fname)} -> shape {mat_dfs[plate_key].shape}")

# ============================================================
# 3. Calculate Average Material Absorbance per Material per Concentration
# ============================================================
# Build a flat list of (material_name, plate_key, dataframe_row) tuples
# from the MATERIAL_PLATES config.
#
# IMPORTANT: MIC analysis uses the *fixed* MATERIAL_CONC_COLUMNS mapping
# (col 2 -> 0, col 3 -> 16, ..., col 9 -> 1024 ug/mL). The GUI plate-editor
# concentrations are NOT used for the MIC dose-response -- the standard
# E. coli MIC plate template is hard-wired. The GUI layout is used to know
# which row of the Photometric sheet belongs to which material, and (now)
# to populate the RawWellData diagnostic sheet so the user can verify the
# GUI labels agree with the assumed column mapping.
mat_conc_cols = MATERIAL_CONC_COLUMNS  # {col_idx: concentration}

mat_avg = {}  # {material_name: {conc_or_MHB: average_value}}

# Per-well record so we can dump a RawWellData sheet alongside the
# averaged dose-response. Each row captures one physical well of the
# material plate: its (row, col) coordinate, the GUI's idea of what
# (material, concentration) lives there, and the raw OD600 reading
# pulled from the Photometric1 sheet at the corresponding row index.
mat_per_well_records = []

for plate_key, plate_cfg in MATERIAL_PLATES.items():
    if plate_key not in mat_dfs:
        continue  # skip plates that don't have OD600 files
    df_mat = mat_dfs[plate_key]
    for mat_name, row_letters in plate_cfg["materials"].items():
        if mat_name not in mat_avg:
            mat_avg[mat_name] = {"_rows_data": []}

        for letter in row_letters:
            df_row = PHOTOMETRIC_ROW_BASE + ROW_OFFSETS[letter] - 1  # -1 because ROW_OFFSETS is 1-based
            row_data = {}
            for col_idx, conc_label in mat_conc_cols.items():
                conc_key = "MHB" if conc_label == 0 else conc_label
                row_data[conc_key] = float(df_mat.iloc[df_row, col_idx])
            mat_avg[mat_name]["_rows_data"].append(row_data)

    # Also build per-well records using the layout's wells list (if present)
    # so the diagnostic sheet reflects the user's *actual* GUI labels for
    # every annotated well -- not the assumed column mapping.
    wells = plate_cfg.get("wells", [])
    for w in wells:
        well_id = w.get("well")
        row_letter = w.get("row")
        col_idx = w.get("col")
        if not (well_id and row_letter and isinstance(col_idx, int)):
            continue
        if row_letter not in ROW_OFFSETS:
            continue
        df_row = PHOTOMETRIC_ROW_BASE + ROW_OFFSETS[row_letter] - 1
        if df_row >= len(df_mat) or col_idx >= df_mat.shape[1]:
            continue
        try:
            od_value = float(df_mat.iloc[df_row, col_idx])
        except (TypeError, ValueError):
            od_value = float("nan")
        # What concentration would the MIC pipeline assume for this column?
        assumed_conc = mat_conc_cols.get(col_idx, "n/a")
        mat_per_well_records.append({
            "Plate": plate_key,
            "Well": well_id,
            "Row": row_letter,
            "Col": col_idx,
            "Material_GUI": w.get("material", ""),
            "Concentration_GUI": float(w.get("concentration", 0) or 0),
            "Concentration_Assumed": assumed_conc,
            "OD600_Raw": od_value,
        })

# Average across replicates
for mat_name in mat_avg:
    rows_data = mat_avg[mat_name]["_rows_data"]
    all_keys = [k for k in rows_data[0].keys()]
    for key in all_keys:
        vals = [rd[key] for rd in rows_data]
        mat_avg[mat_name][key] = np.mean(vals)
    del mat_avg[mat_name]["_rows_data"]

# Diagnostic printout: list each annotated well's GUI label + its assumed
# concentration. If those two columns disagree, the MIC pipeline will be
# treating the well as a different concentration than the GUI thinks.
if mat_per_well_records:
    print("\nPer-well GUI labels vs. MIC's assumed column mapping:")
    print(f"  {'Plate':10} {'Well':5} {'Material':20} "
          f"{'GUI conc':>10} {'Assumed':>10} {'OD600':>10}")
    mismatches = 0
    for rec in sorted(mat_per_well_records,
                      key=lambda r: (r["Plate"], r["Row"], r["Col"])):
        gui_c = rec["Concentration_GUI"]
        assumed_c = rec["Concentration_Assumed"]
        marker = ""
        if isinstance(assumed_c, (int, float)) and gui_c != assumed_c:
            marker = "  <-- mismatch"
            mismatches += 1
        print(f"  {rec['Plate']:10} {rec['Well']:5} {rec['Material_GUI']:20} "
              f"{gui_c:>10g} {str(assumed_c):>10} "
              f"{rec['OD600_Raw']:>10.4f}{marker}")
    if mismatches:
        print(f"\n  WARNING: {mismatches} well(s) have a different concentration "
              f"in the GUI than the MIC pipeline's hard-coded column map.")
        print("  MIC analysis will use the column-map values, NOT the GUI values.")
        print("  If your plate genuinely uses a different column->conc layout, "
              "MIC results will be mislabeled.")

print("\nMaterial Averages (MHB + Material + Background at 600 nm):")
header = f"{'Material':<15} {'MHB(0)':>10}" + "".join(f" {c:>10}" for c in CONCENTRATIONS)
print(header)
for mat_name, avgs in mat_avg.items():
    vals_str = f"{avgs['MHB']:>10.6f}" + "".join(f" {avgs[c]:>10.6f}" for c in CONCENTRATIONS)
    print(f"{mat_name:<15} {vals_str}")

# ============================================================
# 4. Calculate MHB-Removed Material Averages
# ============================================================
mat_mhb_removed = {}
print("\nMHB-Removed Material Averages (Material + Background at 600 nm):")
header = f"{'Material':<15}" + "".join(f" {c:>10}" for c in CONCENTRATIONS)
print(header)
for mat_name, avgs in mat_avg.items():
    mat_mhb_removed[mat_name] = {}
    for conc in CONCENTRATIONS:
        mat_mhb_removed[mat_name][conc] = avgs[conc] - avgs["MHB"]
    vals_str = "".join(f" {mat_mhb_removed[mat_name][c]:>10.6f}" for c in CONCENTRATIONS)
    print(f"{mat_name:<15} {vals_str}")

# ============================================================
# 5. Calculate Net Growth and Percent Growth
# ============================================================
# Only calculate for materials that have both bacteria plate and background data
available_mats = [m for m in mat_avg.keys() if m in ecoli_plate]

results = []
for mat_name in available_mats:
    raw_nt = ecoli_plate[mat_name]["NT"]
    raw_mhb = ecoli_plate[mat_name]["MHB"]
    nt_net = raw_nt - raw_mhb  # Untreated growth = NT - MHB

    for conc in CONCENTRATIONS:
        raw = ecoli_plate[mat_name][conc]
        blank = mat_avg[mat_name][conc]  # Material avg at same concentration (including MHB)
        net = raw - blank
        pct_growth = net / nt_net if nt_net != 0 else float("inf")

        results.append({
            "Material": mat_name,
            "Conc_ug_mL": conc,
            "Raw": raw,
            "Blank_MHB+QD": blank,
            "Net": net,
            "NT_net": nt_net,
            "PctGrowth": pct_growth,
        })

df_net = pd.DataFrame(results)

print("\n" + "=" * 100)
print("NET GROWTH CALCULATION")
print("=" * 100)
print(df_net.to_string(index=False, float_format="%.6f"))

# ============================================================
# 6. Create Pivot Tables
# ============================================================
df_pct_pivot = df_net.pivot(index="Material", columns="Conc_ug_mL", values="PctGrowth")
df_pct_pivot = df_pct_pivot[CONCENTRATIONS]

df_net_pivot = df_net.pivot(index="Material", columns="Conc_ug_mL", values="Net")
df_net_pivot = df_net_pivot[CONCENTRATIONS]

print("\n" + "=" * 100)
print("PERCENT GROWTH PIVOT")
print("=" * 100)
print(df_pct_pivot.to_string(float_format="%.6f"))

print("\n" + "=" * 100)
print("NET OD PIVOT")
print("=" * 100)
print(df_net_pivot.to_string(float_format="%.6f"))

# ============================================================
# 7. Determine MIC Values (MIC90, MIC70, MIC50)
# ============================================================


def find_mic(mat_data, concentrations, threshold):
    """Find MIC = lowest concentration where PctGrowth <= threshold."""
    for conc in concentrations:
        pct = mat_data[mat_data["Conc_ug_mL"] == conc]["PctGrowth"].values[0]
        if pct <= threshold:
            return str(conc)
    return f">{concentrations[-1]}"


mic_results = []
for mat_name in available_mats:
    mat_data = df_net[df_net["Material"] == mat_name]
    min_pct = mat_data["PctGrowth"].min()
    pct_max_conc = mat_data[mat_data["Conc_ug_mL"] == CONCENTRATIONS[-1]]["PctGrowth"].values[0]
    max_inhib_pct = (1 - min_pct) * 100

    mic_results.append({
        "Material": mat_name,
        "MIC90 (<=10% growth)": find_mic(mat_data, CONCENTRATIONS, 0.10),
        "MIC70 (<=30% growth)": find_mic(mat_data, CONCENTRATIONS, 0.30),
        "MIC50 (<=50% growth)": find_mic(mat_data, CONCENTRATIONS, 0.50),
        "MinPctGrowth": min_pct,
        "MaxInhibition%": max_inhib_pct,
        f"PctGrowth_{CONCENTRATIONS[-1]}": pct_max_conc,
    })

df_mic = pd.DataFrame(mic_results)

print("\n" + "=" * 100)
print("MIC SUMMARY")
print("=" * 100)
print(df_mic.to_string(index=False, float_format="%.6f"))

# ============================================================
# 7.5  Dose-Response Curve Fitting (4-Parameter Logistic Model)
# ============================================================
# The 4PL model (Hill equation) is the gold standard for dose-response:
#   y = Bottom + (Top - Bottom) / (1 + (x / IC50)^Hill)
#
# Parameters:
#   Top    ~ 1.0   (PctGrowth at zero drug, uninhibited)
#   Bottom ~ 0.0   (PctGrowth at infinite drug, full kill)
#   IC50   = conc. at curve midpoint
#   Hill   = slope steepness (cooperativity coefficient)
#
# References:
#   - GraphPad Prism Curve Fitting Guide (log(inhibitor) vs response)
#   - Ritz et al. (2015) PLoS ONE 10(12), doi:10.1371/journal.pone.0146021


def logistic_4pl(x, top, bottom, ic50, hill):
    """4-Parameter Logistic (Hill equation) dose-response model.

    Returns PctGrowth (fraction of growth remaining) at concentration x.
    Decreasing sigmoid: y → top as x → 0; y → bottom as x → ∞.
    """
    return bottom + (top - bottom) / (1.0 + (x / ic50) ** hill)


def invert_4pl(y_target, top, bottom, ic50, hill):
    """Invert the 4PL model to find the concentration producing y_target.

    Returns NaN if the target is outside the curve's range [bottom, top]
    or if the math is undefined.
    """
    try:
        if y_target <= bottom or y_target >= top:
            return np.nan
        ratio = (top - bottom) / (y_target - bottom) - 1.0
        if ratio <= 0:
            return np.nan
        return ic50 * ratio ** (1.0 / hill)
    except (ValueError, ZeroDivisionError, OverflowError):
        return np.nan


def compute_r_squared(y_obs, y_pred):
    """Coefficient of determination (R²)."""
    ss_res = np.sum((y_obs - y_pred) ** 2)
    ss_tot = np.sum((y_obs - np.mean(y_obs)) ** 2)
    if ss_tot == 0:
        return np.nan
    return 1.0 - ss_res / ss_tot


# Storage for fit results
dose_response_fits = {}     # {material: dict of fit info}
dose_response_curves = {}   # {material: (x_smooth, y_smooth)}

IC_TARGETS = {"IC50": 0.50, "IC70": 0.30, "IC90": 0.10}  # PctGrowth targets
N_MC_SAMPLES = 10_000  # Monte-Carlo samples for ICx confidence intervals

print("\n" + "=" * 100)
print("DOSE-RESPONSE CURVE FITTING  (4-Parameter Logistic)")
print("=" * 100)

for mat_name in available_mats:
    mat_data = df_net[df_net["Material"] == mat_name].sort_values("Conc_ug_mL")
    x_data = mat_data["Conc_ug_mL"].values.astype(float)
    y_data = mat_data["PctGrowth"].values.astype(float)

    fit_info = {
        "material": mat_name,
        "fit_success": False,
        "fit_note": "",
        "top": np.nan, "bottom": np.nan, "ic50_param": np.nan, "hill": np.nan,
        "r_squared": np.nan,
        "top_se": np.nan, "bottom_se": np.nan, "ic50_se": np.nan, "hill_se": np.nan,
    }
    for label in IC_TARGETS:
        fit_info[label] = np.nan
        fit_info[f"{label}_CI_lo"] = np.nan
        fit_info[f"{label}_CI_hi"] = np.nan

    # Check if data shows any meaningful downward trend
    # Compare mean of first 2 points vs last 2 points
    y_start = np.mean(y_data[:2])
    y_end = np.mean(y_data[-2:])
    max_inhibition = (1.0 - y_data.min()) * 100

    if y_end >= y_start * 0.85 and max_inhibition < 20:
        # No meaningful dose-response: growth doesn't decrease with concentration
        print(f"\n  {mat_name}: SKIPPED -- no dose-response detected")
        print(f"    Max inhibition = {max_inhibition:.1f}%, data is essentially flat.")
        fit_info["fit_note"] = f"No dose-response detected (max inhib. {max_inhibition:.1f}%)"
        dose_response_fits[mat_name] = fit_info
        continue

    # Adaptive bounds based on actual data range
    y_max = float(y_data.max())
    y_min = float(y_data.min())

    bounds_lo = [y_max * 0.5,  min(-0.5, y_min - 0.5), 1.0,   0.1]
    bounds_hi = [y_max * 2.0,  y_max,                   x_data.max() * 20, 20.0]

    # Initial guesses (guaranteed within bounds)
    top_g = np.clip(y_max, bounds_lo[0], bounds_hi[0])
    bot_g = np.clip(max(y_min * 0.5, -0.2), bounds_lo[1], bounds_hi[1])
    ic50_g = np.clip(np.median(x_data), bounds_lo[2], bounds_hi[2])
    hill_g = 1.0
    p0 = [top_g, bot_g, ic50_g, hill_g]

    try:
        popt, pcov = curve_fit(
            logistic_4pl, x_data, y_data,
            p0=p0,
            bounds=(bounds_lo, bounds_hi),
            maxfev=20_000,
        )
        top_fit, bottom_fit, ic50_fit, hill_fit = popt
        y_pred = logistic_4pl(x_data, *popt)
        r_sq = compute_r_squared(y_data, y_pred)

        # Parameter standard errors from covariance diagonal
        perr = np.sqrt(np.diag(pcov))

        fit_info.update({
            "fit_success": True,
            "top": top_fit, "bottom": bottom_fit,
            "ic50_param": ic50_fit, "hill": hill_fit,
            "r_squared": r_sq,
            "top_se": perr[0], "bottom_se": perr[1],
            "ic50_se": perr[2], "hill_se": perr[3],
        })

        # --- Point estimates for ICx ---
        for label, y_target in IC_TARGETS.items():
            fit_info[label] = invert_4pl(y_target, top_fit, bottom_fit, ic50_fit, hill_fit)

        # --- Monte-Carlo 95% CI for ICx ---
        try:
            param_samples = np.random.multivariate_normal(popt, pcov, size=N_MC_SAMPLES)
            for label, y_target in IC_TARGETS.items():
                icx_samples = np.array([
                    invert_4pl(y_target, *s) for s in param_samples
                ])
                icx_valid = icx_samples[np.isfinite(icx_samples) & (icx_samples > 0)]
                if len(icx_valid) > 100:
                    fit_info[f"{label}_CI_lo"] = np.percentile(icx_valid, 2.5)
                    fit_info[f"{label}_CI_hi"] = np.percentile(icx_valid, 97.5)
        except (np.linalg.LinAlgError, ValueError):
            pass  # covariance not positive-definite; skip CI

        # Smooth curve for plotting
        x_smooth = np.linspace(max(x_data.min() * 0.5, 1), x_data.max() * 1.5, 300)
        y_smooth = logistic_4pl(x_smooth, *popt)
        dose_response_curves[mat_name] = (x_smooth, y_smooth)

        print(f"\n  {mat_name}:")
        print(f"    4PL Fit: Top={top_fit:.4f}, Bottom={bottom_fit:.4f}, "
              f"IC50(param)={ic50_fit:.1f}, Hill={hill_fit:.3f}, R²={r_sq:.4f}")
        for label in IC_TARGETS:
            val = fit_info[label]
            ci_lo = fit_info[f"{label}_CI_lo"]
            ci_hi = fit_info[f"{label}_CI_hi"]
            if np.isfinite(val):
                ci_str = f"  (95% CI: {ci_lo:.1f} - {ci_hi:.1f})" if np.isfinite(ci_lo) else ""
                print(f"    {label}: {val:.1f} ug/mL{ci_str}")
            else:
                print(f"    {label}: outside fitted range")

    except (RuntimeError, ValueError) as e:
        print(f"\n  {mat_name}: 4PL fit FAILED ({e})")
        print(f"    Data: {dict(zip(x_data, y_data))}")

    dose_response_fits[mat_name] = fit_info

# Build summary DataFrames
df_fit_summary_rows = []
for mat_name in available_mats:
    fi = dose_response_fits[mat_name]
    row = {
        "Material": mat_name,
        "Fit_OK": fi["fit_success"],
        "Note": fi.get("fit_note", ""),
        "Top": fi["top"],
        "Bottom": fi["bottom"],
        "IC50_param": fi["ic50_param"],
        "Hill": fi["hill"],
        "R_squared": fi["r_squared"],
    }
    for label in IC_TARGETS:
        row[f"{label}_ug_mL"] = fi[label]
        row[f"{label}_CI_lo"] = fi[f"{label}_CI_lo"]
        row[f"{label}_CI_hi"] = fi[f"{label}_CI_hi"]

    # Comparison with threshold MIC
    mic_row = df_mic[df_mic["Material"] == mat_name].iloc[0]
    row["Threshold_MIC50"] = mic_row["MIC50 (<=50% growth)"]
    row["Threshold_MIC70"] = mic_row["MIC70 (<=30% growth)"]
    row["Threshold_MIC90"] = mic_row["MIC90 (<=10% growth)"]
    df_fit_summary_rows.append(row)

df_dose_response = pd.DataFrame(df_fit_summary_rows)

# Build smooth-curve data table for reproducibility
curve_data_rows = []
for mat_name in available_mats:
    if mat_name in dose_response_curves:
        xs, ys = dose_response_curves[mat_name]
        for x_val, y_val in zip(xs, ys):
            curve_data_rows.append({
                "Material": mat_name,
                "Conc_ug_mL": x_val,
                "Fitted_PctGrowth": y_val,
                "Fitted_PctInhibition": (1.0 - y_val) * 100,
            })
df_curve_data = pd.DataFrame(curve_data_rows) if curve_data_rows else pd.DataFrame()

# ============================================================
# 7.6  MIC Plots (toggle-driven)
# ============================================================
# Plot generation is fully driven by the boolean toggles in
# ``MIC_CONFIG['plots']``. Each helper below produces one PNG and returns its
# path; helpers are only called when their toggle is on.
PLOT_COLORS = [
    "#E74C3C", "#3498DB", "#2ECC71", "#F39C12", "#9B59B6",
    "#1ABC9C", "#E67E22", "#E91E63", "#00BCD4", "#8BC34A",
]

PLOT_FLAGS = MIC_CONFIG.get("plots") or {}


def _safe_filename(name):
    return "".join(c if c.isalnum() or c in "._-" else "_" for c in str(name))


generated_plots = []
plot_prefix = os.path.join(OUTPUT_DIR, f"{MIC_CONFIG['output_prefix']}_DoseResponse")
pct_growth_prefix = os.path.join(OUTPUT_DIR, f"{MIC_CONFIG['output_prefix']}_PctGrowth")


def plot_per_material_dose_response():
    """One PNG per material with the 4PL fit and IC50/70/90 markers."""
    out = []
    for idx, mat_name in enumerate(available_mats):
        mat_data = df_net[df_net["Material"] == mat_name].sort_values("Conc_ug_mL")
        x_data = mat_data["Conc_ug_mL"].values.astype(float)
        y_data = mat_data["PctGrowth"].values.astype(float)
        fi = dose_response_fits[mat_name]

        fig, ax = plt.subplots(figsize=(8, 5.5))
        color = PLOT_COLORS[idx % len(PLOT_COLORS)]

        ax.scatter(x_data, y_data * 100, s=80, color=color, zorder=5,
                   edgecolors="black", linewidths=0.8, label="Measured")

        if mat_name in dose_response_curves:
            xs, ys = dose_response_curves[mat_name]
            ax.plot(xs, np.array(ys) * 100, color=color, linewidth=2.5,
                    label=f"4PL Fit (R\u00b2={fi['r_squared']:.3f})")

            line_styles = {"IC50": ("--", "green"),
                           "IC70": ("-.", "orange"),
                           "IC90": (":", "red")}
            for label, (ls, lc) in line_styles.items():
                ic_val = fi[label]
                target_pct = IC_TARGETS[label] * 100
                if np.isfinite(ic_val):
                    ax.axvline(ic_val, linestyle=ls, color=lc, alpha=0.7, linewidth=1.5)
                    ax.annotate(f"{label}={ic_val:.0f}",
                                xy=(ic_val, target_pct),
                                xytext=(12, 8), textcoords="offset points",
                                fontsize=9, color=lc, fontweight="bold",
                                arrowprops=dict(arrowstyle="->", color=lc, lw=1.2))

            for pct, lbl in [(10, "90% inhib."),
                             (30, "70% inhib."),
                             (50, "50% inhib.")]:
                ax.axhline(pct, linestyle=":", color="gray",
                           alpha=0.4, linewidth=0.8)
                ax.text(x_data.min() * 0.6, pct + 1.5, lbl,
                        fontsize=7, color="gray")

        ax.set_xscale("log")
        ax.set_xlabel("Concentration (\u00b5g/mL)", fontsize=12)
        ax.set_ylabel("Growth Remaining (%)", fontsize=12)
        ax.set_title(f"Dose-Response Curve: {mat_name}",
                     fontsize=14, fontweight="bold")
        ax.legend(loc="upper right", fontsize=10)
        ax.set_ylim(-10, max(y_data.max() * 100 + 15, 115))
        ax.grid(True, alpha=0.3)
        fig.tight_layout()

        path = f"{plot_prefix}_{_safe_filename(mat_name)}_{TIMESTAMP_FILE}.png"
        fig.savefig(path, dpi=200)
        plt.close(fig)
        out.append(path)
    return out


def plot_combined_dose_response():
    """Single overlay of every material's 4PL fit."""
    if not available_mats:
        return None
    fig, ax = plt.subplots(figsize=(10, 6.5))
    for idx, mat_name in enumerate(available_mats):
        mat_data = df_net[df_net["Material"] == mat_name].sort_values("Conc_ug_mL")
        x_data = mat_data["Conc_ug_mL"].values.astype(float)
        y_data = mat_data["PctGrowth"].values.astype(float)
        color = PLOT_COLORS[idx % len(PLOT_COLORS)]

        ax.scatter(x_data, y_data * 100, s=60, color=color,
                   edgecolors="black", linewidths=0.6, zorder=5)

        fi = dose_response_fits[mat_name]
        if mat_name in dose_response_curves:
            xs, ys = dose_response_curves[mat_name]
            r2 = fi["r_squared"]
            ic90_str = (f", IC90={fi['IC90']:.0f}"
                        if np.isfinite(fi["IC90"]) else "")
            ax.plot(xs, np.array(ys) * 100, color=color, linewidth=2,
                    label=f"{mat_name} (R\u00b2={r2:.3f}{ic90_str})")
        else:
            ax.plot(x_data, y_data * 100, color=color,
                    linewidth=1, linestyle="--",
                    label=f"{mat_name} (fit failed)")

    for pct, lbl in [(10, "90% inhib."),
                     (30, "70% inhib."),
                     (50, "50% inhib.")]:
        ax.axhline(pct, linestyle=":", color="gray", alpha=0.5, linewidth=0.8)
        ax.text(CONCENTRATIONS[0] * 0.55, pct + 1.5, lbl,
                fontsize=8, color="gray")

    ax.set_xscale("log")
    ax.set_xlabel("Concentration (\u00b5g/mL)", fontsize=12)
    ax.set_ylabel("Growth Remaining (%)", fontsize=12)
    ax.set_title("Dose-Response Curves: All Materials (4PL Fit)",
                 fontsize=14, fontweight="bold")
    ax.legend(loc="upper right", fontsize=9, framealpha=0.9)
    ax.set_ylim(-10, 120)
    ax.grid(True, alpha=0.3)
    fig.tight_layout()

    path = f"{plot_prefix}_Combined_{TIMESTAMP_FILE}.png"
    fig.savefig(path, dpi=200)
    plt.close(fig)
    return path


def plot_per_material_pct_growth():
    """Raw % growth points + connecting line per material (no 4PL fit)."""
    out = []
    for idx, mat_name in enumerate(available_mats):
        mat_data = df_net[df_net["Material"] == mat_name].sort_values("Conc_ug_mL")
        x_data = mat_data["Conc_ug_mL"].values.astype(float)
        y_data = mat_data["PctGrowth"].values.astype(float) * 100
        if len(x_data) == 0:
            continue
        fig, ax = plt.subplots(figsize=(8, 5))
        color = PLOT_COLORS[idx % len(PLOT_COLORS)]
        ax.plot(x_data, y_data, "o-", color=color, linewidth=2, markersize=8,
                markeredgecolor="black", markeredgewidth=0.8, label=mat_name)
        for pct, lbl in [(10, "90% inhib."),
                         (30, "70% inhib."),
                         (50, "50% inhib.")]:
            ax.axhline(pct, linestyle=":", color="gray",
                       alpha=0.4, linewidth=0.8)
            ax.text(x_data.min() * 0.6, pct + 1.5, lbl,
                    fontsize=7, color="gray")
        ax.set_xscale("log")
        ax.set_xlabel("Concentration (\u00b5g/mL)")
        ax.set_ylabel("Growth Remaining (%)")
        ax.set_title(f"% Growth vs. Concentration: {mat_name}",
                     fontsize=13, fontweight="bold")
        ax.set_ylim(-10, max(y_data.max() + 15, 115))
        ax.grid(True, alpha=0.3)
        ax.legend(loc="upper right", fontsize=10)
        fig.tight_layout()
        path = f"{pct_growth_prefix}_{_safe_filename(mat_name)}_{TIMESTAMP_FILE}.png"
        fig.savefig(path, dpi=200)
        plt.close(fig)
        out.append(path)
    return out


def plot_combined_pct_growth():
    """Overlay of every material's raw % growth curves on one figure."""
    if not available_mats:
        return None
    fig, ax = plt.subplots(figsize=(10, 6.5))
    for idx, mat_name in enumerate(available_mats):
        mat_data = df_net[df_net["Material"] == mat_name].sort_values("Conc_ug_mL")
        x_data = mat_data["Conc_ug_mL"].values.astype(float)
        y_data = mat_data["PctGrowth"].values.astype(float) * 100
        color = PLOT_COLORS[idx % len(PLOT_COLORS)]
        ax.plot(x_data, y_data, "o-", color=color, linewidth=1.6,
                markersize=6, markeredgecolor="black",
                markeredgewidth=0.5, label=mat_name)
    for pct, lbl in [(10, "90% inhib."),
                     (30, "70% inhib."),
                     (50, "50% inhib.")]:
        ax.axhline(pct, linestyle=":", color="gray",
                   alpha=0.5, linewidth=0.8)
        ax.text(CONCENTRATIONS[0] * 0.55, pct + 1.5, lbl,
                fontsize=8, color="gray")
    ax.set_xscale("log")
    ax.set_xlabel("Concentration (\u00b5g/mL)")
    ax.set_ylabel("Growth Remaining (%)")
    ax.set_title("% Growth vs. Concentration: All Materials",
                 fontsize=14, fontweight="bold")
    ax.legend(loc="upper right", fontsize=9, framealpha=0.9)
    ax.set_ylim(-10, 120)
    ax.grid(True, alpha=0.3)
    fig.tight_layout()
    path = f"{pct_growth_prefix}_Combined_{TIMESTAMP_FILE}.png"
    fig.savefig(path, dpi=200)
    plt.close(fig)
    return path


def plot_heatmap():
    """NetGrowth heatmap: rows = materials, columns = concentrations."""
    if not available_mats:
        return None
    concs_sorted = sorted(set(df_net["Conc_ug_mL"].astype(float)))
    if not concs_sorted:
        return None
    matrix = np.full((len(available_mats), len(concs_sorted)), np.nan)
    for i, mat in enumerate(available_mats):
        sub = df_net[df_net["Material"] == mat]
        for j, c in enumerate(concs_sorted):
            row = sub[sub["Conc_ug_mL"].astype(float) == float(c)]
            if not row.empty:
                matrix[i, j] = float(row["PctGrowth"].iloc[0]) * 100

    fig, ax = plt.subplots(
        figsize=(max(8, 0.7 * len(concs_sorted) + 4),
                 max(4, 0.6 * len(available_mats) + 1.5)),
    )
    # Reversed RdYlGn so that LOW % growth (effective drug) appears GREEN
    # and HIGH % growth (ineffective) appears RED -- matching the antibac
    # researcher's mental model of "green = killed bacteria = success".
    im = ax.imshow(matrix, aspect="auto", cmap="RdYlGn_r", vmin=0, vmax=110)
    ax.set_xticks(range(len(concs_sorted)))
    ax.set_xticklabels([f"{c:g}" for c in concs_sorted])
    ax.set_yticks(range(len(available_mats)))
    ax.set_yticklabels(available_mats)
    ax.set_xlabel("Concentration (\u00b5g/mL)")
    ax.set_title("% Growth Heatmap (rows = material, columns = concentration)",
                 fontsize=13, fontweight="bold")
    for i in range(matrix.shape[0]):
        for j in range(matrix.shape[1]):
            v = matrix[i, j]
            if np.isfinite(v):
                ax.text(j, i, f"{v:.0f}", ha="center", va="center",
                        fontsize=9, color="black")
    cbar = fig.colorbar(im, ax=ax, fraction=0.04, pad=0.04)
    cbar.set_label("Growth Remaining (%)")
    fig.tight_layout()
    path = os.path.join(
        OUTPUT_DIR, f"{MIC_CONFIG['output_prefix']}_Heatmap_{TIMESTAMP_FILE}.png")
    fig.savefig(path, dpi=200)
    plt.close(fig)
    return path


def plot_group_dose_responses():
    """One PNG per user-defined plot group, overlaying every member's
    4PL dose-response curve on a single axis. Members not present in the
    current run are silently skipped. Members without a successful 4PL fit
    still get their measured-points scatter, just no fitted line.
    """
    out = []
    if not PLOT_GROUPS:
        return out

    for group in PLOT_GROUPS:
        name = group.get("name") or ""
        members = [m for m in (group.get("members") or []) if m in available_mats]
        if not members:
            continue

        fig, ax = plt.subplots(figsize=(10, 6.5))
        for idx, mat_name in enumerate(members):
            mat_data = df_net[df_net["Material"] == mat_name].sort_values("Conc_ug_mL")
            x_data = mat_data["Conc_ug_mL"].values.astype(float)
            y_data = mat_data["PctGrowth"].values.astype(float)
            color = PLOT_COLORS[idx % len(PLOT_COLORS)]

            ax.scatter(x_data, y_data * 100, s=60, color=color,
                       edgecolors="black", linewidths=0.6, zorder=5,
                       label=f"{mat_name} (data)")

            if mat_name in dose_response_curves:
                xs, ys = dose_response_curves[mat_name]
                fi = dose_response_fits[mat_name]
                ax.plot(xs, np.array(ys) * 100, color=color, linewidth=2.0,
                        label=f"{mat_name} 4PL (R\u00b2={fi['r_squared']:.3f})")

        for pct, lbl in [(10, "90% inhib."),
                         (30, "70% inhib."),
                         (50, "50% inhib.")]:
            ax.axhline(pct, linestyle=":", color="gray", alpha=0.4, linewidth=0.8)
            ax.text(CONCENTRATIONS[0] * 0.55, pct + 1.5, lbl,
                    fontsize=8, color="gray")

        ax.set_xscale("log")
        ax.set_xlabel("Concentration (\u00b5g/mL)", fontsize=12)
        ax.set_ylabel("Growth Remaining (%)", fontsize=12)
        ax.set_title(f"Plot Group: {name}\nDose-Response Comparison",
                     fontsize=14, fontweight="bold")
        ax.legend(loc="best", fontsize=9)
        ax.set_ylim(-10, 115)
        ax.grid(True, alpha=0.3)
        fig.tight_layout()

        path = os.path.join(
            OUTPUT_DIR,
            f"{MIC_CONFIG['output_prefix']}_PlotGroup_"
            f"{_safe_filename(name)}_{TIMESTAMP_FILE}.png",
        )
        fig.savefig(path, dpi=200)
        plt.close(fig)
        out.append(path)
    return out


# ---- Dispatch based on toggles ----
if PLOT_FLAGS.get("per_material_dose_response", True):
    paths = plot_per_material_dose_response()
    generated_plots.extend(paths)
    if paths:
        print(f"  Per-material dose-response: {len(paths)} PNG(s) saved.")

if PLOT_FLAGS.get("combined_dose_response", True):
    path = plot_combined_dose_response()
    if path:
        generated_plots.append(path)
        print(f"  Combined dose-response: {os.path.basename(path)}")

if PLOT_FLAGS.get("per_material_pct_growth", False):
    paths = plot_per_material_pct_growth()
    generated_plots.extend(paths)
    if paths:
        print(f"  Per-material % growth: {len(paths)} PNG(s) saved.")

if PLOT_FLAGS.get("combined_pct_growth", False):
    path = plot_combined_pct_growth()
    if path:
        generated_plots.append(path)
        print(f"  Combined % growth: {os.path.basename(path)}")

if PLOT_FLAGS.get("heatmap", False):
    path = plot_heatmap()
    if path:
        generated_plots.append(path)

if PLOT_FLAGS.get("plot_groups", True):
    paths = plot_group_dose_responses()
    generated_plots.extend(paths)
    if paths:
        print(f"  Plot groups overlay: {len(paths)} PNG(s) saved.")
    elif PLOT_GROUPS:
        print("  Plot groups overlay: groups defined but no members had "
              "data in this run.")
    else:
        print("  Plot groups overlay: skipped (no PLOT_GROUPS defined).")
        print(f"  Heatmap: {os.path.basename(path)}")

if not generated_plots:
    print("  (no plots generated -- all toggles disabled?)")

# ============================================================
# 8. Save to Excel with Multiple Sheets
# ============================================================
output_file = os.path.join(OUTPUT_DIR,
                           f"{MIC_CONFIG['output_prefix']}_{TIMESTAMP_FILE}.xlsx")

with pd.ExcelWriter(output_file, engine="openpyxl") as writer:
    # --- Sheet 1: Data ---
    data_rows = []

    data_rows.append([f"Data - Raw Plate Readings and Material Background Averages | Generated: {TIMESTAMP_STR}"])
    data_rows.append(["This sheet contains: (1) the raw OD600 plate readings from the bacteria MIC experiment (bacteria + NP + MHB signal),"])
    data_rows.append(["(2) the averaged material+MHB-only background readings per material per concentration,"])
    data_rows.append(["and (3) the MHB-removed material background (isolating NP+background absorbance contribution at 600 nm)."])
    data_rows.append(["Plate layout: Col 2=MHB only (sterility ctrl); Col 3=NT (non-treated bacteria, growth ctrl); Cols 4-10=NP concs; Col 11=0 ug/mL (blank)."])
    data_rows.append(["Formula: % Growth = (OD_test - OD_material_blank) / (OD_NT - OD_MHB). Material blanks correct for nanoparticle absorbance at 600 nm."])
    data_rows.append([])

    # Section: bacteria plate raw data
    data_rows.append(["Bacteria Plate Raw OD600 Readings"] + [None] * 13)
    data_rows.append(["Row ID / Column ID", 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, "Treated With"])

    for row_idx in sorted(ecoli_row_map.keys()):
        row_letter, mat_name = ecoli_row_map[row_idx]
        vals = [row_letter]
        for col in range(1, 13):
            vals.append(float(df_data.iloc[row_idx, col]))
        vals.append(mat_name)
        data_rows.append(vals)

    data_rows.append(["Concentration (ug/mL)", "EMPTY", "MHB", "NT (Only Bacteria)",
                       16, 32, 64, 128, 256, 512, 1024, 0, "EMPTY", None])

    data_rows.append([None] * 14)
    data_rows.append([None] * 14)

    # Section: material averages
    data_rows.append(["Average Absorbance per Concentration at 600 nm (MHB + Material + Background Signal)"] + [None] * 13)
    data_rows.append(["Concentration(ug/mL):", "MHB (0)", 16, 32, 64, 128, 256, 512, 1024, "Material"] + [None] * 4)

    for mat_name in available_mats:
        row = [None, mat_avg[mat_name]["MHB"]]
        for conc in CONCENTRATIONS:
            row.append(mat_avg[mat_name][conc])
        row.append(mat_name)
        row.extend([None] * 4)
        data_rows.append(row)

    data_rows.append([None] * 14)

    # Section: MHB-removed
    data_rows.append(["MHB Removed Avg. Absorbance at 600 nm (Material + Background Signal)"] + [None] * 13)
    data_rows.append(["Concentration(ug/mL):", 16, 32, 64, 128, 256, 512, 1024, "Material"] + [None] * 5)

    for mat_name in available_mats:
        row = [None]
        for conc in CONCENTRATIONS:
            row.append(mat_mhb_removed[mat_name][conc])
        row.append(mat_name)
        row.extend([None] * 5)
        data_rows.append(row)

    df_data_out = pd.DataFrame(data_rows)
    df_data_out.to_excel(writer, sheet_name="Data", index=False, header=False)

    # --- Sheet 2: NetGrowth_Calc ---
    net_desc_rows = [
        [f"NetGrowth_Calc - Net Bacterial Growth Calculation | Generated: {TIMESTAMP_STR}"],
        ["This sheet shows the step-by-step calculation of net bacterial growth for each material at each concentration."],
        ["Standard formula: % Growth = (OD_test - OD_blank) / (OD_GrowthControl - OD_SterilityControl)"],
        ["Adapted for nanoparticle OD600 interference using concentration-matched blanks from material-only plates."],
        ["Columns:"],
        ["  Material: The nanoparticle type used to treat the bacteria."],
        ["  Conc_ug_mL: NP concentration in ug/mL (serial 2-fold dilution)."],
        ["  Raw: Raw OD600 absorbance from the bacteria MIC plate (signal = Bacteria + NP + MHB combined)."],
        ["  Blank_MHB+QD: Average OD600 of the material-only plate at the same NP concentration (signal = NP + MHB, no bacteria)."],
        ["  Net: Net bacterial growth = Raw - Blank_MHB+QD. This isolates the bacterial growth signal."],
        ["  NT_net: Non-treated (NT) bacterial growth control = NT_OD600 - MHB_OD600 from the same row. Represents 100% uninhibited growth."],
        ["  PctGrowth: Fractional growth relative to NT = Net / NT_net. <=0.10 = MIC90; <=0.30 = MIC70; <=0.50 = MIC50."],
        [],
    ]
    df_net_desc = pd.DataFrame(net_desc_rows)
    df_net_desc.to_excel(writer, sheet_name="NetGrowth_Calc", index=False, header=False, startrow=0)
    df_net.to_excel(writer, sheet_name="NetGrowth_Calc", index=False, startrow=len(net_desc_rows))

    # --- Sheet 3: PctGrowth_Pivot ---
    pct_desc_rows = [
        [f"PctGrowth_Pivot - Percent Growth Pivot Table | Generated: {TIMESTAMP_STR}"],
        ["This sheet shows the fractional growth of bacteria (relative to non-treated control) for each material across all tested concentrations."],
        ["Each cell = (Raw_OD600 - Blank_Material) / (NT_OD600 - MHB_OD600) for that material and concentration."],
        ["Interpretation: 1.0 = growth equal to untreated control (0% inhibition); 0.0 = complete inhibition (100%)."],
        ["MIC thresholds: <=0.50 = MIC50 (>=50% inhib.); <=0.30 = MIC70 (>=70% inhib.); <=0.10 = MIC90 (>=90% inhib.)."],
        ["Values >1.0 indicate apparent growth exceeding the untreated control (possible NP-induced turbidity artifacts or growth stimulation)."],
        ["Rows: NP materials. Columns: NP concentrations in ug/mL."],
        [],
    ]
    df_pct_desc = pd.DataFrame(pct_desc_rows)
    df_pct_desc.to_excel(writer, sheet_name="PctGrowth_Pivot", index=False, header=False, startrow=0)
    df_pct_pivot.to_excel(writer, sheet_name="PctGrowth_Pivot", startrow=len(pct_desc_rows))

    # --- Sheet 4: NetOD_Pivot ---
    netod_desc_rows = [
        [f"NetOD_Pivot - Net OD600 Absorbance Pivot Table | Generated: {TIMESTAMP_STR}"],
        ["This sheet shows the background-corrected OD600 values (net bacterial density) for each material at each concentration."],
        ["Each cell = Raw_OD600 (bacteria plate) - Blank_Material_OD600 (material-only plate at same concentration)."],
        ["This represents the isolated bacterial biomass signal after removing NP and MHB background absorbance at 600 nm."],
        ["Higher values indicate more bacterial growth (less inhibition); lower or negative values indicate strong inhibition."],
        ["Rows: NP materials. Columns: NP concentrations in ug/mL."],
        [],
    ]
    df_netod_desc = pd.DataFrame(netod_desc_rows)
    df_netod_desc.to_excel(writer, sheet_name="NetOD_Pivot", index=False, header=False, startrow=0)
    df_net_pivot.to_excel(writer, sheet_name="NetOD_Pivot", startrow=len(netod_desc_rows))

    # --- Sheet 5: MIC_Summary ---
    mic_desc_rows = [
        [f"MIC_Summary - Minimum Inhibitory Concentration Summary | Generated: {TIMESTAMP_STR}"],
        ["This sheet reports the MIC (Minimum Inhibitory Concentration) for each material against the test organism."],
        ["MIC thresholds reported: MIC90 (>=90% inhibition, clinical standard), MIC70 (>=70%, common for nanoparticle studies), MIC50 (>=50%)."],
        ["Columns:"],
        ["  Material: The nanoparticle type."],
        ["  MIC90 (<=10% growth): Lowest conc. achieving >=90% inhibition. '>max_conc' = not achieved in tested range."],
        ["  MIC70 (<=30% growth): Lowest conc. achieving >=70% inhibition."],
        ["  MIC50 (<=50% growth): Lowest conc. achieving >=50% inhibition."],
        ["  MinPctGrowth: The lowest fractional growth observed across all tested concentrations (best inhibition point)."],
        ["  MaxInhibition%: Maximum percent inhibition achieved = (1 - MinPctGrowth) x 100."],
        [f"  PctGrowth_{CONCENTRATIONS[-1]}: Fractional growth at {CONCENTRATIONS[-1]} ug/mL - inhibitory activity at maximum dose."],
        ["Note: Background correction uses material+MHB OD600 readings to account for NP absorbance at 600 nm."],
        [],
    ]
    df_mic_desc = pd.DataFrame(mic_desc_rows)
    df_mic_desc.to_excel(writer, sheet_name="MIC_Summary", index=False, header=False, startrow=0)
    df_mic.to_excel(writer, sheet_name="MIC_Summary", index=False, startrow=len(mic_desc_rows))

    # --- Sheet 6: DoseResponse_Fit ---
    dr_fit_desc = [
        [f"DoseResponse_Fit - 4-Parameter Logistic Curve Fitting Results | Generated: {TIMESTAMP_STR}"],
        ["This sheet reports the dose-response curve fitting results for each material using the 4PL (Hill) model."],
        ["Model: y = Bottom + (Top - Bottom) / (1 + (x / IC50)^Hill), where y = fractional growth, x = concentration (ug/mL)."],
        ["The 4PL model is the pharmacological standard (GraphPad Prism, FDA submissions) for sigmoidal dose-response curves."],
        ["Columns:"],
        ["  Material: The nanoparticle material tested."],
        ["  Fit_OK: Whether the nonlinear regression converged successfully."],
        ["  Top: Upper asymptote (PctGrowth at zero concentration). Ideally ~1.0 (uninhibited growth)."],
        ["  Bottom: Lower asymptote (PctGrowth at infinite concentration). Ideally ~0.0 (complete inhibition)."],
        ["  IC50_param: Concentration at the curve's inflection point (midpoint between Top and Bottom)."],
        ["  Hill: Hill coefficient (slope steepness). Higher = steeper transition. Reflects cooperative binding."],
        ["  R_squared: Coefficient of determination. Closer to 1.0 = better fit."],
        ["  IC50_ug_mL: Concentration predicted to reduce growth to 50% of untreated (50% inhibition)."],
        ["  IC70_ug_mL: Concentration predicted to reduce growth to 30% of untreated (70% inhibition)."],
        ["  IC90_ug_mL: Concentration predicted to reduce growth to 10% of untreated (90% inhibition, clinical standard)."],
        ["  CI_lo / CI_hi: 95% confidence interval bounds from 10,000 Monte-Carlo parameter samples."],
        ["  Threshold_MIC*: For comparison, the discrete MIC values from the threshold method (Section 7)."],
        ["Advantage of 4PL over threshold: Interpolates between tested concentrations; provides continuous concentration estimates."],
        [],
    ]
    df_dr_fit_desc = pd.DataFrame(dr_fit_desc)
    df_dr_fit_desc.to_excel(writer, sheet_name="DoseResponse_Fit", index=False, header=False, startrow=0)
    df_dose_response.to_excel(writer, sheet_name="DoseResponse_Fit", index=False,
                              startrow=len(dr_fit_desc))

    # --- Sheet 7: DoseResponse_Curve ---
    if not df_curve_data.empty:
        dr_curve_desc = [
            [f"DoseResponse_Curve - Fitted Curve Data Points | Generated: {TIMESTAMP_STR}"],
            ["This sheet contains the smooth fitted 4PL curve data (300 points per material) for plotting and reproducibility."],
            ["Columns:"],
            ["  Material: The nanoparticle material."],
            ["  Conc_ug_mL: Concentration (ug/mL) at which the curve is evaluated."],
            ["  Fitted_PctGrowth: Predicted fractional growth (0.0 = full kill, 1.0 = no effect) from the 4PL model."],
            ["  Fitted_PctInhibition: Predicted % inhibition = (1 - Fitted_PctGrowth) x 100."],
            ["Use this data to recreate the dose-response plot in any graphing software."],
            [],
        ]
        df_dr_curve_desc = pd.DataFrame(dr_curve_desc)
        df_dr_curve_desc.to_excel(writer, sheet_name="DoseResponse_Curve", index=False,
                                  header=False, startrow=0)
        df_curve_data.to_excel(writer, sheet_name="DoseResponse_Curve", index=False,
                               startrow=len(dr_curve_desc))

    # --- Sheet 8: RawWellData (per-well OD600 + GUI labels) ---
    # First stop when the dose-response curve looks wrong. Every annotated
    # well of the material plate(s) shows up exactly once with both the
    # GUI-assigned (material, concentration) and MIC's hard-coded
    # (col -> concentration) mapping side by side. If those two columns
    # disagree, the GUI layout doesn't match the MIC pipeline's assumed
    # layout and the dose-response will be mislabeled.
    if mat_per_well_records:
        rw_desc = [
            [f"RawWellData - Per-Well OD600 + GUI Labels | Generated: {TIMESTAMP_STR}"],
            ["One row per annotated well of the material (background) plate(s)."],
            ["Columns:"],
            ["  Plate / Well / Row / Col   - well coordinates from the layout."],
            ["  Material_GUI / Concentration_GUI - what the plate editor says."],
            ["  Concentration_Assumed      - what MIC analysis treats this column as."],
            ["    (col 2->0, col 3->16, col 4->32, ..., col 9->1024 ug/mL)"],
            ["  OD600_Raw                  - raw absorbance read from the .xls."],
            ["A mismatch between Concentration_GUI and Concentration_Assumed means"],
            ["the dose-response curve will report the *Assumed* concentration in its"],
            ["x-axis, regardless of the GUI label. Either re-pipette the plate to"],
            ["match the standard layout (col 2 = blank, col 9 = highest dose), or"],
            ["swap the GUI labels to match what the rig actually measured."],
            [],
        ]
        df_rw_desc = pd.DataFrame(rw_desc)
        df_rw_desc.to_excel(writer, sheet_name="RawWellData", index=False,
                            header=False, startrow=0)
        df_mic_well = pd.DataFrame(mat_per_well_records).sort_values(
            ["Plate", "Row", "Col"]).reset_index(drop=True)
        df_mic_well.to_excel(writer, sheet_name="RawWellData", index=False,
                             startrow=len(rw_desc))

# Sanity check: warn loudly when % growth INCREASES with concentration -- the
# canonical fingerprint of an inverted layout. Antibacterial materials should
# kill bacteria at high doses, so % growth should DECREASE with concentration.
inverted_mic_materials = []
for mat_name in available_mats:
    mat_data = df_net[df_net["Material"] == mat_name].sort_values("Conc_ug_mL")
    if len(mat_data) < 2:
        continue
    pct_lo = float(mat_data.iloc[0]["PctGrowth"])
    pct_hi = float(mat_data.iloc[-1]["PctGrowth"])
    if pct_hi > pct_lo + 0.10:  # at least 10 percentage points higher
        inverted_mic_materials.append((
            mat_name,
            float(mat_data.iloc[0]["Conc_ug_mL"]),
            pct_lo,
            float(mat_data.iloc[-1]["Conc_ug_mL"]),
            pct_hi,
        ))

if inverted_mic_materials:
    print("\n" + "!" * 100)
    print("LAYOUT SANITY WARNING: Dose-response is INVERTED")
    print("!" * 100)
    for m, c_lo, p_lo, c_hi, p_hi in inverted_mic_materials:
        print(f"  {m}: % growth at {c_lo:g} ug/mL = {p_lo:.2f}, "
              f"at {c_hi:g} ug/mL = {p_hi:.2f}")
    print("\n  For antibacterial materials, %% growth should DECREASE with")
    print("  concentration (more material -> more killing). The opposite trend")
    print("  almost always means:")
    print("    1. The material plate's column order doesn't match the MIC")
    print("       pipeline's assumption (col 2 = MHB/0, col 9 = 1024 ug/mL).")
    print("    2. The bacteria E. coli plate's column order is reversed.")
    print("    3. The wrong file is assigned to this plate in the GUI.")
    print("  Use the RawWellData sheet to confirm which column actually had")
    print("  which concentration and either re-pipette next time or relabel")
    print("  the GUI to match.")
    print("!" * 100)

print(f"\n{'=' * 100}")
print(f"OUTPUT SAVED: {output_file}")
print(f"{'=' * 100}")
print("Sheets: Data, NetGrowth_Calc, PctGrowth_Pivot, NetOD_Pivot, MIC_Summary, "
      "DoseResponse_Fit, DoseResponse_Curve, RawWellData")
if generated_plots:
    print(f"\nPlots ({len(generated_plots)}):")
    for p in generated_plots:
        print(f"  - {os.path.basename(p)}")
else:
    print("\nPlots: (none -- all plot toggles disabled)")
print("\nDone!")
