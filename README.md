# Varioskan Analyzer

A desktop GUI toolkit for analyzing data from **Thermo Fisher Varioskan** multi-mode microplate readers. Built specifically for nanoparticle / quantum-dot work but applicable to any 96-well plate workflow that produces SkanIt `.xls` exports.

It bundles three analysis pipelines behind a single interactive UI:

| Pipeline | What it computes |
|---|---|
| **MIC** (antibacterial) | OD<sub>600</sub> → net growth → % growth → MIC<sub>50</sub> / MIC<sub>70</sub> / MIC<sub>90</sub> + 4-parameter logistic dose–response fit with bootstrapped IC<sub>x</sub> confidence intervals |
| **Fluorimetric** | Per-(material, concentration) emission spectra, peak λ / FWHM / AUC, normalized overlays, concentration–response curves, optional buffer-baseline subtraction, stray-light / Raman exclusion |
| **Luminometric** | Same per-spectrum analysis as fluorimetric, adapted for luminescence (no excitation channel) |

A 96-well **plate layout editor** ties the whole thing together: drag-select wells, fill material/concentration series horizontally or vertically, import layouts straight from the Layout sheet of the `.xls`, and group plates of replicate measurements for averaging.

---

## Why this exists

SkanIt `.xls` exports are pre-2007 BIFF8 files that modern Python libraries don't parse cleanly:

- `python-calamine` is fast but **silently drops every string cell**
- `xlrd` crashes outright on SkanIt-flavored files
- The Office FileBlock policy stops Excel COM automation in many lab environments

So the project ships its own minimal **BIFF8 string extractor** (`gui/xls_string_reader.py`, ~150 lines, depends only on `olefile`) and merges its output with `calamine`'s numeric grid (`gui/varioskan_xls_reader.py`). The result is a unified DataFrame containing both the layout text *and* the photometric values from any SkanIt export.

The analysis scripts then handle the parts that are routinely error-prone in nanoparticle assays: stray-light / Raman scatter masquerading as a fluorescence peak in blank wells, inverted concentration series, missing MHB controls, replicate plates with renamed materials, and so on.

---

## Quick start

### Option A: Pre-built Windows .exe

Download the latest `VarioskanAnalyzer-x.y.z-windows.zip` from the [Releases](../../releases) page, extract, and double-click `VarioskanAnalyzer.exe`. No Python install needed.

### Option B: Run from source

Requires **Python 3.10+** (3.11 or 3.12 recommended).

```bash
git clone https://github.com/<your-username>/varioskan-analyzer.git
cd varioskan-analyzer
pip install -r requirements.txt
python varioskan_gui.py
```

`varioskan_gui.py` will offer to install any missing dependencies on first launch.

---

## Typical workflow

1. **Pick your data folder** — the directory containing the `.xls` exports from SkanIt.
2. **Build (or import) the plate layout** in the Plate Editor:
   - *Add Plate* gives you an empty 96-well grid.
   - *Import from Varioskan* parses the `.xls` Layout sheet and pre-fills the wells.
   - If layout import fails (some plates are too custom), use the manual Quick Fill tools: drag-select wells, type a comma-separated concentration series, choose horizontal or vertical fill, and click *Fill*.
   - *Manage Materials* lets you rename and merge identical materials measured on different plates so they get averaged together in the final report.
   - *Manage Plot Groups* lets you bundle materials into named overlays for the per-group comparison plots.
3. **Pick an output folder** on each analysis page (or leave blank to write next to the input files).
4. **Tick the plots you want** — per-material spectra, normalized overlays, concentration response, dose-response heatmap, plot-group overlays, etc.
5. **Click Run** — the GUI generates `experiment_config.py`, then runs the matching analysis script in a child process. Output is a timestamped `.xlsx` workbook with multiple sheets and a folder of PNG plots.

### Diagnostics built in

Every analysis run also produces:

- A **`RawWellData` sheet** in the workbook, listing every physical well alongside the GUI-assigned label and the per-well peak / AUC / OD value. Spotting a layout mismatch becomes a one-screen comparison.
- A **per-well GUI labels** dump on the console at the start of each run.
- A **layout sanity warning** if the concentration response is anti-monotonic (e.g. blank-well peak > 1000 µg/mL peak), with a suggested fix in the message.

A *Flip Concentrations* button in the Plate Editor reverses the concentration series within selected wells along the active fill direction — quickest way to correct a layout if you discover the lab pipetted bottom-up while the GUI labels were top-down.

### Stray-light / Raman handling (fluorimetric)

For UV-blue excitation, water Raman scatter sits ~50–80 nm above the excitation wavelength and can be brighter than dim QD emission. The fluorimetric pipeline skips that zone when finding each spectrum's peak (default cutoff = excitation + 70 nm) and shades it on every PNG so the exclusion is visible. When buffer signal dominates the entire spectrum, enabling **Buffer-baseline subtraction** on the analysis page subtracts the spectrum at a chosen concentration (typically 0 µg/mL = blank wells) from every other curve before peak detection and plotting.

---

## Project layout

```
varioskan-analyzer/
├── varioskan_gui.py              # GUI entry point (also auto-installs deps)
├── mic_analysis.py               # standalone MIC pipeline
├── fluorimetric_analysis.py      # standalone fluorimetric pipeline
├── luminometric_analysis.py      # standalone luminometric pipeline
├── experiment_config.example.py  # template for the auto-generated config
├── requirements.txt              # Python dependencies
├── VarioskanAnalyzer.spec        # PyInstaller spec for one-folder build
├── build_exe.bat                 # convenience wrapper that runs PyInstaller
└── gui/
    ├── app.py                    # main window + page router
    ├── plate_editor.py           # 96-well editor
    ├── analysis_pages.py         # MIC / Fluor / Lumin pages
    ├── config_generator.py       # writes experiment_config.py from GUI state
    ├── varioskan_layout_importer.py
    ├── varioskan_xls_reader.py   # numeric + string unified reader
    └── xls_string_reader.py      # custom BIFF8 string extractor
```

The three analysis scripts (`mic_analysis.py`, `fluorimetric_analysis.py`, `luminometric_analysis.py`) are designed to also run **standalone** without the GUI — they import everything they need from `experiment_config.py`. Copy `experiment_config.example.py` to `experiment_config.py`, fill in your file paths and `MATERIAL_PLATES`, and run any of them with `python <script>.py`.

---

## Building the .exe

```bash
pip install pyinstaller
build_exe.bat
```

This invokes `pyinstaller VarioskanAnalyzer.spec`, producing a one-folder bundle in `dist/VarioskanAnalyzer/`. Zip and ship.

---

## Dependencies

```
customtkinter   >= 5.2.0    modern Tk-based UI
pandas          >= 2.0.0
numpy           >= 1.24.0
openpyxl        >= 3.1.0    Excel writer
python-calamine >= 0.2.0    fast .xls/.xlsx numeric reader
matplotlib      >= 3.7.0
scipy           >= 1.10.0   curve_fit for 4PL
olefile         >= 0.47     BIFF8 stream extraction
```

---

## License

MIT. See [LICENSE](LICENSE).

---

## Acknowledgments

Developed at **BükemLab** during work on quantum-dot antibacterial activity for the **TÜSEB-B** project. Thanks to everyone in the lab who patiently re-pipetted plates whenever the early prototypes flagged "0 µg/mL has the highest peak".
