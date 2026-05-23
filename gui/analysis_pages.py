"""
Analysis pages for MIC, Fluorimetric, and Luminometric analyses.
"""

import customtkinter as ctk
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog
import subprocess
import sys
import os
import threading
import glob

from gui.config_generator import (
    generate_config, extract_material_order,
    DEFAULT_EMISSION_PLOTS, DEFAULT_MIC_PLOTS,
)

ROW_LETTERS = list("ABCDEFGH")


# Plot-toggle metadata per analysis type. Each entry is
#   (config_key, label_shown_to_user, tooltip_text)
# Order in this list controls the display order.
PLOT_OPTIONS = {
    "fluor": [
        ("per_material_spectra",
         "One PNG per material",
         "Generates a separate emission-spectrum PNG for each material "
         "(all of its concentrations overlaid on one figure)."),
        ("per_material_normalized",
         "Normalized variant (peak = 1.0)",
         "Same as per-material PNG but each spectrum is rescaled so its "
         "peak intensity is 1.0 -- useful for comparing spectral shape."),
        ("combined_overview",
         "Combined overview (all materials in one figure)",
         "Single multi-row figure with one subplot per material. "
         "The legacy default."),
        ("concentration_response",
         "Concentration-response (combined)",
         "Peak intensity & AUC vs. concentration in a 2-panel figure. "
         "Skipped automatically if no material has multiple concentrations."),
        ("per_material_concentration_response",
         "Concentration-response per material",
         "One PNG per material with its own peak/AUC vs. concentration "
         "charts. Only useful when materials are measured at multiple "
         "concentrations."),
        ("plot_groups",
         "Plot groups overlay",
         "One PNG per user-defined plot group (Plate Layout > Manage Plot "
         "Groups). Members are overlaid on a single axis using each "
         "material's max-concentration spectrum -- great for cross-material "
         "comparison while keeping the xlsx names distinct."),
    ],
    "lumin": [
        ("per_material_spectra",
         "One PNG per material",
         "Generates a separate luminescence-spectrum PNG for each material."),
        ("per_material_normalized",
         "Normalized variant (peak = 1.0)",
         "Each spectrum rescaled to peak = 1.0 for shape comparison."),
        ("combined_overview",
         "Combined overview (all materials in one figure)",
         "Single multi-row figure with one subplot per material."),
        ("concentration_response",
         "Concentration-response (combined)",
         "Peak intensity & AUC vs. concentration in a 2-panel figure."),
        ("per_material_concentration_response",
         "Concentration-response per material",
         "One PNG per material with its own peak/AUC vs. concentration "
         "charts."),
        ("plot_groups",
         "Plot groups overlay",
         "One PNG per user-defined plot group (Plate Layout > Manage Plot "
         "Groups). Members are overlaid on a single axis using each "
         "material's max-concentration spectrum."),
    ],
    "mic": [
        ("per_material_dose_response",
         "Dose-response per material (4PL fit)",
         "One PNG per material with the 4-Parameter Logistic fit and "
         "IC50/IC70/IC90 markers."),
        ("combined_dose_response",
         "Dose-response combined overlay",
         "Single figure overlaying every material's 4PL curve."),
        ("per_material_pct_growth",
         "Raw % growth per material",
         "One PNG per material with raw % growth vs. concentration data "
         "points (no 4PL fit)."),
        ("combined_pct_growth",
         "Raw % growth combined overlay",
         "Single figure overlaying every material's raw % growth curve."),
        ("heatmap",
         "% Growth heatmap",
         "Heatmap with rows = materials, columns = concentrations, "
         "cells coloured by % growth remaining."),
        ("plot_groups",
         "Plot groups overlay",
         "One PNG per user-defined plot group (Plate Layout > Manage Plot "
         "Groups) overlaying every member's 4PL dose-response curve. "
         "Useful for comparing related materials in one chart."),
    ],
}

DEFAULT_PLOTS_BY_TYPE = {
    "fluor": DEFAULT_EMISSION_PLOTS,
    "lumin": DEFAULT_EMISSION_PLOTS,
    "mic":   DEFAULT_MIC_PLOTS,
}

# Map analysis type key to script name and label
ANALYSIS_INFO = {
    "mic": {
        "label": "MIC (Minimum Inhibitory Concentration)",
        "script": "mic_analysis.py",
        "description": (
            "Calculates MIC values for nanoparticle materials against bacteria.\n"
            "Uses OD600 absorbance with nanoparticle background correction.\n"
            "Outputs: Excel with MIC50/MIC70/MIC90 thresholds."
        ),
    },
    "fluor": {
        "label": "Fluorimetric Emission Analysis",
        "script": "fluorimetric_analysis.py",
        "description": (
            "Analyzes fluorescence emission spectra of nanoparticle materials.\n"
            "Scan parameters auto-read from data files.\n"
            "Outputs: Excel + emission spectra / concentration-response plots."
        ),
    },
    "lumin": {
        "label": "Luminometric Emission Analysis",
        "script": "luminometric_analysis.py",
        "description": (
            "Analyzes luminescence emission spectra of nanoparticle materials.\n"
            "No external excitation -- measures intrinsic luminescence.\n"
            "Outputs: Excel + luminescence spectra / concentration-response plots."
        ),
    },
}


class AnalysisPage(ctk.CTkFrame):
    """Analysis page for a given analysis type (mic, fluor, lumin)."""

    def __init__(self, parent, app, analysis_type: str):
        super().__init__(parent, fg_color="transparent")
        self._app = app
        self._type = analysis_type
        self._info = ANALYSIS_INFO[analysis_type]
        self._process = None
        # File selection state, one entry per plate currently in the editor.
        self._file_vars = {}     # {plate_key: StringVar(filename)}
        self._include_vars = {}  # {plate_key: BooleanVar(include this plate?)}
        self._extra_vars = {}    # type-specific param StringVars
        self._plot_vars = {}     # {plot_key: BooleanVar} for the plot toggles

        self._build_ui()

        # Refresh whenever the data folder OR the plate layout changes.
        self._app.data_dir_var.trace_add("write", lambda *_: self._scan_files())
        self._scan_files()

    # ---------------------------------------------------------- Build UI
    def _build_ui(self):
        # Scrollable content
        scroll = ctk.CTkScrollableFrame(self, fg_color="transparent")
        scroll.pack(fill="both", expand=True, padx=8, pady=8)

        # Title + description
        ctk.CTkLabel(
            scroll, text=self._info["label"],
            font=("Segoe UI", 18, "bold"), anchor="w",
        ).pack(fill="x", padx=8, pady=(4, 2))
        ctk.CTkLabel(
            scroll, text=self._info["description"],
            font=("Segoe UI", 12), anchor="w", justify="left",
            text_color="gray60",
        ).pack(fill="x", padx=8, pady=(0, 12))

        # ---- File Selection Section ----
        file_section = ctk.CTkFrame(scroll)
        file_section.pack(fill="x", padx=8, pady=4)
        ctk.CTkLabel(
            file_section, text="Input Files",
            font=("Segoe UI", 14, "bold"), anchor="w",
        ).pack(fill="x", padx=12, pady=(8, 4))

        # MIC has extra file: E. coli plate
        if self._type == "mic":
            self._ecoli_var = tk.StringVar()
            row = ctk.CTkFrame(file_section, fg_color="transparent")
            row.pack(fill="x", padx=12, pady=3)
            ctk.CTkLabel(row, text="E. coli Plate File:", width=180, anchor="w").pack(
                side="left"
            )
            self._ecoli_combo = ctk.CTkComboBox(
                row, variable=self._ecoli_var, values=[], width=500
            )
            self._ecoli_combo.pack(side="left", padx=4)
            ctk.CTkButton(
                row, text="Browse", width=70,
                command=lambda: self._browse_file(self._ecoli_var),
            ).pack(side="left", padx=4)

        # One row per plate in the editor: include checkbox + plate label +
        # source file dropdown. Imported plates auto-fill from their source.
        ctk.CTkLabel(
            file_section,
            text=("Each plate from the layout editor maps to one Varioskan file. "
                  "Plates imported via 'Import from Varioskan' are auto-filled."),
            font=("Segoe UI", 11), text_color="gray60", anchor="w", justify="left",
            wraplength=900,
        ).pack(fill="x", padx=12, pady=(0, 6))

        self._file_section_frame = ctk.CTkFrame(file_section, fg_color="transparent")
        self._file_section_frame.pack(fill="x", padx=12, pady=4)

        ctk.CTkButton(
            file_section, text="Refresh", width=100, height=28,
            command=self._scan_files,
        ).pack(padx=12, pady=(4, 8))

        # ---- Output Folder Section ----
        self._build_output_section(scroll)

        # ---- Parameters Section (type-specific) ----
        param_section = ctk.CTkFrame(scroll)
        param_section.pack(fill="x", padx=8, pady=4)
        ctk.CTkLabel(
            param_section, text="Parameters",
            font=("Segoe UI", 14, "bold"), anchor="w",
        ).pack(fill="x", padx=12, pady=(8, 4))

        if self._type == "mic":
            self._build_mic_params(param_section)
        elif self._type == "fluor":
            self._build_fluor_params(param_section)
        elif self._type == "lumin":
            self._build_lumin_params(param_section)

        # ---- Run Section ----
        run_section = ctk.CTkFrame(scroll)
        run_section.pack(fill="x", padx=8, pady=4)

        btn_row = ctk.CTkFrame(run_section, fg_color="transparent")
        btn_row.pack(fill="x", padx=12, pady=8)

        self._run_btn = ctk.CTkButton(
            btn_row, text="Run Analysis", height=44, width=200,
            font=("Segoe UI", 15, "bold"),
            command=self._run_analysis,
        )
        self._run_btn.pack(side="left")

        self._stop_btn = ctk.CTkButton(
            btn_row, text="Stop", height=44, width=100,
            fg_color="#992222", hover_color="#BB3333",
            command=self._stop_analysis, state="disabled",
        )
        self._stop_btn.pack(side="left", padx=8)

        self._status_label = ctk.CTkLabel(
            btn_row, text="", font=("Segoe UI", 13), anchor="w",
        )
        self._status_label.pack(side="left", padx=12)

        # Console output
        ctk.CTkLabel(
            run_section, text="Console Output:",
            font=("Segoe UI", 12), anchor="w",
        ).pack(fill="x", padx=12, pady=(4, 2))

        self._console = ctk.CTkTextbox(
            run_section, height=280, font=("Consolas", 11),
            state="disabled",
        )
        self._console.pack(fill="x", padx=12, pady=(0, 8))

        # ---- Results Section ----
        self._results_frame = ctk.CTkFrame(scroll)
        self._results_frame.pack(fill="x", padx=8, pady=4)
        ctk.CTkLabel(
            self._results_frame, text="Output Files",
            font=("Segoe UI", 14, "bold"), anchor="w",
        ).pack(fill="x", padx=12, pady=(8, 4))
        self._output_list = ctk.CTkFrame(self._results_frame, fg_color="transparent")
        self._output_list.pack(fill="x", padx=12, pady=(0, 8))

    # ---------------------------------------------------- MIC Params
    def _build_mic_params(self, parent):
        note = ctk.CTkLabel(
            parent,
            text=(
                "E. coli plate row mapping defines which row in the Data sheet "
                "corresponds to which material.\nEdit the mapping below if needed. "
                "Format: row_letter=MaterialName (one per line, use EMPTY for unused rows)."
            ),
            font=("Segoe UI", 11), anchor="w", justify="left",
            text_color="gray60",
        )
        note.pack(fill="x", padx=12, pady=(4, 6))

        self._ecoli_map_text = ctk.CTkTextbox(parent, height=160, font=("Consolas", 11))
        self._ecoli_map_text.pack(fill="x", padx=12, pady=(0, 8))

        # Pre-fill with default
        default_map = "A=EMPTY\nB=\nC=\nD=\nE=\nF=\nG=\nH="
        self._ecoli_map_text.insert("1.0", default_map)

        self._build_plot_options(parent)

    def _build_fluor_params(self, parent):
        note = ctk.CTkLabel(
            parent,
            text="Scan parameters are auto-read from data files. Override below if needed (leave empty for auto).",
            font=("Segoe UI", 11), text_color="gray60", anchor="w",
        )
        note.pack(fill="x", padx=12, pady=(4, 6))

        params_frame = ctk.CTkFrame(parent, fg_color="transparent")
        params_frame.pack(fill="x", padx=12, pady=(0, 8))

        for label, key, default in [
            ("Excitation WL (nm):", "excitation_wl", ""),
            ("Emission Start (nm):", "emission_start", ""),
            ("Emission End (nm):", "emission_end", ""),
            ("Emission Step (nm):", "emission_step", ""),
        ]:
            row = ctk.CTkFrame(params_frame, fg_color="transparent")
            row.pack(fill="x", pady=2)
            ctk.CTkLabel(row, text=label, width=180, anchor="w").pack(side="left")
            var = tk.StringVar(value=default)
            ctk.CTkEntry(row, textvariable=var, width=120, placeholder_text="Auto").pack(
                side="left"
            )
            self._extra_vars[key] = var

        # --- Stray-light / Raman handling ---
        ctk.CTkLabel(
            parent,
            text=("Stray-light / Raman handling (peak detection):"),
            font=("Segoe UI", 12, "bold"), anchor="w",
        ).pack(fill="x", padx=12, pady=(8, 2))
        ctk.CTkLabel(
            parent,
            text=("The first 30-50 nm above the excitation are dominated by stray\n"
                  "light + water Raman scatter, which can be brighter than dim QD\n"
                  "emission. The script ignores wavelengths below 'Peak search min'\n"
                  "when finding each spectrum's peak. Default = excitation + 70 nm."),
            font=("Segoe UI", 11), text_color="gray60", anchor="w",
            justify="left",
        ).pack(fill="x", padx=12, pady=(0, 4))

        sl_frame = ctk.CTkFrame(parent, fg_color="transparent")
        sl_frame.pack(fill="x", padx=12, pady=(0, 6))
        for label, key, ph in [
            ("Peak search min (nm):", "peak_search_min_wl", "Auto = Ex+70"),
            ("Peak search max (nm):", "peak_search_max_wl", "Auto = end of scan"),
        ]:
            row = ctk.CTkFrame(sl_frame, fg_color="transparent")
            row.pack(fill="x", pady=2)
            ctk.CTkLabel(row, text=label, width=180, anchor="w").pack(side="left")
            var = tk.StringVar(value="")
            ctk.CTkEntry(row, textvariable=var, width=120,
                         placeholder_text=ph).pack(side="left")
            self._extra_vars[key] = var

        # --- Buffer-baseline subtraction ---
        ctk.CTkLabel(
            parent,
            text=("Buffer-baseline subtraction:"),
            font=("Segoe UI", 12, "bold"), anchor="w",
        ).pack(fill="x", padx=12, pady=(8, 2))
        ctk.CTkLabel(
            parent,
            text=("If you have blank/buffer-only wells (typically labeled\n"
                  "0 µg/mL), enable this to subtract their averaged spectrum\n"
                  "from every other concentration of the same material BEFORE\n"
                  "plotting. Use this when QDs are dim and Raman dominates."),
            font=("Segoe UI", 11), text_color="gray60", anchor="w",
            justify="left",
        ).pack(fill="x", padx=12, pady=(0, 4))
        bs_frame = ctk.CTkFrame(parent, fg_color="transparent")
        bs_frame.pack(fill="x", padx=12, pady=(0, 6))
        ctk.CTkLabel(bs_frame, text="Subtract concentration:",
                     width=180, anchor="w").pack(side="left")
        sub_var = tk.StringVar(value="")
        ctk.CTkEntry(bs_frame, textvariable=sub_var, width=120,
                     placeholder_text="(off; e.g. 0)").pack(side="left")
        self._extra_vars["subtract_blank_concentration"] = sub_var

        self._build_plot_options(parent)

    def _build_lumin_params(self, parent):
        note = ctk.CTkLabel(
            parent,
            text="Scan parameters are auto-read from data files. Override below if needed (leave empty for auto).",
            font=("Segoe UI", 11), text_color="gray60", anchor="w",
        )
        note.pack(fill="x", padx=12, pady=(4, 6))

        params_frame = ctk.CTkFrame(parent, fg_color="transparent")
        params_frame.pack(fill="x", padx=12, pady=(0, 8))

        for label, key, default in [
            ("Emission Start (nm):", "emission_start", ""),
            ("Emission End (nm):", "emission_end", ""),
            ("Emission Step (nm):", "emission_step", ""),
            ("Integration Time (ms):", "integration_time_ms", ""),
        ]:
            row = ctk.CTkFrame(params_frame, fg_color="transparent")
            row.pack(fill="x", pady=2)
            ctk.CTkLabel(row, text=label, width=180, anchor="w").pack(side="left")
            var = tk.StringVar(value=default)
            ctk.CTkEntry(row, textvariable=var, width=120, placeholder_text="Auto").pack(
                side="left"
            )
            self._extra_vars[key] = var

        # --- Peak-search window (rare for luminometric, but kept for parity) ---
        ctk.CTkLabel(
            parent,
            text=("Peak detection window (advanced; usually leave blank):"),
            font=("Segoe UI", 12, "bold"), anchor="w",
        ).pack(fill="x", padx=12, pady=(8, 2))
        sl_frame = ctk.CTkFrame(parent, fg_color="transparent")
        sl_frame.pack(fill="x", padx=12, pady=(0, 6))
        for label, key, ph in [
            ("Peak search min (nm):", "peak_search_min_wl", "Auto = scan start"),
            ("Peak search max (nm):", "peak_search_max_wl", "Auto = scan end"),
        ]:
            row = ctk.CTkFrame(sl_frame, fg_color="transparent")
            row.pack(fill="x", pady=2)
            ctk.CTkLabel(row, text=label, width=180, anchor="w").pack(side="left")
            var = tk.StringVar(value="")
            ctk.CTkEntry(row, textvariable=var, width=120,
                         placeholder_text=ph).pack(side="left")
            self._extra_vars[key] = var

        # --- Buffer-baseline subtraction ---
        ctk.CTkLabel(
            parent,
            text=("Buffer-baseline subtraction:"),
            font=("Segoe UI", 12, "bold"), anchor="w",
        ).pack(fill="x", padx=12, pady=(8, 2))
        ctk.CTkLabel(
            parent,
            text=("Subtract the spectrum at a given concentration (typically\n"
                  "0 µg/mL = blank wells) from every other concentration of\n"
                  "the same material before plotting and peak detection."),
            font=("Segoe UI", 11), text_color="gray60", anchor="w",
            justify="left",
        ).pack(fill="x", padx=12, pady=(0, 4))
        bs_frame = ctk.CTkFrame(parent, fg_color="transparent")
        bs_frame.pack(fill="x", padx=12, pady=(0, 6))
        ctk.CTkLabel(bs_frame, text="Subtract concentration:",
                     width=180, anchor="w").pack(side="left")
        sub_var = tk.StringVar(value="")
        ctk.CTkEntry(bs_frame, textvariable=sub_var, width=120,
                     placeholder_text="(off; e.g. 0)").pack(side="left")
        self._extra_vars["subtract_blank_concentration"] = sub_var

        self._build_plot_options(parent)

    # ---------------------------------------------------- Output Folder
    def _build_output_section(self, parent):
        """Add an 'Output Folder' section letting the user choose where the
        analysis result files (Excel + plots) are written.

        Behaviour:
          - The entry/path is bound to ``self._app.output_dir_var`` -- it is
            shared by every analysis page so the user only sets it once.
          - Empty string means "write to the data folder" (legacy behaviour).
          - "Browse..." opens a directory picker.
          - "Create New Folder..." prompts for a folder name (and parent dir)
            and creates it on disk before assigning it as the output folder.
          - "Reset" clears the variable, falling back to the data folder.
        """
        section = ctk.CTkFrame(parent)
        section.pack(fill="x", padx=8, pady=4)
        ctk.CTkLabel(
            section, text="Output Folder",
            font=("Segoe UI", 14, "bold"), anchor="w",
        ).pack(fill="x", padx=12, pady=(8, 2))
        ctk.CTkLabel(
            section,
            text=("All result files (Excel workbook + PNG plots) are written "
                  "here. Leave blank to use the data folder."),
            font=("Segoe UI", 11), text_color="gray60", anchor="w",
            justify="left", wraplength=900,
        ).pack(fill="x", padx=12, pady=(0, 6))

        row = ctk.CTkFrame(section, fg_color="transparent")
        row.pack(fill="x", padx=12, pady=(0, 4))
        ctk.CTkLabel(row, text="Output folder:", width=110, anchor="w").pack(
            side="left"
        )
        ctk.CTkEntry(
            row, textvariable=self._app.output_dir_var,
            placeholder_text="(uses data folder)", width=560,
        ).pack(side="left", padx=4)

        btn_row = ctk.CTkFrame(section, fg_color="transparent")
        btn_row.pack(fill="x", padx=12, pady=(2, 8))
        ctk.CTkButton(
            btn_row, text="Browse...", width=110, height=30,
            command=self._browse_output_dir,
        ).pack(side="left", padx=(0, 6))
        ctk.CTkButton(
            btn_row, text="Create New Folder...", width=170, height=30,
            fg_color="#2D6CDF", hover_color="#3D7CEF",
            command=self._create_new_output_dir,
        ).pack(side="left", padx=(0, 6))
        ctk.CTkButton(
            btn_row, text="Reset (use data folder)", width=180, height=30,
            fg_color="#5A5A5A", hover_color="#707070",
            command=self._reset_output_dir,
        ).pack(side="left")

        # Live preview of the resolved output path (helpful when entry is
        # blank because the user wants the data-folder fallback).
        self._output_preview = ctk.CTkLabel(
            section, text="", font=("Segoe UI", 11),
            text_color="#2D9CDB", anchor="w", justify="left", wraplength=900,
        )
        self._output_preview.pack(fill="x", padx=12, pady=(0, 8))
        # Refresh whenever either the chosen output dir OR the data dir changes.
        self._app.output_dir_var.trace_add(
            "write", lambda *_: self._refresh_output_preview()
        )
        self._app.data_dir_var.trace_add(
            "write", lambda *_: self._refresh_output_preview()
        )
        self._refresh_output_preview()

    def _refresh_output_preview(self):
        if not hasattr(self, "_output_preview"):
            return
        chosen = (self._app.output_dir_var.get() or "").strip()
        resolved = self._app.get_output_dir()
        if chosen:
            if os.path.isdir(chosen):
                msg = f"Files will be saved to: {resolved}"
            else:
                msg = (f"NOTE: '{chosen}' does not exist yet -- it will be "
                       f"created when you run the analysis.")
        else:
            msg = f"Files will be saved to the data folder: {resolved}"
        self._output_preview.configure(text=msg)

    def _browse_output_dir(self):
        current = self._app.output_dir_var.get().strip() or self._app.data_dir
        path = filedialog.askdirectory(
            title="Select Output Folder",
            initialdir=current if os.path.isdir(current) else None,
        )
        if path:
            self._app.output_dir_var.set(path)
            self._app.set_status(f"Output folder set to: {path}")

    def _create_new_output_dir(self):
        """Prompt the user for a parent directory and a new folder name,
        create it on disk, and use it as the output folder."""
        # 1) Pick the parent. Default to the current output dir if it exists,
        #    otherwise the data folder.
        chosen = self._app.output_dir_var.get().strip()
        if chosen and os.path.isdir(os.path.dirname(chosen) or chosen):
            initial = os.path.dirname(chosen) if not os.path.isdir(chosen) else chosen
        else:
            initial = self._app.data_dir

        parent = filedialog.askdirectory(
            title="Pick parent folder for the new output folder",
            initialdir=initial if os.path.isdir(initial) else None,
        )
        if not parent:
            return

        # 2) Ask for the new folder name.
        name = simpledialog.askstring(
            "Create New Folder",
            "Name of the new output folder:",
            parent=self,
        )
        if not name:
            return
        name = name.strip()
        # Strip path separators so the user cannot accidentally walk up
        # outside of ``parent``.
        name = name.replace("\\", "/").split("/")[-1]
        if not name:
            messagebox.showerror("Invalid Name", "Folder name cannot be empty.")
            return

        new_path = os.path.join(parent, name)
        try:
            os.makedirs(new_path, exist_ok=True)
        except OSError as exc:
            messagebox.showerror(
                "Could Not Create Folder",
                f"Failed to create folder:\n{new_path}\n\n{exc}",
            )
            return

        self._app.output_dir_var.set(new_path)
        self._app.set_status(f"Created and selected output folder: {new_path}")

    def _reset_output_dir(self):
        self._app.output_dir_var.set("")
        self._app.set_status("Output folder reset -- using data folder.")

    # ---------------------------------------------------- Plot Options
    def _build_plot_options(self, parent):
        """Add a 'Plots' subsection with one checkbox per plot type for the
        current analysis. Toggles are stored in ``self._plot_vars`` keyed by
        the same names the analysis scripts read from
        ``*_CONFIG['plots']``.
        """
        options = PLOT_OPTIONS.get(self._type, [])
        defaults = DEFAULT_PLOTS_BY_TYPE.get(self._type, {})
        if not options:
            return

        # Section header.
        sep = ctk.CTkFrame(parent, fg_color="transparent", height=8)
        sep.pack(fill="x", padx=12, pady=(8, 0))
        ctk.CTkLabel(
            parent, text="Plots to generate",
            font=("Segoe UI", 13, "bold"), anchor="w",
        ).pack(fill="x", padx=12, pady=(2, 0))
        ctk.CTkLabel(
            parent,
            text=("Tick the plot types you want produced at the end of "
                  "the analysis. Output PNGs are written to the data folder."),
            font=("Segoe UI", 11), text_color="gray60",
            anchor="w", justify="left", wraplength=900,
        ).pack(fill="x", padx=12, pady=(0, 4))

        # Quick toggle buttons.
        btn_row = ctk.CTkFrame(parent, fg_color="transparent")
        btn_row.pack(fill="x", padx=12, pady=(0, 6))
        ctk.CTkButton(
            btn_row, text="Select all", width=90, height=24,
            command=lambda: self._set_all_plot_toggles(True),
        ).pack(side="left")
        ctk.CTkButton(
            btn_row, text="Select none", width=100, height=24,
            command=lambda: self._set_all_plot_toggles(False),
        ).pack(side="left", padx=6)
        ctk.CTkButton(
            btn_row, text="Reset defaults", width=110, height=24,
            command=lambda: self._reset_plot_toggles_to_default(),
        ).pack(side="left")

        # Checkboxes (one per plot type).
        plots_frame = ctk.CTkFrame(parent, fg_color="transparent")
        plots_frame.pack(fill="x", padx=12, pady=(2, 8))
        for key, label, tooltip in options:
            row = ctk.CTkFrame(plots_frame, fg_color="transparent")
            row.pack(fill="x", pady=1)
            var = tk.BooleanVar(value=bool(defaults.get(key, False)))
            cb = ctk.CTkCheckBox(row, text=label, variable=var)
            cb.pack(side="left", padx=(0, 4))
            ctk.CTkLabel(
                row, text=tooltip, font=("Segoe UI", 10),
                text_color="gray55", anchor="w", justify="left",
                wraplength=700,
            ).pack(side="left", padx=(8, 0), fill="x", expand=True)
            self._plot_vars[key] = var

    def _set_all_plot_toggles(self, value: bool):
        for v in self._plot_vars.values():
            v.set(value)

    def _reset_plot_toggles_to_default(self):
        defaults = DEFAULT_PLOTS_BY_TYPE.get(self._type, {})
        for key, var in self._plot_vars.items():
            var.set(bool(defaults.get(key, False)))

    def _collect_plot_settings(self) -> dict:
        """Return ``{plot_key: bool}`` for the current toggles."""
        return {k: bool(v.get()) for k, v in self._plot_vars.items()}

    # --------------------------------------------------- File Scanning
    def _scan_files(self):
        """Rebuild the per-plate file-selection rows.

        Each plate currently in the layout editor gets one row:
          [✓ include]  Plate xN   <file dropdown>   [Browse]

        Plates that were imported from a Varioskan file have their source
        path pre-filled (and persisted across page reloads). Plates added
        manually via "+ Add Plate" start with no file -- the user picks one
        from the dropdown (which lists every .xls/.xlsx in the data folder)
        or via Browse.
        """
        data_dir = self._app.data_dir
        files = []
        if os.path.isdir(data_dir):
            for f in sorted(os.listdir(data_dir)):
                if f.endswith((".xls", ".xlsx")) and not f.startswith("~$"):
                    files.append(f)

        # E. coli file combo (MIC only) -- this stays a single global selector.
        if self._type == "mic" and hasattr(self, "_ecoli_combo"):
            self._ecoli_combo.configure(values=files)
            for f in files:
                if "MIC" in f and "Calculated" in f and f.endswith(".xlsx"):
                    self._ecoli_var.set(f)
                    break

        # Plate keys come from whatever the editor currently shows.
        layout = self._app.get_plate_layout()
        plate_keys = list(layout.get("plates", {}).keys()) or ["x1"]
        sources = self._app.get_plate_sources()

        # Preserve any user choices that survive a refresh.
        prev_files = {k: v.get() for k, v in self._file_vars.items()}
        prev_include = {k: v.get() for k, v in self._include_vars.items()}

        for w in self._file_section_frame.winfo_children():
            w.destroy()
        self._file_vars.clear()
        self._include_vars.clear()

        type_label = {
            "mic": "OD600", "fluor": "Fluorimetric", "lumin": "Luminometric",
        }.get(self._type, "Data")

        for plate_key in plate_keys:
            row = ctk.CTkFrame(self._file_section_frame, fg_color="transparent")
            row.pack(fill="x", pady=3)

            # Include / exclude toggle.
            inc_var = tk.BooleanVar(value=prev_include.get(plate_key, True))
            ctk.CTkCheckBox(row, text="", variable=inc_var, width=24).pack(
                side="left", padx=(0, 6)
            )
            self._include_vars[plate_key] = inc_var

            ctk.CTkLabel(
                row, text=f"Plate {plate_key}", width=80, anchor="w",
                font=("Segoe UI", 12, "bold"),
            ).pack(side="left")

            ctk.CTkLabel(row, text=f"{type_label} file:", width=110, anchor="w",
                         text_color="gray70").pack(side="left", padx=(4, 4))

            var = tk.StringVar()
            initial = self._initial_file_for_plate(
                plate_key, prev_files, sources, files
            )
            if initial:
                var.set(initial)

            combo = ctk.CTkComboBox(row, variable=var, values=files, width=480)
            combo.pack(side="left", padx=4)

            ctk.CTkButton(
                row, text="Browse", width=70,
                command=lambda v=var: self._browse_file(v),
            ).pack(side="left", padx=4)

            # Show a small hint when the file came from an import.
            if plate_key in sources:
                ctk.CTkLabel(
                    row, text="(from import)", text_color="#2D9CDB",
                    font=("Segoe UI", 10),
                ).pack(side="left", padx=(6, 0))

            self._file_vars[plate_key] = var

    def _initial_file_for_plate(self, plate_key, prev_files, sources, files):
        """Decide what filename to show in the dropdown for ``plate_key``.

        Priority:
          1. The user's previous choice on this page (preserves manual edits).
          2. The Varioskan source file recorded when this plate was imported.
          3. A best-effort keyword + plate-key match against files in the
             data folder (works for the original AgInS2 / N-Doped naming
             convention).
          4. Empty -- user must pick.
        """
        prev = prev_files.get(plate_key, "")
        if prev:
            return prev

        src = sources.get(plate_key)
        if src:
            base = os.path.basename(src)
            # If the source still lives somewhere on disk we report just the
            # basename; the analysis script joins it with DATA_DIR.
            return base

        # Heuristic fallback for un-imported plates (legacy behaviour).
        keywords = {
            "mic": ["18h", "600 spm", "shake", "OD600"],
            "fluor": ["Fluorimetric", "emission"],
            "lumin": ["Luminometric"],
        }.get(self._type, [])
        for f in files:
            fl = f.lower()
            if plate_key in f and any(kw.lower() in fl for kw in keywords):
                return f
        return ""

    def _browse_file(self, var):
        path = filedialog.askopenfilename(
            title="Select Data File",
            initialdir=self._app.data_dir,
            filetypes=[("Excel Files", "*.xls *.xlsx"), ("All Files", "*.*")],
        )
        if path:
            var.set(os.path.basename(path))

    # ------------------------------------------------- Run Analysis
    def _active_plate_files(self) -> dict:
        """Return ``{plate_key: filename}`` for plates the user wants to
        include in this run (checkbox ticked AND file selected)."""
        result = {}
        for plate_key, var in self._file_vars.items():
            if not self._include_vars.get(plate_key, tk.BooleanVar(value=True)).get():
                continue
            fn = var.get().strip()
            if fn:
                result[plate_key] = fn
        return result

    def _run_analysis(self):
        """Generate config and run the analysis script."""
        active_files = self._active_plate_files()

        if not active_files:
            messagebox.showwarning(
                "No Plates Selected",
                "Tick at least one plate and assign it a data file before running."
            )
            return

        # Warn if some included plates have no file.
        missing = [
            pk for pk, var in self._file_vars.items()
            if self._include_vars.get(pk, tk.BooleanVar(value=True)).get()
            and not var.get().strip()
        ]
        if missing:
            messagebox.showwarning(
                "Missing File",
                "These plates are included but have no file:\n  "
                + "\n  ".join(missing)
                + "\n\nUntick them or pick a file."
            )
            return

        if self._type == "mic" and not self._ecoli_var.get().strip():
            messagebox.showwarning(
                "Missing File", "Please select the E. coli plate file."
            )
            return

        # Build settings for config generation
        layout = self._app.get_plate_layout()

        mic_settings = self._build_mic_settings() if self._type == "mic" else None
        fluor_settings = self._build_fluor_settings() if self._type == "fluor" else None
        lumin_settings = self._build_lumin_settings() if self._type == "lumin" else None

        # We need to generate a complete config (all three sections)
        # even if only running one analysis, because the config file
        # is shared. Collect whatever we can for the other sections.
        all_mic = mic_settings or self._default_mic_settings()
        all_fluor = fluor_settings or self._default_fluor_settings()
        all_lumin = lumin_settings or self._default_lumin_settings()

        # Resolve the output folder. If the user typed a path that doesn't
        # exist yet, create it now so analysis writes succeed.
        chosen_output = (self._app.output_dir_var.get() or "").strip()
        if chosen_output:
            try:
                os.makedirs(chosen_output, exist_ok=True)
            except OSError as exc:
                messagebox.showerror(
                    "Output Folder Error",
                    f"Could not create output folder:\n{chosen_output}\n\n{exc}",
                )
                return
        output_dir_arg = chosen_output  # empty -> generator falls back to data_dir

        # Generate experiment_config.py
        try:
            scripts_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
            config_path = generate_config(
                layout=layout,
                data_dir=self._app.data_dir,
                mic_settings=all_mic,
                fluor_settings=all_fluor,
                lumin_settings=all_lumin,
                output_path=os.path.join(scripts_dir, "experiment_config.py"),
                output_dir=output_dir_arg,
            )
            self._append_console(f"Config generated: {config_path}\n")
            self._append_console(
                f"Outputs will be written to: {self._app.get_output_dir()}\n"
            )
        except Exception as e:
            messagebox.showerror("Config Error", f"Failed to generate config:\n{e}")
            return

        # Clear console and run
        self._console.configure(state="normal")
        self._console.delete("1.0", "end")
        self._console.configure(state="disabled")

        self._run_btn.configure(state="disabled")
        self._stop_btn.configure(state="normal")
        self._status_label.configure(text="Running...", text_color="#FFD700")

        # Clear previous output list
        for w in self._output_list.winfo_children():
            w.destroy()

        # Run in a thread
        script = self._info["script"]
        thread = threading.Thread(
            target=self._run_subprocess, args=(script,), daemon=True
        )
        thread.start()

    def _run_subprocess(self, script_name):
        """Run the analysis script in a subprocess and capture output."""
        if getattr(sys, "frozen", False):
            # Frozen exe: re-invoke ourselves with --run-script flag
            scripts_dir = sys._MEIPASS
            cmd = [sys.executable, "--run-script", script_name]
        else:
            # Running from source: use Python interpreter + script path
            scripts_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
            script_path = os.path.join(scripts_dir, script_name)
            cmd = [sys.executable, script_path]

        try:
            self._process = subprocess.Popen(
                cmd,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                text=True,
                encoding="utf-8",
                errors="replace",
                cwd=scripts_dir,
            )

            for line in self._process.stdout:
                self.after(0, self._append_console, line)

            self._process.wait()
            exit_code = self._process.returncode

            if exit_code == 0:
                self.after(0, self._on_success)
            else:
                self.after(0, self._on_failure, exit_code)

        except Exception as e:
            self.after(0, self._append_console, f"\nERROR: {e}\n")
            self.after(0, self._on_failure, -1)
        finally:
            self._process = None

    def _stop_analysis(self):
        if self._process:
            self._process.kill()
            self._append_console("\n--- Analysis stopped by user ---\n")
            self._on_failure(-1)

    def _on_success(self):
        self._run_btn.configure(state="normal")
        self._stop_btn.configure(state="disabled")
        self._status_label.configure(text="Completed successfully", text_color="#2ECC71")
        self._app.set_status(f"{self._info['label']} completed")
        self._scan_outputs()

    def _on_failure(self, exit_code):
        self._run_btn.configure(state="normal")
        self._stop_btn.configure(state="disabled")
        self._status_label.configure(
            text=f"Failed (exit code {exit_code})", text_color="#E74C3C"
        )
        self._app.set_status(f"{self._info['label']} failed")

    def _append_console(self, text):
        self._console.configure(state="normal")
        self._console.insert("end", text)
        self._console.see("end")
        self._console.configure(state="disabled")

    # ------------------------------------------------ Output Files
    def _scan_outputs(self):
        """Find output files generated by the analysis and show open buttons.

        Scans the resolved output folder (custom-selected if the user picked
        one, otherwise the data folder) for files modified in the last
        60 seconds.
        """
        for w in self._output_list.winfo_children():
            w.destroy()

        out_dir = self._app.get_output_dir()
        if not os.path.isdir(out_dir):
            return

        import time
        now = time.time()
        recent = []
        for f in os.listdir(out_dir):
            fpath = os.path.join(out_dir, f)
            if os.path.isfile(fpath) and (now - os.path.getmtime(fpath)) < 60:
                if f.endswith((".xlsx", ".png")) and not f.startswith("~$"):
                    recent.append(f)

        if not recent:
            ctk.CTkLabel(
                self._output_list,
                text=f"No output files detected in: {out_dir}",
                text_color="gray60",
            ).pack(padx=4, pady=4)
            return

        # Header showing where we're listing from.
        ctk.CTkLabel(
            self._output_list, text=f"From: {out_dir}",
            font=("Segoe UI", 11), text_color="gray60", anchor="w",
        ).pack(fill="x", padx=4, pady=(0, 4))

        for f in sorted(recent):
            row = ctk.CTkFrame(self._output_list, fg_color="transparent")
            row.pack(fill="x", pady=2)
            ctk.CTkLabel(row, text=f, font=("Segoe UI", 11), anchor="w").pack(
                side="left", padx=(0, 8)
            )
            ctk.CTkButton(
                row, text="Open", width=60, height=26,
                command=lambda fp=os.path.join(out_dir, f): os.startfile(fp),
            ).pack(side="right")

    # ------------------------------------------- Settings Builders
    def _build_mic_settings(self) -> dict:
        settings = {
            "ecoli_plate_file": self._ecoli_var.get().strip(),
            "material_od_files": self._active_plate_files(),
            "output_prefix": "E.coli_MIC_QD_Calculated",
            "plots": self._collect_plot_settings(),
        }
        # Parse E. coli row map from text widget
        ecoli_map = {}
        text = self._ecoli_map_text.get("1.0", "end").strip()
        for line in text.split("\n"):
            line = line.strip()
            if "=" in line:
                parts = line.split("=", 1)
                letter = parts[0].strip().upper()
                mat = parts[1].strip()
                if letter in ROW_LETTERS:
                    row_idx = ROW_LETTERS.index(letter) + 2
                    ecoli_map[row_idx] = (letter, mat if mat else "EMPTY")
        settings["ecoli_row_map"] = ecoli_map
        return settings

    def _parse_optional_number(self, key, cast=float):
        """Read a free-text settings entry as ``cast(...)`` or return ``None``
        when the entry is blank or unparseable. Used for the optional
        peak-search-window / blank-subtraction inputs that should silently
        fall back to script defaults when the user leaves them empty."""
        raw = self._extra_vars.get(key, tk.StringVar()).get().strip()
        if not raw:
            return None
        try:
            return cast(raw)
        except (TypeError, ValueError):
            return None

    def _build_fluor_settings(self) -> dict:
        settings = {
            "emission_files": self._active_plate_files(),
            "output_prefix": "Fluorimetric_QD_Analysis",
            "plots": self._collect_plot_settings(),
        }
        for key in ["excitation_wl", "emission_start", "emission_end", "emission_step"]:
            val = self._extra_vars.get(key, tk.StringVar()).get().strip()
            settings[key] = int(val) if val else None
        # Stray-light / Raman + baseline subtraction options. These are all
        # optional; ``None`` means "let the script pick its default".
        settings["peak_search_min_wl"] = self._parse_optional_number(
            "peak_search_min_wl", cast=float)
        settings["peak_search_max_wl"] = self._parse_optional_number(
            "peak_search_max_wl", cast=float)
        settings["subtract_blank_concentration"] = self._parse_optional_number(
            "subtract_blank_concentration", cast=float)
        return settings

    def _build_lumin_settings(self) -> dict:
        settings = {
            "emission_files": self._active_plate_files(),
            "output_prefix": "Luminometric_QD_Analysis",
            "plots": self._collect_plot_settings(),
        }
        for key in ["emission_start", "emission_end", "emission_step", "integration_time_ms"]:
            val = self._extra_vars.get(key, tk.StringVar()).get().strip()
            settings[key] = int(val) if val else None
        settings["peak_search_min_wl"] = self._parse_optional_number(
            "peak_search_min_wl", cast=float)
        settings["peak_search_max_wl"] = self._parse_optional_number(
            "peak_search_max_wl", cast=float)
        settings["subtract_blank_concentration"] = self._parse_optional_number(
            "subtract_blank_concentration", cast=float)
        return settings

    def _default_mic_settings(self) -> dict:
        return {
            "ecoli_plate_file": "",
            "material_od_files": {},
            "ecoli_row_map": {i + 2: (ROW_LETTERS[i], "EMPTY") for i in range(8)},
            "output_prefix": "E.coli_MIC_QD_Calculated",
        }

    def _default_fluor_settings(self) -> dict:
        return {
            "emission_files": {},
            "excitation_wl": None,
            "emission_start": None,
            "emission_end": None,
            "emission_step": None,
            "output_prefix": "Fluorimetric_QD_Analysis",
        }

    def _default_lumin_settings(self) -> dict:
        return {
            "emission_files": {},
            "emission_start": None,
            "emission_end": None,
            "emission_step": None,
            "integration_time_ms": None,
            "output_prefix": "Luminometric_QD_Analysis",
        }
