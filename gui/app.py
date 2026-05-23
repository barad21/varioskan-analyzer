"""
Main application window for the Varioskan Analysis GUI.
"""

import customtkinter as ctk
import os
import tkinter as tk
from tkinter import filedialog


class VarioskanApp(ctk.CTk):
    """Main application window with sidebar navigation."""

    def __init__(self):
        super().__init__()

        # Window configuration
        self.title("Varioskan Plate Reader Analyzer")
        self.geometry("1280x820")
        self.minsize(1100, 700)

        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")

        # State
        scripts_dir = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
        self._data_dir = tk.StringVar(value=os.path.dirname(scripts_dir))
        # Output directory: empty string means "fall back to data_dir". Each
        # analysis page surfaces its own browse/create UI but they share this
        # variable so the user only has to pick a folder once.
        self._output_dir = tk.StringVar(value="")
        self._current_page = None
        self._pages = {}
        self._nav_buttons = {}

        # Build the UI
        self._build_ui()

        # Show the plate editor by default
        self._show_page("plate")

    # ------------------------------------------------------------------ UI
    def _build_ui(self):
        """Build the main layout: top bar, sidebar, content area, status."""

        # --- Top bar (data directory) ---
        top = ctk.CTkFrame(self, height=45, corner_radius=0)
        top.pack(fill="x", side="top")
        top.pack_propagate(False)

        ctk.CTkLabel(top, text="Data Directory:", font=("Segoe UI", 13)).pack(
            side="left", padx=(12, 4), pady=8
        )
        self._dir_entry = ctk.CTkEntry(
            top, textvariable=self._data_dir, width=600, font=("Segoe UI", 12)
        )
        self._dir_entry.pack(side="left", padx=4, pady=8)
        ctk.CTkButton(
            top, text="Browse...", width=90, command=self._browse_dir
        ).pack(side="left", padx=4, pady=8)

        # --- Main body (sidebar + content) ---
        body = ctk.CTkFrame(self, corner_radius=0, fg_color="transparent")
        body.pack(fill="both", expand=True, side="top")

        # Sidebar
        sidebar = ctk.CTkFrame(body, width=200, corner_radius=0)
        sidebar.pack(fill="y", side="left")
        sidebar.pack_propagate(False)

        ctk.CTkLabel(
            sidebar, text="Varioskan\nAnalyzer", font=("Segoe UI", 18, "bold")
        ).pack(pady=(24, 20))

        nav_items = [
            ("plate", "Plate Layout"),
            ("mic", "MIC Analysis"),
            ("fluor", "Fluorimetric"),
            ("lumin", "Luminometric"),
        ]
        for key, label in nav_items:
            btn = ctk.CTkButton(
                sidebar,
                text=label,
                font=("Segoe UI", 14),
                height=40,
                corner_radius=6,
                anchor="w",
                fg_color="transparent",
                text_color=("gray10", "gray90"),
                hover_color=("gray75", "gray30"),
                command=lambda k=key: self._show_page(k),
            )
            btn.pack(fill="x", padx=12, pady=3)
            self._nav_buttons[key] = btn

        # Content area
        self._content = ctk.CTkFrame(body, corner_radius=0, fg_color="transparent")
        self._content.pack(fill="both", expand=True, side="left")

        # --- Status bar ---
        self._status_var = tk.StringVar(value="Ready")
        status_bar = ctk.CTkFrame(self, height=28, corner_radius=0)
        status_bar.pack(fill="x", side="bottom")
        status_bar.pack_propagate(False)
        ctk.CTkLabel(
            status_bar,
            textvariable=self._status_var,
            font=("Segoe UI", 11),
            anchor="w",
        ).pack(fill="x", padx=10, pady=2)

    # ----------------------------------------------------------- Navigation
    def _show_page(self, key: str):
        """Switch the content area to the given page."""
        # Lazy-import pages to avoid circular imports
        if key not in self._pages:
            self._pages[key] = self._create_page(key)

        # Hide current page
        if self._current_page and self._current_page in self._pages:
            self._pages[self._current_page].pack_forget()

        # Highlight active nav button
        for k, btn in self._nav_buttons.items():
            if k == key:
                btn.configure(fg_color=("gray75", "gray30"))
            else:
                btn.configure(fg_color="transparent")

        # Show new page
        self._pages[key].pack(in_=self._content, fill="both", expand=True)
        self._current_page = key

        # When switching to an analysis page, re-sync its plate list with
        # whatever the plate editor currently holds (new imports, removed
        # plates, etc.).
        if key in ("mic", "fluor", "lumin"):
            page = self._pages[key]
            if hasattr(page, "_scan_files"):
                page._scan_files()

    def _create_page(self, key: str) -> ctk.CTkFrame:
        """Create a page widget for the given key."""
        if key == "plate":
            from gui.plate_editor import PlateEditorPage
            return PlateEditorPage(self._content, self)
        elif key in ("mic", "fluor", "lumin"):
            from gui.analysis_pages import AnalysisPage
            return AnalysisPage(self._content, self, analysis_type=key)
        else:
            frame = ctk.CTkFrame(self._content)
            ctk.CTkLabel(frame, text=f"Page: {key}").pack(pady=40)
            return frame

    # --------------------------------------------------------- Public API
    @property
    def data_dir(self) -> str:
        return self._data_dir.get()

    @data_dir.setter
    def data_dir(self, path: str):
        self._data_dir.set(path)

    @property
    def data_dir_var(self) -> tk.StringVar:
        return self._data_dir

    @property
    def output_dir_var(self) -> tk.StringVar:
        """StringVar backing the output-folder selector on every analysis page.
        Empty string means "fall back to ``data_dir``".
        """
        return self._output_dir

    def get_output_dir(self) -> str:
        """Resolved output folder: the user-selected directory if one was set
        and exists, else ``data_dir``. This is what the analysis scripts will
        actually write to (mirrored by ``OUTPUT_DIR`` in experiment_config.py).
        """
        chosen = (self._output_dir.get() or "").strip()
        if chosen and os.path.isdir(chosen):
            return chosen
        return self._data_dir.get()

    def set_status(self, msg: str):
        self._status_var.set(msg)

    def get_plate_layout(self) -> dict:
        """Return the current plate layout from the plate editor page."""
        if "plate" in self._pages:
            return self._pages["plate"].get_layout()
        return {"plates": {}, "material_order": [], "plate_sources": {}}

    def get_plate_sources(self) -> dict:
        """Return the {plate_key: source_file_path} map from the plate editor.
        Used by analysis pages to pre-fill input-file fields for imported plates."""
        if "plate" in self._pages:
            return self._pages["plate"].get_plate_sources()
        return {}

    # ----------------------------------------------------------- Helpers
    def _browse_dir(self):
        path = filedialog.askdirectory(
            title="Select Varioskan Data Directory",
            initialdir=self._data_dir.get(),
        )
        if path:
            self._data_dir.set(path)
            self.set_status(f"Data directory: {path}")
