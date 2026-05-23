"""
Interactive 96-well plate layout editor.
"""

import customtkinter as ctk
import tkinter as tk
from tkinter import filedialog, messagebox
import json
import os

# Distinct colours for materials (up to 12)
MATERIAL_COLORS = [
    "#4A90D9", "#E67E22", "#2ECC71", "#E74C3C", "#9B59B6",
    "#1ABC9C", "#F39C12", "#3498DB", "#E91E63", "#00BCD4",
    "#8BC34A", "#FF5722",
]
EMPTY_COLOR = "#3a3a3a"
SELECTED_RING = "#00BFFF"

ROW_LETTERS = list("ABCDEFGH")
COL_NUMBERS = list(range(1, 13))
WELL_SIZE = 52
PAD = 6
LABEL_W = 28
LABEL_H = 22


class PlateEditorPage(ctk.CTkFrame):
    """Full page: plate tabs + grid + assignment panel."""

    def __init__(self, parent, app):
        super().__init__(parent, fg_color="transparent")
        self._app = app

        # State: {plate_key: {well_id: {material, concentration, content}}}
        self._plates = {"x1": self._empty_plate()}
        self._current_plate = "x1"
        self._material_colors = {}  # material_name -> color
        self._color_idx = 0
        # Tracks the Varioskan .xls each plate was imported from, so the
        # analysis pages can pre-fill file paths automatically. Manually
        # added plates have no entry here.
        self._plate_sources = {}  # {plate_key: absolute_file_path}

        # User-defined plot groups, e.g.
        #   [{"name": "AgInS2 family", "members": ["AgInS2-x1", "AgInS2-x2"]}]
        # Used by analysis scripts to produce one combined PNG per group when
        # the ``plot_groups`` plot toggle is enabled. Members keep their
        # distinct material names in the xlsx output -- only the plots bundle.
        self._plot_groups = []

        # Direction the Quick Fill / Fill Conc Only buttons walk the
        # concentration series. ``"horizontal"`` (default) maps the series
        # left-to-right across selected columns, with rows as replicates.
        # ``"vertical"`` maps the series top-to-bottom across selected rows,
        # with columns as replicates -- matches plates where dilutions go
        # down the plate instead of across.
        self._fill_dir_var = tk.StringVar(value="horizontal")

        self._build_ui()
        self._refresh_grid()

    # ---------------------------------------------------------- Build UI
    def _build_ui(self):
        # Top: plate tabs + add/remove
        tab_bar = ctk.CTkFrame(self, height=40, fg_color="transparent")
        tab_bar.pack(fill="x", padx=8, pady=(8, 0))

        self._tab_frame = ctk.CTkFrame(tab_bar, fg_color="transparent")
        self._tab_frame.pack(side="left")

        ctk.CTkButton(
            tab_bar, text="+ Add Plate", width=100, height=30,
            command=self._add_plate,
        ).pack(side="left", padx=8)
        ctk.CTkButton(
            tab_bar, text="Remove Plate", width=110, height=30,
            fg_color="#992222", hover_color="#BB3333",
            command=self._remove_plate,
        ).pack(side="left", padx=2)

        # Save / Load / Import buttons
        ctk.CTkButton(
            tab_bar, text="Save Layout", width=100, height=30,
            command=self._save_layout,
        ).pack(side="right", padx=4)
        ctk.CTkButton(
            tab_bar, text="Load Layout", width=100, height=30,
            command=self._load_layout,
        ).pack(side="right", padx=4)
        ctk.CTkButton(
            tab_bar, text="Import from Varioskan", width=160, height=30,
            fg_color="#2D6CDF", hover_color="#3D7CEF",
            command=self._import_varioskan_layout,
        ).pack(side="right", padx=4)
        ctk.CTkButton(
            tab_bar, text="Link File (Manual Fill)", width=150, height=30,
            fg_color="#5A5A5A", hover_color="#707070",
            command=self._link_file_manual,
        ).pack(side="right", padx=4)

        # Body: grid (left) + assignment panel (right)
        body = ctk.CTkFrame(self, fg_color="transparent")
        body.pack(fill="both", expand=True, padx=8, pady=8)

        # Grid canvas
        grid_frame = ctk.CTkFrame(body)
        grid_frame.pack(side="left", fill="both", expand=True)

        canvas_w = LABEL_W + len(COL_NUMBERS) * (WELL_SIZE + PAD) + PAD + 10
        canvas_h = LABEL_H + len(ROW_LETTERS) * (WELL_SIZE + PAD) + PAD + 10
        self._canvas = tk.Canvas(
            grid_frame, width=canvas_w, height=canvas_h,
            bg="#2b2b2b", highlightthickness=0,
        )
        self._canvas.pack(padx=8, pady=8)

        # Well items: {well_id: canvas_oval_id}
        self._well_items = {}
        self._well_texts = {}
        self._selected_wells = set()

        self._draw_plate_grid()

        # Mouse interaction state
        self._drag_start = None       # (x, y) of initial press
        self._is_dragging = False     # True once mouse moved > threshold
        self._drag_rect_id = None     # Canvas id of the rubber-band rectangle
        self._anchor_well = None      # Last single-clicked well (for Shift range)
        self._DRAG_THRESHOLD = 5      # Pixels of movement before drag activates

        self._canvas.bind("<Button-1>", self._on_press)
        self._canvas.bind("<Shift-Button-1>", self._on_shift_click)
        self._canvas.bind("<Control-Button-1>", self._on_ctrl_click)
        self._canvas.bind("<B1-Motion>", self._on_drag)
        self._canvas.bind("<ButtonRelease-1>", self._on_release)

        # Assignment panel (right). Wrapped in a scrollable container so the
        # full set of buttons -- including Manage Materials and the legend --
        # stays reachable on smaller screens where the panel would otherwise
        # be clipped at the bottom edge.
        panel_outer = ctk.CTkFrame(body, width=300, fg_color="transparent")
        panel_outer.pack(side="right", fill="y", padx=(8, 0))
        panel_outer.pack_propagate(False)

        panel = ctk.CTkScrollableFrame(panel_outer, width=280, fg_color=("gray86", "gray17"))
        panel.pack(fill="both", expand=True)

        ctk.CTkLabel(panel, text="Well Assignment", font=("Segoe UI", 15, "bold")).pack(
            pady=(12, 8)
        )

        # Material
        ctk.CTkLabel(panel, text="Material Name:", anchor="w").pack(
            fill="x", padx=12, pady=(8, 2)
        )
        self._mat_var = tk.StringVar()
        self._mat_combo = ctk.CTkComboBox(
            panel, variable=self._mat_var, values=[], width=250
        )
        self._mat_combo.pack(padx=12, pady=2)
        self._mat_combo.set("")

        # Content type
        ctk.CTkLabel(panel, text="Content Type:", anchor="w").pack(
            fill="x", padx=12, pady=(8, 2)
        )
        self._content_var = tk.StringVar(value="Material Only")
        self._content_combo = ctk.CTkComboBox(
            panel,
            variable=self._content_var,
            values=[
                "Empty", "MHB Only (Sterility Ctrl)",
                "NT (Growth Ctrl)", "Material Only",
                "Bacteria + Material", "Bacteria Only",
            ],
            width=250,
        )
        self._content_combo.pack(padx=12, pady=2)

        # Concentration
        ctk.CTkLabel(panel, text="Concentration (ug/mL):", anchor="w").pack(
            fill="x", padx=12, pady=(8, 2)
        )
        self._conc_var = tk.StringVar(value="0")
        self._conc_combo = ctk.CTkComboBox(
            panel,
            variable=self._conc_var,
            values=["0"],   # populated from series below
            width=250,
        )
        self._conc_combo.pack(padx=12, pady=2)

        # Editable concentration series
        ctk.CTkLabel(
            panel, text="Concentration Series (comma-separated):", anchor="w",
            font=("Segoe UI", 11),
        ).pack(fill="x", padx=12, pady=(10, 2))
        self._series_var = tk.StringVar(value="0, 16, 32, 64, 128, 256, 512, 1024")
        self._series_entry = ctk.CTkEntry(
            panel, textvariable=self._series_var, width=250,
        )
        self._series_entry.pack(padx=12, pady=2)
        self._series_var.trace_add("write", self._on_series_changed)
        self._on_series_changed()  # initial sync

        # Buttons
        ctk.CTkButton(
            panel, text="Assign to Selected Wells", height=36,
            command=self._assign_selected,
        ).pack(fill="x", padx=12, pady=(16, 4))
        ctk.CTkButton(
            panel, text="Clear Selected Wells", height=36,
            fg_color="#773333", hover_color="#993333",
            command=self._clear_selected,
        ).pack(fill="x", padx=12, pady=4)

        # Separator
        ctk.CTkFrame(panel, height=2, fg_color="gray40").pack(
            fill="x", padx=12, pady=12
        )

        # Quick fill
        ctk.CTkLabel(panel, text="Quick Fill Tools", font=("Segoe UI", 13, "bold")).pack(
            pady=(0, 6)
        )

        # Fill-direction selector. The button labels below stay informative
        # by reading the current direction at click time, so the user
        # always knows which axis the next fill will walk.
        ctk.CTkLabel(
            panel, text="Fill direction:", anchor="w",
            font=("Segoe UI", 11),
        ).pack(fill="x", padx=12, pady=(0, 2))
        self._fill_dir_segbtn = ctk.CTkSegmentedButton(
            panel,
            values=["Horizontal (L\u2192R)", "Vertical (T\u2192B)"],
            command=self._on_fill_dir_changed,
        )
        self._fill_dir_segbtn.set("Horizontal (L\u2192R)")
        self._fill_dir_segbtn.pack(fill="x", padx=12, pady=(0, 6))

        ctk.CTkButton(
            panel, text="Fill Conc Series\n(across selected wells)",
            height=44, command=self._fill_conc_series,
        ).pack(fill="x", padx=12, pady=4)
        ctk.CTkButton(
            panel,
            text="Fill Concentrations Only\n(keep each well's material as-is)",
            height=44, fg_color="#2D6CDF", hover_color="#3D7CEF",
            command=self._fill_conc_only,
        ).pack(fill="x", padx=12, pady=4)
        ctk.CTkButton(
            panel,
            text="Flip Concentrations\n(reverse along Fill direction)",
            height=44, fg_color="#B85C00", hover_color="#D97000",
            command=self._flip_conc_direction,
        ).pack(fill="x", padx=12, pady=4)
        ctk.CTkButton(
            panel, text="Select All Wells", height=32,
            command=self._select_all,
        ).pack(fill="x", padx=12, pady=4)
        ctk.CTkButton(
            panel, text="Deselect All", height=32,
            fg_color="transparent", border_width=1,
            command=self._deselect_all,
        ).pack(fill="x", padx=12, pady=4)

        # --- Cross-plate material management ---
        ctk.CTkFrame(panel, height=2, fg_color="gray40").pack(
            fill="x", padx=12, pady=(12, 4)
        )
        ctk.CTkButton(
            panel,
            text="Manage Materials...\n(merge across plates / rename)",
            height=44, fg_color="#0E7C66", hover_color="#129A80",
            command=self._open_material_manager,
        ).pack(fill="x", padx=12, pady=4)
        ctk.CTkButton(
            panel,
            text="Manage Plot Groups...\n(bundle materials in plots)",
            height=44, fg_color="#7A4FB0", hover_color="#9460D0",
            command=self._open_plot_groups,
        ).pack(fill="x", padx=12, pady=4)

        # Legend (bottom of panel)
        ctk.CTkFrame(panel, height=2, fg_color="gray40").pack(
            fill="x", padx=12, pady=12
        )
        ctk.CTkLabel(panel, text="Material Legend", font=("Segoe UI", 13, "bold")).pack(
            pady=(0, 4)
        )
        self._legend_frame = ctk.CTkScrollableFrame(panel, height=120)
        self._legend_frame.pack(fill="x", padx=12, pady=(0, 8))

        # Tooltip label
        self._tooltip_var = tk.StringVar(value="Hover over a well for details")
        ctk.CTkLabel(
            grid_frame, textvariable=self._tooltip_var,
            font=("Segoe UI", 11), anchor="w",
        ).pack(fill="x", padx=12, pady=(0, 8))

        self._rebuild_tabs()

    # -------------------------------------------------------- Plate tabs
    def _rebuild_tabs(self):
        for w in self._tab_frame.winfo_children():
            w.destroy()
        for key in self._plates:
            is_active = key == self._current_plate
            btn = ctk.CTkButton(
                self._tab_frame, text=key, width=70, height=30,
                fg_color=("gray75", "gray30") if is_active else "transparent",
                text_color=("gray10", "gray90"),
                hover_color=("gray75", "gray30"),
                command=lambda k=key: self._switch_plate(k),
            )
            btn.pack(side="left", padx=2)

    def _switch_plate(self, key):
        self._current_plate = key
        self._selected_wells.clear()
        self._rebuild_tabs()
        self._refresh_grid()

    def _add_plate(self):
        # Find next plate key
        idx = len(self._plates) + 1
        key = f"x{idx}"
        while key in self._plates:
            idx += 1
            key = f"x{idx}"
        self._plates[key] = self._empty_plate()
        self._current_plate = key
        self._selected_wells.clear()
        self._rebuild_tabs()
        self._refresh_grid()
        self._app.set_status(f"Added plate {key}")

    def _remove_plate(self):
        if len(self._plates) <= 1:
            messagebox.showwarning("Cannot Remove", "At least one plate must remain.")
            return
        if messagebox.askyesno("Remove Plate", f"Remove plate '{self._current_plate}'?"):
            del self._plates[self._current_plate]
            self._plate_sources.pop(self._current_plate, None)
            self._current_plate = list(self._plates.keys())[0]
            self._selected_wells.clear()
            self._rebuild_tabs()
            self._refresh_grid()

    # ------------------------------------------------------ Grid drawing
    def _draw_plate_grid(self):
        c = self._canvas
        # Column labels
        for ci, col in enumerate(COL_NUMBERS):
            x = LABEL_W + PAD + ci * (WELL_SIZE + PAD) + WELL_SIZE // 2
            c.create_text(x, LABEL_H // 2 + 2, text=str(col), fill="white",
                          font=("Segoe UI", 10, "bold"))
        # Row labels + wells
        for ri, row in enumerate(ROW_LETTERS):
            y = LABEL_H + PAD + ri * (WELL_SIZE + PAD) + WELL_SIZE // 2
            c.create_text(LABEL_W // 2, y, text=row, fill="white",
                          font=("Segoe UI", 11, "bold"))
            for ci, col in enumerate(COL_NUMBERS):
                x = LABEL_W + PAD + ci * (WELL_SIZE + PAD)
                well_id = f"{row}{col}"
                oval = c.create_oval(
                    x, y - WELL_SIZE // 2,
                    x + WELL_SIZE, y + WELL_SIZE // 2,
                    fill=EMPTY_COLOR, outline="#555555", width=2,
                )
                txt = c.create_text(
                    x + WELL_SIZE // 2, y,
                    text="", fill="white", font=("Segoe UI", 7),
                )
                self._well_items[well_id] = oval
                self._well_texts[well_id] = txt

                # Hover binding
                c.tag_bind(oval, "<Enter>", lambda e, wid=well_id: self._on_hover(wid))
                c.tag_bind(txt, "<Enter>", lambda e, wid=well_id: self._on_hover(wid))
                c.tag_bind(oval, "<Leave>", lambda e: self._tooltip_var.set(""))
                c.tag_bind(txt, "<Leave>", lambda e: self._tooltip_var.set(""))

    def _refresh_grid(self):
        """Redraw well colours and text from current plate state."""
        plate = self._plates[self._current_plate]
        for well_id, oval in self._well_items.items():
            info = plate.get(well_id, {})
            mat = info.get("material", "")
            conc = info.get("concentration", "")
            content = info.get("content", "Empty")

            # Determine fill colour
            if mat and mat.strip():
                color = self._get_material_color(mat)
            elif content and content != "Empty":
                color = "#555555"
            else:
                color = EMPTY_COLOR

            # Outline: selected = bright ring, else subtle
            is_sel = well_id in self._selected_wells
            outline = SELECTED_RING if is_sel else "#555555"
            width = 3 if is_sel else 2

            self._canvas.itemconfigure(oval, fill=color, outline=outline, width=width)

            # Text inside well
            label = ""
            if mat:
                # Abbreviate: first 6 chars
                label = mat[:6]
            elif content == "MHB Only (Sterility Ctrl)":
                label = "MHB"
            elif content == "NT (Growth Ctrl)":
                label = "NT"
            self._canvas.itemconfigure(self._well_texts[well_id], text=label)

        self._refresh_legend()

    def _refresh_legend(self):
        for w in self._legend_frame.winfo_children():
            w.destroy()
        for mat, color in self._material_colors.items():
            row = ctk.CTkFrame(self._legend_frame, fg_color="transparent")
            row.pack(fill="x", pady=1)
            swatch = tk.Canvas(row, width=16, height=16, bg=color,
                               highlightthickness=0)
            swatch.pack(side="left", padx=(0, 6))
            ctk.CTkLabel(row, text=mat, font=("Segoe UI", 11), anchor="w").pack(
                side="left"
            )

    # ------------------------------------------------ Mouse interaction
    def _well_at(self, x, y):
        """Return well_id at canvas coords, or None."""
        for ri, row in enumerate(ROW_LETTERS):
            for ci, col in enumerate(COL_NUMBERS):
                wx = LABEL_W + PAD + ci * (WELL_SIZE + PAD)
                wy = LABEL_H + PAD + ri * (WELL_SIZE + PAD)
                if wx <= x <= wx + WELL_SIZE and wy <= y <= wy + WELL_SIZE:
                    return f"{row}{col}"
        return None

    def _grid_pos(self, well_id):
        """Return (row_index, col_index) for a well_id like 'B3'."""
        ri = ROW_LETTERS.index(well_id[0])
        ci = COL_NUMBERS.index(int(well_id[1:]))
        return ri, ci

    def _wells_in_rect(self, x1, y1, x2, y2):
        """Return set of well_ids whose bounding box overlaps the rectangle."""
        # Normalise so (x1,y1) is top-left
        rx1, rx2 = min(x1, x2), max(x1, x2)
        ry1, ry2 = min(y1, y2), max(y1, y2)
        hits = set()
        for ri, row in enumerate(ROW_LETTERS):
            for ci, col in enumerate(COL_NUMBERS):
                wx = LABEL_W + PAD + ci * (WELL_SIZE + PAD)
                wy = LABEL_H + PAD + ri * (WELL_SIZE + PAD)
                # Overlap test: well rect [wx, wy, wx+WELL_SIZE, wy+WELL_SIZE]
                if wx + WELL_SIZE >= rx1 and wx <= rx2 and wy + WELL_SIZE >= ry1 and wy <= ry2:
                    hits.add(f"{row}{col}")
        return hits

    def _wells_in_range(self, well_a, well_b):
        """Return set of well_ids forming the rectangular block from well_a to well_b."""
        r1, c1 = self._grid_pos(well_a)
        r2, c2 = self._grid_pos(well_b)
        rmin, rmax = min(r1, r2), max(r1, r2)
        cmin, cmax = min(c1, c2), max(c1, c2)
        return {
            f"{ROW_LETTERS[r]}{COL_NUMBERS[c]}"
            for r in range(rmin, rmax + 1)
            for c in range(cmin, cmax + 1)
        }

    # --- Press: just record start, do NOT select yet ---
    def _on_press(self, event):
        self._drag_start = (event.x, event.y)
        self._is_dragging = False

    # --- Shift+Click: range from anchor to current well ---
    def _on_shift_click(self, event):
        well = self._well_at(event.x, event.y)
        if not well:
            return
        if self._anchor_well:
            self._selected_wells = self._wells_in_range(self._anchor_well, well)
        else:
            self._selected_wells = {well}
            self._anchor_well = well
        self._refresh_grid()

    # --- Ctrl+Click: toggle individual well ---
    def _on_ctrl_click(self, event):
        well = self._well_at(event.x, event.y)
        if well:
            if well in self._selected_wells:
                self._selected_wells.discard(well)
            else:
                self._selected_wells.add(well)
            self._anchor_well = well
            self._refresh_grid()

    # --- Drag: rubber-band rectangle selection ---
    def _on_drag(self, event):
        if self._drag_start is None:
            return
        sx, sy = self._drag_start
        dx = abs(event.x - sx)
        dy = abs(event.y - sy)

        # Activate drag mode once the mouse moves past the threshold
        if not self._is_dragging and (dx > self._DRAG_THRESHOLD or dy > self._DRAG_THRESHOLD):
            self._is_dragging = True

        if not self._is_dragging:
            return

        # Draw / update rubber-band rectangle
        if self._drag_rect_id:
            self._canvas.coords(self._drag_rect_id, sx, sy, event.x, event.y)
        else:
            self._drag_rect_id = self._canvas.create_rectangle(
                sx, sy, event.x, event.y,
                outline=SELECTED_RING, width=2, dash=(4, 4),
            )

        # Update selection: all wells overlapping the rectangle
        self._selected_wells = self._wells_in_rect(sx, sy, event.x, event.y)
        self._refresh_grid()

    # --- Release: finalise click vs drag ---
    def _on_release(self, event):
        # Remove rubber-band rectangle
        if self._drag_rect_id:
            self._canvas.delete(self._drag_rect_id)
            self._drag_rect_id = None

        if self._is_dragging:
            # Drag completed -- selection is already set from _on_drag
            # Set anchor to first well in selection (top-left) for Shift chaining
            if self._selected_wells:
                top_left = min(self._selected_wells,
                               key=lambda w: (ROW_LETTERS.index(w[0]), int(w[1:])))
                self._anchor_well = top_left
        else:
            # It was a plain click (no drag) -- select single well
            well = self._well_at(event.x, event.y)
            if well:
                self._selected_wells = {well}
                self._anchor_well = well
            else:
                self._selected_wells.clear()
            self._refresh_grid()

        self._drag_start = None
        self._is_dragging = False

    def _on_hover(self, well_id):
        plate = self._plates[self._current_plate]
        info = plate.get(well_id, {})
        mat = info.get("material", "") or "-"
        conc = info.get("concentration", "") or "-"
        content = info.get("content", "Empty")
        self._tooltip_var.set(
            f"{well_id}  |  Material: {mat}  |  Conc: {conc} ug/mL  |  Content: {content}"
        )

    # --------------------------------------------------- Assignment
    def _assign_selected(self):
        if not self._selected_wells:
            messagebox.showinfo("No Selection", "Select wells on the plate first.")
            return

        mat = self._mat_var.get().strip()
        content = self._content_var.get()
        conc_str = self._conc_var.get().replace(" (MHB)", "").strip()
        try:
            conc = int(conc_str)
        except ValueError:
            conc = 0

        plate = self._plates[self._current_plate]
        for well_id in self._selected_wells:
            plate[well_id] = {
                "material": mat,
                "concentration": conc,
                "content": content,
            }

        # Update material combo history
        if mat:
            existing = list(self._mat_combo.cget("values") or [])
            if mat not in existing:
                existing.append(mat)
                self._mat_combo.configure(values=existing)

        self._refresh_grid()
        n = len(self._selected_wells)
        self._app.set_status(f"Assigned {n} well(s) on plate {self._current_plate}")

    def _clear_selected(self):
        if not self._selected_wells:
            return
        plate = self._plates[self._current_plate]
        for well_id in self._selected_wells:
            plate[well_id] = {"material": "", "concentration": 0, "content": "Empty"}
        self._refresh_grid()
        self._app.set_status(f"Cleared {len(self._selected_wells)} well(s)")

    def _parse_series(self):
        """Parse the concentration series string into a list of floats in the
        order the user typed them.

        Preserving order matters for the fill-row buttons: typing the series
        in reverse (e.g. ``1024, 512, ..., 0``) flips the column-to-conc
        mapping from left-to-right ascending to descending. The
        manual-entry dropdown sorts a *copy* of these values for display
        only -- see ``_on_series_changed``.
        """
        raw = self._series_var.get()
        values = []
        for tok in raw.replace(";", ",").split(","):
            tok = tok.strip()
            if not tok:
                continue
            try:
                values.append(float(tok))
            except ValueError:
                pass
        return values

    def _on_series_changed(self, *_args):
        """Update the concentration dropdown whenever the series text changes."""
        values = sorted(self._parse_series())
        str_vals = [str(int(v)) if v == int(v) else str(v) for v in values]
        if not str_vals:
            str_vals = ["0"]
        self._conc_combo.configure(values=str_vals)

    def _on_fill_dir_changed(self, _value=None):
        """Mirror the segmented-button choice into ``self._fill_dir_var``.

        Runs whenever the user clicks the Horizontal / Vertical toggle.
        ``_value`` is whatever CTkSegmentedButton passes (the chosen label),
        but we read the canonical state straight off the widget so the
        method also works when called programmatically.
        """
        sel = self._fill_dir_segbtn.get()
        new_dir = "vertical" if "Vertical" in sel else "horizontal"
        self._fill_dir_var.set(new_dir)

    def _resolve_fill_axes(self, series):
        """Validate the current well selection against ``series`` and
        return the per-well concentration assignment respecting the
        currently-selected fill direction.

        Returns ``(plate, axis_label, walker_axis_values, replicate_axis_values,
        axis_to_conc, summary)`` on success, where:
          * ``axis_label`` is "row" / "column" -- describes which axis
            the series walks along.
          * ``walker_axis_values`` is the list of A..H letters or 1..12
            ints that the series maps to (one element per series entry).
          * ``replicate_axis_values`` are the perpendicular values --
            each gets the same per-well conc as a "replicate" stripe.
          * ``axis_to_conc`` is ``{axis_value: conc}``, in user-typed order.
          * ``summary`` is a short human-readable phrase used in the
            status bar.

        Returns ``None`` if validation fails (a message box has already
        been shown to the user explaining why).
        """
        if not self._selected_wells:
            messagebox.showinfo(
                "Select Wells",
                "Select wells on the plate first, then click this button."
            )
            return None
        if not series:
            messagebox.showwarning(
                "No Series",
                "The concentration series is empty. Enter comma-separated\n"
                "values in the 'Concentration Series' field first."
            )
            return None

        rows_involved = sorted({w[0] for w in self._selected_wells})
        cols_involved = sorted({int(w[1:]) for w in self._selected_wells})

        direction = self._fill_dir_var.get()
        if direction == "vertical":
            walker_axis = rows_involved          # series walks A..H
            replicate_axis = cols_involved
            axis_label = "row"
            other_label = "column"
        else:
            walker_axis = cols_involved          # series walks 1..12
            replicate_axis = rows_involved
            axis_label = "column"
            other_label = "row"

        if len(walker_axis) != len(series):
            messagebox.showwarning(
                f"{axis_label.title()} / Series Mismatch",
                f"Fill direction: {direction.upper()}.\n\n"
                f"You have {len(walker_axis)} {axis_label}(s) selected "
                f"but {len(series)} concentration(s) in the series.\n\n"
                f"Selected {axis_label}s: {walker_axis}\n"
                f"Series: {series}\n\n"
                "Adjust your selection or the series so they match.\n"
                "Tip: switch the 'Fill direction' control above the Quick "
                "Fill buttons if you meant the other axis."
            )
            return None

        axis_to_conc = dict(zip(walker_axis, list(series)))
        summary = (
            f"{direction} fill: {axis_label}s {walker_axis} -> "
            f"concentrations, with {other_label}s {replicate_axis} as replicates"
        )
        return (self._plates[self._current_plate], axis_label,
                walker_axis, replicate_axis, axis_to_conc, summary)

    def _well_id_for(self, axis_label, walker_value, replicate_value) -> str:
        """Compose a well id (e.g. "B5") from axis + replicate values
        according to the active fill direction."""
        if axis_label == "row":          # vertical: walker = row letter
            return f"{walker_value}{replicate_value}"
        return f"{replicate_value}{walker_value}"  # horizontal: walker = col

    def _fill_conc_series(self):
        """Fill the concentration series across the selected wells, walking
        the axis chosen by the Fill-direction selector. Replicates run
        perpendicular: every well on the same walker-axis value gets the
        same concentration."""
        series = self._parse_series()
        resolved = self._resolve_fill_axes(series)
        if resolved is None:
            return
        plate, axis_label, walker_axis, replicate_axis, axis_to_conc, summary = resolved

        mat = self._mat_var.get().strip()
        content = self._content_var.get()

        count = 0
        for replicate_value in replicate_axis:
            for walker_value, conc in axis_to_conc.items():
                well_id = self._well_id_for(axis_label, walker_value, replicate_value)
                plate[well_id] = {
                    "material": mat,
                    "concentration": conc,
                    "content": content,
                }
                count += 1

        if mat:
            existing = list(self._mat_combo.cget("values") or [])
            if mat not in existing:
                existing.append(mat)
                self._mat_combo.configure(values=existing)

        self._refresh_grid()
        self._app.set_status(f"Filled {count} well(s) ({summary})")

    def _fill_conc_only(self):
        """Apply the concentration series across the selected wells using
        the chosen Fill direction, preserving each well's existing material
        and content. Empty wells (no material) are skipped, so the import-
        then-relabel workflow doesn't accidentally promote blank cells
        to material wells."""
        series = self._parse_series()
        resolved = self._resolve_fill_axes(series)
        if resolved is None:
            return
        plate, axis_label, walker_axis, replicate_axis, axis_to_conc, summary = resolved

        updated = 0
        skipped_empty = 0
        for replicate_value in replicate_axis:
            for walker_value, conc in axis_to_conc.items():
                well_id = self._well_id_for(axis_label, walker_value, replicate_value)
                info = plate.get(well_id, {})
                mat = (info.get("material") or "").strip()
                if not mat:
                    skipped_empty += 1
                    continue
                plate[well_id] = {
                    "material": mat,
                    "concentration": conc,
                    "content": info.get("content", "Material Only"),
                }
                updated += 1

        self._refresh_grid()
        msg = f"Updated concentration on {updated} well(s) ({summary})"
        if skipped_empty:
            msg += f"; skipped {skipped_empty} empty well(s)"
        self._app.set_status(msg)

    def _flip_conc_direction(self):
        """Reverse concentrations along the active Fill direction within
        the current selection.

        Use this when the analysis script's "LAYOUT SANITY WARNING" fires
        and you realise the dilution series was actually pipetted in the
        opposite direction from what the GUI shows. Each filled well swaps
        its concentration with the well that mirrors it across the
        selection along the chosen axis -- material/content stay put.

        Example: if rows B-G are selected with concentrations
        [1000, 500, 250, 125, 62.5, 0] and Fill direction is Vertical,
        clicking this button changes them to [0, 62.5, 125, 250, 500, 1000].
        Empty wells are skipped (no concentration to swap).
        """
        if not self._selected_wells:
            messagebox.showinfo(
                "Select Wells",
                "Select wells on the plate first, then click this button."
            )
            return

        plate = self._plates[self._current_plate]
        rows_involved = sorted({w[0] for w in self._selected_wells})
        cols_involved = sorted({int(w[1:]) for w in self._selected_wells})

        direction = self._fill_dir_var.get()
        if direction == "vertical":
            walker_axis = rows_involved
            replicate_axis = cols_involved
            axis_label = "row"
        else:
            walker_axis = cols_involved
            replicate_axis = rows_involved
            axis_label = "column"

        if len(walker_axis) < 2:
            messagebox.showinfo(
                "Nothing to flip",
                f"Need at least 2 different {axis_label}s along the active "
                f"Fill direction ({direction}) to flip concentrations.\n\n"
                f"Selected {axis_label}s: {walker_axis}"
            )
            return

        flipped = 0
        for replicate_value in replicate_axis:
            # Snapshot the current concentrations along the walker axis for
            # this replicate stripe, then re-assign in reverse order. We
            # operate on a snapshot so the swap is well-defined even when
            # walker_axis has an odd length and the middle element maps
            # to itself.
            current_concs = []
            for walker_value in walker_axis:
                wid = self._well_id_for(axis_label, walker_value, replicate_value)
                info = plate.get(wid, {})
                current_concs.append(float(info.get("concentration", 0) or 0))
            new_concs = list(reversed(current_concs))
            for walker_value, new_conc in zip(walker_axis, new_concs):
                wid = self._well_id_for(axis_label, walker_value, replicate_value)
                info = plate.get(wid, {})
                if not (info.get("material") or "").strip():
                    continue  # skip empty wells -- nothing to flip
                info["concentration"] = new_conc
                flipped += 1

        self._refresh_grid()
        self._app.set_status(
            f"Flipped concentrations on {flipped} well(s) along {direction} axis"
        )

    def _select_all(self):
        self._selected_wells = set(self._well_items.keys())
        self._refresh_grid()

    def _deselect_all(self):
        self._selected_wells.clear()
        self._refresh_grid()

    # -------------------------------------------------- Save / Load
    def _save_layout(self):
        path = filedialog.asksaveasfilename(
            title="Save Plate Layout",
            defaultextension=".json",
            filetypes=[("JSON Files", "*.json")],
            initialdir=self._app.data_dir,
            initialfile="plate_layout.json",
        )
        if not path:
            return
        data = {
            "plates": self._plates,
            "material_order": list(self._material_colors.keys()),
            "plate_sources": self._plate_sources,
            "plot_groups": list(self._plot_groups),
        }
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f, indent=2, ensure_ascii=False)
        self._app.set_status(f"Layout saved to {os.path.basename(path)}")

    def _load_layout(self):
        path = filedialog.askopenfilename(
            title="Load Plate Layout",
            filetypes=[("JSON Files", "*.json")],
            initialdir=self._app.data_dir,
        )
        if not path:
            return
        try:
            with open(path, "r", encoding="utf-8") as f:
                data = json.load(f)
            self._plates = data.get("plates", {"x1": self._empty_plate()})
            if not self._plates:
                self._plates = {"x1": self._empty_plate()}
            self._plate_sources = {
                k: v for k, v in (data.get("plate_sources") or {}).items()
                if k in self._plates
            }
            # Restore plot groups -- only keep members that still exist on
            # some plate (so loading an old layout against a fresh dataset
            # doesn't keep dangling references).
            raw_groups = data.get("plot_groups") or []
            self._plot_groups = []
            present_mats = set()
            for plate in self._plates.values():
                for info in plate.values():
                    m = (info.get("material") or "").strip()
                    if m:
                        present_mats.add(m)
            for g in raw_groups:
                if not isinstance(g, dict):
                    continue
                name = (g.get("name") or "").strip()
                members = [m for m in (g.get("members") or []) if m in present_mats]
                if name and members:
                    self._plot_groups.append({"name": name, "members": members})

            self._current_plate = list(self._plates.keys())[0]
            self._selected_wells.clear()
            self._material_colors.clear()
            self._color_idx = 0
            all_mats = set()
            for plate in self._plates.values():
                for info in plate.values():
                    m = info.get("material", "")
                    if m:
                        all_mats.add(m)
            self._mat_combo.configure(values=sorted(all_mats))
            self._rebuild_tabs()
            self._refresh_grid()
            self._app.set_status(f"Layout loaded from {os.path.basename(path)}")
        except Exception as e:
            messagebox.showerror("Load Error", f"Failed to load layout:\n{e}")

    def _import_varioskan_layout(self):
        """Import a plate layout from a Varioskan .xls file.

        Behaviour: the imported layout is loaded into the **currently selected
        plate**. The plate's source file is also recorded so the analysis
        pages can pre-fill the input-file selector.

        Workflow this enables:

            click "+ Add Plate"  ->  select the new plate tab
            ->  click "Import from Varioskan"  ->  pick file
            (repeat for each plate)

        If the current plate already has annotated wells, the user is asked
        to confirm before its contents are replaced. If the source file
        contains more than one plate (rare; SkanIt usually exports one), the
        extra plates are appended after the current one as new ``xN`` tabs.
        """
        from gui.varioskan_layout_importer import (
            import_varioskan_layout, has_filled_layout,
        )

        path = filedialog.askopenfilename(
            title=f"Import Layout into '{self._current_plate}'",
            filetypes=[("Varioskan Files", "*.xls *.xlsx"), ("All Files", "*.*")],
            initialdir=self._app.data_dir,
        )
        if not path:
            return

        try:
            # ---- Layout-sheet sanity check + manual-entry fallback ------
            # Many older Varioskan/SkanIt files have an empty or malformed
            # Layout sheet. Rather than blocking the user, offer a fallback:
            # link the file to an empty plate so the analysis pipeline can
            # still find the measurement data via well coordinates while the
            # user fills in the well annotations manually (typically from a
            # plate photo taken during the experiment).
            layout_ok = False
            try:
                layout_ok = has_filled_layout(path)
            except Exception as exc:
                # Treat any reader error as "no usable layout" -- the user
                # can still proceed manually.
                print(f"[layout import] has_filled_layout failed: {exc}")

            imported = None
            if layout_ok:
                try:
                    imported = import_varioskan_layout(path)
                except Exception as exc:
                    print(f"[layout import] import_varioskan_layout failed: {exc}")
                    imported = None

            if not imported or all(
                self._count_filled_wells(p) == 0 for p in imported.values()
            ):
                # Empty / unparseable layout. Offer manual fallback.
                if not messagebox.askyesno(
                    "Layout Not Available - Use Manual Entry?",
                    "The Layout sheet in this Varioskan file is empty or "
                    "could not be parsed reliably.\n\n"
                    "You can still link this file to the current plate and "
                    "fill in well assignments manually -- the analysis "
                    "scripts read the measurement data by well position "
                    "(A1, B5, ...), not from the Layout sheet, so a "
                    "manually-defined plate works identically.\n\n"
                    "Tip: use the plate photo taken during the experiment "
                    "as your reference, then either click each well to "
                    "annotate it, or select a region and use Quick Fill / "
                    "Fill Concentrations Only.\n\n"
                    "Link this file to the current plate and continue with "
                    "an empty layout?",
                ):
                    return
                # Build an empty plate dict and treat it as "imported" so
                # the rest of the pipeline below stays a single code path.
                imported = {"x1": self._empty_plate()}

            # If the currently selected plate is already populated, ask first.
            if self._plate_has_content(self._current_plate):
                if not messagebox.askyesno(
                    "Replace Plate Contents?",
                    f"Plate '{self._current_plate}' already has annotated wells.\n\n"
                    f"Replace its contents with the layout from\n"
                    f"  {os.path.basename(path)}?",
                ):
                    return

            # Drop the imported plate keys (always 'x1', maybe 'x2'...) and
            # graft them onto the editor: the first imported plate goes into
            # the currently selected slot; any extras are appended.
            imported_plates = list(imported.values())
            target_keys = [self._current_plate]
            for _ in imported_plates[1:]:
                target_keys.append(self._allocate_plate_key())
            for key in target_keys[1:]:
                self._plates[key] = self._empty_plate()

            for tk_key, plate_wells in zip(target_keys, imported_plates):
                self._plates[tk_key] = plate_wells
                self._plate_sources[tk_key] = path

            n_wells = sum(
                1 for p in imported_plates
                for w in p.values()
                if w.get("material") or w.get("content", "Empty") != "Empty"
            )

            self._selected_wells.clear()
            # Stay on the plate the user had selected when they pressed Import.
            # (If multiple plates were imported, they're still only one click away.)
            self._current_plate = target_keys[0]

            # Rebuild the material combo from all plates so old entries persist.
            all_mats = set()
            for plate in self._plates.values():
                for info in plate.values():
                    m = info.get("material", "")
                    if m:
                        all_mats.add(m)
            self._mat_combo.configure(values=sorted(all_mats))

            self._rebuild_tabs()
            self._refresh_grid()
            extra = ""
            if len(target_keys) > 1:
                extra = f" (+ {len(target_keys) - 1} extra plate(s) appended)"
            self._app.set_status(
                f"Imported {n_wells} well(s) from {os.path.basename(path)} "
                f"into plate '{target_keys[0]}'{extra}"
            )
        except Exception as e:
            messagebox.showerror(
                "Import Error",
                f"Failed to import layout from Varioskan file:\n\n{e}"
            )

    def _link_file_manual(self):
        """Link a Varioskan .xls file to the current plate **without**
        attempting to parse the Layout sheet.

        Useful when:
          - The Layout sheet is known to be empty or malformed.
          - The user prefers to enter well annotations manually from a
            plate photo and just wants to associate the .xls so the
            analysis pages can pre-fill the input file.
        """
        path = filedialog.askopenfilename(
            title=f"Link Varioskan File to '{self._current_plate}' (Manual Fill)",
            filetypes=[("Varioskan Files", "*.xls *.xlsx"), ("All Files", "*.*")],
            initialdir=self._app.data_dir,
        )
        if not path:
            return

        # If the plate is already populated, ask before wiping it. The point
        # of "manual fill" is to start from a known-empty grid -- otherwise
        # the user can just re-import (which has its own confirmation).
        if self._plate_has_content(self._current_plate):
            if not messagebox.askyesno(
                "Replace Plate Contents?",
                f"Plate '{self._current_plate}' already has annotated wells.\n\n"
                "Linking this file with manual fill mode will RESET the plate "
                "to empty so you can re-annotate it from your plate photo.\n\n"
                "Continue?",
            ):
                return
            self._plates[self._current_plate] = self._empty_plate()

        self._plate_sources[self._current_plate] = path
        self._selected_wells.clear()
        self._refresh_grid()
        self._app.set_status(
            f"Linked {os.path.basename(path)} to plate "
            f"'{self._current_plate}' -- fill the wells manually using "
            "your plate photo as reference."
        )

    # ----------------------------------------------- import helpers
    def _plate_has_content(self, plate_key: str) -> bool:
        """True if the given plate has at least one annotated well."""
        plate = self._plates.get(plate_key, {})
        for well in plate.values():
            if well.get("material") or well.get("content", "Empty") != "Empty":
                return True
        return False

    def _count_filled_wells(self, plate_dict: dict) -> int:
        """Count annotated wells in a plate dict (material set OR
        content not ``Empty``). Used by the import fallback to decide whether
        a parsed Layout sheet actually contained anything useful."""
        n = 0
        for well in plate_dict.values():
            if well.get("material") or well.get("content", "Empty") != "Empty":
                n += 1
        return n

    def _allocate_plate_key(self) -> str:
        """Return the smallest unused ``xN`` plate key."""
        used = set()
        for key in self._plates:
            if key.startswith("x") and key[1:].isdigit():
                used.add(int(key[1:]))
        i = 1
        while i in used:
            i += 1
        return f"x{i}"

    # ------------------------------------------------------- Helpers
    def _empty_plate(self) -> dict:
        plate = {}
        for row in ROW_LETTERS:
            for col in COL_NUMBERS:
                plate[f"{row}{col}"] = {
                    "material": "",
                    "concentration": 0,
                    "content": "Empty",
                }
        return plate

    def _get_material_color(self, material: str) -> str:
        if material not in self._material_colors:
            self._material_colors[material] = MATERIAL_COLORS[
                self._color_idx % len(MATERIAL_COLORS)
            ]
            self._color_idx += 1
        return self._material_colors[material]

    # ----------------------------------------------- Material Manager
    def _collect_material_stats(self) -> dict:
        """Walk every plate and aggregate per-material statistics.

        Returns ``{material_name: {"wells": int, "plates": [plate_keys],
        "concentrations": sorted_unique_concs_list}}``. Used by the Material
        Manager dialog to show the user how many replicates each name has
        and which concentrations they cover across all plates.
        """
        stats = {}
        for plate_key, wells in self._plates.items():
            for well_id, info in wells.items():
                mat = (info.get("material") or "").strip()
                if not mat:
                    continue
                entry = stats.setdefault(mat, {
                    "wells": 0, "plates": set(), "concentrations": set(),
                })
                entry["wells"] += 1
                entry["plates"].add(plate_key)
                try:
                    entry["concentrations"].add(float(info.get("concentration", 0) or 0))
                except (TypeError, ValueError):
                    pass

        # Convert sets to sorted lists for deterministic display.
        for mat, entry in stats.items():
            entry["plates"] = sorted(entry["plates"])
            entry["concentrations"] = sorted(entry["concentrations"])
        return stats

    def _rename_material(self, old_name: str, new_name: str) -> int:
        """Rename a material everywhere it appears in any plate, returning the
        number of wells changed. If ``new_name`` already exists in some wells
        the two names are effectively merged: every well now uses ``new_name``,
        and the analysis pipeline (which groups by ``(material, concentration)``)
        will average their replicates together automatically.
        """
        old_name = (old_name or "").strip()
        new_name = (new_name or "").strip()
        if not old_name or not new_name or old_name == new_name:
            return 0

        changed = 0
        for plate in self._plates.values():
            for well_id, info in plate.items():
                if (info.get("material") or "").strip() == old_name:
                    info["material"] = new_name
                    changed += 1

        # Reuse the old colour for the merged name when there isn't one yet.
        if new_name not in self._material_colors and old_name in self._material_colors:
            self._material_colors[new_name] = self._material_colors[old_name]
        if old_name in self._material_colors:
            self._material_colors.pop(old_name, None)

        # Keep plot groups in sync: rewrite member references and dedupe.
        for g in self._plot_groups:
            new_members = []
            for m in g["members"]:
                m2 = new_name if m == old_name else m
                if m2 not in new_members:
                    new_members.append(m2)
            g["members"] = new_members
        # Drop any group that ended up empty (e.g. its only member was cleared).
        self._plot_groups = [g for g in self._plot_groups if g["members"]]

        return changed

    def _open_material_manager(self):
        """Open a dialog showing every unique material with replicate stats
        and a per-row Rename button. Renaming to an existing name merges
        the two -- exactly what triplicate plates with name mismatches need.
        """
        stats = self._collect_material_stats()

        win = ctk.CTkToplevel(self)
        win.title("Manage Materials")
        win.geometry("780x560")
        win.transient(self.winfo_toplevel())
        try:
            win.grab_set()
        except tk.TclError:
            pass

        ctk.CTkLabel(
            win, text="Manage Materials Across Plates",
            font=("Segoe UI", 16, "bold"),
        ).pack(pady=(12, 4))

        ctk.CTkLabel(
            win,
            text=(
                "The analysis groups replicates by (material name, concentration), "
                "so wells sharing the same material name across multiple plates "
                "are already averaged automatically.\n"
                "Use this dialog to UNIFY names that should be treated as the "
                "same material -- e.g. rename 'AgInS2 x1' and 'AgInS2 x2' both to "
                "'AgInS2' and they will be merged."
            ),
            font=("Segoe UI", 11), text_color="gray70",
            justify="left", wraplength=720,
        ).pack(fill="x", padx=16, pady=(0, 8))

        # Header strip.
        header = ctk.CTkFrame(win, fg_color="gray25")
        header.pack(fill="x", padx=16, pady=(0, 2))
        for txt, w in [("Material", 220), ("Wells", 60), ("Plates", 200),
                       ("Concentrations", 180), ("", 80)]:
            ctk.CTkLabel(header, text=txt, width=w, anchor="w",
                         font=("Segoe UI", 12, "bold")).pack(
                side="left", padx=4, pady=4
            )

        # Scrollable list of materials.
        listbox = ctk.CTkScrollableFrame(win, fg_color="transparent")
        listbox.pack(fill="both", expand=True, padx=16, pady=(0, 8))

        if not stats:
            ctk.CTkLabel(
                listbox, text="No materials assigned yet.",
                text_color="gray60",
            ).pack(pady=12)

        def fmt_concs(vals):
            if not vals:
                return ""
            parts = [f"{v:g}" for v in vals]
            if len(parts) > 6:
                parts = parts[:5] + [f"... (+{len(parts) - 5} more)"]
            return ", ".join(parts)

        # We capture a closure-stable reference to `stats` so the rename
        # buttons keep working as the dialog stays open.
        def make_rename_handler(old_name):
            def handler():
                from tkinter import simpledialog
                # Build a hint of existing names so the user can spot the
                # canonical one to merge into.
                existing = sorted(stats.keys())
                hint = ("Type the new name. Renaming to an EXISTING name "
                        "merges them -- analysis will average their "
                        "replicates together.\n\n"
                        f"Current materials: {', '.join(existing)}")
                new = simpledialog.askstring(
                    "Rename Material", hint, initialvalue=old_name, parent=win,
                )
                if new is None:
                    return
                new = new.strip()
                if not new or new == old_name:
                    return
                merging = new in stats
                changed = self._rename_material(old_name, new)
                if changed == 0:
                    return
                self._refresh_grid()
                # Refresh the legend / dialog by re-opening.
                msg = (f"Renamed {changed} well(s): {old_name!r} -> {new!r}"
                       + (" (merged into existing material)" if merging else ""))
                self._app.set_status(msg)
                win.destroy()
                self._open_material_manager()
            return handler

        def make_clear_handler(mat_name):
            def handler():
                if not messagebox.askyesno(
                    "Clear Material",
                    f"Clear all wells assigned to '{mat_name}'?\n\n"
                    "Their concentrations and content labels will be reset.",
                    parent=win,
                ):
                    return
                cleared = 0
                for plate in self._plates.values():
                    for info in plate.values():
                        if (info.get("material") or "").strip() == mat_name:
                            info["material"] = ""
                            info["concentration"] = 0
                            info["content"] = "Empty"
                            cleared += 1
                self._material_colors.pop(mat_name, None)
                # Remove the cleared material from any plot group, dropping
                # groups that end up empty.
                for g in self._plot_groups:
                    g["members"] = [m for m in g["members"] if m != mat_name]
                self._plot_groups = [g for g in self._plot_groups if g["members"]]
                self._refresh_grid()
                self._app.set_status(
                    f"Cleared {cleared} well(s) previously assigned to "
                    f"{mat_name!r}."
                )
                win.destroy()
                self._open_material_manager()
            return handler

        for mat in sorted(stats.keys()):
            entry = stats[mat]
            row = ctk.CTkFrame(listbox, fg_color="gray18")
            row.pack(fill="x", pady=1)

            color = self._material_colors.get(mat, "#888888")
            color_dot = ctk.CTkLabel(
                row, text="\u25CF", text_color=color,
                font=("Segoe UI", 18), width=14,
            )
            color_dot.pack(side="left", padx=(4, 0))

            ctk.CTkLabel(
                row, text=mat, width=206, anchor="w",
                font=("Segoe UI", 12, "bold"),
            ).pack(side="left", padx=4)
            ctk.CTkLabel(
                row, text=str(entry["wells"]), width=60, anchor="w",
            ).pack(side="left", padx=4)
            ctk.CTkLabel(
                row, text=", ".join(entry["plates"]), width=200, anchor="w",
                text_color="gray70",
            ).pack(side="left", padx=4)
            ctk.CTkLabel(
                row, text=fmt_concs(entry["concentrations"]), width=180,
                anchor="w", text_color="gray70",
            ).pack(side="left", padx=4)

            btn_col = ctk.CTkFrame(row, fg_color="transparent")
            btn_col.pack(side="right", padx=4)
            ctk.CTkButton(
                btn_col, text="Rename", width=80, height=26,
                command=make_rename_handler(mat),
            ).pack(side="top", pady=1)
            ctk.CTkButton(
                btn_col, text="Clear", width=80, height=26,
                fg_color="#773333", hover_color="#993333",
                command=make_clear_handler(mat),
            ).pack(side="top", pady=1)

        # Footer with merge summary preview.
        footer = ctk.CTkFrame(win, fg_color="gray18")
        footer.pack(fill="x", padx=16, pady=(0, 8))

        n_unique = len(stats)
        total_wells = sum(e["wells"] for e in stats.values())
        n_plates_overall = len({p for e in stats.values() for p in e["plates"]})
        ctk.CTkLabel(
            footer,
            text=(f"{n_unique} unique material(s) across {n_plates_overall} "
                  f"plate(s); {total_wells} well(s) annotated total. "
                  "Wells with the same name are averaged together at analysis time."),
            font=("Segoe UI", 11), text_color="#2D9CDB",
            anchor="w", justify="left", wraplength=720,
        ).pack(fill="x", padx=8, pady=6)

        ctk.CTkButton(
            win, text="Close", width=100, command=win.destroy,
        ).pack(pady=(4, 12))

    # ------------------------------------------------- Plot Group Manager
    def _open_plot_groups(self):
        """Dialog for defining named plot groups.

        Each group has a display name and a list of materials. The analysis
        scripts read these from ``PLOT_GROUPS`` in experiment_config.py and,
        when the user has the ``plot_groups`` plot toggle enabled, produce
        one combined PNG per group overlaying every member.

        Materials keep their distinct names in the xlsx output -- groups
        only affect plotting, so the xlsx still reports per-material
        replicate counts.
        """
        all_materials = sorted(self._collect_material_stats().keys())

        win = ctk.CTkToplevel(self)
        win.title("Manage Plot Groups")
        win.geometry("760x600")
        win.transient(self.winfo_toplevel())
        try:
            win.grab_set()
        except tk.TclError:
            pass

        ctk.CTkLabel(
            win, text="Plot Groups",
            font=("Segoe UI", 16, "bold"),
        ).pack(pady=(12, 4))

        ctk.CTkLabel(
            win,
            text=(
                "Define groups to bundle multiple materials onto the same "
                "plot. When the 'Plot groups overlay' option is ticked on an "
                "analysis page, each group becomes one PNG with every member "
                "overlaid for direct comparison.\n"
                "Material names in the xlsx output stay distinct -- groups "
                "only affect plotting."
            ),
            font=("Segoe UI", 11), text_color="gray70",
            justify="left", wraplength=700,
        ).pack(fill="x", padx=16, pady=(0, 8))

        if not all_materials:
            ctk.CTkLabel(
                win,
                text="No materials assigned to wells yet -- add some on the "
                     "plate, then come back here.",
                text_color="gray60",
            ).pack(pady=20)
            ctk.CTkButton(
                win, text="Close", width=100, command=win.destroy,
            ).pack(pady=(4, 12))
            return

        listbox = ctk.CTkScrollableFrame(win, fg_color="transparent")
        listbox.pack(fill="both", expand=True, padx=16, pady=(0, 8))

        def reopen():
            win.destroy()
            self._open_plot_groups()

        def edit_group(index):
            existing = self._plot_groups[index] if index is not None else None
            self._open_plot_group_editor(
                all_materials, existing,
                on_save=lambda name, members: self._upsert_plot_group(
                    index, name, members
                ) or reopen(),
            )

        def delete_group(index):
            g = self._plot_groups[index]
            if not messagebox.askyesno(
                "Delete Group",
                f"Delete plot group '{g['name']}'?",
                parent=win,
            ):
                return
            self._plot_groups.pop(index)
            self._app.set_status(f"Deleted plot group '{g['name']}'.")
            reopen()

        if not self._plot_groups:
            ctk.CTkLabel(
                listbox,
                text="No plot groups defined yet. Click '+ New Group' below.",
                text_color="gray60",
            ).pack(pady=12)

        for idx, g in enumerate(self._plot_groups):
            row = ctk.CTkFrame(listbox, fg_color="gray18")
            row.pack(fill="x", pady=2)
            ctk.CTkLabel(
                row, text=g["name"], width=200, anchor="w",
                font=("Segoe UI", 12, "bold"),
            ).pack(side="left", padx=8)
            members_text = ", ".join(g["members"]) if g["members"] else "(empty)"
            if len(members_text) > 60:
                members_text = members_text[:57] + "..."
            ctk.CTkLabel(
                row,
                text=f"{len(g['members'])} member(s): {members_text}",
                anchor="w", text_color="gray70",
            ).pack(side="left", padx=8, fill="x", expand=True)
            btns = ctk.CTkFrame(row, fg_color="transparent")
            btns.pack(side="right", padx=4)
            ctk.CTkButton(
                btns, text="Edit", width=70, height=26,
                command=lambda i=idx: edit_group(i),
            ).pack(side="left", padx=2)
            ctk.CTkButton(
                btns, text="Delete", width=70, height=26,
                fg_color="#773333", hover_color="#993333",
                command=lambda i=idx: delete_group(i),
            ).pack(side="left", padx=2)

        bottom = ctk.CTkFrame(win, fg_color="transparent")
        bottom.pack(fill="x", padx=16, pady=(0, 12))
        ctk.CTkButton(
            bottom, text="+ New Group", width=140, height=34,
            fg_color="#7A4FB0", hover_color="#9460D0",
            command=lambda: edit_group(None),
        ).pack(side="left")
        ctk.CTkButton(
            bottom, text="Close", width=100, height=34,
            command=win.destroy,
        ).pack(side="right")

    def _open_plot_group_editor(self, all_materials, existing, on_save):
        """Modal editor for a single plot group: name + multi-select members.

        ``existing`` is ``None`` for a new group or the group dict to edit.
        ``on_save(name, members)`` is invoked with the user's choices when
        they hit Save (and only if the inputs validate).
        """
        edit = ctk.CTkToplevel(self)
        edit.title("Plot Group" if existing else "New Plot Group")
        edit.geometry("520x540")
        edit.transient(self.winfo_toplevel())
        try:
            edit.grab_set()
        except tk.TclError:
            pass

        ctk.CTkLabel(
            edit, text="Group Name:", anchor="w",
            font=("Segoe UI", 12, "bold"),
        ).pack(fill="x", padx=16, pady=(12, 2))
        name_var = tk.StringVar(value=existing["name"] if existing else "")
        ctk.CTkEntry(edit, textvariable=name_var, width=480).pack(
            padx=16, pady=(0, 10)
        )

        ctk.CTkLabel(
            edit, text="Members (tick the materials to include):",
            font=("Segoe UI", 12, "bold"),
            anchor="w",
        ).pack(fill="x", padx=16, pady=(4, 2))

        members_frame = ctk.CTkScrollableFrame(edit)
        members_frame.pack(fill="both", expand=True, padx=16, pady=(0, 8))

        existing_members = set(existing["members"]) if existing else set()
        member_vars = {}
        for mat in all_materials:
            v = tk.BooleanVar(value=mat in existing_members)
            ctk.CTkCheckBox(members_frame, text=mat, variable=v).pack(
                anchor="w", padx=8, pady=2
            )
            member_vars[mat] = v

        def save():
            name = name_var.get().strip()
            members = [m for m, v in member_vars.items() if v.get()]
            if not name:
                messagebox.showerror(
                    "Missing Name", "Group name cannot be empty.",
                    parent=edit,
                )
                return
            if len(members) < 1:
                messagebox.showerror(
                    "No Members", "Select at least one material.",
                    parent=edit,
                )
                return
            edit.destroy()
            on_save(name, members)

        btn_row = ctk.CTkFrame(edit, fg_color="transparent")
        btn_row.pack(fill="x", padx=16, pady=(4, 12))
        ctk.CTkButton(
            btn_row, text="Save", width=100, height=34,
            fg_color="#2D6CDF", hover_color="#3D7CEF",
            command=save,
        ).pack(side="right", padx=4)
        ctk.CTkButton(
            btn_row, text="Cancel", width=100, height=34,
            fg_color="transparent", border_width=1,
            command=edit.destroy,
        ).pack(side="right", padx=4)

    def _upsert_plot_group(self, index, name, members):
        """Create or update a plot group; returns the new/updated entry."""
        new_group = {"name": name, "members": list(members)}
        if index is None:
            self._plot_groups.append(new_group)
            self._app.set_status(
                f"Plot group '{name}' created with {len(members)} member(s)."
            )
        else:
            self._plot_groups[index] = new_group
            self._app.set_status(
                f"Plot group '{name}' updated ({len(members)} member(s))."
            )
        return new_group

    # ------------------------------------------------------- Public API
    def get_layout(self) -> dict:
        """Return the full plate layout for config generation."""
        return {
            "plates": self._plates,
            "material_order": list(self._material_colors.keys()),
            "plate_sources": dict(self._plate_sources),
            "plot_groups": [
                {"name": g["name"], "members": list(g["members"])}
                for g in self._plot_groups
            ],
        }

    def get_plate_sources(self) -> dict:
        """Return ``{plate_key: source_file_path}`` for plates imported from
        Varioskan files. Manually-built plates are absent from the result.
        Used by the analysis pages to auto-fill the input-file selector."""
        return dict(self._plate_sources)
