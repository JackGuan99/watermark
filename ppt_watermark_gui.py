#!/usr/bin/env python3
"""Desktop UI for PPT watermark/logo add/remove tool."""

from __future__ import annotations

import os
import sys
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Inches

from watermark_ppt import (
    ACTION_CHOICES,
    APP_VERSION,
    DEFAULT_LOGO_OPACITY,
    DEFAULT_LOGO_SCALE,
    DEFAULT_PREVIEW_SLIDES,
    DEFAULT_REMOVE_TOLERANCE,
    DEFAULT_WATERMARK_OPACITY,
    DEFAULT_WATERMARK_SCALE,
    MODE_CHOICES,
    POSITION_CHOICES,
    UNIT_CHOICES,
    WatermarkOptions,
    add_watermark_to_ppt,
    emu_to_unit,
    get_slide_preview_models,
    get_slide_size_emu,
    remove_asset_from_ppt,
)


def ensure_tk_environment() -> None:
    """Best-effort setup for Tcl/Tk lookup in conda-based environments."""
    tcl_env = os.environ.get("TCL_LIBRARY")
    tk_env = os.environ.get("TK_LIBRARY")
    if tcl_env and tk_env and Path(tcl_env).exists() and Path(tk_env).exists():
        return

    candidate_lib_dirs: list[Path] = []

    conda_exe = os.environ.get("CONDA_EXE")
    if conda_exe:
        conda_root = Path(conda_exe).resolve().parent.parent
        candidate_lib_dirs.append(conda_root / "Library" / "lib")

    candidate_lib_dirs.append(Path(sys.prefix) / "Library" / "lib")
    candidate_lib_dirs.append(Path(sys.base_prefix) / "Library" / "lib")
    candidate_lib_dirs.append(Path(sys.executable).resolve().parent.parent / "Library" / "lib")

    seen: set[str] = set()
    for lib_dir in candidate_lib_dirs:
        key = str(lib_dir).lower()
        if key in seen:
            continue
        seen.add(key)

        tcl_path = lib_dir / "tcl8.6"
        tk_path = lib_dir / "tk8.6"
        if tcl_path.exists() and tk_path.exists():
            os.environ["TCL_LIBRARY"] = str(tcl_path)
            os.environ["TK_LIBRARY"] = str(tk_path)
            return


class WatermarkApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title(f"PPT Asset Tool v{APP_VERSION}")
        self.geometry("900x740")
        self.minsize(900, 740)

        self.input_var = tk.StringVar()
        self.image_var = tk.StringVar()
        self.output_var = tk.StringVar()

        self.action_var = tk.StringVar(value="add")
        self.mode_var = tk.StringVar(value="watermark")
        self.position_var = tk.StringVar(value="bottom-right")
        self.unit_var = tk.StringVar(value="cm")

        self.x_var = tk.StringVar()
        self.y_var = tk.StringVar()
        self.margin_var = tk.StringVar(value="1.0")
        self.width_var = tk.StringVar()
        self.height_var = tk.StringVar()
        self.scale_var = tk.StringVar(value=str(DEFAULT_WATERMARK_SCALE))
        self.logo_scale_var = tk.StringVar(value=str(DEFAULT_LOGO_SCALE))
        self.opacity_var = tk.StringVar(value=str(DEFAULT_WATERMARK_OPACITY))
        self.remove_tolerance_var = tk.StringVar(value=str(DEFAULT_REMOVE_TOLERANCE))

        self.remove_bg_var = tk.BooleanVar(value=False)
        self.status_var = tk.StringVar(value="Ready")

        self._build_ui()
        self._update_custom_state()
        self._sync_action_state()

    def _build_ui(self) -> None:
        frame = ttk.Frame(self, padding=16)
        frame.pack(fill=tk.BOTH, expand=True)

        title = ttk.Label(
            frame,
            text=f"PPT Add/Remove Watermark-Logo Tool  v{APP_VERSION}",
            font=("Segoe UI", 14, "bold"),
        )
        title.grid(row=0, column=0, columnspan=3, sticky="w", pady=(0, 12))

        self.input_entry, self.input_button = self._add_file_row(
            frame,
            row=1,
            label="Input PPTX",
            variable=self.input_var,
            browse_callback=self._browse_input,
            browse_text="Browse",
        )
        self.image_entry, self.image_button = self._add_file_row(
            frame,
            row=2,
            label="Image (for add action)",
            variable=self.image_var,
            browse_callback=self._browse_image,
            browse_text="Browse",
        )
        self.output_entry, self.output_button = self._add_file_row(
            frame,
            row=3,
            label="Output PPTX",
            variable=self.output_var,
            browse_callback=self._browse_output,
            browse_text="Save As",
        )

        ttk.Label(frame, text="Action").grid(row=4, column=0, sticky="w", pady=(8, 4))
        self.action_combo = ttk.Combobox(
            frame,
            textvariable=self.action_var,
            values=ACTION_CHOICES,
            state="readonly",
        )
        self.action_combo.grid(row=4, column=1, sticky="ew", pady=(8, 4))
        self.action_combo.bind("<<ComboboxSelected>>", lambda _e: self._on_action_change())

        ttk.Label(frame, text="Mode (add only)").grid(row=5, column=0, sticky="w", pady=4)
        self.mode_combo = ttk.Combobox(
            frame,
            textvariable=self.mode_var,
            values=MODE_CHOICES,
            state="readonly",
        )
        self.mode_combo.grid(row=5, column=1, sticky="ew", pady=4)
        self.mode_combo.bind("<<ComboboxSelected>>", lambda _e: self._on_mode_change())
        self.remove_bg_check = ttk.Checkbutton(frame, text="Remove image background", variable=self.remove_bg_var)
        self.remove_bg_check.grid(
            row=5,
            column=2,
            sticky="w",
            padx=(8, 0),
            pady=4,
        )

        ttk.Label(frame, text="Position").grid(row=6, column=0, sticky="w", pady=4)
        self.position_combo = ttk.Combobox(
            frame,
            textvariable=self.position_var,
            values=POSITION_CHOICES,
            state="readonly",
        )
        self.position_combo.grid(row=6, column=1, sticky="ew", pady=4)
        self.position_combo.bind("<<ComboboxSelected>>", lambda _e: self._update_custom_state())
        ttk.Button(frame, text="Pick on slide", command=self._pick_position_by_click).grid(
            row=6,
            column=2,
            sticky="ew",
            padx=(8, 0),
            pady=4,
        )

        ttk.Label(frame, text="Unit").grid(row=7, column=0, sticky="w", pady=4)
        self.unit_combo = ttk.Combobox(
            frame,
            textvariable=self.unit_var,
            values=UNIT_CHOICES,
            state="readonly",
        )
        self.unit_combo.grid(row=7, column=1, sticky="ew", pady=4)

        self.x_entry = self._add_labeled_entry(frame, row=8, label="Custom X", variable=self.x_var)
        self.y_entry = self._add_labeled_entry(frame, row=9, label="Custom Y", variable=self.y_var)

        self.margin_entry = self._add_labeled_entry(frame, row=10, label="Margin", variable=self.margin_var)
        self.width_entry = self._add_labeled_entry(frame, row=11, label="Width (add optional)", variable=self.width_var)
        self.height_entry = self._add_labeled_entry(frame, row=12, label="Height (add optional)", variable=self.height_var)
        self.scale_entry = self._add_labeled_entry(frame, row=13, label="Watermark Scale (add)", variable=self.scale_var)
        self.logo_scale_entry = self._add_labeled_entry(frame, row=14, label="Logo Scale (add)", variable=self.logo_scale_var)
        self.opacity_entry = self._add_labeled_entry(frame, row=15, label="Opacity (add optional)", variable=self.opacity_var)
        self.remove_tol_entry = self._add_labeled_entry(
            frame,
            row=16,
            label="Remove Tolerance (remove)",
            variable=self.remove_tolerance_var,
        )

        self.run_button = ttk.Button(frame, text="Generate PPT", command=self._start)
        self.run_button.grid(row=17, column=0, columnspan=3, sticky="ew", pady=(16, 8))

        status = ttk.Label(frame, textvariable=self.status_var, foreground="#1f5aa6")
        status.grid(row=18, column=0, columnspan=3, sticky="w")

        note = ttk.Label(
            frame,
            text=(
                "Tip: Pick on slide will preload several PPT pages as previews for coordinate selection. "
                "For remove action, app removes one matching picture per slide and skips non-matching slides."
            ),
            foreground="#666666",
            wraplength=860,
        )
        note.grid(row=19, column=0, columnspan=3, sticky="w", pady=(8, 0))

        frame.columnconfigure(1, weight=1)

    def _add_file_row(
        self,
        parent: ttk.Frame,
        row: int,
        label: str,
        variable: tk.StringVar,
        browse_callback,
        browse_text: str,
    ) -> tuple[ttk.Entry, ttk.Button]:
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", pady=4)
        entry = ttk.Entry(parent, textvariable=variable)
        entry.grid(row=row, column=1, sticky="ew", pady=4)
        button = ttk.Button(parent, text=browse_text, command=browse_callback)
        button.grid(row=row, column=2, sticky="ew", padx=(8, 0), pady=4)
        return entry, button

    def _add_labeled_entry(
        self,
        parent: ttk.Frame,
        row: int,
        label: str,
        variable: tk.StringVar,
    ) -> ttk.Entry:
        ttk.Label(parent, text=label).grid(row=row, column=0, sticky="w", pady=4)
        entry = ttk.Entry(parent, textvariable=variable)
        entry.grid(row=row, column=1, sticky="ew", pady=4)
        return entry

    def _suggest_output_path(self, input_path: Path) -> Path:
        action_suffix = "added" if self.action_var.get().strip() == "add" else "removed"
        return input_path.with_name(f"{input_path.stem}_v{APP_VERSION}_{action_suffix}.pptx")

    def _browse_input(self) -> None:
        path = filedialog.askopenfilename(
            title="Select Input PPTX",
            filetypes=[("PowerPoint", "*.pptx")],
        )
        if not path:
            return
        self.input_var.set(path)

        if not self.output_var.get().strip():
            input_path = Path(path)
            self.output_var.set(str(self._suggest_output_path(input_path)))

    def _browse_image(self) -> None:
        path = filedialog.askopenfilename(
            title="Select Image",
            filetypes=[("Image Files", "*.png;*.jpg;*.jpeg;*.bmp;*.webp"), ("All Files", "*.*")],
        )
        if path:
            self.image_var.set(path)

    def _browse_output(self) -> None:
        initial = self.output_var.get().strip() or f"output_v{APP_VERSION}.pptx"
        path = filedialog.asksaveasfilename(
            title="Save Output PPTX",
            defaultextension=".pptx",
            initialfile=Path(initial).name,
            filetypes=[("PowerPoint", "*.pptx")],
        )
        if path:
            self.output_var.set(path)

    def _on_action_change(self) -> None:
        self._sync_action_state()

        input_path_str = self.input_var.get().strip()
        if input_path_str and not self.output_var.get().strip():
            self.output_var.set(str(self._suggest_output_path(Path(input_path_str))))

    def _sync_action_state(self) -> None:
        is_add = self.action_var.get().strip() == "add"

        self.image_entry.configure(state="normal" if is_add else "disabled")
        self.image_button.configure(state="normal" if is_add else "disabled")
        self.mode_combo.configure(state="readonly" if is_add else "disabled")
        self.remove_bg_check.configure(state="normal" if is_add else "disabled")

        add_only_entries = [
            self.width_entry,
            self.height_entry,
            self.scale_entry,
            self.logo_scale_entry,
            self.opacity_entry,
        ]
        for entry in add_only_entries:
            entry.configure(state="normal" if is_add else "disabled")

        self.remove_tol_entry.configure(state="disabled" if is_add else "normal")

        self.run_button.configure(text="Generate PPT" if is_add else "Remove Asset by Position")

    def _on_mode_change(self) -> None:
        current = self.opacity_var.get().strip()
        mode = self.mode_var.get().strip()

        if mode == "logo":
            if current in {"", str(DEFAULT_WATERMARK_OPACITY)}:
                self.opacity_var.set(str(DEFAULT_LOGO_OPACITY))
        else:
            if current in {"", str(DEFAULT_LOGO_OPACITY)}:
                self.opacity_var.set(str(DEFAULT_WATERMARK_OPACITY))

    def _update_custom_state(self) -> None:
        state = "normal" if self.position_var.get() == "custom" else "disabled"
        self.x_entry.configure(state=state)
        self.y_entry.configure(state=state)

    def _load_picker_preview_data(self) -> tuple[int, int, list[list[tuple[int, int, int, int, int]]]]:
        input_file = self.input_var.get().strip()
        if input_file:
            return get_slide_preview_models(input_file, max_slides=DEFAULT_PREVIEW_SLIDES)

        # Fallback without input file.
        slide_w, slide_h = int(Inches(13.333)), int(Inches(7.5))
        return slide_w, slide_h, [[]]

    def _draw_slide_wireframe(
        self,
        canvas: tk.Canvas,
        canvas_w: int,
        canvas_h: int,
        slide_w: int,
        slide_h: int,
        shapes: list[tuple[int, int, int, int, int]],
        marker_ratio: tuple[float, float] | None,
    ) -> None:
        canvas.delete("all")

        canvas.create_rectangle(1, 1, canvas_w - 1, canvas_h - 1, fill="white", outline="#808080", width=1)
        canvas.create_line(canvas_w / 2, 0, canvas_w / 2, canvas_h, fill="#ebebeb")
        canvas.create_line(0, canvas_h / 2, canvas_w, canvas_h / 2, fill="#ebebeb")

        scale_x = canvas_w / max(slide_w, 1)
        scale_y = canvas_h / max(slide_h, 1)

        for left, top, width, height, shape_type in shapes:
            x1 = max(int(left * scale_x), 0)
            y1 = max(int(top * scale_y), 0)
            x2 = min(int((left + width) * scale_x), canvas_w)
            y2 = min(int((top + height) * scale_y), canvas_h)
            if x2 <= x1 or y2 <= y1:
                continue

            if shape_type == int(MSO_SHAPE_TYPE.PICTURE):
                fill = "#d6eaff"
                outline = "#87b4e2"
            elif shape_type == int(MSO_SHAPE_TYPE.PLACEHOLDER):
                fill = "#eeeeee"
                outline = "#b5b5b5"
            else:
                fill = "#e9f7e9"
                outline = "#9ac89a"

            canvas.create_rectangle(x1, y1, x2, y2, fill=fill, outline=outline, width=1)

        if marker_ratio is not None:
            mx = int(marker_ratio[0] * canvas_w)
            my = int(marker_ratio[1] * canvas_h)
            canvas.create_line(mx - 10, my, mx + 10, my, fill="#d90429", width=2)
            canvas.create_line(mx, my - 10, mx, my + 10, fill="#d90429", width=2)
            canvas.create_oval(mx - 4, my - 4, mx + 4, my + 4, fill="#d90429", outline="")

    def _pick_position_by_click(self) -> None:
        try:
            slide_w, slide_h, preview_slides = self._load_picker_preview_data()
        except Exception as exc:
            messagebox.showerror("Cannot load slide preview", str(exc))
            return

        popup = tk.Toplevel(self)
        popup.title("Pick Position")
        popup.transient(self)
        popup.grab_set()

        wrapper = ttk.Frame(popup, padding=12)
        wrapper.pack(fill=tk.BOTH, expand=True)

        info_var = tk.StringVar(
            value=(
                f"Loaded {len(preview_slides)} slide preview(s). "
                "Select a slide on the left and click the large preview to set X/Y."
            )
        )
        ttk.Label(wrapper, textvariable=info_var).pack(anchor="w", pady=(0, 8))

        content = ttk.Frame(wrapper)
        content.pack(fill=tk.BOTH, expand=True)

        left_panel = ttk.Frame(content)
        left_panel.pack(side=tk.LEFT, fill=tk.Y)

        right_panel = ttk.Frame(content)
        right_panel.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(12, 0))

        thumb_canvas = tk.Canvas(left_panel, width=220, height=560, highlightthickness=1, highlightbackground="#b0b0b0")
        thumb_scroll = ttk.Scrollbar(left_panel, orient="vertical", command=thumb_canvas.yview)
        thumb_canvas.configure(yscrollcommand=thumb_scroll.set)
        thumb_canvas.pack(side=tk.LEFT, fill=tk.Y)
        thumb_scroll.pack(side=tk.LEFT, fill=tk.Y)

        thumb_container = ttk.Frame(thumb_canvas)
        thumb_canvas.create_window((0, 0), window=thumb_container, anchor="nw")

        def update_thumb_scroll(_event=None) -> None:
            thumb_canvas.configure(scrollregion=thumb_canvas.bbox("all"))

        thumb_container.bind("<Configure>", update_thumb_scroll)

        max_main_w = 760
        max_main_h = 520
        ratio = slide_w / max(slide_h, 1)
        main_w = max_main_w
        main_h = int(main_w / ratio)
        if main_h > max_main_h:
            main_h = max_main_h
            main_w = int(main_h * ratio)

        main_canvas = tk.Canvas(
            right_panel,
            width=main_w,
            height=main_h,
            bg="white",
            highlightthickness=1,
            highlightbackground="#2f2f2f",
        )
        main_canvas.pack(anchor="nw")

        selected_index = {"value": 0}
        marker_ratio: dict[str, float | None] = {"x": None, "y": None}

        thumb_canvases: list[tk.Canvas] = []

        def render_main() -> None:
            idx = selected_index["value"]
            current_shapes = preview_slides[idx] if 0 <= idx < len(preview_slides) else []
            ratio_tuple = None
            if marker_ratio["x"] is not None and marker_ratio["y"] is not None:
                ratio_tuple = (float(marker_ratio["x"]), float(marker_ratio["y"]))
            self._draw_slide_wireframe(main_canvas, main_w, main_h, slide_w, slide_h, current_shapes, ratio_tuple)

        def select_slide(idx: int) -> None:
            selected_index["value"] = idx
            for i, c in enumerate(thumb_canvases):
                c.configure(highlightbackground="#d90429" if i == idx else "#9f9f9f", highlightthickness=2)
            render_main()
            info_var.set(
                f"Loaded {len(preview_slides)} slide preview(s). Current: slide {idx + 1}. "
                "Click the large preview to set X/Y."
            )

        def on_main_click(event) -> None:
            x = min(max(event.x, 0), max(main_w - 1, 0))
            y = min(max(event.y, 0), max(main_h - 1, 0))

            x_ratio = x / max(main_w - 1, 1)
            y_ratio = y / max(main_h - 1, 1)
            marker_ratio["x"] = x_ratio
            marker_ratio["y"] = y_ratio

            x_emu = int(round(x_ratio * max(slide_w - 1, 1)))
            y_emu = int(round(y_ratio * max(slide_h - 1, 1)))

            unit = self.unit_var.get().strip() or "cm"
            x_value = emu_to_unit(x_emu, unit)
            y_value = emu_to_unit(y_emu, unit)

            self.position_var.set("custom")
            self._update_custom_state()
            self.x_var.set(f"{x_value:.2f}")
            self.y_var.set(f"{y_value:.2f}")

            render_main()
            info_var.set(
                f"Selected from slide {selected_index['value'] + 1}: "
                f"X={x_value:.2f} {unit}, Y={y_value:.2f} {unit}"
            )

        main_canvas.bind("<Button-1>", on_main_click)

        thumb_w = 180
        thumb_h = int(thumb_w / ratio)
        for idx, shapes in enumerate(preview_slides):
            item_frame = ttk.Frame(thumb_container, padding=(6, 6, 6, 2))
            item_frame.pack(fill=tk.X)

            ttk.Label(item_frame, text=f"Slide {idx + 1}").pack(anchor="w")
            c = tk.Canvas(
                item_frame,
                width=thumb_w,
                height=thumb_h,
                bg="white",
                highlightthickness=2,
                highlightbackground="#9f9f9f",
            )
            c.pack(anchor="w", pady=(2, 0))
            self._draw_slide_wireframe(c, thumb_w, thumb_h, slide_w, slide_h, shapes, marker_ratio=None)
            c.bind("<Button-1>", lambda _e, i=idx: select_slide(i))
            thumb_canvases.append(c)

        select_slide(0)
        update_thumb_scroll()

        ttk.Button(wrapper, text="Close", command=popup.destroy).pack(anchor="e", pady=(10, 0))

    def _parse_optional_float(self, text: str, name: str) -> float | None:
        value = text.strip()
        if not value:
            return None
        try:
            return float(value)
        except ValueError as exc:
            raise ValueError(f"{name} must be a number") from exc

    def _build_options(self) -> WatermarkOptions:
        margin = self._parse_optional_float(self.margin_var.get(), "Margin")
        scale = self._parse_optional_float(self.scale_var.get(), "Watermark Scale")
        logo_scale = self._parse_optional_float(self.logo_scale_var.get(), "Logo Scale")
        remove_tolerance = self._parse_optional_float(self.remove_tolerance_var.get(), "Remove Tolerance")

        if margin is None:
            margin = 1.0
        if scale is None:
            scale = DEFAULT_WATERMARK_SCALE
        if logo_scale is None:
            logo_scale = DEFAULT_LOGO_SCALE
        if remove_tolerance is None:
            remove_tolerance = DEFAULT_REMOVE_TOLERANCE

        return WatermarkOptions(
            action=self.action_var.get().strip(),
            mode=self.mode_var.get().strip(),
            position=self.position_var.get().strip(),
            x=self._parse_optional_float(self.x_var.get(), "Custom X"),
            y=self._parse_optional_float(self.y_var.get(), "Custom Y"),
            unit=self.unit_var.get().strip(),
            margin=margin,
            width=self._parse_optional_float(self.width_var.get(), "Width"),
            height=self._parse_optional_float(self.height_var.get(), "Height"),
            scale=scale,
            logo_scale=logo_scale,
            opacity=self._parse_optional_float(self.opacity_var.get(), "Opacity"),
            remove_background=self.remove_bg_var.get(),
            remove_tolerance=remove_tolerance,
        )

    def _start(self) -> None:
        input_file = self.input_var.get().strip()
        image_file = self.image_var.get().strip()
        output_file = self.output_var.get().strip()
        action = self.action_var.get().strip()

        if not input_file or not output_file:
            messagebox.showerror("Missing fields", "Please set input PPTX and output PPTX.")
            return

        if action == "add" and not image_file:
            messagebox.showerror("Missing fields", "Add action requires an image file.")
            return

        self.run_button.configure(state="disabled")
        self.status_var.set("Processing...")

        thread = threading.Thread(
            target=self._run_task,
            args=(input_file, image_file, output_file),
            daemon=True,
        )
        thread.start()

    def _run_task(self, input_file: str, image_file: str, output_file: str) -> None:
        try:
            options = self._build_options()
            if options.action == "add":
                add_watermark_to_ppt(input_file, image_file, output_file, options)
                self.after(0, lambda: self._on_add_success(output_file))
                return

            removed_shapes, affected_slides = remove_asset_from_ppt(input_file, output_file, options)
            self.after(0, lambda: self._on_remove_success(output_file, removed_shapes, affected_slides))
        except Exception as exc:  # broad exception for GUI feedback
            self.after(0, lambda: self._on_error(str(exc)))

    def _on_add_success(self, output_file: str) -> None:
        self.run_button.configure(state="normal")
        self.status_var.set(f"Done (add): {output_file}")
        messagebox.showinfo("Success", f"Generated:\n{output_file}")

    def _on_remove_success(self, output_file: str, removed_shapes: int, affected_slides: int) -> None:
        self.run_button.configure(state="normal")
        self.status_var.set(f"Done (remove): {output_file}")
        messagebox.showinfo(
            "Success",
            f"Generated:\n{output_file}\n\nRemoved images: {removed_shapes}\nAffected slides: {affected_slides}",
        )

    def _on_error(self, error_message: str) -> None:
        self.run_button.configure(state="normal")
        self.status_var.set("Failed")
        messagebox.showerror("Failed", error_message)


def main() -> None:
    ensure_tk_environment()
    app = WatermarkApp()
    app.mainloop()


if __name__ == "__main__":
    main()
