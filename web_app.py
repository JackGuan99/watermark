#!/usr/bin/env python3
"""Web UI for PPT watermark/logo add/remove tool."""

from __future__ import annotations

import os
import shutil
import tempfile
from io import BytesIO
from pathlib import Path
from typing import Mapping

from flask import (
    Flask,
    flash,
    jsonify,
    render_template,
    request,
    send_file,
)
from werkzeug.utils import secure_filename

from watermark_ppt import (
    ACTION_CHOICES,
    APP_VERSION,
    DEFAULT_BG_THRESHOLD,
    DEFAULT_LOGO_SCALE,
    DEFAULT_PREVIEW_SLIDES,
    DEFAULT_REMOVE_TOLERANCE,
    DEFAULT_WATERMARK_SCALE,
    MODE_CHOICES,
    POSITION_CHOICES,
    UNIT_CHOICES,
    WatermarkOptions,
    add_watermark_to_ppt,
    get_slide_preview_models,
    remove_asset_from_ppt,
    validate_options,
)


MIME_PPTX = "application/vnd.openxmlformats-officedocument.presentationml.presentation"

app = Flask(__name__)
app.config["SECRET_KEY"] = os.environ.get("FLASK_SECRET_KEY", "ppt-mask-web-dev")
app.config["MAX_CONTENT_LENGTH"] = (
    int(os.environ.get("MAX_UPLOAD_MB", "150")) * 1024 * 1024
)


def _default_form_values() -> dict[str, str]:
    return {
        "action": "add",
        "mode": "watermark",
        "position": "bottom-right",
        "unit": "cm",
        "x": "",
        "y": "",
        "margin": "1.0",
        "width": "",
        "height": "",
        "scale": str(DEFAULT_WATERMARK_SCALE),
        "logo_scale": str(DEFAULT_LOGO_SCALE),
        "opacity": "",
        "remove_background": "",
        "bg_threshold": str(DEFAULT_BG_THRESHOLD),
        "remove_tolerance": str(DEFAULT_REMOVE_TOLERANCE),
        "reference_slide": "",
    }


def _collect_form_values(form: Mapping[str, str] | None = None) -> dict[str, str]:
    values = _default_form_values()
    if form is None:
        return values

    for key in values:
        if key == "remove_background":
            values[key] = "on" if form.get(key) else ""
            continue
        if key in form:
            values[key] = form.get(key, "")
    return values


def _render_form(
    status_code: int = 200,
    form_data: Mapping[str, str] | None = None,
):
    values = _collect_form_values(form_data)
    return (
        render_template(
            "index.html",
            app_version=APP_VERSION,
            preview_slide_count=DEFAULT_PREVIEW_SLIDES,
            action_choices=ACTION_CHOICES,
            mode_choices=MODE_CHOICES,
            position_choices=POSITION_CHOICES,
            unit_choices=UNIT_CHOICES,
            values=values,
        ),
        status_code,
    )


def _parse_optional_float(raw: str, field_name: str) -> float | None:
    value = raw.strip()
    if not value:
        return None
    try:
        return float(value)
    except ValueError as exc:
        raise ValueError(f"{field_name} must be a number.") from exc


def _parse_int_with_default(raw: str, field_name: str, default: int) -> int:
    text = raw.strip()
    if not text:
        return default
    try:
        return int(text)
    except ValueError as exc:
        raise ValueError(f"{field_name} must be an integer.") from exc


def _parse_optional_int(raw: str, field_name: str) -> int | None:
    text = raw.strip()
    if not text:
        return None
    try:
        return int(text)
    except ValueError as exc:
        raise ValueError(f"{field_name} must be an integer.") from exc


def _build_options(form: Mapping[str, str]) -> WatermarkOptions:
    margin = _parse_optional_float(form.get("margin", ""), "Margin")
    scale = _parse_optional_float(form.get("scale", ""), "Watermark scale")
    logo_scale = _parse_optional_float(form.get("logo_scale", ""), "Logo scale")
    remove_tolerance = _parse_optional_float(
        form.get("remove_tolerance", ""),
        "Remove tolerance",
    )

    options = WatermarkOptions(
        action=form.get("action", "add").strip() or "add",
        mode=form.get("mode", "watermark").strip() or "watermark",
        position=form.get("position", "bottom-right").strip() or "bottom-right",
        x=_parse_optional_float(form.get("x", ""), "Custom X"),
        y=_parse_optional_float(form.get("y", ""), "Custom Y"),
        unit=form.get("unit", "cm").strip() or "cm",
        margin=1.0 if margin is None else margin,
        width=_parse_optional_float(form.get("width", ""), "Width"),
        height=_parse_optional_float(form.get("height", ""), "Height"),
        scale=DEFAULT_WATERMARK_SCALE if scale is None else scale,
        logo_scale=DEFAULT_LOGO_SCALE if logo_scale is None else logo_scale,
        opacity=_parse_optional_float(form.get("opacity", ""), "Opacity"),
        remove_background=bool(form.get("remove_background")),
        bg_threshold=_parse_int_with_default(
            form.get("bg_threshold", ""),
            "Background threshold",
            DEFAULT_BG_THRESHOLD,
        ),
        remove_tolerance=(
            DEFAULT_REMOVE_TOLERANCE if remove_tolerance is None else remove_tolerance
        ),
        reference_slide=_parse_optional_int(
            form.get("reference_slide", ""),
            "Reference slide",
        ),
    )
    validate_options(options)
    return options


def _suggest_download_name(filename: str, action: str) -> str:
    safe_name = secure_filename(filename or "")
    stem = Path(safe_name).stem or "output"
    suffix = "added" if action == "add" else "removed"
    return f"{stem}_v{APP_VERSION}_{suffix}.pptx"


@app.get("/")
def index():
    return _render_form(form_data=None)


@app.errorhandler(413)
def payload_too_large(_error):
    message = "Uploaded file is too large. Reduce file size or increase MAX_UPLOAD_MB."
    if request.path == "/preview":
        return jsonify({"error": message}), 413
    flash(
        message,
        "error",
    )
    return _render_form(413, form_data=None)


@app.post("/process")
def process():
    input_file = request.files.get("input_pptx")
    image_file = request.files.get("asset_image")

    if input_file is None or not input_file.filename:
        flash("Input PPTX file is required.", "error")
        return _render_form(400, request.form)
    if not input_file.filename.lower().endswith(".pptx"):
        flash("Only .pptx files are supported for input.", "error")
        return _render_form(400, request.form)

    try:
        options = _build_options(request.form)
    except ValueError as exc:
        flash(str(exc), "error")
        return _render_form(400, request.form)

    if options.action == "add" and (image_file is None or not image_file.filename):
        flash("Image file is required for add action.", "error")
        return _render_form(400, request.form)

    working_dir = Path(tempfile.mkdtemp(prefix="ppt_mask_web_"))
    input_path = working_dir / "input.pptx"
    output_path = working_dir / "output.pptx"
    image_path: Path | None = None

    input_file.save(input_path)

    if options.action == "add":
        safe_img_name = secure_filename(image_file.filename)
        suffix = Path(safe_img_name).suffix or ".png"
        image_path = working_dir / f"asset{suffix}"
        image_file.save(image_path)

    try:
        if options.action == "add":
            add_watermark_to_ppt(
                str(input_path),
                str(image_path),
                str(output_path),
                options,
            )
        else:
            remove_asset_from_ppt(
                str(input_path),
                str(output_path),
                options,
            )
    except Exception as exc:  # broad exception for user feedback
        shutil.rmtree(working_dir, ignore_errors=True)
        flash(f"Processing failed: {exc}", "error")
        return _render_form(500, request.form)

    download_name = _suggest_download_name(input_file.filename, options.action)
    with output_path.open("rb") as output_file:
        payload = output_file.read()
    shutil.rmtree(working_dir, ignore_errors=True)

    return send_file(
        BytesIO(payload),
        as_attachment=True,
        download_name=download_name,
        mimetype=MIME_PPTX,
    )


@app.post("/preview")
def preview():
    input_file = request.files.get("input_pptx")
    if input_file is None or not input_file.filename:
        return jsonify({"error": "Input PPTX file is required."}), 400
    if not input_file.filename.lower().endswith(".pptx"):
        return jsonify({"error": "Only .pptx files are supported for preview."}), 400

    working_dir = Path(tempfile.mkdtemp(prefix="ppt_mask_preview_"))
    input_path = working_dir / "input.pptx"
    input_file.save(input_path)

    try:
        slide_w, slide_h, previews = get_slide_preview_models(
            str(input_path),
            max_slides=DEFAULT_PREVIEW_SLIDES,
        )
    except Exception as exc:  # broad exception for user feedback
        return jsonify({"error": f"Preview generation failed: {exc}"}), 500
    finally:
        shutil.rmtree(working_dir, ignore_errors=True)

    slides_payload: list[list[dict[str, int]]] = []
    for slide_shapes in previews:
        items = []
        for left, top, width, height, shape_type in slide_shapes:
            items.append(
                {
                    "left": int(left),
                    "top": int(top),
                    "width": int(width),
                    "height": int(height),
                    "shape_type": int(shape_type),
                }
            )
        slides_payload.append(items)

    return jsonify(
        {
            "slide_width": int(slide_w),
            "slide_height": int(slide_h),
            "slides": slides_payload,
            "preview_slide_count": DEFAULT_PREVIEW_SLIDES,
        }
    )


if __name__ == "__main__":
    port = int(os.environ.get("PORT", "5000"))
    app.run(host="0.0.0.0", port=port, debug=False)
