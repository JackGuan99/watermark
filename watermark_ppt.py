#!/usr/bin/env python3
"""Add or remove watermark/logo image assets on PPTX slides."""

from __future__ import annotations

import argparse
import hashlib
import os
import tempfile
from collections import deque
from dataclasses import dataclass
from pathlib import Path
from typing import Optional, Tuple

from PIL import Image
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.util import Cm, Inches, Pt


APP_VERSION = "2.1"
ACTION_CHOICES = ["add", "remove"]
MODE_CHOICES = ["watermark", "logo"]
POSITION_CHOICES = [
    "custom",
    "top-left",
    "top-center",
    "top-right",
    "center-left",
    "center",
    "center-right",
    "bottom-left",
    "bottom-center",
    "bottom-right",
]
UNIT_CHOICES = ["cm", "in", "pt"]

ASSET_MARK_PREFIX = "PPTMaskAsset"

DEFAULT_WATERMARK_SCALE = 0.2
DEFAULT_LOGO_SCALE = 0.12
DEFAULT_WATERMARK_OPACITY = 0.2
DEFAULT_LOGO_OPACITY = 1.0
DEFAULT_BG_THRESHOLD = 35
DEFAULT_REMOVE_TOLERANCE = 0.3
DEFAULT_PREVIEW_SLIDES = 6
# Safety guard for remove action: avoid deleting page background pictures
# when a slide does not actually contain the watermark/logo target.
MAX_BACKGROUND_AREA_RATIO = 0.45
BACKGROUND_EDGE_MARGIN_RATIO = 0.04

EMU_PER_CM = int(Cm(1))
EMU_PER_IN = int(Inches(1))
EMU_PER_PT = int(Pt(1))


@dataclass
class WatermarkOptions:
    action: str = "add"
    mode: str = "watermark"
    position: str = "bottom-right"
    x: Optional[float] = None
    y: Optional[float] = None
    unit: str = "cm"
    margin: float = 1.0
    width: Optional[float] = None
    height: Optional[float] = None
    scale: float = DEFAULT_WATERMARK_SCALE
    logo_scale: float = DEFAULT_LOGO_SCALE
    opacity: Optional[float] = None
    remove_background: bool = False
    bg_threshold: int = DEFAULT_BG_THRESHOLD
    remove_tolerance: float = DEFAULT_REMOVE_TOLERANCE
    reference_slide: Optional[int] = None


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Add or remove watermark/logo image assets in a PPTX file."
    )
    parser.add_argument(
        "--version",
        action="version",
        version=f"%(prog)s {APP_VERSION}",
    )

    parser.add_argument(
        "--action",
        default="add",
        choices=ACTION_CHOICES,
        help="add: add image asset to each slide; remove: remove one image per slide by position",
    )
    parser.add_argument("-i", "--input", required=True, help="Input PPTX file path")
    parser.add_argument(
        "-w",
        "--watermark",
        required=False,
        help="Input image file path (required for --action add)",
    )
    parser.add_argument("-o", "--output", required=True, help="Output PPTX file path")

    parser.add_argument(
        "--mode",
        default="watermark",
        choices=MODE_CHOICES,
        help="For add action: watermark=behind content, logo=above content",
    )
    parser.add_argument(
        "--position",
        default="bottom-right",
        choices=POSITION_CHOICES,
        help="Position preset. Use custom with --x and --y.",
    )
    parser.add_argument(
        "--x", type=float, help="Custom x coordinate (uses --unit, custom only)"
    )
    parser.add_argument(
        "--y", type=float, help="Custom y coordinate (uses --unit, custom only)"
    )
    parser.add_argument(
        "--unit",
        default="cm",
        choices=UNIT_CHOICES,
        help="Length unit for x/y/size/margin/tolerance",
    )
    parser.add_argument(
        "--margin",
        type=float,
        default=1.0,
        help="Margin from edges for preset positions",
    )
    parser.add_argument("--width", type=float, help="Asset width in --unit (add action)")
    parser.add_argument("--height", type=float, help="Asset height in --unit (add action)")
    parser.add_argument(
        "--scale",
        type=float,
        default=DEFAULT_WATERMARK_SCALE,
        help="Watermark auto-width ratio to slide width when width/height are not set",
    )
    parser.add_argument(
        "--logo-scale",
        type=float,
        default=DEFAULT_LOGO_SCALE,
        help="Logo auto-size ratio to slide width/height when width/height are not set",
    )
    parser.add_argument(
        "--opacity",
        type=float,
        default=None,
        help="Asset opacity in (0, 1]. Default watermark=0.2, logo=1.0",
    )
    parser.add_argument(
        "--remove-background",
        action="store_true",
        help="Try to remove connected outer background from the image (add action)",
    )
    parser.add_argument(
        "--bg-threshold",
        type=int,
        default=DEFAULT_BG_THRESHOLD,
        help="Background similarity threshold (larger = more aggressive), default 35",
    )
    parser.add_argument(
        "--remove-tolerance",
        type=float,
        default=DEFAULT_REMOVE_TOLERANCE,
        help="For remove action: positional tolerance in --unit (default 0.3)",
    )
    parser.add_argument(
        "--reference-slide",
        type=int,
        default=None,
        help=(
            "For remove+custom: 1-based slide number used to identify reference image. "
            "If set, other slides remove only the same image."
        ),
    )
    return parser.parse_args()


def to_emu(value: float, unit: str) -> int:
    if unit == "cm":
        return int(Cm(value))
    if unit == "in":
        return int(Inches(value))
    if unit == "pt":
        return int(Pt(value))
    raise ValueError(f"Unsupported unit: {unit}")


def emu_to_unit(value_emu: int, unit: str) -> float:
    if unit == "cm":
        return value_emu / EMU_PER_CM
    if unit == "in":
        return value_emu / EMU_PER_IN
    if unit == "pt":
        return value_emu / EMU_PER_PT
    raise ValueError(f"Unsupported unit: {unit}")


def get_slide_size_emu(input_pptx: str) -> Tuple[int, int]:
    prs = Presentation(str(input_pptx))
    return prs.slide_width, prs.slide_height

def get_slide_preview_models(
    input_pptx: str,
    max_slides: int = DEFAULT_PREVIEW_SLIDES,
) -> Tuple[int, int, list[list[tuple[int, int, int, int, int]]]]:
    """Return slide size and lightweight shape geometry for preview rendering."""
    prs = Presentation(str(input_pptx))
    slide_w = prs.slide_width
    slide_h = prs.slide_height

    previews: list[list[tuple[int, int, int, int, int]]] = []
    limit = max(1, max_slides)

    for idx, slide in enumerate(prs.slides):
        if idx >= limit:
            break

        shapes: list[tuple[int, int, int, int, int]] = []
        for shape in slide.shapes:
            try:
                left = int(shape.left)
                top = int(shape.top)
                width = int(shape.width)
                height = int(shape.height)
                shape_type = int(shape.shape_type)
            except Exception:
                continue
            shapes.append((left, top, width, height, shape_type))

        previews.append(shapes)

    if not previews:
        previews.append([])

    return slide_w, slide_h, previews

def validate_input_paths(input_path: Path, image_path: Optional[Path], action: str) -> None:
    if not input_path.exists():
        raise FileNotFoundError(f"Input PPTX does not exist: {input_path}")
    if input_path.suffix.lower() != ".pptx":
        raise ValueError("Only .pptx is supported")

    if action == "add":
        if image_path is None:
            raise ValueError("Image path is required for add action")
        if not image_path.exists():
            raise FileNotFoundError(f"Image does not exist: {image_path}")


def _resolve_opacity(options: WatermarkOptions) -> float:
    if options.opacity is not None:
        return options.opacity
    if options.mode == "logo":
        return DEFAULT_LOGO_OPACITY
    return DEFAULT_WATERMARK_OPACITY


def validate_options(options: WatermarkOptions) -> None:
    if options.action not in ACTION_CHOICES:
        raise ValueError(f"Unsupported action: {options.action}")
    if options.mode not in MODE_CHOICES:
        raise ValueError(f"Unsupported mode: {options.mode}")
    if options.position not in POSITION_CHOICES:
        raise ValueError(f"Unsupported position: {options.position}")
    if options.unit not in UNIT_CHOICES:
        raise ValueError(f"Unsupported unit: {options.unit}")
    if options.position == "custom" and (options.x is None or options.y is None):
        raise ValueError("When position is custom, x and y are required")

    if options.action == "add":
        opacity = _resolve_opacity(options)
        if not (0 < opacity <= 1):
            raise ValueError("opacity must be in (0, 1]")
        if options.scale <= 0:
            raise ValueError("scale must be > 0")
        if options.logo_scale <= 0:
            raise ValueError("logo_scale must be > 0")
        if options.width is not None and options.width <= 0:
            raise ValueError("width must be > 0")
        if options.height is not None and options.height <= 0:
            raise ValueError("height must be > 0")
        if options.bg_threshold < 0:
            raise ValueError("bg_threshold must be >= 0")

    if options.margin < 0:
        raise ValueError("margin must be >= 0")
    if options.remove_tolerance < 0:
        raise ValueError("remove_tolerance must be >= 0")
    if options.reference_slide is not None and options.reference_slide <= 0:
        raise ValueError("reference_slide must be >= 1")


def _sample_border_avg_rgb(img: Image.Image, sample_count: int = 24) -> Tuple[int, int, int]:
    px = img.load()
    w, h = img.size
    if w <= 0 or h <= 0:
        return (255, 255, 255)

    coords = set()
    if w == 1 and h == 1:
        return px[0, 0][:3]

    for i in range(sample_count):
        x = int(round(i * (w - 1) / max(sample_count - 1, 1)))
        y = int(round(i * (h - 1) / max(sample_count - 1, 1)))
        coords.add((x, 0))
        coords.add((x, h - 1))
        coords.add((0, y))
        coords.add((w - 1, y))

    total_r = 0
    total_g = 0
    total_b = 0
    for x, y in coords:
        r, g, b, _a = px[x, y]
        total_r += r
        total_g += g
        total_b += b

    count = max(len(coords), 1)
    return (total_r // count, total_g // count, total_b // count)


def _is_bg_like(rgb: Tuple[int, int, int], bg_rgb: Tuple[int, int, int], threshold: int) -> bool:
    dist = abs(rgb[0] - bg_rgb[0]) + abs(rgb[1] - bg_rgb[1]) + abs(rgb[2] - bg_rgb[2])
    return dist <= threshold * 3


def remove_connected_background(img: Image.Image, threshold: int) -> Image.Image:
    """Remove edge-connected pixels similar to border color by making them transparent."""
    rgba = img.convert("RGBA")
    px = rgba.load()
    w, h = rgba.size
    if w <= 1 or h <= 1:
        return rgba

    bg_rgb = _sample_border_avg_rgb(rgba)

    visited = bytearray(w * h)
    queue: deque[Tuple[int, int]] = deque()

    def index(x: int, y: int) -> int:
        return y * w + x

    def try_push(x: int, y: int) -> None:
        idx = index(x, y)
        if visited[idx]:
            return
        r, g, b, _a = px[x, y]
        if _is_bg_like((r, g, b), bg_rgb, threshold):
            visited[idx] = 1
            queue.append((x, y))

    for x in range(w):
        try_push(x, 0)
        try_push(x, h - 1)
    for y in range(h):
        try_push(0, y)
        try_push(w - 1, y)

    while queue:
        x, y = queue.popleft()
        if x > 0:
            try_push(x - 1, y)
        if x < w - 1:
            try_push(x + 1, y)
        if y > 0:
            try_push(x, y - 1)
        if y < h - 1:
            try_push(x, y + 1)

    for y in range(h):
        row_base = y * w
        for x in range(w):
            if visited[row_base + x]:
                r, g, b, _a = px[x, y]
                px[x, y] = (r, g, b, 0)

    return rgba


def prepare_asset_image(
    image_path: str,
    opacity: float,
    remove_background: bool,
    bg_threshold: int,
) -> Tuple[str, Optional[str]]:
    """Return usable image path and optional temp file to cleanup."""
    needs_temp = remove_background or opacity < 1.0
    if not needs_temp:
        return image_path, None

    with Image.open(image_path).convert("RGBA") as img:
        if remove_background:
            img = remove_connected_background(img, bg_threshold)

        if opacity < 1.0:
            alpha = img.getchannel("A")
            alpha = alpha.point(lambda p: int(p * opacity))
            img.putalpha(alpha)

        tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".png")
        tmp_path = tmp.name
        tmp.close()
        img.save(tmp_path, format="PNG")
        return tmp_path, tmp_path


def calc_asset_size(
    options: WatermarkOptions,
    slide_width: int,
    slide_height: int,
    image_w_px: int,
    image_h_px: int,
) -> Tuple[int, int]:
    ratio = image_h_px / image_w_px

    if options.width is not None and options.height is not None:
        return to_emu(options.width, options.unit), to_emu(options.height, options.unit)

    if options.width is not None:
        width_emu = to_emu(options.width, options.unit)
        height_emu = int(width_emu * ratio)
        return width_emu, max(height_emu, 1)

    if options.height is not None:
        height_emu = to_emu(options.height, options.unit)
        width_emu = int(height_emu / ratio)
        return max(width_emu, 1), height_emu

    if options.mode == "logo":
        max_width = max(int(slide_width * options.logo_scale), 1)
        max_height = max(int(slide_height * options.logo_scale), 1)
        width_by_height = int(max_height / ratio) if ratio > 0 else max_width
        width_emu = min(max_width, max(width_by_height, 1))
        height_emu = max(int(width_emu * ratio), 1)
        return width_emu, height_emu

    width_emu = max(int(slide_width * options.scale), 1)
    height_emu = max(int(width_emu * ratio), 1)
    return width_emu, height_emu


def calc_add_position(
    position: str,
    slide_w: int,
    slide_h: int,
    asset_w: int,
    asset_h: int,
    margin: int,
    custom_x: Optional[int],
    custom_y: Optional[int],
) -> Tuple[int, int]:
    if position == "custom":
        if custom_x is None or custom_y is None:
            raise ValueError("Custom coordinates are missing")
        return custom_x, custom_y

    x_left = margin
    x_center = (slide_w - asset_w) // 2
    x_right = slide_w - asset_w - margin

    y_top = margin
    y_center = (slide_h - asset_h) // 2
    y_bottom = slide_h - asset_h - margin

    presets = {
        "top-left": (x_left, y_top),
        "top-center": (x_center, y_top),
        "top-right": (x_right, y_top),
        "center-left": (x_left, y_center),
        "center": (x_center, y_center),
        "center-right": (x_right, y_center),
        "bottom-left": (x_left, y_bottom),
        "bottom-center": (x_center, y_bottom),
        "bottom-right": (x_right, y_bottom),
    }
    left, top = presets[position]
    return max(0, left), max(0, top)


def calc_reference_point(
    position: str,
    slide_w: int,
    slide_h: int,
    margin: int,
    custom_x: Optional[int],
    custom_y: Optional[int],
) -> Tuple[int, int]:
    if position == "custom":
        if custom_x is None or custom_y is None:
            raise ValueError("Custom coordinates are missing")
        return custom_x, custom_y

    x_left = margin
    x_center = slide_w // 2
    x_right = max(slide_w - margin, 0)

    y_top = margin
    y_center = slide_h // 2
    y_bottom = max(slide_h - margin, 0)

    presets = {
        "top-left": (x_left, y_top),
        "top-center": (x_center, y_top),
        "top-right": (x_right, y_top),
        "center-left": (x_left, y_center),
        "center": (x_center, y_center),
        "center-right": (x_right, y_center),
        "bottom-left": (x_left, y_bottom),
        "bottom-center": (x_center, y_bottom),
        "bottom-right": (x_right, y_bottom),
    }
    ref_x, ref_y = presets[position]
    return max(0, ref_x), max(0, ref_y)


def send_shape_to_back(slide, shape) -> None:
    """Move newly added shape below all existing slide shapes."""
    sp_tree = slide.shapes._spTree
    sp_tree.remove(shape._element)
    sp_tree.insert(2, shape._element)


def mark_asset_shape(shape, mode: str) -> None:
    """Mark added assets for better future removal targeting."""
    marker = f"{ASSET_MARK_PREFIX}:{mode}"
    try:
        shape.name = marker
    except Exception:
        pass
    try:
        c_nv_pr = shape._element.nvPicPr.cNvPr
        c_nv_pr.set("descr", marker)
    except Exception:
        pass


def _is_marked_asset(shape) -> bool:
    name = getattr(shape, "name", "")
    if isinstance(name, str) and name.startswith(ASSET_MARK_PREFIX):
        return True
    try:
        descr = shape._element.nvPicPr.cNvPr.get("descr")
        return isinstance(descr, str) and descr.startswith(ASSET_MARK_PREFIX)
    except Exception:
        return False


def _shape_contains_point(shape, x: int, y: int, tol: int) -> bool:
    left = shape.left
    top = shape.top
    right = shape.left + shape.width
    bottom = shape.top + shape.height
    return (left - tol) <= x <= (right + tol) and (top - tol) <= y <= (bottom + tol)


def _shape_center(shape) -> Tuple[int, int]:
    return shape.left + shape.width // 2, shape.top + shape.height // 2


def _shape_area(shape) -> int:
    return max(int(shape.width), 1) * max(int(shape.height), 1)


def _shape_image_signature(shape) -> Optional[str]:
    try:
        blob = shape.image.blob
    except Exception:
        return None
    if not blob:
        return None
    return hashlib.sha1(blob).hexdigest()


def _is_probable_background_picture(shape, slide_w: int, slide_h: int) -> bool:
    """Heuristic: large near-full-slide images are likely slide backgrounds."""
    slide_area = max(int(slide_w), 1) * max(int(slide_h), 1)
    area_ratio = _shape_area(shape) / max(slide_area, 1)
    if area_ratio >= MAX_BACKGROUND_AREA_RATIO:
        return True

    margin_x = int(slide_w * BACKGROUND_EDGE_MARGIN_RATIO)
    margin_y = int(slide_h * BACKGROUND_EDGE_MARGIN_RATIO)

    left = int(shape.left)
    top = int(shape.top)
    right = int(shape.left + shape.width)
    bottom = int(shape.top + shape.height)

    return (
        left <= margin_x
        and top <= margin_y
        and right >= (slide_w - margin_x)
        and bottom >= (slide_h - margin_y)
    )


def _pick_best_unmarked_candidate(candidates, ref_x: int, ref_y: int):
    """Prefer candidates near the selected point and with smaller area."""
    best_shape = None
    best_key = None
    for order, shape in enumerate(candidates):
        center_x, center_y = _shape_center(shape)
        distance = abs(center_x - ref_x) + abs(center_y - ref_y)
        key = (distance, _shape_area(shape), order)
        if best_key is None or key < best_key:
            best_shape = shape
            best_key = key
    return best_shape


def _find_picture_by_signature(
    slide,
    signatures: set[str],
    ref_x: int,
    ref_y: int,
    slide_w: int,
    slide_h: int,
):
    if not signatures:
        return None

    pictures = [shape for shape in slide.shapes if shape.shape_type == MSO_SHAPE_TYPE.PICTURE]
    if not pictures:
        return None

    topmost_first = list(reversed(pictures))

    marked_candidates = []
    normal_candidates = []
    for shape in topmost_first:
        signature = _shape_image_signature(shape)
        if signature not in signatures:
            continue
        if _is_marked_asset(shape):
            marked_candidates.append(shape)
            continue
        if _is_probable_background_picture(shape, slide_w, slide_h):
            continue
        normal_candidates.append(shape)

    best_marked = _pick_best_unmarked_candidate(marked_candidates, ref_x, ref_y)
    if best_marked is not None:
        return best_marked
    return _pick_best_unmarked_candidate(normal_candidates, ref_x, ref_y)


def _shape_in_zone(shape, position: str, slide_w: int, slide_h: int) -> bool:
    center_x, center_y = _shape_center(shape)

    if center_x < slide_w / 3:
        x_zone = "left"
    elif center_x > (slide_w * 2) / 3:
        x_zone = "right"
    else:
        x_zone = "center"

    if center_y < slide_h / 3:
        y_zone = "top"
    elif center_y > (slide_h * 2) / 3:
        y_zone = "bottom"
    else:
        y_zone = "center"

    mapping = {
        "top-left": ("top", "left"),
        "top-center": ("top", "center"),
        "top-right": ("top", "right"),
        "center-left": ("center", "left"),
        "center": ("center", "center"),
        "center-right": ("center", "right"),
        "bottom-left": ("bottom", "left"),
        "bottom-center": ("bottom", "center"),
        "bottom-right": ("bottom", "right"),
    }
    expected_y, expected_x = mapping[position]
    return x_zone == expected_x and y_zone == expected_y


def _delete_shape(shape) -> None:
    shape._element.getparent().remove(shape._element)


def _find_picture_to_remove(
    slide,
    position: str,
    ref_x: int,
    ref_y: int,
    tolerance: int,
    slide_w: int,
    slide_h: int,
):
    pictures = [shape for shape in slide.shapes if shape.shape_type == MSO_SHAPE_TYPE.PICTURE]
    if not pictures:
        return None

    topmost_first = list(reversed(pictures))

    # Stage 1: marked assets containing the selected point.
    for shape in topmost_first:
        if _is_marked_asset(shape) and _shape_contains_point(shape, ref_x, ref_y, tolerance):
            return shape

    # Stage 2: unmarked pictures containing the selected point, excluding likely backgrounds.
    containing_candidates = []
    for shape in topmost_first:
        if _is_probable_background_picture(shape, slide_w, slide_h):
            continue
        if _shape_contains_point(shape, ref_x, ref_y, tolerance):
            containing_candidates.append(shape)
    best_containing = _pick_best_unmarked_candidate(
        containing_candidates,
        ref_x,
        ref_y,
    )
    if best_containing is not None:
        return best_containing

    # Stage 3: for preset positions, fall back to region matching.
    if position != "custom":
        for shape in topmost_first:
            if _is_marked_asset(shape) and _shape_in_zone(shape, position, slide_w, slide_h):
                return shape
        zone_candidates = []
        for shape in topmost_first:
            if _is_probable_background_picture(shape, slide_w, slide_h):
                continue
            if _shape_in_zone(shape, position, slide_w, slide_h):
                zone_candidates.append(shape)
        best_zone = _pick_best_unmarked_candidate(
            zone_candidates,
            ref_x,
            ref_y,
        )
        if best_zone is not None:
            return best_zone

    # Stage 4: nearest top-left point if close enough (custom only).
    if position == "custom":
        best_shape = None
        best_distance = None
        max_distance = tolerance * 6
        for shape in topmost_first:
            if _is_probable_background_picture(shape, slide_w, slide_h):
                continue
            distance = abs(shape.left - ref_x) + abs(shape.top - ref_y)
            if distance <= max_distance and (best_distance is None or distance < best_distance):
                best_shape = shape
                best_distance = distance
        return best_shape

    return None


def add_watermark_to_ppt(
    input_pptx: str,
    watermark_image: str,
    output_pptx: str,
    options: WatermarkOptions,
) -> None:
    input_path = Path(input_pptx)
    image_path = Path(watermark_image)
    output_path = Path(output_pptx)

    validate_input_paths(input_path, image_path, action="add")
    validate_options(options)

    resolved_opacity = _resolve_opacity(options)

    prs = Presentation(str(input_path))
    asset_path, temp_file = prepare_asset_image(
        str(image_path),
        resolved_opacity,
        options.remove_background,
        options.bg_threshold,
    )

    with Image.open(asset_path) as img:
        img_w, img_h = img.size

    try:
        asset_w, asset_h = calc_asset_size(
            options,
            prs.slide_width,
            prs.slide_height,
            img_w,
            img_h,
        )
        margin_emu = to_emu(options.margin, options.unit)
        custom_x = to_emu(options.x, options.unit) if options.x is not None else None
        custom_y = to_emu(options.y, options.unit) if options.y is not None else None

        for slide in prs.slides:
            left, top = calc_add_position(
                options.position,
                prs.slide_width,
                prs.slide_height,
                asset_w,
                asset_h,
                margin_emu,
                custom_x,
                custom_y,
            )
            pic = slide.shapes.add_picture(asset_path, left, top, width=asset_w, height=asset_h)
            mark_asset_shape(pic, options.mode)
            if options.mode == "watermark":
                send_shape_to_back(slide, pic)

        output_path.parent.mkdir(parents=True, exist_ok=True)
        prs.save(str(output_path))
    finally:
        if temp_file and os.path.exists(temp_file):
            os.remove(temp_file)


def remove_asset_from_ppt(
    input_pptx: str,
    output_pptx: str,
    options: WatermarkOptions,
) -> Tuple[int, int]:
    input_path = Path(input_pptx)
    output_path = Path(output_pptx)

    validate_input_paths(input_path, image_path=None, action="remove")
    validate_options(options)

    prs = Presentation(str(input_path))

    margin_emu = to_emu(options.margin, options.unit)
    custom_x = to_emu(options.x, options.unit) if options.x is not None else None
    custom_y = to_emu(options.y, options.unit) if options.y is not None else None
    tolerance_emu = to_emu(options.remove_tolerance, options.unit)

    target_signatures: Optional[set[str]] = None
    if options.position == "custom" and options.reference_slide is not None:
        ref_slide_index = options.reference_slide - 1
        if ref_slide_index < 0 or ref_slide_index >= len(prs.slides):
            raise ValueError(
                f"reference_slide {options.reference_slide} is out of range (1-{len(prs.slides)})."
            )

        ref_x, ref_y = calc_reference_point(
            options.position,
            prs.slide_width,
            prs.slide_height,
            margin_emu,
            custom_x,
            custom_y,
        )
        reference_slide = prs.slides[ref_slide_index]
        reference_shape = _find_picture_to_remove(
            reference_slide,
            options.position,
            ref_x,
            ref_y,
            tolerance_emu,
            prs.slide_width,
            prs.slide_height,
        )
        if reference_shape is None:
            raise ValueError(
                f"No picture found at selected position on reference slide {options.reference_slide}."
            )
        if (
            not _is_marked_asset(reference_shape)
            and _is_probable_background_picture(reference_shape, prs.slide_width, prs.slide_height)
        ):
            raise ValueError(
                "Reference selection points to a probable background image. "
                "Please select the watermark/logo area instead."
            )

        reference_signature = _shape_image_signature(reference_shape)
        if reference_signature is None:
            raise ValueError(
                f"Failed to read image bytes from reference slide {options.reference_slide}."
            )
        target_signatures = {reference_signature}

    removed_shapes = 0
    affected_slides = 0

    for slide in prs.slides:
        ref_x, ref_y = calc_reference_point(
            options.position,
            prs.slide_width,
            prs.slide_height,
            margin_emu,
            custom_x,
            custom_y,
        )

        if target_signatures is not None:
            target_shape = _find_picture_by_signature(
                slide,
                target_signatures,
                ref_x,
                ref_y,
                prs.slide_width,
                prs.slide_height,
            )
        else:
            target_shape = _find_picture_to_remove(
                slide,
                options.position,
                ref_x,
                ref_y,
                tolerance_emu,
                prs.slide_width,
                prs.slide_height,
            )

        if target_shape is None:
            continue

        _delete_shape(target_shape)
        removed_shapes += 1
        affected_slides += 1

    output_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(output_path))
    return removed_shapes, affected_slides


def options_from_args(args: argparse.Namespace) -> WatermarkOptions:
    return WatermarkOptions(
        action=args.action,
        mode=args.mode,
        position=args.position,
        x=args.x,
        y=args.y,
        unit=args.unit,
        margin=args.margin,
        width=args.width,
        height=args.height,
        scale=args.scale,
        logo_scale=args.logo_scale,
        opacity=args.opacity,
        remove_background=args.remove_background,
        bg_threshold=args.bg_threshold,
        remove_tolerance=args.remove_tolerance,
        reference_slide=args.reference_slide,
    )


def main() -> None:
    args = parse_args()
    options = options_from_args(args)

    if options.action == "add":
        if not args.watermark:
            raise ValueError("--watermark is required when --action add")
        add_watermark_to_ppt(args.input, args.watermark, args.output, options)
        print(f"Done ({APP_VERSION}) [add]: {args.output}")
        return

    removed_shapes, affected_slides = remove_asset_from_ppt(args.input, args.output, options)
    print(
        f"Done ({APP_VERSION}) [remove]: {args.output}. "
        f"Removed {removed_shapes} image(s) from {affected_slides} slide(s)."
    )


if __name__ == "__main__":
    main()



