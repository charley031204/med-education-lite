"""Render deterministic numbered pointers without changing source photograph pixels.

Usage: python render_indication.py --group C:/absolute/path/G01.json
Paths may be absolute or relative to the group JSON. Coordinates are original-
image pixels. The start is the numbered-circle centre; the end is the narrow
arrow tip. Only the transparent overlay is supersampled. The source is never
resized, recolored, or overwritten; previews are separate review artifacts.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import math
import os
import re
import sys
from pathlib import Path
from typing import Any

from PIL import Image, ImageChops, ImageDraw, ImageFont


VERSION = "1.3.3"
DISPLAY_WIDTH = 350
SUPERSAMPLE = 4
COLORS = ((32, 228, 250, 255), (255, 211, 78, 255))
BLACK = (0, 0, 0, 255)
DARK = (16, 24, 32, 255)


def file_sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def pixel_sha256(image: Image.Image) -> str:
    return hashlib.sha256(image.tobytes()).hexdigest()


def coordinate(value: Any, name: str, width: int, height: int) -> tuple[float, float]:
    if not isinstance(value, list) or len(value) != 2:
        raise ValueError(f"{name}: expected [x, y]")
    if any(isinstance(v, bool) or not isinstance(v, (int, float)) for v in value):
        raise ValueError(f"{name}: coordinates must be numbers")
    try:
        x, y = (float(v) for v in value)
    except OverflowError as error:
        raise ValueError(f"{name}: coordinates must be finite") from error
    if not all(math.isfinite(v) for v in (x, y)):
        raise ValueError(f"{name}: coordinates must be finite")
    if not (0 <= x < width and 0 <= y < height):
        raise ValueError(f"{name}: {value} is outside source bounds {width} x {height}")
    return float(x), float(y)


def choose_font(size: int) -> ImageFont.FreeTypeFont:
    candidates = (
        "DejaVuSans-Bold.ttf",
        str(Path(ImageFont.__file__).parent / "fonts" / "DejaVuSans-Bold.ttf"),
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
        "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
    )
    if os.environ.get("WINDIR"):
        candidates += (str(Path(os.environ["WINDIR"]) / "Fonts" / "arialbd.ttf"),)
    for candidate in candidates:
        try:
            return ImageFont.truetype(candidate, size)
        except OSError:
            pass
    # Recent Pillow ships an embedded scalable font, independent of OS fonts.
    try:
        font = ImageFont.load_default(size=size)
        if isinstance(font, ImageFont.FreeTypeFont):
            return font
    except (OSError, TypeError, ImportError):
        pass
    raise ValueError("No scalable font found; install DejaVu Sans or Pillow with its embedded scalable font")


def group_relative_path(value: Any, group_path: Path, field: str) -> Path:
    if not isinstance(value, str) or not value.strip():
        raise ValueError(f"{field} must be a non-empty path string")
    path = Path(value)
    return (path if path.is_absolute() else group_path.parent / path).resolve()


def output_path_for(group: dict[str, Any], group_path: Path, field: str, default: str) -> Path:
    value = group.get(field)
    return group_relative_path(default if value is None or value == "" else value, group_path, field)


def protect_paths(source: Path, group: Path, written: tuple[Path, ...]) -> None:
    if len(set(written)) != len(written):
        raise ValueError("Output, overlay, and preview paths must be distinct")
    for path in written:
        if path in (source, group):
            raise ValueError("Output paths must not overwrite the source or group JSON")
        if path.exists():
            if not path.is_file():
                raise ValueError("Output paths must name files")
            if any(path.samefile(protected) for protected in (source, group)):
                raise ValueError("Output paths must not alias the source or group JSON")
    for index, path in enumerate(written):
        for other in written[index + 1:]:
            if path.exists() and other.exists() and path.samefile(other):
                raise ValueError("Output, overlay, and preview must not alias each other")


def pixels_equal(left: Image.Image, right: Image.Image) -> bool:
    return left.mode == right.mode and left.size == right.size and left.tobytes() == right.tobytes()


def write_png(image: Image.Image, path: Path, icc_profile: bytes | None = None) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    options = {"icc_profile": icc_profile} if icc_profile else {}
    image.save(path, format="PNG", compress_level=9, **options)


def render(group_path: Path) -> dict[str, Any]:
    group_path = group_path.resolve(strict=True)
    group = json.loads(group_path.read_text(encoding="utf-8-sig"))
    if not isinstance(group, dict):
        raise ValueError("Group JSON must contain an object")
    group_id = group.get("group_id")
    if not isinstance(group_id, str) or not re.fullmatch(r"[A-Za-z0-9_-]+", group_id):
        raise ValueError("group_id must contain only letters, digits, underscores, and hyphens")
    source_path = group_relative_path(group.get("source_path"), group_path, "source_path").resolve(strict=True)
    source_sha_before = file_sha256(source_path)
    with Image.open(source_path) as opened:
        source_mode = opened.mode
        if source_mode not in ("RGB", "RGBA", "L", "LA", "P", "1"):
            raise ValueError(f"Unsupported source mode {source_mode}; a color-preserving RGB/RGBA source is required")
        if getattr(opened, "n_frames", 1) != 1:
            raise ValueError("Animated or multi-frame source images are not supported")
        icc_profile = opened.info.get("icc_profile")
        output_mode = "RGBA" if "A" in opened.getbands() or "transparency" in opened.info else "RGB"
        source = opened.convert(output_mode)
    width, height = source.size
    scale = width / DISPLAY_WIDTH
    high_scale = scale * SUPERSAMPLE

    annotations = group.get("annotations")
    if not isinstance(annotations, list) or not annotations:
        raise ValueError("annotations must be a non-empty list")
    if len(annotations) > 4:
        justification = group.get("annotation_count_justification")
        if not isinstance(justification, str) or not justification.strip():
            raise ValueError("More than four annotations require annotation_count_justification text")
    if any(not isinstance(annotation, dict) for annotation in annotations):
        raise ValueError("Each annotation must be an object")
    ids = [annotation.get("id") for annotation in annotations]
    if any(isinstance(identifier, bool) or not isinstance(identifier, int) for identifier in ids):
        raise ValueError("Annotation ids must be integers 1..N")
    if ids != list(range(1, len(annotations) + 1)):
        raise ValueError("Annotation ids must be sequential 1..N in list order")

    output_path = output_path_for(group, group_path, "output_image", f"assets/{group_id}_indication.png")
    overlay_path = output_path_for(group, group_path, "overlay_mask", str(output_path.with_name(f"{output_path.stem}_overlay.png")))
    preview_path = output_path_for(group, group_path, "preview_350", f"previews/{group_id}_350.png")
    written_paths = (output_path, overlay_path, preview_path)
    protect_paths(source_path, group_path, written_paths)
    for field, path in zip(("output_image", "overlay_mask", "preview_350"), written_paths):
        if path.suffix.lower() != ".png":
            raise ValueError(f"{field} must use the .png extension")

    # These dimensions are in the eventual 350px-wide display, not source pixels.
    circle_radius = 11.5
    outer_radius = 12.4
    shaft_width = 1.6
    outline_width = 0.8
    head_length = 6.2
    head_halfwidth = 2.7
    prepared = []
    for annotation in annotations:
        identifier = annotation["id"]
        for field in ("feature", "visible_basis"):
            if not isinstance(annotation.get(field), str) or not annotation[field].strip():
                raise ValueError(f"annotation {identifier}: {field} must be non-empty text")
        if "limitation" in annotation and not isinstance(annotation["limitation"], str):
            raise ValueError(f"annotation {identifier}: limitation must be text when provided")
        start = coordinate(annotation.get("start"), f"annotation {identifier} start", width, height)
        end = coordinate(annotation.get("end"), f"annotation {identifier} end", width, height)
        # Include the downsampling filter's source-pixel halo in edge clearance.
        margin = outer_radius * scale + 3
        if not (margin <= start[0] <= width - 1 - margin and margin <= start[1] <= height - 1 - margin):
            raise ValueError(f"annotation {identifier}: circle centre needs {margin:.1f}px source-edge margin")
        distance = math.dist(start, end)
        minimum = (outer_radius + head_length + 1.5) * scale
        if distance < minimum:
            raise ValueError(f"annotation {identifier}: start/end distance must be at least {minimum:.1f}px")
        prepared.append((identifier, start, end))

    overlay_high = Image.new("RGBA", (width * SUPERSAMPLE, height * SUPERSAMPLE), (0, 0, 0, 0))
    draw = ImageDraw.Draw(overlay_high)
    font = choose_font(max(1, round(20 * high_scale)))
    font_box = font.getbbox("0123456789")
    actual_height = font_box[3] - font_box[1]
    font = choose_font(max(1, round(font.size * 15 * high_scale / actual_height)))

    def pt(x: float, y: float) -> tuple[float, float]:
        return x * SUPERSAMPLE, y * SUPERSAMPLE

    def ellipse(cx: float, cy: float, radius_display: float, fill: tuple[int, int, int, int]) -> None:
        radius = radius_display * high_scale
        draw.ellipse((cx - radius, cy - radius, cx + radius, cy + radius), fill=fill)

    # Draw all arrows before circles so every numbered circle stays legible.
    for identifier, start, end in prepared:
        color = COLORS[(identifier - 1) % len(COLORS)]
        distance = math.dist(start, end)
        ux, uy = (end[0] - start[0]) / distance, (end[1] - start[1]) / distance
        px, py = -uy, ux
        shaft_start = pt(start[0] + ux * circle_radius * scale, start[1] + uy * circle_radius * scale)
        tip = pt(*end)
        base = (end[0] - ux * head_length * scale, end[1] - uy * head_length * scale)
        base_high = pt(*base)
        triangle = (
            tip,
            pt(base[0] + px * head_halfwidth * scale, base[1] + py * head_halfwidth * scale),
            pt(base[0] - px * head_halfwidth * scale, base[1] - py * head_halfwidth * scale),
        )
        draw.line((shaft_start, base_high), fill=BLACK, width=max(1, round((shaft_width + 2 * outline_width) * high_scale)))
        draw.line((*triangle, triangle[0]), fill=BLACK, width=max(1, round(2 * outline_width * high_scale)), joint="curve")
        draw.line((shaft_start, base_high), fill=color, width=max(1, round(shaft_width * high_scale)))
        draw.polygon(triangle, fill=color)

    for identifier, start, _ in prepared:
        color = COLORS[(identifier - 1) % len(COLORS)]
        cx, cy = pt(*start)
        ellipse(cx, cy, outer_radius, BLACK)
        ellipse(cx, cy, circle_radius, color)
        ellipse(cx, cy, circle_radius - 1.0, DARK)
        label = str(identifier)
        label_font = font
        box = label_font.getbbox(label)
        allowed_width = (circle_radius * 2 - 5) * high_scale
        if box[2] - box[0] > allowed_width:
            label_font = choose_font(max(1, round(font.size * allowed_width / (box[2] - box[0]))))
            box = label_font.getbbox(label)
        text_x = cx - (box[2] - box[0]) / 2 - box[0]
        text_y = cy - (box[3] - box[1]) / 2 - box[1]
        draw.text((text_x, text_y), label, font=label_font, fill=(255, 255, 255, 255))

    overlay = overlay_high.resize(source.size, Image.Resampling.LANCZOS)
    del overlay_high, draw
    result = Image.alpha_composite(source.convert("RGBA"), overlay).convert(output_mode)
    preview_height = max(1, round(height * DISPLAY_WIDTH / width))
    preview = result.resize((DISPLAY_WIDTH, preview_height), Image.Resampling.LANCZOS)
    protect_paths(source_path, group_path, written_paths)
    write_png(result, output_path, icc_profile)
    write_png(overlay, overlay_path)
    write_png(preview, preview_path, icc_profile)

    # Verify saved PNGs, rather than only the in-memory composition.
    with Image.open(output_path) as saved:
        saved_result = saved.copy()
        profile_preserved = saved.info.get("icc_profile") == icc_profile
    with Image.open(overlay_path) as saved:
        saved_overlay = saved.convert("RGBA")
    with Image.open(preview_path) as saved:
        saved_preview = saved.copy()
    if saved_result.size != source.size or saved_overlay.size != source.size:
        raise RuntimeError("Saved output dimensions do not match source")
    if saved_result.mode != output_mode or saved_preview.size != (DISPLAY_WIDTH, preview_height):
        raise RuntimeError("Saved output mode or preview dimensions do not match the render contract")
    alpha = saved_overlay.getchannel("A")
    outside = alpha.point(lambda value: 255 if value == 0 else 0)
    difference = ImageChops.difference(source, saved_result)
    outside_difference = Image.new(output_mode, source.size)
    outside_difference.paste(difference, mask=outside)
    # RGBA.getbbox() normally checks alpha only: inspect every band instead.
    outside_equal = all(band.getbbox() is None for band in outside_difference.split())
    alpha_histogram = alpha.histogram()
    source_unchanged = file_sha256(source_path) == source_sha_before
    reconstructed = Image.alpha_composite(source.convert("RGBA"), saved_overlay).convert(output_mode)
    reconstruction_equal = pixels_equal(reconstructed, saved_result)
    if not outside_equal or not source_unchanged or not reconstruction_equal or not profile_preserved:
        raise RuntimeError("Pixel preservation or source-integrity validation failed")

    group["output_image"] = str(output_path)
    group["overlay_mask"] = str(overlay_path)
    group["preview_350"] = str(preview_path)
    renderer_metadata = {
        "name": "render_indication.py",
        "version": VERSION,
        "source_mode": source_mode,
        "source_color_mode": output_mode,
        "output_mode": output_mode,
        "overlay_mode": "RGBA",
        "source_dimensions": [width, height],
        "output_dimensions": list(saved_result.size),
        "preview_dimensions": [DISPLAY_WIDTH, preview_height],
        "source_file_sha256": source_sha_before,
        "source_sha256": source_sha_before,
        "source_pixel_sha256": pixel_sha256(source),
        "source_rgb_pixel_sha256": pixel_sha256(source.convert("RGB")),
        "output_file_sha256": file_sha256(output_path),
        "output_sha256": file_sha256(output_path),
        "output_pixel_sha256": pixel_sha256(saved_result),
        "output_rgb_pixel_sha256": pixel_sha256(saved_result.convert("RGB")),
        "overlay_file_sha256": file_sha256(overlay_path),
        "preview_file_sha256": file_sha256(preview_path),
        "source_file_unchanged": source_unchanged,
        "source_color_profile_preserved": profile_preserved,
        "outside_overlay_pixels_identical": outside_equal,
        "outside_overlay_pixel_count": alpha_histogram[0],
        "overlay_pixel_count": width * height - alpha_histogram[0],
        "overlay_reconstructs_output": reconstruction_equal,
        "mask_definition": "overlay_mask is transparent RGBA; outside means alpha == 0",
        "style_at_350px": {
            "number_glyph_height_target_px": 15,
            "shaft_width_px": shaft_width,
            "shaft_outline_each_side_px": outline_width,
            "circle_outer_radius_px": outer_radius,
            "arrowhead_length_px": head_length,
            "colors": ["#20E4FA", "#FFD34E"],
            "font": str(font.path) if isinstance(font.path, (str, bytes, Path)) else "Pillow embedded default",
        },
        "supersampled_overlay_only": SUPERSAMPLE,
    }
    previous_metadata = group.get("renderer", {})
    group["renderer"] = {**previous_metadata, **renderer_metadata} if isinstance(previous_metadata, dict) else renderer_metadata
    group_path.write_text(json.dumps(group, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return {"group_id": group_id, "output_image": str(output_path), "overlay_mask": str(overlay_path), "preview_350": str(preview_path), "outside_overlay_pixels_identical": outside_equal}


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--group", type=Path, required=True, help="Path to one group JSON; updated in place after validation")
    args = parser.parse_args()
    try:
        summary = render(args.group)
    except (OSError, ValueError, RuntimeError) as error:
        print(f"render_indication: {error}", file=sys.stderr)
        return 2
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
