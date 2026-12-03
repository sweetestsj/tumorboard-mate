"""In-memory pathology image decoding, preview generation, and slide slot fitting.

Supports TIFF (including 16-bit and multi-page TIFFs), PNG, JPEG, and WEBP
entirely in memory without writing temporary files to disk.
"""

from __future__ import annotations

import base64
import io
import math
import re
from typing import Any, Tuple

from PIL import Image, ImageDraw, ImageFont, ImageOps, UnidentifiedImageError

SUPPORTED_FORMATS = {"TIFF", "PNG", "JPEG", "WEBP"}
SUPPORTED_EXTENSIONS = {".tif", ".tiff", ".png", ".jpg", ".jpeg", ".webp"}

_DATA_URL_RE = re.compile(
    r"^data:image/[a-zA-Z0-9.+-]+;base64,(?P<payload>.+)$", re.DOTALL
)

# Prevent accidental decompression bombs while still supporting high-res microscopy images.
Image.MAX_IMAGE_PIXELS = 120_000_000


def _normalize_numeric_band_to_8bit(img: Image.Image) -> Image.Image:
    """Convert 16-bit integer ('I;16*', 'I') or float ('F') single-band image to 8-bit 'L'."""
    extrema = img.getextrema()
    min_val, max_val = extrema if isinstance(extrema, tuple) else (0, 255)

    if img.mode == "F":
        if max_val <= min_val:
            return Image.new("L", img.size, 0)
        if 0.0 <= min_val and max_val <= 1.0:
            scale = 255.0
            offset = 0.0
        else:
            scale = 255.0 / (max_val - min_val)
            offset = -min_val * scale
        return img.point(lambda v: v * scale + offset).convert("L")

    # Integer modes: I;16, I;16L, I;16B, I;16N, I
    # Pillow's point() on I/I;16 modes requires a pure linear transform (v * scale + offset).
    if max_val <= 255 and min_val >= 0:
        return img.convert("L")

    if min_val >= 0 and max_val <= 4095:
        # Common 12-bit microscopy camera data stored in 16-bit TIFF containers
        scale = 255.0 / 4095.0
        return img.point(lambda v: v * scale).convert("L")

    if min_val >= 0 and max_val <= 65535:
        # Standard 16-bit unsigned range
        scale = 255.0 / 65535.0
        return img.point(lambda v: v * scale).convert("L")

    if max_val <= min_val:
        return Image.new("L", img.size, 0)

    scale = 255.0 / (max_val - min_val)
    offset = -min_val * scale
    return img.point(lambda v: v * scale + offset).convert("L")


def _to_rgb_8bit(img: Image.Image) -> Image.Image:
    """Convert any Pillow image mode cleanly to 8-bit RGB."""
    mode = img.mode

    if mode == "RGB":
        return img.copy()

    if mode.startswith("I;16") or mode in ("I", "F"):
        gray = _normalize_numeric_band_to_8bit(img)
        return gray.convert("RGB")

    if mode == "RGB;16":
        # Rare 16-bit RGB mode: split or convert via point
        return img.convert("RGB")

    if mode in ("RGBA", "LA", "PA"):
        rgba = img.convert("RGBA")
        background = Image.new("RGB", rgba.size, (255, 255, 255))
        background.paste(rgba, mask=rgba.split()[3])
        return background

    if mode == "P":
        if "transparency" in img.info:
            rgba = img.convert("RGBA")
            background = Image.new("RGB", rgba.size, (255, 255, 255))
            background.paste(rgba, mask=rgba.split()[3])
            return background
        return img.convert("RGB")

    # Handles L, 1, CMYK, YCbCr, LAB, HSV, etc.
    return img.convert("RGB")


def decode_image_bytes(data: bytes) -> Tuple[Image.Image, str]:
    """Decode raw image bytes in memory into an 8-bit RGB Pillow Image and format string.

    Handles TIFF (including 16-bit and multi-page TIFFs by selecting frame 0),
    PNG, JPEG, and WEBP. Never writes to disk.
    """
    if not data:
        raise ValueError("Image data is empty.")

    try:
        with Image.open(io.BytesIO(data)) as raw_img:
            orig_fmt = (raw_img.format or "UNKNOWN").upper()
            if orig_fmt not in SUPPORTED_FORMATS:
                raise ValueError(
                    f"Unsupported image format '{orig_fmt}'. "
                    "Supported formats: TIFF, PNG, JPEG, WEBP."
                )

            # For multi-page TIFFs or animated formats, explicitly select frame 0
            try:
                raw_img.seek(0)
            except EOFError:
                pass

            raw_img.load()

            # Convert to 8-bit RGB first for exotic modes before EXIF transpose
            if raw_img.mode.startswith("I;16") or raw_img.mode in ("I", "F"):
                rgb_img = _to_rgb_8bit(raw_img)
            else:
                try:
                    transposed = ImageOps.exif_transpose(raw_img)
                except Exception:
                    transposed = raw_img
                rgb_img = _to_rgb_8bit(transposed)

            return rgb_img, orig_fmt
    except UnidentifiedImageError as exc:
        raise ValueError("Unable to decode image file. Ensure it is a valid TIFF, PNG, JPEG, or WEBP.") from exc


def decode_data_url(data_url: str) -> bytes:
    """Safely decode a base64 'data:image/...;base64,...' string into raw bytes."""
    if not data_url or not isinstance(data_url, str):
        raise ValueError("Image data URL is empty.")

    stripped = data_url.strip()
    match = _DATA_URL_RE.match(stripped)
    if not match:
        raise ValueError("Invalid image data URL format.")

    payload = re.sub(r"\s+", "", match.group("payload"))
    try:
        return base64.b64decode(payload, validate=True)
    except Exception as exc:
        raise ValueError("Invalid base64 payload in image data URL.") from exc


def image_to_preview_png(data: bytes, max_dim: int = 1800) -> dict:
    """Convert raw image bytes into an 8-bit RGB PNG data URL for browser preview.

    Returns original width/height/format along with the preview PNG data URL.
    """
    img, orig_fmt = decode_image_bytes(data)
    orig_w, orig_h = img.size

    preview_img = img
    if max(orig_w, orig_h) > max_dim:
        scale = max_dim / float(max(orig_w, orig_h))
        new_size = (max(1, int(round(orig_w * scale))), max(1, int(round(orig_h * scale))))
        preview_img = img.resize(new_size, Image.Resampling.LANCZOS)

    buf = io.BytesIO()
    preview_img.save(buf, format="PNG", optimize=True)
    b64 = base64.b64encode(buf.getvalue()).decode("ascii")

    return {
        "width": orig_w,
        "height": orig_h,
        "format": orig_fmt,
        "preview_data_url": f"data:image/png;base64,{b64}",
    }


def _encode_slide_image(img: Image.Image, max_dim: int = 2400) -> io.BytesIO:
    """Downscale if larger than max_dim and encode as crisp PNG or high-quality JPEG."""
    w, h = img.size
    if max(w, h) > max_dim:
        scale = max_dim / float(max(w, h))
        new_size = (max(1, int(round(w * scale))), max(1, int(round(h * scale))))
        img = img.resize(new_size, Image.Resampling.LANCZOS)
        w, h = img.size

    buf = io.BytesIO()
    # Keep lossless PNG for smaller/medium images; use near-lossless high-quality JPEG for large photos
    if w * h <= 900_000:
        img.save(buf, format="PNG", optimize=True)
    else:
        img.save(buf, format="JPEG", quality=93, subsampling=0, optimize=True)
    buf.seek(0)
    return buf


def _get_ann_field(ann: Any, key: str, default: Any = None) -> Any:
    """Safely read a field from either an AnnotationItem object or a plain dict."""
    if isinstance(ann, dict):
        return ann.get(key, default)
    return getattr(ann, key, default)


def _parse_hex_color(color_str: str, alpha: int = 255) -> Tuple[int, int, int, int]:
    """Parse '#RRGGBB' or '#RGB' into an (R, G, B, A) tuple with safe yellow fallback."""
    if not color_str or not isinstance(color_str, str):
        return (250, 204, 21, alpha)
    cleaned = color_str.strip().lstrip("#")
    if len(cleaned) == 3:
        cleaned = "".join(c * 2 for c in cleaned)
    if len(cleaned) != 6:
        return (250, 204, 21, alpha)
    try:
        r = int(cleaned[0:2], 16)
        g = int(cleaned[2:4], 16)
        b = int(cleaned[4:6], 16)
        return (r, g, b, alpha)
    except ValueError:
        return (250, 204, 21, alpha)


def _load_annotation_font(font_size: int) -> ImageFont.ImageFont:
    """Load default Pillow font at requested pixel size, with fallback for older Pillow."""
    try:
        return ImageFont.load_default(size=font_size)
    except TypeError:
        return ImageFont.load_default()


def _draw_label_pill(
    draw: ImageDraw.ImageDraw,
    text: str,
    anchor_x: float,
    anchor_y: float,
    border_rgba: Tuple[int, int, int, int],
    font: ImageFont.ImageFont,
    img_w: int,
    img_h: int,
    center_x: bool = False,
) -> None:
    """Draw a high-contrast dark rounded pill with crisp white text."""
    label = text.strip()
    if not label:
        return

    bbox = draw.textbbox((0, 0), label, font=font)
    text_w = bbox[2] - bbox[0]
    text_h = bbox[3] - bbox[1]

    pad_x = max(6, int(round(text_h * 0.48)))
    pad_y = max(3, int(round(text_h * 0.28)))
    pill_w = text_w + 2 * pad_x
    pill_h = text_h + 2 * pad_y

    left = anchor_x - pill_w / 2.0 if center_x else anchor_x
    top = anchor_y - pill_h / 2.0

    # Clamp inside image bounds
    margin = 4.0
    left = max(margin, min(left, max(margin, img_w - pill_w - margin)))
    top = max(margin, min(top, max(margin, img_h - pill_h - margin)))
    right = left + pill_w
    bottom = top + pill_h

    radius = max(4, min(int(pill_h // 3), 12))
    outline_w = max(1, int(round(min(img_w, img_h) / 400.0)))
    draw.rounded_rectangle(
        [left, top, right, bottom],
        radius=radius,
        fill=(15, 23, 42, 224),
        outline=border_rgba,
        width=outline_w,
    )
    draw.text(
        (left + pad_x - bbox[0], top + pad_y - bbox[1]),
        label,
        font=font,
        fill=(255, 255, 255, 255),
    )


def render_annotations_on_image(
    img: Image.Image,
    annotations: list[Any],
) -> Image.Image:
    """Render pathology visual annotations (arrows, circles, text labels) onto an RGB image.

    Coordinates in each annotation are normalized (0..1) relative to image width/height.
    Returns the original image unchanged if annotations is empty.
    """
    if not annotations:
        return img

    base_rgba = img.convert("RGBA")
    w, h = base_rgba.size
    if w <= 0 or h <= 0:
        return img

    overlay = Image.new("RGBA", (w, h), (0, 0, 0, 0))
    draw = ImageDraw.Draw(overlay)

    min_dim = float(min(w, h))
    font_size = max(12, int(round(min_dim * 0.032)))
    font = _load_annotation_font(font_size)
    shadow_rgba = (15, 23, 42, 210)

    for ann in annotations:
        ann_type = str(_get_ann_field(ann, "type", "arrow") or "arrow").strip().lower()
        x1_norm = float(_get_ann_field(ann, "x1", 0.0) or 0.0)
        y1_norm = float(_get_ann_field(ann, "y1", 0.0) or 0.0)
        x2_norm = float(_get_ann_field(ann, "x2", 0.0) or 0.0)
        y2_norm = float(_get_ann_field(ann, "y2", 0.0) or 0.0)
        text = str(_get_ann_field(ann, "text", "") or "")
        color_str = str(_get_ann_field(ann, "color", "#FACC15") or "#FACC15")
        stroke_width = float(_get_ann_field(ann, "stroke_width", 3.0) or 3.0)

        x1, y1 = x1_norm * w, y1_norm * h
        x2, y2 = x2_norm * w, y2_norm * h
        lw = max(2, int(round(stroke_width * min_dim / 600.0)))
        color_rgba = _parse_hex_color(color_str, alpha=255)

        if ann_type == "arrow":
            dx = x2 - x1
            dy = y2 - y1
            length = math.hypot(dx, dy)
            if length < 1.0:
                # Degenerate zero-length arrow: render a short visible pointer
                dx = max(14.0, min_dim * 0.05)
                dy = 0.0
                x2 = x1 + dx
                y2 = y1 + dy
                length = dx

            ux, uy = dx / length, dy / length
            px, py = -uy, ux  # perpendicular unit vector

            head_len = max(lw * 4.2, min(min_dim * 0.055, length * 0.42))
            head_half_w = head_len * 0.48
            base_x = x2 - ux * head_len
            base_y = y2 - uy * head_len

            # Subtle dark shadow behind shaft and arrowhead for crisp visibility on bright H&E
            shadow_w = lw + max(3, int(round(lw * 0.65)))
            shaft_end_x = x2 - ux * (head_len * 0.72)
            shaft_end_y = y2 - uy * (head_len * 0.72)
            draw.line([(x1, y1), (shaft_end_x, shaft_end_y)], fill=shadow_rgba, width=shadow_w)

            pad_h = max(2.0, lw * 0.55)
            shadow_head = [
                (x2 + ux * pad_h, y2 + uy * pad_h),
                (base_x - ux * (pad_h * 0.6) + px * (head_half_w + pad_h), base_y - uy * (pad_h * 0.6) + py * (head_half_w + pad_h)),
                (base_x - ux * (pad_h * 0.6) - px * (head_half_w + pad_h), base_y - uy * (pad_h * 0.6) - py * (head_half_w + pad_h)),
            ]
            draw.polygon(shadow_head, fill=shadow_rgba)

            # Foreground shaft and filled triangular arrowhead
            draw.line([(x1, y1), (shaft_end_x, shaft_end_y)], fill=color_rgba, width=lw)
            head_poly = [
                (x2, y2),
                (base_x + px * head_half_w, base_y + py * head_half_w),
                (base_x - px * head_half_w, base_y - py * head_half_w),
            ]
            draw.polygon(head_poly, fill=color_rgba)

            if text.strip():
                _draw_label_pill(
                    draw,
                    text,
                    anchor_x=x1,
                    anchor_y=y1 - max(10.0, font_size * 0.75),
                    border_rgba=color_rgba,
                    font=font,
                    img_w=w,
                    img_h=h,
                    center_x=True,
                )

        elif ann_type == "circle":
            left = min(x1, x2)
            right = max(x1, x2)
            top = min(y1, y2)
            bottom = max(y1, y2)

            if abs(right - left) < 2.0 and abs(bottom - top) < 2.0:
                default_r = 0.06 * min_dim
                left = x1 - default_r
                right = x1 + default_r
                top = y1 - default_r
                bottom = y1 + default_r

            # Subtle dark outer halo for contrast
            halo_pad = max(1.5, lw * 0.4)
            draw.ellipse(
                [left - halo_pad, top - halo_pad, right + halo_pad, bottom + halo_pad],
                outline=shadow_rgba,
                width=lw + max(2, int(round(lw * 0.5))),
            )
            draw.ellipse(
                [left, top, right, bottom],
                outline=color_rgba,
                width=lw,
            )

            if text.strip():
                _draw_label_pill(
                    draw,
                    text,
                    anchor_x=(left + right) / 2.0,
                    anchor_y=top - max(10.0, font_size * 0.75),
                    border_rgba=color_rgba,
                    font=font,
                    img_w=w,
                    img_h=h,
                    center_x=True,
                )

        elif ann_type == "text":
            if text.strip():
                _draw_label_pill(
                    draw,
                    text,
                    anchor_x=x1,
                    anchor_y=y1,
                    border_rgba=color_rgba,
                    font=font,
                    img_w=w,
                    img_h=h,
                    center_x=False,
                )

    composited = Image.alpha_composite(base_rgba, overlay)
    return composited.convert("RGB")


def prepare_image_for_slot(
    data: bytes,
    slot_w_emu: int,
    slot_h_emu: int,
    fit_mode: str = "contain",
    annotations: list[Any] | None = None,
) -> Tuple[io.BytesIO, int, int, int, int]:
    """Prepare an image for insertion into a PowerPoint image slot.

    Args:
        data: Raw image bytes (TIFF, PNG, JPEG, WEBP).
        slot_w_emu: Target slot width in EMUs.
        slot_h_emu: Target slot height in EMUs.
        fit_mode: 'contain' (Full Field — never crops, centered with exact aspect ratio)
                  or 'cover' (Fill Frame — center-cropped to exact slot aspect ratio).
        annotations: Optional list of AnnotationItem (or dicts) baked into the image
                     before resizing/cropping.

    Returns:
        Tuple of (image_bytes_io, offset_x_emu, offset_y_emu, draw_w_emu, draw_h_emu).
    """
    if slot_w_emu <= 0 or slot_h_emu <= 0:
        raise ValueError("Slot dimensions must be positive.")

    img, _ = decode_image_bytes(data)
    img_w, img_h = img.size
    if img_w <= 0 or img_h <= 0:
        raise ValueError("Decoded image has invalid dimensions.")

    if annotations:
        img = render_annotations_on_image(img, annotations)

    mode = (fit_mode or "contain").strip().lower()
    slot_ratio = slot_w_emu / float(slot_h_emu)
    img_ratio = img_w / float(img_h)

    if mode == "cover":
        # Center-crop to match the exact slot aspect ratio
        if img_ratio > slot_ratio:
            # Image is wider than slot: crop left & right
            target_w = max(1, int(round(img_h * slot_ratio)))
            left = max(0, (img_w - target_w) // 2)
            cropped = img.crop((left, 0, left + target_w, img_h))
        elif img_ratio < slot_ratio:
            # Image is taller than slot: crop top & bottom
            target_h = max(1, int(round(img_w / slot_ratio)))
            top = max(0, (img_h - target_h) // 2)
            cropped = img.crop((0, top, img_w, top + target_h))
        else:
            cropped = img

        buf = _encode_slide_image(cropped)
        return buf, 0, 0, slot_w_emu, slot_h_emu

    # Default: 'contain' (Full Field) — NEVER crops! Preserves exact aspect ratio.
    if img_ratio > slot_ratio:
        draw_w = slot_w_emu
        draw_h = max(1, int(round(slot_w_emu / img_ratio)))
    else:
        draw_h = slot_h_emu
        draw_w = max(1, int(round(slot_h_emu * img_ratio)))

    offset_x = (slot_w_emu - draw_w) // 2
    offset_y = (slot_h_emu - draw_h) // 2

    buf = _encode_slide_image(img)
    return buf, offset_x, offset_y, draw_w, draw_h
