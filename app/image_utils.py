"""In-memory pathology image decoding, preview generation, and slide slot fitting.

Supports TIFF (including 16-bit and multi-page TIFFs), PNG, JPEG, and WEBP
entirely in memory without writing temporary files to disk.
"""

from __future__ import annotations

import base64
import io
import re
from typing import Tuple

from PIL import Image, ImageOps, UnidentifiedImageError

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


def prepare_image_for_slot(
    data: bytes,
    slot_w_emu: int,
    slot_h_emu: int,
    fit_mode: str = "contain",
) -> Tuple[io.BytesIO, int, int, int, int]:
    """Prepare an image for insertion into a PowerPoint image slot.

    Args:
        data: Raw image bytes (TIFF, PNG, JPEG, WEBP).
        slot_w_emu: Target slot width in EMUs.
        slot_h_emu: Target slot height in EMUs.
        fit_mode: 'contain' (Full Field — never crops, centered with exact aspect ratio)
                  or 'cover' (Fill Frame — center-cropped to exact slot aspect ratio).

    Returns:
        Tuple of (image_bytes_io, offset_x_emu, offset_y_emu, draw_w_emu, draw_h_emu).
    """
    if slot_w_emu <= 0 or slot_h_emu <= 0:
        raise ValueError("Slot dimensions must be positive.")

    img, _ = decode_image_bytes(data)
    img_w, img_h = img.size
    if img_w <= 0 or img_h <= 0:
        raise ValueError("Decoded image has invalid dimensions.")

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
