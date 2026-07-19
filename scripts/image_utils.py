"""Reusable image helpers: WebP conversion and aspect-ratio-safe cropping.

These functions are used by extract_images.py (source conversion) and
build_presentation.py (fitting a source photo into a slide picture frame
without ever stretching it).
"""
from __future__ import annotations

import os
from typing import Tuple

from PIL import Image, ImageOps

JPEG_QUALITY = 94


def convert_webp_to_jpeg(src_path: str, dest_path: str, quality: int = JPEG_QUALITY) -> str:
    """Convert a WebP (or any) image to a standard RGB JPEG.

    No-op-safe: if the source is already a JPEG/PNG this simply
    re-saves it once (never runs a recompression loop).
    """
    with Image.open(src_path) as img:
        img = ImageOps.exif_transpose(img)
        if img.mode in ("RGBA", "P", "LA"):
            background = Image.new("RGB", img.size, (255, 255, 255))
            if img.mode != "RGBA":
                img = img.convert("RGBA")
            background.paste(img, mask=img.split()[-1])
            img = background
        else:
            img = img.convert("RGB")
        os.makedirs(os.path.dirname(dest_path) or ".", exist_ok=True)
        img.save(dest_path, "JPEG", quality=quality, optimize=True)
    return dest_path


def compute_crop_box(
    src_w: int,
    src_h: int,
    target_ratio: float,
    focus: Tuple[float, float] = (0.5, 0.5),
) -> Tuple[int, int, int, int]:
    """Compute a pixel crop box (left, top, right, bottom) that matches
    ``target_ratio`` (width / height) as closely as possible without ever
    exceeding the source image bounds (i.e. no stretching, only cropping).

    ``focus`` is a fractional (x, y) point in the source image, each in
    [0, 1], that the crop should try to stay centered on. Defaults to the
    image center; callers can shift it to avoid cutting off a subject that
    is off-center (e.g. a waterfall on the left third of a frame).
    """
    src_ratio = src_w / src_h
    if src_ratio > target_ratio:
        # Source is relatively wider than target -> crop the width.
        new_w = int(round(src_h * target_ratio))
        new_h = src_h
    else:
        # Source is relatively taller than target -> crop the height.
        new_w = src_w
        new_h = int(round(src_w / target_ratio))

    fx, fy = focus
    fx = min(max(fx, 0.0), 1.0)
    fy = min(max(fy, 0.0), 1.0)

    center_x = src_w * fx
    center_y = src_h * fy

    left = center_x - new_w / 2
    top = center_y - new_h / 2

    left = min(max(left, 0), src_w - new_w)
    top = min(max(top, 0), src_h - new_h)

    left, top = int(round(left)), int(round(top))
    right, bottom = left + new_w, top + new_h
    return left, top, right, bottom


MAX_LONG_EDGE = 2200  # px - plenty of resolution for a slide/PDF print, keeps file size sane


def crop_to_ratio(
    src_path: str,
    dest_path: str,
    target_ratio: float,
    focus: Tuple[float, float] = (0.5, 0.5),
    quality: int = JPEG_QUALITY,
    max_long_edge: int = MAX_LONG_EDGE,
) -> Tuple[int, int]:
    """Crop the image at ``src_path`` to ``target_ratio`` (w/h) and save it
    to ``dest_path``. The image is only ever cropped, never stretched or
    upscaled beyond its native resolution. After cropping, the image is
    downscaled (never upscaled) so its longest edge is at most
    ``max_long_edge`` pixels - full-resolution source photos (often 6000px+)
    are far more detail than a slide or printed PDF page can show, and
    keeping them at native size would bloat the .pptx for no visible benefit.
    """
    with Image.open(src_path) as img:
        img = ImageOps.exif_transpose(img)
        img = img.convert("RGB")
        left, top, right, bottom = compute_crop_box(img.width, img.height, target_ratio, focus)
        cropped = img.crop((left, top, right, bottom))
        long_edge = max(cropped.size)
        if max_long_edge and long_edge > max_long_edge:
            scale = max_long_edge / long_edge
            new_size = (max(1, round(cropped.width * scale)), max(1, round(cropped.height * scale)))
            cropped = cropped.resize(new_size, Image.LANCZOS)
        os.makedirs(os.path.dirname(dest_path) or ".", exist_ok=True)
        cropped.save(dest_path, "JPEG", quality=quality, optimize=True)
        return cropped.size


def get_image_size(path: str) -> Tuple[int, int]:
    with Image.open(path) as img:
        return img.size


def cap_resolution(path: str, max_long_edge: int = 3200, quality: int = JPEG_QUALITY) -> Tuple[int, int]:
    """Downscale an image in place (re-saved as JPEG) if its longest edge
    exceeds ``max_long_edge``. Never upscales. Used right after downloading
    source photographs: Wikimedia originals are often 6000-8000px on the
    long edge, far more resolution than a 13.333in slide or printed PDF page
    can show, so keeping full-resolution originals only bloats the repo.
    The Commons source URL (recorded in image_credits.json) remains the
    reference for the true original resolution if a full-res copy is ever
    needed again.
    """
    with Image.open(path) as img:
        img = ImageOps.exif_transpose(img)
        img = img.convert("RGB")
        long_edge = max(img.size)
        if long_edge > max_long_edge:
            scale = max_long_edge / long_edge
            new_size = (max(1, round(img.width * scale)), max(1, round(img.height * scale)))
            img = img.resize(new_size, Image.LANCZOS)
        img.save(path, "JPEG", quality=quality, optimize=True)
        return img.size
