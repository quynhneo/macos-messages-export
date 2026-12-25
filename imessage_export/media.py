"""Attachment resolution and image conversion/resizing for DOCX embedding."""

from __future__ import annotations

import io
import os
import subprocess
import tempfile
from dataclasses import dataclass
from typing import Optional

from PIL import Image, ImageOps

from .models import Attachment

# Register HEIC/HEIF opener if pillow-heif is installed
try:
    import pillow_heif

    pillow_heif.register_heif_opener()
    _HAS_PILLOW_HEIF = True
except Exception:
    _HAS_PILLOW_HEIF = False


@dataclass
class PreparedMedia:
    is_embedded_image: bool
    image_bytes: Optional[bytes] = None
    width_px: int = 0
    height_px: int = 0
    label: str = ""  # Fallback / caption text


def resolve_attachment_path(
    filename: Optional[str], attachments_root: Optional[str] = None
) -> Optional[str]:
    """Expand `~` in `attachment.filename` or remap under `attachments_root`."""
    if not filename:
        return None
    if attachments_root:
        # Remap ~/Library/Messages/Attachments/<rel> when testing or using a backup
        marker = "Attachments/"
        if marker in filename:
            rel = filename.split(marker, 1)[1]
            return os.path.join(attachments_root, rel)
        if not os.path.isabs(filename) and not filename.startswith("~"):
            return os.path.join(attachments_root, filename)
    return os.path.expanduser(filename)


def prepare_attachment_for_docx(
    attachment: Attachment, max_px: int = 1400, jpeg_quality: int = 88
) -> PreparedMedia:
    """Prepare an attachment for embedding in a DOCX file.

    - Converts HEIC/HEIF/WebP/TIFF/etc. to JPEG or PNG in memory.
    - Applies EXIF orientation so portrait photos are upright.
    - Scales down oversized images so the output DOCX stays fast and compact.
    - Returns clean placeholder labels for missing (iCloud-offloaded) or non-image files.
    """
    display_name = attachment.transfer_name or (
        os.path.basename(attachment.filename) if attachment.filename else "attachment"
    )
    path = attachment.resolved_path

    if not path or not os.path.exists(path):
        kind = "Image" if attachment.is_image else "Attachment"
        return PreparedMedia(
            is_embedded_image=False,
            label=f"[{kind} not downloaded locally: {display_name}]",
        )

    if not attachment.is_image:
        mime_part = f", {attachment.mime_type}" if attachment.mime_type else ""
        size_part = f", {_format_bytes(attachment.total_bytes)}" if attachment.total_bytes else ""
        return PreparedMedia(
            is_embedded_image=False,
            label=f"[Attachment: {display_name}{mime_part}{size_part}]",
        )

    img = _open_image_with_fallback(path)
    if img is None:
        return PreparedMedia(
            is_embedded_image=False,
            label=f"[Unreadable image: {display_name}]",
        )

    try:
        img = ImageOps.exif_transpose(img)
        if max(img.width, img.height) > max_px:
            img.thumbnail((max_px, max_px), Image.Resampling.LANCZOS)

        buf = io.BytesIO()
        has_alpha = img.mode in ("RGBA", "LA") or (
            img.mode == "P" and "transparency" in img.info
        )
        if has_alpha:
            img.convert("RGBA").save(buf, format="PNG", optimize=True)
        else:
            img.convert("RGB").save(buf, format="JPEG", quality=jpeg_quality, optimize=True)

        return PreparedMedia(
            is_embedded_image=True,
            image_bytes=buf.getvalue(),
            width_px=img.width,
            height_px=img.height,
            label=display_name,
        )
    except Exception:
        return PreparedMedia(
            is_embedded_image=False,
            label=f"[Could not process image: {display_name}]",
        )
    finally:
        img.close()


def _open_image_with_fallback(path: str) -> Optional[Image.Image]:
    """Open an image via Pillow (+ pillow-heif), falling back to macOS `sips` if needed."""
    try:
        img = Image.open(path)
        img.load()
        return img
    except Exception:
        pass

    # Fallback: use macOS built-in `sips` to convert HEIC/HEIF/exotic formats to JPEG
    try:
        with tempfile.TemporaryDirectory(prefix="imsg_sips_") as tmpdir:
            out_path = os.path.join(tmpdir, "converted.jpg")
            res = subprocess.run(
                ["sips", "-s", "format", "jpeg", path, "--out", out_path],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                timeout=20,
                check=False,
            )
            if res.returncode == 0 and os.path.exists(out_path):
                img = Image.open(out_path)
                img.load()
                return img
    except Exception:
        pass

    return None


def _format_bytes(num_bytes: int) -> str:
    if num_bytes < 1024:
        return f"{num_bytes} B"
    if num_bytes < 1024 * 1024:
        return f"{num_bytes / 1024:.1f} KB"
    return f"{num_bytes / (1024 * 1024):.1f} MB"
