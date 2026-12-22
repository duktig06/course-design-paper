"""Image sanitization and in-memory caching for embedded DOCX figures."""
from __future__ import annotations

from io import BytesIO
from pathlib import Path

from PIL import Image, ImageOps

_SENSITIVE_PNG_INFO_KEYS = frozenset({
    'exif', 'xml:com.adobe.xmp', 'xmp', 'comment', 'author', 'title',
    'source', 'software', 'copyright', 'description', 'creation time',
    'raw profile type exif', 'raw profile type xmp', 'raw profile type iptc',
})

# Bounded in-process cache keyed by (resolved_path_str, mtime_ns, size) -> (png_bytes, aspect_ratio)
_IMAGE_CACHE: dict[tuple[str, int, int], tuple[bytes, float]] = {}
_MAX_CACHE_ITEMS = 64


def _is_clean_png(im: Image.Image) -> bool:
    """Return True if a PNG is already RGB/RGBA without EXIF/text metadata or orientation tags."""
    if im.format != 'PNG':
        return False
    if im.mode not in ('RGB', 'RGBA'):
        return False
    for key in im.info:
        low = str(key).lower()
        if low in _SENSITIVE_PNG_INFO_KEYS or low.startswith('raw profile') or 'exif' in low or 'xmp' in low:
            return False
    return True


def safe_pic(path: Path | str) -> tuple[BytesIO, float]:
    """Load an image, normalize orientation & strip metadata, returning ``(BytesIO, height/width)``."""
    resolved = Path(path).resolve()
    st = resolved.stat()
    cache_key = (str(resolved), st.st_mtime_ns, st.st_size)
    cached = _IMAGE_CACHE.get(cache_key)
    if cached is not None:
        raw_bytes, ratio = cached
        return BytesIO(raw_bytes), ratio

    raw_src = resolved.read_bytes()
    with Image.open(BytesIO(raw_src)) as im:
        ratio = im.height / im.width
        if _is_clean_png(im):
            out_bytes = raw_src
        else:
            transposed = ImageOps.exif_transpose(im)
            ratio = transposed.height / transposed.width
            clean = transposed.convert('RGBA')
            clean.info.clear()
            buf = BytesIO()
            clean.save(buf, 'PNG', compress_level=1)
            out_bytes = buf.getvalue()

    if len(_IMAGE_CACHE) >= _MAX_CACHE_ITEMS:
        _IMAGE_CACHE.pop(next(iter(_IMAGE_CACHE)))
    _IMAGE_CACHE[cache_key] = (out_bytes, ratio)
    return BytesIO(out_bytes), ratio


def clear_image_cache() -> None:
    _IMAGE_CACHE.clear()


__all__ = ['clear_image_cache', 'safe_pic']
