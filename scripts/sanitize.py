"""One-shot DOCX privacy & metadata sanitizer.
Strips core/extended properties (author, last_modified_by, company, manager, comments),
strips EXIF/metadata from embedded raster images, and scrubs local absolute user paths
from XML text nodes where safe (while keeping OOXML structure valid)."""
import argparse
import io
import json
import re
import sys
import zipfile
from pathlib import Path
from lxml import etree
from PIL import Image, ImageOps

LOCAL_PATH_RE = re.compile(
    r'(/Users/[^\s"\'<>\\]+|[A-Za-z]:\\Users\\[^\s"\'<>]+|/home/[^\s"\'<>\\]+|file://[^\s"\'<>]+)',
    re.I,
)

CORE_CLEAR_TAGS = (
    'creator',
    'lastModifiedBy',
    'description',
    'keywords',
    'subject',
    'category',
    'comments',
    'identifier',
    'version',
)

APP_CLEAR_TAGS = (
    'Company',
    'Manager',
    'HyperlinkBase',
)


_SAFE_PNG_INFO_KEYS = frozenset({'dpi', 'srgb', 'gamma', 'chromaticity', 'transparency'})


def _strip_image_metadata(raw: bytes, ext: str) -> tuple[bytes, bool, bool]:
    """Re-encode PNG/JPEG/WEBP images without EXIF, ICC comments, or XMP chunks.

    Returns ``(clean_bytes, had_metadata, was_reencoded)``. Clean RGB/RGBA/L PNGs
    with zero metadata chunks pass through untouched to avoid redundant re-encoding.
    """
    fmt_map = {'.png': 'PNG', '.jpg': 'JPEG', '.jpeg': 'JPEG', '.webp': 'WEBP'}
    fmt = fmt_map.get(ext.lower())
    if not fmt:
        return raw, False, False
    with Image.open(io.BytesIO(raw)) as im:
        exif = im.info.get('exif') or im.info.get('XML:com.adobe.xmp') or im.info.get('comment')
        had_meta = bool(exif) or any(k.lower() in ('author', 'title', 'source', 'software') for k in im.info)
        if fmt == 'PNG' and not had_meta and im.mode in ('RGB', 'RGBA', 'L'):
            if set(im.info.keys()) <= _SAFE_PNG_INFO_KEYS:
                return raw, False, False
        transposed = ImageOps.exif_transpose(im)
        mode = 'RGB' if fmt == 'JPEG' and transposed.mode not in ('RGB', 'L') else transposed.mode
        clean = transposed.convert(mode)
        clean.info.clear()
        buf = io.BytesIO()
        save_kwargs = {'optimize': True}
        if fmt == 'JPEG':
            save_kwargs['quality'] = 92
        clean.save(buf, format=fmt, **save_kwargs)
        return buf.getvalue(), had_meta, True


def _clear_xml_tags(xml_bytes: bytes, tag_names: tuple[str, ...]) -> tuple[bytes, int]:
    root = etree.fromstring(xml_bytes, etree.XMLParser(resolve_entities=False, no_network=True))
    cleared = 0
    for el in root.iter():
        local = el.tag.rsplit('}', 1)[-1]
        if local in tag_names and (el.text or '').strip():
            el.text = ''
            cleared += 1
    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True), cleared


def _scrub_paths_in_xml(xml_bytes: bytes) -> tuple[bytes, int]:
    text = xml_bytes.decode('utf-8', errors='ignore')
    matches = LOCAL_PATH_RE.findall(text)
    if not matches:
        return xml_bytes, 0
    # Only scrub paths inside safe metadata/text values, never inside OOXML namespace URIs.
    root = etree.fromstring(xml_bytes, etree.XMLParser(resolve_entities=False, no_network=True))
    count = 0
    for el in root.iter():
        if el.text and LOCAL_PATH_RE.search(el.text):
            new_text, n = LOCAL_PATH_RE.subn('[REDACTED_PATH]', el.text)
            el.text = new_text
            count += n
        for k, v in list(el.attrib.items()):
            if v and LOCAL_PATH_RE.search(v):
                new_v, n = LOCAL_PATH_RE.subn('[REDACTED_PATH]', v)
                el.set(k, new_v)
                count += n
    if not count:
        return xml_bytes, 0
    return etree.tostring(root, xml_declaration=True, encoding='UTF-8', standalone=True), count


def sanitize_docx(src: Path, dst: Path, *, overwrite: bool = False) -> dict:
    src = Path(src).resolve()
    dst = Path(dst).resolve()
    if not src.is_file():
        raise FileNotFoundError(f'找不到输入文件: {src}')
    if src == dst:
        raise ValueError('为保护原稿，输出路径不能与输入路径相同')
    if dst.exists() and not overwrite:
        raise FileExistsError(f'输出文件已存在: {dst}（如需覆盖请传入 --overwrite）')

    stats = {
        'input': str(src),
        'output': str(dst),
        'core_fields_cleared': 0,
        'app_fields_cleared': 0,
        'images_reencoded': 0,
        'images_had_metadata': 0,
        'paths_scrubbed': 0,
    }

    dst.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(src, 'r') as zin, zipfile.ZipFile(dst, 'w', compression=zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            name = info.filename
            if name == 'docProps/core.xml':
                data, n = _clear_xml_tags(data, CORE_CLEAR_TAGS)
                stats['core_fields_cleared'] += n
            elif name == 'docProps/app.xml':
                data, n = _clear_xml_tags(data, APP_CLEAR_TAGS)
                stats['app_fields_cleared'] += n
            elif name.startswith('word/media/'):
                ext = Path(name).suffix.lower()
                if ext in ('.png', '.jpg', '.jpeg', '.webp'):
                    data, had_meta, reencoded = _strip_image_metadata(data, ext)
                    if reencoded:
                        stats['images_reencoded'] += 1
                    if had_meta:
                        stats['images_had_metadata'] += 1
            elif name.endswith(('.xml', '.rels')):
                data, n = _scrub_paths_in_xml(data)
                stats['paths_scrubbed'] += n
            zout.writestr(info, data)
    return stats


def sanitize_docx_inplace(path: Path) -> dict:
    """Losslessly sanitize a generated ``.docx`` file in-place via an atomic temp file swap."""
    path = Path(path).resolve()
    tmp = path.with_suffix(f'.san_{path.stem}.tmp.docx')
    try:
        stats = sanitize_docx(path, tmp, overwrite=True)
        tmp.replace(path)
        stats['output'] = str(path)
        return stats
    finally:
        if tmp.exists():
            tmp.unlink(missing_ok=True)


def main() -> int:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, 'reconfigure'):
            try:
                stream.reconfigure(encoding='utf-8', errors='replace')
            except Exception:
                pass
    ap = argparse.ArgumentParser(description='Strip privacy metadata, EXIF tags, and local user paths from a DOCX copy.')
    ap.add_argument('docx', type=Path, help='Input .docx file (read-only)')
    ap.add_argument('--output', type=Path, required=True, help='Sanitized output .docx path')
    ap.add_argument('--overwrite', action='store_true', help='Allow overwriting --output if it exists')
    args = ap.parse_args()
    try:
        res = sanitize_docx(args.docx, args.output, overwrite=args.overwrite)
    except Exception as exc:
        print(json.dumps({'ok': False, 'error': str(exc)}, ensure_ascii=False))
        return 1
    print(json.dumps({'ok': True, **res}, ensure_ascii=False, indent=2))
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
