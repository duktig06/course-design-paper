"""Inspect a Word template/draft, validate OOXML integrity, and apply scoped edits,
native Track Changes (<w:ins>/<w:del>), review comments, or submission cleanup to a copy."""
from collections import Counter
from copy import deepcopy
from datetime import datetime, timezone
from io import BytesIO
from pathlib import Path
import argparse
import hashlib
import posixpath
import json
import re
import zipfile

from docx import Document
from docx.oxml.ns import qn
from lxml import etree as ET

from teacher import STYLES, format_or_check, resolve, style

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
W14_NS = 'http://schemas.microsoft.com/office/word/2010/wordml'
W15_NS = 'http://schemas.microsoft.com/office/word/2012/wordml'
REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types'
DC_NS = 'http://purl.org/dc/elements/1.1/'
CP_NS = 'http://schemas.openxmlformats.org/package/2006/metadata/core-properties'
XML_NS = 'http://www.w3.org/XML/1998/namespace'

W = '{' + W_NS + '}'
W14 = '{' + W14_NS + '}'
W15 = '{' + W15_NS + '}'
COMMENTS_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments'
COMMENTS_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml'
COMMENT_PARTS = (
    'word/comments.xml',
    'word/commentsExtended.xml',
    'word/commentsIds.xml',
    'word/commentsExtensible.xml',
)
UNSAFE_RUN_CHILD_TAGS = {
    W + k for k in (
        'fldChar', 'instrText', 'tab', 'br', 'drawing', 'footnoteReference',
        'endnoteReference', 'object', 'pict', 'cr',
    )
}
UNSAFE_CONTAINER_TAGS = {
    W + k for k in (
        'fldSimple', 'ins', 'del', 'moveFrom', 'moveTo', 'hyperlink', 'sdt',
    )
}
SAFE_SPLIT_SKIP_TAGS = {
    W + k for k in (
        'pPr', 'bookmarkStart', 'bookmarkEnd', 'commentRangeStart', 'commentRangeEnd', 'proofErr', 'permStart', 'permEnd',
    )
}
REV_TAGS = ('ins', 'del', 'moveFrom', 'moveTo', 'rPrChange', 'pPrChange', 'sectPrChange', 'tblPrChange', 'tcPrChange', 'trPrChange')
DEFAULT_STYLE_ROLE_MAP = {
    'ReportBody': 'body',
    'Normal': 'body',
    '正文': 'body',
    'Heading 1': 'h1',
    '标题 1': 'h1',
    'Heading 2': 'h2',
    '标题 2': 'h2',
    'Heading 3': 'h3',
    '标题 3': 'h3',
    'Title': 'title',
    '标题': 'title',
}
MAX_ARCHIVE_BYTES = 250_000_000


def _safe_text_segments(p):
    """Split a paragraph into contiguous safe plain-text run segments outside fields, hyperlinks, footnotes, and revisions.
    Each segment is a list of (start, end, t_node, r_node) tuples with offsets local to that segment's concatenated text."""
    segments = []
    cur_nodes = []
    field_depth = 0

    def flush():
        nonlocal cur_nodes
        if cur_nodes:
            spans = []
            pos = 0
            for t_node, r_node in cur_nodes:
                end = pos + len(t_node.text or '')
                spans.append((pos, end, t_node, r_node))
                pos = end
            text_val = ''.join(n.text or '' for n, _ in cur_nodes)
            segments.append((text_val, spans))
            cur_nodes = []

    for child in p:
        if child.tag in SAFE_SPLIT_SKIP_TAGS:
            continue
        if child.tag in UNSAFE_CONTAINER_TAGS:
            flush()
            continue
        if child.tag == W + 'r':
            for fc in child.findall(W + 'fldChar'):
                ftype = fc.get(W + 'fldCharType')
                if ftype == 'begin':
                    field_depth += 1
                    flush()
                elif ftype == 'end':
                    field_depth = max(0, field_depth - 1)
                    flush()
            if field_depth > 0:
                flush()
                continue
            if any(sub.tag in UNSAFE_RUN_CHILD_TAGS for sub in child):
                flush()
                continue
            t_children = child.findall(W + 't')
            if len(t_children) == 1 and all(sub.tag in (W + 'rPr', W + 't') for sub in child):
                cur_nodes.append((t_children[0], child))
            elif not t_children and all(sub.tag in (W + 'rPr', W + 'commentReference') for sub in child):
                # Comment reference run does not break surrounding visible text
                continue
            else:
                flush()
        else:
            flush()
    flush()
    return segments


def _paragraph_raw_text(p):
    return ''.join(n.text or '' for n in p.iter(W + 't') if next(n.iterancestors(W + 'p'), None) is p)


def parse(raw):
    return ET.fromstring(raw, ET.XMLParser(resolve_entities=False, no_network=True))


def serialize(root):
    return ET.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)


def load(p):
    return json.loads(p.read_text('utf-8-sig'))


def props(el):
    return {ET.QName(e).localname: {ET.QName(k).localname: v for k, v in e.attrib.items()} for e in el} if el is not None else {}


def _next_id(root):
    used = []
    for attr in root.xpath('//@w:id', namespaces={'w': W_NS}):
        if str(attr).isdigit():
            used.append(int(attr))
    return (max(used) + 1) if used else 1


def _resolve_target(rels_path, target):
    if target.startswith('/'):
        return target.lstrip('/')
    base = rels_path.replace('_rels/', '')
    base_dir = posixpath.dirname(base)
    return posixpath.normpath(posixpath.join(base_dir, target))


def validate_ooxml(src_or_bytes):
    """Lightweight structural OOXML validation (XML well-formedness, rels targets, bookmarks, comments, redlines)."""
    issues = []
    stream = BytesIO(src_or_bytes) if isinstance(src_or_bytes, (bytes, bytearray)) else src_or_bytes
    with zipfile.ZipFile(stream) as z:
        if sum(i.file_size for i in z.infolist()) > MAX_ARCHIVE_BYTES:
            return ['文件解压体积超过安全上限，请分段手工核查']
        names = set(z.namelist())
        if '[Content_Types].xml' not in names:
            issues.append('缺少 [Content_Types].xml')
        if 'word/document.xml' not in names:
            issues.append('缺少 word/document.xml')
        comment_ids = set()
        if 'word/comments.xml' in names:
            try:
                croot = parse(z.read('word/comments.xml'))
                comment_ids = {c.get(W + 'id') for c in croot.iter(W + 'comment') if c.get(W + 'id') is not None}
            except Exception as exc:
                issues.append(f'word/comments.xml XML 损坏: {exc}')
        for name in sorted(names):
            if not name.endswith(('.xml', '.rels')):
                continue
            try:
                root = parse(z.read(name))
            except Exception as exc:
                issues.append(f'{name} XML 解析失败: {exc}')
                continue
            if name.endswith('.rels'):
                for rel in root:
                    if rel.get('TargetMode') == 'External':
                        continue
                    target = rel.get('Target', '')
                    if not target or target.startswith(('#', 'http://', 'https://', 'mailto:')):
                        continue
                    resolved = _resolve_target(name, target)
                    if resolved not in names:
                        issues.append(f'{name} 存在失效内部引用: {target} -> {resolved}')
                continue
            if name == 'word/document.xml':
                b_starts = [e.get(W + 'id') for e in root.iter(W + 'bookmarkStart')]
                b_ends = [e.get(W + 'id') for e in root.iter(W + 'bookmarkEnd')]
                if sorted(b_starts) != sorted(b_ends):
                    issues.append('word/document.xml 书签起止 ID 不配对')
            if re.fullmatch(r'word/(document|header\d*|footer\d*)\.xml', name):
                for tag_name in ('commentRangeStart', 'commentRangeEnd', 'commentReference'):
                    for el in root.iter(W + tag_name):
                        cid = el.get(W + 'id')
                        if cid not in comment_ids:
                            issues.append(f'{name} 引用了不存在的批注 ID {cid}')
                for el in root.iter(W + 'del'):
                    if any(True for _ in el.iter(W + 't')):
                        issues.append(f'{name} 中 <w:del> 误用了 <w:t>（应为 <w:delText>）')
                for tag_name in ('ins', 'del'):
                    for el in root.iter(W + tag_name):
                        if not el.get(W + 'id') or not el.get(W + 'author'):
                            issues.append(f'{name} 修订节点 <w:{tag_name}> 缺少 id 或 author')
    try:
        if isinstance(src_or_bytes, (bytes, bytearray)):
            Document(BytesIO(src_or_bytes))
        else:
            Document(src_or_bytes)
    except Exception as exc:
        issues.append(f'python-docx 无法打开文档: {exc}')
    return sorted(set(issues))


def _extract_comment_quotes(root):
    """Map comment ID -> exact highlighted anchor text between commentRangeStart and commentRangeEnd."""
    active = []
    quotes = {}
    for el in root.iter():
        if el.tag == W + 'commentRangeStart':
            cid = el.get(W + 'id')
            if cid is not None:
                active.append(cid)
                quotes.setdefault(cid, [])
        elif el.tag == W + 'commentRangeEnd':
            cid = el.get(W + 'id')
            if cid in active:
                active.remove(cid)
        elif active and el.tag == W + 't' and el.text:
            for cid in active:
                quotes[cid].append(el.text)
    return {cid: ''.join(chunks)[:200] for cid, chunks in quotes.items()}


def scan(src, summary=False):
    with zipfile.ZipFile(src) as zcheck:
        if sum(i.file_size for i in zcheck.infolist()) > MAX_ARCHIVE_BYTES:
            raise ValueError('文件过大，请分段手工核查')
    raw = src.read_bytes()
    doc = Document(BytesIO(raw))
    secs = []
    for s in doc.sections:
        secs.append(dict(
            cm=[round(x.cm, 3) if x is not None else None for x in (
                s.page_width, s.page_height, s.top_margin, s.bottom_margin, s.left_margin, s.right_margin
            )],
            number=props(s._sectPr).get('pgNumType'),
            header_linked=s.header.is_linked_to_previous,
            footer_linked=s.footer.is_linked_to_previous,
        ))
    lines = []
    anchors = {}
    quotes = {}
    comments = []
    parts = {}
    ext_map = {}
    for i, p in enumerate([] if summary else doc.paragraphs, 1):
        lines.append(dict(
            index=i,
            text=p.text[:100],
            style=p.style.name,
            paragraph=props(p._p.pPr),
            first_run=next((props(r._r.rPr) for r in p.runs if r.text), {}),
        ))
    with zipfile.ZipFile(BytesIO(raw)) as z:
        if 'word/commentsExtended.xml' in z.namelist():
            ext_root = parse(z.read('word/commentsExtended.xml'))
            for ex in ext_root.iter(W15 + 'commentEx'):
                pid = ex.get(W15 + 'paraId')
                if pid:
                    ext_map[pid] = dict(
                        parent_para=ex.get(W15 + 'paraIdParent'),
                        done=ex.get(W15 + 'done') == '1',
                    )
        for name in z.namelist():
            if not re.fullmatch(r'word/(document|header[0-9]*|footer[0-9]*|comments)\.xml', name):
                continue
            root = parse(z.read(name))
            rev_counts = {k: len(list(root.iter(W + k))) for k in REV_TAGS}
            rev_authors = sorted({
                e.get(W + 'author')
                for k in REV_TAGS
                for e in root.iter(W + k)
                if e.get(W + 'author')
            })
            parts[name] = dict(
                tables=len(list(root.iter(W + 'tbl'))),
                fields=[n.text for n in root.iter(W + 'instrText')],
                drawings=len(list(root.iter(W + 'drawing'))),
                textboxes=len(list(root.iter(W + 'txbxContent'))),
                revisions=sum(rev_counts.values()),
                revision_authors=rev_authors,
            )
            if name != 'word/comments.xml':
                quotes.update(_extract_comment_quotes(root))
                for j, p in enumerate(root.iter(W + 'p'), 1):
                    for c in p.iter(W + 'commentRangeStart', W + 'commentReference'):
                        anchors.setdefault(
                            c.get(W + 'id'),
                            dict(part=name, xml_paragraph=j, context=''.join(p.itertext())[:160]),
                        )
            for c in root.iter(W + 'comment'):
                para_ids = [p.get(W14 + 'paraId') for p in c.iter(W + 'p') if p.get(W14 + 'paraId')]
                comments.append(dict(
                    id=c.get(W + 'id'),
                    author=c.get(W + 'author', ''),
                    date=c.get(W + 'date', ''),
                    text=''.join(n.text or '' for n in c.iter(W + 't')),
                    para_ids=para_ids,
                    status='pending',
                ))
    para_to_cid = {pid: c['id'] for c in comments for pid in c['para_ids']}
    for c in comments:
        anchor = anchors.get(c['id'])
        if anchor is not None and c['id'] in quotes:
            anchor = dict(anchor, quote=quotes[c['id']])
        c['anchor'] = anchor
        resolved = False
        parent_id = None
        for pid in c.pop('para_ids'):
            info = ext_map.get(pid)
            if info:
                if info['done']:
                    resolved = True
                if info['parent_para'] and info['parent_para'] in para_to_cid:
                    parent_id = para_to_cid[info['parent_para']]
        if resolved:
            c['status'] = 'resolved'
        if parent_id is not None:
            c['parent_id'] = parent_id
    ooxml_issues = validate_ooxml(raw)
    result = dict(
        sha256=hashlib.sha256(raw).hexdigest(),
        sections=secs,
        parts=parts,
        comments=comments,
        ooxml_issues=ooxml_issues,
    )
    if summary:
        result['styles'] = dict(Counter(p.style.name for p in doc.paragraphs))
        for part in parts.values():
            part['fields'] = len(part['fields'])
    else:
        result['paragraphs'] = lines
    return result


def _make_run(rpr, text_val, deleted=False):
    r = ET.Element(W + 'r')
    if rpr is not None:
        r.append(deepcopy(rpr))
    t = ET.SubElement(r, W + ('delText' if deleted else 't'))
    t.set('{' + XML_NS + '}space', 'preserve')
    t.text = text_val
    return r


def _apply_track_match(p, spans, m, replacement, author, stamp, next_id_fn):
    """Replace match m inside paragraph p using native <w:del> and <w:ins>, preserving rPr and sibling anchors."""
    affected = [(a, b, n) for a, b, n in spans if not (b <= m.start() or a >= m.end() or b == a)]
    if not affected:
        return
    # Verify all affected <w:t> nodes are direct children of <w:r> directly under <w:p>
    runs = []
    for a, b, n in affected:
        r = n.getparent()
        if r is None or r.tag != W + 'r' or r.getparent() is not p:
            raise ValueError('修订目标位于嵌套容器内，请改用 Word 局部编辑')
        runs.append((a, b, n, r))
    first_a, first_b, first_n, first_r = runs[0]
    last_a, last_b, last_n, last_r = runs[-1]
    prefix = (first_n.text or '')[:max(0, m.start() - first_a)]
    suffix = (last_n.text or '')[max(0, m.end() - last_a):]
    template_rpr = first_r.find(W + 'rPr')
    last_rpr = last_r.find(W + 'rPr')

    insert_pos = list(p).index(first_r)
    seen_runs = []
    for _, _, _, r in runs:
        if r not in seen_runs:
            seen_runs.append(r)

    new_nodes = []
    if prefix:
        new_nodes.append(_make_run(template_rpr, prefix, deleted=False))

    del_el = ET.Element(W + 'del')
    del_el.set(W + 'id', str(next_id_fn()))
    del_el.set(W + 'author', author)
    del_el.set(W + 'date', stamp)
    del_el.append(_make_run(template_rpr, m.group(0), deleted=True))
    new_nodes.append(del_el)

    if replacement:
        ins_el = ET.Element(W + 'ins')
        ins_el.set(W + 'id', str(next_id_fn()))
        ins_el.set(W + 'author', author)
        ins_el.set(W + 'date', stamp)
        ins_el.append(_make_run(template_rpr, replacement, deleted=False))
        new_nodes.append(ins_el)

    if suffix:
        new_nodes.append(_make_run(last_rpr, suffix, deleted=False))

    for offset, node in enumerate(new_nodes):
        p.insert(insert_pos + offset, node)
    for r in seen_runs:
        if r.getparent() is p:
            p.remove(r)


def _apply_comment_match(p, spans, m, cid, has_comment_style=False):
    """Wrap match m with commentRangeStart, commentRangeEnd and commentReference."""
    affected = [(a, b, n) for a, b, n in spans if not (b <= m.start() or a >= m.end() or b == a)]
    if not affected:
        return
    runs = []
    for a, b, n in affected:
        r = n.getparent()
        if r is None or r.tag != W + 'r' or r.getparent() is not p:
            raise ValueError('批注锚点位于嵌套容器内，请改用 Word 添加')
        runs.append((a, b, n, r))
    first_a, _, first_n, first_r = runs[0]
    last_a, _, last_n, last_r = runs[-1]
    prefix = (first_n.text or '')[:max(0, m.start() - first_a)]
    suffix = (last_n.text or '')[max(0, m.end() - last_a):]
    template_rpr = first_r.find(W + 'rPr')
    last_rpr = last_r.find(W + 'rPr')
    insert_pos = list(p).index(first_r)
    seen_runs = []
    for _, _, _, r in runs:
        if r not in seen_runs:
            seen_runs.append(r)

    new_nodes = []
    if prefix:
        new_nodes.append(_make_run(template_rpr, prefix))
    c_start = ET.Element(W + 'commentRangeStart')
    c_start.set(W + 'id', str(cid))
    new_nodes.append(c_start)
    new_nodes.append(_make_run(template_rpr, m.group(0)))
    c_end = ET.Element(W + 'commentRangeEnd')
    c_end.set(W + 'id', str(cid))
    new_nodes.append(c_end)
    ref_r = ET.Element(W + 'r')
    if has_comment_style:
        ref_rpr = ET.SubElement(ref_r, W + 'rPr')
        ref_style = ET.SubElement(ref_rpr, W + 'rStyle')
        ref_style.set(W + 'val', 'CommentReference')
    c_ref = ET.SubElement(ref_r, W + 'commentReference')
    c_ref.set(W + 'id', str(cid))
    new_nodes.append(ref_r)
    if suffix:
        new_nodes.append(_make_run(last_rpr, suffix))

    for offset, node in enumerate(new_nodes):
        p.insert(insert_pos + offset, node)
    for r in seen_runs:
        if r.getparent() is p:
            p.remove(r)


def _ensure_comments_infrastructure(z, chunks):
    """Load or initialize word/comments.xml, its relationship in document.xml.rels, and [Content_Types].xml override."""
    if 'word/comments.xml' in chunks:
        croot = parse(chunks['word/comments.xml'])
    elif 'word/comments.xml' in z.namelist():
        croot = parse(z.read('word/comments.xml'))
    else:
        croot = ET.Element(W + 'comments', nsmap={'w': W_NS})

    # Ensure Content Types
    ct_name = '[Content_Types].xml'
    ct_root = parse(chunks.get(ct_name, z.read(ct_name)))
    if not any(e.get('PartName') == '/word/comments.xml' for e in ct_root.iter('{' + CT_NS + '}Override')):
        ov = ET.SubElement(ct_root, '{' + CT_NS + '}Override')
        ov.set('PartName', '/word/comments.xml')
        ov.set('ContentType', COMMENTS_CT)
        chunks[ct_name] = serialize(ct_root)

    # Ensure document.xml.rels
    rels_name = 'word/_rels/document.xml.rels'
    rels_root = parse(chunks.get(rels_name, z.read(rels_name)))
    if not any(e.get('Type') == COMMENTS_REL_TYPE for e in rels_root.iter('{' + REL_NS + '}Relationship')):
        existing_ids = {e.get('Id', '') for e in rels_root}
        n = 1
        while f'rId{n}' in existing_ids:
            n += 1
        rel = ET.SubElement(rels_root, '{' + REL_NS + '}Relationship')
        rel.set('Id', f'rId{n}')
        rel.set('Type', COMMENTS_REL_TYPE)
        rel.set('Target', 'comments.xml')
        chunks[rels_name] = serialize(rels_root)
    return croot


def _clean_package(z, chunks, opts):
    """Apply explicit cleanup options: metadata scrubbing, comment removal, or revision acceptance."""
    drop = set()
    if opts.get('metadata'):
        if 'docProps/core.xml' in z.namelist():
            root = parse(chunks.get('docProps/core.xml', z.read('docProps/core.xml')))
            for tag_name in (
                '{' + DC_NS + '}creator',
                '{' + CP_NS + '}lastModifiedBy',
                '{' + DC_NS + '}description',
                '{' + CP_NS + '}keywords',
            ):
                for el in root.findall(tag_name):
                    el.text = ''
            chunks['docProps/core.xml'] = serialize(root)
        if 'docProps/app.xml' in z.namelist():
            root = parse(chunks.get('docProps/app.xml', z.read('docProps/app.xml')))
            for el in list(root):
                if ET.QName(el).localname in ('Company', 'Manager'):
                    el.text = ''
            chunks['docProps/app.xml'] = serialize(root)
        # Scrub EXIF/metadata from embedded raster images when Pillow is available
        try:
            from PIL import Image, ImageOps
            for img_name in z.namelist():
                if img_name.startswith('word/media/') and img_name.lower().endswith(('.jpg', '.jpeg', '.png')):
                    raw_img = chunks.get(img_name, z.read(img_name))
                    with Image.open(BytesIO(raw_img)) as im:
                        fmt_name = 'PNG' if img_name.lower().endswith('.png') else 'JPEG'
                        im = ImageOps.exif_transpose(im)
                        clean_im = im.convert('RGBA' if fmt_name == 'PNG' else 'RGB')
                        clean_im.info.clear()
                        ibuf = BytesIO()
                        clean_im.save(ibuf, fmt_name)
                        chunks[img_name] = ibuf.getvalue()
        except Exception:
            pass

    if opts.get('accept_revisions') and 'word/settings.xml' in z.namelist():
        sroot = parse(chunks.get('word/settings.xml', z.read('word/settings.xml')))
        sdirty = False
        for tr in list(sroot.iter(W + 'trackRevisions')):
            parent = tr.getparent()
            if parent is not None:
                parent.remove(tr)
                sdirty = True
        if sdirty:
            chunks['word/settings.xml'] = serialize(sroot)

    if opts.get('comments'):
        for part in COMMENT_PARTS:
            if part in z.namelist():
                drop.add(part)
                chunks.pop(part, None)
        for rel_part in z.namelist():
            if re.fullmatch(r'word/_rels/comments[^/]*\.rels', rel_part):
                drop.add(rel_part)
                chunks.pop(rel_part, None)
        ct_name = '[Content_Types].xml'
        if ct_name in z.namelist():
            ct_root = parse(chunks.get(ct_name, z.read(ct_name)))
            for ov in list(ct_root.iter('{' + CT_NS + '}Override')):
                if ov.get('PartName', '').lstrip('/') in COMMENT_PARTS:
                    ct_root.remove(ov)
            chunks[ct_name] = serialize(ct_root)
        rels_name = 'word/_rels/document.xml.rels'
        if rels_name in z.namelist():
            rels_root = parse(chunks.get(rels_name, z.read(rels_name)))
            for rel in list(rels_root):
                target = _resolve_target(rels_name, rel.get('Target', ''))
                if target in COMMENT_PARTS or 'comments' in rel.get('Type', '').lower():
                    rels_root.remove(rel)
            chunks[rels_name] = serialize(rels_root)

    for name in z.namelist():
        if name in drop or not re.fullmatch(r'word/(document|header\d*|footer\d*|footnotes|endnotes)\.xml', name):
            continue
        if not (opts.get('comments') or opts.get('accept_revisions')):
            continue
        root = parse(chunks.get(name, z.read(name)))
        dirty = False
        if opts.get('comments'):
            touched_runs = []
            for tag_name in ('commentRangeStart', 'commentRangeEnd', 'commentReference'):
                for el in list(root.iter(W + tag_name)):
                    parent = el.getparent()
                    if parent is not None:
                        if tag_name == 'commentReference' and parent.tag == W + 'r':
                            touched_runs.append(parent)
                        parent.remove(el)
                        dirty = True
            # Remove only runs emptied by commentReference removal
            for r in touched_runs:
                children = [c for c in r if c.tag != W + 'rPr']
                if not children and r.getparent() is not None:
                    r.getparent().remove(r)
                    dirty = True
        if opts.get('accept_revisions'):
            for tag_name in ('del', 'moveFrom', 'rPrChange', 'pPrChange', 'sectPrChange', 'tblPrChange', 'tcPrChange', 'trPrChange'):
                for el in list(root.iter(W + tag_name)):
                    parent = el.getparent()
                    if parent is not None:
                        parent.remove(el)
                        dirty = True
            for tag_name in ('ins', 'moveTo'):
                for el in list(root.iter(W + tag_name)):
                    parent = el.getparent()
                    if parent is not None:
                        idx = list(parent).index(el)
                        for off, child in enumerate(list(el)):
                            parent.insert(idx + off, child)
                        parent.remove(el)
                        dirty = True
        if dirty:
            chunks[name] = serialize(root)
    return drop


def change(src, plan, out=None):
    raw = src.read_bytes()
    if plan['sha256'] != hashlib.sha256(raw).hexdigest():
        raise ValueError('文件已改变，先重新分析')
    doc = Document(BytesIO(raw))
    diff = []
    if 'draft' in plan:
        raise ValueError('请嵌入本次 teacher 配置，不读取外部路径')
    rules = resolve(plan['config']) if plan.get('config') else {}
    formatted_skipped = []
    format_dirty = False
    complex_xpath = (
        './/w:fldChar|.//w:hyperlink|.//w:ins|.//w:del|.//w:drawing|.//w:sectPr|'
        './/w:sdt|.//w:fldSimple|.//w:footnoteReference|.//w:instrText'
    )
    for row in plan.get('format', []):
        i = row['index']
        role = row['role']
        if role not in STYLES or not 1 <= i <= len(doc.paragraphs):
            raise ValueError('格式目标无效')
        p = doc.paragraphs[i - 1]
        want = style(rules, role)
        errors = []
        if p._p.xpath(complex_xpath):
            raise ValueError('复杂段落需单独处理')
        format_or_check(p, want, errors, str(i))
        if errors:
            diff.append(dict(
                index=i,
                role=role,
                issues=errors,
                expected=want,
                actual=props(p._p.pPr),
                first_run=next((props(r._r.rPr) for r in p.runs if r.text), {}),
            ))
            if out:
                format_or_check(p, want)
                format_dirty = True

    format_all = plan.get('format_all')
    if format_all:
        if not isinstance(format_all, dict):
            raise ValueError('format_all 须为对象，支持 style_map / roles / skip_complex')
        style_map = dict(DEFAULT_STYLE_ROLE_MAP)
        if 'style_map' in format_all:
            if not isinstance(format_all['style_map'], dict):
                raise ValueError('format_all.style_map 须为映射表')
            style_map = dict(format_all['style_map'])
        roles_filter = set(format_all['roles']) if format_all.get('roles') else None
        skip_complex = bool(format_all.get('skip_complex', True))
        if any(r not in STYLES for r in style_map.values()):
            raise ValueError('format_all 包含未支持的样式角色')
        for i, p in enumerate(doc.paragraphs, 1):
            if not p.text.strip():
                continue
            sname = p.style.name if p.style else ''
            role = style_map.get(sname)
            if not role or (roles_filter and role not in roles_filter):
                continue
            if p._p.xpath(complex_xpath):
                if skip_complex:
                    formatted_skipped.append(dict(index=i, style=sname, role=role, reason='含域/链接/修订/图片，已跳过'))
                    continue
                raise ValueError(f'第{i}段为复杂段落，需单独处理或启用 skip_complex')
            want = style(rules, role)
            errors = []
            format_or_check(p, want, errors, str(i))
            if errors:
                diff.append(dict(
                    index=i,
                    role=role,
                    issues=errors,
                    expected=want,
                    actual=props(p._p.pPr),
                    first_run=next((props(r._r.rPr) for r in p.runs if r.text), {}),
                ))
                if out:
                    format_or_check(p, want)
                    format_dirty = True
    buf = BytesIO()
    if out and format_dirty:
        doc.save(buf)
    else:
        buf.write(raw)

    chunks = {}
    mode = plan.get('mode', 'replace')
    if mode not in ('replace', 'track'):
        raise ValueError('mode 仅支持 replace 或 track')
    author = str(plan.get('author') or '修订助手').strip()
    stamp = str(plan.get('date') or datetime.now(timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ'))

    replacements = dict(plan.get('replace', {}))
    track_replacements = dict(plan.get('track_replace', {}))
    if mode == 'track' and replacements:
        for k, v in replacements.items():
            if k in track_replacements:
                raise ValueError('replace 与 track_replace 包含重复定位词: ' + k)
            track_replacements[k] = v
        replacements = {}

    for group_name, mapping in (('replace', replacements), ('track_replace', track_replacements)):
        if any(not isinstance(k, str) or not k.strip() or not isinstance(v, str) or re.search(r'[\r\n\t]', v) for k, v in mapping.items()):
            raise ValueError(f'{group_name} 仅支持单行非空定位词')

    comment_specs = plan.get('comments', [])
    seen_comment_targets = set()
    for spec in comment_specs:
        if not isinstance(spec, dict) or not str(spec.get('target', '')).strip() or not str(spec.get('text', '')).strip():
            raise ValueError('批注项需提供非空 target 和 text')
        if spec['target'] in seen_comment_targets:
            raise ValueError('批注定位词重复，请合并批注意见或扩展定位上下文: ' + spec['target'])
        seen_comment_targets.add(spec['target'])

    counts = {k: 0 for k in replacements}
    track_counts = {k: 0 for k in track_replacements}
    comment_counts = {s['target']: 0 for s in comment_specs}
    change_log = []

    def compile_pat(keys):
        return re.compile('|'.join(map(re.escape, sorted(keys, key=len, reverse=True)))) if keys else None

    pat_replace = compile_pat(replacements)
    pat_track = compile_pat(track_replacements)
    pat_comment = compile_pat(comment_counts.keys())

    drop = set()
    with zipfile.ZipFile(buf) as z:
        # 1) Programmatically inject review comments first so subsequent track/replace on the same paragraph works seamlessly
        if comment_specs:
            doc_name = 'word/document.xml'
            root = parse(chunks.get(doc_name, z.read(doc_name)))
            has_comment_style = False
            if 'word/styles.xml' in z.namelist():
                st_root = parse(z.read('word/styles.xml'))
                has_comment_style = any(s.get(W + 'styleId') == 'CommentReference' for s in st_root.iter(W + 'style'))
            croot = _ensure_comments_infrastructure(z, chunks)
            existing_cids = [int(c.get(W + 'id')) for c in croot.iter(W + 'comment') if str(c.get(W + 'id', '')).isdigit()]
            next_cid = (max(existing_cids) + 1) if existing_cids else 0
            spec_by_target = {s['target']: s for s in comment_specs}
            doc_dirty = False
            for p in root.iter(W + 'p'):
                raw_s = _paragraph_raw_text(p)
                if not pat_comment.search(raw_s):
                    continue
                segments = _safe_text_segments(p)
                seg_matches = [(seg_idx, seg_spans, list(pat_comment.finditer(seg_text))) for seg_idx, (seg_text, seg_spans) in enumerate(segments)]
                matched_keys = {m.group(0) for _, _, ms in seg_matches for m in ms}
                if not matched_keys:
                    raise ValueError('批注目标跨越或位于字段、链接、已有修订或复杂对象内，请用 Word 局部添加')
                for _, _, ms in reversed(seg_matches):
                    for m in reversed(ms):
                        key = m.group(0)
                        comment_counts[key] += 1
                        spec = spec_by_target[key]
                        cid = next_cid
                        next_cid += 1
                        # Re-scan safe segments to locate the exact current run nodes for this match
                        fresh_segs = _safe_text_segments(p)
                        applied = False
                        for f_text, f_spans in fresh_segs:
                            fm = next((x for x in pat_comment.finditer(f_text) if x.start() == m.start() and x.end() == m.end() and x.group(0) == key), None)
                            if fm is not None:
                                simple_spans = [(a, b, n) for a, b, n, _ in f_spans]
                                _apply_comment_match(p, simple_spans, fm, cid, has_comment_style=has_comment_style)
                                applied = True
                                break
                        if not applied:
                            raise ValueError('批注锚点定位失败，请扩大定位上下文: ' + key)
                        cel = ET.SubElement(croot, W + 'comment')
                        cel.set(W + 'id', str(cid))
                        c_author = str(spec.get('author') or author)
                        cel.set(W + 'author', c_author)
                        cel.set(W + 'initials', c_author[:1])
                        cel.set(W + 'date', str(spec.get('date') or stamp))
                        cp = ET.SubElement(cel, W + 'p')
                        cr = ET.SubElement(cp, W + 'r')
                        ct = ET.SubElement(cr, W + 't')
                        ct.set('{' + XML_NS + '}space', 'preserve')
                        ct.text = str(spec['text'])
                        doc_dirty = True
            if any(n != 1 for n in comment_counts.values()):
                raise ValueError('批注定位词必须唯一 ' + str(comment_counts))
            if doc_dirty:
                chunks[doc_name] = serialize(root)
                chunks['word/comments.xml'] = serialize(croot)

        # 2) Apply silent replacements & tracked changes across document/header/footer/footnotes/endnotes (table cells included via iter(W+'p'))
        for name in z.namelist():
            if not (pat_replace or pat_track) or not re.fullmatch(r'word/(document|header[0-9]*|footer[0-9]*|footnotes|endnotes)\.xml', name):
                continue
            root = parse(chunks.get(name, z.read(name)))
            dirty = False
            id_state = [_next_id(root)]

            def alloc_id():
                val = id_state[0]
                id_state[0] += 1
                return val

            for p in root.iter(W + 'p'):
                for op_mode, pat, mapping, counter in (
                    ('replace', pat_replace, replacements, counts),
                    ('track', pat_track, track_replacements, track_counts),
                ):
                    if not pat:
                        continue
                    raw_s = _paragraph_raw_text(p)
                    if not pat.search(raw_s):
                        continue
                    segments = _safe_text_segments(p)
                    seg_hits = [(seg_text, seg_spans, list(pat.finditer(seg_text))) for seg_text, seg_spans in segments]
                    if not any(ms for _, _, ms in seg_hits):
                        raise ValueError('目标跨越或位于字段、链接、已有修订或复杂对象内，请用 Word 局部编辑')
                    for seg_text, seg_spans, ms in reversed(seg_hits):
                        if not ms:
                            continue
                        simple_spans = [(a, b, n) for a, b, n, _ in seg_spans]
                        for m in reversed(ms):
                            key = m.group(0)
                            counter[key] += 1
                            dirty = True
                            change_log.append(dict(
                                part=name,
                                mode=op_mode,
                                original=key,
                                replacement=mapping[key],
                            ))
                            if op_mode == 'replace':
                                for a, b, n in simple_spans:
                                    if b <= m.start() or a >= m.end() or b == a:
                                        continue
                                    v = n.text or ''
                                    n.text = v[:max(0, m.start() - a)] + (mapping[key] if a <= m.start() else '') + v[max(0, m.end() - a):]
                                    n.set(qn('xml:space'), 'preserve')
                            else:
                                _apply_track_match(p, simple_spans, m, mapping[key], author, stamp, alloc_id)
                                # Refresh spans for remaining earlier matches within this same segment
                                fresh = _safe_text_segments(p)
                                if fresh:
                                    # Earlier matches in the same segment reside before the newly inserted <w:del>
                                    for f_text, f_spans in fresh:
                                        if f_text.startswith(seg_text[:m.start()]):
                                            simple_spans = [(a, b, n) for a, b, n, _ in f_spans]
                                            break
            if dirty:
                chunks[name] = serialize(root)

        if any(n != 1 for n in counts.values()):
            raise ValueError('定位词必须唯一 ' + str(counts))
        if any(n != 1 for n in track_counts.values()):
            raise ValueError('修订定位词必须唯一 ' + str(track_counts))

        # 3) Optional clean / sanitize pass
        clean_opts = plan.get('clean') or {}
        if clean_opts:
            if not isinstance(clean_opts, dict) or set(clean_opts) - {'metadata', 'comments', 'accept_revisions'}:
                raise ValueError('clean 仅支持 metadata、comments、accept_revisions')
            drop = _clean_package(z, chunks, clean_opts)

        if out:
            if out.suffix.lower() != '.docx':
                raise ValueError('需要 .docx 副本')
            final = BytesIO()
            with zipfile.ZipFile(final, 'w', compression=zipfile.ZIP_DEFLATED) as dest:
                written_names = set()
                for info in z.infolist():
                    if info.filename in drop:
                        continue
                    dest.writestr(info, chunks.get(info.filename, z.read(info)))
                    written_names.add(info.filename)
                for extra_name, extra_bytes in chunks.items():
                    if extra_name not in written_names and extra_name not in drop:
                        dest.writestr(extra_name, extra_bytes)
            payload = final.getvalue()
            issues = validate_ooxml(payload)
            if issues:
                raise ValueError('输出 OOXML 校验未通过，已中止写入: ' + '; '.join(issues))
            with out.open('xb') as fp:
                fp.write(payload)

    ordered_log = list(reversed(change_log))
    md_rows = []
    if ordered_log:
        md_rows = ['| 序号 | 部件 | 方式 | 原文 | 修改后 |', '|---:|---|---|---|---|']
        for idx_c, item in enumerate(ordered_log, 1):
            orig = item['original'].replace('|', '\\|')
            repl = item['replacement'].replace('|', '\\|')
            md_rows.append(f'| {idx_c} | {item["part"]} | {"修订痕迹" if item["mode"] == "track" else "直接替换"} | {orig} | {repl} |')

    return dict(
        diff=diff,
        formatted_count=len(diff),
        formatted_skipped=formatted_skipped,
        replacements=counts,
        track_replacements=track_counts,
        comments_added=comment_counts,
        change_log=ordered_log,
        change_log_markdown='\n'.join(md_rows),
        written=bool(out),
    )


R_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
WP_NS = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
A_NS = 'http://schemas.openxmlformats.org/drawingml/2006/main'
IMG_CT_MAP = {
    'png': 'image/png',
    'jpg': 'image/jpeg',
    'jpeg': 'image/jpeg',
    'gif': 'image/gif',
    'bmp': 'image/bmp',
    'tif': 'image/tiff',
    'tiff': 'image/tiff',
    'emf': 'image/x-emf',
    'wmf': 'image/x-wmf',
    'svg': 'image/svg+xml',
}
ALIGN_VAL_MAP = {
    'left': 'left', 'start': 'left',
    'center': 'center',
    'right': 'right', 'end': 'right',
    'both': 'justify', 'distribute': 'justify',
}


def _parse_style_chain(styles_root):
    """Build resolved pPr/rPr lookup tables from word/styles.xml including docDefaults and basedOn."""
    if styles_root is None:
        return {}, {}
    doc_rpr = styles_root.find(f'.//{W}docDefaults/{W}rPrDefault/{W}rPr')
    doc_ppr = styles_root.find(f'.//{W}docDefaults/{W}pPrDefault/{W}pPr')
    by_id = {}
    name_to_id = {}
    for st in styles_root.findall(W + 'style'):
        sid = st.get(W + 'styleId')
        if not sid:
            continue
        nm_el = st.find(W + 'name')
        nm = nm_el.get(W + 'val') if nm_el is not None else sid
        based_el = st.find(W + 'basedOn')
        based = based_el.get(W + 'val') if based_el is not None else None
        by_id[sid] = dict(name=nm, based=based, pPr=st.find(W + 'pPr'), rPr=st.find(W + 'rPr'))
        name_to_id[nm] = sid
        name_to_id[sid] = sid
    return dict(doc_rpr=doc_rpr, doc_ppr=doc_ppr, by_id=by_id), name_to_id


def _extract_ppr_rpr_dict(ppr_chain, rpr_chain):
    """Merge a chain of pPr / rPr XML nodes (from base to most specific) into a teacher style dict."""
    out = {}
    for ppr in ppr_chain:
        if ppr is None:
            continue
        jc = ppr.find(W + 'jc')
        if jc is not None and jc.get(W + 'val') in ALIGN_VAL_MAP:
            out['align'] = ALIGN_VAL_MAP[jc.get(W + 'val')]
        sp = ppr.find(W + 'spacing')
        if sp is not None:
            if sp.get(W + 'before') and str(sp.get(W + 'before')).isdigit():
                out['before'] = round(int(sp.get(W + 'before')) / 20.0, 2)
            if sp.get(W + 'after') and str(sp.get(W + 'after')).isdigit():
                out['after'] = round(int(sp.get(W + 'after')) / 20.0, 2)
            line_val = sp.get(W + 'line')
            line_rule = sp.get(W + 'lineRule', 'auto')
            if line_val and str(line_val).isdigit() and int(line_val) > 0:
                lv = int(line_val)
                if line_rule in ('exact', 'atLeast'):
                    out.pop('multiple', None)
                    out['exact'] = round(lv / 20.0, 2)
                else:
                    out.pop('exact', None)
                    out['multiple'] = round(lv / 240.0, 2)
        ind = ppr.find(W + 'ind')
        if ind is not None:
            if ind.get(W + 'firstLine') and str(ind.get(W + 'firstLine')).isdigit():
                out['indent'] = round(int(ind.get(W + 'firstLine')) / 20.0, 2)
            elif ind.get(W + 'firstLineChars') and str(ind.get(W + 'firstLineChars')).isdigit():
                chars = int(ind.get(W + 'firstLineChars')) / 100.0
                out['_indent_chars'] = chars
    for rpr in rpr_chain:
        if rpr is None:
            continue
        rf = rpr.find(W + 'rFonts')
        if rf is not None:
            ea = rf.get(W + 'eastAsia')
            asc = rf.get(W + 'ascii') or rf.get(W + 'hAnsi')
            if ea:
                out['cn'] = ea
            if asc:
                out['latin'] = asc
        sz = rpr.find(W + 'sz')
        if sz is not None and sz.get(W + 'val') and str(sz.get(W + 'val')).isdigit():
            val_pt = round(int(sz.get(W + 'val')) / 2.0, 2)
            if val_pt > 0:
                out['pt'] = val_pt
        b_el = rpr.find(W + 'b')
        if b_el is not None:
            out['bold'] = b_el.get(W + 'val') not in ('0', 'false', 'off')
    if '_indent_chars' in out:
        chars = out.pop('_indent_chars')
        if 'indent' not in out:
            out['indent'] = round(chars * out.get('pt', 12), 2)
    return out


def _resolve_named_style(style_info, name_to_id, candidates):
    by_id = style_info.get('by_id', {})
    sid = None
    for cand in candidates:
        if cand in name_to_id:
            sid = name_to_id[cand]
            break
    if not sid:
        return None
    chain = []
    seen = set()
    cur = sid
    while cur and cur in by_id and cur not in seen:
        seen.add(cur)
        chain.append(by_id[cur])
        cur = by_id[cur]['based']
    chain.reverse()
    pprs = [style_info.get('doc_ppr')] + [c['pPr'] for c in chain]
    rprs = [style_info.get('doc_rpr')] + [c['rPr'] for c in chain]
    return _extract_ppr_rpr_dict(pprs, rprs)


def _sample_para_style(p, style_info, name_to_id):
    """Resolve effective style of a concrete paragraph (style chain + direct pPr + dominant run rPr)."""
    sname = p.style.name if p.style else 'Normal'
    by_id = style_info.get('by_id', {})
    sid = name_to_id.get(sname) or name_to_id.get('Normal')
    chain = []
    seen = set()
    cur = sid
    while cur and cur in by_id and cur not in seen:
        seen.add(cur)
        chain.append(by_id[cur])
        cur = by_id[cur]['based']
    chain.reverse()
    pprs = [style_info.get('doc_ppr')] + [c['pPr'] for c in chain] + [p._p.pPr]
    first_rpr = next((r._r.rPr for r in p.runs if r.text and r.text.strip()), None)
    rprs = [style_info.get('doc_rpr')] + [c['rPr'] for c in chain] + [first_rpr]
    return _extract_ppr_rpr_dict(pprs, rprs)


def extract_rules(src):
    """Extract reusable teacher.rules formatting config, sections, headers, and front/back assets from any .docx template."""
    with zipfile.ZipFile(src) as zcheck:
        if sum(i.file_size for i in zcheck.infolist()) > MAX_ARCHIVE_BYTES:
            raise ValueError('文件过大，请分段手工核查')
    raw = src.read_bytes()
    doc = Document(BytesIO(raw))
    styles_root = None
    with zipfile.ZipFile(BytesIO(raw)) as z:
        if 'word/styles.xml' in z.namelist():
            styles_root = parse(z.read('word/styles.xml'))
    style_info, name_to_id = _parse_style_chain(styles_root)

    # 1) Inspect sections
    sections_summary = []
    for idx, s in enumerate(doc.sections):
        pg = s._sectPr.find(qn('w:pgNumType'))
        hdr_text = ''.join(p.text for p in s.header.paragraphs).strip()
        ftr_text = ''.join(p.text for p in s.footer.paragraphs).strip()
        ftr_instr = ' '.join(' '.join(p._p.xpath('.//w:instrText/text()')) for p in s.footer.paragraphs)
        hdr_style = None
        if hdr_text:
            hp = next((p for p in s.header.paragraphs if p.text.strip()), s.header.paragraphs[0])
            hs = _sample_para_style(hp, style_info, name_to_id)
            pbdr = hp._p.xpath('./w:pPr/w:pBdr/w:bottom')
            hdr_style = dict(
                text=hdr_text,
                cn=hs.get('cn', '宋体'),
                latin=hs.get('latin', 'Times New Roman'),
                pt=hs.get('pt', 9),
                bold=bool(hs.get('bold', False)),
                align=hs.get('align', 'center'),
                border_bottom=bool(pbdr and pbdr[0].get(W + 'val') not in ('none', 'nil')),
            )
        sections_summary.append(dict(
            index=idx,
            page_cm=[round(x.cm, 2) if x is not None else None for x in (s.page_width, s.page_height)],
            margins_cm=[round(x.cm, 2) if x is not None else None for x in (s.top_margin, s.bottom_margin, s.left_margin, s.right_margin)],
            pg_num_fmt=pg.get(qn('w:fmt')) if pg is not None else None,
            pg_num_start=pg.get(qn('w:start')) if pg is not None else None,
            header_linked=s.header.is_linked_to_previous,
            footer_linked=s.footer.is_linked_to_previous,
            header_text=hdr_text,
            header_style=hdr_style,
            footer_text=ftr_text,
            footer_fields=ftr_instr.strip(),
        ))

    # Identify likely body section (last decimal section, or last section with content)
    body_sec = next((s for s in reversed(sections_summary) if s['pg_num_fmt'] == 'decimal' or 'PAGE' in s['footer_fields']), sections_summary[-1] if sections_summary else None)

    # 2) Extract style roles from style definitions + concrete sample paragraphs
    has_report_body = any(p.style and p.style.name == 'ReportBody' and p.text.strip() for p in doc.paragraphs)
    ref_heading_idx = next((idx for idx, p in enumerate(doc.paragraphs) if re.sub(r'\s+', '', p.text) in ('参考文献', 'References', 'REFERENCES')), None)
    ref_paras = []
    if ref_heading_idx is not None:
        for p in doc.paragraphs[ref_heading_idx + 1:]:
            if p.style and p.style.name in ('Heading 1', '标题 1', '一级标题', '章标题'):
                break
            if p.text.strip():
                ref_paras.append(p)
    ref_para_set = {p._p for p in ref_paras}

    role_candidates = {
        'body': (
            ['ReportBody', '正文', 'Normal', 'Body Text'],
            (lambda p: p.style and p.style.name == 'ReportBody' and bool(p.text.strip()))
            if has_report_body
            else (lambda p: p.style and p.style.name in ('Normal', '正文', 'Body Text') and p._p not in ref_para_set and len(p.text.strip()) >= 25),
        ),
        'h1': (['Heading 1', '标题 1', 'heading 1', '一级标题', '章标题'], lambda p: p.style and p.style.name in ('Heading 1', '标题 1', 'heading 1', '一级标题', '章标题') and bool(p.text.strip())),
        'h2': (['Heading 2', '标题 2', 'heading 2', '二级标题', '节标题'], lambda p: p.style and p.style.name in ('Heading 2', '标题 2', 'heading 2', '二级标题', '节标题') and bool(p.text.strip())),
        'h3': (['Heading 3', '标题 3', 'heading 3', '三级标题', '条标题'], lambda p: p.style and p.style.name in ('Heading 3', '标题 3', 'heading 3', '三级标题', '条标题') and bool(p.text.strip())),
        'title': (['Title', '标题', '论文题目', '论文标题'], lambda p: p.style and p.style.name in ('Title', '标题', '论文题目', '论文标题') and bool(p.text.strip())),
        'toc_title': ([], lambda p: re.sub(r'\s+', '', p.text) == '目录'),
        'toc_l1': (['TOC 1', 'toc 1', '目录 1'], lambda p: p.style and re.sub(r'\s+', '', p.style.name).lower() in ('toc1', '目录1') and bool(p.text.strip())),
        'toc_l2': (['TOC 2', 'toc 2', '目录 2'], lambda p: p.style and re.sub(r'\s+', '', p.style.name).lower() in ('toc2', '目录2') and bool(p.text.strip())),
        'toc_l3': (['TOC 3', 'toc 3', '目录 3'], lambda p: p.style and re.sub(r'\s+', '', p.style.name).lower() in ('toc3', '目录3') and bool(p.text.strip())),
        'caption': (['Caption', '题注'], lambda p: ((p.style and p.style.name in ('Caption', '题注')) or bool(re.match(r'^[图表]\s*\d+', p.text.strip()))) and bool(p.text.strip())),
        'table_note': ([], lambda p: bool(re.match(r'^注[：:]', p.text.strip()))),
        'reference': (['参考文献', 'Bibliography'], lambda p: p._p in ref_para_set),
    }

    rule_set = {}
    extracted_styles = {}
    manual_verify = []

    if body_sec and all(isinstance(v, (int, float)) and v > 0 for v in body_sec['margins_cm']):
        rule_set['margins'] = body_sec['margins_cm']
    if body_sec and body_sec['page_cm'] != [21.0, 29.7]:
        manual_verify.append(f'检测到非标准 A4 纸张尺寸 {body_sec["page_cm"]} cm，生成引擎默认 A4，请核对纸型要求')

    if body_sec and body_sec['header_style']:
        hs = dict(body_sec['header_style'], scope='body')
        rule_set['header'] = hs
    if body_sec and ('SECTIONPAGES' in body_sec['footer_fields'] or re.search(r'共.*页', body_sec['footer_text'])):
        rule_set['show_total'] = True

    # Detect abstract & TOC layout
    all_compact = [re.sub(r'\s+', '', p.text) for p in doc.paragraphs]
    has_toc = any(t == '目录' for t in all_compact) or any('TOC' in ''.join(p._p.xpath('.//w:instrText/text()')) for p in doc.paragraphs)
    rule_set['toc'] = has_toc
    if has_toc:
        toc_instr = next((t for p in doc.paragraphs for t in p._p.xpath('.//w:instrText/text()') if 'TOC' in t), '')
        dm = re.search(r'\\o\s*"1-([123])"', toc_instr)
        if dm:
            rule_set['toc_depth'] = int(dm.group(1))
    roman_secs = [s for s in sections_summary if s['pg_num_fmt'] in ('upperRoman', 'lowerRoman')]
    has_abs = any(t in ('摘要', '内容摘要') for t in all_compact)
    if has_abs:
        rule_set['abstract'] = True
        if any(t == '内容摘要' for t in all_compact):
            rule_set['abstract_heading'] = '内容摘要'
        if any(t == 'ABSTRACT' for t in all_compact):
            rule_set['abstract_en_heading'] = 'ABSTRACT'
        if len(roman_secs) >= 1 and len(sections_summary) >= 3:
            abs_fmt = roman_secs[0]['pg_num_fmt']
            rule_set['abstract_layout'] = 'separate'
            rule_set['abstract_page_num'] = 'lower_roman' if abs_fmt == 'lowerRoman' else 'roman'
            if has_toc and len(roman_secs) >= 2:
                toc_sec = roman_secs[-1]
                pre = 'lower_roman_' if toc_sec['pg_num_fmt'] == 'lowerRoman' else 'roman_'
                rule_set['toc_page_num'] = pre + ('restart' if toc_sec['pg_num_start'] == '1' else 'continue')

    for role, (style_names, pred) in role_candidates.items():
        samples = [p for p in doc.paragraphs if pred(p)]
        resolved = None
        provenance = None
        if samples:
            # Pick the most common style signature among sample paragraphs
            sigs = []
            for sp in samples[:15]:
                d_st = _sample_para_style(sp, style_info, name_to_id)
                if d_st:
                    sigs.append(json.dumps(d_st, sort_keys=True, ensure_ascii=False))
            if sigs:
                most_common = Counter(sigs).most_common(1)[0][0]
                resolved = json.loads(most_common)
                provenance = f'sample_paragraphs({len(samples)})'
        if not resolved and style_names:
            st_def = _resolve_named_style(style_info, name_to_id, style_names)
            if st_def:
                resolved = st_def
                provenance = 'style_definition'
        if resolved:
            clean_st = {k: v for k, v in resolved.items() if k in ('cn', 'latin', 'pt', 'bold', 'align', 'before', 'after', 'indent', 'exact', 'multiple')}
            if 'exact' in clean_st and 'multiple' in clean_st:
                clean_st.pop('multiple', None)
            if clean_st:
                is_sample = provenance.startswith('sample_paragraphs')
                # Avoid polluting teacher_rule.set with untouched built-in Word defaults when no sample paragraph exists
                is_builtin_default = (not is_sample) and (
                    (role == 'title' and clean_st.get('pt') == 26.0)
                    or (role == 'h2' and clean_st.get('pt') == 13.0 and clean_st.get('multiple') == 1.15)
                    or (role == 'h3' and clean_st.get('multiple') == 1.15)
                    or (role == 'caption' and clean_st.get('pt') == 9.0)
                )
                confidence = 'high' if is_sample else ('low' if is_builtin_default else 'medium')
                extracted_styles[role] = dict(provenance=provenance, confidence=confidence, style=clean_st)
                if not is_builtin_default:
                    rule_set[role] = clean_st

    # Detect table header / cell styles and table border style from non-cover tables
    def _is_meta_or_review_table(tbl):
        blob = re.sub(r'\s+', '', ''.join(c.text for r in tbl.rows[:4] for c in r.cells))
        return any(k in blob for k in ('学号', '指导教师', '评审意见', '评审成绩', '专业班级', '学生姓名'))

    body_tables = [t for t in doc.tables if len(t.rows) >= 2 and len(t.columns) >= 2 and not _is_meta_or_review_table(t)]
    if body_tables:
        bt = body_tables[0]
        h_paras = [c.paragraphs[0] for c in bt.rows[0].cells if c.paragraphs and c.paragraphs[0].text.strip()]
        c_paras = [c.paragraphs[0] for c in bt.rows[1].cells if c.paragraphs and c.paragraphs[0].text.strip()]
        if h_paras:
            th = _sample_para_style(h_paras[0], style_info, name_to_id)
            th_clean = {k: v for k, v in th.items() if k in ('cn', 'latin', 'pt', 'bold', 'align', 'before', 'after', 'exact', 'multiple')}
            if th_clean:
                rule_set['table_header'] = th_clean
                extracted_styles['table_header'] = dict(provenance='body_table_row0', style=th_clean)
        if c_paras:
            tc = _sample_para_style(c_paras[0], style_info, name_to_id)
            tc_clean = {k: v for k, v in tc.items() if k in ('cn', 'latin', 'pt', 'bold', 'align', 'before', 'after', 'exact', 'multiple')}
            if tc_clean:
                rule_set['table_cell'] = tc_clean
                extracted_styles['table_cell'] = dict(provenance='body_table_row1', style=tc_clean)
        # Heuristic three-line vs grid detection
        has_v = bool(bt._tbl.xpath('.//w:tcBorders/w:left[@w:val="single"] | .//w:tblBorders/w:insideV[@w:val="single"]'))
        rule_set['table_style'] = 'grid' if has_v else 'three'

    # 3) Detect preservable school assets
    full_text = '\n'.join(p.text for p in doc.paragraphs) + '\n' + '\n'.join(c.text for t in doc.tables for r in t.rows for c in r.cells)
    detected_assets = dict(
        cover_like=bool(doc.tables and _is_meta_or_review_table(doc.tables[0])),
        inline_images=len(doc.inline_shapes),
        integrity_declaration=bool(re.search(r'诚信声明|原创性声明', full_text)),
        copyright_authorization=bool(re.search(r'版权使用授权书|授权声明', full_text)),
        review_table=bool(re.search(r'评审表|评审意见|指导教师评语', full_text)),
        textboxes=len(doc._element.xpath('.//w:txbxContent')),
    )
    if detected_assets['cover_like'] or detected_assets['integrity_declaration'] or detected_assets['copyright_authorization']:
        manual_verify.append('模板包含学校封面/声明/授权页，建议使用 template.py --merge-front 原样保留前置页面')
    if detected_assets['review_table']:
        manual_verify.append('模板含末页评审表，请保留原表或在最终交付前核对末页表格')
    if detected_assets['textboxes']:
        manual_verify.append(f'模板含 {detected_assets["textboxes"]} 处文本框，请单独检查文本框内字段')

    # Validate rule_set via teacher.resolve() to guarantee schema compliance
    teacher_rule = dict(source=f'模板提取: {src.name}', set=rule_set)
    try:
        resolve(dict(profile='teacher', teacher=dict(rules=[teacher_rule], criteria=[dict(source=src.name, item='模板版式核对', status='pending')])))
        schema_valid = True
        schema_error = None
    except ValueError as exc:
        schema_valid = False
        schema_error = str(exc)
        manual_verify.append('部分提取字段需手工调整: ' + schema_error)

    return dict(
        source_file=str(src),
        sha256=hashlib.sha256(raw).hexdigest(),
        sections_summary=sections_summary,
        detected_assets=detected_assets,
        extracted_styles=extracted_styles,
        teacher_rule=teacher_rule,
        schema_valid=schema_valid,
        schema_error=schema_error,
        manual_verify=manual_verify,
    )


def _merge_referenced_styles(zt, zb, copied_nodes, extra_chunks):
    """Copy any custom style definitions (and their basedOn/link chains) referenced by copied_nodes
    from template's word/styles.xml into body's word/styles.xml without overwriting existing styles."""
    if 'word/styles.xml' not in zt.namelist() or 'word/styles.xml' not in zb.namelist():
        return []
    needed = set()
    for node in copied_nodes:
        for tag_name in ('pStyle', 'rStyle', 'tblStyle'):
            for el in node.iter(W + tag_name):
                val = el.get(W + 'val')
                if val:
                    needed.add(val)
    if not needed:
        return []
    body_styles = parse(extra_chunks.get('word/styles.xml', zb.read('word/styles.xml')))
    existing_ids = {s.get(W + 'styleId') for s in body_styles.findall(W + 'style') if s.get(W + 'styleId')}
    missing = needed - existing_ids
    if not missing:
        return []
    tpl_styles = parse(zt.read('word/styles.xml'))
    tpl_by_id = {s.get(W + 'styleId'): s for s in tpl_styles.findall(W + 'style') if s.get(W + 'styleId')}

    to_copy = []
    visited = set()
    queue = sorted(missing)
    while queue:
        sid = queue.pop(0)
        if sid in visited or sid in existing_ids or sid not in tpl_by_id:
            continue
        visited.add(sid)
        st_el = tpl_by_id[sid]
        to_copy.append(sid)
        for dep_tag in ('basedOn', 'link'):
            dep = st_el.find(W + dep_tag)
            if dep is not None and dep.get(W + 'val'):
                queue.append(dep.get(W + 'val'))

    if not to_copy:
        return []
    for sid in to_copy:
        cloned = deepcopy(tpl_by_id[sid])
        cloned.attrib.pop(W + 'default', None)
        body_styles.append(cloned)
    extra_chunks['word/styles.xml'] = serialize(body_styles)
    return to_copy


def merge_front(template_src, body_src, out_path, front_until=None):
    """Preserve original front pages (cover, logo, declarations) from template_src and prepend
    them cleanly onto generated body_src, remapping media relationships and enforcing OOXML validation."""
    if out_path.suffix.lower() != '.docx':
        raise ValueError('输出文件必须为 .docx')
    tpl_raw = template_src.read_bytes()
    body_raw = body_src.read_bytes()

    with zipfile.ZipFile(BytesIO(tpl_raw)) as zt, zipfile.ZipFile(BytesIO(body_raw)) as zb:
        tpl_doc = parse(zt.read('word/document.xml'))
        body_doc = parse(zb.read('word/document.xml'))
        tpl_body = tpl_doc.find(W + 'body')
        dest_body = body_doc.find(W + 'body')
        if tpl_body is None or dest_body is None:
            raise ValueError('文档缺少 <w:body>')

        # Locate front-matter boundary in template
        tpl_children = [el for el in list(tpl_body) if el.tag != W + 'sectPr']
        cut_idx = None
        if front_until is not None:
            if isinstance(front_until, int) and 1 <= front_until <= len(tpl_children):
                cut_idx = front_until
            else:
                raise ValueError(f'front_until 超出范围 (1..{len(tpl_children)})')
        else:
            boundary_re = re.compile(r'^(?:内容摘要|摘要|abstract|目录|目\s*录|第[一二三四五六七八九十0-9]+章|1[\s　.、]+)', re.I)
            for idx, el in enumerate(tpl_children):
                if el.tag == W + 'p':
                    txt = re.sub(r'\s+', '', _paragraph_raw_text(el))
                    pstyle_el = el.find(f'{W}pPr/{W}pStyle')
                    pstyle = pstyle_el.get(W + 'val') if pstyle_el is not None else ''
                    if idx > 0 and (boundary_re.match(txt) or pstyle in ('Heading1', '1', 'TOC1')):
                        cut_idx = idx
                        break
                    # If this paragraph carries a section break right before abstract/TOC, include it and cut right after!
                    if el.find(f'{W}pPr/{W}sectPr') is not None:
                        cut_idx = idx + 1
                        break
            if cut_idx is None:
                cut_idx = len(tpl_children)
        if cut_idx <= 0:
            raise ValueError('未在模板中找到可保留的前置页面内容')

        front_nodes = [deepcopy(el) for el in tpl_children[:cut_idx]]

        # Capture template's first section page size & margins for the prepended front section
        tpl_front_sect = None
        for node in front_nodes:
            sp = node.find(f'{W}pPr/{W}sectPr')
            if sp is not None:
                tpl_front_sect = deepcopy(sp)
                node.find(W + 'pPr').remove(sp)
        if tpl_front_sect is None:
            tpl_last_sect = tpl_body.find(W + 'sectPr')
            tpl_front_sect = deepcopy(tpl_last_sect) if tpl_last_sect is not None else ET.Element(W + 'sectPr')

        # Strip header/footer/pgNumType references from front section so it stays clean & unnumbered
        for tag_drop in ('headerReference', 'footerReference', 'pgNumType', 'titlePg', 'type'):
            for ch in list(tpl_front_sect.findall(W + tag_drop)):
                tpl_front_sect.remove(ch)

        # Prepare relationships & media remapping
        tpl_rels_name = 'word/_rels/document.xml.rels'
        body_rels_name = 'word/_rels/document.xml.rels'
        tpl_rels = {}
        if tpl_rels_name in zt.namelist():
            for rel in parse(zt.read(tpl_rels_name)):
                tpl_rels[rel.get('Id')] = dict(
                    type=rel.get('Type', ''),
                    target=rel.get('Target', ''),
                    mode=rel.get('TargetMode', ''),
                )
        body_rels_root = parse(zb.read(body_rels_name))
        used_rids = {rel.get('Id', '') for rel in body_rels_root}
        rid_counter = 1
        while f'rId{rid_counter}' in used_rids:
            rid_counter += 1

        ct_name = '[Content_Types].xml'
        ct_root = parse(zb.read(ct_name))
        existing_exts = {d.get('Extension', '').lower() for d in ct_root.findall('{' + CT_NS + '}Default')}

        extra_chunks = {}
        rid_remap = {}
        media_copied = []
        media_idx = 1

        def alloc_rid():
            nonlocal rid_counter
            while f'rId{rid_counter}' in used_rids:
                rid_counter += 1
            val = f'rId{rid_counter}'
            used_rids.add(val)
            rid_counter += 1
            return val

        # Remap image/safe-hyperlink relationships referenced inside front_nodes
        rel_attrs = ('{' + R_NS + '}embed', '{' + R_NS + '}id', '{' + R_NS + '}link')
        hyperlinks_copied = []
        for node in front_nodes:
            # Strip bookmarks in front nodes to avoid ID/name collisions with body TOC/SEQ bookmarks
            for btag in (W + 'bookmarkStart', W + 'bookmarkEnd'):
                for bm in list(node.iter(btag)):
                    par = bm.getparent()
                    if par is not None:
                        par.remove(bm)
            for el in node.iter():
                for attr_name in rel_attrs:
                    old_rid = el.get(attr_name)
                    if not old_rid:
                        continue
                    if old_rid in rid_remap:
                        el.set(attr_name, rid_remap[old_rid])
                        continue
                    rel_info = tpl_rels.get(old_rid)
                    if not rel_info:
                        raise ValueError(f'模板前置页引用了未知关系 {old_rid}，请手工在 Word 中合并封面')
                    if rel_info['mode'] == 'External':
                        if rel_info['type'].endswith('/hyperlink') and rel_info['target'].startswith(('https://', 'http://')):
                            new_rid = alloc_rid()
                            rel_el = ET.SubElement(body_rels_root, '{' + REL_NS + '}Relationship')
                            rel_el.set('Id', new_rid)
                            rel_el.set('Type', rel_info['type'])
                            rel_el.set('Target', rel_info['target'])
                            rel_el.set('TargetMode', 'External')
                            rid_remap[old_rid] = new_rid
                            el.set(attr_name, new_rid)
                            hyperlinks_copied.append(rel_info['target'])
                            continue
                        raise ValueError(f'模板前置页包含不安全的外部链接关系 {rel_info["target"]}，已中止合并')
                    resolved_part = _resolve_target(tpl_rels_name, rel_info['target'])
                    if resolved_part not in zt.namelist():
                        raise ValueError(f'模板缺失资源 {resolved_part}')
                    if '/image' not in rel_info['type']:
                        raise ValueError(f'模板前置页包含不支持的关系类型 {rel_info["type"]}，请在 Word 中手工合并封面')
                    ext = Path(resolved_part).suffix.lstrip('.').lower() or 'png'
                    new_media = f'word/media/tpl_front_{media_idx}.{ext}'
                    while new_media in zb.namelist() or new_media in extra_chunks:
                        media_idx += 1
                        new_media = f'word/media/tpl_front_{media_idx}.{ext}'
                    media_idx += 1
                    extra_chunks[new_media] = zt.read(resolved_part)
                    media_copied.append(new_media)
                    if ext not in existing_exts and ext in IMG_CT_MAP:
                        d_el = ET.SubElement(ct_root, '{' + CT_NS + '}Default')
                        d_el.set('Extension', ext)
                        d_el.set('ContentType', IMG_CT_MAP[ext])
                        existing_exts.add(ext)
                    new_rid = alloc_rid()
                    rel_el = ET.SubElement(body_rels_root, '{' + REL_NS + '}Relationship')
                    rel_el.set('Id', new_rid)
                    rel_el.set('Type', rel_info['type'])
                    rel_el.set('Target', 'media/' + Path(new_media).name)
                    rid_remap[old_rid] = new_rid
                    el.set(attr_name, new_rid)

        # Deduplicate wp:docPr IDs across front_nodes vs body_doc
        existing_docpr = {int(e.get('id')) for e in body_doc.iter('{' + WP_NS + '}docPr') if str(e.get('id', '')).isdigit()}
        next_docpr = (max(existing_docpr) + 1) if existing_docpr else 1000
        for node in front_nodes:
            for dpr in node.iter('{' + WP_NS + '}docPr'):
                dpr.set('id', str(next_docpr))
                next_docpr += 1

        # Build clean section-break paragraph separating front pages from generated body
        sep_p = ET.Element(W + 'p')
        sep_ppr = ET.SubElement(sep_p, W + 'pPr')
        sep_sp = ET.SubElement(sep_ppr, W + 'spacing')
        sep_sp.set(W + 'line', '20')
        sep_sp.set(W + 'lineRule', 'exact')
        sep_ppr.append(tpl_front_sect)

        # Prepend front_nodes + sep_p into dest_body
        for offset, node in enumerate(front_nodes + [sep_p]):
            dest_body.insert(offset, node)

        styles_copied = _merge_referenced_styles(zt, zb, front_nodes, extra_chunks)
        numbering_copied = _merge_referenced_numbering(zt, zb, front_nodes, extra_chunks, body_rels_root, ct_root, alloc_rid)
        extra_chunks['word/document.xml'] = serialize(body_doc)
        extra_chunks[body_rels_name] = serialize(body_rels_root)
        extra_chunks[ct_name] = serialize(ct_root)

        final = BytesIO()
        with zipfile.ZipFile(final, 'w', compression=zipfile.ZIP_DEFLATED) as dest:
            written_names = set()
            for info in zb.infolist():
                dest.writestr(info, extra_chunks.get(info.filename, zb.read(info.filename)))
                written_names.add(info.filename)
            for extra_name, extra_bytes in extra_chunks.items():
                if extra_name not in written_names:
                    dest.writestr(extra_name, extra_bytes)
        payload = final.getvalue()

    issues = validate_ooxml(payload)
    if issues:
        raise ValueError('融合封面后 OOXML 校验未通过，已中止写入: ' + '; '.join(issues))
    with out_path.open('xb') as fp:
        fp.write(payload)
    return dict(
        template=str(template_src),
        body=str(body_src),
        output=str(out_path),
        front_elements_copied=len(front_nodes),
        media_copied=media_copied,
        hyperlinks_copied=hyperlinks_copied,
        numbering_copied=numbering_copied,
        styles_copied=styles_copied,
        ooxml_valid=True,
    )


NUMBERING_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering'
NUMBERING_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml'


def _merge_referenced_numbering(zt, zb, nodes, extra_chunks, body_rels_root, ct_root, alloc_rid):
    """Merge word/numbering.xml definitions referenced by numId inside copied template nodes."""
    if 'word/numbering.xml' not in zt.namelist():
        return []
    used_num_ids = set()
    for node in nodes:
        for el in node.iter(W + 'numId'):
            val = el.get(W + 'val')
            if val and val != '0':
                used_num_ids.add(val)
    if not used_num_ids:
        return []

    tpl_num_root = parse(zt.read('word/numbering.xml'))
    tpl_nums = {el.get(W + 'numId'): el for el in tpl_num_root.findall(W + 'num')}
    tpl_abs = {el.get(W + 'abstractNumId'): el for el in tpl_num_root.findall(W + 'abstractNum')}

    if 'word/numbering.xml' in extra_chunks:
        dst_num_root = parse(extra_chunks['word/numbering.xml'])
    elif 'word/numbering.xml' in zb.namelist():
        dst_num_root = parse(zb.read('word/numbering.xml'))
    else:
        dst_num_root = ET.Element(W + 'numbering', nsmap={'w': W_NS})
        rid = alloc_rid()
        rel_el = ET.SubElement(body_rels_root, '{' + REL_NS + '}Relationship')
        rel_el.set('Id', rid)
        rel_el.set('Type', NUMBERING_REL_TYPE)
        rel_el.set('Target', 'numbering.xml')
        if not any(e.get('PartName') == '/word/numbering.xml' for e in ct_root.iter('{' + CT_NS + '}Override')):
            ov = ET.SubElement(ct_root, '{' + CT_NS + '}Override')
            ov.set('PartName', '/word/numbering.xml')
            ov.set('ContentType', NUMBERING_CT)

    existing_num = {int(e.get(W + 'numId')) for e in dst_num_root.findall(W + 'num') if str(e.get(W + 'numId', '')).isdigit()}
    existing_abs = {int(e.get(W + 'abstractNumId')) for e in dst_num_root.findall(W + 'abstractNum') if str(e.get(W + 'abstractNumId', '')).isdigit()}
    next_num = (max(existing_num) + 1) if existing_num else 1
    next_abs = (max(existing_abs) + 1) if existing_abs else 1

    num_remap = {}
    abs_remap = {}
    copied = []
    for old_nid in sorted(used_num_ids):
        num_el = tpl_nums.get(old_nid)
        if num_el is None:
            continue
        abs_ref = num_el.find(W + 'abstractNumId')
        old_aid = abs_ref.get(W + 'val') if abs_ref is not None else None
        if old_aid and old_aid not in abs_remap and old_aid in tpl_abs:
            new_aid = str(next_abs)
            next_abs += 1
            cloned_abs = deepcopy(tpl_abs[old_aid])
            cloned_abs.set(W + 'abstractNumId', new_aid)
            # Insert abstractNum before first w:num per OOXML schema order
            first_num = dst_num_root.find(W + 'num')
            if first_num is not None:
                dst_num_root.insert(list(dst_num_root).index(first_num), cloned_abs)
            else:
                dst_num_root.append(cloned_abs)
            abs_remap[old_aid] = new_aid
        new_nid = str(next_num)
        next_num += 1
        cloned_num = deepcopy(num_el)
        cloned_num.set(W + 'numId', new_nid)
        if old_aid and old_aid in abs_remap:
            cloned_num.find(W + 'abstractNumId').set(W + 'val', abs_remap[old_aid])
        dst_num_root.append(cloned_num)
        num_remap[old_nid] = new_nid
        copied.append(f'{old_nid}->{new_nid}')

    if num_remap:
        for node in nodes:
            for el in node.iter(W + 'numId'):
                old_v = el.get(W + 'val')
                if old_v in num_remap:
                    el.set(W + 'val', num_remap[old_v])
        extra_chunks['word/numbering.xml'] = serialize(dst_num_root)
    return copied


def merge_dry_run(template_src: Path, body_src: Path, *, side: str = 'front', front_until=None, back_from=None) -> dict:
    """Preflight diagnostic report for merge_front / merge_back without writing any output file."""
    with zipfile.ZipFile(template_src) as zt:
        tpl_doc = parse(zt.read('word/document.xml'))
        tpl_body = tpl_doc.find(W + 'body')
        children = [el for el in tpl_body if el.tag != W + 'sectPr']
        tpl_rels_name = 'word/_rels/document.xml.rels'
        tpl_rels = {}
        if tpl_rels_name in zt.namelist():
            for rel in parse(zt.read(tpl_rels_name)):
                tpl_rels[rel.get('Id')] = dict(type=rel.get('Type', ''), target=rel.get('Target', ''), mode=rel.get('TargetMode', ''))
        if side == 'front':
            boundary = front_until if front_until is not None else min(len(children), 1)
            for idx, el in enumerate(children):
                if front_until is None and el.find(f'.//{W}sectPr') is not None:
                    boundary = idx + 1
                    break
            nodes = children[:boundary]
        else:
            start = (back_from - 1) if back_from is not None else max(0, len(children) - 1)
            nodes = children[start:]
        rel_attrs = ('{' + R_NS + '}embed', '{' + R_NS + '}id', '{' + R_NS + '}link')
        images, hyperlinks, unsupported, num_ids = [], [], [], set()
        for node in nodes:
            for nel in node.iter(W + 'numId'):
                v = nel.get(W + 'val')
                if v and v != '0':
                    num_ids.add(v)
            for el in node.iter():
                for an in rel_attrs:
                    rid = el.get(an)
                    if not rid or rid not in tpl_rels:
                        continue
                    info = tpl_rels[rid]
                    if info['mode'] == 'External':
                        if info['type'].endswith('/hyperlink') and info['target'].startswith(('http://', 'https://')):
                            hyperlinks.append(info['target'])
                        else:
                            unsupported.append(f"{rid}:{info['target']}")
                    elif '/image' in info['type']:
                        images.append(info['target'])
                    else:
                        unsupported.append(f"{rid}:{info['type']}")
    return dict(
        ok=not unsupported,
        dry_run=True,
        side=side,
        template=str(template_src),
        body=str(body_src),
        elements_selected=len(nodes),
        images_count=len(set(images)),
        safe_hyperlinks=sorted(set(hyperlinks)),
        numbering_ids=sorted(num_ids),
        unsupported_relations=sorted(set(unsupported)),
    )


HEADER_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header'
FOOTER_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer'
HEADER_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml'
FOOTER_CT = 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml'


def merge_back(template_src, body_src, out_path, back_from=None):
    """Preserve trailing back-matter pages (e.g. blank review/grading sheet) from template_src
    and append them as an unnumbered trailing section onto body_src with full OOXML validation."""
    if out_path.suffix.lower() != '.docx':
        raise ValueError('输出文件必须为 .docx')
    tpl_raw = template_src.read_bytes()
    body_raw = body_src.read_bytes()

    with zipfile.ZipFile(BytesIO(tpl_raw)) as zt, zipfile.ZipFile(BytesIO(body_raw)) as zb:
        tpl_doc = parse(zt.read('word/document.xml'))
        body_doc = parse(zb.read('word/document.xml'))
        tpl_body = tpl_doc.find(W + 'body')
        dest_body = body_doc.find(W + 'body')
        if tpl_body is None or dest_body is None:
            raise ValueError('文档缺少 <w:body>')

        tpl_children = [el for el in list(tpl_body) if el.tag != W + 'sectPr']
        start_idx = None
        if back_from is not None:
            if isinstance(back_from, int) and 1 <= back_from <= len(tpl_children):
                start_idx = back_from - 1
            else:
                raise ValueError(f'back_from 超出范围 (1..{len(tpl_children)})')
        else:
            back_re = re.compile(r'评审表|成绩评定表|答辩记录表|验收表|指导教师评语|考核表')
            # First look for a trailing section break whose following elements contain a review/grading form
            sect_indices = [i for i, el in enumerate(tpl_children) if el.tag == W + 'p' and el.find(f'{W}pPr/{W}sectPr') is not None]
            for s_idx in reversed(sect_indices):
                tail_txt = ''.join(''.join(e.itertext()) for e in tpl_children[s_idx + 1:])
                if back_re.search(tail_txt):
                    start_idx = s_idx + 1
                    break
            if start_idx is None:
                for idx, el in enumerate(tpl_children):
                    txt = re.sub(r'\s+', '', ''.join(el.itertext()))
                    if back_re.search(txt):
                        start_idx = idx
                        break
        if start_idx is None or start_idx >= len(tpl_children):
            raise ValueError('未在模板中找到末页评审表或可保留的尾页，可用 --back-from 指定起始元素序号')

        back_nodes = [deepcopy(el) for el in tpl_children[start_idx:]]
        for node in back_nodes:
            sp = node.find(f'{W}pPr/{W}sectPr')
            if sp is not None:
                node.find(W + 'pPr').remove(sp)

        tpl_last_sect = tpl_body.find(W + 'sectPr')
        back_sect = deepcopy(tpl_last_sect) if tpl_last_sect is not None else ET.Element(W + 'sectPr')
        for tag_drop in ('headerReference', 'footerReference', 'pgNumType', 'titlePg', 'type'):
            for ch in list(back_sect.findall(W + tag_drop)):
                back_sect.remove(ch)

        tpl_rels_name = 'word/_rels/document.xml.rels'
        body_rels_name = 'word/_rels/document.xml.rels'
        tpl_rels = {}
        if tpl_rels_name in zt.namelist():
            for rel in parse(zt.read(tpl_rels_name)):
                tpl_rels[rel.get('Id')] = dict(type=rel.get('Type', ''), target=rel.get('Target', ''), mode=rel.get('TargetMode', ''))
        body_rels_root = parse(zb.read(body_rels_name))
        used_rids = {rel.get('Id', '') for rel in body_rels_root}
        rid_counter = 1

        def alloc_rid():
            nonlocal rid_counter
            while f'rId{rid_counter}' in used_rids:
                rid_counter += 1
            val = f'rId{rid_counter}'
            used_rids.add(val)
            rid_counter += 1
            return val

        ct_name = '[Content_Types].xml'
        ct_root = parse(zb.read(ct_name))
        existing_exts = {d.get('Extension', '').lower() for d in ct_root.findall('{' + CT_NS + '}Default')}

        extra_chunks = {}
        rid_remap = {}
        media_copied = []
        media_idx = 1

        rel_attrs = ('{' + R_NS + '}embed', '{' + R_NS + '}id', '{' + R_NS + '}link')
        for node in back_nodes:
            for btag in (W + 'bookmarkStart', W + 'bookmarkEnd'):
                for bm in list(node.iter(btag)):
                    par = bm.getparent()
                    if par is not None:
                        par.remove(bm)
            for el in node.iter():
                for attr_name in rel_attrs:
                    old_rid = el.get(attr_name)
                    if not old_rid:
                        continue
                    if old_rid in rid_remap:
                        el.set(attr_name, rid_remap[old_rid])
                        continue
                    rel_info = tpl_rels.get(old_rid)
                    if not rel_info:
                        raise ValueError(f'模板尾页引用了未知关系 {old_rid}，请在 Word 中手工追加评审表')
                    if rel_info['mode'] == 'External':
                        if rel_info['type'].endswith('/hyperlink') and rel_info['target'].startswith(('https://', 'http://')):
                            new_rid = alloc_rid()
                            rel_el = ET.SubElement(body_rels_root, '{' + REL_NS + '}Relationship')
                            rel_el.set('Id', new_rid)
                            rel_el.set('Type', rel_info['type'])
                            rel_el.set('Target', rel_info['target'])
                            rel_el.set('TargetMode', 'External')
                            rid_remap[old_rid] = new_rid
                            el.set(attr_name, new_rid)
                            continue
                        raise ValueError(f'模板尾页包含不安全的外部关系 {old_rid}，请在 Word 中手工追加评审表')
                    if '/image' not in rel_info['type']:
                        raise ValueError(f'模板尾页包含不支持的关系 {old_rid}，请在 Word 中手工追加评审表')
                    resolved_part = _resolve_target(tpl_rels_name, rel_info['target'])
                    if resolved_part not in zt.namelist():
                        raise ValueError(f'模板缺失资源 {resolved_part}')
                    ext = Path(resolved_part).suffix.lstrip('.').lower() or 'png'
                    new_media = f'word/media/tpl_back_{media_idx}.{ext}'
                    while new_media in zb.namelist() or new_media in extra_chunks:
                        media_idx += 1
                        new_media = f'word/media/tpl_back_{media_idx}.{ext}'
                    media_idx += 1
                    extra_chunks[new_media] = zt.read(resolved_part)
                    media_copied.append(new_media)
                    if ext not in existing_exts and ext in IMG_CT_MAP:
                        d_el = ET.SubElement(ct_root, '{' + CT_NS + '}Default')
                        d_el.set('Extension', ext)
                        d_el.set('ContentType', IMG_CT_MAP[ext])
                        existing_exts.add(ext)
                    new_rid = alloc_rid()
                    rel_el = ET.SubElement(body_rels_root, '{' + REL_NS + '}Relationship')
                    rel_el.set('Id', new_rid)
                    rel_el.set('Type', rel_info['type'])
                    rel_el.set('Target', 'media/' + Path(new_media).name)
                    rid_remap[old_rid] = new_rid
                    el.set(attr_name, new_rid)

        existing_docpr = {int(e.get('id')) for e in body_doc.iter('{' + WP_NS + '}docPr') if str(e.get('id', '')).isdigit()}
        next_docpr = (max(existing_docpr) + 1) if existing_docpr else 2000
        for node in back_nodes:
            for dpr in node.iter('{' + WP_NS + '}docPr'):
                dpr.set('id', str(next_docpr))
                next_docpr += 1

        # Create explicit blank header & footer for the trailing section so body header/page-numbers do NOT inherit
        blank_hdr_name = 'word/header_cdp_blank.xml'
        blank_ftr_name = 'word/footer_cdp_blank.xml'
        hdr_root = ET.Element(W + 'hdr', nsmap={'w': W_NS})
        ET.SubElement(hdr_root, W + 'p')
        ftr_root = ET.Element(W + 'ftr', nsmap={'w': W_NS})
        ET.SubElement(ftr_root, W + 'p')
        extra_chunks[blank_hdr_name] = serialize(hdr_root)
        extra_chunks[blank_ftr_name] = serialize(ftr_root)

        for part_name, ct_val in ((blank_hdr_name, HEADER_CT), (blank_ftr_name, FOOTER_CT)):
            if not any(e.get('PartName') == '/' + part_name for e in ct_root.iter('{' + CT_NS + '}Override')):
                ov = ET.SubElement(ct_root, '{' + CT_NS + '}Override')
                ov.set('PartName', '/' + part_name)
                ov.set('ContentType', ct_val)

        hdr_rid = alloc_rid()
        rel_h = ET.SubElement(body_rels_root, '{' + REL_NS + '}Relationship')
        rel_h.set('Id', hdr_rid)
        rel_h.set('Type', HEADER_REL_TYPE)
        rel_h.set('Target', 'header_cdp_blank.xml')

        ftr_rid = alloc_rid()
        rel_f = ET.SubElement(body_rels_root, '{' + REL_NS + '}Relationship')
        rel_f.set('Id', ftr_rid)
        rel_f.set('Type', FOOTER_REL_TYPE)
        rel_f.set('Target', 'footer_cdp_blank.xml')

        h_ref = ET.Element(W + 'headerReference')
        h_ref.set(W + 'type', 'default')
        h_ref.set('{' + R_NS + '}id', hdr_rid)
        f_ref = ET.Element(W + 'footerReference')
        f_ref.set(W + 'type', 'default')
        f_ref.set('{' + R_NS + '}id', ftr_rid)
        back_sect.insert(0, f_ref)
        back_sect.insert(0, h_ref)

        # Move existing trailing body sectPr into a section-break paragraph, then append back_nodes + back_sect
        orig_body_sect = dest_body.find(W + 'sectPr')
        if orig_body_sect is None:
            orig_body_sect = ET.Element(W + 'sectPr')
        else:
            dest_body.remove(orig_body_sect)
        sep_p = ET.Element(W + 'p')
        sep_ppr = ET.SubElement(sep_p, W + 'pPr')
        sep_sp = ET.SubElement(sep_ppr, W + 'spacing')
        sep_sp.set(W + 'line', '20')
        sep_sp.set(W + 'lineRule', 'exact')
        sep_ppr.append(orig_body_sect)
        dest_body.append(sep_p)
        for node in back_nodes:
            dest_body.append(node)
        dest_body.append(back_sect)

        styles_copied = _merge_referenced_styles(zt, zb, back_nodes, extra_chunks)
        _merge_referenced_numbering(zt, zb, back_nodes, extra_chunks, body_rels_root, ct_root, alloc_rid)
        extra_chunks['word/document.xml'] = serialize(body_doc)
        extra_chunks[body_rels_name] = serialize(body_rels_root)
        extra_chunks[ct_name] = serialize(ct_root)

        final = BytesIO()
        with zipfile.ZipFile(final, 'w', compression=zipfile.ZIP_DEFLATED) as dest:
            written_names = set()
            for info in zb.infolist():
                dest.writestr(info, extra_chunks.get(info.filename, zb.read(info.filename)))
                written_names.add(info.filename)
            for extra_name, extra_bytes in extra_chunks.items():
                if extra_name not in written_names:
                    dest.writestr(extra_name, extra_bytes)
        payload = final.getvalue()

    issues = validate_ooxml(payload)
    if issues:
        raise ValueError('融合尾页后 OOXML 校验未通过，已中止写入: ' + '; '.join(issues))
    with out_path.open('xb') as fp:
        fp.write(payload)
    return dict(
        template=str(template_src),
        body=str(body_src),
        output=str(out_path),
        back_elements_copied=len(back_nodes),
        media_copied=media_copied,
        styles_copied=styles_copied,
        ooxml_valid=True,
    )


if __name__ == '__main__':
    import sys as _sys
    if hasattr(_sys.stdout, 'reconfigure'):
        try: _sys.stdout.reconfigure(encoding='utf-8', errors='replace')
        except Exception: pass
    ap = argparse.ArgumentParser()
    ap.add_argument('docx', type=Path)
    ap.add_argument('--plan', type=Path)
    ap.add_argument('--output', type=Path)
    ap.add_argument('--summary', action='store_true', help='Show sections, style counts, comments and object counts')
    ap.add_argument('--validate', action='store_true', help='Run OOXML structural integrity validation only')
    ap.add_argument('--extract-rules', action='store_true', help='Extract reusable teacher.rules formatting config from any university .docx template')
    ap.add_argument('--merge-front', type=Path, help='Preserve front pages (cover/declarations) from docx and prepend onto this generated body .docx')
    ap.add_argument('--front-until', type=int, help='Optional 1-based body element count to keep from template when using --merge-front')
    ap.add_argument('--merge-back', type=Path, help='Preserve trailing review/grading pages from docx and append onto this generated body .docx')
    ap.add_argument('--back-from', type=int, help='Optional 1-based start body element index to keep from template when using --merge-back')
    ap.add_argument('--merge-dry-run', action='store_true', help='Preflight diagnostic report for --merge-front/--merge-back without writing output')
    a = ap.parse_args()
    if a.validate:
        issues = validate_ooxml(a.docx)
        print(json.dumps(dict(file=str(a.docx), valid=not issues, issues=issues), ensure_ascii=False, indent=2))
        raise SystemExit(int(bool(issues)))
    if a.extract_rules:
        res = extract_rules(a.docx)
        txt = json.dumps(res, ensure_ascii=False, indent=2)
        if a.output:
            with a.output.open('x', encoding='utf-8') as fp:
                fp.write(txt + '\n')
            print(json.dumps(dict(written=str(a.output), schema_valid=res['schema_valid']), ensure_ascii=False))
        else:
            print(txt)
        raise SystemExit(0)
    if a.merge_front:
        if a.merge_dry_run:
            res = merge_dry_run(a.docx, a.merge_front, side='front', front_until=a.front_until)
            print(json.dumps(res, ensure_ascii=False, indent=2))
            raise SystemExit(0 if res['ok'] else 1)
        if not a.output:
            ap.error('--merge-front 需要指定 --output 新副本路径')
        res = merge_front(a.docx, a.merge_front, a.output, front_until=a.front_until)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        raise SystemExit(0)
    if a.merge_back:
        if a.merge_dry_run:
            res = merge_dry_run(a.docx, a.merge_back, side='back', back_from=a.back_from)
            print(json.dumps(res, ensure_ascii=False, indent=2))
            raise SystemExit(0 if res['ok'] else 1)
        if not a.output:
            ap.error('--merge-back 需要指定 --output 新副本路径')
        res = merge_back(a.docx, a.merge_back, a.output, back_from=a.back_from)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        raise SystemExit(0)
    if a.summary and a.plan:
        ap.error('摘要仅适用于扫描')
    if a.output and not a.plan:
        ap.error('请先提供限定范围的修改计划')
    print(json.dumps(change(a.docx, load(a.plan), a.output) if a.plan else scan(a.docx, a.summary), ensure_ascii=False, indent=None if a.summary else 2))
