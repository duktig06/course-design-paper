"""Shared read-only DOCX context for single-pass ZIP, XML, and python-docx reuse.

Eliminates redundant archive decompression, XML parsing, and python-docx
instantiation when multiple auditors (OOXML validation, generator audit,
compliance reporting, citation reconciliation, and manuscript linting)
inspect the same ``.docx`` artifact.
"""
from __future__ import annotations

import hashlib
import posixpath
import re
import zipfile
from io import BytesIO
from pathlib import Path
from typing import Any

from docx import Document
from lxml import etree as ET

from citation_tokens import is_toc_style  # noqa: F401

W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
W = '{' + W_NS + '}'
MAX_ARCHIVE_BYTES = 250_000_000
LOCAL_PATH_RE = re.compile(r'(/Users/|[A-Za-z]:\\Users\\|/home/|file:/)', re.I)


def _resolve_rel_target(rels_path: str, target: str) -> str:
    if target.startswith('/'):
        return target.lstrip('/')
    base = rels_path.replace('_rels/', '')
    base_dir = posixpath.dirname(base)
    return posixpath.normpath(posixpath.join(base_dir, target))


class DocxContext:
    """Read-only, lazily cached container for a single ``.docx`` archive."""

    def __init__(self, src: Path | str | bytes | bytearray) -> None:
        if isinstance(src, (bytes, bytearray)):
            self.path: Path | None = None
            self.raw_bytes: bytes = bytes(src)
        else:
            self.path = Path(src)
            self.raw_bytes = self.path.read_bytes()

        self._sha256: str | None = None
        self._part_bytes: dict[str, bytes] = {}
        self._xml_cache: dict[str, Any] = {}
        self._xml_errors: dict[str, str] = {}
        self._doc: Any = None
        self._doc_error: str | None = None
        self._paragraphs: list[Any] | None = None
        self._tables: list[Any] | None = None
        self._archive_scan: dict[str, Any] | None = None
        self._extracted_rules: dict[str, Any] | None = None
        self._style_id_to_name: dict[str, str] | None = None
        self._default_para_style: str = 'Normal'

        self.oversized: bool = False
        self.names: set[str] = set()
        self.namelist: list[str] = []

        with zipfile.ZipFile(BytesIO(self.raw_bytes)) as zf:
            total_size = sum(info.file_size for info in zf.infolist())
            if total_size > MAX_ARCHIVE_BYTES:
                self.oversized = True
                return
            self.namelist = zf.namelist()
            self.names = set(self.namelist)
            for name in self.namelist:
                if name.endswith(('.xml', '.rels')):
                    self._part_bytes[name] = zf.read(name)

    def __enter__(self) -> 'DocxContext':
        return self

    def __exit__(self, exc_type: Any, exc: Any, tb: Any) -> None:
        return None

    @property
    def sha256(self) -> str:
        if self._sha256 is None:
            self._sha256 = hashlib.sha256(self.raw_bytes).hexdigest()
        return self._sha256

    def part_bytes(self, name: str) -> bytes | None:
        if name in self._part_bytes:
            return self._part_bytes[name]
        if name not in self.names:
            return None
        with zipfile.ZipFile(BytesIO(self.raw_bytes)) as zf:
            data = zf.read(name)
        self._part_bytes[name] = data
        return data

    def xml(self, name: str) -> Any:
        if name in self._xml_cache:
            return self._xml_cache[name]
        if name in self._xml_errors:
            return None
        raw = self.part_bytes(name)
        if raw is None:
            return None
        try:
            root = ET.fromstring(raw, ET.XMLParser(resolve_entities=False, no_network=True))
        except Exception as exc:
            self._xml_errors[name] = str(exc)
            return None
        self._xml_cache[name] = root
        return root

    def xml_error(self, name: str) -> str | None:
        if name not in self._xml_cache and name not in self._xml_errors:
            self.xml(name)
        return self._xml_errors.get(name)

    @property
    def document(self) -> Any:
        if self._doc is None:
            if self.oversized:
                raise ValueError('Inspect oversized file manually')
            self._doc = Document(BytesIO(self.raw_bytes))
        return self._doc

    @property
    def paragraphs(self) -> list[Any]:
        if self._paragraphs is None:
            self._paragraphs = list(self.document.paragraphs)
        return self._paragraphs

    @property
    def tables(self) -> list[Any]:
        if self._tables is None:
            self._tables = list(self.document.tables)
        return self._tables

    @property
    def core_properties(self) -> Any:
        return self.document.core_properties

    def _ensure_style_map(self) -> dict[str, str]:
        if self._style_id_to_name is not None:
            return self._style_id_to_name
        mapping: dict[str, str] = {}
        default_name = 'Normal'
        styles_root = self.xml('word/styles.xml')
        if styles_root is not None:
            for st in styles_root.findall(W + 'style'):
                sid = st.get(W + 'styleId')
                if not sid:
                    continue
                name_el = st.find(W + 'name')
                sname = name_el.get(W + 'val') if name_el is not None and name_el.get(W + 'val') else sid
                # Match python-docx convention: heading 1 -> Heading 1, toc 1 -> TOC 1
                low = sname.lower()
                if low.startswith('heading ') and low[8:].isdigit():
                    sname = 'Heading ' + low[8:]
                elif low.startswith('toc ') and low[4:].isdigit():
                    sname = 'TOC ' + low[4:]
                mapping[sid] = sname
                if st.get(W + 'type') == 'paragraph' and st.get(W + 'default') in ('1', 'true'):
                    default_name = sname
        self._style_id_to_name = mapping
        self._default_para_style = default_name
        return mapping

    def style_name(self, paragraph: Any) -> str:
        """O(1) style name lookup avoiding python-docx's linear XML scan per paragraph."""
        el = paragraph._p
        smap = self._ensure_style_map()
        ppr = el.find(W + 'pPr')
        pstyle = ppr.find(W + 'pStyle') if ppr is not None else None
        sid = pstyle.get(W + 'val') if pstyle is not None else None
        return smap.get(sid, sid) if sid else self._default_para_style

    def para_text(self, paragraph: Any) -> str:
        """Fast paragraph plain text matching python-docx Paragraph.text (w:t, w:tab, w:br, w:cr)."""
        el = paragraph._p
        parts: list[str] = []
        for child in el:
            tag = child.tag
            if tag == W + 'r':
                for sub in child:
                    st = sub.tag
                    if st == W + 't':
                        if sub.text:
                            parts.append(sub.text)
                    elif st == W + 'tab':
                        parts.append('\t')
                    elif st in (W + 'br', W + 'cr'):
                        parts.append('\n')
            elif tag == W + 'hyperlink':
                for r in child.findall(W + 'r'):
                    for sub in r:
                        st = sub.tag
                        if st == W + 't':
                            if sub.text:
                                parts.append(sub.text)
                        elif st == W + 'tab':
                            parts.append('\t')
                        elif st in (W + 'br', W + 'cr'):
                            parts.append('\n')
        return ''.join(parts)

    @property
    def style_names_set(self) -> set[str]:
        return set(self._ensure_style_map().values())

    @property
    def archive_scan(self) -> dict[str, Any]:
        """Single-pass structural, security, revision, comment, and path scan."""
        if self._archive_scan is not None:
            return self._archive_scan

        if self.oversized:
            self._archive_scan = {
                'oversized': True,
                'ooxml_issues': ['文件解压体积超过安全上限，请分段手工核查'],
                'has_embedded_objects': False,
                'has_unsafe_external_links': False,
                'revisions': 0,
                'comments': 0,
                'has_tracking': False,
                'local_path_parts': [],
            }
            return self._archive_scan

        ooxml_issues: list[str] = []
        has_embedded = False
        has_unsafe_ext = False
        revisions = 0
        comments = 0
        has_tracking = False
        local_path_parts: list[str] = []

        if '[Content_Types].xml' not in self.names:
            ooxml_issues.append('缺少 [Content_Types].xml')
        if 'word/document.xml' not in self.names:
            ooxml_issues.append('缺少 word/document.xml')

        comment_ids: set[str] = set()
        if 'word/comments.xml' in self.names:
            croot = self.xml('word/comments.xml')
            if croot is None:
                ooxml_issues.append(f'word/comments.xml XML 损坏: {self.xml_error("word/comments.xml")}')
            else:
                comment_ids = {
                    c.get(W + 'id')
                    for c in croot.iter(W + 'comment')
                    if c.get(W + 'id') is not None
                }

        for name in sorted(self.names):
            if name.startswith(('word/embeddings/', 'word/activeX/')) or name.endswith('vbaProject.bin'):
                has_embedded = True
            if not name.endswith(('.xml', '.rels')):
                continue
            raw_bytes = self._part_bytes[name]
            root = self.xml(name)
            if root is None:
                ooxml_issues.append(f'{name} XML 解析失败: {self.xml_error(name)}')
                continue

            if name.endswith('.rels'):
                for rel in root:
                    target = rel.get('Target', '')
                    if rel.get('TargetMode') == 'External':
                        is_http = target.startswith(('https://', 'http://'))
                        if not rel.get('Type', '').endswith('/hyperlink') or not is_http:
                            has_unsafe_ext = True
                        continue
                    if not target or target.startswith(('#', 'http://', 'https://', 'mailto:')):
                        continue
                    resolved = _resolve_rel_target(name, target)
                    if resolved not in self.names:
                        ooxml_issues.append(f'{name} 存在失效内部引用: {target} -> {resolved}')
                continue

            # XML parts: check local paths, tracking, comments, revisions, bookmarks
            if LOCAL_PATH_RE.search(raw_bytes.decode('utf-8', 'ignore')):
                local_path_parts.append(name)

            # Single traversal over XML elements for revision/comment/tracking counts
            part_revs = 0
            part_comments = 0
            part_tracking = False
            is_doc_xml = name == 'word/document.xml'
            is_story_xml = bool(re.fullmatch(r'word/(document|header\d*|footer\d*)\.xml', name))
            b_starts: list[str | None] = []
            b_ends: list[str | None] = []

            for el in root.iter():
                tag = el.tag
                if not isinstance(tag, str):
                    continue
                if tag.startswith(W):
                    local = tag[len(W):]
                else:
                    local = tag.rsplit('}', 1)[-1]

                if local == 'comment':
                    part_comments += 1
                    part_tracking = True
                elif local in ('ins', 'del', 'moveFrom', 'moveTo'):
                    part_revs += 1
                    part_tracking = True
                    if is_story_xml and local in ('ins', 'del'):
                        if not el.get(W + 'id') or not el.get(W + 'author'):
                            ooxml_issues.append(f'{name} 修订节点 <w:{local}> 缺少 id 或 author')
                        if local == 'del' and any(True for _ in el.iter(W + 't')):
                            ooxml_issues.append(f'{name} 中 <w:del> 误用了 <w:t>（应为 <w:delText>）')
                elif 'PrChange' in local:
                    part_tracking = True

                if is_doc_xml:
                    if local == 'bookmarkStart':
                        b_starts.append(el.get(W + 'id'))
                    elif local == 'bookmarkEnd':
                        b_ends.append(el.get(W + 'id'))

                if is_story_xml and local in ('commentRangeStart', 'commentRangeEnd', 'commentReference'):
                    cid = el.get(W + 'id')
                    if cid not in comment_ids:
                        ooxml_issues.append(f'{name} 引用了不存在的批注 ID {cid}')

            if is_doc_xml and sorted(str(x) for x in b_starts) != sorted(str(x) for x in b_ends):
                ooxml_issues.append('word/document.xml 书签起止 ID 不配对')

            revisions += part_revs
            comments += part_comments
            if part_tracking:
                has_tracking = True

        self._archive_scan = {
            'oversized': False,
            'ooxml_issues': sorted(set(ooxml_issues)),
            'has_embedded_objects': has_embedded,
            'has_unsafe_external_links': has_unsafe_ext,
            'revisions': revisions,
            'comments': comments,
            'has_tracking': has_tracking,
            'local_path_parts': local_path_parts,
        }
        return self._archive_scan


def ensure_context(target: Path | str | bytes | bytearray | DocxContext, ctx: DocxContext | None = None) -> DocxContext:
    """Return an existing ``DocxContext`` or construct a fresh one."""
    if ctx is not None:
        return ctx
    if isinstance(target, DocxContext):
        return target
    return DocxContext(target)
