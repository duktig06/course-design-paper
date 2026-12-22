"""Independent read-only manuscript check for any .docx or .md/.txt paper:
scholarly prose & anti-cliche flags, Chinese-English typography hygiene,
terminology consistency, figure/table sequence & forward-reference audit, and submission hygiene."""
import argparse
from collections import Counter, defaultdict
import json
from pathlib import Path
import re

from citation_tokens import is_toc_style as _is_toc_style

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
MAX_ARCHIVE_BYTES = 250_000_000

PROSE_RULES = [
    (
        '空泛套话',
        re.compile(
            r'随着.{0,14}(?:快速发展|蓬勃发展|飞速发展|迅猛发展|日新月异|不断进步)'
            r'|在当今(?:数字化|信息化|大数据|人工智能|互联网)时代'
            r'|在.{0,12}大背景下'
            r'|已成为.{0,12}(?:关注|研究)的?热点'
            r'|本[章节]将从以下.{0,8}(?:方面|维度|角度)展开'
            r'|众所周知|显而易见的是|不容忽视的是|不可否认|毋庸置疑|不难发现'
            r'|总而言之[，,]?\s*综上所述'
            r'|为.{0,14}奠定了(?:坚实|良好)?基础'
            r'|具有(?:深远|重要)的?(?:理论|实践|现实)(?:价值|意义)'
            r'|呈现出.{0,10}(?:良好态势|蓬勃趋势)'
            r'|起到.{0,8}关键作用'
        ),
    ),
    ('非学术套词', re.compile(r'赋能|抓手|生态闭环|降本增效|全链路赋能|弯道超车|重塑格局|引领行业|深刻改变了|极大(?:地)?促进了')),
    ('过强断言', re.compile(r'首次提出|完美解决|彻底解决|绝对安全|绝对可靠|全部通过|显著提升|显著提高|大幅提升|极大提升|远优于|无懈可击|填补了.{0,10}空白')),
    ('口语或主观表述', re.compile(r'很不错|挺好的|非常方便|超级|搞定|大概就是|我觉得|我认为')),
    ('模板递进句式', re.compile(r'不仅[^。！？\n]{2,24}而且[^。！？\n]{2,24}(?:更|还)')),
]
AI_TRANSITIONS = re.compile(r'综上所述|值得注意的是|与此同时|总而言之|由此可见|显而易见|值得一提的是|换言之|此外[，,]|总体而言|可以看出[，,]')
META_LEAK_RE = re.compile(
    r'\[证据[^\]]*\]|证据编号|对应评分项|评分表第\s*\d|【本节小结】|【AI辅助|（(?:来源|依据)[:：]'
    r'|[✅❌⚠️✨📌🔍🚀💡📊📝]'
)
MD_LEAK_RE = re.compile(r'\*\*[^*\n]{2,30}\*\*|(?<!`)`[^`\n]{2,30}`(?!`)|^#{1,4}\s+\S')
BOLD_LEAD_LIST_RE = re.compile(r'^(?:[（(]?[一二三四五六七八九十\d]+[）).、]|首先|其次|再次|最后|第一|第二|第三|第四)[^。！？\n]{0,16}[:：]')

VARIANT_PAIRS = [
    ('登录', '登陆', '系统账号接入应统一用“登录”，勿与“登陆”混用'),
    ('作为', '做为', '规范用法应为“作为”，避免“做为”'),
    ('其他', '其它', '建议全文统一使用“其他”'),
    ('账号', '帐号', '建议全文统一使用“账号”'),
    ('像素', '象素', '规范术语应为“像素”'),
]
PLACEHOLDER_RE = re.compile(r'【写作提示】|【示例说明】|【待替换|【待插入|［在此填写|关键词一；关键词二|XXX{2,}|待填写|待替换|待补充|待核实|\{ref\}|\[TODO\]|\bTODO\b')
REF_HEAD_RE = re.compile(
    r'^(?:第?[0-9一二三四五六七八九十]+[章.、．\s　]*)?'
    r'(?:参考文献|references?|附录.*|致\s*谢.*|acknowledg(?:e)?ments?.*|appendix.*|.*(?:评审表|验收表|评定表|成绩评定))\s*$',
    re.I,
)
STRUCTURAL_EN_HEADS = {'ABSTRACT', 'KEY WORDS', 'KEYWORDS', 'CONTENTS', 'REFERENCES', 'APPENDIX', 'ACKNOWLEDGEMENTS', 'ACKNOWLEDGMENT'}
EN_STOPWORDS = {
    'the', 'and', 'for', 'with', 'from', 'that', 'this', 'are', 'was', 'were', 'not', 'can', 'has', 'have',
    'fig', 'tab', 'ref', 'http', 'https', 'www', 'com', 'org', 'edu', 'but', 'our', 'all', 'any', 'new',
    'two', 'one', 'use', 'used', 'using', 'via', 'per', 'may', 'its', 'into', 'over', 'such', 'than', 'then',
}


def _load_doc(path, *, ctx=None):
    """Return list of dicts {index, text, style, is_heading, is_empty, in_scope} plus docx-only metadata."""
    ext = path.suffix.lower()
    meta = {}
    paras = []
    if ext == '.docx':
        from cdp.context import ensure_context
        from docx.oxml.ns import qn

        context = ensure_context(path, ctx)
        if context.oversized:
            raise ValueError('文件过大，请分段核对')
        scan = context.archive_scan
        meta['revisions'] = scan['revisions']
        meta['comments'] = scan['comments']
        meta['local_paths'] = list(scan['local_path_parts'])

        doc = context.document
        meta['author'] = doc.core_properties.author or ''
        meta['last_modified_by'] = doc.core_properties.last_modified_by or ''
        meta['table_placeholders'] = []
        for t_idx, tbl in enumerate(context.tables, 1):
            seen_tc = set()
            for row in tbl.rows:
                for cell in row.cells:
                    if id(cell._tc) in seen_tc:
                        continue
                    seen_tc.add(id(cell._tc))
                    ctext = cell.text.strip()
                    if ctext and PLACEHOLDER_RE.search(ctext):
                        meta['table_placeholders'].append(f'表{t_idx}: {ctext[:60]}')
        from quality import is_code_paragraph

        has_report_body = 'ReportBody' in context.style_names_set
        has_body_h1 = any(
            context.style_name(p) == 'Heading 1' and re.sub(r'\s+', '', context.para_text(p)) not in ('摘要', 'Abstract', '参考文献')
            for p in context.paragraphs
        )
        started = not (has_report_body or has_body_h1)
        in_toc_field = False

        for i, p in enumerate(context.paragraphs, 1):
            sname = context.style_name(p)
            ptxt = context.para_text(p)
            instrs = ' '.join(p._p.xpath('.//w:instrText/text()'))
            if re.search(r'\bTOC\b', instrs):
                in_toc_field = True
            has_sect_break = bool(p._p.xpath('./w:pPr/w:sectPr'))
            if in_toc_field:
                if any(fc.get(qn('w:fldCharType')) == 'end' for fc in p._p.xpath('.//w:fldChar')) and not _is_toc_style(sname):
                    in_toc_field = False
                if _is_toc_style(sname) or '\t' in ptxt or re.search(r'\bPAGEREF\b|\bTOC\b', instrs):
                    if has_sect_break:
                        in_toc_field = False
                    continue
            if _is_toc_style(sname) or is_code_paragraph(p, sname):
                continue

            txt_compact = re.sub(r'\s+', '', ptxt)
            is_head = sname.startswith('Heading') or bool(p._p.xpath('./w:pPr/w:outlineLvl'))
            if not started and sname == 'Heading 1' and txt_compact not in ('摘要', 'Abstract'):
                started = True

            in_scope = started and (
                not has_report_body
                or is_head
                or sname == 'ReportBody'
                or bool(re.match(r'^(?:图|表)\s*\d+', ptxt.strip()))
            )
            partial_bold = False
            if in_scope and not is_head and ptxt.strip():
                bold_chars = sum(len(r.text.strip()) for r in p.runs if r.text.strip() and r.bold)
                total_chars = sum(len(r.text.strip()) for r in p.runs if r.text.strip())
                partial_bold = 0 < bold_chars < total_chars
            paras.append(dict(
                index=i,
                text=ptxt,
                style=sname,
                is_heading=is_head,
                is_empty=not ptxt.strip(),
                in_scope=in_scope,
                partial_bold=partial_bold,
                is_docx=True,
            ))
    else:
        in_code = False
        for i, line in enumerate(path.read_text('utf-8-sig').splitlines(), 1):
            s = line.strip()
            if s.startswith('```'):
                in_code = not in_code
                continue
            if in_code:
                continue
            is_head = s.startswith('#')
            text = re.sub(r'^#+\s*', '', line) if is_head else line
            paras.append(dict(index=i, text=text, style='Heading' if is_head else 'Normal', is_heading=is_head, is_empty=not s, in_scope=True))
    return paras, meta


FILE_EXT_OR_IDENT_RE = re.compile(
    r'(?:[\w./\\-]+)?\.(?:html?|png|jpe?g|gif|webp|svg|css|scss|js|jsx|ts|tsx|py|json|ya?ml|toml|xml|csv|tsv|md|txt|pdf|docx?|xlsx?|db|sqlite3?|sql|sh|log|env|zip|tar|gz|c|cpp|h|java|go|rs)\b'
    r'|\b[a-z][a-z0-9]*(?:_[a-z0-9]+)+\b',
    re.I,
)


def _strip_urls_and_code(text):
    return re.sub(r'`[^`]+`|https?://\S+', '', text)


def _strip_filenames_and_code(text):
    return FILE_EXT_OR_IDENT_RE.sub(' ', _strip_urls_and_code(text))


def _match_caption(label, text):
    """Match genuine standalone figure/table captions while avoiding body sentences starting with 图1/表1."""
    if len(text) > 80 or re.search(r'[。！？；;，,]$', text):
        return None
    m = re.match(rf'^{label}\s*(\d+(?:[-.]\d+)?)(?:[\s　:：.、]+(.+))?$', text)
    if not m:
        return None
    rest = (m.group(2) or '').strip()
    if re.match(r'^(?:所示|如图|见表|显示|展示|给出|对比|列出了|表明|可知)', rest):
        return None
    return m.group(1)


STAT_CONTEXT_RE = re.compile(
    r'(?:p\s*[<≤=]\s*0?\.\d+|置信区间|t\s*检验|F\s*检验|卡方检验|方差分析|ANOVA|Wilcoxon|Mann-Whitney|显著性水平|表\s*\d|图\s*\d)',
    re.I,
)


def _load_lint_config(doc_path: Path) -> dict:
    """Load optional .cdp-lint.json from the manuscript folder or current working directory."""
    for cand in (doc_path.resolve().parent / '.cdp-lint.json', Path.cwd() / '.cdp-lint.json'):
        if cand.is_file():
            try:
                cfg = json.loads(cand.read_text('utf-8-sig'))
                if isinstance(cfg, dict):
                    return cfg
            except Exception:
                pass
    return {}


def check_manuscript(path, terms=None, lint_config=None, *, ctx=None):
    path = Path(path)
    cfg = lint_config if isinstance(lint_config, dict) else _load_lint_config(path)
    disabled_rules = set(cfg.get('disable', []))
    whitelist = [w for w in cfg.get('whitelist', []) if isinstance(w, str) and w]
    paras, meta = _load_doc(path, ctx=ctx)
    prose_flags = []
    typography_issues = []
    consistency_flags = []
    exhibit_issues = []
    hygiene_issues = []

    in_backmatter = False
    empty_streak = 0
    non_empty_body = 0
    transition_hits = Counter()
    tech_keys = set()
    tech_variants = defaultdict(Counter)
    body_text_before = []
    fig_caps = []
    tab_caps = []
    word_units = 0
    list_lead_streak = 0
    partial_bold_paras = []

    for p in paras:
        raw_text = p['text']
        text = raw_text.strip()
        idx = p['index']

        # Whole-document placeholder check (including cover & declarations)
        if text and PLACEHOLDER_RE.search(text):
            hygiene_issues.append(dict(paragraph=idx, kind='占位符残留', detail=text[:80]))

        if not p['in_scope']:
            continue

        if p['is_empty']:
            if not in_backmatter:
                empty_streak += 1
                if empty_streak == 2:
                    typography_issues.append(dict(paragraph=idx, kind='空行排版', detail='发现连续空行，应改用段间距或分页符控制版面'))
            continue
        empty_streak = 0

        if text.upper() in STRUCTURAL_EN_HEADS:
            continue

        if p['is_heading'] or REF_HEAD_RE.match(text):
            if REF_HEAD_RE.match(text):
                in_backmatter = True
            if p['is_heading'] and re.search(r'[。；：，、？！.,:;]$', text):
                typography_issues.append(dict(paragraph=idx, kind='标题尾标点', detail=text[:80]))
            continue

        if in_backmatter:
            continue

        fig_num = _match_caption('图', text)
        if fig_num is not None:
            fig_caps.append((idx, fig_num, text))
            ref_rx = re.compile(r'图\s*' + re.escape(fig_num) + r'(?!\d)')
            if not any(ref_rx.search(prev) for prev in body_text_before):
                exhibit_issues.append(dict(paragraph=idx, kind='图缺前文引用', detail=f'图{fig_num} 未在出现前被正文引用'))
            elif len(body_text_before) >= 2 and ref_rx.search(body_text_before[-1]) and ref_rx.search(body_text_before[-2]):
                exhibit_issues.append(dict(
                    paragraph=idx,
                    kind='重复引导同一图表',
                    detail=f'图{fig_num} 前连续两段均提及该图，建议省略冗余 lead 句',
                ))
            continue

        tab_num = _match_caption('表', text)
        if tab_num is not None:
            tab_caps.append((idx, tab_num, text))
            ref_rx = re.compile(r'表\s*' + re.escape(tab_num) + r'(?!\d)')
            if not any(ref_rx.search(prev) for prev in body_text_before):
                exhibit_issues.append(dict(paragraph=idx, kind='表缺前文引用', detail=f'表{tab_num} 未在出现前被正文引用'))
            elif len(body_text_before) >= 2 and ref_rx.search(body_text_before[-1]) and ref_rx.search(body_text_before[-2]):
                exhibit_issues.append(dict(
                    paragraph=idx,
                    kind='重复引导同一图表',
                    detail=f'表{tab_num} 前连续两段均提及该表，建议省略冗余 lead 句',
                ))
            continue

        body_text_before.append(text)
        non_empty_body += 1
        clean = _strip_urls_and_code(text)
        word_units += len(re.findall(r'[\u3400-\u9fff]|[A-Za-z0-9]+', clean))

        for label, rx in PROSE_RULES:
            if label in disabled_rules:
                continue
            m = rx.search(clean)
            if m:
                matched = m.group(0)
                if any(w in matched or w in clean for w in whitelist):
                    continue
                if '显著' in matched and STAT_CONTEXT_RE.search(clean):
                    continue
                prose_flags.append(dict(paragraph=idx, kind=label, severity='style_hint', match=matched, excerpt=clean[:80]))
        for tm_hit in AI_TRANSITIONS.findall(clean):
            transition_hits[tm_hit.rstrip('，,')] += 1

        if META_LEAK_RE.search(text):
            hygiene_issues.append(dict(paragraph=idx, kind='过程元信息泄漏', detail=text[:80]))
        if p.get('is_docx') and MD_LEAK_RE.search(text):
            hygiene_issues.append(dict(paragraph=idx, kind='Markdown标记残留', detail=text[:80]))
        if p.get('partial_bold') and not re.match(r'^(?:摘\s*要|内容摘要|关键词|Key\s*words|Abstract|注[:：])', text, re.I):
            partial_bold_paras.append(idx)
        if BOLD_LEAD_LIST_RE.match(text):
            list_lead_streak += 1
            if list_lead_streak == 3:
                prose_flags.append(dict(
                    paragraph=idx,
                    kind='机械清单体倾向',
                    match=text[:24],
                    detail='连续 3 段以上使用“序号/首先其次+冒号”列举，建议整合为连贯学术段落以降低模板感',
                ))
        else:
            list_lead_streak = 0

        if re.match(r'^(?: {2,}|　{2,}|\t+)\S', raw_text):
            typography_issues.append(dict(paragraph=idx, kind='手工空格缩进', detail='段落开头使用空格或制表符缩进，应改为样式首行缩进'))
        if re.search(r'[\u4e00-\u9fff]\s*[,;:?!]\s*[\u4e00-\u9fff]', clean):
            typography_issues.append(dict(paragraph=idx, kind='中文混用半角标点', detail=clean[:80]))
        if re.search(r'[\u4e00-\u9fff]\.[\u4e00-\u9fff]', clean):
            typography_issues.append(dict(paragraph=idx, kind='中文误用半角句点', detail=clean[:80]))
        if re.search(r'（[^（）()]{1,40}\)|\([^（）()]{1,40}）', clean):
            typography_issues.append(dict(paragraph=idx, kind='中英文括号不匹配', detail=clean[:80]))
        if re.search(r'[，。、；：！？]{2}', clean):
            typography_issues.append(dict(paragraph=idx, kind='重复中文标点', detail=clean[:80]))
        if re.search(r'[０-９Ａ-Ｚａ-ｚ]', clean):
            typography_issues.append(dict(paragraph=idx, kind='正文含全角字母数字', detail=clean[:80]))
        if re.search(r'"[\u4e00-\u9fff][^"\n]{0,40}"', clean):
            typography_issues.append(dict(paragraph=idx, kind='中文使用直引号', detail='中文语境建议使用全角弯引号“...”而非英文直引号 "..."'))

        term_clean = _strip_filenames_and_code(text)
        for tok in re.findall(r'\b[A-Za-z][A-Za-z0-9]{1,}\b', term_clean):
            low = tok.lower()
            if low in EN_STOPWORDS or len(tok) < 3:
                continue
            has_internal_upper = any(c.isupper() for c in tok[1:]) and not tok.isupper()
            is_short_acronym = tok.isupper() and 3 <= len(tok) <= 5
            if has_internal_upper or is_short_acronym:
                tech_keys.add(low)

    # Collect casing variants ONCE for identified technical tokens/acronyms (excluding filenames/code identifiers)
    for text in body_text_before:
        for tok in re.findall(r'\b[A-Za-z][A-Za-z0-9]{2,}\b', _strip_filenames_and_code(text)):
            low = tok.lower()
            if low in tech_keys:
                tech_variants[low][tok] += 1

    for low, counts in sorted(tech_variants.items()):
        if len(counts) > 1:
            consistency_flags.append(dict(kind='术语大小写不一致', variants=dict(counts)))

    full_body = '\n'.join(body_text_before)
    for good, bad, msg in VARIANT_PAIRS:
        if bad in full_body:
            consistency_flags.append(dict(kind='用词规范/变体混用', found=bad, suggested=good, detail=msg))

    if terms:
        for forb in terms.get('forbidden', []):
            if forb and forb in full_body:
                consistency_flags.append(dict(kind='禁用术语出现', term=forb))
        for locked in terms.get('locked', []):
            if locked and locked.lower() in full_body.lower() and locked not in full_body:
                consistency_flags.append(dict(kind='锁定术语形态偏移', expected=locked))

    total_transitions = sum(transition_hits.values())
    if total_transitions >= 4 and non_empty_body > 0 and total_transitions / max(non_empty_body, 1) > 0.25:
        prose_flags.append(dict(
            paragraph=0,
            kind='模板化过渡词偏密',
            counts=dict(transition_hits),
            detail=f'正文 {non_empty_body} 段出现 {total_transitions} 次常见总结/转折套词，建议用具体因果或数据关系衔接',
        ))

    if len(partial_bold_paras) >= 3:
        prose_flags.append(dict(
            paragraph=partial_bold_paras[0],
            kind='正文异常局部加粗',
            detail=f'共有 {len(partial_bold_paras)} 个普通正文段落含局部加粗（如第 {partial_bold_paras[:5]} 段），中文学术正文通常不应随意局部加粗',
        ))

    for label, caps in (('图', fig_caps), ('表', tab_caps)):
        simple_nums = [(idx, int(num)) for idx, num, _ in caps if num.isdigit()]
        if simple_nums:
            seen_nums = set()
            expected = 1
            for idx, n in simple_nums:
                if n in seen_nums:
                    exhibit_issues.append(dict(paragraph=idx, kind=f'{label}编号重复', detail=f'{label}{n} 重复出现'))
                elif n != expected:
                    exhibit_issues.append(dict(paragraph=idx, kind=f'{label}编号跳号', detail=f'期望 {label}{expected}，实际为 {label}{n}'))
                    expected = n + 1
                else:
                    expected += 1
                seen_nums.add(n)

    for tp in meta.get('table_placeholders', []):
        hygiene_issues.append(dict(paragraph=0, kind='占位符残留', detail=tp))
    if meta.get('revisions'):
        hygiene_issues.append(dict(paragraph=0, kind='残留修订痕迹', detail=f'文档含 {meta["revisions"]} 处未处理修订，定稿提交前请核对'))
    if meta.get('comments'):
        hygiene_issues.append(dict(paragraph=0, kind='残留批注', detail=f'文档含 {meta["comments"]} 条批注，定稿提交前请核对'))
    if meta.get('author') or meta.get('last_modified_by'):
        hygiene_issues.append(dict(paragraph=0, kind='作者元数据非空', detail=f'author={meta["author"]!r}, last_modified_by={meta["last_modified_by"]!r}'))
    for lp in meta.get('local_paths', []):
        hygiene_issues.append(dict(paragraph=0, kind='疑似本地路径泄露', detail=lp))

    return dict(
        file=str(path),
        stats=dict(
            body_paragraphs=non_empty_body,
            estimated_units=word_units,
            figures=len(fig_caps),
            tables=len(tab_caps),
        ),
        severity_breakdown=dict(
            error=len([x for x in hygiene_issues if x.get('kind') in ('占位符残留', '过程元信息泄漏', 'Markdown标记残留')]),
            warning=len(exhibit_issues) + len(consistency_flags) + len(typography_issues) + len([x for x in hygiene_issues if x.get('kind') not in ('占位符残留', '过程元信息泄漏', 'Markdown标记残留')]),
            style_hint=len(prose_flags),
        ),
        prose_flags=prose_flags,
        typography_issues=typography_issues,
        consistency_flags=consistency_flags,
        exhibit_issues=exhibit_issues,
        hygiene_issues=hygiene_issues,
        summary_counts=dict(
            prose=len(prose_flags),
            typography=len(typography_issues),
            consistency=len(consistency_flags),
            exhibits=len(exhibit_issues),
            hygiene=len(hygiene_issues),
        ),
    )


if __name__ == '__main__':
    ap = argparse.ArgumentParser()
    ap.add_argument('file', type=Path)
    ap.add_argument('--terms', type=Path, help='Optional JSON {"locked":[...],"forbidden":[...]}')
    ap.add_argument('--summary', action='store_true', help='Show compact counts and top issues only')
    a = ap.parse_args()
    terms_data = json.loads(a.terms.read_text('utf-8-sig')) if a.terms else None
    res = check_manuscript(a.file, terms_data)
    if a.summary:
        for k in ('prose_flags', 'typography_issues', 'consistency_flags', 'exhibit_issues', 'hygiene_issues'):
            res[k] = res[k][:5]
    print(json.dumps(res, ensure_ascii=False, indent=None if a.summary else 2))
