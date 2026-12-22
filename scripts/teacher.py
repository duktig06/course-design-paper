"""Resolve one task's teacher rules. Never persist them in the skill or the Word file."""
import argparse
import json
import math
import re
from pathlib import Path

from docx import Document
from docx.oxml.ns import qn
from docx.shared import Pt

RANGES = {
    'words', 'body_pages', 'physical_pages', 'references', 'figures', 'tables',
    'abstract_words', 'abstract_en_words', 'keywords', 'foreign_references',
    'title_chars', 'footnotes',
}
FLAGS = {'cover', 'toc', 'show_total', 'abstract', 'appendix', 'body_title'}
STYLES = {
    'body', 'h1', 'h2', 'h3', 'title', 'caption',
    'toc_title', 'toc_l1', 'toc_l2', 'toc_l3',
    'table_header', 'table_cell', 'table_note',
    'abstract_title', 'abstract_en_title', 'reference', 'code',
}
OPTIONS = RANGES | FLAGS | STYLES | {
    'toc_depth', 'table_style', 'margins', 'chapters', 'required', 'forbidden', 'score_total',
    'header', 'abstract_layout', 'abstract_page_num', 'toc_page_num',
    'abstract_heading', 'abstract_en_heading', 'keywords_layout',
    'appendix_numbering', 'footnote_fmt', 'footnote_restart', 'require_front_pages',
    'cover_fields',
}
ALIGN = {'left': 0, 'center': 1, 'right': 2, 'justify': 3}
STYLE_KEYS = {'cn', 'latin', 'pt', 'bold', 'align', 'before', 'after', 'indent', 'exact', 'multiple'}
CODE_STYLE_KEYS = STYLE_KEYS | {'bg_color', 'border_color', 'max_line_chars'}
HEADER_KEYS = {'text', 'cn', 'latin', 'pt', 'bold', 'align', 'border_bottom', 'scope'}


def need(test, message):
    if not test:
        raise ValueError(message)


def string(x):
    return isinstance(x, str) and bool(x.strip())


def number(x):
    return type(x) in (float, int) and math.isfinite(x) and x >= 0


def layout_sections(d, opts):
    has_cover = opts.get('cover', True)
    has_front = bool(d.get('front_pages')) if d else False
    has_abs = bool(d.get('abstract')) if d else False
    abs_sep = opts.get('abstract_layout', 'inline') == 'separate' and has_abs
    has_toc = opts.get('toc', True)
    toc_pnum = opts.get('toc_page_num', 'none')
    toc_sep = has_toc and (abs_sep or toc_pnum in ('roman_restart', 'roman_continue', 'lower_roman_restart', 'lower_roman_continue'))
    sections = []
    if has_cover or has_front or (has_toc and not toc_sep):
        sections.append('front' if (has_cover or has_front or not has_toc) else 'toc')
    if abs_sep:
        sections.append('abstract')
    if toc_sep:
        sections.append('toc')
    body_index = len(sections)
    sections.append('body')
    return sections, body_index


def normalize_header(v):
    if isinstance(v, str):
        need(string(v), '页眉文字不能为空')
        return dict(text=v.strip(), cn='宋体', latin='Times New Roman', pt=9, bold=False, align='center', border_bottom=True, scope='body')
    need(isinstance(v, dict) and v and not set(v) - HEADER_KEYS, 'header 含未支持的字段')
    need(string(v.get('text')), 'header.text 需为非空文字')
    out = dict(text=v['text'].strip(), cn='宋体', latin='Times New Roman', pt=9, bold=False, align='center', border_bottom=True, scope='body')
    for k, val in v.items():
        if k == 'text':
            continue
        if k in ('cn', 'latin'):
            need(string(val), 'header.' + k + ' 需为字体名')
        elif k == 'pt':
            need(number(val) and val > 0, 'header.pt 需为正数')
        elif k in ('bold', 'border_bottom'):
            need(type(val) is bool, 'header.' + k + ' 需为布尔值')
        elif k == 'align':
            need(val in ALIGN, 'header.align 无效')
        elif k == 'scope':
            need(val in ('body', 'all_numbered'), 'header.scope 仅支持 body 或 all_numbered')
        out[k] = val
    return out


def _validate_rule_entry(k, v):
    need(k in OPTIONS, '生成器不支持 ' + k + '，请使用模板副本或专用脚本并核查')
    if k == 'header':
        v = normalize_header(v)
    if k in FLAGS:
        need(type(v) is bool, k + ' 需为布尔值')
    if k in RANGES:
        need(
            isinstance(v, list)
            and len(v) == 2
            and any(x is not None for x in v)
            and all(x is None or (type(x) is int and x >= 0) for x in v)
            and (None in v or v[0] <= v[1]),
            '范围有误 ' + k,
        )
    if k == 'table_style':
        need(v in ('three', 'grid', 'none'), '表格样式不支持')
    if k == 'toc_depth':
        need(type(v) is int and 1 <= v <= 3, '目录层级须在1到3内')
    if k == 'margins':
        need(
            isinstance(v, list)
            and len(v) == 4
            and all(number(x) and x > 0 for x in v)
            and sum(v[:2]) < 29.7
            and sum(v[2:]) < 21,
            '页边距设置有误',
        )
    if k in ('chapters', 'required', 'forbidden', 'require_front_pages'):
        need(isinstance(v, list) and v and all(string(x) for x in v), k + ' 需为文字列表')
    if k == 'score_total':
        need(number(v), '分值总额无效')
    if k == 'abstract_layout':
        need(v in ('inline', 'separate'), 'abstract_layout 仅支持 inline 或 separate')
    if k == 'abstract_page_num':
        need(v in ('none', 'roman', 'lower_roman'), 'abstract_page_num 仅支持 none/roman/lower_roman')
    if k == 'toc_page_num':
        need(
            v in ('none', 'roman_restart', 'roman_continue', 'lower_roman_restart', 'lower_roman_continue'),
            'toc_page_num 仅支持 none/roman_restart/roman_continue/lower_roman_restart/lower_roman_continue',
        )
    if k in ('abstract_heading', 'abstract_en_heading'):
        need(string(v), k + ' 需为非空文字')
    if k == 'keywords_layout':
        need(v in ('inline', 'block'), 'keywords_layout 仅支持 inline 或 block')
    if k == 'appendix_numbering':
        need(v in ('continuous', 'prefix', 'alpha'), 'appendix_numbering 仅支持 continuous/prefix/alpha')
    if k == 'footnote_fmt':
        need(v in ('decimal', 'circled'), 'footnote_fmt 仅支持 decimal 或 circled')
    if k == 'footnote_restart':
        need(v in ('eachPage', 'continuous'), 'footnote_restart 仅支持 eachPage 或 continuous')
    if k == 'cover_fields':
        need(isinstance(v, list) and len(v) > 0, 'cover_fields 需为非空字段定义列表')
        for item in v:
            if isinstance(item, list):
                need(2 <= len(item) <= 3 and isinstance(item[0], str) and isinstance(item[1], str), 'cover_fields 数组项须为 [label, key] 或 [label, key, default]')
            elif isinstance(item, dict):
                need(isinstance(item.get('label'), str) and (isinstance(item.get('key'), str) or 'value' in item), 'cover_fields 对象项须含 label 及 key/value')
            else:
                need(False, 'cover_fields 项格式无效')
    if k in STYLES:
        allowed_keys = CODE_STYLE_KEYS if k == 'code' else STYLE_KEYS
        need(isinstance(v, dict) and v and not set(v) - allowed_keys, k + ' 含未支持的格式')
        need(not ('multiple' in v and 'exact' in v), '倍数和固定行距不能并用')
        for key, x in v.items():
            if key in ('bg_color', 'border_color'):
                ok = x is None or (isinstance(x, str) and bool(re.fullmatch(r'#?[0-9A-Fa-f]{6}', x.strip())))
            elif key == 'max_line_chars':
                ok = type(x) is int and 20 <= x <= 200
            else:
                ok = (
                    string(x) if key in ('cn', 'latin')
                    else type(x) is bool if key == 'bold'
                    else x in ALIGN if key == 'align'
                    else number(x) and (key in ('indent', 'before', 'after') or x > 0)
                )
            need(ok, '样式值无效 ' + k + '.' + key)
    return v


def merge_rules(base_rules, child_rules):
    """Deep-merge child rule overrides on top of inherited preset rules."""
    merged = dict(base_rules)
    for k, v in child_rules.items():
        if k in STYLES and isinstance(merged.get(k), dict) and isinstance(v, dict):
            st = dict(merged[k])
            if 'exact' in v:
                st.pop('multiple', None)
            elif 'multiple' in v:
                st.pop('exact', None)
            st.update(v)
            merged[k] = st
        else:
            merged[k] = v
    if child_rules.get('toc') is False:
        if 'toc_depth' not in child_rules:
            merged.pop('toc_depth', None)
        if 'toc_page_num' not in child_rules:
            merged.pop('toc_page_num', None)
    if child_rules.get('abstract') is False:
        for ak in ('abstract_words', 'abstract_en_words', 'keywords', 'abstract_layout', 'abstract_page_num'):
            if ak not in child_rules:
                merged.pop(ak, None)
    return merged


def resolve(d):
    need('hutb' not in d, '旧版校版字段 hutb 已升级为格式预设，请使用 init_draft.py --preset hutb-thesis 或 teacher.rules 配置')
    if d.get('profile') != 'teacher':
        need('teacher' not in d, '本次教师规则必须使用 teacher 配置')
        return {}
    need(
        not set(d).intersection({'toc', 'toc_depth', 'show_total', 'margins', 'body_target', 'target_reason'}),
        '请把篇幅、目录、页边距等统一写在 teacher.rules 中，避免重复设置',
    )
    spec = d.get('teacher', {})
    need(
        isinstance(spec, dict) and not set(spec) - {'rules', 'criteria', 'unresolved', 'decisions', 'spec_meta', 'extends'},
        'teacher 含未支持字段，请按原模板处理',
    )
    if 'spec_meta' in spec:
        need(isinstance(spec['spec_meta'], dict), 'teacher.spec_meta 需为对象')
    need(isinstance(spec.get('rules'), list) and isinstance(spec.get('criteria'), list), '缺少规则或验收清单')
    need(spec['criteria'], '请记录评分项，未给评分表时请记录任务书验收项')
    need(not spec.get('unresolved'), '还有未解决的关键冲突或未读资料，请先处理')

    inherited = {}
    extends = spec.get('extends')
    if extends is not None:
        ext_list = [extends] if isinstance(extends, str) else list(extends) if isinstance(extends, list) else None
        need(bool(ext_list) and all(string(x) for x in ext_list), 'teacher.extends 需为预设 ID 字符串或非空数组')
        import presets as _presets
        for pid in ext_list:
            preset_obj = _presets.get_preset(pid.strip())
            layer = {}
            for pr in preset_obj['rules']:
                for pk, pv in pr['set'].items():
                    layer[pk] = _validate_rule_entry(pk, pv)
            inherited = merge_rules(inherited, layer)

    child = {}
    for rule in spec['rules']:
        need(
            set(rule) == {'source', 'set'} and string(rule['source']) and isinstance(rule['set'], dict) and rule['set'],
            '每组规则需注明来源和设置',
        )
        for k, v in rule['set'].items():
            v = _validate_rule_entry(k, v)
            need(k not in child or child[k] == v, '存在相互冲突的规则 ' + k + '，须核实依据')
            child[k] = v

    result = merge_rules(inherited, child) if inherited else child
    need(not set(result.get('required', [])) & set(result.get('forbidden', [])), '同一文字被要求同时包含和禁止')
    if result.get('abstract') is False:
        need(not any(result.get(k, [0])[0] for k in ('abstract_words', 'abstract_en_words', 'keywords')), '摘要要求矛盾')
    if result.get('abstract') is True:
        need(result.get('abstract_words', [None, None])[1] != 0, '摘要要求矛盾')
    if result.get('toc') is False:
        need('toc_depth' not in result, '禁用目录时请去掉目录层级')
        need(result.get('toc_page_num', 'none') == 'none', '禁用目录时请去掉目录页码配置')
    if result.get('abstract_page_num') in ('roman', 'lower_roman'):
        need(result.get('abstract_layout', 'inline') == 'separate', '摘要罗马页码需配合 abstract_layout=separate')
    if 'physical_pages' in result and 'body_pages' in result:
        cap = result['physical_pages'][1]
        minimum = (result['body_pages'][0] or 1) + int(result.get('cover', True)) + int(result.get('toc', True))
        need(cap is None or minimum <= cap, '总页数上限不足以容纳封面、目录和正文，请核对口径')
    for row in spec['criteria']:
        need(
            not set(row) - {'source', 'item', 'points', 'status', 'where', 'evidence'}
            and string(row.get('source'))
            and string(row.get('item')),
            '评分项须有明确要求和出处',
        )
        if 'points' in row:
            need(number(row['points']), '分值无效')
        need(row.get('status') in ('pending', 'verified', 'live'), '需标记评分项状态')
    if 'score_total' in result:
        total = sum(row.get('points', 0) for row in spec['criteria'])
        need(math.isclose(total, result['score_total'], abs_tol=1e-6), '评分子项合计与老师标注的满分不符')
    return result


def style(rules, role):
    base = dict(cn='宋体', latin='Times New Roman', pt=12, bold=False, align='justify', indent=0, before=0, after=0, multiple=1.5)
    if role == 'body':
        base.update(indent=24)
    elif role == 'caption':
        base.update(align='center', pt=10.5, before=3, after=3, multiple=1)
    elif role == 'title':
        base.update(align='center', pt=18, bold=True, before=12, after=12, multiple=1)
    elif role == 'toc_title':
        base.update(cn='黑体', align='center', pt=16, bold=False, before=6, after=6, multiple=1)
    elif role == 'toc_l1':
        base.update(cn='黑体', align='left', pt=14, bold=False, before=0, after=0, multiple=1.5)
    elif role == 'toc_l2':
        base.update(cn='宋体', align='left', pt=12, bold=False, before=0, after=0, multiple=1.5)
    elif role == 'toc_l3':
        base.update(cn='宋体', align='left', pt=12, bold=False, before=0, after=0, multiple=1.5)
    elif role == 'table_header':
        base.update(cn='黑体', align='center', pt=10.5, bold=False, before=3, after=3, multiple=1)
    elif role == 'table_cell':
        base.update(cn='宋体', align='left', pt=10.5, bold=False, before=3, after=3, multiple=1)
    elif role == 'table_note':
        base.update(cn='宋体', align='left', pt=10.5, bold=False, before=3, after=0, multiple=1)
    elif role == 'abstract_title':
        base.update(cn='黑体', align='center', pt=14, bold=True, before=0, after=0, multiple=1)
    elif role == 'abstract_en_title':
        base.update(cn='宋体', align='center', pt=14, bold=True, before=0, after=0, multiple=1)
    elif role == 'reference':
        base.update(cn='宋体', align='left', pt=12, bold=False, before=0, after=0, multiple=1.5)
    elif role == 'code':
        base.update(
            cn='宋体', latin='Consolas', pt=10, bold=False, align='left',
            indent=0, before=0, after=0, multiple=1.15,
            bg_color='F7F8FA', border_color='DCE1E8', max_line_chars=82,
        )
    else:
        a, b = {'h1': (12, 6), 'h2': (6, 0), 'h3': (3, 0)}[role]
        base.update(pt=14 if role == 'h1' else 12, bold=True, align='left', before=a, after=b)
    override = rules.get(role, {})
    if 'exact' in override:
        base.pop('multiple', None)
    elif 'multiple' in override:
        base.pop('exact', None)
    base.update(override)
    return base


def format_or_check(p, settings, errors=None, label=''):
    pf = p.paragraph_format
    attrs = dict(
        alignment=ALIGN[settings['align']],
        space_before=Pt(settings['before']),
        space_after=Pt(settings['after']),
        first_line_indent=Pt(settings['indent']),
        line_spacing=Pt(settings['exact']) if 'exact' in settings else settings['multiple'],
    )
    for k, v in attrs.items():
        if errors is None:
            setattr(pf, k, v)
        else:
            actual = getattr(pf, k)
            tolerance = 1 / 480 if k == 'line_spacing' and 'exact' not in settings else 318 if k != 'alignment' else 0
            if actual is None or abs(actual - v) > tolerance:
                errors.append(label + ' 段落格式不符 ' + k)
    for run in p.runs:
        if not run.text:
            continue
        if errors is None:
            run.font.name = settings['latin']
            rfonts = run._r.get_or_add_rPr().get_or_add_rFonts()
            for key in list(rfonts.attrib):
                if 'theme' in key.lower():
                    del rfonts.attrib[key]
            rfonts.set(qn('w:eastAsia'), settings['cn'])
            run.font.size = Pt(settings['pt'])
            run.bold = settings['bold']
        else:
            fonts = run._r.find(qn('w:rPr') + '/' + qn('w:rFonts'))
            has_theme = fonts is not None and any('theme' in key.lower() for key in fonts.attrib)
            if (
                fonts is None
                or has_theme
                or fonts.get(qn('w:eastAsia')) != settings['cn']
                or run.font.name != settings['latin']
                or run.font.size != Pt(settings['pt'])
                or run.bold != settings['bold']
            ):
                errors.append(label + ' 字体、字号或加粗不符')


def verify(d, rules, doc, errors, review, values=None):
    def norm(s):
        return re.sub(r'\s', '', s)

    lines = (
        []
        if doc is None
        else [norm(''.join(e.text or '' for e in p.iter(qn('w:t')))) for p in doc._element.iter(qn('w:p'))]
    )
    full = '\n'.join(lines)
    if doc is not None:
        for key, want in [('required', True), ('forbidden', False)]:
            for phrase in rules.get(key, []):
                if (norm(phrase) in full) != want:
                    errors.append(('缺少指定文字 ' if want else '含禁用文字 ') + phrase)
    if values is not None:
        for k in sorted(rules.keys() & RANGES):
            low, high = rules[k]
            v = values.get(k)
            if v is None:
                errors.append('缺少实际测量 ' + k)
            elif (low is not None and v < low) or (high is not None and v > high):
                source = '本次要求'
                label = {
                    'words': '有效正文字数', 'references': '文献数量', 'body_pages': '正文页数', 'physical_pages': '总页数',
                    'figures': '插图数', 'tables': '表格数', 'abstract_words': '摘要字数', 'abstract_en_words': '英文摘要词数',
                    'keywords': '关键词数', 'foreign_references': '外文文献数', 'title_chars': '题名字数', 'footnotes': '脚注数',
                }[k]
                expected = f'至少 {low}' if high is None else f'至多 {high}' if low is None else f'{low}～{high}'
                errors.append(f'{source}的{label}应为{expected}，实际 {v}')
        for k in ('chapters', 'abstract', 'appendix', 'cover', 'toc'):
            if k in rules and rules[k] != values.get(k):
                errors.append('与本次要求不符 ' + k)
        if 'require_front_pages' in rules and doc is not None:
            for fp_title in rules['require_front_pages']:
                if norm(fp_title) not in full:
                    errors.append('缺少前置页面 ' + fp_title)
    for row in d['teacher']['criteria']:
        label = row['item'] + '（' + row['source'] + '）'
        if row['status'] == 'live':
            review.append('需本人或现场核验 ' + label)
        elif row['status'] == 'pending' or not string(row.get('evidence')) or not string(row.get('where')):
            errors.append('评分或验收项缺证据 ' + label)
        elif doc is not None and norm(row['where']) not in full:
            errors.append('未在报告找到评分项对应文字 ' + label)
    spec_meta = d['teacher'].get('spec_meta')
    return dict(
        preset=(spec_meta or {}).get('preset'),
        spec_meta=spec_meta,
        effective_rules=rules,
        rules=d['teacher']['rules'],
        criteria=d['teacher']['criteria'],
        decisions=d['teacher'].get('decisions', []),
        measurements=values,
    )


if __name__ == '__main__':
    ap = argparse.ArgumentParser()
    ap.add_argument('draft', type=Path)
    ap.add_argument('--external', type=Path, help='Check evidence anchors in a separately edited teacher template')
    args = ap.parse_args()
    data = json.loads(args.draft.read_text('utf-8-sig'))
    need(data.get('profile') == 'teacher', '需指定 teacher')
    rules = resolve(data)
    errors = []
    review = []
    if args.external:
        review.append('模板副本只核验文字和评分项位置，页数、结构、版式与其他规则须逐项另查')
    record = verify(data, rules, Document(args.external) if args.external else None, errors, review)
    print(json.dumps(dict(record, errors=errors, review=review), ensure_ascii=False, indent=2))
    raise SystemExit(int(bool(errors)))
