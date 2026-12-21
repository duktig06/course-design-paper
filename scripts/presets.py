"""Three-layer architecture Layer 2: University & academic formatting rule presets.
Contains ONLY public-specification formatting rules (fonts, sizes, margins, TOC, headers,
numbering, tables). NEVER bundles school logos, seals, original Word templates, or official forms."""
import argparse
import copy
import json
from pathlib import Path

HUTB_GRAD_URL = 'https://pjb.hutb.edu.cn/zljk/zlbz/content_83887'
HUTB_ANNUAL_URL = 'https://jwc.hutb.edu.cn/tzgg/content_86864'
HUTB_2026_URL = 'https://jwc.hutb.edu.cn/tzgg/content_89537'


def _hutb_grad_rules(kind='thesis'):
    min_words = 15000 if kind == 'design' else 12000
    src = f'湖南工商大学本科毕业论文（设计）管理规范（2023年修订版，{HUTB_GRAD_URL}）'
    return {
        'id': f'hutb-{kind}',
        'name': '湖南工商大学普通中文本科毕业设计' if kind == 'design' else '湖南工商大学普通中文本科毕业论文',
        'school': '湖南工商大学',
        'paper_type': '毕业设计' if kind == 'design' else '毕业论文',
        'degree_level': '普通本科（中文）',
        'spec_version': '2023年修订版（须核对本届及本院最新通知）',
        'spec_sources': [HUTB_GRAD_URL, HUTB_2026_URL],
        'applicability_notes': [
            '仅适用于普通中文本科毕业论文/毕业设计；艺术设计类（6000字）、英语/法语等外语专业、研究生及继续教育有专门要求，请勿直接套用。',
            '2026届及以后请同步核对教务处查重、答辩与 AI 工具使用说明表最新通知。',
            '本预设仅包含公开版式规则，不含校徽、封面原件、诚信声明及版权使用授权书原表。',
        ],
        'user_assets': [
            '学校指定本科毕业论文（设计）正式封面（含校徽/校名，按学院要求单独装订）',
            '本届有效的《诚信声明》原件（无页码，签署栏由本人手写/处理）',
            '本届有效的《版权使用授权书》原件（无页码，签署栏由本人手写/处理）',
            '如使用 AI 辅助，按本届教务处通知填写《AI工具使用情况说明表》',
        ],
        'document_type': '毕业设计' if kind == 'design' else '毕业论文',
        'outline': (
            ['1　绪论', '2　需求分析与总体方案', '3　系统/工程详细设计', '4　实现与测试验证', '5　总结与展望']
            if kind == 'design'
            else ['1　绪论', '2　文献综述与理论基础', '3　研究设计与方法', '4　实证分析与讨论', '5　结论与建议']
        ),
        'rules': [
            {
                'source': src,
                'set': {
                    'cover': True,
                    'body_title': True,
                    'toc': True,
                    'toc_depth': 3,
                    'toc_page_num': 'roman_restart',
                    'show_total': True,
                    'margins': [3, 2.5, 3, 2],
                    'header': {
                        'text': '湖南工商大学毕业论文（设计）',
                        'cn': '宋体',
                        'latin': 'Times New Roman',
                        'pt': 9,
                        'bold': False,
                        'align': 'center',
                        'border_bottom': True,
                        'scope': 'body',
                    },
                    'abstract': True,
                    'abstract_layout': 'separate',
                    'abstract_page_num': 'roman',
                    'abstract_heading': '内容摘要',
                    'abstract_en_heading': 'ABSTRACT',
                    'keywords_layout': 'block',
                    'abstract_title': {'cn': '黑体', 'latin': 'Times New Roman', 'pt': 14, 'bold': True, 'align': 'center', 'exact': 22, 'before': 0, 'after': 22},
                    'abstract_en_title': {'cn': '黑体', 'latin': 'Times New Roman', 'pt': 14, 'bold': True, 'align': 'center', 'exact': 22, 'before': 0, 'after': 22},
                    'toc_title': {'cn': '黑体', 'latin': 'Times New Roman', 'pt': 16, 'bold': True, 'align': 'center', 'exact': 22, 'before': 6, 'after': 6},
                    'toc_l1': {'cn': '黑体', 'latin': 'Times New Roman', 'pt': 14, 'bold': True, 'align': 'left', 'exact': 22, 'before': 0, 'after': 0},
                    'toc_l2': {'cn': '宋体', 'latin': 'Times New Roman', 'pt': 12, 'bold': True, 'align': 'left', 'exact': 22, 'before': 0, 'after': 0},
                    'toc_l3': {'cn': '宋体', 'latin': 'Times New Roman', 'pt': 12, 'bold': False, 'align': 'left', 'exact': 22, 'before': 0, 'after': 0},
                    'title': {'cn': '黑体', 'latin': 'Times New Roman', 'pt': 16, 'bold': True, 'align': 'center', 'exact': 22, 'before': 22, 'after': 22},
                    'body': {'cn': '宋体', 'latin': 'Times New Roman', 'pt': 12, 'bold': False, 'align': 'justify', 'indent': 24, 'exact': 22, 'before': 0, 'after': 0},
                    'h1': {'cn': '黑体', 'latin': 'Times New Roman', 'pt': 14, 'bold': True, 'align': 'left', 'exact': 22, 'before': 0, 'after': 0},
                    'h2': {'cn': '宋体', 'latin': 'Times New Roman', 'pt': 12, 'bold': True, 'align': 'left', 'exact': 22, 'before': 0, 'after': 0},
                    'h3': {'cn': '宋体', 'latin': 'Times New Roman', 'pt': 12, 'bold': False, 'align': 'left', 'exact': 22, 'before': 0, 'after': 0},
                    'caption': {'cn': '宋体', 'latin': 'Times New Roman', 'pt': 10.5, 'bold': True, 'align': 'center', 'before': 0, 'after': 0, 'multiple': 1},
                    'table_style': 'three',
                    'table_header': {'cn': '宋体', 'latin': 'Times New Roman', 'pt': 10.5, 'bold': False, 'align': 'center', 'before': 3, 'after': 3, 'multiple': 1},
                    'table_cell': {'cn': '宋体', 'latin': 'Times New Roman', 'pt': 10.5, 'bold': False, 'align': 'left', 'before': 3, 'after': 3, 'multiple': 1},
                    'table_note': {'cn': '宋体', 'latin': 'Times New Roman', 'pt': 9, 'bold': False, 'align': 'left', 'before': 3, 'after': 0, 'multiple': 1},
                    'reference': {'cn': '宋体', 'latin': 'Times New Roman', 'pt': 12, 'bold': False, 'align': 'justify', 'exact': 22, 'before': 0, 'after': 0},
                    'appendix_numbering': 'alpha',
                    'footnote_fmt': 'circled',
                    'footnote_restart': 'eachPage',
                    'words': [min_words, None],
                    'title_chars': [None, 20],
                    'abstract_words': [200, 300],
                    'abstract_en_words': [200, 300],
                    'keywords': [3, 5],
                    'references': [10, None],
                    'foreign_references': [1, None],
                },
            }
        ],
        'criteria': [
            {'source': src, 'item': f'普通中文本科{"毕业设计" if kind == "design" else "毕业论文"}主体内容与证据完整（≥{min_words}字）', 'status': 'pending'},
            {'source': src, 'item': '替换为学校本届正式封面、诚信声明及版权使用授权书原件并本人签署', 'status': 'live'},
            {'source': f'教务处最新通知（{HUTB_2026_URL}）', 'item': '核对本届学院细则、查重、答辩与 AI 使用说明要求', 'status': 'live'},
            {'source': src, 'item': '在 Microsoft Word / WPS 中更新全部域并检查双面打印版面与圈码脚注', 'status': 'live'},
        ],
    }


def _hutb_short_rules(kind='annual'):
    is_course = kind == 'course'
    src = f'湖南工商大学学年论文/课程设计规范（{HUTB_ANNUAL_URL}）'
    return {
        'id': f'hutb-{kind}',
        'name': '湖南工商大学课程设计报告' if is_course else '湖南工商大学学年论文',
        'school': '湖南工商大学',
        'paper_type': '课程设计' if is_course else '学年论文',
        'degree_level': '普通本科（中文）',
        'spec_version': '2023级教务处通知附件1（须核对本院/课程最新要求）',
        'spec_sources': [HUTB_ANNUAL_URL],
        'applicability_notes': [
            '学年论文常用“一、㈠、1.”层次，课程设计常用“1.、1.1、1.1.1”层次；如具体课程老师发了专用模板或评分表，以课程原表为准。',
            '原规范未单列目录，默认 toc=false；如学院或老师要求加目录，可在 teacher.rules 中改设 toc=true。',
            '本预设不含校徽封面与空白评审表原件，请在副本中保留学校原表。',
        ],
        'user_assets': [
            '学校指定学年论文/课程设计封面原件（按附件要求单独 A3 白卡展开封面时另行排版）',
            '学校指定末页空白评审表原件（不代填评审意见与成绩）',
        ],
        'document_type': '课程设计' if is_course else '学年论文',
        'outline': (
            ['1. 任务与需求分析', '2. 总体设计与方案选择', '3. 详细设计与实现', '4. 测试与结果分析', '5. 总结与体会']
            if is_course
            else ['一、研究背景与问题提出', '二、理论基础与文献评述', '三、现状与问题分析', '四、对策建议与讨论', '五、结论']
        ),
        'rules': [
            {
                'source': src,
                'set': {
                    'cover': True,
                    'body_title': True,
                    'toc': False,
                    'show_total': True,
                    'margins': [3, 2.5, 3, 2],
                    'header': {
                        'text': '湖南工商大学学年论文（课程设计）',
                        'cn': '宋体',
                        'latin': 'Times New Roman',
                        'pt': 10.5,
                        'bold': False,
                        'align': 'center',
                        'border_bottom': True,
                        'scope': 'body',
                    },
                    'abstract': True,
                    'abstract_layout': 'inline',
                    'abstract_heading': '内容摘要',
                    'abstract_en_heading': 'ABSTRACT',
                    'keywords_layout': 'inline',
                    'title': {'cn': '宋体', 'latin': 'Times New Roman', 'pt': 18, 'bold': False, 'align': 'center', 'exact': 24, 'before': 24, 'after': 24},
                    'body': {'cn': '宋体', 'latin': 'Times New Roman', 'pt': 14, 'bold': False, 'align': 'justify', 'indent': 28, 'exact': 24, 'before': 0, 'after': 0},
                    'h1': {'cn': '黑体', 'latin': 'Times New Roman', 'pt': 14, 'bold': False, 'align': 'left', 'exact': 24, 'before': 0, 'after': 0},
                    'h2': {'cn': '黑体', 'latin': 'Times New Roman', 'pt': 14, 'bold': False, 'align': 'left', 'exact': 24, 'before': 0, 'after': 0},
                    'h3': {'cn': '黑体', 'latin': 'Times New Roman', 'pt': 14, 'bold': False, 'align': 'left', 'exact': 24, 'before': 0, 'after': 0},
                    'caption': {'cn': '宋体', 'latin': 'Times New Roman', 'pt': 10.5, 'bold': False, 'align': 'center', 'before': 0, 'after': 0, 'multiple': 1},
                    'table_style': 'three',
                    'table_header': {'cn': '宋体', 'latin': 'Times New Roman', 'pt': 10.5, 'bold': False, 'align': 'center', 'before': 3, 'after': 3, 'multiple': 1},
                    'table_cell': {'cn': '宋体', 'latin': 'Times New Roman', 'pt': 10.5, 'bold': False, 'align': 'left', 'before': 3, 'after': 3, 'multiple': 1},
                    'table_note': {'cn': '宋体', 'latin': 'Times New Roman', 'pt': 9, 'bold': False, 'align': 'left', 'before': 3, 'after': 0, 'multiple': 1},
                    'reference': {'cn': '宋体', 'latin': 'Times New Roman', 'pt': 12, 'bold': False, 'align': 'justify', 'exact': 22, 'before': 0, 'after': 0},
                    'footnote_fmt': 'decimal',
                    'footnote_restart': 'eachPage',
                    'words': [4000, None],
                    'title_chars': [None, 25],
                    'abstract_words': [250, 350],
                    'keywords': [3, 5],
                    'references': [5, None],
                },
            }
        ],
        'criteria': [
            {'source': src, 'item': '主体内容与依据完整（≥4000字，实引文献≥5条）', 'status': 'pending'},
            {'source': src, 'item': '替换为学校正式封面并在末页附空白评审表原件', 'status': 'live'},
            {'source': src, 'item': '核对具体课程任务书与评分细则是否存在覆盖项', 'status': 'live'},
        ],
    }


def _gb_thesis_rules():
    src = '通用中文学位论文排版参考（参照 GB/T 7713.1 常见高校体例，按本校规范覆盖）'
    return {
        'id': 'gb-thesis',
        'name': '通用中文学位论文标准版式（任意高校起点）',
        'school': '通用（无校徽）',
        'paper_type': '学位论文',
        'degree_level': '本科/硕士通用起点',
        'spec_version': '通用参考版（务必对照本校模板与规范覆盖差异项）',
        'spec_sources': [],
        'applicability_notes': [
            '适用于任意高校的中文学位论文初排，建议配合 template.py --extract-rules 从本校模板提取具体覆盖项。',
            '无校徽、无学校声明原件；可在 front_pages 中填写文本或用 template.py --merge-front 保留学校原封面。',
        ],
        'user_assets': [
            '本校正式封面、原创性声明与版权使用授权书原件',
        ],
        'document_type': '学位论文',
        'outline': ['1　绪论', '2　相关研究与理论基础', '3　研究方法与设计', '4　结果与分析', '5　结论与展望'],
        'rules': [
            {
                'source': src,
                'set': {
                    'cover': True,
                    'body_title': True,
                    'toc': True,
                    'toc_depth': 3,
                    'toc_page_num': 'roman_restart',
                    'show_total': False,
                    'margins': [2.5, 2.5, 2.5, 2.5],
                    'abstract': True,
                    'abstract_layout': 'separate',
                    'abstract_page_num': 'roman',
                    'abstract_heading': '摘　要',
                    'abstract_en_heading': 'Abstract',
                    'keywords_layout': 'inline',
                    'toc_title': {'cn': '黑体', 'latin': 'Times New Roman', 'pt': 16, 'bold': True, 'align': 'center', 'exact': 22, 'before': 6, 'after': 6},
                    'toc_l1': {'cn': '黑体', 'latin': 'Times New Roman', 'pt': 14, 'bold': True, 'align': 'left', 'exact': 22, 'before': 0, 'after': 0},
                    'toc_l2': {'cn': '宋体', 'latin': 'Times New Roman', 'pt': 12, 'bold': False, 'align': 'left', 'exact': 22, 'before': 0, 'after': 0},
                    'toc_l3': {'cn': '宋体', 'latin': 'Times New Roman', 'pt': 12, 'bold': False, 'align': 'left', 'exact': 22, 'before': 0, 'after': 0},
                    'title': {'cn': '黑体', 'latin': 'Times New Roman', 'pt': 16, 'bold': True, 'align': 'center', 'exact': 22, 'before': 12, 'after': 12},
                    'body': {'cn': '宋体', 'latin': 'Times New Roman', 'pt': 12, 'bold': False, 'align': 'justify', 'indent': 24, 'exact': 22, 'before': 0, 'after': 0},
                    'h1': {'cn': '黑体', 'latin': 'Times New Roman', 'pt': 15, 'bold': True, 'align': 'left', 'exact': 22, 'before': 12, 'after': 6},
                    'h2': {'cn': '黑体', 'latin': 'Times New Roman', 'pt': 14, 'bold': True, 'align': 'left', 'exact': 22, 'before': 6, 'after': 3},
                    'h3': {'cn': '宋体', 'latin': 'Times New Roman', 'pt': 12, 'bold': True, 'align': 'left', 'exact': 22, 'before': 3, 'after': 0},
                    'caption': {'cn': '宋体', 'latin': 'Times New Roman', 'pt': 10.5, 'bold': True, 'align': 'center', 'before': 3, 'after': 3, 'multiple': 1},
                    'table_style': 'three',
                    'table_header': {'cn': '宋体', 'latin': 'Times New Roman', 'pt': 10.5, 'bold': True, 'align': 'center', 'before': 3, 'after': 3, 'multiple': 1},
                    'table_cell': {'cn': '宋体', 'latin': 'Times New Roman', 'pt': 10.5, 'bold': False, 'align': 'left', 'before': 3, 'after': 3, 'multiple': 1},
                    'table_note': {'cn': '宋体', 'latin': 'Times New Roman', 'pt': 9, 'bold': False, 'align': 'left', 'before': 3, 'after': 0, 'multiple': 1},
                    'reference': {'cn': '宋体', 'latin': 'Times New Roman', 'pt': 10.5, 'bold': False, 'align': 'justify', 'exact': 20, 'before': 0, 'after': 0},
                    'appendix_numbering': 'alpha',
                },
            }
        ],
        'criteria': [
            {'source': src, 'item': '按本校最新学位论文格式规范核对全部版式覆盖项', 'status': 'pending'},
            {'source': src, 'item': '替换本校正式封面、原创性声明及授权书原件', 'status': 'live'},
        ],
    }


PRESETS = {
    'hutb-thesis': _hutb_grad_rules('thesis'),
    'hutb-design': _hutb_grad_rules('design'),
    'hutb-annual': _hutb_short_rules('annual'),
    'hutb-course': _hutb_short_rules('course'),
    'gb-thesis': _gb_thesis_rules(),
}


def list_presets():
    return [
        {
            'id': p['id'],
            'name': p['name'],
            'school': p['school'],
            'paper_type': p['paper_type'],
            'degree_level': p['degree_level'],
            'spec_version': p['spec_version'],
            'spec_sources': p['spec_sources'],
            'user_assets': p['user_assets'],
        }
        for p in PRESETS.values()
    ]


def get_preset(preset_id):
    if preset_id not in PRESETS:
        raise ValueError(f'未知格式预设 {preset_id}，可选：{", ".join(PRESETS)}')
    return copy.deepcopy(PRESETS[preset_id])


def apply_preset_to_draft(draft, preset_id, no_cover=False, cohort=''):
    """Apply a preset's teacher rules & spec_meta to an existing draft dict (without overwriting user blocks/text)."""
    p = get_preset(preset_id)
    rules = copy.deepcopy(p['rules'])
    if no_cover:
        rules[0]['set']['cover'] = False
    draft['profile'] = 'teacher'
    for k in ('toc', 'toc_depth', 'show_total', 'margins', 'body_target', 'target_reason'):
        draft.pop(k, None)
    if not draft.get('document_type'):
        draft['document_type'] = p['document_type']
    draft['teacher'] = {
        'spec_meta': {
            'preset': p['id'],
            'school': p['school'],
            'paper_type': p['paper_type'],
            'degree_level': p['degree_level'],
            'cohort': cohort,
            'spec_version': p['spec_version'],
            'spec_sources': p['spec_sources'],
            'user_assets': p['user_assets'],
        },
        'rules': rules,
        'criteria': copy.deepcopy(p['criteria']),
        'decisions': [],
        'unresolved': [],
    }
    return draft


def build_preset_draft(preset_id, title='【待替换：论文题目】', no_cover=False, cohort=''):
    p = get_preset(preset_id)
    draft = {
        'profile': 'teacher',
        'document_type': p['document_type'],
        'stage': 'plan',
        'title': title,
        'meta': {
            'course': '',
            'school': '' if p['school'].startswith('通用') else p['school'],
            'college': '',
            'name': '',
            'id': '',
            'major': '',
            'class': '',
            'teacher': '',
            'rank': '',
            'date': '',
        },
        'abstract': '【待替换：中文摘要正文，交代研究问题、方法、结果与结论。】',
        'keywords': ['【待替换：关键词1】', '【待替换：关键词2】', '【待替换：关键词3】'],
        'abstract_en': '【待替换：English abstract corresponding to the Chinese abstract.】',
        'keywords_en': ['Keyword 1', 'Keyword 2', 'Keyword 3'],
        'blocks': [],
        'claims': [
            {
                'text': '【待替换：逐字取自正文段落的关键论点】',
                'basis': 'provided',
                'evidence': '【待替换：真实材料或实测出处】',
            }
        ],
        'references': [],
        'sources': [],
    }
    for heading in p['outline']:
        draft['blocks'].append({'h': heading})
        draft['blocks'].append(f'【待替换：围绕“{heading}”基于真实材料与证据撰写正文。】')
    if preset_id in ('hutb-thesis', 'hutb-design'):
        draft['front_pages'] = [
            {'title': f'{p["school"]}本科毕业论文（设计）诚信声明', 'lines': ['【待替换：请用本校本届《诚信声明》原件替换本页，签署栏由本人处理】']},
            {'title': f'{p["school"]}本科毕业论文（设计）版权使用授权书', 'lines': ['【待替换：请用本校本届《版权使用授权书》原件替换本页，签署栏由本人处理】']},
        ]
    return apply_preset_to_draft(draft, preset_id, no_cover=no_cover, cohort=cohort)


if __name__ == '__main__':
    import sys as _sys
    if hasattr(_sys.stdout, 'reconfigure'):
        try: _sys.stdout.reconfigure(encoding='utf-8', errors='replace')
        except Exception: pass
    ap = argparse.ArgumentParser(description='University & academic formatting rule presets (no school assets bundled).')
    sub = ap.add_subparsers(dest='cmd', required=True)
    sub.add_parser('list', help='List available formatting rule presets')
    p_show = sub.add_parser('show', help='Inspect a specific preset')
    p_show.add_argument('preset', choices=sorted(PRESETS))
    p_draft = sub.add_parser('draft', help='Create a starter draft JSON using a preset')
    p_draft.add_argument('preset', choices=sorted(PRESETS))
    p_draft.add_argument('--title', default='【待替换：论文题目】')
    p_draft.add_argument('--cohort', default='', help='Applicable cohort/year, e.g. 2026届')
    p_draft.add_argument('--no-cover', action='store_true', help='Disable generic cover when merging user school template front pages')
    p_draft.add_argument('--output', type=Path)
    args = ap.parse_args()

    if args.cmd == 'list':
        print(json.dumps(list_presets(), ensure_ascii=False, indent=2))
    elif args.cmd == 'show':
        print(json.dumps(get_preset(args.preset), ensure_ascii=False, indent=2))
    elif args.cmd == 'draft':
        payload = build_preset_draft(args.preset, title=args.title, no_cover=args.no_cover, cohort=args.cohort)
        out = json.dumps(payload, ensure_ascii=False, indent=2)
        if args.output:
            with args.output.open('x', encoding='utf-8') as fp:
                fp.write(out + '\n')
            print(json.dumps({'written': str(args.output), 'preset': args.preset}, ensure_ascii=False))
        else:
            print(out)
