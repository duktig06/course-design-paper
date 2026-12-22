"""Three-layer architecture Layer 2: Declarative University & academic formatting rule presets.
Loads pure formatting JSON presets from `presets/*.json` and validates them against `presets/schema.json`.
NEVER bundles school logos, seals, original Word templates, or official forms."""
from __future__ import annotations

import argparse
import copy
import json
from pathlib import Path
import re
import sys

PRESETS_DIR = Path(__file__).resolve().parents[1] / 'presets'
SCHEMA_PATH = PRESETS_DIR / 'schema.json'
ID_PATTERN = re.compile(r'^[a-z0-9][a-z0-9-]{2,40}$')


def validate_preset_data(data: dict, *, source_name: str = '<preset>') -> None:
    """Validate a declarative preset dict against presets/schema.json constraints (pure stdlib)."""
    schema = json.loads(SCHEMA_PATH.read_text('utf-8')) if SCHEMA_PATH.is_file() else {}
    required = schema.get('required', [
        'id', 'name', 'school', 'paper_type', 'degree_level', 'spec_version',
        'spec_sources', 'applicability_notes', 'user_assets', 'document_type',
        'outline', 'rules', 'criteria',
    ])
    if not isinstance(data, dict):
        raise ValueError(f'{source_name}: 预设必须为 JSON 对象')
    missing = [k for k in required if k not in data]
    if missing:
        raise ValueError(f'{source_name}: 缺少必需字段 {", ".join(missing)}')
    if not isinstance(data['id'], str) or not ID_PATTERN.fullmatch(data['id']):
        raise ValueError(f'{source_name}: id 格式非法 ({data["id"]!r})')
    if not isinstance(data['outline'], list) or not data['outline']:
        raise ValueError(f'{source_name}: outline 须为非空数组')
    if not isinstance(data['rules'], list) or not data['rules']:
        raise ValueError(f'{source_name}: rules 须为非空数组')
    for idx, r in enumerate(data['rules']):
        if not isinstance(r, dict) or not isinstance(r.get('source'), str) or not isinstance(r.get('set'), dict):
            raise ValueError(f'{source_name}: rules[{idx}] 须含字符串 source 与对象 set')
    for idx, c in enumerate(data['criteria']):
        if not isinstance(c, dict) or not all(k in c for k in ('source', 'item', 'status')):
            raise ValueError(f'{source_name}: criteria[{idx}] 缺少 source/item/status')


def load_all_presets(presets_dir: Path = PRESETS_DIR) -> dict[str, dict]:
    loaded: dict[str, dict] = {}
    if not presets_dir.is_dir():
        return loaded
    for path in sorted(presets_dir.glob('*.json')):
        if path.name == 'schema.json':
            continue
        data = json.loads(path.read_text('utf-8-sig'))
        validate_preset_data(data, source_name=path.name)
        pid = data['id']
        if pid in loaded:
            raise ValueError(f'重复的预设 ID: {pid} ({path.name})')
        loaded[pid] = data
    return loaded


PRESETS = load_all_presets()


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


def preset_from_extracted(extracted: dict, *, preset_id: str = 'myuni-thesis', school: str = '示例高校', paper_type: str = '毕业论文', spec_url: str = '') -> dict:
    """Build a PR-ready declarative preset scaffold from template.py --extract-rules JSON."""
    rule_set = copy.deepcopy((extracted.get('teacher_rule') or {}).get('set') or {})
    if not rule_set:
        rule_set = {'margins': [2.5, 2.5, 2.5, 2.5], 'table_style': 'three'}
    src = f'{school}{paper_type}格式规范（{spec_url or "请填入学校教务处公开规范链接"}）'
    scaffold = {
        'id': preset_id,
        'name': f'{school}普通中文{paper_type}（公开参考）',
        'school': school,
        'paper_type': paper_type,
        'degree_level': '普通本科（中文）',
        'spec_version': '请填写适用届别与公开通知版本',
        'spec_sources': [spec_url] if spec_url else [],
        'applicability_notes': [
            f'由 {school} 空白模板提取并脱敏生成，仅包含公开版式规则，不含校徽、封面或声明原件。',
            '提交 PR 前请对照学校教务处公开规范核对所有字号、行距与页码字段。',
        ],
        'user_assets': [
            f'{school}官方正式封面（含校徽/校名）',
            f'{school}原创性声明与版权使用授权书原件',
        ],
        'document_type': paper_type,
        'outline': ['1　绪论', '2　相关研究与理论基础', '3　研究方法与设计', '4　结果与分析', '5　结论与展望'],
        'rules': [{'source': src, 'set': rule_set}],
        'criteria': [
            {'source': src, 'item': '主体内容、证据与引文完整', 'status': 'pending'},
            {'source': src, 'item': f'在副本中保留{school}官方封面与声明页原件', 'status': 'live'},
        ],
    }
    validate_preset_data(scaffold, source_name=f'{preset_id}.json')
    return scaffold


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
    for _stream in (sys.stdout, sys.stderr):
        if hasattr(_stream, 'reconfigure'):
            try:
                _stream.reconfigure(encoding='utf-8', errors='replace')
            except Exception:
                pass
    ap = argparse.ArgumentParser(description='Declarative university & academic formatting rule presets (presets/*.json).')
    sub = ap.add_subparsers(dest='cmd', required=True)
    sub.add_parser('list', help='List available formatting rule presets')
    sub.add_parser('validate', help='Validate all presets/*.json files against presets/schema.json')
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
    elif args.cmd == 'validate':
        validated = load_all_presets()
        print(json.dumps({'ok': True, 'validated_count': len(validated), 'presets': sorted(validated)}, ensure_ascii=False, indent=2))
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
