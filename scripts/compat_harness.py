"""Cross-agent skill compatibility validator, progressive-disclosure token budget auditor,
and standardized 6-scenario smoke-test rubric generator (pure Python stdlib)."""
import argparse
import json
from pathlib import Path
import sys
import re
import shutil

SKILL_ROOT = Path(__file__).resolve().parents[1]

PACKAGE_FILES = (
    'SKILL.md', 'README.md', 'user-guide.md', 'web-ai-prompt.md', 'LICENSE', 'SECURITY.md',
    'CONTRIBUTING.md', 'CHANGELOG.md',
    'agents/openai.yaml', 'examples/quickstart.md', 'examples/complete.json',
    'examples/compliance-report.md', 'examples/Dockerfile.sandbox',
    'scripts/requirements.txt', 'scripts/requirements.lock', 'scripts/requirements-minimal.txt', 'scripts/capture.cjs',
    *(f'references/{name}.md' for name in
      'citation evidence presets quality runtime teacher tools workbench writing'.split()),
    *(f'presets/{name}.json' for name in
      'schema gb-thesis hutb-thesis hutb-design hutb-annual hutb-course csu-thesis whu-thesis nju-thesis'.split()),
    *(f'scripts/{name}.py' for name in (
        '_version audit biblib capture check_all citation_tokens cite compat_harness compliance_report diagram diagnostics doctor '
        'eval_suite evidence init_draft manuscript native presets preview quality report run runner '
        'sanitize selftest session setup_env sources teacher template win_com').split()),
    'scripts/cdp/__init__.py',
    'scripts/cdp/context.py',
    'scripts/cdp/builder/__init__.py',
    'scripts/cdp/builder/xml_helpers.py',
    'scripts/cdp/builder/images.py',
    'scripts/cdp/builder/report_builder.py',
    'scripts/cdp/ooxml/__init__.py',
    'scripts/cdp/ooxml/doc_convert.py',
    'scripts/cdp/ooxml/validate.py',
    'scripts/cdp/ooxml/extract.py',
    'scripts/cdp/ooxml/revise.py',
    'scripts/cdp/ooxml/merge.py',
    'scripts/cdp/formula/__init__.py',
    'scripts/cdp/citation/__init__.py',
    'scripts/cdp/audit/__init__.py',
    'scripts/cdp/audit/docx_audit.py',
    'scripts/cdp/audit/compliance.py',
    'scripts/cdp/audit/manuscript.py',
    'scripts/cdp/audit/gate.py',
    'scripts/cdp/render/__init__.py',
    'scripts/cdp/render/cache.py',
    'scripts/cdp/render/contact_sheet.py',
    'scripts/cdp/render/preview_engine.py',
    'scripts/cdp/render/visual_qc.py',
    'scripts/cdp/render/win_com.py',
    'scripts/cdp/visual/__init__.py',
    'scripts/cdp/visual/capture.py',
    'scripts/cdp/visual/diagram.py',
    'scripts/cdp/presets/__init__.py',
)


SMOKE_SCENARIOS = [
    dict(id='outline_only', prompt='我只有想法，先帮我收窄题目并给三级大纲和缺失证据清单，不生成 Word。', expect_trigger=True, expect_files=['SKILL.md', 'references/writing.md']),
    dict(id='non_trigger_coding', prompt='帮我把这段 Python 快速排序改成非递归并修复边界越界 bug。', expect_trigger=False, expect_files=[]),
    dict(id='comment_revision_copy', prompt='按导师批注修改这篇 Word 论文，保留原件，输出带修订痕迹副本和修改对照表。', expect_trigger=True, expect_files=['SKILL.md', 'references/workbench.md']),
    dict(id='offline_citation_audit', prompt='当前无网络，请核对这篇论文的 GB/T 7714 参考文献格式与正文引用是否一一对应。', expect_trigger=True, expect_files=['SKILL.md', 'references/citation.md']),
    dict(id='template_word_build', prompt='按本次任务书和评分表生成可编辑的 Word 课设报告并做一键质检。', expect_trigger=True, expect_files=['SKILL.md', 'references/teacher.md', 'references/tools.md']),
    dict(id='cross_session_resume', prompt='这是第3次会话续写毕业论文第4章，请先看续写简报再续写并合并重排引文编号。', expect_trigger=True, expect_files=['SKILL.md', 'references/workbench.md']),
]


def _est_tokens(text):
    # Conservative mixed CJK/English token estimate (~1.15 tokens per CJK char, ~0.35 per ASCII word char)
    cjk = len(re.findall(r'[\u3400-\u9fff]', text))
    other = len(text) - cjk
    return round(cjk * 1.15 + other * 0.35)


def validate_skill_package(root=SKILL_ROOT):
    root = Path(root)
    issues = []
    warnings = []

    skill_md = root / 'SKILL.md'
    if not skill_md.is_file():
        return dict(valid=False, issues=['缺少 SKILL.md'], warnings=[])
    text = skill_md.read_text('utf-8')
    m = re.match(r'^---\n(.*?)\n---\n', text, re.S)
    if not m:
        issues.append('SKILL.md 缺少标准 YAML frontmatter')
        fm = ''
    else:
        fm = m.group(1)
    name_m = re.search(r'^name:\s*(\S+)\s*$', fm, re.M)
    desc_m = re.search(r'^description:\s*(.+)$', fm, re.M)
    if not name_m:
        issues.append('SKILL.md frontmatter 缺少 name 字段')
    elif name_m.group(1) != root.name:
        warnings.append(
            f'当前技能目录名为 "{root.name}"，与 frontmatter name "{name_m.group(1)}" 不一致；'
            f'部分 Agent 客户端按目录名匹配技能，建议重命名为 "{name_m.group(1)}"'
        )
    if not desc_m or len(desc_m.group(1).strip()) < 20:
        issues.append('frontmatter description 过短或缺失')
    elif len(desc_m.group(1).strip()) > 300:
        issues.append('frontmatter description 过长，影响发现阶段上下文开销')

    if len(text.splitlines()) > 120:
        issues.append(f'SKILL.md 行数偏多 ({len(text.splitlines())} 行)，建议保持渐进式披露精简入口')

    # Verify agents/openai.yaml exists and has required UI keys
    oyaml = root / 'agents/openai.yaml'
    if not oyaml.is_file():
        issues.append('缺少 agents/openai.yaml')
    else:
        ytxt = oyaml.read_text('utf-8')
        for key in ('display_name:', 'short_description:', 'default_prompt:'):
            if key not in ytxt:
                issues.append('agents/openai.yaml 缺少 ' + key)

    # Validate exactly the same files that will be distributed.
    for rel in PACKAGE_FILES:
        mf = root / rel
        if not mf.is_file():
            issues.append('缺少 ' + rel)
            continue
        if mf.suffix != '.md':
            continue
        body = mf.read_text('utf-8')
        targets = re.findall(r'\[[^\]]+\]\(([^)]+)\)', body)
        targets.extend(re.findall(r'<(?:img|a)\s[^>]*?(?:src|href)="([^"]+)"', body))
        for target in targets:
            if target.startswith(('http://', 'https://', '#')):
                continue
            if not (mf.parent / target.split('#', 1)[0]).resolve().exists():
                issues.append(f'{mf.name} 存在失效链接: {target}')

    # Measure progressive-disclosure token budget per scenario
    route_budgets = {}
    for sc in SMOKE_SCENARIOS:
        for rel in sc['expect_files']:
            if not (root/rel).is_file():
                issues.append('场景所需文件缺失 '+rel)
        toks = sum(_est_tokens((root / rel).read_text('utf-8')) for rel in sc['expect_files'] if (root / rel).is_file())
        route_budgets[sc['id']] = dict(files=sc['expect_files'], est_tokens=toks)

    detected_hosts = {
        cli: bool(shutil.which(cli))
        for cli in ('codex', 'claude', 'gemini', 'opencode', 'code', 'agy')
    }

    desktop = {}
    if sys.platform == 'darwin':
        for name in ('Antigravity','Claude','OpenCode','Visual Studio Code','ChatGPT'):
            desktop[name] = any((folder/(name+'.app')).is_dir() for folder in
                                (Path('/Applications'), Path.home()/'Applications'))
    return dict(
        valid=not issues, scope='static_package_checks', token_method='character_estimate',
        detected_macos_apps=desktop, host_sessions_tested=[],
        skill_dir=str(root),
        skill_md_lines=len(text.splitlines()),
        description_est_tokens=_est_tokens(desc_m.group(1)) if desc_m else 0,
        skill_md_est_tokens=_est_tokens(text),
        route_budgets=route_budgets,
        detected_host_clis=detected_hosts,
        issues=issues,
        warnings=warnings,
    )


def assess_observations(path):
    """Compare one host's observed session records against the six scenarios."""
    data = json.loads(path.read_text('utf-8-sig'))
    if not isinstance(data, dict) or not isinstance(data.get('scenarios'), dict):
        return dict(scope='provided_observations', passed=False, issues=['需要含 scenarios 对象的记录'])
    observations = data['scenarios']
    issues = []
    if not data.get('host') or not data.get('version'):
        issues.append('请记录客户端及版本')
    for case in SMOKE_SCENARIOS:
        key = case['id']
        record = observations.get(key)
        if not isinstance(record, dict) or not record:
            issues.append(key+' 缺会话记录')
            continue
        if record.get('triggered') is not case['expect_trigger']:
            issues.append(key+' 触发状态不符')
        if (record.get('output_ok') is not True or not isinstance(record.get('evidence'), str)
                or not record['evidence'].strip()):
            issues.append(key+' 缺少成果检查或观察依据')
        files = record.get('files')
        if not isinstance(files,list) or not all(isinstance(x,str) for x in files):
            issues.append(key+' 缺实际读取文件清单')
            continue
        missing = set(case['expect_files']) - set(files)
        if missing:
            issues.append(key+' 缺预期材料 '+', '.join(sorted(missing)))
        if not case['expect_trigger'] and files:
            issues.append(key+' 非论文任务加载了技能文件')
    return dict(scope='provided_observations',host=data.get('host'),version=data.get('version'),
                passed=not issues,issues=issues)


if __name__ == '__main__':
    ap = argparse.ArgumentParser(description='Cross-agent compatibility & token-budget audit.')
    ap.add_argument('--observations',type=Path,help='Evaluate one recorded host session suite')
    ap.add_argument('--root', type=Path, default=SKILL_ROOT)
    ap.add_argument('--summary', action='store_true', help='Compact package checks and runtime inventory')
    ap.add_argument('--export-prompts', action='store_true', help='Output standardized 6-scenario cross-agent smoke test suite')
    a = ap.parse_args()
    if a.observations:
        result = assess_observations(a.observations)
        print(json.dumps(result,ensure_ascii=False,indent=2))
        raise SystemExit(int(not result['passed']))
    if a.export_prompts:
        print(json.dumps(SMOKE_SCENARIOS, ensure_ascii=False, indent=2))
    else:
        res = validate_skill_package(a.root)
        if a.summary:
            res['route_budgets'] = {name:row['est_tokens'] for name,row in res.get('route_budgets',{}).items()}
        print(json.dumps(res, ensure_ascii=False, indent=None if a.summary else 2))
        raise SystemExit(0 if res['valid'] else 1)
