"""Cross-session long-paper continuation workspace (pure Python stdlib).
Splits a long thesis/report into per-chapter JSON files + shared bib_pool + locked glossary/metrics,
provides compact resume briefings, verifies locked chapters via SHA-256,
and merges chapters with automatic global [@key] citation renumbering."""
import argparse
import hashlib
import json
from pathlib import Path
import re

import os
import tempfile
from init_draft import build_draft
from citation_tokens import NUMERIC, numbers, iter_text


def _sha256_bytes(b):
    return hashlib.sha256(b).hexdigest()


def _load(p):
    return json.loads(p.read_text('utf-8-sig'))


def _dump(p, obj, *, replace=False):
    # Publish a fully written file. Exclusive linking protects POSIX; fallback supports Windows/exFAT.
    payload = (json.dumps(obj, ensure_ascii=False, indent=2) + '\n').encode()
    temp = None
    try:
        with tempfile.NamedTemporaryFile(dir=p.parent, delete=False) as stream:
            temp = Path(stream.name)
            stream.write(payload)
        if replace:
            os.replace(temp, p)
        else:
            try:
                os.link(temp, p)
            except FileExistsError:
                raise
            except OSError:
                with p.open('xb') as dst:
                    dst.write(payload)
    finally:
        if temp is not None:
            temp.unlink(missing_ok=True)


def _chapter_path(root, chapter):
    file = (root / chapter['file']).resolve()
    if not file.is_relative_to(root.resolve()):
        raise ValueError('章节路径超出工作区')
    return file


def init_workspace(work_dir, profile='generic', title='【待替换：论文题目】', doc_type=None, draft_path=None):
    work_dir = Path(work_dir)
    if any((work_dir / item).exists() for item in ('manifest.json','chapters','bib_pool.json')):
        raise FileExistsError('工作区已有分章数据，请使用新目录或继续现有工作区')
    work_dir.mkdir(parents=True, exist_ok=True)

    base = _load(Path(draft_path)) if draft_path else build_draft(profile, title, doc_type)
    if base.get('profile') not in ('generic','teacher') or 'hutb' in base:
        raise ValueError('公开版请使用 generic 或 teacher 配置')
    blocks = base.pop('blocks', [])
    claims = base.pop('claims', [])
    refs = base.pop('references', [])
    sources = base.pop('sources', [])

    if len(sources) > len(refs):
        raise ValueError('来源条目多于参考文献，请先核对编号')
    # Split blocks into chapters by level-1 headings
    grouped = []
    cur = None
    for b in blocks:
        if isinstance(b, dict) and 'h' in b and int(b.get('level', 1)) == 1:
            if cur is not None:
                grouped.append(cur)
            cur = dict(title=b['h'], blocks=[b], claims=[])
        else:
            if cur is None:
                cur = dict(title='1　绪论', blocks=[{'h': '1　绪论'}], claims=[])
            cur['blocks'].append(b)
    if cur is not None:
        grouped.append(cur)
    if not grouped:
        grouped = [dict(title='1　绪论', blocks=[{'h': '1　绪论'}, '【待替换：撰写正文。】'], claims=[])]

    # Assign existing claims to matching chapter or chapter 1
    chapter_texts = ['\n'.join(line for block in ch['blocks'] for line in iter_text(block)) for ch in grouped]
    for c in claims:
        placed = False
        for ch, ch_text in zip(grouped, chapter_texts):
            if c.get('text') and c['text'] in ch_text:
                ch['claims'].append(c)
                placed = True
                break
        if not placed:
            grouped[0]['claims'].append(c)

    (work_dir / 'chapters').mkdir()
    chapter_meta = []
    for idx, ch in enumerate(grouped, 1):
        rel = f'chapters/{idx:02d}.json'
        cpath = work_dir / rel
        _dump(cpath, dict(id=idx, title=ch['title'], blocks=ch['blocks'], claims=ch['claims'], open_gaps=[]))
        chapter_meta.append(dict(id=idx, title=ch['title'], file=rel, status='drafting', sha256=None))

    bib_pool = {}
    for i, r in enumerate(refs, 1):
        key = f'ref{i}'
        src = sources[i - 1] if i - 1 < len(sources) else dict(title='', local='', locator='', claim='', checked='pending')
        bib_pool[key] = dict(reference=r, source=src)

    _dump(work_dir / 'bib_pool.json', bib_pool)
    manifest = dict(
        base=base,
        numbered_keys=list(bib_pool),
        glossary=dict(locked=[], forbidden=[]),
        metrics={},
        chapters=chapter_meta,
    )
    _dump(work_dir / 'manifest.json', manifest)
    return dict(workspace=str(work_dir), chapters=len(chapter_meta), bib_keys=list(bib_pool))


def lock_chapter(work_dir, chapter_id, unlock=False):
    work_dir = Path(work_dir)
    manifest = _load(work_dir / 'manifest.json')
    target = next((c for c in manifest['chapters'] if c['id'] == chapter_id), None)
    if not target:
        raise ValueError(f'未找到第 {chapter_id} 章')
    cpath = _chapter_path(work_dir, target)
    if unlock:
        target['status'] = 'drafting'
        target['sha256'] = None
    else:
        if target['status'] == 'locked' and target.get('sha256') != _sha256_bytes(cpath.read_bytes()):
            raise ValueError('锁定后章节已改动，请先核查并显式解锁')
        target['status'] = 'locked'
        target['sha256'] = _sha256_bytes(cpath.read_bytes())
    _dump(work_dir / 'manifest.json', manifest, replace=True)
    return target


def brief(work_dir, compact=False):
    """Produce a compact cross-session resume briefing."""
    work_dir = Path(work_dir)
    manifest = _load(work_dir / 'manifest.json')
    bib_pool = _load(work_dir / 'bib_pool.json')
    chapters_out = []
    drift_alerts = []
    all_gaps = []

    for c in manifest['chapters']:
        cpath = _chapter_path(work_dir, c)
        raw = cpath.read_bytes()
        cdata = json.loads(raw.decode('utf-8-sig'))
        if c['status'] == 'locked' and _sha256_bytes(raw) != c.get('sha256'):
            drift_alerts.append(f'已锁定章节 {c["id"]} ({c["title"]}) 文件哈希已变更，请核对或解锁')
        def _narrative_lines(b):
            if isinstance(b, str):
                yield b
            elif isinstance(b, dict):
                for k in ('lead', 'analysis'):
                    if b.get(k):
                        yield b[k]
                yield from b.get('list', [])
        body_chars = sum(
            len(re.findall(r'[\u3400-\u9fff]|[A-Za-z0-9]+', line))
            for x in cdata.get('blocks', [])
            for line in _narrative_lines(x)
        )
        gaps = cdata.get('open_gaps', [])
        all_gaps.extend(f'第{c["id"]}章: {g}' for g in gaps)
        chapters_out.append(dict(id=c['id'], title=c['title'], file=c['file'], status=c['status'], est_units=body_chars, claims=len(cdata.get('claims', [])), gaps=len(gaps)))

    next_ch = next((c for c in chapters_out if c['status'] != 'locked'), None)
    if compact:
        return dict(title=manifest['base'].get('title',''), total=len(chapters_out),
                    locked=sum(ch['status']=='locked' for ch in chapters_out),
                    next_chapter=next_ch, references=len(bib_pool), drift_alerts=drift_alerts,
                    gaps=len(all_gaps), first_gaps=[g[:80] for g in all_gaps[:3]],
                    glossary_and_metrics='manifest.json')
    return dict(
        title=manifest['base'].get('title', ''),
        profile=manifest['base'].get('profile', 'generic'),
        stage=manifest['base'].get('stage', 'draft'),
        chapters=chapters_out,
        next_chapter=next_ch['file'] if next_ch else None,
        locked_glossary=manifest.get('glossary', {}),
        locked_metrics=manifest.get('metrics', {}),
        bib_keys=list(bib_pool.keys()),
        drift_alerts=drift_alerts,
        open_gaps=all_gaps[:12],
    )


def _check_consistency(manifest, sections, errors, warnings):
    for label, text in sections:
        for term in manifest.get('glossary', {}).get('forbidden', []):
            if term and term in text:
                errors.append(f'{label} 出现禁用术语 {term}')
        for term in manifest.get('glossary', {}).get('locked', []):
            if term and any(m.group() != term for m in re.finditer(re.escape(term), text, re.I)):
                warnings.append(f'{label} 核对术语大小写 {term}')
    for name, value in manifest.get('metrics', {}).items():
        expected = re.sub(r'\s+', '', str(value))
        if not expected:
            continue
        # Exact labels keep “子样本量” distinct from “样本量”.
        label = r'(?:^|[\s。；，、：:（(]|本研究|本次|总体|总|最终|实际|研究的|本文的)'
        match = re.compile(label + re.escape(name) +
                           r'[ \t]*(?:为|是|等于|达|共|约为|降至|升至|[:：=＝])?[ \t]*'
                           r'([-+]?\d+(?:\.\d+)?[ \t]*(?:[%％]|[a-zA-Z]+|人|份|例|条|个|次|秒|毫秒)?)', re.M)
        observations = [(section, m.group(0).strip(), re.sub(r'\s+', '', m[1]))
                        for section, text in sections for m in match.finditer(text)]
        def agrees(actual):
            if re.fullmatch(r'\d+(?:\.\d+)?', expected):
                actual = re.sub(r'(人|份|例|条|个|次)$', '', actual)
            def normalized(value):
                return re.sub(r'(?<=\d)\.0+(?=\D|$)', '', value.replace('％','%'))
            return normalized(actual) == normalized(expected)
        if not observations:
            warnings.append(f'未定位锁定指标 {name}={expected}，请人工核对')
        elif any(not agrees(v) for _,_,v in observations):
            details = '；'.join(dict.fromkeys(f'{where}「{snippet}」' for where,snippet,_ in observations))
            errors.append(f'锁定指标 {name}={expected} 与正文冲突，核对样本范围和单位。{details}')


def merge_workspace(work_dir, output_path, overwrite=False):
    work_dir = Path(work_dir)
    output = Path(output_path)
    manifest = _load(work_dir / 'manifest.json')
    pool = _load(work_dir / 'bib_pool.json')
    merged = dict(manifest['base'], blocks=[], claims=[])
    errors, warnings = [], []
    key_to_num = {}
    protected = [work_dir / 'manifest.json', work_dir / 'bib_pool.json']
    protected.extend(_chapter_path(work_dir, c) for c in manifest['chapters'])
    if output.suffix.lower() != '.json' or output.is_symlink() or output.resolve() in {p.resolve() for p in protected}:
        errors.append('输出须为独立 JSON 文件，请避开工作区源文件和链接')
    elif output.exists() and not overwrite:
        errors.append('目标已存在，请换新文件名或显式使用 --overwrite')
    original = manifest.get('numbered_keys')
    if original is None:
        original = [f'ref{i}' for i in range(1, len(pool)+1)]
        while original and original[-1] not in pool:
            original.pop()

    def original_key(n):
        if type(n) is not int or n < 1 or n > len(original):
            raise ValueError(f'原引文编号 {n} 无对应文献，请核对文献池')
        return original[n-1]

    def renumber(match, anchor_only):
        token = match.group()
        if token.startswith('[@'):
            # Support both [@key1, @key2] and inline page locators like [@key, p. 42] or [@key, 第12页]
            raw_parts = [p.strip() for p in re.split(r'[;；,，]', token[1:-1]) if p.strip()]
            keys = []
            for p_idx, part in enumerate(raw_parts):
                if p_idx > 0 and re.match(r'^(?:pp?\.?\s*\d|第\s*\d+\s*页|§)', part, re.I):
                    continue
                keys.append(part.lstrip('@').strip())
            old = None
        else:
            old = numbers(token, len(original))
            if not old:
                return token
            keys = [original_key(n) for n in old]
        ids = []
        for key in keys:
            if key not in pool:
                raise ValueError('文献池缺少 @' + key)
            if anchor_only and key not in key_to_num:
                raise ValueError('证据定位含未引用文献 '+token)
            ids.append(key_to_num.setdefault(key, len(key_to_num)+1))
        if len(ids) != len(set(ids)):
            raise ValueError('同一引文组内有重复键 ' + token)
        if old == ids:
            return token
        return '[' + ','.join(map(str, sorted(ids))) + ']'

    pattern = re.compile(NUMERIC.pattern + r'|\[@[^\]\n]*\]')
    def resolve(text, anchor_only=False):
        try:
            result = pattern.sub(lambda m: renumber(m, anchor_only), text)
            if '[@' in result:
                errors.append('未闭合的文献键 ' + result[:70])
            return result
        except ValueError as exc:
            errors.append(str(exc))
            return text

    def walk(block):
        if isinstance(block, str):
            return resolve(block)
        data = dict(block)
        if 'lead' in data:
            data['lead'] = resolve(data['lead'])
        if 'list' in data:
            data['list'] = [resolve(item) for item in data['list']]
        if 'rows' in data:
            data['rows'] = [[resolve(x) if isinstance(x,str) else x for x in row] for row in data['rows']]
        for name in ('note','analysis'):
            if data.get(name):
                data[name] = resolve(data[name])
        return data

    sections = []
    for name in ('abstract', 'abstract_en'):
        if merged.get(name):
            merged[name] = resolve(merged[name])
            sections.append((name,merged[name]))
    chapters = manifest['chapters']
    if not chapters or len({ch['id'] for ch in chapters}) != len(chapters):
        errors.append('章节为空或编号重复')
    for position,chapter in enumerate(chapters,1):
        raw = _chapter_path(work_dir, chapter).read_bytes()
        label = f"第{chapter['id']}章"
        if chapter['status'] == 'locked' and _sha256_bytes(raw) != chapter.get('sha256'):
            errors.append(f'{label}锁定后已变更，请先核对')
            continue
        data = json.loads(raw.decode('utf-8-sig'))
        if data.get('id',chapter['id']) != chapter['id']:
            errors.append(label+'文件编号不一致')
        first_heading = next((b['h'] for b in data['blocks'] if isinstance(b,dict) and 'h' in b),'')
        chapter_number = re.match(r'^(?:第\s*)?(\d+)(?:章|[、.．\s])',first_heading)
        if chapter_number and int(chapter_number[1]) != position:
            warnings.append(f'合并后第{position}章标题仍为「{first_heading}」，请核对章号和交叉引用')
        if data.get('open_gaps'):
            (errors if merged.get('stage')=='complete' else warnings).append(label+'仍有待补项')
        blocks = [walk(b) for b in data['blocks']]
        merged['blocks'].extend(blocks)
        sections.append((label, '\n'.join(line for b in blocks for line in iter_text(b))))
        for block in blocks:
            if isinstance(block,dict) and block.get('rows'):
                for row in block['rows'][1:]:
                    if len(row)==2:
                        sections.append((label+'表格', f'{row[0]}={row[1]}'))
        merged['claims'].extend(data.get('claims', []))
    if 'appendix' in merged:
        merged['appendix'] = [walk(b) for b in merged['appendix']]
    if merged.get('footnotes'):
        merged['footnotes'] = [resolve(fn) if isinstance(fn, str) else fn for fn in merged['footnotes']]
    if merged.get('thanks'):
        merged['thanks'] = [resolve(t) for t in merged['thanks']] if isinstance(merged['thanks'], list) else resolve(merged['thanks'])

    # Resolve claims only after numbering all chapters, independent of storage order.
    # Re-map explicit reference markers in text anchors without introducing new references.
    def anchor(text):
        return resolve(text, anchor_only=True) if text else text

    for claim in merged['claims']:
        if 'text' in claim:
            claim['text'] = anchor(claim['text'])
        try:
            keys = claim.pop('cite_keys', None)
            if 'cite_ids' in claim:
                legacy = [original_key(n) for n in claim['cite_ids']]
                if keys is not None and keys != legacy:
                    raise ValueError('cite_keys 和 cite_ids 不一致')
                keys = legacy
            if keys is not None:
                if not isinstance(keys,list) or not keys or any(k not in key_to_num for k in keys):
                    raise ValueError(f'论点引用的键在正文中缺失 {keys}')
                mapped = [key_to_num[k] for k in keys]
                claim['cite_ids'] = mapped if claim.get('cite_ids') == mapped else sorted(mapped)
        except (ValueError,TypeError) as exc:
            errors.append(str(exc))
    ordered = list(key_to_num)
    for key in original:
        if key not in pool:
            errors.append(f'原文献 {key} 已从池中移除，请核对')
        elif key not in key_to_num:
            ordered.append(key)
            warnings.append(f'保留未引用的原条目 {key}，定稿前核对')
    merged['references'] = [pool[k]['reference'] for k in ordered]
    merged['sources'] = [pool[k]['source'] for k in ordered]
    for source in merged['sources']:
        if 'claim' in source:
            source['claim'] = anchor(source['claim'])
    _check_consistency(manifest, sections, errors, warnings)
    if not errors:
        try:
            _dump(output, merged, replace=overwrite)
        except OSError as exc:
            errors.append('写入失败 '+str(exc))
    return dict(merged=not errors, output=str(output), chapters=len(chapters),
                references=len(ordered), citation_map=key_to_num,
                errors=list(dict.fromkeys(errors)), warnings=warnings)


def check_chapter(work_dir, chapter_id):
    """Token-saving single-chapter validation: checks formulas, citations vs bib_pool,
    glossary/metrics consistency, and open_gaps without loading or merging other chapters."""
    work_dir = Path(work_dir)
    manifest = _load(work_dir / 'manifest.json')
    pool = _load(work_dir / 'bib_pool.json')
    target = next((c for c in manifest['chapters'] if c['id'] == chapter_id), None)
    if not target:
        raise ValueError(f'未找到第 {chapter_id} 章')
    cpath = _chapter_path(work_dir, target)
    cdata = _load(cpath)
    errors, warnings = [], []

    # 1. Strict formula check on this chapter alone
    import native
    fchk = native.validate_draft_formulas({'blocks': cdata.get('blocks', [])})
    for ferr in fchk['errors']:
        errors.append(f'公式语法错误[{ferr.get("location", "")}]: {ferr["message"]}')
    for fwarn in fchk['warnings']:
        warnings.append(f'公式过宽[{fwarn.get("location", "")}]: {fwarn["message"]}')

    # 2. Validate [@key] citations exist in bib_pool
    ch_text = '\n'.join(line for b in cdata.get('blocks', []) for line in iter_text(b))
    used_keys = []
    for m in re.finditer(r'\[@([^\]\n]+)\]', ch_text):
        for p_idx, part in enumerate(re.split(r'[;；,，]', m.group(1))):
            part = part.strip()
            if not part or (p_idx > 0 and re.match(r'^(?:pp?\.?\s*\d|第\s*\d+\s*页|§)', part, re.I)):
                continue
            k = part.lstrip('@').strip()
            if k not in pool:
                errors.append(f'文献池缺少引文键 @{k}')
            elif k not in used_keys:
                used_keys.append(k)

    # 3. Check glossary & metrics consistency for this chapter
    _check_consistency(manifest, [(f'第{chapter_id}章', ch_text)], errors, warnings)
    # Remove "not located" metric warnings for a single chapter (metrics may belong to another chapter)
    warnings = [w for w in warnings if not w.startswith('未定位锁定指标')]

    # 4. Check claims anchor presence inside this chapter
    for idx, cl in enumerate(cdata.get('claims', []), 1):
        ct = cl.get('text', '').strip()
        if not ct or ct not in ch_text:
            errors.append(f'第{chapter_id}章论点{idx}未在当前章节正文中定位到原句')
        for ck in cl.get('cite_keys', []):
            if ck not in pool:
                errors.append(f'第{chapter_id}章论点{idx} cite_keys 引用了不存在的文献键 @{ck}')

    if cdata.get('open_gaps'):
        warnings.append(f'第{chapter_id}章仍有 {len(cdata["open_gaps"])} 项待补缺口')

    return dict(
        chapter_id=chapter_id,
        title=cdata.get('title', ''),
        status=target.get('status'),
        passed=not errors,
        formulas_checked=fchk['total_formulas'],
        used_bib_keys=used_keys,
        errors=list(dict.fromkeys(errors)),
        warnings=list(dict.fromkeys(warnings)),
    )


if __name__ == '__main__':
    ap = argparse.ArgumentParser(description='Cross-session long-paper continuation manager.')
    sub = ap.add_subparsers(dest='cmd', required=True)
    p_init = sub.add_parser('init')
    p_init.add_argument('workspace', type=Path)
    p_init.add_argument('--profile', choices=['generic','teacher'], default='generic')
    p_init.add_argument('--type', dest='doc_type', default=None)
    p_init.add_argument('--title', default='【待替换：论文题目】')
    p_init.add_argument('--draft', type=Path, default=None)

    p_brief = sub.add_parser('brief')
    p_brief.add_argument('workspace', type=Path)

    p_brief.add_argument('--compact', action='store_true')
    p_lock = sub.add_parser('lock')
    p_lock.add_argument('workspace', type=Path)
    p_lock.add_argument('chapter_id', type=int)
    p_lock.add_argument('--unlock', action='store_true')

    p_chk = sub.add_parser('check-chapter', help='Token-saving single-chapter validation (formulas, citations, glossary, claims)')
    p_chk.add_argument('workspace', type=Path)
    p_chk.add_argument('chapter_id', type=int)

    p_merge = sub.add_parser('merge')
    p_merge.add_argument('workspace', type=Path)
    p_merge.add_argument('--output', type=Path, required=True)

    p_merge.add_argument('--overwrite', action='store_true')
    a = ap.parse_args()
    if a.cmd == 'init':
        res = init_workspace(a.workspace, a.profile, a.title, a.doc_type, draft_path=a.draft)
    elif a.cmd == 'brief':
        res = brief(a.workspace, a.compact)
    elif a.cmd == 'lock':
        res = lock_chapter(a.workspace, a.chapter_id, a.unlock)
    elif a.cmd == 'check-chapter':
        res = check_chapter(a.workspace, a.chapter_id)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        raise SystemExit(0 if res['passed'] else 1)
    else:
        res = merge_workspace(a.workspace, a.output, a.overwrite)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        raise SystemExit(0 if res['merged'] else 1)
    print(json.dumps(res, ensure_ascii=False, indent=2))
