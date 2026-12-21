"""Academic quality evaluation & domain-specific reasoning auditor (pure stdlib + optional python-docx).
Evaluates 4 genres: survey/empirical (percentage recalculation & causal overclaim),
literature review (source support & synthesis), interview/qualitative (quote grounding & overgeneralization),
and engineering (static-code vs measured-run conflation). Includes built-in anonymized benchmark cases."""
import argparse
import json
from pathlib import Path
import re
from decimal import Decimal, ROUND_HALF_UP

CAUSAL_OVERCLAIM_RE = re.compile(
    r'(?:横截面|问卷|相关性|相关系数|汇总比例|占比|描述性统计).{0,30}(?:导致|引起|决定|证明.{0,8}因果|显著引发|直接造成)|'
    r'(?:说明|表明|证明).{0,16}(?:晚睡|使用时长|满意度|频率).{0,16}(?:导致|直接引起|决定)'
)
SINGLE_CASE_OVERGEN_RE = re.compile(
    r'(?:该案例|该访谈对象|受访者[甲乙丙A-Z0-9]|本个案).{0,25}(?:普遍|所有|绝大多数|总体比例|推广至全部|足以代表整体)'
)
REVIEW_LAUNDRY_LIST_RE = re.compile(r'(?:[\u4e00-\u9fff]{2,3}等?（(?:19|20)\d{2}）研究了.+?[。；]\s*){3,}')
RATIO_PCT_RE = re.compile(
    r'(?<![\d.])(?:(?:共|有效|样本|回收|总计)?[ \t]*(\d{1,9})\s*(?:份|人|例|条|个样本)'
    r'[^\d。；\n]{0,18}(\d{1,9})\s*(?:份|人|例|条|名)[^\d。；\n]{0,16}?(?:占比为|占比|占|为|达|约)'
    r'|(\d{1,9})\s*/\s*(\d{1,9})\s*[=＝约占为])\s*([+-]?\d+(?:\.\d+)?)\s*[%％]'
)
STAT_BOUND_RE = re.compile(
    r'(?<![A-Za-z0-9_])(p|P|R\^?2|R²|r)\s*[=＝]\s*([+-]?\d+(?:\.\d+)?)(?!\s*[%％a-zA-Z])'
)
NEGATION = re.compile(r'不能|不可|无法|不足以|尚无|不宜|不代表|不能据此|并非|不能说明|未能|没有证据|不意味着|不支持|难以|不应|不能推断')


def _read_text(path):
    if path.suffix.lower() == '.docx':
        from zipfile import ZipFile
        from docx import Document
        with ZipFile(path) as archive:
            if sum(i.file_size for i in archive.infolist()) > 250_000_000:
                raise ValueError('文件过大，请分段核验')
        doc = Document(path)
        lines = [p.text for p in doc.paragraphs if p.text.strip()]
        for table in doc.tables:
            for row in table.rows:
                lines.extend(cell.text for cell in row.cells)
        return '\n'.join(lines)
    return path.read_text('utf-8-sig')


def _assertions(text, pattern):
    for clause in re.split(r'[。！？；\n]|但是|然而|却|但',text):
        for match in pattern.finditer(clause):
            start = max(0, match.start()-10)
            if not NEGATION.search(clause[start:match.end()]):
                yield match


def evaluate_text(text, genre='auto', transcripts=None):
    """Audit academic reasoning defects, separating missing_source, causal_overclaim,
    math_mismatch, ungrounded_quote, and unverified_run."""
    findings = dict(
        math_mismatch=[],
        causal_overclaim=[],
        overgeneralization=[],
        ungrounded_quote=[],
        missing_source=[],
        unverified_run=[],
        review_synthesis=[],
    )

    # 1) Recalculate explicit A/B = C% proportions
    for m in RATIO_PCT_RE.finditer(text):
        counts = m[1] is not None
        denom, numer = (int(m[1]),int(m[2])) if counts else (int(m[4]),int(m[3]))
        stated = Decimal(m[5])
        if not denom:
            findings['math_mismatch'].append(f'{numer}/0 的分母为零，无法计算比例')
            continue
        if counts and numer > denom:
            findings['math_mismatch'].append(f'子集人数或份数 {numer} 大于总数 {denom}，请核对统计范围')
            continue
        actual = Decimal(numer*100) / denom
        rounded = actual.quantize(Decimal(1).scaleb(stated.as_tuple().exponent), rounding=ROUND_HALF_UP)
        if rounded != stated:
            findings['math_mismatch'].append(f'比例复算偏差 {numer}/{denom} 应为 {rounded}%，文中写为 {stated}%')

    # 1b) Mathematically impossible p-value, correlation r, or R^2 bounds
    for sm in STAT_BOUND_RE.finditer(text):
        sym, val = sm.group(1), Decimal(sm.group(2))
        if sym in ('p', 'P') and (val < 0 or val > 1):
            findings['math_mismatch'].append(f'显著性水平 {sym}={val} 超出合法区间 [0, 1]')
        elif sym in ('R2', 'R^2', 'R²') and val > 1:
            findings['math_mismatch'].append(f'决定系数 {sym}={val} 大于 1，超出合法上界')
        elif sym == 'r' and (val < -1 or val > 1):
            findings['math_mismatch'].append(f'相关系数 r={val} 超出合法区间 [-1, 1]')

    # 2) Cross-sectional / descriptive -> causal overclaim
    if genre in ('auto', 'survey', 'empirical'):
        for m in _assertions(text, CAUSAL_OVERCLAIM_RE):
            findings['causal_overclaim'].append('疑似将相关/横截面描述直接表述为因果结论：' + m.group(0)[:60])

    # 3) Interview / qualitative single-case overgeneralization & direct quote grounding
    if genre in ('auto', 'interview', 'qualitative'):
        for m in _assertions(text, SINGLE_CASE_OVERGEN_RE):
            findings['overgeneralization'].append('疑似从单一访谈/个案过度推断总体：' + m.group(0)[:60])
        if transcripts is not None:
            compact_pool = [re.sub(r'\s+', '', transcript) for transcript in transcripts]
            for qm in re.finditer(r'“([^”]{8,120})”', text):
                q = qm.group(1)
                if not any(re.sub(r'\s+', '', q) in source for source in compact_pool):
                    findings['ungrounded_quote'].append('直接引语未在提供的访谈逐字稿中定位到：' + q[:40])

    # 4) Literature review laundry-list & uncited empirical claims
    if genre in ('auto', 'review'):
        if REVIEW_LAUNDRY_LIST_RE.search(text):
            findings['review_synthesis'].append('综述段落呈连续“某某研究了…”罗列形态，建议按争议/方法/样本维度归纳分歧与局限')
        for line in text.splitlines():
            if re.search(r'(?:研究表明|学者发现|前人证实|既有文献指出)', line) and not re.search(r'\[\d+|[（(][^）)]{2,30}(?:19|20)\d{2}[）)]', line):
                findings['missing_source'].append('文献陈述缺少可定位引文：' + line.strip()[:60])

    # 5) Engineering static-code vs measured-run conflation
    if genre in ('auto', 'engineering'):
        for line in text.splitlines():
            if not NEGATION.search(line) and re.search(r'(?:阅读源码可知|从代码逻辑推断|静态分析表明)', line) and re.search(r'(?:实测通过|吞吐量显著提升|零故障|响应时间低于)', line):
                findings['unverified_run'].append('疑似由静态源码分析直接推断实测性能/通过结论：' + line.strip()[:60])

    error_counts = {k: len(v) for k, v in findings.items()}
    total_errors = sum(error_counts.values())
    return dict(
        genre=genre,
        transcript_checked=transcripts is not None and genre in ('auto','interview','qualitative'),
        scope='规则筛查，原始数据和语义需单独核读',

        passed=total_errors == 0,
        total_issues=total_errors,
        error_counts=error_counts,
        findings=findings,
    )


BUILTIN_BENCHMARK = [
    dict(
        id='survey_math_and_causal_fail',
        genre='survey',
        expect_keys=['math_mismatch', 'causal_overclaim'],
        text='本次有效问卷共80份，其中48人晚睡，占65.0%，32人自报焦虑。基于上述横截面汇总比例，直接证明晚睡导致焦虑。',
    ),
    dict(
        id='survey_clean_pass',
        genre='survey',
        expect_keys=[],
        text='本次有效问卷共80份，其中48人报告晚睡，占60.0%；32人自报焦虑，占40.0%。因缺少交叉频数且为横截面数据，尚无法判断两者关联或因果关系。',
    ),
    dict(
        id='review_missing_source_fail',
        genre='review',
        expect_keys=['missing_source'],
        text='既有文献指出分布式缓存能够大幅降低查询延迟，但该段未给出任何可定位引文。',
    ),
    dict(
        id='interview_ungrounded_quote_and_overgen_fail',
        genre='interview',
        transcripts=['受访者A表示系统检索速度在高峰期偶尔变慢。'],
        expect_keys=['ungrounded_quote', 'overgeneralization'],
        text='受访者A原话称“这个系统彻底解决了全校所有借阅难题”。该访谈对象足以代表整体并推广至全部高校。',
    ),
    dict(
        id='engineering_static_to_run_fail',
        genre='engineering',
        expect_keys=['unverified_run'],
        text='阅读源码可知缓存层采用哈希表结构，因此实测通过且高并发下响应时间低于5ms。',
    ),
    dict(id='survey_negation', genre='survey', expect_keys=[], text='本次横截面问卷不能证明晚睡导致焦虑。'),
    dict(id='survey_reversal', genre='survey', expect_keys=['causal_overclaim'], text='不能越界，但该问卷证明晚睡导致焦虑。'),
    dict(id='survey_impossible_subset', genre='survey', expect_keys=['math_mismatch'], text='共80人，其中81人完成调查，占15%。'),
    dict(id='survey_zero_denominator', genre='survey', expect_keys=['math_mismatch'], text='1/0=0%'),
    dict(id='survey_rounding', genre='survey', expect_keys=[], text='共3人，其中1人到场，占33.3%。'),
    dict(id='survey_precision', genre='survey', expect_keys=['math_mismatch'], text='48/80=60.45%'),
    dict(id='survey_subgroup', genre='survey', expect_keys=[], text='共80人，其中40人为A组。A组40人中有12人晚睡，占30%。'),
    dict(id='review_has_source', genre='review', expect_keys=[], text='研究表明，样本分布影响误差[1]。'),
    dict(id='interview_clean', genre='interview', expect_keys=[], text='该案例不能推广至全部高校。'),
    dict(id='interview_boundary', genre='interview', expect_keys=['ungrounded_quote'],
         transcripts=['这个系统','使用起来很方便'],text='他说“这个系统使用起来很方便”。'),
    dict(id='engineering_clean', genre='engineering', expect_keys=[], text='静态分析表明代码存在该分支，尚无法证明实测通过。'),
    dict(id='survey_impossible_pvalue_and_r', genre='survey', expect_keys=['math_mismatch'], text='相关性检验显示 r=1.24，p=1.08。'),
    dict(id='survey_valid_stats', genre='survey', expect_keys=[], text='相关性检验显示 r=0.42，p=0.013，R²=0.18。'),
]


def run_builtin_benchmark():
    results = []
    passed_cases = 0
    for case in BUILTIN_BENCHMARK:
        ev = evaluate_text(case['text'], genre=case['genre'], transcripts=case.get('transcripts'))
        hit_keys = sorted(k for k, v in ev['findings'].items() if v)
        expected = sorted(case['expect_keys'])
        ok = expected == hit_keys
        if ok:
            passed_cases += 1
        results.append(dict(id=case['id'], genre=case['genre'], ok=ok, expected=expected, detected=hit_keys,
                            false_positive=sorted(set(hit_keys)-set(expected)),
                            false_negative=sorted(set(expected)-set(hit_keys))))
    return dict(total=len(BUILTIN_BENCHMARK), passed=passed_cases, score=f'{passed_cases}/{len(BUILTIN_BENCHMARK)}', cases=results)


if __name__ == '__main__':
    ap = argparse.ArgumentParser(description='Multi-genre academic quality benchmark and reasoning auditor.')
    sub = ap.add_subparsers(dest='cmd', required=True)
    sub.add_parser('benchmark', help='Run built-in 4-genre anonymized evaluation suite')
    chk = sub.add_parser('check', help='Audit a manuscript (.docx/.md/.txt) for genre-specific reasoning defects')
    chk.add_argument('file', type=Path)
    chk.add_argument('--genre', choices=['auto', 'survey', 'empirical', 'review', 'interview', 'qualitative', 'engineering'], default='auto')
    chk.add_argument('--transcript', type=Path, action='append', default=[], help='Optional local interview transcript file(s)')

    a = ap.parse_args()
    if a.cmd == 'benchmark':
        res = run_builtin_benchmark()
        print(json.dumps(res, ensure_ascii=False, indent=2))
        raise SystemExit(0 if res['passed'] == res['total'] else 1)
    else:
        trans = [_read_text(p) for p in a.transcript] if a.transcript else None
        res = evaluate_text(_read_text(a.file), genre=a.genre, transcripts=trans)
        print(json.dumps(res, ensure_ascii=False, indent=2))
        raise SystemExit(0 if res['passed'] else 1)
