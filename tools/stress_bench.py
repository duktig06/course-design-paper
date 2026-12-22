"""10,000+ character synthetic thesis stress & end-to-end performance benchmark (v2.0.0).

Measures pure DOCX generation (report), unified quality gate (check_all), cold Tier 3 build,
warm cache build, --fast Contact Sheet build, and no-TOC single-pass build, printing a clear
v1.3.0 Baseline vs v2.0.0 comparison table and peak memory usage."""
from __future__ import annotations

import argparse
import json
import os
import subprocess
import sys
import tempfile
import time
import tracemalloc
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))

# Measured v1.3.0 baseline on 28-page (17,202-unit) synthetic thesis & examples/complete.json
V130_BASELINE = {
    'stress_report_sec': 0.261,
    'stress_check_all_sec': 1.449,
    'stress_build_cold_sec': 6.696,
    'stress_build_warm_sec': 6.696,
    'complete_build_cold_sec': 3.904,
    'complete_build_warm_sec': 3.826,
    'complete_check_all_sec': 0.468,
}


def build_stress_draft(work: Path) -> Path:
    from PIL import Image, ImageDraw
    import presets

    for idx in range(1, 4):
        im = Image.new('RGB', (960, 540), 'white')
        dr = ImageDraw.Draw(im)
        dr.rectangle([40, 40, 920, 500], outline='#102F48', width=4)
        dr.rectangle([120, 140, 260, 460], fill='#1F4E79')
        dr.rectangle([340, 200, 480, 460], fill='#2E8B57')
        dr.rectangle([560, 110, 700, 460], fill='#D94B2B')
        im.save(work / f'fig_{idx}.png', 'PNG')

    p = presets.get_preset('gb-thesis')
    rset = p['rules'][0]['set']
    rset['words'] = [10000, None]
    rset['references'] = [10, None]

    blocks = []
    para_unit = (
        '本研究在独立回环测试环境下对分布式缓存调度策略进行多轮基准评估，'
        '系统记录了不同并发梯度下的尾延迟、内存占用及吞吐率变化趋势，'
        '并对照经典排队模型分析了临界负载区间内资源竞争的演化机理与边界约束。'
    )
    para_idx = 0
    for chap in range(1, 6):
        blocks.append({'h': f'{chap}　第{chap}章核心方法与实验分析'})
        for sec in range(1, 4):
            blocks.append({'h': f'{chap}.{sec}　子模块设计与验证', 'level': 2})
            for k in range(10):
                cite_num = (para_idx % 10) + 1
                para_idx += 1
                blocks.append(f'（第{chap}章第{sec}节第{k+1}段）{para_unit}相关参数设置参照既有研究[{cite_num}]。')
        if chap <= 3:
            blocks.append({
                'latex': r'\begin{aligned} L(\theta) &= \frac{1}{N}\sum_{i=1}^{N} (y_i - \hat{y}_i)^2 + \lambda \|\theta\|_2^2 \\ \nabla_\theta L &= -\frac{2}{N} X^T (y - X\theta) + 2\lambda \theta \end{aligned}',
            })
            blocks.append({
                'figure': f'第{chap}章多并发梯度实测响应对比',
                'file': f'fig_{chap}.png',
                'width': 11.0,
                'lead': f'第{chap}章实验的分组实测结果如{{ref}}所示。',
                'note': f'脱敏合成压力测试样例，样本量 n={chap * 200}。',
                'analysis': f'由{{ref}}可见，第{chap}章优化方案在目标并发梯度下保持稳定收敛。',
            })
            blocks.append({
                'table': f'第{chap}章性能指标实测汇总',
                'lead': f'第{chap}章各指标定量对比结果见{{ref}}。',
                'widths': [2.5, 2.5, 2.5, 2.5],
                'rows': [
                    ['并发数', '基线耗时 (ms)', '优化耗时 (ms)', '降幅'],
                    ['100', f'{110 + chap * 5}.0', f'{32 + chap}.5', '70.5%'],
                    ['300', f'{210 + chap * 8}.0', f'{54 + chap}.2', '74.2%'],
                    ['500', f'{340 + chap * 10}.0', f'{81 + chap}.4', '76.1%'],
                ],
                'note': '全部数值为脱敏合成压测样例。',
                'analysis': '结合{ref}可知，随着并发上升，优化策略的尾延迟优势逐步扩大。',
            })

    refs = [f'作者{i}. 分布式系统性能优化研究之{i}[J]. 测试学报, 202{i % 5}, 10({i}): {i}-{i+8}.' for i in range(1, 11)]
    sources = [
        {
            'title': f'分布式系统性能优化研究之{i}',
            'local_id': f'S{i}',
            'locator': f'第{i}页',
            'checked': 'fulltext',
            'claim': f'[{i}]',
        }
        for i in range(1, 11)
    ]
    draft = {
        'profile': 'teacher',
        'document_type': '毕业论文',
        'stage': 'complete',
        'title': '面向大规模中文论文自动排版引擎的万字性能压力测试',
        'meta': {'name': '合成压测样例', 'school': '通用测试高校'},
        'abstract': '本合成样例用于验证超过一万字的中文学位论文在多图表、多行公式、独立中英文罗马页码摘要及附录场景下的端到端构建与验收耗时。' * 2,
        'keywords': ['压力测试', '原生公式', '三线表', '自动排版'],
        'abstract_en': 'This synthetic benchmark evaluates end-to-end Word generation, equation conversion, and compliance auditing on a 10,000-character Chinese thesis.',
        'keywords_en': ['Benchmark', 'OMML', 'Three-line Table', 'Typesetting'],
        'blocks': blocks,
        'appendix': [
            {'h': '附录A　压测补充参数表'},
            {
                'table': '压测环境配置清单',
                'lead': '完整参数配置见{ref}。',
                'widths': [3, 5],
                'rows': [['参数项', '配置值'], ['并发线程', '100 / 300 / 500'], ['统计口径', 'P95 响应耗时']],
                'analysis': '由{ref}可见附录表自动独立编号为表A-1。',
            },
        ],
        'claims': [
            {'text': '（第1章第1节第1段）本研究在独立回环测试环境下对分布式缓存调度策略进行多轮基准评估', 'basis': 'provided', 'evidence': '合成万字压测基准'},
        ],
        'references': refs,
        'sources': sources,
        'teacher': {
            'rules': p['rules'],
            'criteria': [{'source': '压测规范', 'item': '万字多图表完整构建', 'status': 'verified', 'where': '（第1章第1节第1段）', 'evidence': '合成基准'}],
            'decisions': [],
            'unresolved': [],
        },
    }
    draft_path = work / 'stress_10k.json'
    draft_path.write_text(json.dumps(draft, ensure_ascii=False), encoding='utf-8')
    return draft_path


def _run_cli(cmd: list[str], env: dict[str, str]) -> tuple[float, int, str]:
    t0 = time.monotonic()
    proc = subprocess.run(
        cmd,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        encoding='utf-8',
        errors='replace',
        env=env,
    )
    return round(time.monotonic() - t0, 3), proc.returncode, proc.stdout


def _format_comparison_table(res: dict) -> str:
    rows = [
        ('28页万字论文 · 纯生成 (report)', V130_BASELINE['stress_report_sec'], res.get('tier2_docx_sec')),
        ('28页万字论文 · 统一质检 (run.py check)', V130_BASELINE['stress_check_all_sec'], res.get('stress_check_all_sec')),
        ('28页万字论文 · 冷构建 (run.py build)', V130_BASELINE['stress_build_cold_sec'], res.get('tier3_cold_build_sec')),
        ('28页万字论文 · 温缓存构建 (run.py build)', V130_BASELINE['stress_build_warm_sec'], res.get('tier3_warm_build_sec')),
        ('28页万字论文 · 快速拼图模式 (--fast)', V130_BASELINE['stress_build_warm_sec'], res.get('tier3_fast_build_sec')),
        ('28页万字论文 · 无目录单轮构建 (toc=False)', V130_BASELINE['stress_build_cold_sec'], res.get('tier3_notoc_1pass_sec')),
        ('complete.json · 温缓存构建', V130_BASELINE['complete_build_warm_sec'], res.get('complete_warm_build_sec')),
        ('complete.json · 统一质检 (run.py check)', V130_BASELINE['complete_check_all_sec'], res.get('complete_check_all_sec')),
    ]
    lines = [
        '',
        '=== v1.3.0 基线 vs v2.0.0 性能实测对比 ===',
        f'{"场景":<42} | {"v1.3.0":>8} | {"v2.0.0":>8} | {"加速比":>7}',
        '-' * 76,
    ]
    for label, old_v, new_v in rows:
        if new_v is None:
            continue
        speedup = f'{old_v / max(new_v, 0.001):.2f}x'
        lines.append(f'{label:<42} | {old_v:>7.3f}s | {new_v:>7.3f}s | {speedup:>7}')
    return '\n'.join(lines)


def main() -> int:
    ap = argparse.ArgumentParser(description='Run 10,000+ character stress & v2.0.0 end-to-end benchmark.')
    ap.add_argument('--with-preview', action='store_true', help='Also benchmark full Tier 3 cold/warm/--fast/1-pass builds')
    ap.add_argument('--json-only', action='store_true', help='Print JSON only without comparison table')
    args = ap.parse_args()

    with tempfile.TemporaryDirectory(prefix='cdp_stress_') as tmp:
        work = Path(tmp)
        env = os.environ.copy()
        env['CDP_CACHE_DIR'] = str(work / 'bench_cache')

        t0 = time.monotonic()
        draft_path = build_stress_draft(work)
        t_gen = round(time.monotonic() - t0, 3)

        from cdp.audit.docx_audit import check
        from cdp.audit.gate import run_all
        from cdp.builder import Report
        d = json.loads(draft_path.read_text('utf-8'))

        # Measure clean wall-clock timings BEFORE enabling tracemalloc (tracemalloc adds ~3.5x allocation overhead)
        t1 = time.monotonic()
        docx_path = work / 'stress.docx'
        built_doc = Report(d, work).build()
        built_doc.core_properties.content_status = 'DraftNoPagination'
        built_doc.save(docx_path)
        t_docx = round(time.monotonic() - t1, 3)

        t2 = time.monotonic()
        au = check(docx_path, d, base_dir=work)
        t_audit = round(time.monotonic() - t2, 3)

        t_gate0 = time.monotonic()
        _ = run_all(docx_path, draft=draft_path)
        t_inproc_check = round(time.monotonic() - t_gate0, 3)

        tracemalloc.start()
        _ = Report(d, work).build()
        _cur_mem, peak_mem = tracemalloc.get_traced_memory()
        tracemalloc.stop()

        t_cli_chk, _rc_chk, _ = _run_cli(
            [sys.executable, '-B', '-X', 'utf8', str(ROOT / 'scripts/run.py'), 'check', str(docx_path), '--draft', str(draft_path)],
            env,
        )

        # Also time complete.json check_all
        comp_docx = work / 'complete.docx'
        comp_d = json.loads((ROOT / 'examples/complete.json').read_text('utf-8'))
        cdoc = Report(comp_d, ROOT / 'examples').build()
        cdoc.core_properties.content_status = 'DraftNoPagination'
        cdoc.save(comp_docx)
        t_comp_chk, _, _ = _run_cli(
            [sys.executable, '-B', '-X', 'utf8', str(ROOT / 'scripts/run.py'), 'check', str(comp_docx), '--draft', str(ROOT / 'examples/complete.json')],
            env,
        )

        res: dict = {
            'ok': not au['errors'],
            'body_units': au['body']['units'],
            'docx_size_kb': round(docx_path.stat().st_size / 1024, 1),
            'peak_py_mem_mb': round(peak_mem / (1024 * 1024), 2),
            'draft_build_sec': t_gen,
            'tier2_docx_sec': t_docx,
            'audit_sec': t_audit,
            'inproc_check_all_sec': t_inproc_check,
            'stress_check_all_sec': t_cli_chk,
            'complete_check_all_sec': t_comp_chk,
            'errors': au['errors'],
        }

        if args.with_preview:
            run_py = str(ROOT / 'scripts/run.py')
            out_cold = work / 't3_cold'
            t_cold, rc_cold, _ = _run_cli([sys.executable, '-B', '-X', 'utf8', run_py, 'build', str(draft_path), '--out', str(out_cold)], env)
            out_warm = work / 't3_warm'
            t_warm, rc_warm, _ = _run_cli([sys.executable, '-B', '-X', 'utf8', run_py, 'build', str(draft_path), '--out', str(out_warm)], env)
            out_fast = work / 't3_fast'
            t_fast, rc_fast, _ = _run_cli([sys.executable, '-B', '-X', 'utf8', run_py, 'build', str(draft_path), '--out', str(out_fast), '--fast'], env)

            # No-TOC + show_total=True single-pass build
            d_notoc = json.loads(draft_path.read_text('utf-8'))
            d_notoc['teacher']['rules'][0]['set']['toc'] = False
            d_notoc['teacher']['rules'][0]['set'].pop('toc_depth', None)
            d_notoc['teacher']['rules'][0]['set'].pop('toc_page_num', None)
            d_notoc['teacher']['rules'][0]['set']['show_total'] = True
            notoc_p = work / 'stress_notoc.json'
            notoc_p.write_text(json.dumps(d_notoc, ensure_ascii=False), encoding='utf-8')
            out_notoc = work / 't3_notoc'
            t_notoc, rc_notoc, _ = _run_cli([sys.executable, '-B', '-X', 'utf8', run_py, 'build', str(notoc_p), '--out', str(out_notoc), '--fast'], env)

            # examples/complete.json cold + warm
            out_c1 = work / 'comp_cold'
            t_c1, _, _ = _run_cli([sys.executable, '-B', '-X', 'utf8', run_py, 'build', str(ROOT / 'examples/complete.json'), '--out', str(out_c1)], env)
            out_c2 = work / 'comp_warm'
            t_c2, _, _ = _run_cli([sys.executable, '-B', '-X', 'utf8', run_py, 'build', str(ROOT / 'examples/complete.json'), '--out', str(out_c2)], env)

            lay = json.loads((out_cold / 'layout.json').read_text('utf-8')) if (out_cold / 'layout.json').is_file() else {}
            lay_nt = json.loads((out_notoc / 'layout.json').read_text('utf-8')) if (out_notoc / 'layout.json').is_file() else {}
            res.update({
                'tier3_ok': rc_cold == 0 and rc_warm == 0 and rc_fast == 0 and rc_notoc == 0,
                'physical_pages': lay.get('physical_pages'),
                'contact_sheets': lay.get('contact_sheets'),
                'tier3_cold_build_sec': t_cold,
                'tier3_warm_build_sec': t_warm,
                'tier3_fast_build_sec': t_fast,
                'tier3_notoc_1pass_sec': t_notoc,
                'tier3_notoc_passes': lay_nt.get('render_passes'),
                'complete_cold_build_sec': t_c1,
                'complete_warm_build_sec': t_c2,
            })

        print(json.dumps(res, ensure_ascii=False, indent=2))
        if not args.json_only:
            print(_format_comparison_table(res))
        return 0 if res['ok'] else 1


if __name__ == '__main__':
    raise SystemExit(main())
