"""10,000+ character synthetic thesis stress benchmark (multi-figure, multi-table, multi-line OMML,
separate Roman abstracts, appendix, and optional LibreOffice Tier 3 pagination timing)."""
from __future__ import annotations

import argparse
import json
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile
import time

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / 'scripts'))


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
                'analysis': f'结合{{ref}}可知，随着并发上升，优化策略的尾延迟优势逐步扩大。',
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


def main() -> int:
    ap = argparse.ArgumentParser(description='Run 10,000+ character stress benchmark.')
    ap.add_argument('--with-preview', action='store_true', help='Also time full LibreOffice Tier 3 pagination')
    args = ap.parse_args()

    with tempfile.TemporaryDirectory(prefix='cdp_stress_') as tmp:
        work = Path(tmp)
        t0 = time.monotonic()
        draft_path = build_stress_draft(work)
        t_gen = round(time.monotonic() - t0, 3)

        from audit import check
        from report import Report
        d = json.loads(draft_path.read_text('utf-8'))
        t1 = time.monotonic()
        docx_path = work / 'stress.docx'
        built_doc = Report(d, work).build()
        built_doc.core_properties.content_status = 'DraftNoPagination'
        built_doc.save(docx_path)
        t_docx = round(time.monotonic() - t1, 3)

        t2 = time.monotonic()
        au = check(docx_path, d, base_dir=work)
        t_audit = round(time.monotonic() - t2, 3)

        res = {
            'ok': not au['errors'],
            'body_units': au['body']['units'],
            'docx_size_kb': round(docx_path.stat().st_size / 1024, 1),
            'draft_build_sec': t_gen,
            'tier2_docx_sec': t_docx,
            'audit_sec': t_audit,
            'errors': au['errors'],
        }
        if args.with_preview:
            t3 = time.monotonic()
            out_dir = work / 'tier3_out'
            pr = subprocess.run(
                [sys.executable, '-B', '-X', 'utf8', str(ROOT / 'scripts/preview.py'), str(draft_path), str(out_dir)],
                stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding='utf-8', errors='replace',
            )
            res['tier3_preview_sec'] = round(time.monotonic() - t3, 3)
            res['tier3_ok'] = pr.returncode == 0
            if (out_dir / 'layout.json').is_file():
                lay = json.loads((out_dir / 'layout.json').read_text('utf-8'))
                res['physical_pages'] = lay.get('physical_pages')
        print(json.dumps(res, ensure_ascii=False, indent=2))
        return 0 if res['ok'] else 1


if __name__ == '__main__':
    raise SystemExit(main())
