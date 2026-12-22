"""M4 integration tests: visual anomaly detection, bounded Auto-Fit repair, and Contact Sheet generation."""
from __future__ import annotations

import json
import sys
import tempfile
import unittest
from pathlib import Path

from PIL import Image

ROOT = Path(__file__).resolve().parents[2]
if str(ROOT / 'scripts') not in sys.path:
    sys.path.insert(0, str(ROOT / 'scripts'))


def _has_tier3() -> bool:
    import doctor
    return doctor.inspect().get('tier', 1) >= 3


class M4AutoFitAndContactSheetTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory(prefix='cdp_m4_')
        self.root = Path(self._tmp.name)

    def tearDown(self):
        self._tmp.cleanup()

    @unittest.skipUnless(_has_tier3(), 'Requires LibreOffice/WinCOM Tier 3 renderer')
    def test_autofit_repairs_table_whitespace_and_generates_contact_sheet(self):
        from cdp.render.preview_engine import preview

        para = (
            '本节对系统核心缓存淘汰策略进行详细建模与定量评估，重点分析了请求到达分布、'
            '热点键偏斜度以及并发锁竞争对尾延迟的复合影响机制，并结合实测日志说明参数收敛条件。'
        )
        # Fill ~55% of body page 1, followed by a 16-row table locked with allow_split=False -> forces ~45% bottom gap!
        rows = [['序号', '并发梯度', 'P95延迟(ms)', '吞吐率(req/s)']] + [
            [str(i), f'{i * 50}', f'{20 + i * 3}.5', f'{1200 + i * 110}'] for i in range(1, 17)
        ]
        draft = {
            'profile': 'generic',
            'stage': 'complete',
            'title': '中等表留白自愈与拼图巡检测试',
            'cover': False,
            'toc': False,
            'blocks': [
                {'h': '1　实验评估'},
                para,
                para + '（第二组采样）',
                para + '（第三组采样）',
                {
                    'table': '十六组并发梯度性能汇总',
                    'lead': '完整梯度实测数据见{ref}。',
                    'allow_split': False,
                    'widths': [2, 3, 3, 3],
                    'rows': rows,
                    'analysis': '由{ref}可见，吞吐率随并发增加呈现平滑上升并在高并发段趋稳。',
                },
            ],
            'claims': [{'text': '吞吐率随并发增加呈现平滑上升并在高并发段趋稳', 'basis': 'provided', 'evidence': '合成测试'}],
            'references': [],
            'sources': [],
        }
        dp = self.root / 'table_ws.json'
        dp.write_text(json.dumps(draft, ensure_ascii=False), encoding='utf-8')

        # 1) Without Auto-Fit: must detect large_bottom_whitespace and highlight it on contact-sheet-01.png
        out_no_af = self.root / 'out_no_af'
        stats_no = preview(dp, out_no_af, images=True, use_cache=False, fast=True, auto_fit=False, emit_json=False)
        ws_before = [a for a in stats_no['visual_anomalies'] if a['kind'] == 'large_bottom_whitespace']
        self.assertTrue(ws_before, f'Expected large_bottom_whitespace before auto-fit, got {stats_no["visual_anomalies"]}')
        self.assertEqual(stats_no['auto_fit_actions'], [])
        self.assertTrue((out_no_af / 'contact-sheet-01.png').is_file())
        # Verify red border pixels exist on the contact sheet marking the anomalous page
        with Image.open(out_no_af / 'contact-sheet-01.png') as cs_img:
            raw_rgb = cs_img.convert('RGB').tobytes()
            has_red_border = any(
                raw_rgb[i] > 200 and raw_rgb[i + 1] < 60 and raw_rgb[i + 2] < 60
                for i in range(0, len(raw_rgb), 3)
            )
            self.assertTrue(has_red_border, 'Contact sheet should draw a red highlight border for anomalous pages')
        # Fast mode exports high-res PNG for anomalous page(s)
        self.assertTrue(stats_no['anomalies_summary']['anomaly_page_images'])

        # 2) With Auto-Fit: automatically enables allow_split=True and eliminates the bottom whitespace!
        out_af = self.root / 'out_af'
        stats_af = preview(dp, out_af, images=True, use_cache=False, fast=True, auto_fit=True, emit_json=False)
        self.assertEqual(stats_af['errors'], [], stats_af['errors'])
        self.assertTrue(
            any(a['kind'] == 'enable_table_allow_split' for a in stats_af['auto_fit_actions']),
            stats_af['auto_fit_actions'],
        )
        ws_after = [a for a in stats_af['visual_anomalies'] if a['kind'] == 'large_bottom_whitespace']
        self.assertEqual(ws_after, [], f'Expected whitespace eliminated after Auto-Fit, got {ws_after}')
        self.assertTrue((out_af / 'contact-sheet-01.png').is_file())

    @unittest.skipUnless(_has_tier3(), 'Requires LibreOffice/WinCOM Tier 3 renderer')
    def test_autofit_shrinks_oversized_figure_within_12pct_bounds(self):
        from cdp.render.preview_engine import preview

        # Create a tall-ish figure (1200x1050, ratio 0.875) that at width=14.5cm is 12.7cm tall
        fig_path = self.root / 'tall_fig.png'
        Image.new('RGB', (1200, 1050), '#E2E8F0').save(fig_path, 'PNG')

        para = (
            '在多节点同步调度实验中，系统按固定采样窗口记录了任务排队长度与内存水位变化，'
            '并通过滑动平均滤波消除短时抖动，确保各组观测结果具备稳定可复现性。'
        )
        draft = {
            'profile': 'generic',
            'stage': 'complete',
            'title': '超大插图留白自愈测试',
            'cover': False,
            'toc': False,
            'blocks': [
                {'h': '1　架构与实测'},
                para,
                para + '（第二阶段说明）',
                para + '（第三阶段说明）',
                para + '（第四阶段说明）',
                para + '（第五阶段说明）',
                {
                    'figure': '系统整体调度时序图',
                    'file': 'tall_fig.png',
                    'width': 14.5,
                    'lead': '整体调度流程如{ref}所示。',
                    'analysis': '由{ref}可见各调度阶段时序清晰。',
                },
                para + '（后续分析补充）',
            ],
            'claims': [{'text': '由图1可见各调度阶段时序清晰', 'basis': 'provided', 'evidence': '合成测试'}],
            'references': [],
            'sources': [],
        }
        dp = self.root / 'fig_ws.json'
        dp.write_text(json.dumps(draft, ensure_ascii=False), encoding='utf-8')

        out_no = self.root / 'fig_no_af'
        st_no = preview(dp, out_no, images=False, use_cache=False, auto_fit=False, emit_json=False)
        ws_no = [a for a in st_no['visual_anomalies'] if a['kind'] == 'large_bottom_whitespace']

        out_yes = self.root / 'fig_af'
        st_yes = preview(dp, out_yes, images=True, use_cache=False, fast=True, auto_fit=True, emit_json=False)
        self.assertEqual(st_yes['errors'], [], st_yes['errors'])
        if ws_no:
            fig_acts = [a for a in st_yes['auto_fit_actions'] if a['kind'] == 'adjust_figure_width']
            self.assertTrue(fig_acts, st_yes['auto_fit_actions'])
            for act in fig_acts:
                self.assertGreaterEqual(act['to_cm'], 9.5)
                self.assertGreaterEqual(act['delta_pct'], -12.5)
                self.assertLess(act['to_cm'], act['from_cm'])


if __name__ == '__main__':
    unittest.main()
