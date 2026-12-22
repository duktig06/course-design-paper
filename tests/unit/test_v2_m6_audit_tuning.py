"""M6 unit tests: manuscript filename/extension exemption, consecutive duplicate exhibit lead detection,
evidence standard/algorithm numeric exemption, and check_all sibling layout.json auto-association."""
from __future__ import annotations

import json
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
if str(ROOT / 'scripts') not in sys.path:
    sys.path.insert(0, str(ROOT / 'scripts'))


class M6AuditTuningTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory(prefix='cdp_m6_')
        self.root = Path(self._tmp.name)

    def tearDown(self):
        self._tmp.cleanup()

    def test_manuscript_exempts_file_extensions_and_catches_duplicate_lead(self):
        from cdp.audit.manuscript import check_manuscript

        md = self.root / 'paper.md'
        md.write_text(
            '# 1 系统设计\n\n'
            '系统前端基于 HTML 与 CSS 实现，模板文件为 index.html 与 style.css，数据导出为 JSON 并保存在 config.json 和 app.db 中，截图保存为 result.png（PNG 格式）。\n\n'
            '整体架构如表1所示，包含接入层与服务层。\n\n'
            '完整模块职责对照见表1。\n\n'
            '表1　系统模块职责\n\n'
            '由表1可见各层分工明确。\n',
            encoding='utf-8',
        )
        res = check_manuscript(md)
        casing_flags = [f for f in res['consistency_flags'] if f['kind'] == '术语大小写不一致']
        self.assertEqual(casing_flags, [], f'File extensions should not collide with acronyms: {casing_flags}')
        dup_leads = [e for e in res['exhibit_issues'] if e['kind'] == '重复引导同一图表']
        self.assertEqual(len(dup_leads), 1, res['exhibit_issues'])

    def test_evidence_quantities_exempts_standards_and_algorithms(self):
        import evidence

        text = (
            '系统遵循 GB/T 7714-2015 与 RFC 9110 及 FIPS 180-4 规范，'
            '使用 SHA-256、AES-256、HTTP/1.1、TLS 1.3 和 SQLite 3.x，实测延迟为 42.5 ms。'
        )
        qs = evidence.quantities(text)
        raw_vals = set(qs.values())
        self.assertIn('42.5 ms', raw_vals)
        for exempt in ('7714', '2015', '9110', '180', '4', '256', '1.1', '1.3', '3'):
            self.assertFalse(any(exempt == str(k[0]) for k in qs), f'Standard/algo number leaked into quantities: {qs}')

    def test_check_all_auto_associates_matching_sibling_layout_json(self):
        import hashlib
        from cdp.audit.gate import run_all
        from cdp.builder import Report

        draft = {
            'profile': 'generic',
            'stage': 'complete',
            'title': '自动关联分页记录测试',
            'toc': False,
            'blocks': [{'h': '1　结论'}, '本段用于验证同目录 layout.json 自动关联功能。'],
            'claims': [{'text': '本段用于验证同目录 layout.json 自动关联功能', 'basis': 'provided', 'evidence': '测试'}],
            'references': [],
            'sources': [],
        }
        dp = self.root / 'draft.json'
        dp.write_text(json.dumps(draft, ensure_ascii=False), encoding='utf-8')
        docx_p = self.root / 'report.docx'
        Report(draft, self.root).build().save(docx_p)
        sha = hashlib.sha256(docx_p.read_bytes()).hexdigest()

        from cdp.audit.docx_audit import draft_digest
        layout = {
            'document_sha256': sha,
            'draft_sha256': draft_digest(draft),
            'physical_pages': 2,
            'body_first': 2,
            'body_last': 2,
            'body_pages': 1,
            'entries': [],
            'review': [],
            'table_errors': [],
        }
        (self.root / 'layout.json').write_text(json.dumps(layout, ensure_ascii=False), encoding='utf-8')

        # Do NOT pass --layout explicitly; check_all must auto-match sibling layout.json!
        res = run_all(docx_p, draft=dp, layout=None)
        self.assertTrue(res['scope']['layout'])
        self.assertTrue(res['scope'].get('layout_auto_matched'))
        self.assertFalse(any('未提供 layout.json' in w for w in res['warnings']), res['warnings'])
        self.assertTrue(res['passed'], res['blocking_errors'])


if __name__ == '__main__':
    unittest.main()
