"""M3 acceptance tests: zero tool fingerprints, restrained keep_with_next, table alignment decoupling,
left-aligned references, optional lead, idempotent note prefix, custom cover_fields, code style."""
from __future__ import annotations

import json
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from docx.oxml.ns import qn
from docx.shared import Pt
from PIL import Image

ROOT = Path(__file__).resolve().parents[2]
if str(ROOT / 'scripts') not in sys.path:
    sys.path.insert(0, str(ROOT / 'scripts'))


class M3WordPurityAndLayoutTests(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory(prefix='cdp_m3_')
        self.root = Path(self._tmp.name)
        self.fig = self.root / 'arch.png'
        Image.new('RGB', (480, 300), '#FFFFFF').save(self.fig, 'PNG')

    def tearDown(self):
        self._tmp.cleanup()

    def test_zero_tool_fingerprints_and_native_styles(self):
        from cdp.audit.docx_audit import check
        from cdp.builder import Report

        draft = {
            'profile': 'generic',
            'stage': 'complete',
            'title': '零指纹原生样式测试',
            'toc': False,
            'meta': {'name': '测试作者'},
            'blocks': [
                {'h': '1　系统设计'},
                '本节阐述核心模块设计与实现细节。',
                {'code': 'def add(a, b):\n    return a + b'},
            ],
            'claims': [{'text': '本节阐述核心模块设计与实现细节', 'basis': 'provided', 'evidence': '单元测试'}],
            'references': [],
            'sources': [],
        }
        out = self.root / 'pure.docx'
        Report(draft, self.root).build().save(out)

        doc = Document(out)
        self.assertEqual(doc.core_properties.identifier, '')
        self.assertEqual(doc.core_properties.version, '')
        self.assertEqual(doc.core_properties.author, '')
        with zipfile.ZipFile(out) as zf:
            core_xml = zf.read('docProps/core.xml').decode('utf-8')
            styles_xml = zf.read('word/styles.xml').decode('utf-8')
            doc_xml = zf.read('word/document.xml').decode('utf-8')
            self.assertNotIn('course-design-paper', core_xml)
            self.assertNotIn('ReportBody', styles_xml)
            self.assertNotIn('ReportCode', styles_xml)
            self.assertNotIn('ReportBody', doc_xml)
            self.assertNotIn('ReportCode', doc_xml)

        au = check(out, draft, base_dir=self.root)
        self.assertEqual(au['errors'], [], au['errors'])

    def test_medium_table_auto_split_and_restrained_keep_with_next(self):
        from cdp.audit.docx_audit import check
        from cdp.builder import Report

        rows = [['编号', '指标', '数值']] + [[str(i), f'项目{i}', f'{i * 10}'] for i in range(1, 8)]  # 8 rows
        draft = {
            'profile': 'generic',
            'stage': 'complete',
            'title': '中等表格自动跨页与克制keep_with_next测试',
            'toc': False,
            'blocks': [
                {'h': '1　实验数据'},
                {
                    'table': '八行指标汇总',
                    'lead': '实验采集的八行对比数据见{ref}。',
                    'widths': [2, 4, 3],
                    'rows': rows,
                    'analysis': '由{ref}可见各指标随编号线性递增。',
                },
            ],
            'claims': [{'text': '由表1可见各指标随编号线性递增', 'basis': 'provided', 'evidence': '测试'}],
            'references': [],
            'sources': [],
        }
        out = self.root / 'med_table.docx'
        rep = Report(draft, self.root)
        doc = rep.build()
        doc.save(out)

        # Lead paragraph must NOT have keep_with_next=True
        lead_p = next(p for p in doc.paragraphs if '八行对比数据见' in p.text)
        self.assertFalse(lead_p.paragraph_format.keep_with_next)

        # Medium 8-row table must auto-split with tblHeader, row 0 keep_with_next=True, interior rows False
        body_tbl = doc.tables[-1]
        self.assertEqual(len(body_tbl.rows), 8)
        self.assertTrue(body_tbl.rows[0]._tr.xpath('./w:trPr/w:tblHeader'))
        self.assertTrue(body_tbl.rows[0].cells[0].paragraphs[0].paragraph_format.keep_with_next)
        for r_idx in range(1, 7):
            self.assertFalse(body_tbl.rows[r_idx].cells[0].paragraphs[0].paragraph_format.keep_with_next)
            self.assertTrue(body_tbl.rows[r_idx]._tr.xpath('./w:trPr/w:cantSplit'))

        au = check(out, draft, base_dir=self.root)
        self.assertEqual(au['errors'], [], au['errors'])

    def test_table_header_and_body_alignment_decoupled_with_compliance(self):
        from cdp.audit.compliance import build_compliance_report
        from cdp.audit.docx_audit import check
        from cdp.builder import Report
        import presets

        draft = presets.build_preset_draft('gb-thesis', title='表头表体对齐解耦测试', no_cover=True)
        rset = draft['teacher']['rules'][0]['set']
        rset['words'] = [10, None]
        rset['references'] = [1, None]
        rset['abstract'] = False
        for k in ('abstract_words', 'abstract_en_words', 'keywords', 'abstract_layout', 'abstract_page_num'):
            rset.pop(k, None)
        rset['toc'] = False
        rset.pop('toc_depth', None)
        rset.pop('toc_page_num', None)
        for k in ('abstract', 'abstract_en', 'keywords', 'keywords_en'):
            draft.pop(k, None)
        draft.update(
            stage='complete',
            blocks=[
                {'h': '1　实验对比'},
                '对比实验参数配置参照文献[1]，下面展示各指标实测数据。',
                {
                    'table': '多列对齐测试表',
                    'lead': '不同指标的定量对比见{ref}。',
                    'widths': [3, 3, 3],
                    'align': ['left', 'right', 'center'],
                    'rows': [
                        ['方法', '延迟(ms)', '状态'],
                        ['基线', '120.5', '正常'],
                        ['优化', '38.2', '正常'],
                    ],
                    'analysis': '由{ref}可见优化方法延迟更低。',
                },
            ],
            references=['张三. 性能测试方法研究[J]. 测试学报, 2024, 1(1): 1-5. https://example.org/very-long-url-segment-test'],
            sources=[{'title': '性能测试方法研究', 'local_id': 'S1', 'locator': '第2页', 'checked': 'fulltext', 'claim': '对比实验参数配置参照文献[1]'}],
            claims=[{'text': '由表1可见优化方法延迟更低', 'basis': 'provided', 'evidence': '测试'}],
        )
        draft['teacher']['criteria'] = [{'source': '测试', 'item': '格式核对', 'status': 'verified', 'where': '优化方法延迟更低', 'evidence': '测试'}]
        draft_path = self.root / 'align_draft.json'
        draft_path.write_text(json.dumps(draft, ensure_ascii=False), encoding='utf-8')

        out = self.root / 'align.docx'
        Report(draft, self.root).build().save(out)

        doc = Document(out)
        tbl = doc.tables[0]
        # Row 0 header strictly follows table_header (center)
        self.assertEqual([c.paragraphs[0].alignment for c in tbl.rows[0].cells], [Align.CENTER, Align.CENTER, Align.CENTER])
        # Row 1 body strictly follows align: ['left', 'right', 'center']
        self.assertEqual([c.paragraphs[0].alignment for c in tbl.rows[1].cells], [Align.LEFT, Align.RIGHT, Align.CENTER])

        # Reference paragraph defaults to left-aligned
        ref_p = next(p for p in doc.paragraphs if '性能测试方法研究' in p.text)
        self.assertEqual(ref_p.alignment, Align.LEFT)

        au = check(out, draft, base_dir=self.root)
        self.assertEqual(au['errors'], [], au['errors'])
        comp = build_compliance_report(out, draft_path=draft_path)
        self.assertTrue(comp['passed'], [r for r in comp['items'] if r['status'] == 'FAIL'])

    def test_optional_lead_idempotent_note_cover_fields_and_code_style(self):
        from cdp.audit.docx_audit import check
        from cdp.builder import Report

        draft = {
            'profile': 'teacher',
            'stage': 'complete',
            'title': '可选引导句与自定义封面及代码样式测试',
            'meta': {'course': '软件工程', 'term': '2026年秋季', 'major_class': '计科2301班', 'name': '王五'},
            'cover_fields': [
                ['课程名称', 'course'],
                ['学　　期', 'term'],
                ['专业班级', 'major_class'],
                ['学生姓名', 'name'],
            ],
            'blocks': [
                {'h': '1　架构与实现'},
                '系统整体分层架构如{fig:sys_arch}所示，涵盖接入层与存储层。',
                {
                    'label': 'sys_arch',
                    'figure': '系统分层架构',
                    'file': 'arch.png',
                    'width': 10.0,
                    'note': '图注：由本机脚本生成，无冗余前缀。',
                    'analysis': '结合{ref}可见各模块边界清晰。',
                },
                {
                    'code': 'x = "' + ('a' * 95) + '"\nprint(x)',
                    'caption': '代码清单1　核心逻辑示例',
                },
            ],
            'claims': [{'text': '结合图1可见各模块边界清晰', 'basis': 'provided', 'evidence': '测试'}],
            'references': [],
            'sources': [],
            'teacher': {
                'rules': [{
                    'source': '自定义代码规范',
                    'set': {
                        'toc': False,
                        'code': {'cn': '宋体', 'latin': 'Courier New', 'pt': 10.5, 'bg_color': 'EEF2F6', 'max_line_chars': 80},
                    },
                }],
                'criteria': [{'source': '规范', 'item': '代码五号宋体', 'status': 'verified', 'where': '各模块边界清晰', 'evidence': '测试'}],
                'decisions': [],
                'unresolved': [],
            },
        }
        out = self.root / 'custom.docx'
        rep = Report(draft, self.root)
        doc = rep.build()
        doc.save(out)

        # Cover fields customized to 4 rows
        cov_tbl = doc.tables[0]
        self.assertEqual(len(cov_tbl.rows), 4)
        self.assertEqual(cov_tbl.rows[0].cells[0].text.strip(), '课程名称：')
        self.assertEqual(cov_tbl.rows[0].cells[1].text.strip(), '软件工程')
        self.assertEqual(cov_tbl.rows[1].cells[1].text.strip(), '2026年秋季')

        # Idempotent note prefix: no "注：图注："
        note_ps = [p.text for p in doc.paragraphs if '由本机脚本生成' in p.text]
        self.assertEqual(note_ps, ['图注：由本机脚本生成，无冗余前缀。'])

        # Configurable code style applied + over-wide line diagnostic emitted
        code_p = next(p for p in doc.paragraphs if 'print(x)' in p.text)
        self.assertEqual(code_p.runs[0].font.size, Pt(10.5))
        self.assertEqual(code_p.runs[0].font.name, 'Courier New')
        shd = code_p._p.find(qn('w:pPr') + '/' + qn('w:shd'))
        self.assertIsNotNone(shd)
        self.assertEqual(shd.get(qn('w:fill')), 'EEF2F6')
        self.assertTrue(rep.code_warnings)

        # Audit passes with omitted lead and deduplicated note
        au = check(out, draft, base_dir=self.root)
        self.assertEqual(au['errors'], [], au['errors'])

        # Omitting lead when previous paragraph does NOT reference the exhibit must fail
        bad_draft = json.loads(json.dumps(draft))
        bad_draft['blocks'][1] = '本段未提及任何图表编号。'
        with self.assertRaises(ValueError):
            Report(bad_draft, self.root).build()


if __name__ == '__main__':
    unittest.main()
