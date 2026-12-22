"""Offline regression checks with synthetic documents. No network, renderer or user data."""
import json
import io
from unittest.mock import patch
from urllib.error import HTTPError
import cite
import tempfile
import unittest
import zipfile
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm
from PIL import Image
from audit import check, draft_digest
from check_all import run_all
from cite import audit_file as cite_audit, check_gbt7714, import_refs
import compat_harness
import compliance_report
import diagram
import doctor
import eval_suite
import evidence
from init_draft import build_draft, build_plan, from_markdown
from manuscript import check_manuscript
import native
import presets
from report import Report
import session
import setup_env
import teacher
from template import change, extract_rules, merge_back, merge_front, scan, validate_ooxml


class PaperTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.root = Path(tmp.name)
        self.path = self.root / '中文 样稿.docx'
        self.d = dict(
            profile='generic',
            stage='complete',
            title='范围核查',
            document_type='实验报告',
            toc=False,
            blocks=[{'h': '方法'}, '按记录分组。'],
            claims=[dict(text='按记录分组', basis='provided', evidence='测试记录第一段')],
        )

    def audit(self):
        Report(self.d, self.root).build().save(self.path)
        return check(self.path, self.d)

    def test_short_report(self):
        result = self.audit()
        self.assertFalse(result['errors'])
        self.assertEqual(result['body']['units'], 5)
        self.assertIn('实验报告', [p.text for p in Document(self.path).paragraphs])
        self.assertFalse(validate_ooxml(self.path))

    def test_markdown_literal_blocks_and_pipes(self):
        path = self.root / '技术稿.md'
        path.write_text('# 主题\n## 方法\n````py\n# example\n[^id]: literal\n```\n````\n'
                        '|变量|含义|\n|---|---|\n|a\\|b|或|\n||空|\n'
                        '正文[^a]\n[^a]: 脚注\n$$x+y$$\n', encoding='utf-8')
        d = from_markdown(path)
        self.assertEqual(d['title'], '主题')
        self.assertEqual(d['footnotes'], ['脚注'])
        self.assertEqual(d['blocks'][1]['code'], '# example\n[^id]: literal\n```')
        self.assertEqual(d['blocks'][2]['rows'][1:], [['a|b','或'],['','空']])
        self.assertEqual(d['blocks'][-1], {'latex':'x+y'})

    def test_markdown_rejects_data_loss_with_line_numbers(self):
        path = self.root / '错误.md'
        for body,line in [('~~~\n# 正文',2),('$$x\n## 后文',2),
                          ('|甲|乙|\n|---|---|\n|值|',4),('|甲|乙|\n|---|\n|值|',3),
                          ('[^a]: 前\n[^a]: 后',3)]:
            with self.subTest(body=body):
                path.write_text('# 标题\n'+body,encoding='utf-8')
                with self.assertRaisesRegex(ValueError,f'第 {line} 行'):
                    from_markdown(path)

    def test_course_title_and_teacher_abstract(self):
        self.d.pop('toc')
        self.d.update(profile='teacher', meta={'course':'测试课'}, abstract=['第一段。','第二段。'],
                      teacher=dict(rules=[dict(source='测试',set=dict(toc=False,abstract_words=[8,8]))],
                                   criteria=[dict(item='方法', source='任务', status='verified',
                                                  where='按记录分组', evidence='记录')]))
        self.assertEqual(self.audit()['errors'], [])

    def test_bad_host_observations(self):
        path = self.root / 'host.json'
        for scenario in (None, [], {'outline_only':'yes'}):
            path.write_text(json.dumps(dict(host='mock', version='test', scenarios=scenario)), 'utf-8')
            self.assertFalse(compat_harness.assess_observations(path)['passed'])

    def test_missing_stage(self):
        del self.d['stage']
        self.assertTrue(self.audit()['errors'])
        self.assertEqual(Document(self.path).core_properties.content_status, 'Draft')
        self.d['stage'] = 'complete'
        self.assertTrue(check(self.path, self.d)['errors'])

    def test_abstract_is_not_proof(self):
        self.d.update(abstract='摘要独有')
        self.d['claims'][0]['text'] = '摘要独有'
        self.assertTrue(self.audit()['errors'])

    def test_appendix_is_not_proof(self):
        self.d.update(appendix=['另附原始记录。'])
        self.d['claims'][0]['text'] = '另附原始记录'
        result = self.audit()
        self.assertTrue(result['errors'])
        self.assertEqual(result['body']['units'], 5)

    def test_literature_needs_matching_paragraph_and_cite_ids(self):
        self.d['claims'][0]['basis'] = 'literature'
        self.d['claims'][0]['cite_ids'] = [1]
        self.d.update(
            references=[
                '张三. 样稿甲[J]. 测试学报, 2024, 1(1): 1-5.',
                '李四. 样稿乙[J]. 测试学报, 2024, 1(2): 6-10.',
            ],
            sources=[
                dict(title='样稿甲', local='样稿1', locator='第1页', checked='fulltext', claim='按记录分组'),
                dict(title='样稿乙', local='样稿2', locator='第6页', checked='fulltext', claim='第二段'),
            ],
        )
        # Cite [2] in first paragraph and [1] in second -> cite_ids=[1] must fail on first paragraph!
        self.d['blocks'] = [{'h': '方法'}, '按记录分组[2]。', '第二段[1]。']
        # Need citation order 1 then 2 for report.py; test with [1] in second para failing when cite_ids=[2]
        self.d['blocks'] = [{'h': '方法'}, '按记录分组[1]。', '第二段[2]。']
        self.d['claims'][0]['cite_ids'] = [2]
        self.assertTrue(self.audit()['errors'])
        self.d['claims'][0]['cite_ids'] = [1]
        self.assertFalse(self.audit()['errors'])

    def test_explicit_bounds(self):
        self.d.update(body_target=[6, 8], target_reason='测试要求')
        self.assertTrue(self.audit()['errors'])
        self.d['body_target'] = [5, 8]
        self.assertFalse(self.audit()['errors'])

    def test_teacher_limit(self):
        self.d.pop('toc')
        self.d.update(
            profile='teacher',
            teacher=dict(
                rules=[dict(source='测试要求', set=dict(words=[None, 4], toc=False, cover=False))],
                criteria=[dict(item='方法', source='任务', status='verified', where='按记录分组', evidence='记录')],
            ),
        )
        self.assertTrue(self.audit()['errors'])
        self.d['teacher']['rules'][0]['set']['words'] = [None, 5]
        self.assertFalse(self.audit()['errors'])

    def test_draft_binding(self):
        digest = draft_digest(self.d)
        self.assertEqual(digest, draft_digest(dict(self.d, pages={'1': 1}, body_pages=1)))
        self.d['claims'][0]['evidence'] = '另一份记录'
        self.assertNotEqual(digest, draft_digest(self.d))

    def test_scoped_copy(self):
        doc = Document()
        p = doc.add_paragraph('仅改')
        p.add_run('这一句')
        doc.save(self.path)
        raw = self.path.read_bytes()
        summary = scan(self.path, summary=True)
        self.assertNotIn('paragraphs', summary)
        out = self.root / '副本.docx'
        plan = dict(sha256=summary['sha256'], replace={'仅改这一句': '修改完毕'})
        change(self.path, plan, out)
        self.assertEqual(Document(out).paragraphs[0].text, '修改完毕')
        self.assertEqual(raw, self.path.read_bytes())
        with self.assertRaises(FileExistsError):
            change(self.path, plan, out)

    def test_track_changes_comments_and_clean_pipeline(self):
        doc = Document()
        doc.core_properties.author = '模板原作者'
        p = doc.add_paragraph('第一处')
        p.add_run('待改词')
        p.add_run('与第二处旧表述。')
        doc.save(self.path)

        # 1) Add review comment on the paragraph
        s0 = scan(self.path, summary=True)
        commented = self.root / '带批注.docx'
        change(
            self.path,
            dict(
                sha256=s0['sha256'],
                comments=[dict(target='待改词', text='请核实术语表达', author='导师')],
            ),
            commented,
        )
        s1 = scan(commented, summary=True)
        self.assertEqual(len(s1['comments']), 1)
        self.assertEqual(s1['comments'][0]['author'], '导师')
        self.assertEqual(s1['comments'][0]['anchor']['quote'], '待改词')
        self.assertFalse(s1['ooxml_issues'])

        # 2) Apply TWO native Track Changes in the SAME paragraph (even though it contains a comment anchor!)
        tracked = self.root / '修订版.docx'
        res = change(
            commented,
            dict(
                sha256=s1['sha256'],
                mode='track',
                author='学生修订',
                replace={'待改词': '规范术语', '旧表述': '新表述'},
            ),
            tracked,
        )
        self.assertEqual(len(res['change_log']), 2)
        self.assertFalse(validate_ooxml(tracked))
        with zipfile.ZipFile(tracked) as z:
            xml = z.read('word/document.xml').decode('utf-8')
            self.assertIn('<w:del ', xml)
            self.assertIn('<w:delText ', xml)
            self.assertIn('<w:ins ', xml)

        # 3) Produce clean submission copy (accept revisions, remove comments, scrub metadata)
        s2 = scan(tracked, summary=True)
        self.assertGreaterEqual(s2['parts']['word/document.xml']['revisions'], 4)
        cleaned = self.root / '终稿.docx'
        change(
            tracked,
            dict(
                sha256=s2['sha256'],
                clean=dict(metadata=True, comments=True, accept_revisions=True),
            ),
            cleaned,
        )
        self.assertFalse(validate_ooxml(cleaned))
        s3 = scan(cleaned, summary=True)
        self.assertEqual(s3['comments'], [])
        self.assertEqual(s3['parts']['word/document.xml']['revisions'], 0)
        clean_doc = Document(cleaned)
        self.assertEqual(clean_doc.core_properties.author, '')
        self.assertEqual(clean_doc.paragraphs[0].text, '第一处规范术语与第二处新表述。')

    def test_cite_numeric_author_year_and_importers(self):
        # Numeric audit catching orphan, uncited, order, and GB/T 7714 error
        md_bad = self.root / 'bad.md'
        md_bad.write_text(
            '# 正文\n先引[2]再引[1]与缺失[4]。\n\n# 参考文献\n'
            '[1] 张三. 测试文章[J]. 计算机学报, 2024, 47(1): 10~20.\n'
            '[2] 李四. 另一篇[J]. 软件学报, 2023, 34(2): 1-9.\n'
            '[3] 王五. 未引用文章[M]. 北京: 高等教育出版社, 2022.\n',
            encoding='utf-8',
        )
        r_bad = cite_audit(md_bad, style='numeric', standard='gbt2015')
        self.assertIn(4, r_bad['orphan_citations'])
        self.assertIn(3, r_bad['uncited_references'])
        self.assertTrue(r_bad['order_violations'])
        self.assertTrue(any('~' in e for e in r_bad['errors']))

        # Author-year audit
        md_ay = self.root / 'ay.md'
        md_ay.write_text(
            '# 正文\n已有研究指出（张三, 2023）并且 Smith et al. (2022) 验证了该现象。\n\n'
            '# 参考文献\n'
            '张三. 校园调研[J]. 教育研究, 2023, 12(1): 1-8.\n'
            'SMITH J, LEE K, CHEN M, et al. Empirical Study[J]. Nature, 2022, 600: 10-15.\n',
            encoding='utf-8',
        )
        r_ay = cite_audit(md_ay, style='author-year', standard='gbt2015')
        self.assertFalse(r_ay['errors'])

        # BibTeX + RIS + CSL-JSON import
        bib = self.root / 'refs.bib'
        bib.write_text(
            '@article{k1, author={Zhang, San and Li, Si}, title={Deep Test}, '
            'journal={Journal of Testing}, year={2024}, volume={10}, number={2}, pages={10--20}, doi={10.1000/xyz}}',
            encoding='utf-8',
        )
        imp_bib = import_refs(bib, standard='gbt2025')
        self.assertEqual(imp_bib['count'], 1)
        self.assertIn('[J]', imp_bib['references'][0])
        self.assertIn('DOI:10.1000/xyz', imp_bib['references'][0])
        self.assertEqual(imp_bib['sources'][0]['checked'], 'pending')

        ris = self.root / 'refs.ris'
        ris.write_text('TY  - JOUR\nAU  - 张三\nTI  - 实证研究\nJO  - 统计研究\nPY  - 2024\nVL  - 41\nIS  - 3\nSP  - 12\nEP  - 24\nER  - \n', encoding='utf-8')
        imp_ris = import_refs(ris)
        self.assertEqual(imp_ris['count'], 1)
        self.assertIn('12-24', imp_ris['references'][0])

        csl = self.root / 'refs.json'
        csl.write_text(json.dumps([dict(type='book', title='算法导论', author=[dict(literal='张三')], publisher='机械工业出版社', issued={'date-parts': [[2023]]})], ensure_ascii=False), encoding='utf-8')
        imp_csl = import_refs(csl)
        self.assertIn('[M]', imp_csl['references'][0])

        fi, _ = check_gbt7714('张三. 缺标识, 2024.', 'gbt2015')
        self.assertTrue(fi)

    def test_manuscript_independent_audit(self):
        md = self.root / 'paper.md'
        md.write_text(
            '# 1 引言。\n\n\n'
            '  随着人工智能的快速发展,本文赋能业务闭环并完美解决难题。\n'
            '系统使用 MySQL 存储，并在 Mysql 中查询登陆日志，参见"数据"。\n'
            '图2 未先引用说明\n'
            'TODO 补充实验\n',
            encoding='utf-8',
        )
        res = check_manuscript(md)
        self.assertGreaterEqual(res['summary_counts']['prose'], 2)
        self.assertGreaterEqual(res['summary_counts']['typography'], 3)
        self.assertGreaterEqual(res['summary_counts']['consistency'], 2)
        self.assertGreaterEqual(res['summary_counts']['exhibits'], 2)
        self.assertGreaterEqual(res['summary_counts']['hygiene'], 1)

    def test_rich_inline_list_and_extended_omml_math(self):
        self.d['blocks'] = [
            {'h': '1　方法与模型'},
            '样本量满足{it:p}<0.05，复杂度为O(n{sup:2})，记第{sub:i}组为基准，见式(1)。',
            {'list': ['按记录分组控制变量。', '保留原始读数与误差边界。'], 'ordered': True},
            {
                'math': [
                    {'acc': ['^', 'y']},
                    '=',
                    {'nary': ['∑', 'i=1', 'n', [{'sty': ['bi', 'W']}, {'d': ['(', ')', [{'f': [{'sSub': ['x', 'i']}, 'n']}]]}]]},
                ]
            },
            {'math': [{'sty': ['bi', 'A']}, '=', {'d': ['[', ']', [{'m': [[['1'], ['0']], [['0'], ['1']]]}]]}]},
            {'code': 'print(1)', 'caption': '代码1 最小验证'},
        ]
        self.d['claims'] = [dict(text='按记录分组控制变量', basis='provided', evidence='实验记录第1页')]
        result = self.audit()
        self.assertFalse(result['errors'], result['errors'])
        self.assertFalse(validate_ooxml(self.path))
        with zipfile.ZipFile(self.path) as z:
            xml = z.read('word/document.xml').decode('utf-8')
            self.assertIn('<m:nary>', xml)
            self.assertIn('<m:acc>', xml)
            self.assertIn('<m:m>', xml)
            self.assertIn('<m:d>', xml)

    def test_init_draft_and_check_all_gate(self):
        scaffold = build_draft('generic', '测试脚手架', doc_type='课程论文')
        self.assertEqual(scaffold['stage'], 'draft')
        self.assertEqual(scaffold['document_type'], '课程论文')
        with self.assertRaisesRegex(ValueError, 'profile'):
            build_draft('image')
        with self.assertRaisesRegex(ValueError, '校版'):
            Report(dict(scaffold, hutb='course'), self.root)

        # Build clean report and verify check_all passes + build_plan prefills matching sha256
        Report(self.d, self.root).build().save(self.path)
        draft_file = self.root / 'draft.json'
        draft_file.write_text(json.dumps(self.d, ensure_ascii=False), encoding='utf-8')
        ok_res = run_all(self.path, draft=draft_file)
        self.assertTrue(ok_res['passed'], ok_res['blocking_errors'])
        self.assertTrue(ok_res['next_actions'])

        plan = build_plan(self.path, mode='track')
        self.assertEqual(plan['sha256'], scan(self.path, summary=True)['sha256'])

        # Dirty markdown triggers blocking errors and prioritized next_actions
        bad_md = self.root / 'dirty.md'
        bad_md.write_text('# 1 概述\n引用了缺失文献[2]。TODO 补全。\n\n# 参考文献\n[1] 张三. 测试[J]. 学报, 2024, 1(1): 1-5.\n', encoding='utf-8')
        bad_res = run_all(bad_md)
        self.assertFalse(bad_res['passed'])
        self.assertTrue(any('占位符' in a for a in bad_res['next_actions']))

        # Unedited scaffold must never pass audit or check_all even if stage is forced to complete
        raw_scaffold = build_draft('generic', '未替换题目')
        raw_scaffold['stage'] = 'complete'
        raw_scaffold['toc'] = False
        scaf_docx = self.root / 'scaffold.docx'
        Report(raw_scaffold, self.root).build().save(scaf_docx)
        self.assertIn('发现示例或待补内容', check(scaf_docx, raw_scaffold)['errors'])

    def test_toc_table_citations_and_backmatter_boundaries(self):
        # Uncached TOC + spaced citations [1, 2] + in-table citation [3] + [0, 1] interval must pass cite & manuscript cleanly
        d = dict(
            profile='generic',
            stage='draft',
            title='图像增强对比研究',
            abstract='将像素归一化到[0, 1]区间并在[224, 224]尺寸下评估去噪指标。' * 12,
            keywords=['图像增强', '去噪', '客观指标'],
            abstract_en='We normalize pixels into [0, 1] and evaluate denoising metrics on [224, 224] inputs.',
            keywords_en=['enhancement', 'denoising', 'metrics'],
            meta=dict(category='A'),
            blocks=[
                {'h': '1　绪论'},
                '既有方法在归一化区间[0, 1]上完成对比[1, 2]。',
                {
                    'table': '基线对比',
                    'lead': '各算法表现见{ref}。',
                    'widths': [2, 2, 2],
                    'rows': [['方法', '分辨率', 'PSNR/dB'], ['文献方案[3]', '224×224', '31.4']],
                    'analysis': '由{ref}可见改进核在保持边缘细节时提升了信噪比。',
                },
                {'h': '2　系统需求与总体设计'}, '记录需求与模块划分。',
                {'h': '3　核心算法设计与实现'}, '记录核函数与边界处理。',
                {'h': '4　软件系统设计与实现'}, '记录交互参数与导出检查。',
                {'h': '5　实验结果与分析'}, '记录同条件对照实验。',
                {'h': '6　总结与展望'}, '总结指标与局限。',
            ],
            references=[
                '张三, 李四, 王五, 等. 图像滤波研究[J]. 计算机学报, 2024, 47(1): 1-10.',
                '李四. 边缘保持算法[J]. 软件学报, 2023, 34(2): 11-20.',
                'SMITH J, DOE A. Fast Denoising[J]. IEEE TIP, 2023, 32: 100-112.',
            ],
            appendix=[{'h': '附录A　分工'}, '独立完成。', {'h': '附录B　资源披露'}, '无外部权重。'],
        )
        out = self.root / 'image_draft.docx'
        # Pass symlink-eligible non-resolved path to ensure Report resolves base cleanly
        Report(d, Path(str(self.root))).build().save(out)
        ca = cite_audit(out)
        self.assertFalse(ca['errors'], ca['errors'])
        self.assertFalse(ca['warnings'], ca['warnings'])
        ms = check_manuscript(out)
        self.assertEqual(ms['summary_counts']['consistency'], 0, ms['consistency_flags'])

        # A trailing review form should not be parsed as another reference.
        doc = Document(out)
        doc.add_section()
        doc.add_paragraph('指导教师评审表')
        doc.add_table(rows=1, cols=1).cell(0,0).text = '评阅意见'
        doc.save(out)
        self.assertFalse(cite_audit(out)['errors'])

    def test_combined_comment_and_track_plus_theme_font_and_track_off(self):
        doc = Document()
        # Inject trackRevisions in settings.xml and eastAsiaTheme on a run (simulating native MS Word DengXian theme)
        doc.settings.element.append(OxmlElement('w:trackRevisions'))
        p = doc.add_paragraph()
        r = p.add_run('此处原句需同时加批注并修订。')
        r._r.get_or_add_rPr().get_or_add_rFonts().set(qn('w:eastAsiaTheme'), 'minorEastAsia')
        doc.save(self.path)

        # teacher.format_or_check must flag theme font, then strip it when formatting
        st = teacher.style({}, 'body')
        errs = []
        teacher.format_or_check(p, st, errs, '段1')
        self.assertTrue(errs)
        teacher.format_or_check(p, st)
        errs_after = []
        teacher.format_or_check(p, st, errs_after, '段1')
        self.assertFalse(errs_after)

        # Single plan applying both comment AND tracked replacement to the same paragraph
        s0 = scan(self.path, summary=True)
        both_out = self.root / 'both.docx'
        change(
            self.path,
            dict(
                sha256=s0['sha256'],
                mode='track',
                author='审阅人',
                replace={'原句': '修订句'},
                comments=[dict(target='同时加批注', text='核对此处逻辑')],
            ),
            both_out,
        )
        self.assertFalse(validate_ooxml(both_out))
        s1 = scan(both_out, summary=True)
        self.assertEqual(len(s1['comments']), 1)
        self.assertGreaterEqual(s1['parts']['word/document.xml']['revisions'], 2)

        # Clean pass must accept revisions, drop comments, AND turn off w:trackRevisions
        clean_out = self.root / 'clean_final.docx'
        change(
            both_out,
            dict(sha256=s1['sha256'], clean=dict(metadata=True, comments=True, accept_revisions=True)),
            clean_out,
        )
        self.assertFalse(validate_ooxml(clean_out))
        with zipfile.ZipFile(clean_out) as z:
            self.assertNotIn('trackRevisions', z.read('word/settings.xml').decode('utf-8'))

    def test_diagram_and_doi_and_inventory_helpers(self):
        self.assertEqual(evidence.clean_doi('https://doi.org/10.1038/nature14539'), '10.1038/nature14539')
        self.assertEqual(evidence.clean_doi('DOI: 10.1000/xyz'), '10.1000/xyz')
        sample_py = self.root / 'app.py'
        sample_py.write_text('def solve():\n    return 42\n', encoding='utf-8')
        inv = list(evidence.inventory(self.root))
        self.assertTrue(any(item['file'] == 'app.py' and item.get('symbols') for item in inv))

        if diagram.find_cjk_font():
            diag_dir = self.root / 'diag_out'
            diagram.build(
                {'layers': [[['ui', '展示层']], [['svc', '业务层']]], 'edges': [['ui', 'svc']]},
                diag_dir,
            )
            self.assertTrue((diag_dir / 'diagram.drawio').is_file())
            self.assertTrue((diag_dir / 'diagram.png').is_file())

    def test_verbatim_source_quote_and_session_eval_compat(self):
        # 1) Verbatim quote verification against a local source file
        src_txt = self.root / 'paper1.txt'
        src_txt.write_text('实验表明在2000条样本上查询延迟降低至29ms。', encoding='utf-8')
        self.assertTrue(evidence.verify_quote_in_file(src_txt, '查询延迟降低至29ms')['found'])
        self.assertFalse(evidence.verify_quote_in_file(src_txt, '不存在的捏造结论')['found'])

        # 2) Cross-session continuation workspace: init -> edit chapters with [@key] -> lock -> brief -> merge
        ws = self.root / 'thesis_ws'
        session.init_workspace(ws, profile='generic', title='跨会话测试论文')
        (ws / 'bib_pool.json').write_text(json.dumps({
            'b_second': {
                'reference': '李四. 后端缓存[J]. 软件学报, 2024, 35(2): 10-20.',
                'source': {'title': '后端缓存', 'local': 'paper1.txt', 'locator': '第10页', 'checked': 'fulltext', 'claim': '缓存策略见', 'quote': '查询延迟降低至29ms'},
            },
            'a_first': {
                'reference': '张三. 索引优化[J]. 计算机学报, 2024, 47(1): 1-9.',
                'source': {'title': '索引优化', 'local': 'paper1.txt', 'locator': '第1页', 'checked': 'fulltext', 'claim': '索引设计见', 'quote': '查询延迟降低至29ms'},
            },
        }, ensure_ascii=False), encoding='utf-8')
        manifest = json.loads((ws / 'manifest.json').read_text('utf-8'))
        manifest['base']['stage'] = 'complete'
        manifest['base']['toc'] = False
        manifest['metrics'] = {'延迟': '29ms'}
        manifest['chapters'] = manifest['chapters'][:2]
        (ws / 'manifest.json').write_text(json.dumps(manifest, ensure_ascii=False), encoding='utf-8')
        (ws / 'chapters/01.json').write_text(json.dumps({
            'id': 1, 'title': '1　绪论',
            'blocks': [{'h': '1　绪论'}, '索引设计见[@a_first]，查询延迟降至29ms。'],
            'claims': [{'text': '索引设计见', 'basis': 'literature', 'cite_keys': ['a_first'], 'evidence': 'paper1.txt'}],
            'open_gaps': [],
        }, ensure_ascii=False), encoding='utf-8')
        (ws / 'chapters/02.json').write_text(json.dumps({
            'id': 2, 'title': '2　缓存',
            'blocks': [{'h': '2　缓存'}, '缓存策略见[@b_second]。'],
            'claims': [], 'open_gaps': [],
        }, ensure_ascii=False), encoding='utf-8')
        session.lock_chapter(ws, 1)
        br = session.brief(ws)
        self.assertEqual(br['next_chapter'], 'chapters/02.json')
        self.assertFalse(br['drift_alerts'])
        merged_path = self.root / 'merged.json'
        mres = session.merge_workspace(ws, merged_path)
        self.assertTrue(mres['merged'], mres)
        self.assertEqual(mres['citation_map'], {'a_first': 1, 'b_second': 2})
        merged_d = json.loads(merged_path.read_text('utf-8'))
        out_doc = self.root / 'merged.docx'
        Report(merged_d, self.root).build().save(out_doc)
        self.assertFalse(check(out_doc, merged_d, base_dir=self.root)['errors'])

        # 3) Built-in 4-genre academic quality benchmark & cross-agent compatibility audit
        bm = eval_suite.run_builtin_benchmark()
        self.assertEqual(bm['passed'], bm['total'], bm)
        comp = compat_harness.validate_skill_package()
        self.assertTrue(comp['valid'], comp['issues'])


    def numeric_draft(self):
        self.d.update(
            blocks=[{'h':'甲章'}, '覆盖率为85%[1]。', {'h':'乙章'},
                    dict(table='编号验证',lead='见{ref}。',rows=[['项目','记录'],['对照','乙组[2]']],
                         analysis='两组对比见[1, 2]。'), {'code':'array[900]'}, '尺寸[224, 224]、区间[0, 1]。'],
            references=['李甲. 甲组记录[J]. 资料, 2020, 1(1): 1-2.', '王乙. 乙组记录[J]. 资料, 2021, 1(2): 3-4.'],
            sources=[dict(title='甲组记录', local='甲.txt', checked='fulltext', quote='覆盖率为85%', locator='第一段', claim='覆盖率为85%[1]'),
                     dict(title='乙组记录', local='乙.txt', checked='fulltext', quote='乙组使用对照方法', locator='第二段', claim='乙组[2]')],
            claims=[dict(text='覆盖率为85%[1]',basis='literature',cite_ids=[1],evidence='覆盖率为85%'),
                    dict(text='乙组[2]',basis='literature',cite_ids=[2],evidence='第二段')])
        for row in self.d['sources']:
            (self.root/row['local']).write_text(row['quote'],encoding='utf8')
        draft = self.root/'原稿.json'
        draft.write_text(json.dumps(self.d),encoding='utf8')
        return draft

    def test_session_round_trip_and_reorder(self):
        draft = self.numeric_draft()
        ws = self.root/'分章'
        session.init_workspace(ws,draft_path=draft)
        out = self.root/'合并.json'
        self.assertTrue(session.merge_workspace(ws,out)['merged'])
        self.assertEqual(json.loads(out.read_text('utf8')), self.d)
        manifest = ws/'manifest.json'
        data = json.loads(manifest.read_text('utf8'))
        data['chapters'].reverse()
        manifest.write_text(json.dumps(data),encoding='utf8')
        result = session.merge_workspace(ws,out,overwrite=True)
        self.assertEqual(result['citation_map'],{'ref2':1,'ref1':2})
        merged = json.loads(out.read_text('utf8'))
        self.assertEqual(merged['references'],self.d['references'][::-1])
        self.assertEqual(merged['sources'][0]['claim'],'乙组[1]')
        self.assertEqual(merged['claims'][1]['text'],'覆盖率为85%[2]')
        self.assertEqual(merged['blocks'][2],{'code':'array[900]'})
        self.assertEqual(merged['blocks'][3],self.d['blocks'][-1])
        Report(merged,self.root).build().save(self.path)
        self.assertFalse(check(self.path,merged)['errors'])
        self.assertFalse(cite_audit(self.path)['errors'])

    def test_session_protects_targets_and_locked_sources(self):
        ws = self.root/'分章'
        session.init_workspace(ws,draft_path=self.numeric_draft())
        manifest = ws/'manifest.json'
        original = manifest.read_bytes()
        self.assertFalse(session.merge_workspace(ws,manifest,overwrite=True)['merged'])
        self.assertEqual(manifest.read_bytes(),original)
        output = self.root/'已有.json'
        output.write_bytes(b'keep')
        self.assertFalse(session.merge_workspace(ws,output)['merged'])
        session.lock_chapter(ws,1)
        chapter = ws/'chapters/01.json'
        chapter.write_bytes(chapter.read_bytes()+b' ')
        self.assertTrue(session.brief(ws,compact=True)['drift_alerts'])
        self.assertFalse(session.merge_workspace(ws,output,overwrite=True)['merged'])
        self.assertEqual(output.read_bytes(),b'keep')

    def test_locked_metric_conflict_and_subgroup(self):
        errors, warnings = [], []
        settings = dict(metrics={'样本量':80})
        session._check_consistency(settings,[('第一章','样本量为80人。'),('第二章','子样本量为25人。')],errors,warnings)
        self.assertEqual((errors,warnings),([],[]))
        session._check_consistency(settings,[('第一章','样本量为80人。'),('第二章','样本量为120人。')],errors,warnings)
        self.assertTrue(errors)
        self.assertIn('120',errors[0])

    def test_local_evidence_guard(self):
        self.numeric_draft()
        self.assertFalse(self.audit()['errors'])
        original = self.root/'甲.txt'
        original.unlink()
        self.assertTrue(self.audit()['errors'])
        original.write_text('调查结果显示覆盖率为50%。',encoding='utf8')
        self.assertTrue(self.audit()['errors'])
        for value in ('50%', '185%', '85人'):
            quote = '调查结果显示覆盖率为'+value
            original.write_text(quote,encoding='utf8')
            self.d['sources'][0]['quote'] = quote
            self.assertTrue(self.audit()['errors'],value)

    def test_crossref_checks_author_year_doi_and_outages(self):
        entry = 'JONES K. Study of 2018 data[J]. Journal, 2020, 3(1): 1-2. DOI:10.1234/test.'
        message = dict(title=['Study of 2018 data'], DOI='10.1234/test',author=[dict(family='Jones')],
                       published={'date-parts':[[2020]]})
        def verify(**fields):
            response = json.dumps(dict(message={**message,**fields})).encode()
            with patch('urllib.request.urlopen',return_value=io.BytesIO(response)):
                return cite.verify_online_entry(entry)
        self.assertEqual(verify()['status'],'verified_doi')
        self.assertEqual(verify(author=[dict(family='Smith')])['fields']['first_author'],'mismatch')
        self.assertEqual(verify(DOI='10.1234/other')['status'],'metadata_mismatch')
        self.assertEqual(verify(author=[])['status'],'unverified_manual_check')
        self.assertEqual(verify(published={'date-parts':[[2021]]})['fields']['year'],'mismatch')
        for exc,status in [(TimeoutError(),'lookup_unavailable'),(HTTPError('test',404,'missing',{},io.BytesIO(b'')),'doi_not_found')]:
            with patch('urllib.request.urlopen',side_effect=exc):
                self.assertEqual(cite.verify_online_entry(entry)['status'],status)

    def test_data_binding_blocks_format_injection_and_dos(self):
        from citation_tokens import _load_data_bindings
        metrics = self.root / 'metrics.json'
        metrics.write_text(json.dumps({'acc': 0.9123, 'count': 1234}), encoding='utf-8')
        csv_file = self.root / 'metrics.csv'
        csv_file.write_text('name,val\nA,0.5\n', encoding='utf-8')
        # Valid safe formats succeed
        scalars, _, _ = _load_data_bindings(
            {'data_bindings': {
                'acc': {'file': 'metrics.json', 'path': 'acc', 'format': '{:.2%}'},
                'cnt': {'file': 'metrics.json', 'path': 'count', 'format': 'N={:,d} 个'},
                'cval': {'file': 'metrics.csv', 'row': 1, 'col': 1, 'format': '{:.2f}'},
            }},
            self.root,
        )
        self.assertEqual(scalars['acc'], '91.23%')
        self.assertEqual(scalars['cnt'], 'N=1,234 个')
        self.assertEqual(scalars['cval'], '0.50')
        # Attribute/index injection and memory DoS widths must fail closed
        for bad_fmt in ('{0.__class__}', '{0.__init__.__globals__}', '{0[0]}', '{0:999999999}', '{:999999999}', '{a}'):
            with self.subTest(bad_fmt=bad_fmt):
                with self.assertRaises(ValueError):
                    _load_data_bindings(
                        {'data_bindings': {'x': {'file': 'metrics.json', 'path': 'acc', 'format': bad_fmt}}},
                        self.root,
                    )

    def test_sanitize_docx_clears_metadata_and_paths(self):
        from sanitize import sanitize_docx
        src = self.root / 'dirty.docx'
        dst = self.root / 'clean.docx'
        doc = Document()
        doc.core_properties.author = '张三'
        doc.core_properties.last_modified_by = '李四'
        doc.add_paragraph('路径示例 /Users/alice/secret/paper.docx 供测试。')
        doc.save(src)
        stats = sanitize_docx(src, dst)
        self.assertGreaterEqual(stats['core_fields_cleared'], 2)
        self.assertGreaterEqual(stats['paths_scrubbed'], 1)
        clean_doc = Document(dst)
        self.assertEqual(clean_doc.core_properties.author, '')
        self.assertEqual(clean_doc.core_properties.last_modified_by, '')
        self.assertNotIn('/Users/alice', clean_doc.paragraphs[0].text)
        self.assertFalse(validate_ooxml(dst))

    def test_markdown_first_frontmatter_figure_attrs_and_runner_evidence(self):
        from runner import run_command_evidence
        import sys as _sys
        ev_file = self.root / 'run-evidence.json'
        ev = run_command_evidence(
            [_sys.executable, '-c', 'print("metric=42 /Users/alice/secret")'],
            cwd=self.root,
            output_path=ev_file,
        )
        self.assertTrue(ev['ok'])
        self.assertEqual(ev['exit_code'], 0)
        self.assertIn('[REDACTED]', ev['stdout'])
        self.assertNotIn('/Users/alice', ev['stdout'])

        img_path = self.root / 'shot.png'
        Image.new('RGB', (120, 80), 'white').save(img_path)
        ev_json = self.root / 'evidence.json'
        ev_json.write_text(json.dumps({
            'stage': 'complete',
            'claims': [{'text': '系统在回环测试下返回稳定指标。', 'basis': 'run', 'input': 'cmd', 'output': 'metric=42', 'evidence': 'run-evidence.json'}],
        }, ensure_ascii=False), encoding='utf-8')
        md_file = self.root / 'paper.md'
        md_file.write_text(
            '---\n'
            'title: Markdown直出测试\n'
            'document_type: 实验报告\n'
            'author: 合成样例\n'
            'toc: false\n'
            'evidence: evidence.json\n'
            'stage: complete\n'
            '---\n'
            '## 1　实测结果\n\n'
            '系统在回环测试下返回稳定指标。\n\n'
            '![运行界面截图](shot.png){width=10 note="本机回环实测。" lead="界面如{ref}所示。" analysis="由{ref}可见画面正常。"}\n',
            encoding='utf-8',
        )
        d = from_markdown(md_file)
        self.assertEqual(d['stage'], 'complete')
        self.assertEqual(d['title'], 'Markdown直出测试')
        self.assertEqual(d['meta']['name'], '合成样例')
        fig = next(b for b in d['blocks'] if isinstance(b, dict) and 'figure' in b)
        self.assertEqual(fig['width'], 10.0)
        self.assertEqual(fig['note'], '本机回环实测。')
        out_docx = self.root / 'md_out.docx'
        Report(d, self.root).build().save(out_docx)
        self.assertFalse(check(out_docx, d)['errors'])

    def test_declarative_presets_schema_and_cross_school_extract_pr(self):
        loaded = presets.load_all_presets()
        for pid in ('gb-thesis', 'hutb-thesis', 'csu-thesis', 'whu-thesis', 'nju-thesis'):
            self.assertIn(pid, loaded)
        # Build a synthetic DOCX from csu-thesis preset and verify extract_rules + preset_from_extracted
        csu_draft = presets.build_preset_draft('csu-thesis', title='跨校提取测试')
        csu_draft['stage'] = 'complete'
        csu_draft['claims'] = [{'text': '正文测试段落。', 'basis': 'provided', 'evidence': '合成'}]
        csu_draft['blocks'] = [{'h': '1　绪论'}, '正文测试段落。']
        csu_docx = self.root / 'csu_tpl.docx'
        Report(csu_draft, self.root).build().save(csu_docx)
        extracted = extract_rules(csu_docx)
        scaffold = presets.preset_from_extracted(extracted, preset_id='demo-uni-thesis', school='示范大学')
        presets.validate_preset_data(scaffold, source_name='demo-uni-thesis.json')
        self.assertEqual(scaffold['id'], 'demo-uni-thesis')
        self.assertEqual(scaffold['rules'][0]['set']['margins'], [2.5, 2.5, 3.0, 2.0])

    def test_openalex_second_author_cannot_replace_first(self):
        record = dict(title='Sample Study',publication_year=2020,
                      authorships=[dict(author=dict(display_name=n)) for n in ['John Doe','Alice Smith']])
        payload = json.dumps(dict(results=[record])).encode()
        with patch('urllib.request.urlopen',return_value=io.BytesIO(payload)):
            result = cite.verify_online_entry('SMITH A. Sample Study[J]. Journal, 2020, 1(1): 1-2.')
        self.assertEqual(result['fields']['first_author'],'mismatch')

    def test_reasoning_gate(self):
        md = self.root/'材料.md'
        md.write_text('共80人，其中81人完成调查，占15%。',encoding='utf8')
        result = run_all(md,genre='survey')
        self.assertFalse(result['passed'])
        self.assertEqual(result['reasoning']['error_counts']['math_mismatch'],1)
        md.write_text('本次横截面问卷不能证明晚睡导致焦虑。',encoding='utf8')
        self.assertTrue(run_all(md,genre='survey')['passed'])


    def test_observations_require_negative_control(self):
        observations = {case['id']:dict(triggered=case['expect_trigger'], files=case['expect_files'],
                                        output_ok=True,evidence='fixture')
                        for case in compat_harness.SMOKE_SCENARIOS}
        suite = dict(host='mock', version='test', scenarios=observations)
        path = self.root/'observations.json'
        path.write_text(json.dumps(suite),encoding='utf8')
        self.assertTrue(compat_harness.assess_observations(path)['passed'])
        observations['non_trigger_coding']['triggered'] = True
        path.write_text(json.dumps(suite),encoding='utf8')
        self.assertFalse(compat_harness.assess_observations(path)['passed'])

    def test_generic_outline_editable_by_genre(self):
        for genre in ('文献综述','实验报告','开题报告','访谈论文','建模论文'):
            draft = build_draft(doc_type=genre,title='样本')
            self.assertEqual(draft['document_type'],genre)
            self.assertNotEqual(draft['blocks'],build_draft()['blocks'])
            Report(draft,self.root).build()

    def test_source_docx_segments(self):
        doc = Document()
        table = doc.add_table(rows=1, cols=2)
        table.cell(0,0).text = '真实引语位于这里'
        table.cell(0,1).text = '另一格的内容'
        doc.save(self.path)
        self.assertTrue(evidence.verify_quote_in_file(self.path,'真实引语位于这里')['found'])
        self.assertFalse(evidence.verify_quote_in_file(self.path,'位于这里另一格')['found'])

    def test_latex_to_omml_inline_math_rich_captions_and_table_align(self):
        self.d['blocks'] = [
            {'h': '1　模型与指标'},
            '模型误差满足{math:\\alpha + \\beta_i \\leq 0.05}，误差定义见式(1)与式(2)。',
            {'latex': r'\text{RMSE} = \sqrt{\frac{1}{n}\sum_{i=1}^{n} \left(\hat{y}_i - y_i\right)^2}'},
            {'latex': r'\mathbf{A} = \begin{bmatrix} 1 & 0 \\ 0 & 1 \end{bmatrix}'},
            {'math': ['若', 'x', '>', '0']},
            {
                'table': '不同方案的R{sup:2}与{it:p}值对比',
                'lead': '各组指标见{ref}。',
                'widths': [2, 2, 2],
                'align': ['left', 'right', 'center'],
                'rows': [['方案', 'R{sup:2}', '显著性'], ['基线', '0.81', '{it:p}<0.05']],
                'note': '其中{it:p}由双尾检验计算，单位为m{sup:2}。',
                'analysis': '由{ref}可知基线组在{it:p}<0.05条件下保持稳定。',
            },
        ]
        self.d['claims'] = [dict(text='各组指标见表1', basis='provided', evidence='实验记录表1')]
        result = self.audit()
        self.assertFalse(result['errors'], result['errors'])
        self.assertFalse(validate_ooxml(self.path))
        with zipfile.ZipFile(self.path) as z:
            xml = z.read('word/document.xml').decode('utf-8')
            self.assertIn('<m:rad>', xml)
            self.assertIn('<m:nary>', xml)
            self.assertIn('<m:m>', xml)
            self.assertIn('<w:tblLayout w:type="fixed"/>', xml)
            # Single CJK character '若' in math must be plain ('p'), not italic ('i')
            self.assertIn('<m:sty m:val="p"/></m:rPr><m:t>若</m:t>', xml)

    def test_safe_span_editing_with_fields_and_format_all(self):
        self.d.update(
            blocks=[
                {'h': '1　实验分析'},
                '前文表述需润色，并且引用关键文献[1]，同时补充说明{fn:1}。',
            ],
            footnotes=['此处为原生脚注说明。'],
            references=['张三. 关键方法[J]. 计算机学报, 2024, 47(1): 1-8.'],
            sources=[dict(title='关键方法', local='馆藏2024.01', locator='第2页', checked='fulltext', claim='引用关键文献')],
            claims=[dict(text='引用关键文献', basis='literature', cite_ids=[1], evidence='馆藏2024.01第2页')],
        )
        # Catalogue ID containing a dot ('馆藏2024.01') must not be rejected as a missing file
        res_audit = self.audit()
        self.assertFalse(res_audit['errors'], res_audit['errors'])

        # Now apply BOTH comment AND track change on the SAME paragraph that holds [1] field + footnote!
        s0 = scan(self.path, summary=True)
        out = self.root / '含域修订.docx'
        plan = dict(
            sha256=s0['sha256'],
            mode='track',
            author='审阅助手',
            replace={'前文表述需润色': '前文论证已完善'},
            comments=[dict(target='同时补充说明', text='核对脚注出处')],
        )
        ch = change(self.path, plan, out)
        self.assertFalse(validate_ooxml(out))
        self.assertEqual(len(ch['change_log']), 1)
        self.assertIn('| 序号 | 部件 | 方式 | 原文 | 修改后 |', ch['change_log_markdown'])
        self.assertIn('前文论证已完善', ch['change_log_markdown'])

        # Attempting to edit text spanning across the [1] citation field must still fail closed
        s1 = scan(out, summary=True)
        with self.assertRaises(ValueError):
            change(out, dict(sha256=s1['sha256'], mode='track', replace={'引用关键文献[1]': '替换失败'}), self.root / 'bad.docx')

        # Batch format_all skips field-bearing paragraphs cleanly while formatting plain ones
        raw_doc = Document()
        raw_doc.add_heading('1　标题', level=1)
        raw_doc.add_paragraph('普通正文段落。')
        p_fld = raw_doc.add_paragraph('含域段')
        native.link(p_fld, 'Figure', 1)
        raw_path = self.root / 'batch_fmt.docx'
        raw_doc.save(raw_path)
        sb = scan(raw_path, summary=True)
        fmt_out = self.root / 'batch_fmt_out.docx'
        fres = change(raw_path, dict(sha256=sb['sha256'], format_all=dict(roles=['body', 'h1'], skip_complex=True)), fmt_out)
        self.assertFalse(validate_ooxml(fmt_out))
        self.assertGreaterEqual(fres['formatted_count'], 1)
        self.assertEqual(len(fres['formatted_skipped']), 1)

    def test_author_year_word_and_enw_refworks_bibtex_importers(self):
        self.d.update(
            citation_style='author-year',
            blocks=[
                {'h': '1　文献评述'},
                '已有实证研究表明该机制有效（张三, 2023, p. 12；van der Berg et al., 2022）。',
            ],
            references=[
                '张三. 2020—2025年校园调研[J]. 教育研究, 2023, 12(1): 1-15.',
                'VAN DER BERG K, SMITH A, LEE B, et al. Cross-study Review[J]. Nature, 2022, 600: 10-18.',
            ],
            sources=[
                dict(title='2020—2025年校园调研', local_id='馆藏甲', locator='第12页', checked='fulltext', claim='已有实证研究表明该机制有效'),
                dict(title='Cross-study Review', local_id='馆藏乙', locator='p.12', checked='fulltext', claim='已有实证研究表明该机制有效'),
            ],
            claims=[dict(text='已有实证研究表明该机制有效', basis='literature', cite_ids=[1, 2], evidence='文献1、2')],
        )
        res = self.audit()
        self.assertFalse(res['errors'], res['errors'])
        # Title dash '2020—2025' before [J] must NOT trigger GB/T 7714 page-range error
        ca = cite_audit(self.path, style='auto')
        self.assertEqual(ca['style'], 'author-year')
        self.assertFalse(ca['errors'], ca['errors'])

        # EndNote .enw import
        enw = self.root / 'cnki.enw'
        enw.write_text('%0 Journal Article\n%A 王明\n%T 智慧校园研究\n%J 现代教育技术\n%D 2024\n%V 34\n%N 2\n%P 45-52\n', encoding='utf-8')
        imp_enw = import_refs(enw)
        self.assertEqual(imp_enw['format'], 'enw')
        self.assertIn('王明. 智慧校园研究[J]. 现代教育技术, 2024, 34(2): 45-52.', imp_enw['references'][0])

        # CNKI RefWorks .txt import
        rw = self.root / 'cnki_rw.txt'
        rw.write_text('RT Journal Article\nA1 赵刚;钱红\nT1 分布式存储优化\nJF 软件学报\nYR 2025\nVO 36\nIS 1\nOP 10-22\n', encoding='utf-8')
        imp_rw = import_refs(rw)
        self.assertEqual(imp_rw['format'], 'refworks')
        self.assertIn('赵刚, 钱红. 分布式存储优化[J]. 软件学报, 2025, 36(1): 10-22.', imp_rw['references'][0])

        # BibTeX LaTeX escape decoding
        bib = self.root / 'esc.bib'
        bib.write_text('@article{m1, author={M{\\"u}ller, Hans}, title={A \\& B Analysis}, journal={Test J}, year={2024}, pages={1--9}}', encoding='utf-8')
        imp_bib = import_refs(bib)
        self.assertIn('MÜLLER H', imp_bib['references'][0])
        self.assertIn('A & B Analysis', imp_bib['references'][0])

    def test_markdown_to_draft_and_charts_and_manuscript_and_session_footnotes(self):
        md_file = self.root / 'paper.md'
        md_file.write_text(
            '# 校园查询优化实验\n\n'
            '## 摘要\n本文对比索引优化前后的查询延迟。\n关键词：索引；查询延迟；实验\n\n'
            '## 1　实验方法\n预算为 $100 与 $200，阈值满足 $\\alpha = 0.05$，详情见注释[^n1]与文献[1]。\n\n'
            '$$\\bar{t} = \\frac{1}{n}\\sum_{i=1}^{n} t_i$$\n\n'
            '表1 延迟对比\n'
            '| 方案 | 延迟/ms |\n|---|---:|\n| 基线 | 120 |\n| 索引 | 28 |\n\n'
            '- 保持硬件环境一致。\n- 重复测量三次。\n\n'
            '```python\nprint("ok")\n```\n\n'
            '## 参考文献\n[1] 张三. 索引分析[J]. 数据库学报, 2024, 1(1): 1-5.\n\n'
            '## 致谢\n感谢指导教师。\n\n'
            '[^n1]: 测试环境为单机回环。\n',
            encoding='utf-8',
        )
        draft = from_markdown(md_file, doc_type='实验报告')
        self.assertEqual(draft['title'], '校园查询优化实验')
        self.assertEqual(draft['keywords'], ['索引', '查询延迟', '实验'])
        self.assertIn('{math:\\alpha = 0.05}', draft['blocks'][1])
        self.assertIn('$100 与 $200', draft['blocks'][1])
        self.assertIn('{fn:1}', draft['blocks'][1])
        self.assertTrue(any(isinstance(b, dict) and 'latex' in b for b in draft['blocks']))
        tbl = next(b for b in draft['blocks'] if isinstance(b, dict) and 'table' in b)
        self.assertEqual(tbl['align'], ['left', 'right'])
        self.assertEqual(draft['footnotes'], ['测试环境为单机回环。'])
        # Fill table lead/analysis placeholders and verify Report builds clean OOXML
        tbl['lead'] = '实测对比见{ref}。'
        tbl['analysis'] = '由{ref}可见索引将延迟由120ms降至28ms。'
        draft['toc'] = False
        md_docx = self.root / 'from_md.docx'
        Report(draft, self.root).build().save(md_docx)
        self.assertFalse(validate_ooxml(md_docx))

        # Publication charts + skip-layer labeled architecture diagram
        if diagram.find_cjk_font():
            chart_dir = self.root / 'chart_out'
            diagram.build(
                {
                    'chart': 'grouped_bar',
                    'title': '不同方法 PSNR 对比',
                    'ylabel': 'PSNR (dB)',
                    'categories': ['Set5', 'Set14'],
                    'series': [{'name': '基线', 'values': [28.4, 26.0]}, {'name': '改进', 'values': [31.8, 28.5]}],
                },
                chart_dir,
            )
            self.assertTrue((chart_dir / 'chart.png').is_file())
            line_dir = self.root / 'line_out'
            diagram.build(
                {
                    'chart': 'line',
                    'title': '收敛曲线',
                    'xlabel': '迭代轮次',
                    'ylabel': 'Loss',
                    'categories': ['10', '20', '30'],
                    'series': [{'name': '训练', 'values': [0.8, 0.4, 0.2]}],
                },
                line_dir,
            )
            self.assertTrue((line_dir / 'chart.png').is_file())
            skip_dir = self.root / 'skip_diag'
            diagram.build(
                {
                    'layers': [[['ui', '界面层']], [['svc', '服务层']], [['db', '存储层']]],
                    'edges': [['ui', 'svc', 'HTTP'], ['ui', 'db', '只读快照']],
                },
                skip_dir,
            )
            self.assertTrue((skip_dir / 'diagram.drawio').is_file())
            self.assertIn('只读快照', (skip_dir / 'diagram.drawio').read_text('utf-8'))

        # Manuscript single-count fix + new typography rules
        ms_md = self.root / 'typo.md'
        ms_md.write_text('# 1 概述\n系统采用 MySQL 与 Mysql（示例)，包含重复标点，，及全角数字１２３。\n', encoding='utf-8')
        ms_res = check_manuscript(ms_md)
        mysql_flag = next(f for f in ms_res['consistency_flags'] if f['kind'] == '术语大小写不一致')
        self.assertEqual(mysql_flag['variants'], {'MySQL': 1, 'Mysql': 1})
        kinds = {t['kind'] for t in ms_res['typography_issues']}
        self.assertTrue({'中英文括号不匹配', '重复中文标点', '正文含全角字母数字'} <= kinds)

        # Session merge renumbers [@key] inside footnotes
        ws = self.root / 'fn_ws'
        session.init_workspace(ws, title='脚注重排')
        (ws / 'bib_pool.json').write_text(json.dumps({
            'k1': {'reference': '张三. 甲[J]. 学报, 2024, 1(1): 1-2.', 'source': {'title': '甲', 'local_id': '1', 'locator': '1', 'claim': '正文引甲', 'checked': 'fulltext'}},
            'k2': {'reference': '李四. 乙[J]. 学报, 2024, 1(2): 3-4.', 'source': {'title': '乙', 'local_id': '2', 'locator': '3', 'claim': '正文引乙', 'checked': 'fulltext'}},
        }, ensure_ascii=False), encoding='utf-8')
        mf = json.loads((ws / 'manifest.json').read_text('utf-8'))
        mf['base']['footnotes'] = ['详见[@k2]。']
        mf['chapters'] = mf['chapters'][:1]
        (ws / 'manifest.json').write_text(json.dumps(mf, ensure_ascii=False), encoding='utf-8')
        (ws / 'chapters/01.json').write_text(json.dumps({
            'id': 1, 'title': '1　绪论', 'blocks': [{'h': '1　绪论'}, '正文引甲[@k1]与注释{fn:1}。'], 'claims': [], 'open_gaps': [],
        }, ensure_ascii=False), encoding='utf-8')
        mout = self.root / 'fn_merged.json'
        mres = session.merge_workspace(ws, mout)
        self.assertTrue(mres['merged'], mres)
        self.assertEqual(json.loads(mout.read_text('utf-8'))['footnotes'], ['详见[2]。'])

    def test_presets_registry_and_md_preset(self):
        plist = presets.list_presets()
        ids = {p['id'] for p in plist}
        self.assertTrue({'hutb-thesis', 'hutb-design', 'hutb-annual', 'hutb-course', 'gb-thesis'} <= ids)
        for pid in ids:
            d = presets.build_preset_draft(pid, title='合成预设测试', cohort='2026届')
            resolved = teacher.resolve(d)
            self.assertIn('margins', resolved)
            self.assertEqual(d['teacher']['spec_meta']['preset'], pid)
        md = self.root / 'md_preset.md'
        md.write_text('# 毕业论文示例\n## 1　绪论\n基于真实记录分析。\n', encoding='utf-8')
        d2 = presets.apply_preset_to_draft(from_markdown(md, profile='teacher'), 'hutb-thesis', no_cover=True, cohort='2026届')
        r2 = teacher.resolve(d2)
        self.assertFalse(r2['cover'])
        self.assertEqual(r2['abstract_layout'], 'separate')
        self.assertEqual(r2['toc_page_num'], 'roman_restart')

    def test_hutb_thesis_full_formatting_and_compliance(self):
        # Create a tiny valid PNG for main + appendix figures
        img_path = self.root / 'fig.png'
        Image.new('RGB', (40, 30), color=(30, 80, 160)).save(img_path)
        d = presets.build_preset_draft('hutb-thesis', title='高校毕业论文排版引擎核验', cohort='2026届')
        # Adjust word/ref bounds for compact synthetic unit test while keeping every single formatting rule intact!
        rset = d['teacher']['rules'][0]['set']
        rset['words'] = [20, None]
        rset['abstract_words'] = [10, 300]
        rset['abstract_en_words'] = [5, 300]
        rset['references'] = [2, None]
        d.update(
            stage='complete',
            meta=dict(school='测试高校', name='合成样例', id='20260001'),
            front_pages=[
                {'title': '本科毕业论文诚信声明', 'lines': ['本页由学生按本届学校原件替换。']},
                {'title': '本科毕业论文版权使用授权书', 'lines': ['授权条款由本人签署确认。']},
            ],
            abstract='本文针对高校本科毕业论文排版要求，验证了分节页码、目录样式、三线表与附录独立编号。',
            keywords=['毕业论文', '三线表', '独立编号'],
            abstract_en='This synthetic study verifies multi-section pagination, TOC styles, three-line tables, and appendix numbering.',
            keywords_en=['Thesis', 'Three-line table', 'Appendix'],
            footnotes=['此处验证按页圈码脚注格式。'],
            blocks=[
                {'h': '1　绪论'},
                '正文第一段采用宋体小四固定二十二磅行距并首行缩进两字符[1]，引用外文研究[2]并附圈码注释{fn:1}。',
                {'h': '1.1　指标核对', 'level': 2},
                '正文公式推导见式(1)，另见附录中的{app_tab:1}与{app_fig:1}以及{app_eq:1}。',
                {'latex': 'y = a + b x'},
                {
                    'table': '主要格式参数对照',
                    'lead': '各项核心排版参数见{ref}。',
                    'widths': [2, 3],
                    'rows': [['项目', '设定'], ['行距', '固定22磅']],
                    'note': '本表注释采用小五号宋体。',
                    'analysis': '由{ref}可见表头与表文均采用五号宋体。',
                },
                {
                    'figure': '系统结构示意图',
                    'file': 'fig.png',
                    'width': 6,
                    'lead': '整体结构如{ref}所示。',
                    'analysis': '由{ref}可见三层架构解耦清晰。',
                },
            ],
            appendix=[
                {'h': '附录A　补充图表'},
                {
                    'table': '附录补充指标',
                    'lead': '附录补充数据见{ref}。',
                    'widths': [2, 3],
                    'rows': [['维度', '数值'], ['样本', '12']],
                    'analysis': '由{ref}可见附录表独立编号为表A-1。',
                },
                {
                    'figure': '附录补充图示',
                    'file': 'fig.png',
                    'width': 5,
                    'lead': '补充过程如{ref}所示。',
                    'analysis': '由{ref}可见附录图独立编号为图A-1。',
                },
                {'latex': 'z = x^2 + 1'},
            ],
            references=[
                '张三. 中文论文排版规范研究[J]. 测试学报, 2024, 10(1): 1-8.',
                'Smith J. Academic Document Engineering[J]. Journal of Testing, 2024, 12(2): 10-20.',
            ],
            sources=[
                dict(title='中文论文排版规范研究', local_id='CN-1', locator='第2页', checked='fulltext', claim='正文第一段采用宋体小四固定二十二磅行距'),
                dict(title='Academic Document Engineering', local_id='EN-1', locator='p.12', checked='fulltext', claim='引用外文研究'),
            ],
            claims=[
                dict(text='正文第一段采用宋体小四固定二十二磅行距并首行缩进两字符[1]，引用外文研究[2]',
                     basis='literature', cite_ids=[1, 2], evidence='已核对中文与外文两篇文献原文'),
            ],
            pages={'1': 1, '2': 1, '3': 2, '4': 2},
            body_pages=2,
        )
        d['teacher']['criteria'] = [
            dict(source='规范', item='主体内容完整', status='verified', where='正文第一段采用宋体小四', evidence='合成测试验证'),
            dict(source='规范', item='替换官方封面与声明原件', status='live'),
        ]
        draft_p = self.root / 'hutb_thesis.json'
        draft_p.write_text(json.dumps(d, ensure_ascii=False, indent=2), encoding='utf-8')
        out_docx = self.root / 'hutb_thesis.docx'
        Report(d, self.root).build().save(out_docx)

        self.assertFalse(validate_ooxml(out_docx))
        au = check(out_docx, d, base_dir=self.root)
        self.assertEqual(au['errors'], [], au['errors'])

        # Verify 4 sections: front(0), abstract(1, upperRoman), toc(2, upperRoman restart), body(3, decimal + header)
        doc = Document(out_docx)
        self.assertEqual(len(doc.sections), 4)
        self.assertEqual(doc.sections[1]._sectPr.find(qn('w:pgNumType')).get(qn('w:fmt')), 'upperRoman')
        self.assertEqual(doc.sections[2]._sectPr.find(qn('w:pgNumType')).get(qn('w:fmt')), 'upperRoman')
        self.assertEqual(doc.sections[2]._sectPr.find(qn('w:pgNumType')).get(qn('w:start')), '1')
        self.assertEqual(doc.sections[3].header.paragraphs[0].text, '湖南工商大学毕业论文（设计）')
        # Verify circled footnote format
        self.assertEqual(doc.settings.element.find(qn('w:footnotePr') + '/' + qn('w:numFmt')).get(qn('w:val')), 'decimalEnclosedCircle')

        # Verify itemized compliance report passes completely and renders Markdown cleanly
        comp = compliance_report.build_compliance_report(out_docx, draft_path=draft_p)
        self.assertTrue(comp['passed'], [r for r in comp['items'] if r['status'] == 'FAIL'])
        self.assertGreaterEqual(comp['summary_counts']['PASS'], 15)
        self.assertGreaterEqual(comp['summary_counts']['MANUAL'], 1)
        md_text = compliance_report.render_markdown(comp)
        self.assertIn('格式要求与实测结果验收报告', md_text)
        self.assertIn('✅ 通过', md_text)
        self.assertIn('⚠️ 待人工核查', md_text)

    def test_template_extract_rules_and_merge_front(self):
        # 1) Build a synthetic university template with cover logo image, cover table, declaration, abstract, TOC, body
        seal = self.root / 'seal.png'
        Image.new('RGB', (60, 60), color=(180, 30, 30)).save(seal)
        tpl_path = self.root / 'school_template.docx'
        tpl = Document()
        s0 = tpl.sections[0]
        s0.page_width = Cm(21)
        s0.page_height = Cm(29.7)
        s0.top_margin = Cm(3.0)
        s0.bottom_margin = Cm(2.5)
        s0.left_margin = Cm(3.0)
        s0.right_margin = Cm(2.0)
        tpl.add_paragraph('示例大学本科毕业论文')
        tpl.add_paragraph().add_run().add_picture(str(seal), width=Cm(2.5))
        t = tpl.add_table(rows=2, cols=2)
        t.cell(0, 0).text = '学生姓名'
        t.cell(0, 1).text = '张三'
        t.cell(1, 0).text = '学　　号'
        t.cell(1, 1).text = '20260001'
        p_decl = tpl.add_paragraph('诚信声明')
        p_decl.paragraph_format.page_break_before = True
        tpl.add_paragraph('本人郑重声明所提交论文系独立完成。')
        s1 = tpl.add_section()
        s1.top_margin = Cm(3.0)
        s1.bottom_margin = Cm(2.5)
        s1.left_margin = Cm(3.0)
        s1.right_margin = Cm(2.0)
        s1.header.is_linked_to_previous = False
        s1.header.paragraphs[0].text = '示例大学毕业论文'
        tpl.add_paragraph('内容摘要')
        tpl.add_paragraph('模板示例正文段落，用于验证规则自动提取的页边距、页眉与前置资产识别能力。')
        tpl.save(tpl_path)

        ext = extract_rules(tpl_path)
        self.assertTrue(ext['schema_valid'], ext)
        self.assertEqual(ext['teacher_rule']['set']['margins'], [3.0, 2.5, 3.0, 2.0])
        self.assertEqual(ext['teacher_rule']['set']['header']['text'], '示例大学毕业论文')
        self.assertTrue(ext['detected_assets']['cover_like'])
        self.assertTrue(ext['detected_assets']['integrity_declaration'])
        self.assertEqual(ext['detected_assets']['inline_images'], 1)

        # 2) Build a no-cover body draft and merge original template front pages onto it
        body_d = presets.build_preset_draft('gb-thesis', title='融合封面测试', no_cover=True)
        body_d.update(
            stage='complete',
            abstract='融合测试中文摘要。',
            keywords=['融合', '模板', '校验'],
            abstract_en='Merged cover test abstract.',
            keywords_en=['Merge', 'Template', 'Check'],
            blocks=[{'h': '1　正文'}, '正文段落用于核验封面合并后正文结构保持完整。'],
            claims=[dict(text='正文段落用于核验封面合并后正文结构保持完整', basis='provided', evidence='测试')],
            pages={'1': 1},
            body_pages=1,
        )
        body_d['teacher']['criteria'] = [dict(source='测试', item='正文', status='verified', where='正文段落用于核验', evidence='测试')]
        body_docx = self.root / 'body_only.docx'
        Report(body_d, self.root).build().save(body_docx)

        merged_docx = self.root / 'merged_with_cover.docx'
        mres = merge_front(tpl_path, body_docx, merged_docx)
        self.assertTrue(mres['ooxml_valid'])
        self.assertEqual(len(mres['media_copied']), 1)
        self.assertFalse(validate_ooxml(merged_docx))
        mdoc = Document(merged_docx)
        full_txt = '\n'.join(p.text for p in mdoc.paragraphs)
        self.assertIn('示例大学本科毕业论文', full_txt)
        self.assertIn('诚信声明', full_txt)
        self.assertIn('融合测试中文摘要', full_txt)
        self.assertIn('正文段落用于核验封面合并后正文结构保持完整', full_txt)
        self.assertGreaterEqual(len(mdoc.inline_shapes), 1)

    def test_doctor_and_setup_env_offline_check(self):
        info = doctor.inspect()
        self.assertIn(info['os'], ('macos', 'windows', 'linux'))
        self.assertIn(info['tier'], (1, 2, 3))
        self.assertTrue(info['capabilities']['docx_build_and_edit'])
        self.assertIn('cjk_fonts', info)
        ver = setup_env.verify_environment()
        self.assertTrue(ver['ok'], ver)
        self.assertTrue(ver['checks']['build_docx']['ok'])
        self.assertTrue(ver['checks']['ooxml_validate']['ok'])

    def test_merge_back_and_universal_run_pipeline(self):
        import subprocess
        import sys
        # Build a synthetic template with BOTH front cover and trailing review sheet
        tpl_path = self.root / 'full_school_tpl.docx'
        tpl = Document()
        tpl.add_paragraph('测试大学学年论文')
        t_cov = tpl.add_table(rows=1, cols=2)
        t_cov.cell(0, 0).text = '学生姓名'
        t_cov.cell(0, 1).text = '李四'
        tpl.add_section()
        tpl.add_paragraph('1　示例章节')
        tpl.add_paragraph('示例正文。')
        tpl.add_section()
        tpl.add_paragraph('测试大学学年论文评审表')
        t_rev = tpl.add_table(rows=2, cols=2)
        t_rev.cell(0, 0).text = '评审意见'
        t_rev.cell(1, 0).text = '评审成绩'
        tpl.save(tpl_path)

        # Build a body-only draft
        d = presets.build_preset_draft('hutb-annual', title='通用启动器与尾页融合测试', no_cover=True)
        d['teacher']['rules'][0]['set']['words'] = [5, None]
        d['teacher']['rules'][0]['set']['abstract_words'] = [5, 350]
        d['teacher']['rules'][0]['set']['references'] = [1, None]
        d.update(
            stage='complete',
            abstract='本测试验证通用启动器与末页评审表保留能力。',
            keywords=['启动器', '评审表', '融合'],
            abstract_en='This test verifies the universal runner and trailing review sheet preservation.',
            keywords_en=['Runner', 'ReviewSheet', 'Merge'],
            blocks=[{'h': '一、测试'}, '测试正文内容引自文献[1]。'],
            references=['张三. 测试文献[J]. 测试学报, 2024, 1(1): 1-5.'],
            sources=[dict(title='测试文献', local_id='L1', locator='第1页', checked='fulltext', claim='测试正文内容引自文献')],
            claims=[dict(text='测试正文内容引自文献[1]。', basis='literature', cite_ids=[1], evidence='已核对原文')],
        )
        d['teacher']['criteria'] = [
            dict(source='规范', item='正文', status='verified', where='测试正文内容引自文献', evidence='验证'),
            dict(source='规范', item='保留评审表', status='live'),
        ]
        dp = self.root / 'annual.json'
        dp.write_text(json.dumps(d, ensure_ascii=False, indent=2), encoding='utf-8')

        # 1) Direct merge_back unit test
        body_docx = self.root / 'annual_body.docx'
        Report(d, self.root).build().save(body_docx)
        with_back = self.root / 'annual_with_back.docx'
        bres = merge_back(tpl_path, body_docx, with_back)
        self.assertTrue(bres['ooxml_valid'])
        self.assertFalse(validate_ooxml(with_back))
        bdoc = Document(with_back)
        self.assertIn('测试大学学年论文评审表', '\n'.join(p.text for p in bdoc.paragraphs))
        # Verify trailing section has blank unlinked header & footer (does not inherit body header!)
        last_sec = bdoc.sections[-1]
        self.assertEqual(''.join(p.text for p in last_sec.header.paragraphs).strip(), '')
        self.assertEqual(''.join(p.text for p in last_sec.footer.paragraphs).strip(), '')

        # 2) Universal run.py build pipeline with BOTH --keep-front and --keep-back (--draft-only on complete stage succeeds in Tier 2)
        out_dir = self.root / 'run_out'
        run_py = Path(__file__).resolve().parent / 'run.py'
        proc = subprocess.run(
            [sys.executable, str(run_py), 'build', str(dp), '--out', str(out_dir),
             '--template', str(tpl_path), '--keep-front', '--keep-back', '--draft-only'],
            stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding='utf-8', timeout=120,
        )
        res = json.loads(proc.stdout)
        self.assertEqual(proc.returncode, 0, res)
        self.assertTrue(res['ok'], res)
        self.assertTrue(res['merged_ooxml_ok'], res)
        self.assertEqual(len(res['merge_notes']), 2)
        self.assertEqual(res['blocking_errors'], [])
        self.assertTrue(any('Tier 2' in w for w in res['warnings']), res['warnings'])
        self.assertTrue(Path(res['output_docx']).is_file())
        self.assertTrue(Path(res['compliance_report_md']).is_file())
        self.assertEqual(Document(res['built_docx']).core_properties.content_status, 'DraftNoPagination')
        mdoc = Document(res['output_docx'])
        mtxt = '\n'.join(p.text for p in mdoc.paragraphs)
        self.assertIn('测试大学学年论文', mtxt)
        self.assertIn('测试正文内容引自文献', mtxt)
        self.assertIn('测试大学学年论文评审表', mtxt)

    def test_tier2_complete_example_passes_while_incomplete_draft_still_blocks(self):
        import subprocess
        import sys
        run_py = Path(__file__).resolve().parent / 'run.py'
        skill_root = Path(__file__).resolve().parents[1]
        # 1) Complete synthetic example passes in Tier 2 (--draft-only) with manual pagination notice
        out_ok = self.root / 'complete_t2'
        proc_ok = subprocess.run(
            [sys.executable, str(run_py), 'build', str(skill_root / 'examples/complete.json'),
             '--out', str(out_ok), '--draft-only'],
            stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding='utf-8', timeout=120,
        )
        res_ok = json.loads(proc_ok.stdout)
        self.assertEqual(proc_ok.returncode, 0, res_ok)
        self.assertTrue(res_ok['ok'], res_ok)
        self.assertEqual(res_ok['blocking_errors'], [])
        self.assertEqual(Document(res_ok['built_docx']).core_properties.content_status, 'DraftNoPagination')
        self.assertTrue(any('目录页码' in w or 'Tier 2' in w for w in res_ok['warnings']), res_ok['warnings'])

        # 2) Incomplete draft still gets content_status='Draft' and stays blocked even if stage is flipped afterward
        bad_json = self.root / 'incomplete.json'
        bad_data = json.loads((skill_root / 'examples/complete.json').read_text('utf-8'))
        bad_data['stage'] = 'draft'
        bad_json.write_text(json.dumps(bad_data, ensure_ascii=False), encoding='utf-8')
        out_bad = self.root / 'incomplete_t2'
        proc_bad = subprocess.run(
            [sys.executable, str(run_py), 'build', str(bad_json), '--out', str(out_bad), '--draft-only'],
            stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding='utf-8', timeout=120,
        )
        res_bad = json.loads(proc_bad.stdout)
        self.assertNotEqual(proc_bad.returncode, 0)
        self.assertFalse(res_bad['ok'])
        self.assertEqual(Document(res_bad['built_docx']).core_properties.content_status, 'Draft')
        bad_data['stage'] = 'complete'
        self.assertTrue(check(res_bad['built_docx'], bad_data)['errors'])

    def test_renamed_skill_dir_warns_instead_of_failing_and_manuscript_catches_ai_leaks(self):
        import shutil
        # 1) Renamed directory produces a warning in compat_harness without failing valid
        skill_root = Path(__file__).resolve().parents[1]
        renamed = self.root / 'course-design-paper-main'
        shutil.copytree(skill_root, renamed, ignore=shutil.ignore_patterns('.git', '__pycache__', '.venv', 'dist'))
        comp = compat_harness.validate_skill_package(renamed)
        self.assertTrue(comp['valid'], comp['issues'])
        self.assertTrue(any('course-design-paper-main' in w for w in comp['warnings']), comp['warnings'])

        # 2) Manuscript check catches leaked process metadata, emojis, mechanical list streak & AI clichés
        md = self.root / 'ai_smell.md'
        md.write_text(
            '# 示例论文\n\n'
            '## 1 引言\n\n'
            '在当前人工智能大背景下，该问题已成为学术界关注的热点，不仅提升了效率而且降低了成本更具有重要的理论价值。\n\n'
            '（来源：源码第12行）[证据E1] ✅ 对应评分项2.1。\n\n'
            '第一，系统模块划分清晰：便于维护。\n\n'
            '第二，接口定义明确：易于扩展。\n\n'
            '第三，测试覆盖完整：保证质量。\n',
            encoding='utf-8',
        )
        ms = check_manuscript(md)
        hygiene_kinds = {i['kind'] for i in ms['hygiene_issues']}
        prose_kinds = {i['kind'] for i in ms['prose_flags']}
        self.assertIn('过程元信息泄漏', hygiene_kinds)
        self.assertIn('空泛套话', prose_kinds)
        self.assertIn('模板递进句式', prose_kinds)
        self.assertIn('机械清单体倾向', prose_kinds)

    def test_arbitrary_university_template_custom_styles_and_lower_roman(self):
        from docx.shared import Pt
        # Simulate a completely different university template with:
        # - Custom cover style 'SchoolCoverTitle' (22pt bold)
        # - Lowercase Roman page numbers (i, ii) for abstract & TOC
        # - Custom reference style (10.5pt exact 20pt)
        tpl_path = self.root / 'other_univ_tpl.docx'
        tpl = Document()
        cov_st = tpl.styles.add_style('SchoolCoverTitle', 1)
        cov_st.font.size = Pt(22)
        cov_st.font.bold = True
        tpl.add_paragraph('外校硕士学位论文', style='SchoolCoverTitle')
        p1 = tpl.add_paragraph('原创性声明')
        p1.paragraph_format.page_break_before = True
        tpl.add_section()
        tpl.add_paragraph('摘要')
        tpl.save(tpl_path)

        d = presets.build_preset_draft('gb-thesis', title='外校模板适配验证', no_cover=True)
        rset = d['teacher']['rules'][0]['set']
        rset['abstract_page_num'] = 'lower_roman'
        rset['toc_page_num'] = 'lower_roman_restart'
        rset['margins'] = [2.6, 2.4, 2.8, 2.2]
        rset['reference'] = {'cn': '宋体', 'latin': 'Times New Roman', 'pt': 10.5, 'bold': False, 'align': 'justify', 'exact': 20, 'before': 0, 'after': 0}
        d.update(
            stage='complete',
            abstract='外校模板中文摘要验证小写罗马页码。',
            keywords=['外校模板', '小写罗马', '自定义样式'],
            abstract_en='Lowercase Roman numeral verification for arbitrary university templates.',
            keywords_en=['Template', 'LowerRoman', 'CustomStyle'],
            blocks=[{'h': '1　绪论'}, '正文验证外校任意模板格式适配[1]。'],
            references=['王五. 外校论文排版规范研究[J]. 高校学报, 2025, 2(1): 1-6.'],
            sources=[dict(title='外校论文排版规范研究', local_id='O1', locator='第2页', checked='fulltext', claim='正文验证外校任意模板格式适配')],
            claims=[dict(text='正文验证外校任意模板格式适配[1]。', basis='literature', cite_ids=[1], evidence='测试')],
            pages={'1': 1, '2': 1},
            body_pages=1,
        )
        d['teacher']['criteria'] = [dict(source='外校规范', item='主体完整', status='verified', where='正文验证外校任意模板', evidence='测试')]
        dp = self.root / 'other_univ.json'
        dp.write_text(json.dumps(d, ensure_ascii=False, indent=2), encoding='utf-8')
        body_docx = self.root / 'other_body.docx'
        Report(d, self.root).build().save(body_docx)

        self.assertEqual(check(body_docx, d, base_dir=self.root)['errors'], [])
        comp = compliance_report.build_compliance_report(body_docx, draft_path=dp)
        self.assertTrue(comp['passed'], [r for r in comp['items'] if r['status'] == 'FAIL'])
        # Check lowerRoman on abstract & TOC sections
        bdoc = Document(body_docx)
        self.assertEqual(bdoc.sections[0]._sectPr.find(qn('w:pgNumType')).get(qn('w:fmt')), 'lowerRoman')
        self.assertEqual(bdoc.sections[1]._sectPr.find(qn('w:pgNumType')).get(qn('w:fmt')), 'lowerRoman')

        # Merge cover from other_univ_tpl and verify custom style 'SchoolCoverTitle' was copied into styles.xml!
        merged = self.root / 'other_merged.docx'
        mres = merge_front(tpl_path, body_docx, merged)
        self.assertTrue(mres['ooxml_valid'])
        self.assertIn('SchoolCoverTitle', mres['styles_copied'])
        self.assertFalse(validate_ooxml(merged))
        mdoc = Document(merged)
        self.assertIn('SchoolCoverTitle', [s.name for s in mdoc.styles])
        self.assertEqual(mdoc.paragraphs[0].style.name, 'SchoolCoverTitle')

    def test_strict_latex_formula_engine_multiline_piecewise_sets_and_source_preservation(self):
        import native
        # 1) Strict syntax checks catch unknown commands (with suggestion), unmatched braces/left-right/envs/brackets, missing args, double scripts
        bad_cases = [
            (r'\alpah + \beta', 'UNKNOWN_COMMAND'),
            (r'\frac{a}{b', 'UNMATCHED_BRACE'),
            (r'\left( x + y', 'UNMATCHED_LEFT_RIGHT'),
            (r'\begin{aligned} a &= b \end{cases}', 'UNMATCHED_ENV'),
            (r'\begin{unknownenv} x \end{unknownenv}', 'UNKNOWN_ENV'),
            (r'(a + b', 'UNMATCHED_BRACKET'),
            (r'\frac{a}', 'MISSING_ARG'),
            (r'x^2^3', 'DOUBLE_SCRIPT'),
        ]
        for expr, expected_code in bad_cases:
            res = native.validate_latex(expr)
            self.assertFalse(res['ok'], f'Expected failure for {expr}')
            self.assertEqual(res['error']['code'], expected_code, res)
        # Verify closest-match hint for \alpah -> \alpha
        self.assertIn('\\alpha', native.validate_latex(r'\alpah')['error']['fix_hint'])
        # Half-open interval [0, 1) must be accepted
        self.assertTrue(native.validate_latex(r'x \in [0, 1) \cap \mathbb{R}')['ok'])

        # 2) Over-wide single-line formula warning
        wide_tex = ' + '.join(f'w_{{{i}}} x_{{{i}}}' for i in range(1, 22)) + ' = y'
        wres = native.validate_latex(wide_tex, body_width_cm=16.0, display=True)
        self.assertTrue(wres['ok'])
        self.assertTrue(any(w['code'] == 'FORMULA_TOO_WIDE' for w in wres['warnings']), wres)

        # 3) Multiline aligned, piecewise cases, math sets & special fonts build valid OMML + preserve lossless sources in DOCX
        aligned_tex = r'\begin{aligned} \mathcal{L}(\boldsymbol{\theta}) &= \frac{1}{n}\sum_{i=1}^{n} \|f(x_i) - y_i\|_2^2 \\ &\le \lambda \|\boldsymbol{\theta}\|_2^2, \quad \boldsymbol{\theta} \in \mathbb{R}^d \end{aligned}'
        cases_tex = r'g(x) = \begin{cases} x^2, & x \ge 0 \\ -x, & x < 0 \end{cases}'
        fonts_tex = r'\mathbb{E}_{x \sim \mathcal{D}}[\mathfrak{g}(x)] + \mathscr{F}(\mathsf{A}, \mathtt{id}) = \binom{n}{k}'
        d = dict(
            profile='generic',
            stage='complete',
            title='严格公式与源码保留测试',
            meta={'name': '测试'},
            blocks=[
                {'h': '1　数学模型'},
                '模型定义见{eq:1}、分段函数见{eq:2}、特殊字体见{eq:3}，行内含集合{math:x \\in \\mathbb{R}^n}。',
                {'latex': aligned_tex, 'label': 'loss'},
                {'latex': cases_tex, 'label': 'piece'},
                {'latex': fonts_tex, 'label': 'sets'},
            ],
            claims=[{'text': '模型定义见式(1)', 'basis': 'derivation', 'evidence': '第一章推导'}],
            references=[],
            sources=[],
            pages={'1': 1},
            body_pages=1,
        )
        out_docx = self.root / 'formula_full.docx'
        Report(d, self.root).build().save(out_docx)
        self.assertEqual(validate_ooxml(out_docx), [])
        au = check(out_docx, d, base_dir=self.root)
        self.assertEqual(au['errors'], [], au)

        doc = Document(out_docx)
        # Verify OMML eqArr, aln, m (cases), and Unicode mathbb/mathcal/mathfrak
        self.assertTrue(doc._element.xpath('.//m:eqArr'))
        self.assertTrue(doc._element.xpath('.//m:aln'))
        self.assertTrue(doc._element.xpath('.//m:mPr/m:mcs/m:mc/m:mcPr/m:mcJc[@m:val="left"]'))
        math_text = ''.join(doc._element.xpath('.//m:t/text()'))
        self.assertIn('ℝ', math_text)
        self.assertIn('ℒ', math_text)
        self.assertIn('𝔼', math_text)

        # Verify lossless formula source preservation (3 display + 1 inline = 4)
        preserved = native.extract_formula_sources(out_docx)
        self.assertEqual(len(preserved), 4)
        self.assertEqual(preserved[0]['kind'], 'inline')
        self.assertEqual(preserved[0]['source'], r'x \in \mathbb{R}^n')
        self.assertEqual(preserved[1]['source'], aligned_tex)
        self.assertEqual(preserved[1]['label'], 'loss')
        self.assertEqual(preserved[2]['source'], cases_tex)
        self.assertEqual(preserved[3]['source'], fonts_tex)

        # 4) Fail-closed: broken formula must block Report.build()
        bad_d = dict(d, blocks=[{'h': '1　错误公式'}, '如{eq:1}。', {'latex': r'\unknowncmd{x}'}])
        with self.assertRaises(native.FormulaError):
            Report(bad_d, self.root).build()

    def test_personal_biblib_bibtex_roundtrip_style_switch_versions_pdf_and_backlinks(self):
        import biblib
        lib_path = self.root / 'my_biblib.json'
        biblib.init_library(lib_path)

        # Import BibTeX with an arXiv preprint AND its published journal version + a Chinese article
        bib_src = self.root / 'import.bib'
        bib_src.write_text(
            '@misc{smith2023preprint,\n'
            '  author = {Smith, John and Doe, Alice},\n'
            '  title = {{Retrieval Augmented Verification for Academic Writing}},\n'
            '  journal = {arXiv preprint arXiv:2305.12345},\n'
            '  eprint = {2305.12345},\n'
            '  year = {2023},\n'
            '}\n\n'
            '@article{smith2024pub,\n'
            '  author = {Smith, John and Doe, Alice},\n'
            '  title = {{Retrieval Augmented Verification for Academic Writing}},\n'
            '  journal = {Journal of Academic AI},\n'
            '  volume = {12},\n'
            '  number = {3},\n'
            '  pages = {45--60},\n'
            '  year = {2024},\n'
            '  doi = {10.1000/jaai.2024.001},\n'
            '}\n\n'
            '@article{zhang2024zh,\n'
            '  author = {张三 and 李四},\n'
            '  title = {基于证据链的中文论文质检方法},\n'
            '  journal = {计算机研究与发展},\n'
            '  volume = {61},\n'
            '  number = {2},\n'
            '  pages = {100--112},\n'
            '  year = {2024},\n'
            '}\n',
            encoding='utf-8',
        )
        imp = biblib.import_to_library(lib_path, bib_src, tags=['质检'])
        self.assertEqual(imp['added_count'], 3)
        # Version detection should flag preprint_vs_published and pick smith2024pub as canonical
        self.assertEqual(len(imp['version_alerts']), 1, imp['version_alerts'])
        self.assertIn('preprint_vs_published', imp['version_alerts'][0]['reasons'])
        self.assertEqual(imp['version_alerts'][0]['canonical_key'], 'smith2024pub')

        # Link local file & verify verbatim quote evidence
        src_doc = self.root / 'smith2024.txt'
        src_doc.write_text('In our experiments, verification accuracy reached 94.5% across 200 papers.', encoding='utf-8')
        lnk = biblib.link_pdf(lib_path, 'smith2024pub', src_doc, locator='p. 52', quote='verification accuracy reached 94.5%')
        self.assertTrue(lnk['verified_evidence']['verified'])
        ver = biblib.verify_library_evidence(lib_path)
        self.assertTrue(ver['ok'], ver)

        # Bidirectional BibTeX export & round-trip re-parse
        exp_bib = biblib.export_bibtex(list(json.loads(lib_path.read_text('utf-8'))['entries'].values()))
        reparsed = cite._parse_bibtex(exp_bib)
        self.assertEqual(len(reparsed), 3)
        self.assertEqual({r['cite_key'] for r in reparsed}, {'smith2023preprint', 'smith2024pub', 'zhang2024zh'})

        # Export selected entries into a draft and test one-click citation style switching + reverse backlinks
        bundle = biblib.export_for_draft(lib_path, ['zhang2024zh', 'smith2024pub'], style='gbt2015')
        draft = dict(
            profile='generic',
            stage='complete',
            title='文献库与格式切换测试',
            blocks=[
                {'h': '1　绪论'},
                '国内研究提出了证据链质检框架[1]。',
                {'h': '2　相关工作'},
                '海外验证方法将准确率提升至94.5%[2]，并与前期方法[1,2]形成互补。',
            ],
            references=bundle['references'],
            bib_records=bundle['bib_records'],
            sources=bundle['sources'],
            claims=[
                {'text': '国内研究提出了证据链质检框架[1]。', 'basis': 'literature', 'cite_ids': [1], 'evidence': '第102页'},
                {'text': '海外验证方法将准确率提升至94.5%[2]', 'basis': 'literature', 'cite_ids': [2], 'evidence': 'p. 52'},
            ],
        )
        dp = self.root / 'switch_src.json'
        dp.write_text(json.dumps(draft, ensure_ascii=False, indent=2), encoding='utf-8')

        # Reverse lookup (backlinks)
        bl = biblib.reverse_lookup(dp)
        self.assertEqual(bl['total_references'], 2)
        b1 = bl['backlinks'][0]
        self.assertEqual(b1['chapters'], ['1　绪论', '2　相关工作'])
        self.assertEqual(b1['citation_count'], 2)
        self.assertEqual(len(b1['claims']), 1)

        # One-click switch: gbt2015 -> apa7 -> ieee -> gbt-ay
        apa_out = self.root / 'switch_apa.json'
        sw_apa = biblib.switch_draft_style(dp, 'apa7', output_path=apa_out)
        self.assertEqual(sw_apa['to_mode'], 'author-year')
        apa_data = json.loads(apa_out.read_text('utf-8'))
        self.assertIn('(2024).', apa_data['references'][1])
        self.assertIn('(张三和李四, 2024)', apa_data['blocks'][1])
        self.assertIn('(Smith & Doe, 2024)', apa_data['blocks'][3])

        ieee_out = self.root / 'switch_ieee.json'
        sw_ieee = biblib.switch_draft_style(apa_out, 'ieee', output_path=ieee_out)
        self.assertEqual(sw_ieee['to_mode'], 'numeric')
        ieee_data = json.loads(ieee_out.read_text('utf-8'))
        self.assertIn('vol. 12', ieee_data['references'][1])
        self.assertEqual(ieee_data['blocks'], draft['blocks'])
        self.assertEqual(ieee_data['claims'], draft['claims'])
        for path, fmt in ((apa_out, 'apa7'), (ieee_out, 'ieee')):
            audit = cite_audit(path)
            self.assertEqual(audit['standard'], fmt)
            self.assertFalse(audit['errors'], audit)
            self.assertFalse(audit['uncited_references'], audit)

    def test_citation_group_safety_and_literal_math(self):
        import biblib
        src, dst = self.root / 'draft.json', self.root / 'new.json'
        records = [dict(title=name, authors=[name], year='2024') for name in ('张三', '李四')]
        data = dict(references=['a', 'b'], bib_records=records, blocks=['结果[1-2]，{math:x[1]}。', {'code': 'a[1]'}])
        src.write_text(json.dumps(data), 'utf-8')
        biblib.switch_draft_style(src, 'apa7', output_path=dst)
        converted = json.loads(dst.read_text('utf-8'))
        self.assertEqual(converted['blocks'], ['结果(张三, 2024; 李四, 2024)，{math:x[1]}。', {'code': 'a[1]'}])
        data['blocks'] = ['不完整[1,3]']
        src.write_text(json.dumps(data), 'utf-8')
        with self.assertRaisesRegex(ValueError, '超出'):
            biblib.switch_draft_style(src, 'apa7', output_path=dst, overwrite=True)
        self.assertEqual(json.loads(dst.read_text('utf-8')), converted)
        converted['bib_records'][1]['authors'] = ['张三']
        src.write_text(json.dumps(converted), 'utf-8')
        with self.assertRaisesRegex(ValueError, '唯一匹配'):
            biblib.switch_draft_style(src, 'ieee')

    def test_author_year_requires_the_correct_source_in_each_paragraph(self):
        self.d.update(
            citation_style='author-year',
            blocks=[{'h': '方法'}, '按记录分组（张三, 2024）。', '复核差异（李四, 2024）。'],
            references=['张三. 甲文[J]. 期刊, 2024, 1(1): 1-5.', '李四. 乙文[J]. 期刊, 2024, 1(2): 6-8.'],
            sources=[dict(title=t, local_id=t, locator='第1页', checked='fulltext', claim=c)
                     for t, c in [('甲文', '按记录分组'), ('乙文', '复核差异')]],
        )
        self.d['claims'][0].update(basis='literature', cite_ids=[1])
        self.assertFalse(self.audit()['errors'])
        self.d['claims'][0]['cite_ids'] = [2]
        self.assertIn('文献论点1未在同段引用指定文献 [2]', self.audit()['errors'])

    def test_csv_binding_coordinates_and_multiline_cells(self):
        from citation_tokens import resolve_draft_ir
        spec = dict(file='data.csv', row=1, col=1)
        d = dict(blocks=['{{v}}'], data_bindings={'v': spec})
        for newline in ('\n', '\r\n'):
            with self.subTest(newline=newline):
                cell = f'甲{newline}乙'
                csv_data = f'a,b{newline}1,"{cell}"{newline}'
                (self.root / 'data.csv').write_bytes(csv_data.encode('utf-8'))
                self.assertEqual(resolve_draft_ir(d, self.root)[0]['blocks'], [cell])
        for bad in (dict(row=1), dict(row=0, col=-1), dict(col=4, row=1), dict(row=True, col=0)):
            d['data_bindings']['v'] = dict(file='data.csv', **bad)
            with self.assertRaisesRegex(ValueError, '数据绑定 "v"'):
                resolve_draft_ir(d, self.root)
        with self.assertRaisesRegex(ValueError, '未定义'):
            resolve_draft_ir(dict(abstract_en='{{missing}}'))

    def test_transitive_version_clusters_preserve_all_reasons(self):
        import biblib
        records = [
            dict(title='A', doi='10.1234/one', authors=['Lee']),
            dict(title='B', doi='10.1234/one', authors=['Chen'], venue='arXiv:2305.12345v1'),
            dict(title='C', venue='arXiv:2305.12345v2'),
            dict(title='C', year='2025', doi='10.1234/two'),
        ]
        with patch('cite.title_bigrams', wraps=cite.title_bigrams) as tokenize:
            clusters = biblib.detect_versions(records)
        self.assertEqual(tokenize.call_count, len(records))
        self.assertEqual(len(clusters), 1)
        self.assertEqual(clusters[0]['reasons'], ['duplicate_arxiv', 'duplicate_doi', 'preprint_vs_published'])
        self.assertEqual(clusters[0]['canonical_key'], 'ref4')

    def test_shared_bibliography_cli(self):
        import subprocess
        import sys
        launcher = Path(__file__).with_name('run.py')
        def run_cli(*args):
            return subprocess.check_output([sys.executable, str(launcher), *args], encoding='utf-8', timeout=30)
        lib = self.root / 'lib.json'
        bib = self.root / 'refs.bib'
        bib.write_text('@article{a, title={Test}, author={Lee, A}, year={2024}}', 'utf-8')
        self.assertEqual(json.loads(run_cli('bib', 'import', lib, bib))['added_count'], 1)
        self.assertEqual(len(json.loads(run_cli('bib', 'search', lib, '--query', 'Test'))), 1)
        self.assertEqual(run_cli('bib', 'export-bib', lib), run_cli('cite', 'export-bib', lib))
        self.assertEqual(json.loads(run_cli('bib', 'detect-versions', lib))['checked'], 1)
        self.assertEqual(json.loads(run_cli('cite', 'detect-versions', lib))['file'], str(lib))

    def test_single_audit_for_json_and_markdown(self):
        import citation_tokens
        draft, md = self.root / 'draft.json', self.root / 'check.md'
        (self.root / 'data.json').write_text('{"value": "记录"}', 'utf-8')
        self.d.update(data_bindings={'key': dict(file='data.json', path='value')})
        self.d['blocks'][1] = '按{{key}}分组。'
        draft.write_text(json.dumps(self.d), 'utf-8')
        Report(self.d, self.root).build().save(self.path)
        with patch('audit.check', wraps=check) as audit, patch('template.validate_ooxml', wraps=validate_ooxml) as validate, \
                patch('citation_tokens._load_data_bindings', wraps=citation_tokens._load_data_bindings) as read:
            result = run_all(self.path, draft=draft, compliance_md=md)
        for operation in (audit, validate, read):
            operation.assert_called_once()
        standalone = compliance_report.build_compliance_report(self.path, draft_path=draft)
        self.assertEqual(md.read_text('utf-8'), compliance_report.render_markdown(standalone))
        self.assertEqual(result['compliance']['summary_counts'], standalone['summary_counts'])
        with self.assertRaises(FileExistsError):
            run_all(self.path, draft=draft, compliance_md=md)

    def test_style_comparison_reports_latin_alignment_and_spacing(self):
        expected = dict(latin='Times New Roman', align='justify', multiple=1.5)
        actual = dict(latin='Arial', align='left', exact=22)
        issues = compliance_report._compare_style_dict(actual, expected)
        self.assertEqual(len(issues), 3, issues)
        self.assertFalse(compliance_report._compare_style_dict(expected, expected))

    def test_explicit_comparison_rules_override_draft(self):
        self.d['margins'] = [3, 2.5, 3, 2]
        draft, rules = self.root / 'draft.json', self.root / 'rules.json'
        draft.write_text(json.dumps(self.d), 'utf-8')
        rules.write_text(json.dumps({'margins': [4, 4, 4, 4]}), 'utf-8')
        Report(self.d, self.root).build().save(self.path)
        result = run_all(self.path, draft=draft, rules=rules)
        self.assertFalse(result['passed'])
        self.assertFalse(result['audit']['errors'])
        self.assertEqual(result['compliance']['spec_source'], rules.name)
        self.assertIn('margins', [row['id'] for row in result['compliance']['failed_items']])
        preset_rules = compliance_report._load_rules_bundle(self.d, 'gb-thesis', None)[0]
        self.assertEqual(preset_rules, compliance_report._load_rules_bundle(None, 'gb-thesis', None)[0])

    def test_invalid_word_file_stops_before_content_checks(self):
        self.path.write_bytes(b'broken')
        result = run_all(self.path)
        self.assertFalse(result['passed'])
        self.assertTrue(result['ooxml_issues'])
        self.assertIsNone(result['citations'])
        self.assertIsNone(result['manuscript'])

    def test_template_options_fail_before_creating_output(self):
        import run
        import sys
        out = self.root / 'output'
        draft = self.root / 'input.json'
        draft.write_text('{}', 'utf-8')
        for args in (['--keep-front'], ['--template', str(draft)], ['--back-from', '1'],
                     ['--template', str(draft), '--keep-front', '--front-until', '0']):
            argv = ['run.py', 'build', str(draft), '--out', str(out), *args]
            with patch.object(sys, 'argv', argv), patch('builtins.print'):
                self.assertEqual(run.main(), 2)
            self.assertFalse(out.exists())

    def test_automated_layout_safeguards_and_long_table_cross_page(self):
        from PIL import Image
        # Create a tall portrait image to verify both width and height body clamping
        img_path = self.root / 'tall.png'
        Image.new('RGB', (400, 1200), (80, 120, 160)).save(img_path)

        long_rows = [['序号', '指标', '数值']] + [[str(i), f'项目{i}', f'{i*10}'] for i in range(1, 16)]
        short_rows = [['指标', '值'], ['A', '1'], ['B', '2']]
        d = dict(
            profile='generic',
            stage='complete',
            title='自动排版防御测试',
            meta={'name': '测试'},
            blocks=[
                {'h': '1　版面保护'},
                {
                    'figure': '超大纵向示意图',
                    'file': 'tall.png',
                    'width': 25,  # Intentionally exceeds A4 width & height!
                    'lead': '示意图见{ref}。',
                    'analysis': '由{ref}可见图片已自动按版心缩放。',
                },
                {
                    'table': '短表保持整表同页',
                    'lead': '短表见{ref}。',
                    'widths': [2, 2],
                    'rows': short_rows,
                    'analysis': '由{ref}可见短表行间保持连页。',
                },
                {
                    'table': '长表自动续表重复表头',
                    'lead': '长表见{ref}。',
                    'widths': [1, 3, 2],
                    'rows': long_rows,
                    'analysis': '由{ref}可见长表超过12行自动允许跨页拆分并重复表头。',
                },
            ],
            claims=[{'text': '由图1可见图片已自动按版心缩放。', 'basis': 'provided', 'evidence': '构建检查'}],
            references=[],
            sources=[],
            pages={'1': 1},
            body_pages=1,
        )
        rep = Report(d, self.root)
        doc = rep.build()
        out = self.root / 'layout_guard.docx'
        doc.save(out)

        # Verify auto-scale adjustment recorded and image fits within body width & height
        adj_kinds = {a['kind'] for a in rep.layout_adjustments}
        self.assertIn('figure_auto_scale', adj_kinds)
        self.assertIn('long_table_auto_split', adj_kinds)
        self.assertLessEqual(doc.inline_shapes[0].width.cm, rep.width + 0.05)
        self.assertLessEqual(doc.inline_shapes[0].height.cm, 15.1)

        # Verify figure paragraph & heading have keep_with_next=True and keep_together=True
        h1 = next(p for p in doc.paragraphs if p.style.name == 'Heading 1')
        self.assertTrue(h1.paragraph_format.keep_with_next)
        self.assertTrue(h1.paragraph_format.keep_together)
        fig_p = next(p for p in doc.paragraphs if p._p.xpath('.//w:drawing'))
        self.assertTrue(fig_p.paragraph_format.keep_with_next)
        self.assertTrue(fig_p.paragraph_format.keep_together)

        # Verify short table keeps interior rows together while long table releases interior rows with tblHeader
        body_tables = [t for t in doc.tables if len(t.rows) in (3, 16)]
        short_t, long_t = body_tables[0], body_tables[1]
        self.assertTrue(short_t.rows[1].cells[0].paragraphs[0].paragraph_format.keep_with_next)
        self.assertTrue(long_t.rows[0]._tr.xpath('./w:trPr/w:tblHeader'))
        self.assertTrue(long_t.rows[0].cells[0].paragraphs[0].paragraph_format.keep_with_next)
        self.assertFalse(long_t.rows[1].cells[0].paragraphs[0].paragraph_format.keep_with_next)

        au = check(out, d, base_dir=self.root)
        self.assertEqual(au['errors'], [], au)

    def test_template_inheritance_label_refs_and_quarto_data_bindings(self):
        import hashlib
        from PIL import Image
        # Prepare bound JSON + CSV experiment results and 2 small images
        metrics_p = self.root / 'metrics.json'
        metrics_p.write_text(json.dumps({'eval': {'acc': 96.42}}), encoding='utf-8')
        metrics_sha = hashlib.sha256(metrics_p.read_bytes()).hexdigest()

        csv_p = self.root / 'bench.csv'
        csv_p.write_text('方案,耗时ms\n基线,120\n本文方法,48\n', encoding='utf-8')
        csv_sha = hashlib.sha256(csv_p.read_bytes()).hexdigest()

        for fn in ('a.png', 'b.png'):
            Image.new('RGB', (200, 120), (100, 140, 180)).save(self.root / fn)

        d = dict(
            profile='teacher',
            document_type='毕业论文',
            stage='complete',
            title='模板继承与可计算数据绑定测试',
            meta={'name': '测试'},
            abstract='本测试验证模板继承、语义标签自动引用及本地数据绑定。',
            keywords=['模板继承', '语义引用', '数据绑定'],
            abstract_en='This test verifies template inheritance, semantic label refs, and local data bindings.',
            keywords_en=['Inheritance', 'Labels', 'Bindings'],
            data_bindings={
                'acc': {'file': 'metrics.json', 'path': 'eval.acc', 'format': '{:.1f}%', 'sha256': metrics_sha},
                'bench_tbl': {'file': 'bench.csv', 'sha256': csv_sha},
            },
            teacher={
                'extends': 'hutb-thesis',
                'rules': [
                    {
                        'source': '学院微调通知',
                        'set': {
                            'body': {'exact': 20},  # Only override exact line spacing; cn/pt/indent inherited!
                            'words': [10, None],
                            'abstract_words': [10, 300],
                            'abstract_en_words': [5, 300],
                            'references': [0, None],
                            'foreign_references': [0, None],
                            'toc': False,  # Cleanly overrides inherited toc=True & drops toc_depth/toc_page_num!
                        },
                    }
                ],
                'criteria': [
                    {'source': '学院微调通知', 'item': '实验准确率核验', 'status': 'verified', 'where': '96.4%', 'evidence': 'metrics.json'}
                ],
            },
            blocks=[
                {'h': '1　系统方法', 'label': 'method'},
                '在{sec:method}中，系统架构见{fig:arch}，核心目标函数见{eq:loss}，实测准确率达{{acc}}，详细耗时对比见{tab:perf}。',
                {'figure': '前置补充图', 'file': 'a.png', 'width': 8, 'lead': '补充图见{ref}。', 'analysis': '结合{ref}说明前置模块。'},
                {'figure': '核心架构图', 'label': 'arch', 'file': 'b.png', 'width': 8, 'lead': '总体架构如{ref}所示。', 'analysis': '由{ref}可见各层职责清晰。'},
                {'latex': r'L = \frac{1}{n}\sum_{i=1}^n (y_i - \hat{y}_i)^2', 'label': 'loss'},
                {
                    'table': '性能实测对比',
                    'label': 'perf',
                    'from_binding': 'bench_tbl',
                    'lead': '实测对比见{ref}。',
                    'analysis': '由{ref}可见本文方法耗时降至48ms。',
                },
            ],
            claims=[
                {'text': '实测准确率达{{acc}}', 'basis': 'run', 'input': 'metrics.json', 'output': '96.4%', 'evidence': 'metrics.json'}
            ],
            references=[],
            sources=[],
        )
        # Verify template inheritance deep-merged body style (inherited cn=宋体, pt=12, indent=24; overridden exact=20)
        resolved_rules = teacher.resolve(d)
        self.assertEqual(resolved_rules['body']['exact'], 20)
        self.assertEqual(resolved_rules['body']['cn'], '宋体')
        self.assertEqual(resolved_rules['body']['pt'], 12)
        self.assertFalse(resolved_rules['toc'])

        out = self.root / 'inherited_bound.docx'
        Report(d, self.root).build().save(out)
        self.assertEqual(validate_ooxml(out), [])
        doc = Document(out)
        full_txt = '\n'.join(p.text for p in doc.paragraphs)
        # Because a.png was inserted before b.png(label=arch), {fig:arch} MUST resolve to 图2!
        self.assertIn('系统架构见图2', full_txt)
        self.assertIn('核心目标函数见式(1)', full_txt)
        self.assertIn('实测准确率达96.4%', full_txt)
        self.assertIn('详细耗时对比见表1', full_txt)

        au = check(out, d, base_dir=self.root)
        self.assertEqual(au['errors'], [], au)
        self.assertIn('acc', au['evidence']['verified_bindings'])
        self.assertIn('bench_tbl', au['evidence']['verified_bindings'])

        # Fail-closed: tampering with bound metrics.json must be rejected!
        metrics_p.write_text(json.dumps({'eval': {'acc': 99.9}}), encoding='utf-8')
        au_tampered = check(out, d, base_dir=self.root)
        self.assertTrue(au_tampered['errors'])

    def test_session_check_chapter_and_compact_cli_modes(self):
        import subprocess
        import sys
        ws = self.root / 'sess_ws'
        draft = dict(
            profile='generic',
            stage='draft',
            title='分章校验测试',
            blocks=[
                {'h': '1　引言'},
                '第一章正文引用[@ref1, p. 12]。',
                {'h': '2　方法'},
                '第二章正文引用[@missing_key]。',
                {'latex': r'\badcmd{x}'},
            ],
            references=['张三. 测试论文[J]. 测试学报, 2024, 1(1): 1-5.'],
            sources=[{'title': '测试论文', 'local_id': 'S1', 'locator': '第12页', 'checked': 'fulltext', 'claim': '第一章正文引用'}],
            claims=[{'text': '第一章正文引用[@ref1, p. 12]。', 'basis': 'literature', 'cite_keys': ['ref1'], 'evidence': '第12页'}],
        )
        dp = self.root / 'sess_src.json'
        dp.write_text(json.dumps(draft, ensure_ascii=False), encoding='utf-8')
        session.init_workspace(ws, draft_path=dp)

        # Chapter 1 should pass single-chapter check; Chapter 2 should fail on both unknown LaTeX cmd & missing @key
        c1 = session.check_chapter(ws, 1)
        self.assertTrue(c1['passed'], c1)
        c2 = session.check_chapter(ws, 2)
        self.assertFalse(c2['passed'])
        self.assertTrue(any('公式语法错误' in e for e in c2['errors']), c2['errors'])
        self.assertTrue(any('missing_key' in e for e in c2['errors']), c2['errors'])

        # Fix chapter 2, merge with inline page locator [@ref1, p. 12], and test run.py build --compact
        ch2_path = ws / 'chapters/02.json'
        ch2_data = json.loads(ch2_path.read_text('utf-8'))
        ch2_data['blocks'] = [{'h': '2　方法'}, '第二章正文引用[@ref1, 第12页]。', {'latex': r'\alpha + \beta = \gamma'}]
        ch2_path.write_text(json.dumps(ch2_data, ensure_ascii=False), encoding='utf-8')
        self.assertTrue(session.check_chapter(ws, 2)['passed'])

        merged_p = self.root / 'merged_sess.json'
        mres = session.merge_workspace(ws, merged_p)
        self.assertTrue(mres['merged'], mres)
        md = json.loads(merged_p.read_text('utf-8'))
        self.assertIn('[1]', md['blocks'][1])
        self.assertIn('[1]', md['blocks'][3])

        # Test run.py formula check & build --compact on examples/complete.json
        run_py = Path(__file__).resolve().parent / 'run.py'
        skill_root = Path(__file__).resolve().parents[1]
        fproc = subprocess.run(
            [sys.executable, str(run_py), 'formula', 'check', '--expr', r'\mathbb{R}^n'],
            stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding='utf-8', timeout=60,
        )
        self.assertEqual(fproc.returncode, 0, fproc.stdout + fproc.stderr)
        self.assertTrue(json.loads(fproc.stdout)['ok'])

        bproc = subprocess.run(
            [sys.executable, str(run_py), 'build', str(skill_root / 'examples/complete.json'),
             '--out', str(self.root / 'compact_out'), '--draft-only', '--compact'],
            stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, encoding='utf-8', timeout=120,
        )
        self.assertEqual(bproc.returncode, 0, bproc.stdout + bproc.stderr)
        bres = json.loads(bproc.stdout)
        self.assertTrue(bres['ok'])
        self.assertNotIn('warnings', bres)  # --compact omits verbose non-blocking fields!

    def test_python310_syntax_compatibility_across_all_scripts(self):
        import ast
        import re
        skill_root = Path(__file__).resolve().parents[1]
        for folder in ('scripts', 'tools'):
            for py_file in sorted((skill_root / folder).glob('*.py')):
                src = py_file.read_text('utf-8')
                ast.parse(src, filename=str(py_file), feature_version=(3, 10))
                for lineno, line in enumerate(src.splitlines(), 1):
                    # PEP 701 (backslashes inside f-string expressions) is Python 3.12+ only
                    self.assertIsNone(
                        re.search(r'f[\'\"][^\'\"]*\{[^}]*\\[^}]*\}', line),
                        f'{py_file.name}:{lineno} uses Python 3.12-only backslash inside f-string expression',
                    )


if __name__ == '__main__':
    unittest.main()
