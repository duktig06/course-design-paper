"""Exercise draft and final rendering on a synthetic, directly checkable example."""
import json
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory

ROOT = Path(__file__).resolve().parents[1]


def run(script, *args, expected=0):
    cmd = [sys.executable, '-B', '-X', 'utf8', str(ROOT/'scripts'/script), *args]
    result = subprocess.run(cmd, stdout=subprocess.PIPE, encoding='utf-8', timeout=240)
    if result.returncode != expected:
        raise RuntimeError(f'{script} returned {result.returncode}\n{result.stdout}')
    return result.stdout


def main():
    with TemporaryDirectory(prefix='paper test ') as directory:
        temp = Path(directory)
        draft = temp/'示例.json'
        run('init_draft.py', '--from-md', ROOT/'examples/quickstart.md', '--type', '实验报告',
            '--output', draft)
        data = json.loads(draft.read_text('utf-8'))
        if data['stage'] != 'draft' or data['title'] != '文件去重规则的边界测试':
            raise RuntimeError('Unexpected Markdown import')
        for final in (False, True):
            folder = temp/('终稿' if final else '初稿')
            if final:
                # This derivation applies only to the synthetic three-record fixture.
                data.update(stage='complete', meta={'name': '合成样例'}, claims=[dict(
                    text='按文件名去重会保留记录一和记录三', basis='derivation',
                    evidence='第二章逐行比较文件名甲、甲、乙，每个名称保留首次出现的记录。')])
                draft.write_text(json.dumps(data, ensure_ascii=False), encoding='utf-8')
            run('preview.py', draft, folder, expected=int(not final))
            layout = folder/'layout.json'
            stats = json.loads(layout.read_text('utf-8'))
            name = 'report.docx' if final else 'draft.docx'
            if stats['document'] != name or not stats['toc_physical'] or stats['body_pages'] < 1:
                raise RuntimeError(stats)
            if not (folder/'check.pdf').is_file() or len(list(folder.glob('page-*.png'))) != stats['physical_pages']:
                raise RuntimeError('Preview incomplete')
            result = json.loads(run('check_all.py', folder/name, '--draft', draft, '--layout',
                                    layout, '--summary', expected=int(not final)))
            if result['passed'] != final or (not final and '初稿' not in str(result['blocking_errors'])):
                raise RuntimeError(result)
            print(name, stats['physical_pages'], 'pages, expected result confirmed')

        # Also exercise full multi-section university thesis rendering (Roman abstract + Roman TOC + body header + appendix)
        hutb_draft = temp/'hutb_smoke.json'
        run('init_draft.py', '--preset', 'hutb-thesis', '--title', '多节罗马页码渲染验证', '--cohort', '2026届', '--output', hutb_draft)
        hd = json.loads(hutb_draft.read_text('utf-8'))
        rset = hd['teacher']['rules'][0]['set']
        rset['words'] = [15, None]
        rset['abstract_words'] = [10, 300]
        rset['abstract_en_words'] = [5, 300]
        rset['references'] = [2, None]
        hd.update(
            stage='complete',
            meta={'school': '示例高校', 'name': '合成样例'},
            front_pages=[
                {'title': '本科毕业论文诚信声明', 'lines': ['声明由学生按学校原件替换。']},
                {'title': '本科毕业论文版权使用授权书', 'lines': ['授权条款由本人确认。']},
            ],
            abstract='本合成样例验证独立中英文摘要罗马页码、目录罗马重编号、正文页眉及附录独立编号。',
            keywords=['罗马页码', '自动目录', '三线表'],
            abstract_en='This synthetic fixture verifies separate Roman abstracts, restarted Roman TOC, headers, and appendix numbering.',
            keywords_en=['Roman', 'TOC', 'Appendix'],
            footnotes=['圈码脚注渲染验证。'],
            blocks=[
                {'h': '1　绪论'},
                '正文第一段按宋体小四固定二十二磅排版并引用中文[1]与外文文献[2]及脚注{fn:1}。',
                {'h': '1.1　指标核对', 'level': 2},
                {
                    'table': '核心指标对照',
                    'lead': '实测参数见{ref}，另见附录{app_tab:1}。',
                    'widths': [2, 3],
                    'rows': [['项目', '配置'], ['行距', '固定22磅']],
                    'note': '表注为小五号宋体。',
                    'analysis': '由{ref}可见开放式三线表与注释格式一致。',
                },
            ],
            appendix=[
                {'h': '附录A　补充表'},
                {
                    'table': '附录补充记录',
                    'lead': '补充数据见{ref}。',
                    'widths': [2, 3],
                    'rows': [['序号', '值'], ['1', '100']],
                    'analysis': '由{ref}可见附录表独立编号为表A-1。',
                },
            ],
            references=[
                '张三. 中文论文排版规范研究[J]. 测试学报, 2024, 10(1): 1-8.',
                'Smith J. Document Pagination Testing[J]. Test Journal, 2024, 5(2): 1-9.',
            ],
            sources=[
                {'title': '中文论文排版规范研究', 'local_id': 'S1', 'locator': '第1页', 'checked': 'fulltext', 'claim': '正文第一段按宋体小四固定二十二磅排版'},
                {'title': 'Document Pagination Testing', 'local_id': 'S2', 'locator': 'p.1', 'checked': 'fulltext', 'claim': '外文文献'},
            ],
            claims=[{'text': '正文第一段按宋体小四固定二十二磅排版并引用中文[1]与外文文献[2]', 'basis': 'literature', 'cite_ids': [1, 2], 'evidence': '合成样例'}],
        )
        hd['teacher']['criteria'] = [
            {'source': '规范', 'item': '主体完整', 'status': 'verified', 'where': '正文第一段按宋体小四', 'evidence': '合成测试'},
            {'source': '规范', 'item': '替换学校原封面', 'status': 'live'},
        ]
        hutb_draft.write_text(json.dumps(hd, ensure_ascii=False), encoding='utf-8')
        hutb_dir = temp/'hutb_out'
        run('preview.py', hutb_draft, hutb_dir, expected=0)
        h_stats = json.loads((hutb_dir/'layout.json').read_text('utf-8'))
        if h_stats['document'] != 'report.docx' or not h_stats.get('roman') or not h_stats['toc_physical']:
            raise RuntimeError(h_stats)
        tables = list(h_stats['table_pages'].values())
        if (sum(p['tables'] for p in tables) != 2
                or sum(p['horizontal'] for p in tables) != 6 or h_stats['table_errors']):
            raise RuntimeError(f'Expected six table rules, excluding header borders: {tables}')
        comp_md = hutb_dir/'验收报告.md'
        run('compliance_report.py', hutb_dir/'report.docx', '--draft', hutb_draft, '--layout', hutb_dir/'layout.json', '--format', 'md', '--output', comp_md, expected=0)
        if not comp_md.is_file():
            raise RuntimeError('Missing compliance report')
        print('hutb-thesis', h_stats['physical_pages'], 'pages, roman=', h_stats['roman'], 'confirmed')


if __name__ == '__main__':
    main()
