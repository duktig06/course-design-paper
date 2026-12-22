"""Read local assignment material as data. Retain source locations for the agent."""
import argparse
import re
from pathlib import Path
from zipfile import ZipFile

from lxml import etree as ET

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


def package(path):
    with ZipFile(path) as z:
        if sum(i.file_size for i in z.infolist()) > 250_000_000:
            raise ValueError('文件过大，请在原应用中分段核对')
        if any(n.startswith(('word/media/', 'xl/media/', 'xl/drawings/')) for n in z.namelist()):
            print('【复核】含图形或图像，请核对原始版面和图中文字')
        if path.suffix.lower() == '.xlsx':
            return
        for name in z.namelist():
            if not re.fullmatch(r'word/(document|comments|header\d+|footer\d+|footnotes|endnotes)\.xml', name):
                continue
            root = ET.fromstring(z.read(name), ET.XMLParser(resolve_entities=False, no_network=True))
            if any(elem.tag in (W + 'ins', W + 'del', W + 'moveFrom', W + 'moveTo') for elem in root.iter()):
                print('【复核】含修订，下列文字省略删除内容，须核对原文与最新批注')
            for i, p in enumerate(root.iter(W + 'p'), 1):
                if any(a.tag in (W + 'del', W + 'moveFrom') for a in p.iterancestors()):
                    continue
                parts = []
                for e in p.iter():
                    if e.tag not in (W + 't', W + 'tab', W + 'br', W + 'commentReference'):
                        continue
                    if next(e.iterancestors(W + 'p'), None) is not p:
                        continue
                    if any(a.tag in (W + 'del', W + 'moveFrom') for a in e.iterancestors()):
                        continue
                    parts.append(
                        e.text or '' if e.tag == W + 't'
                        else '【批注' + e.get(W + 'id', '') + '】' if e.tag == W + 'commentReference'
                        else ' '
                    )
                text = ''.join(parts).strip()
                if not text:
                    continue
                loc = [name.split('/')[-1], f'段{i}']
                for a in reversed(list(p.iterancestors())):
                    if a.tag == W + 'comment':
                        loc.append('批注' + a.get(W + 'id', ''))
                    for k, v in [('tbl', '表'), ('tr', '行'), ('tc', '格')]:
                        if a.tag == W + k:
                            loc.append(v + str(1 + sum(1 for _ in a.itersiblings(W + k, preceding=True))))
                print('/'.join(loc), text)


def read(path):
    ext = path.suffix.lower()
    if ext in ('.docx', '.xlsx'):
        package(path)
        if ext == '.xlsx':
            import openpyxl
            book = openpyxl.load_workbook(path, read_only=True, keep_links=False, data_only=False)
            vals = openpyxl.load_workbook(path, read_only=True, keep_links=False, data_only=True)
            try:
                print('【复核】核对合并范围、隐藏行列、批注和公式结果')
                for sheet in book:
                    vsheet = vals[sheet.title] if sheet.title in vals.sheetnames else None
                    print('工作表', sheet.title, sheet.sheet_state)
                    if (sheet.max_row or 1) * (sheet.max_column or 1) > 2000000:
                        raise ValueError('请按工作表分段读取')
                    vrows = iter(vsheet) if vsheet is not None else iter(())
                    for row in sheet:
                        vrow = next(vrows, ())
                        vmap = {vc.coordinate: vc.value for vc in vrow}
                        cells = []
                        for c in row:
                            if c.value is None:
                                continue
                            cv = vmap.get(c.coordinate)
                            if isinstance(c.value, str) and c.value.startswith('=') and cv is not None and cv != c.value:
                                cells.append(f'{c.coordinate} {c.value} (值:{cv})')
                            else:
                                cells.append(f'{c.coordinate} {c.value}')
                        if cells:
                            print(' | '.join(cells))
            finally:
                book.close()
                vals.close()
    elif ext == '.pdf':
        import pypdfium2 as pdf
        with pdf.PdfDocument(path) as doc:
            for i, page in enumerate(doc, 1):
                try:
                    tp = page.get_textpage()
                    try:
                        text = tp.get_text_bounded().strip()
                    finally:
                        tp.close()
                finally:
                    page.close()
                print('第', i, '页', text or '【复核】未识别出文字，需逐页看图或 OCR')
    elif ext in ('.txt', '.md', '.csv', '.tsv', '.json', '.bib', '.ris', '.yaml', '.yml'):
        for i, line in enumerate(path.read_text('utf-8-sig').splitlines(), 1):
            if line.strip():
                print(f'行{i}', line)
    else:
        raise ValueError('请使用原应用、临时转换或逐页看图核对')


if __name__ == '__main__':
    ap = argparse.ArgumentParser()
    ap.add_argument('files', type=Path, nargs='+')
    failed = False
    for path in ap.parse_args().files:
        print('\n【资料】', path.name)
        try:
            read(path)
        except Exception as exc:
            failed = True
            print('【未读完】', exc)
    raise SystemExit(int(failed))
