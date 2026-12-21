"""Local evidence inventory and checks. Only the explicit doi subcommand uses the network."""
import argparse, json, re, os, hashlib, base64
from pathlib import Path
from decimal import Decimal
from citation_tokens import NUMERIC, numbers

def read(p):return json.loads(p.read_text('utf-8-sig'))
def digest(b):return hashlib.sha256(b).hexdigest()
def norm(s):return re.sub(r'[\W_]+','',s.casefold())
def inventory(root):
    if not root.is_dir():raise ValueError("请指定有效项目目录")
    skip={'target','build','dist','node_modules','__pycache__','venv','vendor','coverage'}
    for base,dirs,files in os.walk(root):
        dirs[:]=sorted(n for n in dirs if not n.startswith('.') and n not in skip and not (Path(base)/n).is_symlink())
        for name in sorted(files):
            p=Path(base)/name
            if p.is_symlink() or not p.is_file() or name.startswith('.') or re.search('secret|password|credential|private.key|token',name,re.I):continue
            if p.suffix.lower() not in '.py .java .kt .c .cc .cpp .h .js .ts .jsx .tsx .vue .go .rs .sql .m .r .ipynb .csv .log .png .jpg .md .txt .cs .php .html .css .scss .swift .dart .rb .sh .toml .yaml .yml .proto .graphql'.split():continue
            row=dict(file=p.relative_to(root).as_posix(),bytes=p.stat().st_size)
            if row['bytes']>20000000:row['review']='大文件未索引';yield row;continue
            raw=p.read_bytes();row['sha256']=digest(raw)
            if p.suffix=='.ipynb':
                row['cells']=[{'cell':i,'execution':c.get('execution_count'),'outputs':[o.get('output_type') for o in c.get('outputs',[])]}
                              for i,c in enumerate(json.loads(raw.decode('utf-8-sig'))['cells'],1) if c.get('cell_type')=='code']
            elif p.suffix.lower() not in ('.png','.jpg','.csv','.log'):
                row['symbols']=[(i,m[1]) for i,line in enumerate(raw.decode('utf8','replace').splitlines(),1)
                    if (m:=re.search(r'\b(?:class|def|function|interface|func|CREATE\s+TABLE(?:\s+IF\s+NOT\s+EXISTS)?)\s+[`"]?([\w.]+)',line,re.I))]
            yield row

def notebook(path,out):
    out.mkdir(parents=True,exist_ok=False)
    for i,c in enumerate(read(path)['cells'],1):
        for j,o in enumerate(c.get('outputs',[]),1):
            name=f'cell-{i}-output-{j}'
            data=o.get('data',{})
            if 'image/png' in data:
                b=base64.b64decode(''.join(data['image/png']))
                if not b.startswith(b'\x89PNG\r\n\x1a\n'):raise ValueError('无效 PNG')
                (out/(name+'.png')).write_bytes(b)
            text=o.get('text') or data.get('text/plain') or o.get('traceback')
            if text:(out/(name+'.txt')).write_text(''.join(text) if not o.get('traceback') else '\n'.join(text),'utf8')

def clean_doi(code):
    return re.sub(r'^(?:https?://(?:dx\.)?doi\.org/|doi:\s*)','',str(code or '').strip(),flags=re.I).strip()

def doi(code):
    from urllib.parse import quote
    from urllib.request import Request, urlopen
    code=clean_doi(code)
    if not re.fullmatch(r'10\.\d{4,9}/[^\s]+',code):raise ValueError('请输入单条 DOI')
    req=Request('https://api.crossref.org/works/'+quote(code,safe=''),headers={'User-Agent':'course-design-paper/1.0.0'})
    with urlopen(req,timeout=15) as resp:
        m=json.load(resp)['message']
    if m['DOI'].lower()!=code.lower():raise ValueError('DOI 返回不匹配')
    return {k:m.get(k) for k in ('DOI','title','author','container-title','published','volume','issue','page','URL')}

def _source_segments(raw, ext, pdf_page=None):
    """Yield page/paragraph segments from the same bytes that are fingerprinted."""
    from io import BytesIO
    if ext in ('.txt','.md','.csv','.tsv','.json','.html'):
        yield None, raw.decode('utf-8-sig',errors='replace')
    elif ext == '.docx':
        from zipfile import ZipFile
        from docx import Document
        with ZipFile(BytesIO(raw)) as archive:
            if sum(item.file_size for item in archive.infolist()) > 250_000_000:
                raise ValueError('原件解压体积过大，请分段核验')
        doc = Document(BytesIO(raw))
        for p in doc.paragraphs:
            yield None, p.text
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    yield None, cell.text
    elif ext == '.pdf':
        import pypdfium2 as pdf
        with pdf.PdfDocument(raw) as doc:
            if pdf_page is not None and (type(pdf_page) != int or not 1 <= pdf_page <= len(doc)):
                raise ValueError('PDF 物理页超出范围')
            pages = range(len(doc)) if pdf_page is None else [pdf_page-1]
            for n in pages:
                page = doc[n]
                try:
                    text_page = page.get_textpage()
                    try:
                        text = text_page.get_text_bounded()
                    finally:
                        text_page.close()
                finally:
                    page.close()
                yield n+1, text
    else:
        raise ValueError('暂不支持提取该格式文本 '+ext)


def verify_quote_in_file(src_path,quote,pdf_page=None):
    """Check within a single PDF page, Word paragraph or cell, ignoring whitespace."""
    compact_quote = re.sub(r'\s+', '', quote)
    if len(compact_quote) < 6:
        return dict(found=False,reason='原文摘录 quote 至少需要 6 个非空字符')
    try:
        raw = src_path.read_bytes()
        for page, text in _source_segments(raw, src_path.suffix.lower(), pdf_page):
            if compact_quote in re.sub(r'\s+', '', text):
                result = dict(found=True, sha256=digest(raw))
                if page is not None:
                    result['page'] = page
                return result
    except Exception as exc:
        return dict(found=False, reason='无法读取原件 '+str(exc))
    return dict(found=False,reason='在指定本地原件中未检索到该原文摘录 quote')


QUANTITY = re.compile(
    r'(?<![\d.])([+-]?\d+(?:\.\d+)?)\s*(百分点|%|％|毫秒|秒|分钟|小时|天|人|份|个|例|条|次|倍|年|[a-zA-Z]+)?'
)


def quantities(text):
    values = {}
    for m in QUANTITY.finditer(NUMERIC.sub('', text)):
        unit = (m[2] or '').replace('％', '%')
        values[(Decimal(m[1]), unit)] = m.group().strip()
    return values


def validate_local(source, index, base_dir, errors, review):
    """Legacy catalogue labels remain manual. A declared file always requires a readable quote."""
    local = source.get('local', '').strip()
    quote = source.get('quote', '').strip()
    label = f'文献{index}'
    if source.get('checked') != 'fulltext':
        return None
    if not local:
        review.append(label+'未提供本地原件，请人工对照原文与著录')
        return None
    path = Path(local)
    folder = Path(base_dir).resolve() if base_dir is not None else None
    file_exts = {'.pdf', '.docx', '.doc', '.txt', '.md', '.csv', '.tsv', '.json', '.html', '.xlsx', '.png', '.jpg', '.jpeg'}
    is_file_ref = path.is_absolute() or path.suffix.lower() in file_exts or '/' in local or '\\' in local
    if not is_file_ref and not (folder and (folder/path).is_file()):
        review.append(label+'仅提供馆藏标识，请人工核读原文')
        return None
    if not folder:
        errors.append(label+'缺少原件基准目录')
        return None
    try:
        path = (folder/path).resolve()
        if not path.is_relative_to(folder):
            errors.append(label+'本地原件须位于草稿目录内')
            return None
        if not path.is_file():
            errors.append(label+'本地原件不存在 '+local)
            return None
        if not quote:
            errors.append(label+'缺少本地原文摘录 quote')
            return None
        result = verify_quote_in_file(path, quote, source.get('pdf_page'))
    except Exception as exc:
        errors.append(label+'本地原件读取失败 '+str(exc))
        return None
    if not result['found']:
        errors.append(label+'原文摘录核验失败 '+result['reason'])
        return None
    if source.get('sha256') and source['sha256'] != result['sha256']:
        errors.append(label+'原件版本与记录不一致')
        return None
    if source.get('pdf_page') is not None and result.get('page') != source['pdf_page']:
        errors.append(label+'摘录与指定 PDF 物理页不符')
        return None
    return result


def validate(d,doc,errors,review,base_dir=None):
    refs=d.get('references',[])
    from docx.oxml.ns import qn
    from docx.table import Table
    from quality import main_paragraphs,compact
    main_ps=list(main_paragraphs(doc,d))
    lines=[p.text for _,p in main_ps if p.style.name=='ReportBody']
    if main_ps:
        first_el=main_ps[0][1]._p
        last_el=main_ps[-1][1]._p
        in_range=False
        for child in doc._element.body:
            if child is first_el:in_range=True
            if in_range and child.tag==qn('w:tbl'):
                tbl=Table(child,doc)
                for row in tbl.rows:
                    for cell in row.cells:
                        if cell.text.strip():lines.append(cell.text.strip())
            if child is last_el:break
    full='\n'.join(lines)
    rows=d.get('sources',[])
    if d.get('stage') not in ('plan','draft','complete'):
        errors.append('缺少或无法识别 stage，按待核验稿处理')
    if d.get('stage')=='complete' and not d.get('claims'):errors.append('缺少主要结论与证据对照')
    if (d.get('stage')=='complete' or 'sources' in d) and len(rows)!=len(refs):errors.append('引文核验记录数量不符')
    if refs and not rows:review.append('未记录逐条引文来源，需核验原文')
    verified = {}
    author_year = d.get('citation_style') == 'author-year'
    ay_re = re.compile(r'[（(][^）()]{2,80}(?:19|20)\d{2}[a-z]?[^）()]{0,20}[）)]')
    citations = []
    for line in lines:
        try:
            ids = {n for token in NUMERIC.findall(line) for n in numbers(token)} if not author_year else set()
        except ValueError as exc:
            errors.append(str(exc))
            ids = set()
        citations.append((line, ids))
    seen=set()
    for i,(r,s) in enumerate(zip(refs,rows),1):
        loc=s.get('locator','').strip()
        title=norm(s.get('title',''))
        raw_doi=clean_doi(s.get('doi',''))
        key=raw_doi.lower() or title
        if not title or title not in norm(r) or key in seen:errors.append(f'文献{i}题名不匹配或记录重复')
        seen.add(key)
        online=re.fullmatch(r'https?://[^/\s]+(?:/[^\s]*)?',s.get('url',''))
        local_ref=s.get('local','').strip()
        if not loc or not (online or local_ref or s.get('local_id','').strip()) or s.get('checked')!='fulltext':
            errors.append(f'文献{i}须核读原文并注明来源与位置')
        result = validate_local(s, i, base_dir, errors, review)
        if result:
            verified[str(i)] = result
        if author_year:
            if not s.get('claim','').strip() or not any(s['claim'] in line and ay_re.search(line) for line,_ in citations):
                errors.append(f'文献{i}论点与著者-出版年引文位置不符')
        elif not s.get('claim','').strip() or not any(s['claim'] in line and i in ids for line,ids in citations):
            errors.append(f'文献{i}论点与引文位置不符')
        if raw_doi and not re.fullmatch(r'10\.\d{4,9}/[^\s]+',raw_doi):errors.append(f'文献{i} DOI 格式不符')
    for i,c in enumerate(d.get('claims',[]),1):
        if not c.get('text','').strip() or not any(c['text'] in line for line in lines) or not c.get('evidence','').strip() or c.get('basis') not in ('run','source','literature','provided','derivation'):
            errors.append(f'论点{i}缺少正文定位或依据')
        if c.get('basis')=='literature':
            cite_ids = c.get('cite_ids')
            if author_year:
                ay_matches = [line for line,_ in citations if c.get('text') and c['text'] in line and ay_re.search(line)]
                if not ay_matches:
                    errors.append(f'文献论点{i}缺少同段著者-出版年引文')
                    continue
                if cite_ids is not None and (not isinstance(cite_ids,list) or not cite_ids or not all(type(n)==int and 1<=n<=len(refs) for n in cite_ids)):
                    errors.append(f'文献论点{i}的 cite_ids 须为有效文献编号列表')
                    continue
                if not cite_ids:
                    cite_ids = [idx for idx, s in enumerate(rows, 1) if s.get('claim') and any(s['claim'] in line for line in ay_matches)]
            else:
                matches = [ids for line,ids in citations if c.get('text') and c['text'] in line and ids]
                if cite_ids is not None:
                    if not isinstance(cite_ids,list) or not cite_ids or not all(type(n)==int and 1<=n<=len(refs) for n in cite_ids):
                        errors.append(f'文献论点{i}的 cite_ids 须为有效文献编号列表')
                        continue
                    if not any(set(cite_ids) <= ids for ids in matches):
                        errors.append(f'文献论点{i}未在同段引用指定文献 {cite_ids}')
                        continue
                elif not matches:
                    errors.append(f'文献论点{i}缺少同段引文')
                    continue
                elif len(set.union(*matches)) == 1:
                    cite_ids = list(matches[0])
                else:
                    review.append(f'文献论点{i}存在多个候选来源，请指定 cite_ids')
                    continue
            values = quantities(c['text'])
            if values and cite_ids:
                grounded = [n for n in cite_ids if str(n) in verified]
                supported = set()
                for n in grounded:
                    supported.update(quantities(rows[n-1]['quote']))
                missing = [raw for key,raw in values.items() if key not in supported]
                if missing:
                    message = f'文献论点{i}的数值或单位 {missing} 未在已核原文摘录中找到，请核对文献 {cite_ids} 或记录推导'
                    if len(grounded)==len(cite_ids):
                        errors.append(message)
                    else:
                        review.append(message)
        if c.get('basis')=='source' and re.search('实测|测试通过|显著提高',c.get('text','')):errors.append(f'论点{i}不能从源码推断实测结果')
        if c.get('basis')=='run' and not all(c.get(k) is not None and str(c[k]).strip() for k in ['input','output']):errors.append(f'实测论点{i}缺输入或输出')
    for p in full.splitlines():
        if re.search('显著提升|显著提高|完全解决|绝对安全|全部通过|大幅提升|远优于',p):
            review.append('核对比较条件、量化依据与适用范围 '+p[:50])
    return dict(sources=len(rows), claims=len(d.get('claims',[])), verified_local=verified,
                scope='核对本地摘录、数值与位置，因果、指标口径及语义需核读')


def cited(line,n):
    return any(n in numbers(token) for token in NUMERIC.findall(line))


if __name__=='__main__':
    ap=argparse.ArgumentParser()
    modes=ap.add_subparsers(dest='cmd',required=True)
    modes.add_parser('index').add_argument('root',type=Path)
    nb=modes.add_parser('notebook');nb.add_argument('file',type=Path);nb.add_argument('out',type=Path)
    modes.add_parser('doi').add_argument('code')
    vq=modes.add_parser('verify-source',help='Verify a verbatim quote inside a local PDF/DOCX/MD/TXT source')
    vq.add_argument('source_file',type=Path)
    vq.add_argument('quote')
    vq.add_argument('--pdf-page',type=int)
    a=ap.parse_args()
    if a.cmd=='notebook':notebook(a.file,a.out)
    elif a.cmd=='verify-source':
        res=verify_quote_in_file(a.source_file,a.quote,a.pdf_page)
        print(json.dumps(res,ensure_ascii=False,indent=2))
        raise SystemExit(0 if res['found'] else 1)
    else:print(json.dumps(doi(a.code) if a.cmd=='doi' else list(inventory(a.root)),ensure_ascii=False,indent=2))
