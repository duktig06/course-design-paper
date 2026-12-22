"""Validate actual page labels, headings, TOC, section length and physical print spans."""
import argparse,hashlib,json,os,re,shutil,subprocess,sys,tempfile
from pathlib import Path
import pypdfium2 as pdf
from doctor import find_soffice
from report import Report
from audit import check,draft_digest
from citation_tokens import plain_rich

def tight(s):
    return re.sub(r'\s+', '', s)


def _norm_heading(s):
    """Normalize heading text for bookmark comparison across full/half-width spaces and formula spacing."""
    s = re.sub(r'[\u200b-\u200d\ufeff]', '', str(s))
    s = s.replace('\u3000', ' ').replace('\xa0', ' ')
    return re.sub(r'\s+', '', s)


def _line_has_caption(page_text, cap):
    """Match figure/table caption anchored by line to avoid colliding with body prose citations."""
    lines = [tight(ln) for ln in page_text.splitlines() if ln.strip()]
    if any(ln == cap for ln in lines):
        return True
    # Allow a long caption wrapped cleanly across 2 consecutive lines.
    for a, b in zip(lines, lines[1:]):
        if a + b == cap:
            return True
    return False


def render(src, work, render_cache=None):
    pdf_out = src.with_suffix('.pdf')
    doc_hash = hashlib.sha256(src.read_bytes()).hexdigest()
    if render_cache is not None and doc_hash in render_cache:
        cached_pdf, cached_backend = render_cache[doc_hash]
        if Path(cached_pdf).is_file():
            shutil.copyfile(cached_pdf, pdf_out)
            return pdf_out, cached_backend
    exe, _ = find_soffice()
    if not exe:
        from win_com import export_pdf_com, find_win_office_com
        if find_win_office_com():
            backend = export_pdf_com(src, pdf_out)
            if render_cache is not None:
                cache_copy = work / f'cache_{doc_hash[:12]}.pdf'
                shutil.copyfile(pdf_out, cache_copy)
                render_cache[doc_hash] = (cache_copy, backend)
            return pdf_out, backend
        raise SystemExit('Install LibreOffice (or Word/WPS on Windows) or set SOFFICE to its executable')
    env=os.environ.copy()
    if sys.platform=='darwin' and not env.get('FONTCONFIG_FILE'):
        from xml.sax.saxutils import escape
        cfg=work/'fonts.conf'
        aliases=''.join(
            f'<alias binding="strong"><family>{a}</family><prefer><family>{b}</family></prefer></alias>'
            for a,b in [
                ('宋体','Songti SC'),('黑体','Heiti SC'),
                ('楷体','Kaiti SC'),('楷体_GB2312','Kaiti SC'),
                ('仿宋','STFangsong'),('仿宋_GB2312','STFangsong'),
                ('华文行楷','STXingkai'),('华文中宋','STZhongsong'),
            ]
        )
        cfg.write_text('<fontconfig><dir>/System/Library/Fonts</dir><dir>/Library/Fonts</dir><dir>'+escape(str(Path.home()/'Library/Fonts'))+'</dir><cachedir>'+escape(str(work/'cache'))+'</cachedir>'+aliases+'</fontconfig>')
        env.update(FONTCONFIG_FILE=str(cfg),FONTCONFIG_PATH=str(work))
    elif sys.platform.startswith('linux') and not env.get('FONTCONFIG_FILE'):
        from xml.sax.saxutils import escape
        cfg=work/'fonts.conf'
        aliases=''.join(
            '<alias binding="strong"><family>'+a+'</family><prefer>'
            +''.join(f'<family>{b}</family>' for b in prefs)+'</prefer></alias>'
            for a,prefs in [
                ('宋体',['Noto Serif CJK SC','AR PL UMing CN','WenQuanYi Zen Hei']),
                ('黑体',['Noto Sans CJK SC','WenQuanYi Zen Hei','WenQuanYi Micro Hei']),
                ('楷体',['AR PL UKai CN','Noto Serif CJK SC','WenQuanYi Zen Hei']),
                ('楷体_GB2312',['AR PL UKai CN','Noto Serif CJK SC','WenQuanYi Zen Hei']),
                ('仿宋',['Noto Serif CJK SC','AR PL UMing CN','WenQuanYi Zen Hei']),
                ('仿宋_GB2312',['Noto Serif CJK SC','AR PL UMing CN','WenQuanYi Zen Hei']),
                ('华文行楷',['AR PL UKai CN','Noto Serif CJK SC']),
                ('华文中宋',['Noto Serif CJK SC','AR PL UMing CN']),
            ]
        )
        cfg.write_text('<fontconfig><include ignore_missing="yes">/etc/fonts/fonts.conf</include><cachedir>'+escape(str(work/'cache'))+'</cachedir>'+aliases+'</fontconfig>')
        env.update(FONTCONFIG_FILE=str(cfg),FONTCONFIG_PATH=str(work))
    subprocess.run([exe,'--headless','-env:UserInstallation='+(work/'profile').as_uri(),
                    '--convert-to','pdf','--outdir',str(work),str(src)],check=True,timeout=120,env=env)
    if render_cache is not None and pdf_out.is_file():
        cache_copy = work / f'cache_{doc_hash[:12]}.pdf'
        shutil.copyfile(pdf_out, cache_copy)
        render_cache[doc_hash] = (cache_copy, 'LibreOffice')
    return pdf_out, 'LibreOffice'

def measure(doc,report):
    # Region entirely below the text area. Do not infer page one from the first heading.
    pages=[];footers={};roman={};issues=[]
    roman_re=re.compile(r'^[IVXLCDMivxlcdm]+$')
    for i,p in enumerate(doc):
        t=p.get_textpage()
        try:
            y=min(54,report.margins[1]*72/2.54-1)
            value=t.get_text_bounded(0,0,p.get_width(),y).strip()
            if value:
                digits=[int(v) for v in re.findall(r'\d+',value)]
                if digits:
                    footers[i]=digits
                elif roman_re.fullmatch(re.sub(r'\s+','',value)):
                    roman[i]=re.sub(r'\s+','',value)
                else:
                    raise ValueError(f'物理页 {i+1} 页脚无法识别：{value}')
            pages.append(t.get_text_bounded(0,y,p.get_width(),p.get_height()))
            if not pages[-1].strip():issues.append(f'检查空白或纯图片页 {i+1}')
            if abs(p.get_width()-595)>2 or abs(p.get_height()-842)>2:issues.append(f'纸张异常 {i+1}')
        finally:
            t.close()
            p.close()
    if not footers:raise ValueError('找不到正文页脚，请核对分节和字体')
    start=min(footers);end=max(footers)+1
    expect_front=report.has_cover or bool(report.front_pages) or report.toc or (report.abstract_layout=='separate' and bool(report.d.get('abstract')))
    if (start==0 and expect_front) or list(footers)!=list(range(start,end)) or any(v[0]!=i-start+1 for i,v in footers.items()):
        raise ValueError('前置页带页码、正文页脚缺失或不连续')
    if any(i>=start for i in roman):
        raise ValueError('正文区出现罗马数字页码')
    expect_roman=(report.abstract_layout=='separate' and report.abstract_page_num in ('roman','lower_roman') and bool(report.d.get('abstract'))) or (report.toc and report.toc_page_num in ('roman_restart','roman_continue','lower_roman_restart','lower_roman_continue'))
    if roman and not expect_roman:
        raise ValueError('前置页出现未配置的罗马数字页码')
    if end!=len(doc):raise ValueError('正文尾页未连续编号')
    # Pair bookmarks by occurrence, not by title. Repeated subheadings are valid.
    marks=[(m.get_title(),m.get_dest().get_index()) for m in doc.get_toc() if m.get_dest()]
    if [_norm_heading(x[0]) for x in marks]!=[_norm_heading(x[1]) for x in report.entries]:
        raise ValueError('PDF书签顺序与正文标题不一致，请核查标题样式及字体')
    mapping={str(n):pos-start+1 for (n,s,l),(_,pos) in zip(report.entries,marks)}
    if any(not 1<=v<=end-start for v in mapping.values()):raise ValueError('正文标题落在编号范围外')
    front=int(report.has_cover)+len(report.front_pages)
    toc_pages=[]
    if report.toc:
        indexes=[i for i in range(start) if tight(pages[i]).startswith('目录')]
        if len(indexes)!=1:raise ValueError('目录须单独起页且只出现一次')
        toc_pages=list(range(indexes[0],start))
    if report.abstract_layout!='separate':
        if (toc_pages[0] if toc_pages else start)!=front:issues.append('检查封面、说明或评审表跨页')
    return dict(physical_pages=len(doc),roman={str(k+1):v for k,v in roman.items()},toc_physical=[i+1 for i in toc_pages],body_first=start+1,
                body_last=end,body_pages=end-start,main_pages=None,pages=mapping,review=issues),pages,footers

def check_rules(doc,report,stats,by_page):
    # Generated tables span the text width. Ignore bitmap illustrations and filled code boxes.
    stats['table_errors']=[]
    stats['table_pages']={}
    width=report.width*72/2.54
    for pos,captions in by_page.items():
        page=doc[pos]
        try:
            body_top=page.get_height()-report.margins[0]*72/2.54
            strokes=[]
            available=True
            for obj in page.get_objects(filter=[pdf.raw.FPDF_PAGEOBJ_PATH]):
                bounds=getattr(obj,'get_bounds',None) or getattr(obj,'get_pos',None)
                if not bounds:
                    stats['review'].append(f'物理页{pos+1}需放大检查三线表')
                    available=False
                    break
                x,y,r,t=bounds()
                # LibreOffice may draw the header rule twice. Only exclude paths
                # entirely above the text area when a header rule is configured.
                if (report.header_spec and report.header_spec.get('border_bottom',True)
                        and y>body_top and t-y<=5):
                    continue
                if (abs(r-x-width)<8 and t-y<=5) or (r-x<=5 and t-y>6):
                    strokes.append((round((y+t)/2,2),abs(r-x)>8,pdf.raw.FPDFPageObj_GetDashCount(obj)))
        finally:
            page.close()
        if not available:continue
        horizontal=sum(h for _,h,_ in strokes)
        dashed=sum(d>0 for _,_,d in strokes)
        vertical=len(strokes)-horizontal
        stats['table_pages'][str(pos+1)]=dict(tables=len(captions),horizontal=horizontal,
                                               vertical=vertical,dashed=dashed)
        long_set={tight(c) for c in getattr(report,'long_table_captions',set())}
        has_long=any(c in long_set for c in captions)
        min_h=2*len(captions) if has_long else 3*len(captions)
        max_h=3*len(captions)
        if dashed or vertical or not (min_h<=horizontal<=max_h):
            stats['table_errors'].append(f'物理页{pos+1}三线表预览异常，{len(captions)}表、'
                f'{horizontal}横线、{vertical}竖线、{dashed}虚线。检查跨页、线型或渲染器，并逐表放大复核')

def inspect_page_layout(doc,report,stats,pages,footers):
    """Detect stranded bottom headings, large bottom whitespace before exhibits, and widow lines."""
    suggestions=[]
    heading_set={_norm_heading(s) for _,s,_ in report.entries}
    body_indices=sorted(footers)
    body_bottom=report.margins[1]*72/2.54
    for idx_pos,phys_i in enumerate(body_indices):
        lines=[ln.strip() for ln in pages[phys_i].splitlines() if ln.strip()]
        if not lines:continue
        if idx_pos<len(body_indices)-1:
            last_line=_norm_heading(lines[-1])
            if last_line in heading_set:
                msg=f'物理页{phys_i+1}底部疑似孤立标题「{lines[-1][:30]}」，请核对标题与后续正文是否保持同页'
                stats['review'].append(msg)
                suggestions.append(dict(page=phys_i+1,kind='orphan_heading',message=msg,fix_hint='检查标题段 keep_with_next 并调整前后图宽'))
            # Measure vertical empty gap at page bottom from actual PDF page height & object bounds
            page=doc[phys_i]
            try:
                page_h=page.get_height()
                body_top=page_h-report.margins[0]*72/2.54
                body_span=max(100.0,body_top-body_bottom)
                min_y=body_top
                for obj in page.get_objects():
                    bounds=getattr(obj,'get_bounds',None) or getattr(obj,'get_pos',None)
                    if not bounds:continue
                    x,y,r,t=bounds()
                    if y>body_bottom+4 and t<body_top+4:
                        if y<min_y:min_y=y
            finally:
                page.close()
            empty_ratio=(min_y-body_bottom)/body_span
            next_i=body_indices[idx_pos+1]
            next_page=doc[next_i]
            try:
                next_has_img=any(o.type==pdf.raw.FPDF_PAGEOBJ_IMAGE for o in next_page.get_objects())
            finally:
                next_page.close()
            next_lines=[ln.strip() for ln in pages[next_i].splitlines() if ln.strip()]
            next_starts_h1=bool(next_lines and _norm_heading(next_lines[0]) in heading_set)
            if empty_ratio>0.38 and not next_starts_h1:
                hint='减小下一页插图 width/max_height 或允许长表自动跨页（allow_split: true）以消除页尾大面积留白' if next_has_img else '核对是否存在超大不可拆分块或手工分页符，可适当调整图宽或拆分长表'
                msg=f'物理页{phys_i+1}底部留白约占版心 {round(empty_ratio*100)}%，建议优化图宽或布局'
                stats['review'].append(msg)
                suggestions.append(dict(page=phys_i+1,kind='large_bottom_whitespace',empty_ratio=round(empty_ratio,2),next_page_has_image=next_has_img,message=msg,fix_hint=hint))
    stats['layout_suggestions']=suggestions

def verify_render(doc,report,stats,pages,footers):
    issues=stats['review']
    for i,values in footers.items():
        expected=[i-stats['body_first']+2]
        if report.total:expected.append(stats['body_pages'])
        if values!=expected:raise ValueError(f'物理页{i+1}页脚{values}不匹配{expected}')
    if report.toc:
        actual=[]
        for phys in stats['toc_physical']:
            p=doc[phys-1]
            try:
                # Read only the page-number column at the right tab stop.
                right=p.get_width()-report.margins[3]*72/2.54
                tp=p.get_textpage()
                try:
                    tx=tp.get_text_bounded(right-32,54,right+4,p.get_height()-40)
                finally:
                    tp.close()
            finally:
                p.close()
            actual.extend(int(v) for v in re.findall(r'(\d+)\s*$',tx,re.M))
        expected=[stats['pages'][str(n)] for n,s,l in report.entries if l<=report.depth]
        if actual!=expected:raise ValueError('打印目录与实际正文页码不一致，请检查制表位、超长标题、字体及域缓存：'+str((actual,expected)))
    by_page={}
    app_num=report.appendix_numbering
    groups=[(report.d['blocks']+report.d.get('appendix',[]),False)] if app_num=='continuous' else [(report.d['blocks'],False),(report.d.get('appendix',[]),True)]
    for group_items,is_app in groups:
        for key,base_label in [('figure','图'),('table','表')]:
            prefix=(('图A-' if key=='figure' else '表A-') if app_num=='alpha' else ('附图' if key=='figure' else '附表')) if is_app else base_label
            for j,e in enumerate([b for b in group_items if isinstance(b,dict) and key in b],1):
                cap=tight(plain_rich(prefix+str(j)+e[key],short=False,appendix_numbering=app_num))
                found=[k for k in footers if _line_has_caption(pages[k],cap)]
                if not found:
                    found=[k for k in footers if cap in tight(pages[k])]
                if len(found)!=1:raise ValueError('未找到唯一图表题注，请核对版面或文字提取 '+cap)
                elif key=='figure':
                    page=doc[found[0]]
                    try:
                        if not any(obj.type==pdf.raw.FPDF_PAGEOBJ_IMAGE for obj in page.get_objects()):
                            raise ValueError('图片可能与题注分离 '+cap)
                    finally:
                        page.close()
                else:
                    pos=found[0]
                    by_page.setdefault(pos,[]).append(cap)
                    page_tight=tight(pages[pos])
                    is_long=cap in {tight(c) for c in getattr(report,'long_table_captions',set())}
                    if not is_long and any(tight(plain_rich(str(v),short=False,appendix_numbering=app_num)) not in page_tight
                           for row in e['rows'] for v in row if '{math:' not in str(v)):
                        issues.append('表格跨页或内容未完整提取 '+cap)
    if report.table_style=='three':check_rules(doc,report,stats,by_page)
    elif by_page:issues.append('按教师表格样式放大复核实际边框和跨页 '+report.table_style)
    inspect_page_layout(doc,report,stats,pages,footers)

def paginate(writer,folder,images=True):
    folder=folder.resolve();folder.mkdir(parents=True,exist_ok=False)
    cache={}
    render_cache={}
    with tempfile.TemporaryDirectory() as tmp:
        work=Path(tmp)
        for pass_id in range(5):
            f=work/f'pass{pass_id}.docx'
            report=writer(f,cache)
            pdfpath,renderer_name=render(f,work,render_cache=render_cache)
            with pdf.PdfDocument(pdfpath) as doc:
                stats,pages,footers=measure(doc,report)
                fresh={k:stats[k] for k in ('pages','body_pages')}
                if fresh!=cache:
                    cache=fresh
                    continue
                verify_render(doc,report,stats,pages,footers)
                if images:
                    for j,p in enumerate(doc):
                        try:
                            p.render(scale=1.75).to_pil().save(folder/f'page-{j+1:03}.png')
                        finally:
                            p.close()
                stats['renderer']=renderer_name
                stats['entries']=[dict(title=s,level=l,page=stats['pages'][str(n)])
                                  for n,s,l in report.entries if report.toc and l<=report.depth]
                stats['document_sha256']=hashlib.sha256(f.read_bytes()).hexdigest()
                raw_draft=getattr(report,'raw_d',report.d)
                stats['draft_sha256']=draft_digest(raw_draft)
                audit=check(f,raw_draft,stats,base_dir=report.base)
                stats['source_hashes'] = {k:v['sha256'] for k,v in audit['evidence']['verified_local'].items()}
                stats['binding_hashes'] = {k:v['sha256'] for k,v in audit['evidence'].get('verified_bindings',{}).items()}
                stats['layout_adjustments'] = getattr(report,'layout_adjustments',[])
                (folder/'audit.json').write_text(json.dumps(audit,ensure_ascii=False,indent=2),'utf-8')
                stats['body_units']=audit['body']['units']
                stats['errors']=audit['errors']
                stats['review']=audit['review']
                stats['document']='draft.docx' if stats['errors'] else 'report.docx'
                (folder/'layout.json').write_text(json.dumps(stats,ensure_ascii=False,indent=2),'utf-8')
                print(json.dumps({k:v for k,v in stats.items() if k not in ('entries','pages')},ensure_ascii=False))
                shutil.copyfile(f,folder/stats['document'])
                shutil.copyfile(pdfpath,folder/'check.pdf')
                return stats
    raise ValueError('多次回填后分页仍不稳定，请在 Word 中核对')

def preview(draft,folder,images=True):
    src=json.loads(draft.read_text('utf-8-sig'))
    for k in ('pages','body_pages'):src.pop(k,None)
    def writer(f,cache):
        report=Report({**src,**cache},draft.resolve().parent)
        report.build().save(f)
        return report
    return paginate(writer,folder,images)

if __name__=='__main__':
    ap=argparse.ArgumentParser()
    ap.add_argument('draft',type=Path);ap.add_argument('new_folder',type=Path)
    a=ap.parse_args();stats=preview(a.draft,a.new_folder)
    raise SystemExit(int(bool(stats['errors'])))
