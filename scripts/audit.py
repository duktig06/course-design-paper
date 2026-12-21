"""Read-only checks. A successful exit is not a visual or factual certification."""
import re, argparse, json, zipfile, hashlib
from pathlib import Path
from lxml import etree
from docx import Document
from docx.oxml.ns import qn
from report import MARGINS,NAMES
import teacher, native, evidence
from citation_tokens import plain_rich
from quality import body_metrics,check_tables
from docx.shared import Pt

def attr(e,key):
    return None if e is None else e.get(qn('w:'+key))
def navigation(doc,mode,settings,layout,errors,warnings,d=None):
    depth=settings.get('toc_depth',2 if mode in ('cloud','data') else 3)
    total=settings.get('show_total',mode in ('cloud','data'))
    ps=doc.paragraphs
    def compact(t):return re.sub(r'\s','',t)
    def instr(p):return ' '.join(p._p.xpath('.//w:instrText/text()'))
    sec_kinds,body_index=teacher.layout_sections(d,settings)
    abs_pnum=settings.get('abstract_page_num','roman' if settings.get('abstract_layout','inline')=='separate' else 'none')
    toc_pnum=settings.get('toc_page_num','none')
    header_spec=teacher.normalize_header(settings['header']) if settings.get('header') else None
    if len(doc.sections)<=body_index:
        errors.append('正文需要与前置页分节')
        return
    if len(doc.sections)!=(3 if mode=='image' else body_index+1):warnings.append('额外分节请核对正文是否连续及总页数范围')
    for j,s in enumerate(doc.sections):
        sec_kind=sec_kinds[j] if j<len(sec_kinds) else 'extra'
        pg=s._sectPr.find(qn('w:pgNumType'))
        if j==body_index:
            if s.footer.is_linked_to_previous or attr(pg,'start')!='1':
                errors.append('正文必须独立起节、断开页脚链接并从1编号')
            if attr(s._sectPr.find(qn('w:type')),'val') not in (None,'nextPage'):errors.append('正文未用下一页分节')
            if header_spec:
                hdr_txt=''.join(p.text for p in s.header.paragraphs).strip()
                if hdr_txt!=header_spec['text']:
                    errors.append('正文页眉文字与规范不符')
                if s.header.is_linked_to_previous and body_index>0:
                    errors.append('正文页眉未断开与前节链接')
        if s.footer.is_linked_to_previous:continue
        code=' '.join(instr(p) for p in s.footer.paragraphs)
        if j!=body_index:
            expect_roman=(sec_kind=='abstract' and abs_pnum in ('roman','lower_roman')) or (sec_kind=='toc' and toc_pnum in ('roman_restart','roman_continue','lower_roman_restart','lower_roman_continue'))
            if expect_roman:
                want_fmt=('lowerRoman' if ((sec_kind=='abstract' and abs_pnum=='lower_roman') or (sec_kind=='toc' and toc_pnum.startswith('lower_'))) else 'upperRoman')
                if attr(pg,'fmt')!=want_fmt:
                    errors.append(f'第{j+1}节({sec_kind})罗马数字页码大小写不符(应为 {want_fmt})')
                if sec_kind=='toc' and toc_pnum in ('roman_restart','lower_roman_restart') and attr(pg,'start')!='1':
                    errors.append('目录罗马数字页码应从 I/i 重新编号')
                if sec_kind=='abstract' and attr(pg,'start')!='1':
                    errors.append('摘要罗马数字页码应从 I/i 开始编号')
                if not re.search(r'\bPAGE\b',code):
                    errors.append(f'第{j+1}节({sec_kind})缺少 PAGE 域')
                continue
            if re.search(r'\b(?:PAGE|NUMPAGES|SECTIONPAGES)\b',code) or any(re.search(r'\d',p.text) for p in s.footer.paragraphs):
                errors.append('前置页或末尾评审表不应有正文页码')
            continue
        if not re.search(r'\bPAGE\b',code):errors.append('缺少 PAGE 域')
        if re.search(r'\bNUMPAGES\b',code):errors.append('整份文档总页数误作正文总页数')
        if total and not re.search(r'\bSECTIONPAGES\b',code):errors.append('缺少本节总页数 SECTIONPAGES')
        for p in s.footer.paragraphs:
            if not instr(p):continue
            if p.alignment!=1:errors.append('页码没有居中')
            if mode=='image' and any(r.text and (r.font.name!='宋体' or not r.font.size or r.font.size.pt!=9) for r in p.runs):
                errors.append('图像课页码须为宋体小五')
            if total and layout:
                digits=re.findall(r'\d+',p.text)
                if len(digits)!=2 or int(digits[-1])!=layout['body_pages']:errors.append('页脚缓存总数与渲染不符')
    if layout:
        if layout['body_last']-layout['body_first']+1!=layout['body_pages']:errors.append('正文页数计算有误')
        if mode=='image' and not 15<=(layout.get('main_pages') or 0)<=25:errors.append('图像课正文应为15～25页')
        if layout['body_last']+(1 if mode=='image' else 0)!=layout['physical_pages']:warnings.append('检查末尾未编号页')
        warnings.extend(layout.get('review',[]))
    else:warnings.append('未提供 layout.json，实际页码、跨页和篇幅尚未验证')
    if not settings.get('toc',True):
        if any(re.search(r'\bTOC\b',instr(p)) or compact(p.text)=='目录' for p in ps):
            errors.append('要求不设目录，发现目录')
        return
    title=[i for i,p in enumerate(ps) if compact(p.text)=='目录']
    indexes=[i for i,p in enumerate(ps) if re.fullmatch('toc[123]',compact(p.style.name).lower())]
    if len(title)!=1 or not indexes:
        errors.append('缺少独立目录标题或自动目录条目')
        return
    split=next((i for i,p in enumerate(ps) if i>title[0] and p._p.xpath('./w:pPr/w:sectPr')),None)
    if split is None or not title[0]<indexes[0]<=indexes[-1]<=split:errors.append('目录位置或正文分节错误')
    toc_is_separate='toc' in sec_kinds and sec_kinds.index('toc')>0
    if settings.get('cover',True) and not toc_is_separate and not ps[title[0]].paragraph_format.page_break_before:
        errors.append('目录须单独起页')
    titlep=ps[title[0]]
    if mode=='teacher' and 'toc_title' in settings:
        teacher.format_or_check(titlep,teacher.style(settings,'toc_title'),errors,'目录标题')
    elif titlep.alignment!=1:errors.append('目录标题未居中')
    if mode in ('data','image'):
        ds=mode=='data'
        if titlep.paragraph_format.line_spacing!=1:errors.append('目录标题行距不符')
        if any(v!=Pt(9 if ds else 6) for v in [titlep.paragraph_format.space_before,titlep.paragraph_format.space_after]):
            errors.append('目录标题段间距不符')
        for r in titlep.runs:
            if not r.text.strip():continue
            cn=attr(r._r.find(qn('w:rPr')+'/'+qn('w:rFonts')),'eastAsia') if r._r.rPr is not None else None
            if cn!=('宋体' if ds else '黑体') or r.font.size!=Pt(18 if ds else 16) or (ds and not r.bold):
                errors.append('目录标题字号或字体不符')
    if not re.search(r'TOC\s+\\o\s+"1-'+str(depth)+'"',instr(ps[indexes[0]])):errors.append('无原生目录域或层级不匹配')
    desired=[];seen_appendix=False
    for p in ps:
        name=p.style.name
        if name.startswith('Heading ') and name[-1] in '123':level=int(name[-1])
        elif compact(p.text) in ('摘要','内容摘要') and p._p.xpath('./w:pPr/w:outlineLvl'):level=1
        else:continue
        if level>depth:continue
        t=compact(p.text)
        if mode=='data' and (seen_appendix or t.startswith('附录') and t!='附录'):
            errors.append('数据结构目录只能显示附录总项')
        seen_appendix=seen_appendix or t=='附录'
        marks=p._p.xpath('./w:bookmarkStart/@w:name')
        desired.append((t,level,marks))
    if len(indexes)!=len(desired):errors.append('目录与正文标题数量不一致')
    if layout and len(layout['entries'])!=len(indexes):errors.append('渲染目录数量不符')
    last=0
    for k,(i,(heading,level,marks)) in enumerate(zip(indexes,desired)):
        p=ps[i];entry,sep,num=p.text.rpartition('\t')
        if not sep or not num.strip().isdigit():
            errors.append(f'目录第{k+1}项无页码缓存或右定位符')
            continue
        v=int(num)
        if compact(entry)!=heading or int(p.style.name[-1])!=level:errors.append(f'目录第{k+1}项与正文不符')
        if v<max(1,last):errors.append('目录页码倒退或为零')
        last=v
        if mode=='teacher' and ('toc_l'+str(level)) in settings:
            tst=teacher.style(settings,'toc_l'+str(level))
            want_line=Pt(tst['exact']) if 'exact' in tst else tst['multiple']
            tol=1/480 if 'exact' not in tst else 318
            actual_line=p.paragraph_format.line_spacing
            if actual_line is None or abs(actual_line-want_line)>tol:
                errors.append(f'目录第{k+1}项行距不符')
            for r in p._p.xpath('.//w:r[w:t]'):
                txt=''.join(r.xpath('.//w:t/text()')).strip()
                if not txt:continue
                if (attr(r.find('w:rPr/w:sz',r.nsmap),'val')!=str(int(round(tst['pt']*2)))
                    or attr(r.find('w:rPr/w:rFonts',r.nsmap),'eastAsia')!=tst['cn']
                    or bool(r.find('w:rPr/w:b',r.nsmap) is not None and attr(r.find('w:rPr/w:b',r.nsmap),'val') not in ('0','false'))!=tst['bold']):
                    errors.append(f'目录第{k+1}项字体字号或加粗不符')
        if mode=='data':
            if level==1 and any(v!=Pt(7) for v in [p.paragraph_format.space_before,p.paragraph_format.space_after]):errors.append('数据结构目录一级段前后应各半行')
            if level==2 and p.paragraph_format.line_spacing!=1.5:errors.append('数据结构目录二级行距')
        if mode in ('image','data'):
            for r in p._p.xpath('.//w:r[w:t]'):
                if attr(r.find('w:rPr/w:sz',r.nsmap),'val')!=('28' if level==1 or mode=='image' else '24') or attr(r.find('w:rPr/w:rFonts',r.nsmap),'eastAsia')!=('黑体' if level==1 else '宋体'):
                    errors.append('目录标题与页码字体字号不符')
        if mode=='image' and (p.paragraph_format.line_spacing is None or p.paragraph_format.line_spacing!=Pt(24)):errors.append('目录条目行距应固定24磅')
        tabs=p._p.xpath('./w:pPr/w:tabs/w:tab')+list(p.style.element.iter(qn('w:tab')))
        if not any(attr(t,'val')=='right' and attr(t,'leader')=='dot' for t in tabs):errors.append('目录缺右对齐点引导符')
        match=re.search(r'PAGEREF\s+(\w+)',instr(p))
        if not match or match[1] not in marks:errors.append(f'目录第{k+1}项引用书签无效')
        if layout and k<len(layout['entries']):
            e=layout['entries'][k]
            if (heading,level,v)!=(compact(e['title']),e['level'],e['page']):errors.append(f'目录第{k+1}项与实际分页不符')

def draft_digest(d):
    data={k:v for k,v in d.items() if k not in ('pages','body_pages')}
    raw=json.dumps(data,sort_keys=True,ensure_ascii=False,separators=(',',':')).encode('utf-8')
    return hashlib.sha256(raw).hexdigest()


def check(path,d=None,layout=None,profile=None,base_dir=None):
    errors=[];warnings=[]
    if base_dir is None:
        base_dir = Path(path).resolve().parent
    with zipfile.ZipFile(path) as z:
        if sum(i.file_size for i in z.infolist())>250_000_000:raise ValueError('Inspect oversized file manually')
        for name in z.namelist():
            if name.startswith(('word/embeddings/','word/activeX/')) or name.endswith('vbaProject.bin'):errors.append('检查嵌入对象或宏')
            if not name.endswith(('.rels','.xml')): continue
            root=etree.fromstring(z.read(name),etree.XMLParser(resolve_entities=False,no_network=True))
            if name.endswith('.rels'):
                for r in root:
                    if r.get('TargetMode')=='External':
                        if not r.get('Type','').endswith('/hyperlink') or not r.get('Target','').startswith(('https://','http://')): errors.append('检查外部资源引用')
                continue
            if root.xpath('//*[local-name()="comment" or local-name()="ins" or local-name()="del" or local-name()="moveFrom" or local-name()="moveTo" or contains(local-name(),"PrChange")]'): errors.append('有批注或修订，提交前处理')
            if re.search(r'(/Users/|[A-Za-z]:\\Users\\|/home/|file:/)',z.read(name).decode('utf-8','ignore'),re.I):warnings.append('核查本地路径 '+name)
    if layout is not None and not layout.get('document_sha256'):
        errors.append('缺少文档摘要值，请重新生成分页记录')
    if layout is not None and d:
        if not layout.get('draft_sha256'):
            warnings.append('旧分页记录未绑定草稿，请重新预览以核对版本')
        elif layout['draft_sha256']!=draft_digest(d):
            errors.append('草稿或规则已改变，需要重新生成分页和预览记录')
    if layout and layout.get('document_sha256') and hashlib.sha256(Path(path).read_bytes()).hexdigest()!=layout['document_sha256']:
        errors.append('Word 文档已改变，需要重新生成分页和预览记录')
    doc=Document(path)
    custom=bool(d and d.get('profile')=='teacher')
    rules=teacher.resolve(d) if d else {}
    opts=rules if custom else d or {}
    if doc.core_properties.identifier.startswith('course-design-paper:') and doc.core_properties.content_status=='Draft':
        if not d or d.get('stage')=='complete':
            errors.append('文档标记为草稿，须补证并重新生成，不能直接改配置定稿')
    if doc.core_properties.identifier=='course-design-paper:teacher' and not custom:
        errors.append('本稿按当次教师要求生成，须提供原 --draft 才可按该标准核验')
        profile=None
    if doc.core_properties.author or doc.core_properties.last_modified_by:warnings.append('作者或最后编辑者元数据非空')
    for i,s in enumerate(doc.sections,1):
        if any(v is None or abs(v.cm-x)>.03 for v,x in [(s.page_width,21),(s.page_height,29.7)]):errors.append(f'第{i}节不是纵向 A4')
        if d:
            expected=opts.get('margins',MARGINS.get(d['profile'],[3,2.5,3,2]))
            if any(v is None or abs(v.cm-x)>.03 for v,x in zip([s.top_margin,s.bottom_margin,s.left_margin,s.right_margin],expected)):errors.append(f'第{i}节页边距')
    alltext=''.join(e.text or '' for e in doc._element.iter(qn('w:t')))
    if re.search(r'【写作提示】|【示例说明】|【待替换|【待插入本届学校原表|［在此填写题目］|［说明研究问题|关键词一；关键词二|XXX{2,}|待填写|待替换|待补充|待核实|\{ref\}|\[TODO',alltext):errors.append('发现示例或待补内容')
    fonts=sorted({attr(x,'eastAsia') for x in doc._element.iter(qn('w:rFonts')) if attr(x,'eastAsia')})
    heads=[p.text for p in doc.paragraphs if p.style.name.startswith('Heading')]
    for p in doc.paragraphs:
        if p.style.name.startswith('Heading') and re.search('[。；：，、？！.,:;]$',p.text.strip()):warnings.append('标题末尾标点 '+p.text)
    if not d and not profile and 'ReportBody' in doc.styles and doc.core_properties.identifier.startswith('course-design-paper:'):
        ident=doc.core_properties.identifier.split(':',1)[1]
        if ident in NAMES and ident!='teacher':profile=ident
    if not d and not profile and 'ReportBody' in doc.styles and doc.core_properties.identifier!='course-design-paper:teacher':
        cover=''.join(p.text for p in doc.paragraphs[:3])
        if doc.tables:cover+=''.join(c.text for c in doc.tables[0].rows[0].cells)
        profile=next((k for k,v in NAMES.items() if v and v in cover),'generic')
    body=None
    body_tables=None
    record=proof=None
    if d or profile:
        mode=d['profile'] if d else profile
        navigation(doc,mode,opts,layout,errors,warnings,d=d)
        if layout:errors.extend(layout.get('table_errors',[]))
        if d or 'ReportBody' in doc.styles:
            body=body_metrics(doc,mode,d or {},errors,warnings,rules)
            _,idx=teacher.layout_sections(d,opts)
            table_aligns=[b.get('align') for b in (d['blocks']+d.get('appendix',[])) if isinstance(b,dict) and 'table' in b] if d else None
            app_num=opts.get('appendix_numbering','continuous')
            body_tables=check_tables(doc,mode,errors,idx,rules.get('table_style','three'),table_aligns,rules=rules,appendix_numbering=app_num)
    if d:
        mode=d['profile'];ps=doc.paragraphs
        app_num=opts.get('appendix_numbering','continuous')
        first=next((b for b in d['blocks'] if not (isinstance(b,dict) and b.get('page'))),None)
        if not isinstance(first,dict) or 'h' not in first or int(first.get('level',1))!=1:
            errors.append('主章须从一级标题开始，前置内容请单独处理')
        native.validate(doc,d,errors)
        proof=evidence.validate(d,doc,errors,warnings,base_dir=base_dir)
        if layout and 'source_hashes' in layout:
            current = {k:v['sha256'] for k,v in proof['verified_local'].items()}
            if layout['source_hashes'] != current:
                errors.append('引用原件与预览时版本不一致，请重新核读并渲染')
        if d.get('document_type') and rules.get('cover',True) and not any(
                p.text in {d['document_type'], '《'+d.get('meta',{}).get('course','')+'》'+d['document_type']} for p in ps[:4]):
            errors.append('封面文种与草稿不符')
        if d.get('stage') in ('plan','draft'):errors.append('规划或初稿阶段，须补证并审阅后再定稿')
        n=0
        for i,p in enumerate(ps):
            pf=p.paragraph_format
            if custom:
                role={'ReportBody':'body','Heading 1':'h1','Heading 2':'h2','Heading 3':'h3'}.get(p.style.name)
                if role:
                    if role=='body':n+=1
                    st=teacher.style(rules,role)
                    teacher.format_or_check(p,st,errors,f'段{i+1}')
                continue
            if p.style.name in ('Heading 1','Heading 2','Heading 3'):
                level=int(p.style.name[-1])
                size=12 if mode=='cloud' or level>1 and mode!='program' else 14
                cn='黑体' if mode=='data' else '宋体'
                if p.alignment!=0 or pf.line_spacing!=(1 if mode=='program' else 1.5):
                    errors.append(f'段{i+1}标题对齐或行距')
                if mode=='data':
                    gap=p._p.xpath('./w:pPr/w:spacing')
                    if not gap or any(attr(gap[0],k+'Lines')!='50' for k in ('before','after')):
                        errors.append(f'段{i+1}数据结构标题段前后各半行')
                elif mode in ('image','program'):
                    before,after=(6,6) if mode=='program' else [(12,6),(6,0),(3,0)][level-1]
                    if (pf.space_before,pf.space_after)!=(Pt(before),Pt(after)):errors.append(f'段{i+1}标题间距')
                for r in p.runs:
                    if r.text and (r.font.size!=Pt(size) or not r.bold or attr(r._r.find(qn('w:rPr')+'/'+qn('w:rFonts')),'eastAsia')!=cn):
                        errors.append(f'段{i+1}标题字体、字号或加粗')
            if p.style.name!='ReportBody':continue
            if p.alignment!=3 or pf.space_before!=Pt(0) or pf.space_after!=Pt(0):errors.append(f'段{i+1}正文应两端对齐且段前后为0')
            n+=1
            sp=p._p.find(qn('w:pPr')+'/'+qn('w:spacing'))
            if attr(sp,'line')!=('480' if mode=='program' else '360') or attr(sp,'lineRule')!=('exact' if mode=='program' else 'auto'):errors.append(f'段{i+1}行距')
            if attr(p._p.find(qn('w:pPr')+'/'+qn('w:ind')),'firstLine')!='480':errors.append(f'段{i+1}首行缩进')
            for r in p.runs:
                if not r.text.strip():continue
                if r.font.name!='Times New Roman' or attr(r._r.find(qn('w:rPr')+'/'+qn('w:rFonts')),'eastAsia')!='宋体' or not r.font.size or r.font.size.pt!=12 or r.bold:errors.append(f'段{i+1}正文字体字号或加粗')
        if not n:errors.append('未识别到正文样式')
        items=d['blocks']+d.get('appendix',[])
        if body_tables!=sum(isinstance(e,dict) and 'table' in e for e in items):errors.append('正文表格与编号表题数量不一致')
        exhibit_groups=[(d['blocks']+d.get('appendix',[]),False)] if app_num=='continuous' else [(d['blocks'],False),(d.get('appendix',[]),True)]
        for group_items,is_app in exhibit_groups:
            for ex_kind,base_label in [('figure','图'),('table','表')]:
                prefix=(('图A-' if ex_kind=='figure' else '表A-') if app_num=='alpha' else ('附图' if ex_kind=='figure' else '附表')) if is_app else base_label
                for j,e in enumerate([b for b in group_items if isinstance(b,dict) and ex_kind in b],1):
                    ref=prefix+str(j);cap=plain_rich(ref+'　'+e[ex_kind],ref=ref,short=False,appendix_numbering=app_num)
                    hits=[i for i,p in enumerate(ps) if p.text==cap]
                    if len(hits)!=1:errors.append('题注缺失或重复 '+ref);continue
                    k=hits[0];pos=k-(2 if ex_kind=='figure' else 1)
                    if pos<0 or not re.search(re.escape(ref)+r'(?!\d)',ps[pos].text):errors.append('缺少前文引用 '+ref)
                    cp=ps[k];pf=cp.paragraph_format
                    if custom:
                        st=teacher.style(rules,'caption')
                        teacher.format_or_check(cp,st,errors,ref)
                    elif cp.alignment!=1 or pf.line_spacing!=1 or pf.space_before!=Pt(3) or pf.space_after!=Pt(3):
                        errors.append('题注应居中单倍行距且段前后各3磅 '+ref)
                    for run in cp.runs:
                        if not custom and run.text and (run.font.size!=Pt(10.5) or attr(run._r.find(qn('w:rPr')+'/'+qn('w:rFonts')),'eastAsia')!='宋体'):
                            errors.append('题注应宋体五号 '+ref)
                    analysis=k+1+int(bool(e.get('note')))
                    expected=plain_rich(e['analysis'],ref=ref,short=False,appendix_numbering=app_num)
                    if analysis>=len(ps) or ps[analysis].text!=expected:errors.append('核对图表后分析 '+ref)
                    if e.get('note'):
                        expected_note=plain_rich('注：'+e['note'],ref=ref,short=False,appendix_numbering=app_num)
                        if k+1>=len(ps) or ps[k+1].text!=expected_note:errors.append('图表注释缺失 '+ref)
                        elif custom and 'table_note' in rules:
                            teacher.format_or_check(ps[k+1],teacher.style(rules,'table_note'),errors,ref+'注释')
                    if ex_kind=='figure' and not ps[k-1]._p.xpath('.//w:drawing'):errors.append('图片未在题注前 '+ref)
                    if ex_kind=='table':
                        t=ps[k]._p.getnext()
                        if t is None or t.tag!=qn('w:tbl'):errors.append('表题与表体分离 '+ref)
        eq_groups=[(items,False)] if app_num=='continuous' else [(d['blocks'],False),(d.get('appendix',[]),True)]
        for eq_items,is_app in eq_groups:
            for j,b in enumerate([e for e in eq_items if isinstance(e,dict) and ('equation' in e or 'math' in e or 'latex' in e)],1):
                tag_str=(f'式(A-{j})' if app_num=='alpha' else f'附式({j})') if is_app else f'式({j})'
                if not any(tag_str in p.text for p in ps if p.style.name=='ReportBody'):
                    warnings.append(f'公式{j}缺正文引用，请核对{tag_str}及变量说明')
        main=[b for b in d['blocks'] if isinstance(b,dict)]
        figures=[b['figure'] for b in main if 'figure' in b]
        if mode not in ('generic','teacher') and not figures:errors.append('缺少正文设计图，请按课程要求核查')
        if mode in ('program','image') and len(figures)<3:warnings.append('分别核对架构图、关键流程与真实界面图')
        if mode=='cloud':
            if not any(b.get('code','').strip() for b in main):errors.append('缺少主要源程序及注释')
            if not any('调用' in title for title in figures):warnings.append('核对函数调用关系图')
        if mode=='data' and not d.get('appendix'):warnings.append('核对附录及源码提交要求')
        refs=d.get('references',[])
        if len(set(re.sub(r'\s+','',x).lower() for x in refs))!=len(refs):errors.append('重复参考文献')
        from cite import check_gbt7714
        for idx_r,r_text in enumerate(refs,1):
            fi,fw=check_gbt7714(r_text)
            for msg in fi+fw:warnings.append(f'文献[{idx_r}] {msg}')
        if custom:
            _,body_sec_idx=teacher.layout_sections(d,opts)
            sect_breaks=[i for i,p in enumerate(ps) if p._p.xpath('./w:pPr/w:sectPr')]
            split=sect_breaks[body_sec_idx-1] if body_sec_idx>0 and body_sec_idx-1<len(sect_breaks) else -1
            if split+1>=len(ps):
                errors.append('缺少标题或正文')
                split=-1
            if rules.get('body_title',True) and split+1<len(ps):
                title=ps[split+1]
                if title.text!=d['title'].strip():errors.append('正文题名不符')
                teacher.format_or_check(title,teacher.style(rules,'title'),errors,'题名')
            all_p_texts=[p.text for p in ps]
            abs_text_joined=''.join(d.get('abstract','')) if isinstance(d.get('abstract',''),list) else str(d.get('abstract',''))
            abs_en_joined=' '.join(d.get('abstract_en','')) if isinstance(d.get('abstract_en',''),list) else str(d.get('abstract_en',''))
            foreign_cnt=sum(1 for x in refs if re.search(r'[A-Za-z]{4,}',x.split('[')[0]) and not re.search(r'[\u4e00-\u9fff]',x.split('[')[0]))
            first_break=sect_breaks[0] if sect_breaks else -1
            measured=dict(words=body['units'],chapters=[c['title'] for c in body['chapters']],
                          abstract=any(re.sub(r'\s','',p.text) in ('摘要','内容摘要') for p in ps),
                          abstract_words=len(re.sub(r'\s','',abs_text_joined)),
                          abstract_en_words=len(abs_en_joined.split()),
                          keywords=len(d.get('keywords',[])),appendix=bool(d.get('appendix')),
                          figures=sum('figure' in b for b in main),tables=sum('table' in b for b in main),
                          references=len(refs),foreign_references=foreign_cnt,
                          title_chars=len(re.sub(r'\s','',d['title'])),
                          footnotes=len(doc._element.xpath('.//w:footnoteReference')),
                          cover=bool(first_break>=0 and
                            any(t.tag==qn('w:tbl') for t in ps[first_break]._p.itersiblings(preceding=True))),
                          toc=any(re.sub(r'\s','',p.text)=='目录' for p in ps),
                          body_pages=(layout or {}).get('body_pages'),physical_pages=(layout or {}).get('physical_pages'))
            if len(doc.inline_shapes)!=sum(isinstance(b,dict) and 'figure' in b for b in items):errors.append('实际插图数与草稿不符')
            kw_layout=rules.get('keywords_layout','inline')
            if d.get('keywords'):
                expected_kw=('；'.join(d['keywords']) if kw_layout=='block' else '关键词：'+'；'.join(d['keywords']))
                if expected_kw not in all_p_texts:
                    errors.append('关键词缺失或与草稿不符')
            if d.get('abstract'):
                abs_segs=[s.strip() for s in (d['abstract'] if isinstance(d['abstract'],list) else re.split(r'\n\s*\n',d['abstract'])) if s.strip()]
                if any(s not in all_p_texts for s in abs_segs):errors.append('摘要与草稿不符')
            author_year=d.get('citation_style')=='author-year'
            if any((r if author_year else f'[{i}] '+r) not in all_p_texts for i,r in enumerate(refs,1)):errors.append('文献表与草稿不符')
            record=teacher.verify(d,rules,doc,errors,warnings,measured)
        if mode in ('program','data') and len(refs)<5:errors.append('参考文献少于5篇')
        if mode=='image' and not refs:errors.append('缺少真实引用及参考文献')
        if mode=='image':
            if not 300<=len(re.sub(r'\s','',d.get('abstract','')))<=500:errors.append('核对摘要300～500字')
            if not 3<=len(d.get('keywords',[]))<=5:errors.append('关键词数量应为3～5个')
            for v in ['附录A','附录B']:
                if v not in ''.join(heads).replace(' ','').replace('　',''):errors.append('缺少'+v)
        if rules.get('cover',True) and not d.get('meta',{}).get('name'):warnings.append('个人资料留白')
        if mode=='cloud':
            required=['课程设计目的','概要设计','详细设计','调试分析','测试结果','程序使用说明','总结与体会','程序代码及说明']
            for t in required:
                if not any(t in h for h in heads):warnings.append('核对云计算章节 '+t)
        if mode=='image':
            if not d.get('abstract_en') or not d.get('keywords_en'):warnings.append('核对英文摘要与关键词')
            if d.get('meta',{}).get('category') not in ('A','B','C'):warnings.append('缺少图像课选题类别，请按题号核对专项任务')
            if re.search(r'\[\d|[图表式]\s*\d',d.get('abstract','')):warnings.append('摘要中核查图表、公式或引用')
            if len(d.get('keywords_en',[]))!=len(d.get('keywords',[])):warnings.append('中英文关键词数量不一致')
        if mode=='program':warnings.append('按本次要求另核对作品验收表')
    return dict(evidence=proof,teacher=record,body=body,body_tables=body_tables,sections=len(doc.sections),headings=heads,tables=len(doc.tables),inline_objects=len(doc.inline_shapes),fonts=fonts,
                errors=sorted(set(errors)),review=sorted(set(warnings)))
if __name__=='__main__':
    ap=argparse.ArgumentParser();ap.add_argument('docx',type=Path);ap.add_argument('--draft',type=Path)
    ap.add_argument('--profile',choices=['cloud','data','program','image','generic'])
    ap.add_argument('--layout',type=Path)
    ap.add_argument('--summary',action='store_true',help='Only counts, chapter metrics and all issues')
    a=ap.parse_args()
    read=lambda p:json.loads(p.read_text('utf-8-sig')) if p else None
    r=check(a.docx,read(a.draft),read(a.layout),a.profile,base_dir=a.draft.resolve().parent if a.draft else None)
    if a.summary:
        r={k:r[k] for k in ('body','evidence','sections','tables','inline_objects','errors','review')}
    print(json.dumps(r,ensure_ascii=False,indent=None if a.summary else 2))
    raise SystemExit(int(bool(r['errors'])))
