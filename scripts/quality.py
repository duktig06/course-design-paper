"""Writing targets are editorial defaults. Count only unique narrative in the main chapters."""
import argparse
import json
import re
from docx.oxml.ns import qn
from docx.shared import Pt

# Labels separated by | are alternative headings in the teacher's examples.
PLANS = {
    'cloud': [('课程设计目的',650), ('概要设计',1450), ('详细设计',2850), ('调试分析',1200),
              ('测试结果',2350), ('程序使用说明',950), ('总结与体会',800), ('程序代码及说明',750)],
    'data': [('课程设计概述',1300), ('数据结构及算法分析|数据结构与算法分析|系统分析',2300),
             ('详细设计与实现',3300), ('测试与结果分析|测试与运行|测试及结果分析',3000), ('分析与总结',1100)],
    'program': [('设计任务与要求',900), ('系统分析',1600), ('概要设计',1800), ('详细设计',2700),
                ('系统实现与测试',3000), ('课程设计总结',1000)],
    'image': [('绪论',1250), ('系统需求与总体设计',1300), ('核心算法设计与实现',2250),
              ('软件系统设计与实现',1500), ('实验结果与分析',2450), ('总结与展望',750)],
    'generic': [('背景与目标',800), ('需求',1400), ('总体设计',1800), ('详细设计',2900),
                ('验证与讨论',3100), ('总结',1000)]
}

def plan(mode, draft):
    target = [8500,10500] if mode=='image' else [10000,13000]
    custom = 'body_target' in draft
    if custom:
        target = draft['body_target']
        if not (isinstance(target,list) and len(target)==2 and all(type(n)==int for n in target)
                and 0 < target[0] <= target[1] and str(draft.get('target_reason') or '').strip()):
            raise ValueError('覆盖篇幅需给出 body_target 正整数范围及 target_reason 依据')
    chapters = PLANS[mode]
    total = sum(v for _,v in chapters)
    scale = sum(target)/2/total if custom else 1
    return dict(target=target,source=draft.get('target_reason') if custom else '写作建议',
                chapters=[dict(title=k.split('|')[0],budget=round(v*scale)) for k,v in chapters])

def units(text):
    text = re.sub(r'https?://[^\s，。；）]+|\[\d+(?:\s*[-–—,，]\s*\d+)*\]', '',text)
    return re.findall(r'[\u3400-\u9fff]|[A-Za-z0-9]+(?:[._-][A-Za-z0-9]+)*', text)

def compact(text):
    return re.sub(r'\s+', '', text)

def main_paragraphs(doc,draft):
    """Share the same main-text boundary for metrics and evidence anchors."""
    blocks=draft.get('blocks')
    if blocks is not None:
        # Each exhibit contributes one lead and one analysis. Never borrow appendix prose.
        start=next((i for i,b in enumerate(blocks) if isinstance(b,dict) and 'h' in b and int(b.get('level',1))==1),len(blocks))
        remaining=sum(1 if isinstance(b,str) else 2 if 'figure' in b or 'table' in b else len(b['list']) if 'list' in b else 0 for b in blocks[start:])
        heads=sum(isinstance(b,dict) and 'h' in b and int(b.get('level',1))==1 for b in blocks)
    ref=compact(draft.get('reference_title','参考文献'))
    started=False
    for i,p in enumerate(doc.paragraphs,1):
        name=p.style.name
        if name=='Heading 1':
            title=compact(p.text)
            if title in ('摘要','Abstract'):continue
            if title==ref or re.fullmatch(r'(?:第?[0-9一二三四五六七八九十]+[章.、．]?)?(参考文献|附录.*|致谢)',title):break
            if blocks is not None:
                if not heads:break
                heads-=1
            started=True
            yield i,p
        elif started and name=='ReportBody':
            if blocks is not None:
                if not remaining:continue
                remaining-=1
            yield i,p


def body_metrics(doc,mode,draft,errors,review,rules=None):
    goals = (dict(target=rules.get('words'),source='本次要求' if 'words' in rules else '未限定')
             if mode=='teacher' else plan(mode,draft))
    chapters,seen = [],set()
    repeats = 0
    sentences = set()
    if mode=='generic' and 'body_target' not in draft:
        goals=dict(target=None,source='未限定')
    for i,p in main_paragraphs(doc,draft):
        if p.style.name=='Heading 1':
            chapters.append(dict(title=p.text,units=0,paragraphs=0))
            continue
        tokens=units(p.text)
        if not tokens:continue
        key=tuple(tokens)
        if key in seen:
            repeats+=len(tokens)
            if len(tokens)>=40:review.append(f'第{i}段与前文重复，核查后重写或删除')
            continue
        seen.add(key)
        n=len(tokens)
        for sentence in re.split(r'[。！？!?\n]',p.text):
            words=tuple(units(sentence))
            if len(words)<35:continue
            if words in sentences:
                repeats+=len(words)
                n-=len(words)
            sentences.add(words)
        chapters[-1]['units']+=max(n,0)
        chapters[-1]['paragraphs']+=int(n>0)
    total=sum(c['units'] for c in chapters)
    if repeats>=100:review.append(f'重复段落或长句共{repeats}字，已排除，核对是否存在填充')
    lo,hi=goals['target'] or (None,None)
    custom='body_target' in draft
    # Wording may differ in locally amended templates. Flag ambiguous mappings for review.
    if mode not in ('generic','teacher'):
        if len(chapters)!=len(PLANS[mode]):errors.append(f'内置模板应有{len(PLANS[mode])}个正文主章，实有{len(chapters)}个')
        for i,((names,_),goal) in enumerate(zip(PLANS[mode],goals['chapters'])):
            if i>=len(chapters):break
            c=chapters[i]
            if not any(s in compact(c['title']) for s in names.split('|')):
                review.append(f"核对第{i+1}章标题、顺序及内容，应覆盖{goal['title']}")
            c['budget']=goal['budget']
            if c['units']<0.6*c['budget']:
                review.append(f"{c['title']}仅{c['units']}字，建议约{c['budget']}字，按评分项核对分析深度")
    for c in chapters:
        if not c['units']:errors.append('主章缺少叙述正文 '+c['title'])
    if not chapters:errors.append('无法识别主章，请核对一级标题和正文样式')
    if mode!='teacher' and lo is not None and total<lo:
        dest=errors if custom else review
        dest.append(f'正文{total}字，距目标下限还差{lo-total}字，核对篇幅依据与内容深度')
    if mode!='teacher' and hi is not None and total>hi:
        (errors if custom else review).append(f'正文{total}字，超过目标上限{hi}字，核对篇幅和冗余')
    return dict(units=total,excluded_repeats=repeats,target=goals['target'],source=goals['source'],chapters=chapters)

def val(node,key='val'):
    return node.get(qn('w:'+key)) if node is not None else None

def check_tables(doc,mode,errors,body_index=1,table_style='three',table_aligns=None,rules=None,appendix_numbering='continuous'):
    """Inspect the generated body section, excluding the front and back forms."""
    import teacher as _teacher
    count=0
    main_count=0
    app_count=0
    align_code={'left':0,'center':1,'right':2,'justify':3}
    th_st=_teacher.style(rules or {},'table_header') if mode=='teacher' else None
    tc_st=_teacher.style(rules or {},'table_cell') if mode=='teacher' else None
    # Use the actual section boundaries as well as captions so a deleted caption cannot hide a table.
    section=0
    sections={}
    for el in doc._element.body:
        if el.tag==qn('w:p') and el.xpath('./w:pPr/w:sectPr'):section+=1
        if el.tag==qn('w:tbl'):sections[el]=section
    for table in doc.tables:
        t=table._tbl
        prev=t.getprevious()
        if sections.get(t)!=body_index:continue
        caption=''.join(prev.xpath('.//w:t/text()')) if prev is not None and prev.tag==qn('w:p') else ''
        count+=1
        app_hit=None
        if appendix_numbering=='prefix':
            app_hit=re.match(r'^附表\s*(\d+)\s+',caption)
        elif appendix_numbering=='alpha':
            app_hit=re.match(r'^表A-(\d+)\s+',caption)
        if app_hit:
            app_count+=1
            label=('表A-' if appendix_numbering=='alpha' else '附表')+str(app_count)
            if int(app_hit[1])!=app_count:errors.append(label+' 表题缺失或编号不连续')
        else:
            hit=re.match(r'^表\s*(\d+)\s+',caption)
            main_count+=1
            label='表'+str(main_count)
            if not hit or int(hit[1])!=main_count:errors.append(label+' 表题缺失或编号不连续')
        def bad(msg):
            errors.append(label+' '+msg)
        def edges(nodes,allowed,required=()):
            found=set()
            for b in nodes:
                side=b.tag.split('}')[-1]
                kind=val(b)
                if kind in ('none','nil'):
                    continue
                if side not in allowed or kind!='single' or val(b,'sz')!=str(allowed[side]) or val(b,'color') not in (None,'000000','auto'):
                    bad(f'不符合本次表格边框要求 {side}={kind}，核对线型、位置、颜色和粗细')
                if side in found:bad('边框重复 '+side)
                found.add(side)
            for s in required:
                if s not in found:bad('缺少实线 '+s)
        if table_style=='three':
            edges(t.xpath('./w:tblPr/w:tblBorders/*'),{'top':12,'bottom':12},('top','bottom'))
        else:
            allowed={k:4 for k in ('top','left','bottom','right','insideH','insideV')} if table_style=='grid' else {}
            edges(t.xpath('./w:tblPr/w:tblBorders/*'),allowed,allowed)
        if t.xpath('./w:tblPr/w:tblStyle | .//w:tblPrEx/w:tblBorders | .//w:pBdr'):
            bad('存在可能覆盖指定线型的表格样式、行或段落边框')
        if len(table.rows)<2:bad('缺少数据行')
        if not t.xpath('./w:tr[1]/w:trPr/w:tblHeader'):bad('表头未设为重复标题行')
        expected_aligns=(table_aligns[count-1] if table_aligns and count-1<len(table_aligns) else None)
        for i,row in enumerate(table.rows):
            row_st=(th_st if i==0 else tc_st) if mode=='teacher' else None
            for col_idx,c in enumerate(row.cells):
                allowed={}
                if i==0:allowed.update(top=12,bottom=6)
                if i==1:allowed['top']=6
                if i==len(table.rows)-1:allowed['bottom']=12
                cells=c._tc.xpath('./w:tcPr/w:tcBorders/*')
                if table_style!='three':
                    allowed={k:4 for k in ('top','left','bottom','right')} if table_style=='grid' else {}
                    edges(cells,allowed,allowed)
                else:edges(cells,allowed,('bottom',) if i==0 else ())
                if any(e.tag.split('}')[-1] in allowed and val(e) in ('nil','none') for e in cells):
                    bad('单元格显式关闭了必需横线')
                if c.vertical_alignment!=0:bad('单元格须顶端对齐')
                default_align=align_code[row_st['align']] if row_st else 0
                want_align=align_code[expected_aligns[col_idx]] if expected_aligns and col_idx<len(expected_aligns) else default_align
                for p in c.paragraphs:
                    if p.alignment!=want_align:bad('表中文字对齐方式不符')
                    for r in p.runs:
                        if not r.text.strip():continue
                        if row_st:
                            want_cn,want_pt,want_bold=row_st['cn'],row_st['pt'],row_st['bold']
                            if r.font.size!=Pt(want_pt) or val(r._r.find(qn('w:rPr')+'/'+qn('w:rFonts')),'eastAsia')!=want_cn or bool(r.bold)!=want_bold:
                                bad('表头或表文的字体字号错误')
                        else:
                            cn='黑体' if i==0 and mode!='image' else '宋体'
                            if r.font.size!=Pt(10.5) or val(r._r.find(qn('w:rPr')+'/'+qn('w:rFonts')),'eastAsia')!=cn:
                                bad('表头或表文的字体字号错误')
    return count

if __name__=='__main__':
    parser=argparse.ArgumentParser()
    parser.add_argument('--plan',choices=PLANS,required=True)
    print(json.dumps(plan(parser.parse_args().plan,{}),ensure_ascii=False,indent=2))
