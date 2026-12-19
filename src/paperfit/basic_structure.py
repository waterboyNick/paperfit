"""An optional thesis pass over a conservatively reformatted CN_REPORT copy."""
from copy import deepcopy
import re
import subprocess
from zipfile import ZipFile, ZIP_DEFLATED

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH as A, WD_TAB_ALIGNMENT as T
from docx.shared import Pt

from . import align, draft, rich_fit, style_extraction as sx, table_flow, thesis, word_desktop
from .word_engine import el, field

q = sx.q


def outline(p):
    node = align.prop(p, 'outlineLvl')
    return int(node.get(q('val'))) if node is not None and node.get(q('val')) in ('0','1','2') else None


def plan(doc, requested, added_footer):
    """Front matter + section hierarchy provide evidence. Don't infer a thesis from a title."""
    if requested == 'preserve':
        return None, 'preserve'
    ps = doc.paragraphs
    labels = [align.key(p.text).rstrip('：:') for p in ps]
    zh = [i for i,t in enumerate(labels) if t in ('摘要','中文摘要','内容摘要')]
    refs = [i for i,t in enumerate(labels) if t in ('参考文献','references')]
    if len(zh)!=1 or len(refs)!=1 or not 0 < zh[0] < refs[0]:
        return None, 'markers'
    front, end = zh[0], refs[0]
    decl = [i for i in range(1,front) if draft.declaration_title(labels[i])]
    en = [i for i in range(front+1,end) if labels[i] in ('abstract','英文摘要')]
    if len(en)>1:
        return None, 'ambiguous_abstract'
    body = [i for i in range((en or zh)[0]+1,end) if outline(ps[i])==0 and labels[i]]
    if not body or (requested=='auto' and (len(body)<2 or not
            (decl or any(re.match(r'^(?:学号|指导教师|指导老师|导师|院系|专业)[:：]',t)
                         or '毕业论文' in t or '学位论文' in t for t in labels[:front])))):
        return None, 'insufficient_evidence'
    if not added_footer or len(doc.sections)!=1 or align.rows(doc) or '目录' in labels or doc._element.xpath(
            './/wp:anchor|.//w:pict|.//w:headerReference|.//w:cols[@w:num>1 or w:col]|.//w:ins|.//w:del|'
            './/w:altChunk|.//w:sdt|.//w:object|.//w:br[@w:type="page"]|.//w:sectPrChange|'
            './/w:instrText[contains(.,"TOC")]|.//w:fldSimple|.//w:txbxContent'):
        return None,'existing_layout'
    if any(s.name.startswith('PF ') for s in doc.styles) or any(
            ps[i]._p.getprevious() is None or ps[i]._p.getprevious().tag!=q('p')
            for i in (front,body[0])):
        return None,'existing_layout'
    entries=[]
    for i in range(body[0],len(ps)):
        level = outline(ps[i])
        if i>=end and (i==end or labels[i] in ('致谢','谢辞','acknowledgements','acknowledgments')
                       or re.fullmatch(r'附录(?:\s*[A-Z0-9一二三四五六七八九十]+(?:\s+[^。！？]+)?)?',ps[i].text.strip())):
            level=0
        if level is not None and labels[i]:
            if align.prop(ps[i],'numPr') is not None or ps[i]._p.xpath('.//w:fldChar|.//w:br'):
                return None,'complex_heading'
            entries.append((i,level))
    if len(set(labels[i] for i,_ in entries))!=len(entries):
        return None,'duplicate_heading'
    return dict(front=front, declarations=decl, english=en, body=body[0],
                references=end, entries=entries), 'thesis'


def section_end(p, original):
    node = deepcopy(original)
    for name in ('footerReference','headerReference','pgNumType','type'):
        for old in node.findall(q(name)):
            node.remove(old)
    node.insert_element_before(el('type',val='nextPage'),'w:pgSz','w:pgMar')
    p._p.get_or_add_pPr().append(node)


def build(doc, spec):
    ps = doc.paragraphs
    front, body = spec['front'], spec['body']
    # Clear pre-body outline levels so updating the native TOC cannot add declarations.
    for p in ps[:body]:
        if outline(p) is not None:
            sx.set_ordered(p._p.get_or_add_pPr(),el('outlineLvl',val=9))
            p.alignment=A.CENTER
    for i in spec['declarations']+spec['english']:
        ps[i].paragraph_format.page_break_before=True
    ps[front].paragraph_format.page_break_before=False
    ps[body].paragraph_format.page_break_before=False
    first = min(spec['declarations']+[front])
    for i,p in enumerate(ps[:first]):
        p.alignment=A.CENTER
        fmt=p.paragraph_format
        fmt.first_line_indent=Pt(0)
        fmt.space_before=Pt(100 if not i else 12)
        if i and len(p.text)<=64:
            for run in p.runs:
                run.font.size=Pt(14)
                run.font.name='Times New Roman'
                run._r.get_or_add_rPr().get_or_add_rFonts().set(q('eastAsia'),'宋体')
        fmt.space_after=Pt(40 if not i else 3)
        if i==0 and p.style.style_id=='Title':
            sx.set_ordered(p._p.get_or_add_pPr(),el('pBdr'))
    entries=[]
    for i,level in spec['entries']:
        p=ps[i]
        sx.set_ordered(p._p.get_or_add_pPr(),el('outlineLvl',val=level))
        if i>=spec['references'] and level==0:
            p.paragraph_format.page_break_before=True
            p.alignment=A.CENTER
        entries.append((level+1,p.text))
    thesis.make_styles(doc)
    style=doc.styles.add_style('PF Plan toc_heading',WD_STYLE_TYPE.PARAGRAPH)
    style.base_style=doc.styles['PF Front Heading']
    toc=ps[body].insert_paragraph_before('目录',style=style)
    toc.paragraph_format.page_break_before=True
    for depth in (1,2,3):
        s=doc.styles[f'TOC {depth}']
        s.font.bold=depth==1
        s.paragraph_format.line_spacing=Pt(22)
        s.paragraph_format.space_after=Pt(1)
    thesis.add_toc(doc,entries)
    rows=align.rows(doc)
    thesis.check(len(rows)==len(entries),'Unexpected TOC styles')
    for row in rows:
        ps[body]._p.addprevious(row._p)
    original=doc.sections[-1]._sectPr
    section_end(ps[front-1],original)
    # Word may replace every TOC result paragraph on refresh. Keep the
    # section boundary outside that field so it survives a full rebuild.
    boundary=ps[body].insert_paragraph_before()
    fmt=boundary.paragraph_format
    fmt.space_before=fmt.space_after=Pt(0)
    fmt.line_spacing=Pt(1)
    fmt.keep_with_next=fmt.page_break_before=False
    section_end(boundary,original)
    for i,fmt in ((1,'upperRoman'),(2,'decimal')):
        sec=doc.sections[i]
        sec._sectPr.insert_element_before(el('pgNumType',fmt=fmt,start=1),'w:cols','w:docGrid')
        if i==1:
            sec.footer.is_linked_to_previous=False
            p=sec.footer.paragraphs[0]
            p.style='PF Header Footer'
            field(p,'PAGE','I')
    rich_fit.keep_short_groups(doc)


def number_equations(doc, spec):
    """Only bare, standalone native equations in the main body get a fresh sequence."""
    ps = doc.paragraphs[spec['body']:spec['references']]
    eq = [p for p in ps if p._p.xpath('./m:oMath') and not p.text.strip()]
    if not eq:
        return dict(numbers=[])
    if any(p._p.xpath('.//m:m|.//m:eqArr') or len(''.join(p._p.xpath('.//m:t/text()')))>48 for p in eq):
        return dict(numbers=[],preserved=True)
    if ('PF Display Equation' in doc.styles or doc._element.xpath('.//w:instrText[contains(.,"Equation")]')
            or any(p._p.xpath('./m:oMathPara') or (p._p.xpath('./m:oMath') and
                   re.search(r'[（(]\d+[.\d-]*[)）]\s*$',p.text)) for p in ps)
            or any(len(p._p.xpath('./m:oMath'))!=1 or p._p.xpath('.//w:fldChar|.//w:drawing|.//w:br') for p in eq)):
        return dict(numbers=[],preserved=True)
    style=doc.styles.add_style('PF Display Equation', WD_STYLE_TYPE.PARAGRAPH)
    style.font.size=Pt(12)
    style.font.name='Times New Roman'
    section=doc.sections[-1]
    width=section.page_width-section.left_margin-section.right_margin-(section.gutter or 0)
    mark=max([int(n) for n in doc._element.xpath('.//w:bookmarkStart/@w:id') if n.isdecimal()],default=0)
    names=set(doc._element.xpath('.//w:bookmarkStart/@w:name'))
    for i,p in enumerate(eq,1):
        mark+=1
        while f'PFEquation{mark}' in names:
            mark+=1
        p.style=style
        p.alignment=A.LEFT
        fmt=p.paragraph_format
        fmt.line_spacing=1.0
        fmt.space_before=fmt.space_after=Pt(4)
        fmt.first_line_indent=fmt.left_indent=fmt.right_indent=Pt(0)
        fmt.keep_together=True
        fmt.tab_stops.clear_all()
        fmt.tab_stops.add_tab_stop(round(width/2),T.CENTER)
        fmt.tab_stops.add_tab_stop(width,T.RIGHT)
        p._p.xpath('./m:oMath')[0].addprevious(p.add_run('\t')._r)
        p.add_run('\t(')
        p._p.append(el('bookmarkStart',id=mark,name=f'PFEquation{mark}'))
        field(p,r'SEQ Equation \* ARABIC',i)
        p._p.append(el('bookmarkEnd',id=mark))
        p.add_run(')')
    return dict(count=len(eq),numbers=[str(i) for i in range(1,len(eq)+1)])


def save_copy(doc, path, base, spec):
    """Restrict the second pass to new structure and approved formatting parts."""
    parts=base.copy()
    parts['word/document.xml']=sx.serial(doc._element)
    if spec:
        # Only the new Roman footer needs a relationship. Leave all other
        # original parts (including notes and embedded content) byte-identical.
        parts['word/styles.xml']=sx.serial(doc.styles.element)
        footer=doc.sections[1].footer.part
        name=str(footer.partname)
        thesis.check(name[1:] not in base,'A footer already exists at this location')
        parts[name[1:]]=footer.blob
        rels='word/_rels/document.xml.rels'
        types='[Content_Types].xml'
        new_id=doc.sections[1]._sectPr.xpath('./w:footerReference/@r:id')[0]
        rel=doc.part.rels[new_id]
        from lxml import etree
        for key,tag,attrs in (
            (rels,'Relationship',dict(Id=new_id,Type=rel.reltype,Target=rel.target_ref)),
            (types,'Override',dict(PartName=name,ContentType=footer.content_type))):
            root=sx.xml(base[key])
            etree.SubElement(root,etree.QName(etree.QName(root).namespace,tag),**attrs)
            parts[key]=sx.serial(root)
    with ZipFile(path,'w',ZIP_DEFLATED) as z:
        for key,raw in parts.items():
            z.writestr(key,raw)
    thesis.check(sx.package(path)==parts,'Failed to verify the structured copy')


def finish(path, root, report, choice, preview):
    doc=Document(path)
    base=sx.package(path)
    spec, reason=plan(doc,choice,report['page_number_added'])
    report['structure']=dict(mode='thesis' if spec else 'preserved',reason=reason)
    notes=report.setdefault('layout_notes',[])
    if not spec and (choice=='thesis' or reason not in ('preserve','markers','insufficient_evidence')):
        notes.append('原稿结构或编号需要复核，保留已有分节和目录。')
    selected=[doc.tables[k] for k in report.get('academic_tables',[])]
    if selected and choice!='preserve':
        report['table_flow']=table_flow.apply(doc,selected)
    if spec:
        for p in doc.paragraphs:
            if p._p.xpath('./w:r/w:drawing/wp:inline') and not p.text.strip():
                nxt=p._p.getnext()
                if nxt is not None and nxt.tag==q('p') and re.match(r'^\s*(图|Figure)\s*\d',''.join(nxt.xpath('.//w:t/text()')),re.I):
                    p.paragraph_format.keep_with_next=True
        report['display_equations']=number_equations(doc,spec)
        if report['display_equations'].get('preserved'):
            notes.append('检测到原有编号或复杂公式，已保留，请核对编号。')
        build(doc,spec)
        try:
            word_desktop.gate(path)
        except ValueError:
            # Never switch on global recalculation for unverified source fields.
            report['toc_mode']='NATIVE_ONLY'
        else:
            from .toc_fields import refresh_package
            report.update(align.prepare_toc(doc))
            if report['toc_links']:
                refresh_package(base, reserved_ids=doc.part.rels)
    if spec or report.get('table_flow'):
        save_copy(doc,path,base,spec)
        report['scope']='CN_REPORT, verified original content and additional layout'
        report['typography_xml_verified']=report.pop('nonformat_xml_equal')
        report.pop('unchanged_parts',None)
    if not spec and not preview:
        return
    try:
        word_desktop.gate(path)
        pdf,pages=align.render(path,root)
        if spec:
            numbers=rich_fit.page_numbers(doc,pages)
            links=align.recache(doc,numbers)
            candidate=root/'with-pages.docx'
            save_copy(doc,candidate,base,spec)
            word_desktop.gate(candidate)
            pdf,pages=align.render(candidate,root)
            current=rich_fit.page_numbers(doc,pages)
            if current!=numbers:
                numbers=current
                align.recache(doc,numbers)
                save_copy(doc,candidate,base,spec)
                pdf,pages=align.render(candidate,root)
            thesis.check(rich_fit.page_numbers(doc,pages)==numbers and all(pages),'Pagination changed')
            candidate.replace(path)
            report.update(toc='LIBREOFFICE_CACHE',pages=numbers,toc_links=links,
                          toc_verification=rich_fit.toc_verification(doc,pages))
    except (OSError,ValueError,subprocess.SubprocessError) as exc:
        if spec:
            report.update(toc='UPDATE_REQUIRED',pagination_error=str(exc)[:240])
        if preview:
            notes.append('离线预览未通过核对，已保留可编辑稿。')
        return
    if not pages or not all(pages):
        notes.append('预览发现空白页，请核对原稿分节。')
    report.update(page_count=len(pages),visual='OUTPUT_ONLY')
    return pdf if preview else None
