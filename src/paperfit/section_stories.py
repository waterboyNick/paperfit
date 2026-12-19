"""Rebuild effective section stories from passive samples and local metadata."""
import re
from docx.oxml import OxmlElement
from . import style_extraction as sx, hybrid_plan, thesis_structure as ts, auto_cover, written

q=sx.q


def enabled(node):
    return node is not None and node.get(q('val'),'1').lower() not in ('off','false','0')


def samples(ref):
    hybrid_plan.unwrap_sections(ref)
    rels={r.get('Id'):r.get('Target','').removeprefix('/word/') for r in
          sx.xml(ref.pkg['word/_rels/document.xml.rels']) if r.get('TargetMode','Internal')=='Internal'}
    current={}
    for section,_ in ref.section_blocks():
        for role in ('header','footer'):
            for link in section.findall(q(role+'Reference')):
                name=rels.get(link.get('{'+sx.R+'}id'),'')
                ts.check(re.fullmatch(role+r'\d*\.xml',name),'Unsupported story link')
                current[role,link.get(q('type'))]=sx.xml(ref.pkg['word/'+name])
        yield section,current.copy()


def describe(root):
    if root is None:
        return None,False,False
    def classify(p):
        fields=' '.join([x.text or '' for x in p.iter(q('instrText'))]+
                        [x.get(q('instr'),'') for x in p.iter(q('fldSimple'))])
        return bool(re.search(r'\bPAGE\b',fields,re.I)),bool(sx.txt(p).strip() or fields.strip())
    items=[(p,*classify(p)) for p in root.iter(q('p'))]
    return next((v for v in items if v[1]),next((v for v in items if v[2]),(None,False,False)))


def fixed_institution_header(ref,source):
    """Accept a literal document designation only when a written directive
    and a field-free sample agree. Never bring over sample runs or links.
    """
    if source is None or any(x.tag in (q('fldChar'),q('instrText'),q('fldSimple'),q('hyperlink'))
                             for x in source.iter()):
        return None
    value=sx.txt(source).strip()
    compact=''.join(value.split())
    institution=re.match(r'[一-鿿]{2,15}?(?:大学|学院|研究院)',compact)
    if not institution or len(value)>56 or not auto_cover.DESIGNATION.fullmatch(compact[institution.end():]):
        return None
    if re.search('姓名|作者|学号|导师|题目|标题|个人|示例|样例|某某|填写|张三|李四',compact):
        return None
    directive=re.compile(r'页眉(?:的)?(?:文字|内容|标题)?(?:统一)?(?:设置|写|设)?(?:为|是|成)?[：:]?[“「"]'
                         +re.escape(compact)+r'[”」"]')
    if any(directive.search(''.join(t.split())) for _,t in written.locations(ref)):
        return value
    return None


def install_border(p,ref,source):
    if source is None:
        return
    # Direct formatting (including explicit nil) wins over the source style.
    for node in [source,*reversed(ref.chain(ref.sid(source)))]:
        border=node.find('w:pPr/w:pBdr',sx.NS)
        if border is None:
            continue
        pr=p._p.get_or_add_pPr()
        existing=pr.find(q('pBdr'))
        if existing is not None:
            pr.remove(existing)
        pr.insert_element_before(auto_cover.clean(border),'w:shd','w:tabs','w:spacing','w:ind','w:jc')
        return


def rebuild(story,ref,source,page,value):
    story.is_linked_to_previous=False
    root=story._element
    for node in list(root):
        root.remove(node)
    p=story.add_paragraph()
    run=p.add_run()
    if source is not None:
        pp,rr=ref.effective(ref.sid(source))
        pp=sx.merge(pp,sx.props(sx.child(source,'pPr'),sx.P_ATTR))
        raw=next((r for r in source.iter(q('r')) if sx.txt(r).strip()),None)
        rr=ref.resolve_fonts(sx.merge(rr,sx.props(sx.child(raw,'rPr'),sx.R_ATTR)),[])
        for target,attrs,order in ((p._p.get_or_add_pPr(),pp,sx.P_ORDER),(run._r.get_or_add_rPr(),rr,sx.R_ORDER)):
            for tag in order:
                if tag in attrs and tag not in ('pageBreakBefore','keepNext','outlineLvl','numPr'):
                    target.append(sx.elt(tag,attrs[tag]))
        install_border(p,ref,source)
    if p.alignment is None:
        p.alignment=1
    if page:
        field=OxmlElement('w:fldSimple')
        field.set(q('instr'),' PAGE ')
        field.append(run._r)
        p._p.append(field)
        run.text='1'
    else:
        run.text=value


def apply(path,doc,indices,title,rules):
    ref=sx.Reference(path)
    zones=['cover']+['declaration']*(len(doc.sections)-5)+['abstract','abstract_en','toc','body']
    ts.check(len(zones)==len(doc.sections) and len(zones)>=5,'Unexpected zone count')
    settings=sx.xml(ref.pkg['word/settings.xml']) if 'word/settings.xml' in ref.pkg else sx.elt('settings')
    even=enabled(settings.find(q('evenAndOddHeaders')))
    doc.settings.odd_and_even_pages_header_footer=even
    data=list(samples(ref))
    result=[]
    for zone,out in zip(zones,doc.sections):
        idx=indices[zone]
        section,links=data[idx-1]
        first=enabled(section.find(q('titlePg'))) and (not result or result[-1]['section']!=idx)
        out.different_first_page_header_footer=first
        record=dict(zone=zone,section=idx,first=first,even=even,variants={})
        result.append(record)
        numbered=zone not in ('cover','declaration')
        fmt=section.find(q('pgNumType'))
        target=out._sectPr.find(q('pgNumType'))
        if numbered and target is not None and fmt is not None:
            kind=fmt.get(q('fmt'))
            if kind in ('upperRoman','lowerRoman','decimal'):
                target.set(q('fmt'),kind)
            start=fmt.get(q('start'),'')
            if start.isdecimal() and 1<=int(start)<=999 and (zone=='body' or result[-2]['section']!=idx):
                target.set(q('start'),start)
        record['format']=target.get(q('fmt')) if target is not None else None
        record['start']=target.get(q('start')) if target is not None else None
        for variant,prefix in [('default',''),('first','first_page_'),('even','even_page_')]:
            if variant=='first' and not first or variant=='even' and not even:
                continue
            info={role:describe(links.get((role,variant))) for role in ('header','footer')}
            fallback=numbered and variant=='default' and not any(t[1] for t in info.values())
            for role,(source,page,visible) in info.items():
                fixed=fixed_institution_header(ref,source) if (
                    zone=='body' and role=='header' and not page and visible) else None
                if fixed:
                    record.setdefault('fixed_headers',{})[variant]=sx.digest(fixed.encode('utf8'))
                if zone=='body' and variant=='default' and rules.get(role):
                    # The generated body story already reflects explicit written overrides.
                    current=getattr(out,role)
                    _,has_page,has_content=describe(sx.xml(current._element.xml.encode()))
                    if has_content and (role=='header' or has_page):
                        if role=='header' and not has_page:
                            paragraph=current.paragraphs[0]
                            if fixed:
                                ts.check(len(current.paragraphs)==1 and len(paragraph.runs)==1,
                                         'Unexpected generated header structure')
                                paragraph.runs[0].text=fixed
                            install_border(paragraph,ref,source)
                        record['variants'][variant+'_'+role]=('page' if has_page else
                                                              'fixed_designation' if fixed else 'local_title')
                        continue
                page=numbered and (page or fallback and role=='footer')
                text=(fixed or title) if visible and not page and numbered and role=='header' else ''
                rebuild(getattr(out,prefix+role),ref,source,page,text)
                record['variants'][variant+'_'+role]=('default_page' if fallback and role=='footer' else
                    'page' if page else 'fixed_designation' if fixed else 'local_title' if text else 'empty')
    return result


def audit(path,records):
    ref=sx.Reference(path)
    parts=list(samples(ref))
    ts.check(len(parts)==len(records),'Section count changed')
    settings=sx.xml(ref.pkg['word/settings.xml'])
    checked=0
    for (section,links),record in zip(parts,records):
        fmt=section.find(q('pgNumType'))
        ts.check(record['first']==enabled(section.find(q('titlePg'))) and
                 record['even']==enabled(settings.find(q('evenAndOddHeaders'))) and
                 record['format']==(fmt.get(q('fmt')) if fmt is not None else None) and
                 record['start']==(fmt.get(q('start')) if fmt is not None else None),'Page policy changed')
        for key,kind in record['variants'].items():
            variant,role=key.split('_')
            ts.check((role,variant) in links,'Missing story')
            sample,page,visible=describe(links[role,variant])
            if kind=='fixed_designation':
                ts.check(sample is not None and sx.digest(sx.txt(sample).encode('utf8'))==
                         record['fixed_headers'][variant],'Fixed header changed')
            ts.check(page==(kind in ('page','default_page')) and visible==(kind!='empty'),'Story changed')
            checked+=1
    return checked
