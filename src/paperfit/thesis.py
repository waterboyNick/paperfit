"""Assemble front matter around a freshly built PaperFit manuscript.

Only the generated one-section manuscript is accepted. No source document
merging, guessed pagination, or copying private reference content.
"""
from __future__ import annotations

from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from lxml import etree
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor

from . import crossref_gate, released_math, style_extraction as sx, word_engine
from .report_layout import set_report_style
from .runtime import staging


def check(ok, message):
    if not ok:
        raise ValueError(message)


def text(value, label, limit=5000):
    check(isinstance(value, str) and value.strip() and len(value) <= limit
          and not any(c in value for c in '\r\n\t'), 'Invalid thesis text: ' + label)
    word_engine.text_ok(value, label)
    return value


def strings(values, label, *, maximum=20):
    check(isinstance(values, list) and 1 <= len(values) <= maximum, 'Invalid thesis list: ' + label)
    return [text(x, label) for x in values]


def validate(config, spec):
    check(isinstance(config, dict) and set(config) <= {'cover','abstract','abstract_en','toc','body_header','acknowledgements','declarations','appendices'},
          'Invalid thesis configuration')
    cover = config.get('cover')
    check(isinstance(cover, dict) and set(cover) <= {'institution','label','fields','date','images'}, 'Invalid thesis cover')
    text(spec.get('title'), 'title', 240)
    for key in ('institution', 'label', 'date'):
        if key in cover:
            text(cover[key], key, 120)
    images=cover.get('images',{})
    check(isinstance(images,dict) and len(images)<=4 and all(isinstance(k,str) and isinstance(v,str) and v for k,v in images.items()),'Invalid cover image input')
    fields = cover.get('fields', [])
    check(isinstance(fields,list) and len(fields)<=10, 'Invalid cover fields')
    for row in fields:
        check(isinstance(row,dict) and set(row)=={'label','value'}, 'Invalid cover field')
        text(row['label'], 'cover label', 40)
        text(row['value'], 'cover value', 160)
    for key in ('abstract','abstract_en'):
        if key not in config:
            continue
        a=config[key]
        check(isinstance(a,dict) and set(a)<= {'paragraphs','keywords','title','metadata'}, 'Invalid '+key)
        strings(a.get('paragraphs'),key,maximum=12)
        if 'title' in a:text(a['title'],key+' title',240)
        if 'metadata' in a:strings(a['metadata'],key+' metadata',maximum=6)
        if 'keywords' in a:
            strings(a['keywords'],key+' keywords',maximum=12)
    check(type(config.get('toc',True)) is bool, 'toc must be boolean')
    if 'body_header' in config:
        text(config['body_header'],'body header',120)
    if 'acknowledgements' in config:
        strings(config['acknowledgements'],'acknowledgements')
    for key in ('declarations','appendices'):
        if key in config:
            items=config[key];check(isinstance(items,list) and 1<=len(items)<=5,'Invalid '+key)
            for item in items:
                check(isinstance(item,dict) and set(item)=={'title','paragraphs'},'Invalid '+key+' item')
                text(item['title'],key+' title',120);strings(item['paragraphs'],key,maximum=30)
    check(config.get('abstract') or config.get('abstract_en') or config.get('toc',True),
          'Thesis requires at least one front-matter item')
    check(any(b.get('type')=='heading' for b in spec.get('blocks',[])), 'Thesis body requires native headings')
    check(not any(b.get('type')=='paragraph' and b.get('style') in ('abstract','keywords') for b in spec['blocks']),
          'Put thesis abstracts and keywords in thesis configuration, not body blocks')


def make_styles(doc):
    """Generic front matter; do not claim learned school-specific formatting."""
    settings={'latin':'Times New Roman','cjk':'宋体','heading':'黑体'}
    A=WD_ALIGN_PARAGRAPH
    def add(name,size,alignment,bold=False,before=0,after=0,indent=0,heading=False):
        check(name not in doc.styles, 'Thesis style collision: '+name)
        s=doc.styles.add_style(name,WD_STYLE_TYPE.PARAGRAPH)
        s.font.name=settings['latin'];s.font.size=Pt(size);s.font.bold=bold
        s.font.color.rgb=RGBColor(0,0,0);set_report_style(s,settings,heading=heading)
        f=s.paragraph_format;f.alignment=alignment;f.first_line_indent=Pt(indent)
        f.space_before=Pt(before);f.space_after=Pt(after);f.line_spacing=1.5
        f.keep_with_next=heading;f.widow_control=True
    add('PF Cover Institution',24,A.CENTER,True,20,20,heading=True)
    add('PF Cover Label',26,A.CENTER,True,16,40,heading=True)
    add('PF Cover Title',22,A.CENTER,True,12,40,heading=True)
    add('PF Cover Field',14,A.CENTER,False,4,4)
    add('PF Front Heading',18,A.CENTER,True,0,18,heading=True)
    add('PF Front Body',12,A.JUSTIFY,False,0,6,24)
    add('PF Front Keywords',12,A.LEFT,False,12,0)
    add('PF Header Footer',10.5,A.CENTER)
    # A native Word TOC refresh uses TOC 1/2/3. Explicitly style them.
    section=doc.sections[0]
    width=section.page_width-section.left_margin-section.right_margin-section.gutter
    for level in range(1,4):
        name=f'TOC {level}'
        if name in doc.styles:
            s=doc.styles[name]
        else:
            s=doc.styles.add_style(name,WD_STYLE_TYPE.PARAGRAPH)
        s.font.name=settings['latin'];s.font.size=Pt(12);s.font.bold=False
        set_report_style(s,settings)
        f=s.paragraph_format;f.left_indent=Pt(14*(level-1));f.first_line_indent=Pt(0)
        f.space_before=Pt(0);f.space_after=Pt(5);f.line_spacing=1.3
        f.keep_with_next=False;f.page_break_before=False
        f.alignment=A.LEFT
        f.tab_stops.clear_all();f.tab_stops.add_tab_stop(width,WD_TAB_ALIGNMENT.RIGHT,WD_TAB_LEADER.DOTS)


def add_toc(doc, headings):
    """Write a native TOC field plus real heading-text cache, no invented pages."""
    first=last=None
    for level, heading in headings:
        p=doc.add_paragraph(style=f'TOC {level}')
        if first is None:
            first=p
            begin=OxmlElement('w:fldChar');begin.set(qn('w:fldCharType'),'begin');begin.set(qn('w:dirty'),'true')
            p.add_run()._r.append(begin)
            code=OxmlElement('w:instrText');code.set(qn('xml:space'),'preserve');code.text=' TOC \\o "1-3" \\h \\z \\u '
            p.add_run()._r.append(code)
            sep=OxmlElement('w:fldChar');sep.set(qn('w:fldCharType'),'separate');p.add_run()._r.append(sep)
        p.add_run(heading);last=p
    check(last is not None,'Empty TOC')
    end=OxmlElement('w:fldChar');end.set(qn('w:fldCharType'),'end');last.add_run()._r.append(end)


def section_format(section, index, body_header):
    section.start_type=WD_SECTION.NEW_PAGE
    section.different_first_page_header_footer=False
    for story in (section.header,section.footer):
        story.is_linked_to_previous=False
        for node in list(story._element):
            story._element.remove(node)
        story.add_paragraph(style='PF Header Footer')
    if index==2 and body_header:
        section.header.paragraphs[0].add_run(body_header)
    se=section._sectPr
    for item in se.findall(qn('w:pgNumType')):
        se.remove(item)
    if index:
        fmt='upperRoman' if index==1 else 'decimal'
        pn=OxmlElement('w:pgNumType');pn.set(qn('w:fmt'),fmt);pn.set(qn('w:start'),'1')
        se.insert_element_before(pn,'w:cols','w:formProt','w:vAlign','w:noEndnote','w:titlePg','w:textDirection','w:bidi','w:rtlGutter','w:docGrid','w:sectPrChange')
        word_engine.field(section.footer.paragraphs[0],'PAGE','I' if index==1 else '1')


def package(path):
    with ZipFile(path) as z:
        check(z.testzip() is None,'Invalid DOCX ZIP')
        return {n:z.read(n) for n in z.namelist()}


def assemble(source, output, spec, equations, plan=None, profile=None, source_base=None):
    """Add cover/front matter to generated body and verify original package parts."""
    source,output=Path(source),Path(output)
    check(source.resolve()!=output.resolve() and not output.exists(),'Use a new thesis output path')
    config=spec['thesis'];validate(config,spec)
    before=package(source);doc=Document(source)
    check(len(doc.sections)==1,'Thesis requires a generated single-section body')
    body=doc.element.body;original=list(body)[:-1]
    check(original and original[0].tag==qn('w:p') and ''.join(n.text or '' for n in original[0].iter(qn('w:t')))==spec['title'], 'Generated body title mismatch')
    from . import thesis_plan, thesis_structure as ts
    if plan is not None:thesis_plan.validate(plan)
    v2=plan is not None and plan['schema']==thesis_plan.SCHEMA_V2
    zone_names=ts.active_pages(plan['structure'],config) if v2 else ['cover','front','body']
    check(v2 or 'date' not in config['cover'],'Cover date requires a reviewed structure v2 plan')
    for key in ('abstract','abstract_en'):
        for field,role in [('title',key+'_title'),('metadata',key+'_meta')]:
            if field in config.get(key,{}):
                check(v2 and role in plan['structure'].get('abstract_metadata_styles',{}),'Abstract metadata requires reviewed role '+role)
    reviewed_cover=v2 and 'cover_layout' in plan['structure']
    check(reviewed_cover or not config['cover'].get('images'),'Cover images require a reviewed cover layout')
    scheme=plan['structure']['heading_numbering'] if v2 else 'printed'
    check(plan is not None or not any(k in config for k in ('declarations','appendices')),'Declarations and appendices require a reviewed thesis plan')
    def st(role,legacy):return thesis_plan.style_name(role) if plan is not None else legacy
    if plan is None or not plan['body_title']:original=original[1:]
    if plan is not None and spec.get('references'):
        # The generator emits the bibliography heading immediately before its entries.
        j=len(original)
        while j and original[j-1].tag==qn('w:p') and sx.val(sx.child(original[j-1],'pPr'),'pStyle') in ('AWReference','AWLearnedReference'):j-=1
        check(j>0 and len(original)-j==len(spec['references']),'Missing generated bibliography')
        h=original[j-1];check(h is not None and ''.join(n.text or '' for n in h.iter(qn('w:t')))==word_engine.PROFILES[spec['profile']]['references'],'Unexpected bibliography heading')
        from docx.text.paragraph import Paragraph
        # Assigned after planned styles have been installed below.
    else:h=None
    make_styles(doc);cover=config['cover']
    if plan is not None:
        thesis_plan.install_styles(doc,plan)
        if h is not None:
            hp=Paragraph(h,doc._body);hp.style=st('reference_heading','Heading 1');hp.paragraph_format.page_break_before=plan['reference_new_page']
        # Intentional heading role/page-break change only. All original content and object markup are retained.
    heading_items,native_id=ts.add_native_numbering(doc,original,spec,scheme)
    canonical=[etree.tostring(n,method='c14n') for n in original]
    for node in list(body)[:-1]:
        body.remove(node)
    cover_asset_hashes={}
    if reviewed_cover:
        from . import cover_layout
        cover_asset_hashes=cover_layout.make(doc,plan,spec,source_base)
        # New cover drawing IDs must not collide with temporarily detached body drawings.
        original_ids=[int(x.get('id')) for node in original for x in node.iter(qn('wp:docPr'))]
        for i, drawing in enumerate(body.xpath('.//wp:docPr'), max(original_ids,default=0)+1):
            drawing.set('id',str(i))
    else:
        if cover.get('institution'):
            doc.add_paragraph(cover['institution'],style=st('cover_institution','PF Cover Institution'))
        doc.add_paragraph(cover.get('label','毕业论文'),style=st('cover_label','PF Cover Label'))
        doc.add_paragraph(spec['title'],style=st('cover_title','PF Cover Title'))
        if v2 and plan['structure']['cover_table']:
            if cover.get('fields'):ts.create_cover_table(doc,plan,cover['fields'])
        else:
            for row in cover.get('fields',[]):
                doc.add_paragraph(row['label']+'：'+row['value'],style=st('cover_field','PF Cover Field'))
        if 'date' in cover:doc.add_paragraph(cover['date'],style=st('cover_field','PF Cover Field'))
    if v2 and config.get('declarations'):doc.add_section(WD_SECTION.NEW_PAGE)
    for index,item in enumerate(config.get('declarations',[])):
        p=doc.add_paragraph(item['title'],style=st('declaration_heading','PF Front Heading'));p.paragraph_format.page_break_before=(not v2 or index>0)
        for paragraph in item['paragraphs']:doc.add_paragraph(paragraph,style=st('declaration_body','PF Front Body'))
    if not v2:doc.add_section(WD_SECTION.NEW_PAGE)
    first=True
    for key,title,separator,prefix in [('abstract','摘 要','；','关键词：'),('abstract_en','ABSTRACT','; ','Keywords: ')]:
        if key not in config:
            continue
        if v2:doc.add_section(WD_SECTION.NEW_PAGE)
        inline=v2 and plan['structure']['abstract_modes'][key]=='bracket_inline'
        if 'title' in config[key]:doc.add_paragraph(config[key]['title'],style=st(key+'_title','PF Front Heading'))
        for row in config[key].get('metadata',[]):doc.add_paragraph(row,style=st(key+'_meta','PF Front Body'))
        if plan is not None:title='摘要' if key=='abstract' else 'Abstract'
        if not inline:
            p=doc.add_paragraph(title,style=st(key+'_heading','PF Front Heading'))
            p.paragraph_format.page_break_before=not first and not v2
        first=False
        for j,paragraph in enumerate(config[key]['paragraphs']):
            if inline and j==0:
                p=doc.add_paragraph(style=st(key+'_body','PF Front Body'))
                label=p.add_run('[摘要] ' if key=='abstract' else '[Abstract] ')
                thesis_plan.apply_inline_label(label,plan['styles'][key+'_heading'])
                p.add_run(paragraph)
            else:doc.add_paragraph(paragraph,style=st(key+'_body','PF Front Body'))
        if config[key].get('keywords'):
            if plan is None:doc.add_paragraph(prefix+separator.join(config[key]['keywords']),style='PF Front Keywords')
            else:
                p=doc.add_paragraph(style=st('keywords' if key=='abstract' else 'keywords_en','PF Front Keywords'))
                p.add_run(('[关键词] ' if key=='abstract' else '[Key Words] ') if inline else ('关键词：' if key=='abstract' else 'Key words: ')).bold=True
                p.add_run(separator.join(config[key]['keywords'])).bold=False
    headings=[(level,(label+' ' if label is not None else '')+title) for level,title,label in heading_items if level<=3]
    if spec.get('references'):
        headings.append((1,word_engine.PROFILES[spec['profile']]['references']))
    for item in config.get('appendices',[]):headings.append((1,item['title']))
    if config.get('acknowledgements'):
        headings.append((1,'致谢'))
    if config.get('toc',True):
        if v2:doc.add_section(WD_SECTION.NEW_PAGE)
        p=doc.add_paragraph('目录' if plan is not None else '目 录',style=st('toc_heading','PF Front Heading'));p.paragraph_format.page_break_before=not first and not v2
        add_toc(doc,headings)
    doc.add_section(WD_SECTION.NEW_PAGE)
    start=len(body)-1
    for node in original:
        body.insert(len(body)-1,node)
    for item in config.get('appendices',[]):
        p=doc.add_paragraph(item['title'],style=st('appendix_heading','Heading 1'));p.paragraph_format.page_break_before=True
        for paragraph in item['paragraphs']:doc.add_paragraph(paragraph,style=st('appendix_body','Normal'))
    if config.get('acknowledgements'):
        learned='AWLearnedUnnumberedHeading1' in doc.styles
        p=doc.add_paragraph('致谢',style=st('ack_heading','AWLearnedUnnumberedHeading1' if learned else 'Heading 1'))
        p.paragraph_format.page_break_before=True
        for paragraph in config['acknowledgements']:
            doc.add_paragraph(paragraph,style=st('ack_body','AWLearnedBody' if learned else 'Normal'))
    doc.settings.odd_and_even_pages_header_footer=False
    for i,sec in enumerate(doc.sections):
        zone=zone_names[i]
        if v2:
            # Independent stories, with the explicitly reviewed page scheme.
            section_format(sec,0,None)
            if zone=='body' and config.get('body_header'):sec.header.paragraphs[0].add_run(config['body_header'])
            policy=plan['structure']['page_numbers'][zone]
            if policy['format']!='none':
                pn=OxmlElement('w:pgNumType');pn.set(qn('w:fmt'),policy['format'])
                if policy['start'] is not None:pn.set(qn('w:start'),str(policy['start']))
                sec._sectPr.insert_element_before(pn,'w:cols','w:formProt','w:vAlign','w:noEndnote','w:titlePg','w:textDirection','w:bidi','w:rtlGutter','w:docGrid','w:sectPrChange')
                word_engine.field(sec.footer.paragraphs[0],'PAGE','')
                sec.footer.paragraphs[0]._p.xpath('.//w:fldChar')[0].set(qn('w:dirty'),'true')
        else:section_format(sec,i,config.get('body_header'))
        if plan is not None:
            thesis_plan.section_geometry(sec,plan['geometry'][zone])
            sec.header.paragraphs[0].style=st('header','PF Header Footer')
            sec.footer.paragraphs[0].style=st('footer','PF Header Footer')
    with staging(output.parent) as td:
        raw=td/'raw.docx';doc.save(raw);after=package(raw)
        # Keep source metadata exactly; python-docx reserializes core properties.
        after['docProps/core.xml']=before['docProps/core.xml']
        staged=td/'thesis.docx'
        with ZipFile(staged,'w',ZIP_DEFLATED) as z:
            for name,data in after.items():z.writestr(name,data)
        after=package(staged)
        # Original generated body XML (including math, fields, drawings and tables)
        # must be exactly preserved, apart from the deliberately relocated title.
        root=sx.xml(after['word/document.xml']);newbody=root.find(qn('w:body'))
        check([etree.tostring(n,method='c14n') for n in list(newbody)[start:start+len(original)]]==canonical,'Thesis assembly changed body XML')
        allowed={'word/document.xml','word/styles.xml','word/settings.xml','word/_rels/document.xml.rels','[Content_Types].xml'}
        if native_id is not None:
            allowed.add('word/numbering.xml')
            bn,an=sx.xml(before['word/numbering.xml']),sx.xml(after['word/numbering.xml'])
            # Only one appended multilevel definition and one linked list may change.
            old_nodes=[etree.tostring(x,method='c14n') for x in bn]
            new_num=next(x for x in an.findall(qn('w:num')) if x.get(qn('w:numId'))==str(native_id))
            aid=sx.val(new_num,'abstractNumId')
            new_ab=next(x for x in an.findall(qn('w:abstractNum')) if x.get(qn('w:abstractNumId'))==aid)
            check([etree.tostring(x,method='c14n') for x in an if x is not new_num and x is not new_ab]==old_nodes,'Existing numbering definitions changed')
        preserved=[n for n in before if n not in allowed and not n.startswith(('word/header','word/footer'))]
        check(all(n in after and before[n]==after[n] for n in preserved),'Thesis assembly changed unrelated package parts: '+str([n for n in preserved if n not in after or before[n]!=after[n]]))
        # The same rIds referenced by unchanged body XML must retain their targets.
        def rels(pack):
            return {n.get('Id'):(n.get('Type'),n.get('Target'),n.get('TargetMode'))
                    for n in sx.xml(pack['word/_rels/document.xml.rels'])
                    if not n.get('Type','').endswith(('/header','/footer'))}
        old_rels,new_rels=rels(before),rels(after)
        check(all(new_rels.get(k)==v for k,v in old_rels.items()),'Thesis assembly changed original non-story relationships')
        additions=[v for k,v in new_rels.items() if k not in old_rels]
        check((not additions) or (reviewed_cover and len(additions)<=len(cover_asset_hashes) and all(v[0].endswith('/image') and not v[2] for v in additions)),'Unexpected added non-story relationship')
        check(len(Document(staged).sections)==len(zone_names),'Invalid thesis sections')
        gate=crossref_gate.require_complete(staged)
        if equations:
            released_math.validate_docx(staged,equations)
        plan_report=thesis_plan.audit(staged,plan,spec,profile,cover_asset_hashes=cover_asset_hashes) if plan is not None else None
        check(plan_report is None or plan_report['status']=='PASS','Planned thesis checks failed: '+str(plan_report and plan_report['failed']))
        staged.replace(output)
    return {'status':'PASS','scope':'generic thesis front matter around preserved generated body',
            'sections':zone_names if v2 else ['cover','front_roman','body_decimal'], 'body_xml_preserved':True,'body_xml_preservation_scope':'after explicitly approved bibliography heading and native heading numbering changes','heading_numbering':scheme,'reference_heading_restyled':h is not None,
            'unchanged_package_parts':len(preserved),'toc_entries':len(headings) if config.get('toc',True) else 0,
            'toc_state':'UPDATE_REQUIRED' if config.get('toc',True) else 'NOT_REQUESTED',
            'plan_audit':plan_report,'institution_conformance':'NOT_VERIFIED','desktop_word':'NOT_RUN','cross_reference_audit':gate}
