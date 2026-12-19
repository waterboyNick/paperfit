"""Build a reviewed thesis with local pictures, plain footnotes and end matter."""
import io
import os
import re
import tempfile
from pathlib import Path
from uuid import uuid4

from docx import Document
from docx.opc.constants import RELATIONSHIP_TYPE as RT, CONTENT_TYPE as CT
from docx.opc.part import Part
from docx.opc.packuri import PackURI
from docx.oxml import OxmlElement
from docx.shared import Emu, Pt
from PIL import Image

from . import align, auto_cover, auto_fit, draft, hybrid_plan, rule_audit, style_extraction as sx
from . import crossref_gate, word_desktop
from .thesis_structure import check

q=sx.q


def prepare(path,plain):
    pkg=word_desktop.gate(path)
    doc=Document(path)
    notes=pkg.get('word/footnotes.xml')
    if notes:
        allowed=set('footnotes footnote p pPr pStyle r rPr rStyle footnoteRef t tab br separator continuationSeparator spacing ind jc rFonts sz szCs b i lang color vertAlign'.split())
        root=sx.xml(notes)
        check(all(x.tag in {q(k) for k in allowed} and not any(k.startswith('{'+sx.R+'}') for k in x.attrib)
                  for x in root.iter()),'Only plain text footnotes supported')
        ids=[x.get(q('id')) for x in root if x.get(q('type'),'normal')=='normal']
        refs=[x.get(q('id')) for x in doc._element.body.iter(q('footnoteReference'))]
        check(sorted(ids)==sorted(refs) and len(set(ids))==len(ids),'Footnote reference mismatch')
    slots={}
    tail=[]
    bib=False
    for p in doc.paragraphs:
        if draft.norm(p.text)=='参考文献':
            bib=True
        if bib and (tail or re.fullmatch(r'附录.*|致\s*谢',p.text.strip())):
            check(all(x.tag in (q('pPr'),q('r')) for x in p._p) and
                  all(x.tag in (q('rPr'),q('t')) for r in p._p.findall(q('r')) for x in r),
                  'Only plain appendix and acknowledgment paragraphs supported')
            tail.append(p.text)
            p._p.getparent().remove(p._p)
            continue
        for r in p.runs:
            objects=r._r.xpath('./w:drawing|./w:footnoteReference')
            if not objects:
                continue
            check(len(objects)==1 and all(x.tag==q('rPr') or x is objects[0] for x in r._r),
                  'Use a dedicated run for each picture or note reference')
            obj=objects[0]
            token='PFSlot'+uuid4().hex
            if obj.tag==q('drawing'):
                images=obj.xpath('./wp:inline/a:graphic/a:graphicData/pic:pic/pic:blipFill/a:blip')
                ext=obj.xpath('./wp:inline/wp:extent')
                check(len(images)==len(ext)==1 and len(p.runs)==1,'Use an isolated inline raster figure')
                blob=doc.part.related_parts[images[0].get('{'+sx.R+'}embed')].blob
                with Image.open(io.BytesIO(blob)) as im:
                    check(im.format in ('PNG','JPEG') and im.width*im.height<=16000000,'Unsupported figure')
                    im.verify()
                dims=[int(ext[0].get(k)) for k in ('cx','cy')]
                check(all(0<v<=9144000 for v in dims),'Figure too large')
                slots[token]=('image',blob,dims)
            else:
                check(notes and token not in slots,'Missing note part')
                slots[token]=('note',obj.get(q('id')),None)
            r.text=token
    doc.save(plain)
    imported=draft.import_docx(plain)
    for token in slots:
        check(sum(s.count(token) for s in imported[3])==1,'Rich content outside body')
    blocks=imported[0]['blocks']
    count=0
    for token,(kind,blob,dims) in list(slots.items()):
        if kind!='image':
            continue
        index=next(i for i,b in enumerate(blocks) if b.get('content')==[token])
        if index+1>=len(blocks):
            continue
        parts=blocks[index+1].get('content',[])
        m=re.fullmatch(r'图\s*(\d+)\s+(.+)',parts[0]) if len(parts)==1 and isinstance(parts[0],str) else None
        if m:
            count+=1
            check(int(m[1])==count,'Figure caption sequence')
            name=token.replace('PFSlot','PFFigure')+('.png' if blob.startswith(b'\x89PNG') else '.jpg')
            blocks[index:index+2]=[dict(type='figure',id='fig'+str(count),caption=m[2],path=name,
                                       width=min(1,max(.1,dims[0]/5500000)))]
            imported[3].remove(token)
            slots[token]=('figure',blob,name)
    return imported,(slots,notes,tail)


def restore(doc,bundle):
    slots,notes,tail=bundle
    if notes:
        part=Part(PackURI('/word/footnotes.xml'),CT.WML_FOOTNOTES,notes,doc.part.package)
        doc.part.relate_to(part,RT.FOOTNOTES)
    for token,(kind,value,dims) in slots.items():
        if kind=='figure':
            continue
        hits=[(p,r) for p in doc.paragraphs for r in p.runs if token in r.text]
        check(len(hits)==1,'Missing or ambiguous rich object')
        p,r=hits[0]
        before,after=r.text.split(token)
        r.text=before
        if kind=='image':
            check(not before and not after,'Mixed image slot')
            r.add_picture(io.BytesIO(value),width=Emu(dims[0]),height=Emu(dims[1]))
            p.alignment=1
            p.paragraph_format.line_spacing=1.0
            p.paragraph_format.keep_with_next=True
        else:
            n=OxmlElement('w:footnoteReference')
            n.set(q('id'),value)
            r._r.append(n)
            if after:
                r.add_text(after)
    body_style=next((p.style for p in doc.paragraphs if p.style.style_id=='AWLearnedBody'),None)
    for line in tail:
        heading=re.fullmatch(r'附录.*|致\s*谢',line.strip())
        style=next((s for s in doc.styles if s.style_id=='PFPlanreference_heading'),None) if heading else body_style
        p=doc.add_paragraph(line,style=style)
        if heading:
            p.paragraph_format.page_break_before=True
            p.alignment=1
            p.runs[0].bold=True
            p.runs[0].font.size=Pt(16)


def verify(path,bundle):
    slots,notes,tail=bundle
    pkg=word_desktop.gate(path)
    doc=Document(path)
    check(not notes or pkg['word/footnotes.xml']==notes,'Footnote text changed')
    check([e.get(q('id')) for e in doc._element.body.iter(q('footnoteReference'))]==
          [v for k,v,_ in slots.values() if k=='note'],'Note order changed')
    hashes={sx.digest(data) for name,data in pkg.items() if name.startswith('word/media/')}
    check(all(sx.digest(v) in hashes for k,v,_ in slots.values() if k in ('image','figure')),'Figure missing')
    check(not tail or [p.text for p in doc.paragraphs[-len(tail):]]==tail,'End matter changed')
    check(all(t.encode() not in pkg['word/document.xml'] for t in slots),'Unresolved object')
    crossref_gate.require_complete(path)
    return dict(figures=sum(k in ('image','figure') for k,v,d in slots.values()),
                footnotes=sum(k=='note' for k,v,d in slots.values()),end_paragraphs=len(tail))


def cover_blocks(reference,anchors):
    """Select only the reviewed identity region. Substitute typed labels, never source prose."""
    view=align.passive_reference(reference)
    body=view._element.body
    blocks=list(body)
    paragraphs=list(body.iter(q('p')))
    check(len(paragraphs)==len(list(sx.Reference(reference).doc.iter(q('p')))),'Ambiguous cover indices')
    fields={}
    for role,label in dict(hybrid_plan.LABELS,title='题目',date='日期').items():
        if role in anchors:
            p=paragraphs[int(anchors[role][1:])]
            fields.setdefault(p,[]).append(label+'：')
    def owner(p):
        while p.getparent() is not body:
            p=p.getparent()
        return blocks.index(p)
    positions=[owner(p) for p in fields]
    check(positions and max(positions)-min(positions)<70,'No bounded cover')
    start=min(positions)
    for j in range(start-1,max(-1,start-13),-1):
        b=blocks[j]
        if b.tag not in (q('p'),q('tbl')):
            continue
        if b.xpath('.//w:sectPr|.//w:br[@w:type="page"]'):
            break
        if b.xpath('.//w:drawing|.//w:pict') or re.search(r'毕业|学\s*位\s*论\s*文|大\s*学$',''.join(b.xpath('.//w:t/text()'))):
            start=j
    group=[b for b in blocks[start:max(positions)+1] if b.tag in (q('p'),q('tbl'))]
    floating=[]
    for p,labels in fields.items():
        if any(a.tag==q('txbxContent') for a in p.iterancestors()):
            floating.append(view.add_paragraph(''.join(labels))._p)
            continue
        if p.getparent().tag==q('tc') and len(labels)==1:
            # A reviewed value cell can already have a label on its left.
            # Retain the column widths and let table() fill the paired field.
            cell=p.getparent()
            left=cell.getprevious()
            if left is not None and auto_cover.spacer(left):
                left=left.getprevious()
            if left is not None and left.tag==q('tc'):
                before=left.find(q('p'))
                if before is not None and auto_cover.KEYS.get(auto_cover.text(before).rstrip('：:'))==auto_cover.KEYS.get(labels[0][:-1]):
                    labels=[]
        texts=p.xpath('./w:r/w:t')
        if not texts:
            run=OxmlElement('w:r')
            p.append(run)
            texts=[OxmlElement('w:t')]
            run.append(texts[0])
        for t in texts:
            t.text=''
        texts[0].text=''.join(labels)
    group.extend(floating)
    for role,label in [('title','题目'),('name','姓名'),('advisor','指导教师')]:
        if role not in anchors:
            p=view.add_paragraph(label+'：')._p
            if role=='title':
                group.insert(0,p)
            else:
                group.append(p)
    return group


def page_numbers(doc,pages):
    labels=[p.text.split('\t')[0] for p in align.rows(doc)]
    front=align.locate(pages,next(p.text for p in doc.paragraphs if p.style.style_id=='PFPlantoc_heading'))
    locations=[align.locate(pages[front+1:],s) for s in labels]
    check(locations and locations==sorted(locations),'Heading order changed')
    fmt=doc.sections[-1]._sectPr.find(q('pgNumType'))
    check(fmt is not None and fmt.get(q('fmt'))=='decimal','Body TOC needs decimal page numbers')
    return [n-locations[0]+int(fmt.get(q('start'),'1')) for n in locations]


def build(reference,source,out,review,values,approved=(),preview=None):
    """New outputs only. Pictures require the explicit list of approved SHA256 digests."""
    from . import section_stories
    reference,source,out=map(Path,(reference,source,out))
    check(not out.exists() and out.suffix.lower()=='.docx','Provide a new DOCX path')
    if preview:
        preview=Path(preview)
        check(not preview.exists() and preview.suffix.lower()=='.pdf' and
              preview.parent.resolve()==out.parent.resolve(),'Use an adjacent new PDF')
    with tempfile.TemporaryDirectory(dir=out.parent.resolve()) as td:
        root=Path(td)
        ref=root/'template.docx'
        ref.write_bytes(reference.read_bytes())
        original=root/'source.docx'
        original.write_bytes(source.read_bytes())
        imported,bundle=prepare(original,root/'plain.docx')
        values={**imported[1],**values,'title':imported[0]['title']}
        values.setdefault('body_header',values['title'])
        base=root/'base.docx'
        report=auto_fit.fit(ref,original,base,values,imported=imported,review=review,
                            figure_files={n:b for k,b,n in bundle[0].values() if k=='figure'})
        doc=Document(base)
        try:
            group=cover_blocks(ref,review['structure'])
            assets=list(auto_cover.graphics(ref,group))
            cover=auto_cover.insert(doc,group,assets,values,approved)
            cover.update(mode='anchored_layout',missing_anchors=sorted({'title','name','advisor'}-set(review['structure'])))
            report['cover']=cover
        except ValueError as exc:
            if approved:
                raise
            doc=Document(base)
            report['cover']['layout_warning']=str(exc)
        report['cover']['approved_graphics']=sorted(set(approved))
        report['cover']['layout_review_required']=True
        report['body_sample_missing']=not any(k in review['structure'] for k in ('body','heading1','heading2','heading3'))
        restore(doc,bundle)
        report['stories']=section_stories.apply(ref,doc,report['sections'],values.get('body_header',values['title']),report['written']['rules'])
        final=root/'result.docx'
        doc.save(final)
        report.update(status='REVIEW_REQUIRED',visual='NOT_RUN',review_required=True)
        if preview:
            def render():
                doc.save(final)
                word_desktop.gate(final)
                return align.render(final,root)
            def identity(pages):
                return all(align.key(values[k]) in ''.join(pages[0]) for k in ('title','name','advisor'))
            pdf,pages=render()
            if not identity(pages) or not auto_fit.front_pages(pages,imported[0]['thesis'].get('declarations',[]),
                    [i-2 for i in report['front_matter']['declaration_pages']],False):
                auto_cover.compact(doc)
                report['cover']['spacing_compacted']=True
                pdf,pages=render()
            check(identity(pages),'Cover identity not visible')
            if align.rows(doc):
                numbers=page_numbers(doc,pages)
                align.cache(doc,numbers)
                pdf,pages=render()
                check(page_numbers(doc,pages)==numbers,'TOC pagination changed')
                report.update(toc='LIBREOFFICE_CACHE',pages=numbers)
            check(identity(pages) and all(pages),'Empty page or hidden cover')
            check(auto_fit.front_pages(pages,imported[0]['thesis'].get('declarations',[]),
                  [i-2 for i in report['front_matter']['declaration_pages']],False),
                  'Declaration or abstract pagination changed')
            report['cover']['first_page_verified']=True
            report.update(visual='OUTPUT_ONLY',page_count=len(pages))
        report['rich']=verify(final,bundle)
        report['story_checks']=section_stories.audit(final,report['stories'])
        report['written_audit']=rule_audit.audit(final,report['written']['rules'])
        report['draft_sha256']=sx.digest(original.read_bytes())
        check(original.read_bytes()==source.read_bytes() and reference.read_bytes()==ref.read_bytes(),'Input changed')
        os.link(final,out)
        if preview:
            try:
                os.link(pdf,preview)
            except OSError:
                out.unlink()
                raise
        return report
