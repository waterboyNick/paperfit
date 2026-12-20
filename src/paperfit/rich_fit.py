"""Build a reviewed thesis with local pictures, plain footnotes and end matter."""
import io
import os
import re
import subprocess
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


def end_sections(lines):
    """Fold ordinary end sections into the native thesis before creating the TOC."""
    parts={}
    current=None
    for line in lines:
        if not line.strip():
            continue
        if draft.norm(line)=='致谢':
            if 'acknowledgements' in parts:
                return {}
            current=parts['acknowledgements']=[]
        elif re.fullmatch(r'附\s*录(?:\s.*|[A-Z0-9一二三四五六七八九十：:].*)?',line.strip()):
            if 'acknowledgements' in parts or len(line)>120:
                return {}
            current=[]
            parts.setdefault('appendices',[]).append(dict(title=line,paragraphs=current))
        elif current is None or len(line)>5000:
            return {}
        else:
            current.append(line)
    # Retain nonstandard/empty sections verbatim if the thesis model cannot
    # represent them. Never create fake body text to satisfy its validators.
    if len(parts.get('appendices',[]))>5 or any(
            not 1<=len(item['paragraphs'])<=30 for item in parts.get('appendices',[])):
        return {}
    if 'acknowledgements' in parts and not 1<=len(parts['acknowledgements'])<=20:
        return {}
    return parts


def restore_end_spacing(doc,lines):
    """Preserve blank lines and any original spacing in the acknowledgement heading."""
    count=sum(bool(s.strip()) for s in lines)
    ps=doc.paragraphs[-count:]
    it=iter(ps)
    p=next(it)
    for line in lines:
        if not line.strip():
            if p is not None:
                p.insert_paragraph_before(line)
            else:
                doc.add_paragraph(line)
            continue
        check(p and draft.norm(p.text)==draft.norm(line),'Unexpected generated end section')
        if p.text!=line:
            check(p.style.style_id=='PFPlanack_heading','End section text changed')
            p.text=line
            row=align.rows(doc)[-1]
            runs=[r for r in row.runs if r.text]
            check(len(runs)==1 and runs[0].text=='致谢','Unexpected acknowledgement cache')
            runs[0].text=line
        p=next(it,None)


def prepare(path,plain,appendix_plan=None,sections=None):
    pkg=word_desktop.gate(path)
    doc=Document(path)
    if sections:
        from .manuscript import section_aliases
        section_aliases(doc._element,sections)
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
        if bib and (tail or re.fullmatch(r'附\s*录.*|致\s*谢',p.text.strip())):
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
    if appendix_plan is not None:
        from . import appendix
        appendix.apply(doc,tail,end_sections(tail),notes,appendix_plan)
    doc.save(plain)
    imported=draft.import_docx(plain)
    imported[0]['thesis'].update(end_sections(tail))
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
    # Resolve mentions only after captions have been matched to actual images.
    # Preserve citations and table links that the plain importer already built.
    links=0
    for block in blocks:
        if block['type']!='paragraph':
            continue
        parts=[]
        for item in block['content']:
            if not isinstance(item,str):
                parts.append(item)
                continue
            cursor=0
            for m in crossref_gate.OBJ_REF.finditer(item):
                if m[1]!='图' or crossref_gate._prose_quantity(item,m):
                    continue
                check(m[2].isdecimal() and int(m[2])<=count,'Missing figure for reference')
                parts.extend([item[cursor:m.start(2)],dict(ref='fig'+m[2])])
                cursor=m.end()
                links+=1
            if cursor<len(item):
                parts.append(item[cursor:])
        block['content']=parts
    imported[4]['figure_links']=links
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


def keep_short_groups(doc):
    """Keep the final few entries together without changing font size or spacing."""
    toc=align.rows(doc)
    for row in toc[-3:-1]:
        row.paragraph_format.keep_with_next=True
    ps=doc.paragraphs
    for i,p in enumerate(ps):
        if p.style.style_id!='PFPlanreference_heading':
            continue
        entries=[]
        for line in ps[i+1:]:
            if line.style.style_id!='AWLearnedReference':
                break
            entries.append(line)
        if entries:
            p.paragraph_format.keep_with_next=True
            if len(entries)>=2 and sum(len(x.text) for x in entries[-2:])<=500:
                entries[-2].paragraph_format.keep_with_next=True
                entries[-1].paragraph_format.keep_together=True


def page_numbers(doc,pages,*,details=False):
    """Match headings in the body only, even when the TOC spans several pages."""
    labels=[p.text.split('\t')[0] for p in align.rows(doc)]
    check(labels and len(set(map(align.key,labels)))==len(labels),'Missing or duplicate TOC labels')
    titles=[p.text for p in doc.paragraphs if p.style.style_id=='PFPlantoc_heading']
    check(len(titles)==1,'Missing or duplicate TOC heading')
    front=align.locate(pages,titles[0])
    # A reviewed thesis always starts its body section with the first level-one
    # heading. The TOC's own first entry is on its heading page, not in the body.
    body_start=front+1+align.locate(pages[front+1:],labels[0])
    body=pages[body_start:]
    locations=[align.locate(body,s) for s in labels]
    check(locations==sorted(locations),'Heading order changed')
    fmt=doc.sections[-1]._sectPr.find(q('pgNumType'))
    check(fmt is not None and fmt.get(q('fmt'))=='decimal' and fmt.get(q('start')),
          'Body TOC needs explicit decimal numbering')
    start=int(fmt.get(q('start')))
    # Ensure the render agrees with the restart policy wherever the
    # corresponding visible page number is present in a header or footer.
    for offset,page in enumerate(body):
        check(page,'Empty body page')
        if page[-1].isdecimal() and str(start+offset) not in (page[0],page[-1]):
            raise ValueError('Rendered body page number differs from section policy')
    numbers=[n+start for n in locations]
    return (numbers,pages[front:body_start]) if details else numbers


def toc_verification(doc,pages,scope='local_render'):
    """Compare DOCX cache and visible PDF rows against the actual body headings."""
    numbers,front=page_numbers(doc,pages,details=True)
    mismatches=[]
    for row,actual in zip(align.rows(doc),numbers):
        label,_,cache=row.text.partition('\t')
        cached=int(cache) if cache.isdecimal() else None
        pattern=re.compile(re.escape(align.key(label))+r'[.·…⋯。．]*(\d+)')
        hits=[int(m[1]) for page in front for line in page if (m:=pattern.fullmatch(line))]
        printed=hits[0] if len(hits)==1 else None
        if printed!=actual or cached!=actual:
            mismatches.append(dict(label=label,cached=cached,printed=printed,actual=actual))
    # A reader can show the correct recomputed page without saving the file.
    # Keep the strict joint count as well as reporting the two facts separately.
    printed_misses=sum(m['printed']!=m['actual'] for m in mismatches)
    cache_misses=sum(m['cached']!=m['actual'] for m in mismatches)
    if printed_misses:
        message='当前预览中有目录页码不符或无法定位的条目。'
    elif cache_misses:
        message='当前预览中的目录页码全部正确，文件保存的页码与本机分页有差异。'
    else:
        message='目录和当前 PDF 正文页码一致。'
    return dict(status='REVIEW_REQUIRED' if mismatches else 'PASS',scope=scope,
                total=len(numbers),matched=len(numbers)-len(mismatches),
                rendered_matched=len(numbers)-printed_misses,cache_matched=len(numbers)-cache_misses,
                mismatches=mismatches,desktop_word='NOT_RUN',message=message)


def audit_toc(docx,pdf=None,*,out=None,preview=False):
    """Check a PaperFit thesis against a PDF or refresh a separate local copy."""
    from zipfile import ZipFile, ZIP_DEFLATED
    from .runtime import staging
    docx=Path(docx).expanduser().resolve(strict=True)
    check(docx.suffix.lower()=='.docx','请提供带有目录的 Word 排版稿。')
    check(not (pdf and out),'请单独选择核对已有 PDF 或生成本机重排副本。')
    check(not preview or out,'导出预览需要单独的 Word 副本。')
    pkg=word_desktop.gate(docx)
    if out:
        from .reformat import require_editable
        require_editable(pkg)
    doc=Document(docx)
    check(align.rows(doc),'未识别出可核对的目录行。')
    if pdf:
        pdf=Path(pdf).expanduser().resolve(strict=True)
        check(pdf.suffix.lower()=='.pdf','请提供排版稿对应的 PDF。')
        return toc_verification(doc,align.pdf_pages(pdf),'supplied_pdf')
    if out:
        out=Path(out).expanduser().absolute()
        check(out.suffix.lower()=='.docx' and not os.path.lexists(out),'请另存为新的 Word 文件。')
        if preview:
            check(not os.path.lexists(out.with_suffix('.pdf')),'请为预览选择新的文件名。')
    with staging(out.parent if out else docx.parent) as root:
        staged=root/'copy.docx'
        staged.write_bytes(docx.read_bytes())
        check(word_desktop.gate(staged)==pkg,'核对期间原文件有变化。')
        _,pages=align.render(staged,root)
        before=toc_verification(doc,pages)
        if not out:
            return before
        links=align.recache(doc,page_numbers(doc,pages))
        check(links==before['total'],'目录与正文标题无法逐条关联，已保留原稿。')
        # Update only the main story and the document refresh setting.
        from .toc_fields import refresh_package
        parts=pkg.copy()
        refresh_package(parts)
        candidate=root/'verified.docx'
        with ZipFile(candidate,'w',ZIP_DEFLATED) as archive:
            for name,data in parts.items():
                archive.writestr(name,sx.serial(doc._element) if name=='word/document.xml' else data)
        final=word_desktop.gate(candidate)
        check(word_desktop.text_signature(pkg)==word_desktop.text_signature(final),'正文文字发生变化。')
        crossref_gate.require_complete(candidate)
        rendered,pages=align.render(candidate,root)
        report=toc_verification(Document(candidate),pages)
        report.update(previous=before,links=links,toc_mode="NATIVE_WITH_LIVE_PAGES")
        if report['status']=='PASS':
            check(docx.read_bytes()==staged.read_bytes(),'核对期间原文件有变化。')
            report['output_sha256']=sx.digest(candidate.read_bytes())
            os.link(candidate,out)
            if preview:
                try:
                    os.link(rendered,out.with_suffix('.pdf'))
                except OSError:
                    out.unlink()
                    raise
                report['preview']=str(out.with_suffix('.pdf'))
            report['output']=str(out)
        return report


def paginate(doc,final,root,values,report,thesis):
    def render():
        doc.save(final)
        word_desktop.gate(final)
        return align.render(final,root)
    def identity(pages):
        return all(align.key(values[k]) in ''.join(pages[0]) for k in ('title','name','advisor')
                   if values.get(k))
    def front(pages):
        return auto_fit.front_pages(pages,thesis.get('declarations',[]),
                                    [i-2 for i in report['front_matter']['declaration_pages']],False)
    pdf,pages=render()
    compacted=not identity(pages) or not front(pages)
    if compacted:
        auto_cover.compact(doc)
        pdf,pages=render()
    check(identity(pages),'Cover identity not visible')
    if align.rows(doc):
        numbers=page_numbers(doc,pages)
        links=align.recache(doc,numbers)
        pdf,pages=render()
        current=page_numbers(doc,pages)
        if current!=numbers:
            # A wrapped TOC can change page parity and the next section.
            # Allow one measured update, never a guessed page offset.
            numbers=current
            align.recache(doc,numbers)
            pdf,pages=render()
        check(page_numbers(doc,pages)==numbers,'TOC pagination changed')
    check(identity(pages) and all(pages),'Empty page or hidden cover')
    check(front(pages),'Declaration or abstract pagination changed')
    if align.rows(doc):
        report.update(toc='LIBREOFFICE_CACHE',pages=numbers,toc_links=links,
                      toc_verification=toc_verification(doc,pages))
    if compacted:
        report['cover']['spacing_compacted']=True
    report['cover']['first_page_verified']=True
    report.update(visual='OUTPUT_ONLY',page_count=len(pages))
    return pdf


def build(reference,source,out,review,values,approved=(),preview=None,*,allow_preview_fallback=False,sections=None):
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
        from . import appendix
        appendix_plan=appendix.plan(ref,review)
        imported,bundle=prepare(original,root/'plain.docx',appendix_plan,sections)
        values={**imported[1],**values,'title':imported[0]['title']}
        values.setdefault('body_header',values['title'])
        base=root/'base.docx'
        report=auto_fit.fit(ref,original,base,values,imported=imported,review=review,
                            figure_files={n:b for k,b,n in bundle[0].values() if k=='figure'})
        from . import content_review
        report['content_review']=content_review.evaluate(ref,imported[0])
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
        report['draft']['unused_cover_keys']=sorted(set(imported[1])-set(report['cover']['filled']))
        hybrid_plan.apply_keywords(doc,report.get('keyword_labels',{}))
        report['cover']['approved_graphics']=sorted(set(approved))
        report['cover']['layout_review_required']=True
        report['body_sample_missing']=not any(k in review['structure'] for k in ('body','heading1','heading2','heading3'))
        structured=any(k in imported[0]['thesis'] for k in ('appendices','acknowledgements'))
        restore(doc,(bundle[0],bundle[1],[]) if structured else bundle)
        if structured:
            restore_end_spacing(doc,bundle[2])
        elif bundle[2]:
            report['end_matter_warning']='文末章节顺序或内容不明确，已保留原文，请核对目录。'
        from . import chapter_captions
        report['chapter_captions']=chapter_captions.apply(doc,ref,review.get('numbering'))
        from . import equations
        report['display_equations']=equations.apply(doc,ref,review.get('numbering',{}).get('equation'))
        report['stories']=section_stories.apply(ref,doc,report['sections'],values.get('body_header',values['title']),report['written']['rules'])
        from . import table_flow
        report['table_flow']=table_flow.apply(doc)
        report['figure_flow']=table_flow.fit_figures(doc)
        keep_short_groups(doc)
        report.update(align.prepare_toc(doc))
        final=root/'result.docx'
        doc.save(final)
        report.update(status='REVIEW_REQUIRED',visual='NOT_RUN',review_required=True)
        if preview or align.rows(doc):
            # Keep the structural copy separate. A renderer issue must not
            # publish a guessed TOC, partial PDF or unverified layout change.
            from copy import deepcopy
            candidate=root/'paginated.docx'
            provisional=deepcopy(report)
            try:
                pdf=paginate(doc,candidate,root,values,provisional,imported[0]['thesis'])
            except (OSError,ValueError,subprocess.SubprocessError) as exc:
                if preview and not allow_preview_fallback:
                    raise
                preview=None
                report.update(toc='UPDATE_REQUIRED',pagination_error=str(exc)[:240],
                              toc_note='已保留可编辑目录。请在 Word 中点击目录，选择“更新目录”并更新整个目录。')
            else:
                report=provisional
                final=candidate
        report['rich']=verify(final,bundle)
        appendix.verify(Document(final),appendix_plan)
        report['appendix']=appendix_plan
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
