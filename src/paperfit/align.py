"""Local plan/2 post-build pass. Never import reference prose or resources."""
from copy import deepcopy
from pathlib import Path
import os
import re
import shutil
import subprocess
import tempfile

from docx import Document
from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.shared import Pt

from . import style_extraction as sx, thesis_structure as ts, crossref_gate, toc_fields
from .word_desktop import gate

q, check = sx.q, ts.check


def key(text):
    return ''.join(text.split()).casefold()


def prop(p, name):
    style = p.style
    node = p._p
    seen = set()
    while True:
        value = sx.child(sx.child(node, 'pPr'), name)
        if value is not None or style is None or style.style_id in seen:
            return value
        seen.add(style.style_id)
        node, style = style.element, style.base_style


def boundary(ps, left, right):
    """Do not mistake a cached render break for an intentional page break."""
    if any(prop(p, 'sectPr') is not None for p in ps[left:right]):
        return 'section'
    for i in range(left, right + 1):
        p = ps[i]
        before = prop(p, 'pageBreakBefore')
        if i > left and before is not None and before.get(q('val')) not in ('0','false','off'):
            return 'page'
        if i < right and p._p.xpath('.//w:br[@w:type="page"]'):
            return 'page'
    return 'flow'


def passive_reference(path):
    """Construct a read-only in-memory view. No OPC relationships are resolved."""
    from docx.oxml import parse_xml
    pkg = sx.package(path)
    view = Document()
    for name, target in [('document',view._element),('styles',view.styles.element)]:
        raw = pkg.get('word/'+name+'.xml')
        if not raw and name=='styles':
            continue
        tree = sx.xml(raw)
        check(not tree.getroottree().docinfo.doctype and tree.tag==target.tag,
              'Unsupported reference XML')
        # Normalize namespace declarations for python-docx XPath. Never serialize
        # this view as a deliverable or pass it to a desktop application.
        node = parse_xml(sx.serial(tree))
        target[:] = list(node)
    body = view._element.body
    check(body is not None,'Missing reference body')
    for control in reversed(list(body.iter(q('sdt')))):
        if control.getparent().tag not in (q('body'),q('sdtContent')):
            continue
        content = control.find(q('sdtContent'))
        if content is not None:
            for p in list(content):
                if p.tag in (q('p'),q('tbl')):
                    control.addprevious(p)
        control.getparent().remove(control)
    return view


def anchors_for(src, out):
    found = []
    roles = [('abstract_heading','摘要'),('abstract_en_heading','abstract'),('toc_heading','目录')]
    # Entries in a TOC cache and examples in later chapters are not headings.
    limit = next((i+1 for i,p in enumerate(src) if any(
        (n.text or '').strip().upper().startswith('TOC ') for n in p._p.iter(q('instrText')))),len(src))
    field_limit = limit
    for role, label in reversed(roles):
        targets = [i for i,p in enumerate(out) if p.style.style_id=='PFPlan'+role]
        if not targets and role!='toc_heading':
            targets = [i for i,p in enumerate(out)
                       if p.style.style_id=='PFPlan'+role.replace('_heading','_body')
                       and key(p.text).startswith('['+label+']')]
        if not targets:
            continue
        check(len(targets)==1,'Ambiguous generated front heading')
        j = targets[0]
        if key(out[j].text) != label and not key(out[j].text).startswith('['+label+']'):
            check(sum(key(p.text)==key(out[j].text) for p in src[:field_limit])<=1,
                  'Review ambiguous custom heading: '+role)
        exact, annotated = [], []
        for i,p in enumerate(src[:limit]):
            if p.style.style_id.lower().startswith('toc') and p.style.style_id[-1:].isdigit():
                continue
            t=key(p.text)
            if t and (t in (label,key(out[j].text)) or (role=="toc_heading" and t=="目次")):
                exact.append(i)
            elif re.fullmatch(re.escape(label)+r'[(（][^()（）]{1,100}[)）](?:[:：].*)?',t):
                annotated.append(i)
            elif role!='toc_heading' and re.match(r'^(?:\['+label+r'\]|【'+label+r'】|'+label+'[:：])',t):
                annotated.append(i)
        matches = exact or annotated
        check(len(matches)==1,'Review missing or ambiguous reference heading: '+role)
        limit=matches[0]
        found.append((limit,j))
    check(found,'No separate front headings available to align')
    return found[::-1]


def border_copy(edge):
    """Copy formatting values only, never arbitrary child elements or relationships."""
    return sx.elt(sx.local(edge.tag),sx.attr(edge,{'val','sz','space','color','shadow','frame'}))


def layout(ref, doc):
    src, out = ref.paragraphs, doc.paragraphs
    anchors = anchors_for(src,out)
    changes = []
    for (a,i),(b,j) in zip(anchors,anchors[1:]):
        check(a<b and i<j, 'Front heading order differs')
        mode = boundary(src,a,b)
        if mode=='flow':
            # Runs of empty paragraphs do not encode a reliable page boundary.
            # Preserve the planned split until reviewed instead of collapsing it.
            blanks = 0
            for p in src[a+1:b]:
                blanks = 0 if p.text.strip() else blanks+1
                if blanks>=4:
                    mode='review_spacers'
                    break
        changes.append(mode)
        if mode=='review_spacers':
            continue
        if mode=='section':
            check(boundary(out,i,j)=='section', 'Expected separate sections')
            continue
        cuts = [p for p in out[i:j] if prop(p,'sectPr') is not None]
        check(len(cuts)==1 and not cuts[0].text and not cuts[0].runs, 'Expected empty section break')
        cut = cuts[0]._p
        old = prop(cuts[0],'sectPr')
        sections = list(doc.sections)
        index = next(k for k,s in enumerate(sections) if s._sectPr is old)
        after = sections[index+1]
        for name in ('pgSz','pgMar','cols','docGrid'):
            attrs = lambda se: [dict(n.attrib) for n in se.findall(q(name))]
            check(attrs(old)==attrs(after._sectPr), 'Conflicting section geometry')
        first, second = [s.find(q('pgNumType')) for s in (old,after._sectPr)]
        check((first is None)==(second is None), 'Page format changes')
        if first is not None:
            check(first.get(q('fmt'))==second.get(q('fmt')) and second.get(q('start')) is None,
                  'Cannot merge a page restart')
        check(not old.xpath('./w:titlePg') and not after._sectPr.xpath('./w:titlePg'),
              'Review first-page header policy before merging')
        for attr in ('header','footer'):
            def signature(sec):
                part = getattr(sec,attr)
                check(not part.tables and not part._element.xpath('.//w:drawing|.//w:pict'),
                      'Complex header/footer requires review')
                return [(p.text,tuple(n.text for n in p._p.iter(q('instrText'))))
                        for p in getattr(sec,attr).paragraphs]
            check(signature(sections[index])==signature(after), 'Different running headers or footers')
        after._sectPr.getparent().replace(after._sectPr,deepcopy(old))
        cut.getparent().remove(cut)
        out[j].paragraph_format.page_break_before = mode=='page'
    titles = [p for p in src if p.style.style_id=='Title']
    dest = [p for p in out if p.style.style_id=='PFPlancover_title']
    if len(titles)==len(dest)==1 and src.index(titles[0]) < (anchors[0][0] if anchors else 0):
        border = prop(titles[0],'pBdr')
        if border is not None:
            clean=sx.elt('pBdr')
            for edge in border:
                if edge.tag in (q('top'),q('left'),q('bottom'),q('right'),q('between'),q('bar')):
                    clean.append(border_copy(edge))
            if len(clean):
                sx.set_ordered(dest[0]._p.get_or_add_pPr(),clean)
    # Keep a reviewed TOC depth only when it still covers all generated rows.
    def toc_codes(d):
        return [n for n in d._element.iter(q('instrText'))
                if (n.text or '').strip().startswith('TOC ')]
    old, new = toc_codes(ref), toc_codes(doc)
    if len(old)==len(new)==1:
        depth = re.search(r'"1-([1-3])"',old[0].text)
        if depth and all(int(p.style.style_id[-1])<=int(depth[1]) for p in rows(doc)):
            new[0].text = re.sub(r'"1-[1-3]"',depth[0],new[0].text)
    return changes


def numbering(doc, scheme):
    ps = [p for p in doc.paragraphs if re.fullmatch(r'AWLearnedUnnumberedHeading[1-4]',p.style.style_id)]
    check(ps, 'Requires a PaperFit planned manuscript')
    if scheme=='keep':
        return None
    blocks = []
    for p in ps:
        check(prop(p,'numPr') is None, 'Already numbered; use keep')
        level = int(p.style.style_id[-1])
        check(level<=len(ts.SCHEMES[scheme]), 'Numbering depth exceeded')
        match = re.fullmatch(r'(\S+)\s+(.+)',p.text)
        check(match and len(p.runs)==1 and p._p.xpath('count(./w:r/*[not(self::w:t or self::w:rPr)])')==0,
              'Expected a plain heading with a separated label')
        blocks.append(dict(type='heading',level=level,text=match[2]))
    spec = dict(blocks=blocks)
    for p,(_,title,label) in zip(ps,ts.headings(spec,scheme)):
        check(p.text.split()[0]==label, 'Numbering sequence differs; preserve the original')
        p.runs[0].text=title
    ts.add_native_numbering(doc,[p._p for p in ps],spec,scheme)
    return spec


def office_command():
    """Discover an installed local renderer without changing the user's PATH."""
    for name in ('soffice','libreoffice'):
        path=shutil.which(name)
        if path:
            return path
    if os.name=='nt':
        for env in ('ProgramW6432','ProgramFiles','ProgramFiles(x86)'):
            base=os.environ.get(env)
            if base and Path(base).is_absolute():
                folder=Path(base)/'LibreOffice'/'program'
                for name in ('soffice.com','soffice.exe'):
                    if (folder/name).is_file():
                        return str(folder/name)
    if os.sys.platform=='darwin':
        path=Path('/Applications/LibreOffice.app/Contents/MacOS/soffice')
        if path.is_file():
            return str(path)
    return None


def pdf_pages(pdf):
    binary=shutil.which('pdftotext')
    if binary:
        raw=subprocess.run([binary,'-enc','UTF-8','-layout',str(pdf),'-'],check=True,
                           capture_output=True,timeout=90).stdout.decode()
        pages=raw.split('\f')
        if not pages[-1].strip():
            pages.pop()
    else:
        try:
            from pypdf import PdfReader
            from pypdf.errors import PyPdfError
        except ImportError as exc:
            raise ValueError('PDF text reader unavailable') from exc
        try:
            with Path(pdf).open('rb') as inp:
                pages=[p.extract_text(extraction_mode='layout') for p in PdfReader(inp).pages]
        except PyPdfError as exc:
            raise ValueError('Cannot read rendered PDF') from exc
    check(pages,'No pages in rendered PDF')
    return [[key(line) for line in p.splitlines() if key(line)] for p in pages]


def render(path, root):
    office=office_command()
    if not office:
        raise FileNotFoundError('LibreOffice unavailable')
    folder = Path(tempfile.mkdtemp(dir=root)).resolve()
    subprocess.run([office,'-env:UserInstallation='+(folder/'profile').as_uri(),
                    '--headless','--convert-to','pdf','--outdir',str(folder),str(path.resolve())],
                   check=True,capture_output=True,timeout=90)
    pdf=folder/(path.stem+'.pdf')
    return pdf,pdf_pages(pdf)


def locate(pages, label):
    hits = [i for i,page in enumerate(pages) if key(label) in page]
    check(len(hits)==1,'Ambiguous or missing rendered heading')
    return hits[0]


def rows(doc):
    return [p for p in doc.paragraphs if p.style.style_id in ('TOC1','TOC2','TOC3')]


def page_map(doc, pages):
    sec = doc.sections[-1]._sectPr.find(q('pgNumType'))
    check(sec is not None and sec.get(q('fmt'))=='decimal' and sec.get(q('start'))=='1',
          'Preview requires body starting at decimal 1')
    toc = next(p for p in doc.paragraphs if p.style.style_id=='PFPlantoc_heading')
    front = locate(pages,toc.text)
    # The TOC itself may span pages. Only consider the final contiguous decimal run.
    body = []
    for page in reversed(pages[front+1:]):
        if not page or not page[-1].isdecimal():
            break
        body.insert(0,page)
        if page[-1]=='1':
            break
    check(body and [p[-1] for p in body]==[str(i+1) for i in range(len(body))],
          'Cannot verify continuous body footers')
    labels = [p.text.split('\t')[0] for p in rows(doc)]
    check(labels and len(set(map(key,labels)))==len(labels),'Missing or duplicate TOC labels')
    result = [locate(body,label)+1 for label in labels]
    check(result==sorted(result),'Unexpected heading order')
    return result


def _toc_targets(doc, toc):
    """Bind only if the ordered heading text and levels identify each target."""
    after=False
    result=[]
    last=toc[-1]._p
    for p in doc.paragraphs:
        if not after:
            after=p._p is last
            continue
        level=prop(p,'outlineLvl')
        if level is None or level.get(q('val')) not in ('0','1','2'):
            continue
        if len(result)==len(toc):
            return []
        row=toc[len(result)]
        label=key(row.text.split('\t')[0])
        title=key(p.text)
        if not title or not (label==title or (prop(p,'numPr') is not None and label.endswith(title))):
            return []
        if int(row.style.style_id[-1])!=1+int(level.get(q('val'))):
            return []
        result.append(p)
    return result if len(toc)==len(result) else []


def cache(doc, numbers):
    """Cache verified pages inside the TOC, with native heading PAGEREF links."""
    toc = rows(doc)
    check(toc and len(toc)==len(numbers) and len([n for n in doc._element.iter(q('instrText'))
          if (n.text or '').strip().startswith('TOC ')])==1, 'Expected one generated TOC')
    targets=_toc_targets(doc,toc)
    if not targets and any(n is None for n in numbers):
        return 0
    marks=list(doc._element.iter(q('bookmarkStart')))
    names={m.get(q('name'),'').casefold() for m in marks}
    next_id=max([int(m.get(q('id'))) for m in marks if m.get(q('id'),'').isdecimal()],default=0)+1
    for i,(p,n) in enumerate(zip(toc,numbers)):
        check('\t' not in p.text and not p._p.xpath('.//w:hyperlink'), 'TOC already refreshed')
        sec = next(s for s in doc.sections if s._sectPr is p._p.xpath('following::w:sectPr')[0])
        width = sec.page_width-sec.left_margin-sec.right_margin-(sec.gutter or 0)
        tabs=p.paragraph_format.tab_stops
        tabs.clear_all()
        # At the exact text edge some PDF exporters drop the page link's hit
        # rectangle for a single digit. Keep newly created stops just inside.
        tabs.add_tab_stop(width-Pt(1),WD_TAB_ALIGNMENT.RIGHT,WD_TAB_LEADER.DOTS)
        end=p._p.xpath('./w:r[w:fldChar[@w:fldCharType="end"]]')
        if targets:
            p.add_run('\t')
            while f'pftoc{next_id}' in names:
                next_id+=1
            target=targets[i]._p
            name=f'PFToc{next_id}'
            target.insert(int(target.pPr is not None),sx.elt('bookmarkStart',dict(id=next_id,name=name)))
            target.append(sx.elt('bookmarkEnd',dict(id=next_id)))
            next_id+=1
            p.add_run()._r.append(sx.elt('fldChar',dict(fldCharType='begin',dirty='true')))
            code=sx.elt('instrText')
            code.text=f' PAGEREF {name} \\h '
            code.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
            p.add_run()._r.append(code)
            p.add_run()._r.append(sx.elt('fldChar',dict(fldCharType='separate')))
            value=sx.elt('t')
            value.text=str(n) if n is not None else None
            p.add_run()._r.append(value)
            p.add_run()._r.append(sx.elt('fldChar',dict(fldCharType='end')))
        else:
            p.add_run('\t'+str(n))
        if end:
            p._p.append(end[0])
    if targets:
        toc_fields.bind(doc,toc,targets)
    return len(targets)


def prepare_toc(doc):
    # Enable live references even without a renderer. Never guess an initial page.
    toc=rows(doc)
    if not toc:
        return {}
    count=cache(doc,[None]*len(toc))
    return dict(toc_links=count,toc_mode='NATIVE_WITH_LIVE_PAGES' if count else 'NATIVE_ONLY')


def recache(doc, numbers):
    """Update PaperFit's own result runs only. Reject manually edited structures."""
    toc=rows(doc)
    check(len(toc)==len(numbers) and toc,'No matching TOC')
    cached=['\t' in p.text for p in toc]
    if not any(cached):
        return cache(doc,numbers)
    check(all(cached),'Mixed TOC cache')
    if any(p._p.xpath('.//w:instrText[contains(.,"PAGEREF")]') for p in toc):
        results=toc_fields.bind(doc,toc,_toc_targets(doc,toc))
        for result,n in zip(results,numbers):
            result.text=str(n)
        return len(results)
    for p in toc:
        # Early versions used one tab and one static number after the label.
        check(re.fullmatch(r'[^\t]+\t\d+',p.text) and not p._p.xpath('./w:hyperlink|./w:fldSimple'),
              'Unrecognized TOC result')
        tab=p._p.xpath('./w:r/w:tab')
        result=p._p.xpath('./w:r/w:t')[-1]
        check(len(tab)==1 and tab[0].getparent() is result.getparent() and
              list(result.getparent())==[tab[0],result],'Unexpected TOC page cache')
        p._p.remove(result.getparent())
    return cache(doc,numbers)


def locate_front(pages, label):
    text = key(label)
    if len(text) <= 16:
        return locate(pages,label)
    hits = [i for i,page in enumerate(pages)
            if any(line.startswith(text[:16]) for line in page)]
    check(len(hits)==1,'Ambiguous or missing inline heading')
    return hits[0]


def compare(ref,doc,source,result):
    src,out = ref.paragraphs,doc.paragraphs
    pairs = [(locate_front(source,src[i].text),locate_front(result,out[j].text))
             for i,j in anchors_for(src,out)]
    check(len(pairs)>=2, 'Insufficient front headings for visual comparison')
    for (a,b),(c,d) in zip(pairs,pairs[1:]):
        check((a==c)==(b==d), 'Rendered front pagination differs; review overflow')
    return [(i+1,j+1) for i,j in pairs]


def table_style(ref, doc):
    """Transfer only explicit uniform three-rule edges, never cell contents."""
    def body_tables(d):
        last = d._element.body.xpath('./w:p[w:pPr/w:sectPr]')
        return [t for t in d.tables if last and last[-1] in t._tbl.itersiblings(preceding=True)]

    examples = body_tables(ref)
    if len(examples)!=1:
        return 0
    source = examples[0]
    if len(source.rows)<2 or source._tbl.xpath('.//w:gridSpan|.//w:vMerge|.//w:tblBorders'):
        return 0
    def edge(row, side):
        edges = row._tr.xpath('./w:tc/w:tcPr/w:tcBorders/w:'+side)
        if len(edges)!=len(source.columns) or any(e.attrib!=edges[0].attrib for e in edges):
            return None
        if edges[0].get(q('val'))=='single':
            return edges[0]
    top = edge(source.rows[0],'top')
    middle = edge(source.rows[0],'bottom')
    bottom = edge(source.rows[-1],'bottom')
    fonts = {r.get(q('eastAsia')) for r in source.rows[0]._tr.xpath('.//w:rFonts')}
    if any(e is None for e in (top,middle,bottom)) or len(fonts)!=1 or None in fonts:
        return 0
    if len(source._tbl.xpath('.//w:tcBorders/*'))!=3*len(source.columns):
        return 0
    changed = 0
    for t in body_tables(doc):
        if len(t.columns)!=len(source.columns) or len(t.rows)<2 or t._tbl.xpath('.//w:gridSpan|.//w:vMerge'):
            continue
        borders=t._tbl.xpath('./w:tblPr/w:tblBorders')
        if len(borders)!=1 or not t.rows[0]._tr.xpath('./w:trPr/w:tblHeader'):
            continue
        for e in (top,bottom):
            current=borders[0].find(e.tag)
            if current is not None:
                borders[0].replace(current,border_copy(e))
        for c in t.rows[0].cells:
            for e in c._tc.xpath('./w:tcPr/w:tcBorders/w:bottom'):
                e.getparent().replace(e,border_copy(middle))
            for p in c.paragraphs:
                for r in p.runs:
                    r._r.get_or_add_rPr().get_or_add_rFonts().set(q('eastAsia'),next(iter(fonts)))
        changed+=1
    return changed


def contact_sheet(paths, target):
    """Compare local PDF pages by index, with insertion/deletion visible in each column."""
    from PIL import Image, ImageDraw
    from io import BytesIO
    limit=8
    img=Image.new('RGB',(450*len(paths),460*min(limit,max(n for pdf,n in paths))),'#e2e6eb')
    draw=ImageDraw.Draw(img)
    for col,(pdf,n) in enumerate(paths):
        for page in range(1,min(n,limit)+1):
            data=subprocess.run(['pdftoppm','-scale-to','410','-singlefile','-f',str(page),
                                 '-l',str(page),'-png',str(pdf)],capture_output=True,
                                check=True,timeout=30).stdout
            tile=Image.open(BytesIO(data))
            x,y=450*col,460*(page-1)
            draw.text((x+70,y+10),('Template' if not col and len(paths)>1 else 'Output')+f'   {page} / {n}',fill='#253247')
            img.paste(tile,(x+(450-tile.width)//2,y+32))
    img.save(target)


def align(reference,source,out,scheme='keep',preview=False,sheet=None,*,reconstructed=False):
    if sheet:
        check(preview and sheet.suffix.lower()=='.png' and not sheet.exists()
              and sheet.parent.resolve()==out.parent.resolve(),'Use a new adjacent PNG with --preview')
    check(out.suffix.lower()=='.docx' and not out.exists(),'New DOCX output required')
    gate(source)
    ref,doc=passive_reference(reference),Document(source)
    reference_issue=None
    try:
        gate(reference)
    except ValueError as exc:
        reference_issue=str(exc)
    changed_tables=table_style(ref,doc)
    if reconstructed:
        reference_issue='Semantic reconstruction uses independent front sections'
    changes={'independent_sections':True} if reconstructed else layout(ref,doc)
    spec=numbering(doc,scheme)
    report=dict(status='PASS',tables_styled=changed_tables,front_breaks=changes,numbering=scheme,desktop_word='NOT_RUN',
                visual='NOT_RUN',toc='UPDATE_REQUIRED' if rows(doc) else 'NOT_REQUESTED')
    report.update(review_required='review_spacers' in changes or bool(reference_issue),
                  reference_mode='XML_ONLY' if reference_issue else 'RENDER_ELIGIBLE',
                  reference_render_block=reference_issue)
    if sheet:
        report['sheet_mode']='OUTPUT_ONLY' if reference_issue else 'SIDE_BY_SIDE'
    with tempfile.TemporaryDirectory(dir=out.parent.resolve()) as td:
        path=Path(td)/'candidate.docx'
        doc.save(path)
        if preview:
            if not reference_issue:
                src_pdf,src_pages=render(reference,td)
            gate(path)
            first_pdf,pages=render(path,td)
            if rows(doc):
                numbers=page_map(doc,pages)
                if cache(doc,numbers):
                    toc_fields.request_refresh(doc.settings.element)
                doc.save(path)
                gate(path)
                pdf,final=render(path,td)
                check(page_map(doc,final)==numbers,'Pagination changed during TOC refresh')
                report.update(toc='LIBREOFFICE_CACHE',pages=numbers)
            else:
                pdf,final=first_pdf,pages
            if reference_issue:
                report.update(visual='OUTPUT_ONLY',reference_comparison='NOT_RUN')
            else:
                report.update(front_pages=compare(ref,doc,src_pages,final),visual='FRONT_PAGINATION_ONLY')
        gate(path)
        crossref_gate.require_complete(path)
        if spec:
            r=sx.Reference(path)
            check(ts.numbering_audit(r,r.ps,spec,scheme),'Native list validation failed')
        if sheet:
            image=Path(td)/'preview.png'
            tiles=[(pdf,len(final))]
            if not reference_issue:
                tiles.insert(0,(src_pdf,len(src_pages)))
            contact_sheet(tiles,image)
            os.link(image,sheet)
        os.link(path,out)
    return report
