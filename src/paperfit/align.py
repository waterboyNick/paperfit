"""Local plan/2 post-build pass. Never import reference prose or resources."""
from copy import deepcopy
from pathlib import Path
import os
import re
import subprocess
import tempfile

from docx import Document
from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER

from . import style_extraction as sx, thesis_structure as ts, crossref_gate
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


def layout(ref, doc):
    src, out = ref.paragraphs, doc.paragraphs
    anchors = []
    for role in ('abstract_heading', 'abstract_en_heading', 'toc_heading'):
        targets = [i for i,p in enumerate(out) if p.style.style_id == 'PFPlan'+role]
        if not targets:
            continue
        check(len(targets)==1, 'Ambiguous generated front heading')
        j = targets[0]
        matches = [i for i,p in enumerate(src) if key(p.text)==key(out[j].text) and key(p.text)]
        check(len(matches)==1, 'Review missing or ambiguous reference heading: '+role)
        anchors.append((matches[0], j))
    check(anchors,'No separate front headings available to align')
    changes = []
    for (a,i),(b,j) in zip(anchors,anchors[1:]):
        check(a<b and i<j, 'Front heading order differs')
        mode = boundary(src,a,b)
        changes.append(mode)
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
            sx.set_ordered(dest[0]._p.get_or_add_pPr(),deepcopy(border))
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


def render(path, root):
    folder = Path(tempfile.mkdtemp(dir=root))
    def command(args):
        return subprocess.run(args,check=True,capture_output=True,timeout=90).stdout
    command(['soffice','-env:UserInstallation='+(folder/'profile').as_uri(),
             '--headless','--convert-to','pdf','--outdir',str(folder),str(path.resolve())])
    pdf = folder/(path.stem+'.pdf')
    pages = command(['pdftotext','-enc','UTF-8','-layout',str(pdf),'-']).decode().split('\f')
    if not pages[-1].strip():
        pages.pop()
    return pdf,[[key(line) for line in p.splitlines() if key(line)] for p in pages]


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


def cache(doc, numbers):
    toc = rows(doc)
    check(len(toc)==len(numbers) and len([n for n in doc._element.iter(q('instrText'))
          if (n.text or '').strip().startswith('TOC ')])==1, 'Expected one generated TOC')
    for p,n in zip(toc,numbers):
        check('\t' not in p.text and not p._p.xpath('.//w:hyperlink'), 'TOC already refreshed')
        sec = next(s for s in doc.sections if s._sectPr is p._p.xpath('following::w:sectPr')[0])
        width = sec.page_width-sec.left_margin-sec.right_margin-(sec.gutter or 0)
        tabs=p.paragraph_format.tab_stops
        tabs.clear_all()
        tabs.add_tab_stop(width,WD_TAB_ALIGNMENT.RIGHT,WD_TAB_LEADER.DOTS)
        end = p._p.xpath('./w:r[w:fldChar[@w:fldCharType="end"]]')
        run = p.add_run('\t'+str(n))
        if end:
            end[0].addprevious(run._r)


def compare(doc,source,result):
    pairs=[]
    for p in doc.paragraphs:
        if p.style.style_id in ('PFPlanabstract_heading','PFPlanabstract_en_heading','PFPlantoc_heading'):
            pairs.append((locate(source,p.text),locate(result,p.text)))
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
                borders[0].replace(current,deepcopy(e))
        for c in t.rows[0].cells:
            for e in c._tc.xpath('./w:tcPr/w:tcBorders/w:bottom'):
                e.getparent().replace(e,deepcopy(middle))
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
    img=Image.new('RGB',(900,460*min(limit,max(n for pdf,n in paths))),'#e2e6eb')
    draw=ImageDraw.Draw(img)
    for col,(pdf,n) in enumerate(paths):
        for page in range(1,min(n,limit)+1):
            data=subprocess.run(['pdftoppm','-scale-to','410','-singlefile','-f',str(page),
                                 '-l',str(page),'-png',str(pdf)],capture_output=True,
                                check=True,timeout=30).stdout
            tile=Image.open(BytesIO(data))
            x,y=450*col,460*(page-1)
            draw.text((x+70,y+10),('Template' if not col else 'Output')+f'   {page} / {n}',fill='#253247')
            img.paste(tile,(x+(450-tile.width)//2,y+32))
    img.save(target)


def align(reference,source,out,scheme='keep',preview=False,sheet=None):
    if sheet:
        check(preview and sheet.suffix.lower()=='.png' and not sheet.exists()
              and sheet.parent.resolve()==out.parent.resolve(),'Use a new adjacent PNG with --preview')
    check(out.suffix.lower()=='.docx' and not out.exists(),'New DOCX output required')
    for path in (source,reference):
        gate(path)
    ref,doc=Document(reference),Document(source)
    changed_tables=table_style(ref,doc)
    changes=layout(ref,doc)
    spec=numbering(doc,scheme)
    report=dict(status='PASS',tables_styled=changed_tables,front_breaks=changes,numbering=scheme,desktop_word='NOT_RUN',
                visual='NOT_RUN',toc='UPDATE_REQUIRED' if rows(doc) else 'NOT_REQUESTED')
    with tempfile.TemporaryDirectory(dir=out.parent.resolve()) as td:
        path=Path(td)/'candidate.docx'
        doc.save(path)
        if preview:
            src_pdf,src_pages=render(reference,td)
            first_pdf,pages=render(path,td)
            if rows(doc):
                numbers=page_map(doc,pages)
                cache(doc,numbers)
                doc.save(path)
                pdf,final=render(path,td)
                check(page_map(doc,final)==numbers,'Pagination changed during TOC refresh')
                report.update(toc='LIBREOFFICE_CACHE',pages=numbers)
            else:
                pdf,final=first_pdf,pages
            report.update(
                          front_pages=compare(doc,src_pages,final),visual='FRONT_PAGINATION_ONLY')
        gate(path)
        crossref_gate.require_complete(path)
        if spec:
            r=sx.Reference(path)
            check(ts.numbering_audit(r,r.ps,spec,scheme),'Native list validation failed')
        if sheet:
            image=Path(td)/'preview.png'
            contact_sheet([(src_pdf,len(src_pages)),(pdf,len(final))],image)
            os.link(image,sheet)
        os.link(path,out)
    return report
