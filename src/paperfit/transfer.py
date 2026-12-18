"""Template-driven typography and a non-rendering route for complex manuscripts."""
from collections import Counter
from pathlib import Path
import os
import re
import tempfile

from . import written, style_extraction as sx, thesis_structure as ts, reformat, crossref_gate

q,check = sx.q,ts.check


def story_samples(ref, section):
    """Follow the effective default relationship, ignoring first/even variants."""
    rels = {e.get('Id'):e for e in sx.xml(ref.pkg['word/_rels/document.xml.rels'])}
    for role in ('header','footer'):
        refs = [node for se,_ in ref.section_blocks()[:section]
                for node in se.findall(q(role+'Reference')) if node.get(q('type'))=='default']
        if not refs:
            continue
        rel = rels.get(refs[-1].get('{'+sx.R+'}id'))
        if rel is None or rel.get('TargetMode','Internal')!='Internal':
            continue
        target = rel.get('Target','').removeprefix('/word/')
        if not re.fullmatch(role+r'\d+\.xml',target) or 'word/'+target not in ref.pkg:
            continue
        root = sx.xml(ref.pkg['word/'+target])
        candidates = []
        for i,p in written.paragraphs(root):
            text = ''.join(x.text or '' for x in written.owned(p,'t')).strip()
            field = ''.join(x.text or '' for x in written.owned(p,'instrText'))
            field += ' '.join(x.get(q('instr'),'') for x in written.owned(p,'fldSimple'))
            page = bool(re.search(r'\bPAGE\b',field,re.I))
            if text or field:
                containers = [sx.local(a.tag) for a in p.iterancestors()
                              if a.tag in (q('tbl'),q('sdtContent'),q('txbxContent'))]
                candidates.append((page if role=='footer' else not page,i,p,containers))
        for _,i,p,containers in sorted(candidates,key=lambda x:not x[0]):
            yield role,p,dict(part=role,paragraph=i,containers=containers)
    seen = set()
    for i,p in enumerate(ref.doc.iter(q('p'))):
        m = re.fullmatch(r'(?:toc|目录)\s*([123])',ref.name(ref.sid(p)),re.I)
        if m and m[1] not in seen and sx.txt(p).strip():
            seen.add(m[1])
            yield 'toc'+m[1],p,dict(part='document',paragraph=i)


    # A defined but unused named style is weaker evidence than a live story.
    aliases = {'header':'header','页眉':'header','footer':'footer','页脚':'footer'}
    for sid in ref.st:
        name = re.sub(r'\s+','',ref.name(sid)).casefold()
        role = aliases.get(name)
        if re.fullmatch(r'(toc|目录)[123]',name):
            role = 'toc'+name[-1]
        if role:
            paragraph = sx.elt('p')
            props = sx.elt('pPr')
            props.append(sx.elt('pStyle',{'val':sid}))
            paragraph.append(props)
            yield role,paragraph,dict(part='styles',defined_only=True)


def learn_stories(ref,section,styles,apply):
    result = {}
    for role,p,pos in story_samples(ref,section):
        if role in result:
            continue
        pp,rr = ref.effective(ref.sid(p))
        pp = sx.merge(pp,sx.props(sx.child(p,'pPr'),sx.P_ATTR))
        runs = [r for r in written.owned(p,'r') if any((t.text or '').strip() for t in r.findall(q('t')))]
        if runs:
            r = max(runs,key=lambda x:sum(len(t.text or '') for t in x.findall(q('t'))))
            rr = sx.merge(rr,sx.props(sx.child(r,'rPr'),sx.R_ATTR))
        rr = ref.resolve_fonts(rr,[])
        fonts = rr.get('rFonts',{})
        size = rr.get('sz',{}).get('val','')
        if not (fonts.get('ascii') and fonts.get('eastAsia') and size.isdigit() and 12<=int(size)<=144):
            continue
        rr['b'] = dict(val='1' if 'b' in rr and rr['b'].get('val','1') not in ('0','false','off') else '0')
        apply(styles[role],dict(p=pp,r=rr))
        result[role] = dict(pos,properties=[k for k,v in styles[role]['evidence'].items() if v=='sample'])
    return result


def inventory(ref):
    counts = Counter(sx.local(e.tag) for e in ref.doc.iter() if isinstance(e.tag,str))
    result = {k:counts[k] for k in ('drawing','pict','oMath','OLEObject','tbl','vMerge','gridSpan','bookmarkStart')}
    fields = [e.text or '' for e in ref.doc.iter(q('instrText'))]
    fields.extend(e.get(q('instr'),'') for e in ref.doc.iter(q('fldSimple')))
    result['reference_fields'] = sum(bool(re.match(r'\s*(?:REF|PAGEREF)\b',f,re.I)) for f in fields)
    return result


def preserve(args):
    """Never invoke an office application on the input or activate embedded objects."""
    from . import auto_fit,auto_cover,align
    check(args.source.suffix.lower()=='.docx' and args.out.suffix.lower()=='.docx' and
          not args.out.exists(),'New DOCX output required')
    check(not (args.preview or args.sheet or args.fields or args.approved_image),
          'Preservation mode does not rebuild covers or render documents')
    review=auto_fit.cli_json(getattr(args,'rules',None))
    if isinstance(review,dict) and 'structure' in review:
        from . import hybrid_plan
        item,_=hybrid_plan.infer(args.reference,review)
    else:
        _,section = auto_cover.region(align.passive_reference(args.reference))
        item,_ = auto_fit.infer(args.reference,section,review)
    original = reformat.load(args.source)
    digest = sx.digest(args.source.read_bytes())
    before = inventory(original)
    with tempfile.TemporaryDirectory(dir=args.out.parent) as td:
        path = Path(td)/'candidate.docx'
        audit = crossref_gate.audit(args.source)
        result = reformat.apply(args.source,item['profile'],path)
        check(result['source_sha256']==digest and inventory(reformat.load(path))==before,
              'Original changed or object inventory mismatch')
        after = crossref_gate.audit(path)
        for key in ('status','issues','static_tokens'):
            check(audit.get(key)==after.get(key),'Cross-reference audit changed')
        check(sum(result['roles_formatted'].values()),'No applicable typography samples')
        result.update(output=str(args.out),objects=before,review_required=True,
                      written_scope='observed body and heading samples only',
                      reference_sha256=item['profile']['source_sha256'],
                      crossrefs=after['status'],static_tokens=len(after.get('static_tokens',[])),
                      crossref_issues=len(after.get('issues',[])),visual='NOT_RUN',mode='preserve',
                      status='REVIEW_REQUIRED' if after['status']!='PASS' else 'PASS')
        os.link(path,args.out)
    return result


def inner_region(view, outer):
    """Require an independent title page with identity fields and a title slot."""
    from . import auto_cover as c
    from docx.text.paragraph import Paragraph
    blocks = list(view._element.body)
    def has_title(nodes):
        return any(c.KIND.fullmatch(c.text(p)) for b in nodes for p in c.lines(b))
    group = []
    for b in blocks[blocks.index(outer[-1])+1:]:
        if b.tag not in (q('p'),q('tbl')):
            continue
        t = ''.join(c.text(p) for p in c.lines(b))
        if re.search('任务书|授权书|承诺书|声明|摘要|开题报告|书脊',t):
            break
        if b.xpath('./w:pPr/w:pageBreakBefore[not(@w:val="0")]') and group:
            if has_title(group):
                break
            group = []
        group.append(b)
        if b.xpath('.//w:sectPr|.//w:br[@w:type="page"]'):
            if has_title(group):
                break
            group = []
    strings = [c.text(p) for b in group for p in c.lines(b)]
    if not any(c.KIND.fullmatch(t) for t in strings):
        return []
    if not ('指导' in ''.join(strings) and re.search('姓名|作者|学生', ''.join(strings))):
        return []
    for b in group:
        if b.tag==q('p') and not c.text(b) and (Paragraph(b,view._body).style.name or '').casefold() in ('title','标题'):
            b.set('empty-title','1')
    if not any('题目' in t or '标题' in t for t in strings) and not any(b.get('empty-title') for b in group):
        return []
    return group


def insert_inner(doc,group,values):
    from . import auto_cover as c
    from docx import Document
    from docx.text.paragraph import Paragraph
    # Reuse the same field/table renderer in a detached document. No source drawings.
    temp = Document()
    temp.styles.add_style('PFPlancover_title',1)
    temp.add_paragraph('slot','PFPlancover_title')
    temp.add_section()
    result = c.insert(temp,group,[],values,[])
    cut = doc._element.body.xpath('./w:p[w:pPr/w:sectPr]')[0]
    first = True
    for node in list(temp._element.body):
        if node.xpath('./w:pPr/w:sectPr'):
            break
        if first:
            anchor = node
            if node.tag!=q('p'):
                from docx.oxml import OxmlElement
                anchor = OxmlElement('w:p')
                cut.addprevious(anchor)
            Paragraph(anchor,doc._body).paragraph_format.page_break_before = True
            first = False
        cut.addprevious(node)
    result['graphic_blocks_skipped'] = sum(bool(b.xpath('.//w:drawing|.//w:pict')) for b in group)
    return result


def declaration_layout(view,doc,items):
    from . import align,draft,auto_cover as c
    ps = view.paragraphs
    hits = []
    end = len(ps)
    for i,p in enumerate(ps):
        t = align.key(p.text)
        if re.match(r'^(?:【|\[)?摘要',t):
            end = i
            break
        if draft.declaration_title(re.sub(r'[（(][^（）()]{0,50}[）)]$','',t)):
            hits.append(i)
    targets = [p for p in doc.paragraphs if p.style.style_id=='PFPlandeclaration_heading']
    check(len(targets)==len(items),'Missing declaration heading')
    offsets = list(range(len(items)))
    if not items or len(hits)!=len(items):
        return offsets
    def kind(t):
        return 'permission' if re.search('授权|知识产权',t) else 'statement'
    if [kind(ps[i].text) for i in hits]!=[kind(x['title']) for x in items]:
        return offsets
    def signature(text):
        return bool(re.search('签字|签名|签章',text))
    for j,(index,p) in enumerate(zip(hits,targets)):
        if j:
            separate = align.boundary(ps,hits[j-1],index)!='flow'
            offsets[j] = offsets[j-1]+int(separate)
            p.paragraph_format.page_break_before = separate
        # Direct passive typography only. Do not import signatures or sample wording.
        limit = hits[j+1] if j+1<len(hits) else end
        body = [x for x in ps[index+1:limit] if x.text.strip()]
        targets_body = list(p._p.itersiblings())[:len(items[j]['paragraphs'])]
        pairs = [(ps[index],p._p)]
        for target in targets_body:
            if target.tag!=q('p'):
                continue
            text = ''.join(target.xpath('./w:r/w:t/text()'))
            sample = next((x for x in body if signature(x.text)==signature(text)),None)
            if sample is not None:
                pairs.append((sample,target))
        for source,dest in pairs:
            props = source._p.find(q('pPr'))
            for attr in ('jc','spacing','ind'):
                part = sx.child(props,attr)
                if part is not None:
                    if attr=='spacing' and part.get(q('lineRule'))=='exact':
                        # Keep the generated minimum-line safeguard.
                        continue
                    sx.set_ordered(dest.get_or_add_pPr(),c.clean(part))
    return offsets
