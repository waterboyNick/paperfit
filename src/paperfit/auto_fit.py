"""Ephemeral, unreviewed thesis candidates from local structure and typography."""
import json
from copy import deepcopy
import os
import re
import tempfile
from pathlib import Path

from docx import Document

from . import written, transfer, align, role_learning as rl, style_extraction as sx, templates
from . import thesis_plan as tp, thesis_structure as ts

q, check = sx.q, ts.check


def defaults():
    result = {}
    for role in tp.ROLES:
        heading = role.endswith('_heading')
        size = 15 if heading else 9 if role == 'footer' else 11 if role == 'abstract_en_body' else 12
        values = dict(east_asia_font='黑体' if heading else '宋体', latin_font='Times New Roman',
                      font_pt=size, bold=False, align='center' if heading or role=='footer' else 'left',
                      first_line_chars=0, left_indent_chars=0, right_indent_chars=0,
                      line_spacing=dict(mode='multiple', value=1.5), before_pt=0, after_pt=18 if heading else 0)
        result[role] = dict(values=values, evidence=dict.fromkeys(values,'default'))
    return result


def front_style(entry, item):
    pp, rr = item['p'], item['r']
    values = dict(east_asia_font=rr['rFonts']['eastAsia'], latin_font=rr['rFonts']['ascii'],
                  font_pt=int(rr['sz']['val'])/2, bold=rr['b']['val']=='1')
    if 'jc' in pp:
        values['align'] = pp['jc'].get('val')
    spacing = pp.get('spacing',{})
    for attr in ('before','after'):
        if attr in spacing:
            values[attr+'_pt'] = int(spacing[attr])/20
    if 'line' not in spacing:
        # No direct or inherited line setting in this reference paragraph.
        entry['values']['line_spacing'] = dict(mode='multiple',value=1.0)
    if 'line' in spacing and spacing.get('lineRule','auto') in ('auto','exact'):
        exact = spacing.get('lineRule')=='exact'
        values['line_spacing'] = dict(mode='exact_pt' if exact else 'multiple',
                                      value=int(spacing['line'])/(20 if exact else 240))
    ind = pp.get('ind',{})
    if 'firstLineChars' in ind:
        values['first_line_chars'] = int(ind['firstLineChars'])/100
    elif 'firstLine' in ind:
        values['first_line_chars'] = round(int(ind['firstLine'])/(20*values['font_pt']),2)
    for side in ('left','right'):
        if side+'Chars' in ind:
            values[side+'_indent_chars'] = int(ind[side+'Chars'])/100
        elif side in ind:
            values[side+'_indent_chars'] = round(int(ind[side])/(20*values['font_pt']),2)
    for k,v in values.items():
        proposal = dict(values={**entry['values'],k:v}, evidence={**entry['evidence'],k:'sample'})
        try:
            tp.format_role(proposal)
        except ValueError:
            continue
        entry.update(proposal)


def numbering_policy(ref, candidates):
    """Choose only fixed list definitions. Never transplant reference list XML."""
    evidence = set()
    lower = {i:set() for i in range(2,5)}
    def observe(i,pair):
        if pair==ts.SCHEMES['decimal4'][i-1]:
            lower[i].add('decimal')
        elif pair==ts.SCHEMES['chinese4'][i-1]:
            lower[i].add('parenthesized' if i==4 else 'chinese_list')
        else:
            lower[i].add('unsupported')
    for _,_,p in candidates:
        text = sx.txt(p).strip()
        if not text or ref.name(ref.sid(p)).lower().startswith(('toc','目录')):
            continue
        if re.match(r'^(参考文献|致谢|附录)',align.key(text)):
            break
        depth = heading(ref,p)
        if not depth or p.findall('.//'+q('tab')):
            continue
        nid,level,abstract = ref.num_info(p)
        if depth>1:
            if nid and abstract is not None:
                for lvl in abstract.findall(q('lvl')):
                    if lvl.get(q('ilvl'))==str(depth-1):
                        observe(depth,(sx.val(lvl,'numFmt'),sx.val(lvl,'lvlText')))
            elif re.match(r'^\d+(?:\.\d+){'+str(depth-1)+r'}(?![.\d])',text):
                lower[depth].add('decimal')
            elif re.match(r'^（\d+）',text) and depth==4:
                lower[4].add('parenthesized')
            elif (depth==2 and re.match(r'^（[一二三四五六七八九十]+）',text)) or (
                    depth==3 and re.match(r'^\d+\.(?!\d)',text)):
                lower[depth].add('chinese_list')
            continue
        if nid:
            lvl = next((x for x in abstract.findall(q('lvl')) if x.get(q('ilvl'))=='0'),None) if abstract is not None else None
            if level==0 and lvl is not None:
                fmt = sx.val(lvl,'numFmt')
                if fmt=='chineseCountingThousand':
                    fmt='chineseCounting'
                pair = (fmt,sx.val(lvl,'lvlText'))
                evidence.add(next((k for k in ('chapter3','chapter_cn3','comma3','decimal3','chinese4')
                                   if ts.SCHEMES[k][0]==pair),'unsupported'))
                for sub in abstract.findall(q('lvl')):
                    if sub.get(q('ilvl')) in ('1','2','3'):
                        observe(int(sub.get(q('ilvl')))+1,(sx.val(sub,'numFmt'),sx.val(sub,'lvlText')))
        elif re.match(r'^[一二三四五六七八九十]+、',text):
            evidence.add('chinese4')
        elif re.match(r'^第\s*\d+\s*章',text):
            evidence.add('chapter3')
        elif re.match(r'^第\s*[一二三四五六七八九十百]+\s*章',text):
            evidence.add('chapter_cn3')
        elif re.match(r'^\d+、',text):
            evidence.add('comma3')
        elif re.match(r'^\d+\s+\D',text):
            evidence.add('decimal3')
    matched = len(evidence)==1 and 'unsupported' not in evidence
    scheme = next(iter(evidence)) if matched else 'decimal3'
    if scheme=='chinese4' and not any(lower[i]=={'chinese_list'} for i in (2,3)):
        scheme,matched = 'decimal3',False
    if scheme.endswith('3') and lower[4] in ({'parenthesized'},{'decimal'}):
        scheme = scheme[:-1]+'4'+('_paren' if lower[4]=={'parenthesized'} else '')
    levels = {}
    for i,seen in lower.items():
        expected = ('parenthesized' if i==4 and (scheme.endswith('_paren') or scheme=='chinese4')
                    else 'chinese_list' if scheme=='chinese4' else 'decimal')
        levels[str(i)] = dict(evidence=sorted(seen),source='sample' if seen=={expected}
                               else 'review' if seen else 'default')
    return dict(scheme=scheme,source='level_one' if matched else 'default',
                candidates=sorted(evidence),levels=levels)


def heading(ref,p):
    text = sx.txt(p).strip()
    if len(text)>80 or re.search(r'[:：].*(?:字号|宋体|黑体|两端)',text):
        return None
    if re.match(r'^第\s*[一二三四五六七八九十百0-9]+\s*章\s+\S',text) and not re.search(r'[。；]$',text):
        return 1
    m = re.match(r'^(\d+(?:\.\d+){0,3})\s+[^\d]',text)
    if m:
        return m[1].count('.')+1
    m = re.match(r'^(?:[（(][一二三四五六七八九]+[）)])?([一二三四])级标题',text)
    if m:
        return '一二三四'.index(m[1])+1
    if (sx.val(sx.child(p,'pPr'),'outlineLvl')=='3' or
            re.fullmatch(r'(?:heading|标题)\s*4',ref.name(ref.sid(p)),re.I)):
        return 4
    return ref.heading_level(p)


def select_run(runs,choices,role):
    """A long font note can dwarf the actual heading. Prefer text before it."""
    if 'heading' in role:
        words = []
        for j in choices:
            raw = sx.txt(runs[j]).strip()
            label = re.split(r'[（(](?![一二三四五六七八九]+[）)])',raw,1)[0]
            if not re.match(r'^空[一二三四0-9]+格',label) and re.search('[A-Za-z一-鿿]',label):
                words.append((len(label),-j))
            if label!=raw and words:
                break
        if words:
            return -max(words)[1]
    return max(choices,key=lambda n:len(sx.txt(runs[n]).strip()))


def infer(path,cover_section,review=None):
    ref,sha = rl.reference(path)
    view = align.passive_reference(path)
    marker = Document()
    zones = ('abstract','abstract_en','toc')
    for role,title in zip(zones,('摘要','Abstract','目录')):
        marker.styles.add_style('PFPlan'+role+'_heading',1)
        marker.add_paragraph(title,'PFPlan'+role+'_heading')
    ps = view.paragraphs
    starts = [i for i,_ in align.anchors_for(ps,marker.paragraphs)]
    sections = ref.section_blocks()
    nodes = {p:(i,j) for i,(_,blocks) in enumerate(sections,1) for j,p in enumerate(blocks)}
    # Relate the flattened content-control view to original body blocks by section
    # and ordered text. Never select TOC cache lines as body samples.
    sections_at = []
    sec = 1
    for p in ps:
        sections_at.append(sec)
        if p._p.xpath('./w:pPr/w:sectPr'):
            sec += 1
    indices = {z:sections_at[i] for z,i in zip(zones,starts)}
    indices['declaration'] = indices['cover'] = cover_section
    styles = defaults()
    positions = {}
    modes = {}
    rows = list(rl.rows(ref))

    def pick(p,role):
        runs = p.findall(q('r'))
        choices = [j for j,r in enumerate(runs) if rl.simple_run(r)]
        if not choices:
            return None
        j = select_run(runs,choices,role)
        try:
            sample_p = deepcopy(p)
            for mark in list(sample_p):
                if mark.tag in (q('commentRangeStart'),q('commentRangeEnd')):
                    sample_p.remove(mark)
            item,_ = rl.sample(ref,sample_p,dict(runs=[j]),role)
        except ValueError:
            return None
        i,b = nodes[p]
        positions[role] = dict(section=i,block=b,run=j)
        return item

    # Only learn typography from the gap between outer cover and abstract.
    from . import auto_cover, draft
    group,_ = auto_cover.region(view)
    blocks = list(view._element.body)
    gap = blocks[blocks.index(group[-1])+1:blocks.index(ps[starts[0]]._p)]
    texts = [align.key(''.join(x.text or '' for x in b.iter(q('t')))) for b in gap]
    def is_declaration(t):
        # Allow trailing template directions without changing manuscript text.
        title = re.sub(r'[（(][^（）()]{0,36}(?:打印|字号|居中|加粗)[^（）()]{0,20}[）)]$','',t)
        return draft.declaration_title(title)

    front = dict(nonempty_blocks=sum(bool(t) for t in texts),
                 declaration_candidates=sum(is_declaration(t) for t in texts),
                 possible_inner_cover=any(auto_cover.KIND.fullmatch(t) or
                    ('姓名' in t and '指导' in t) for t in texts),
                 source_text_copied=False)
    for t in texts:
        if not is_declaration(t):
            continue
        hits = [k for k,(s,b,p) in enumerate(rows) if s<=indices['abstract'] and align.key(sx.txt(p))==t]
        if len(hits)!=1:
            continue
        k = hits[0]
        sec,_,p = rows[k]
        item = pick(p,'declaration_heading')
        if not item:
            continue
        indices['declaration'] = sec
        front_style(styles['declaration_heading'],item)
        if k+1<len(rows):
            s,_,body = rows[k+1]
            line = align.key(sx.txt(body))
            if s==sec and line in texts and len(line)>=12 and not is_declaration(line):
                item = pick(body,'declaration_body')
                if item:
                    front_style(styles['declaration_body'],item)
        break

    for z,i in zip(zones,starts):
        label = align.key(ps[i].text)
        inline = label.startswith(('[','【')) or bool(re.match(r'^(摘要|abstract)(?:[（(].*?[）)])?[:：]',label))
        if z!='toc':
            modes[z] = 'bracket_inline' if inline else 'separate'
        matches = [k for k,(s,b,p) in enumerate(rows) if s==indices[z] and
                   align.key(''.join(p.xpath('./w:r/w:t/text()',namespaces=sx.NS)))==label]
        if not matches:
            continue
        k = matches[0]
        if not inline:
            item = pick(rows[k][2],z+'_heading')
            if item:
                front_style(styles[z+'_heading'],item)
        if z=='toc':
            continue
        first = k+int(not inline)
        for s,b,p in rows[first:first+5]:
            text = ''.join(p.xpath('./w:r/w:t/text()',namespaces=sx.NS)).strip()
            if s!=indices[z] or not inline and re.match(r'^(?:关键词|key\s*words|abstract|目录)',text,re.I):
                break
            if '删除本提示' in text or '使用后删除' in text:
                continue
            if not inline and (len(text)<4 or re.search(r'^(?:[（(]?空一行|空\d|标题与|上空|下空|author:)',text,re.I)):
                continue
            item = pick(p,z+'_body')
            if item:
                front_style(styles[z+'_body'],item)
                break

    toc = starts[-1]
    floor = indices['toc']
    # Prefer the next section, but also support a single section with a TOC.
    if floor<len(sections):
        floor += 1
        candidates = [(s,b,p) for s,b,p in rows if s>=floor]
    else:
        tail = [p._p for p in ps[toc+1:]]
        count = sum(1 for p in tail if p.xpath('./w:r/w:br[@w:type="page"]'))
        threshold = next((k for k,p in enumerate(tail) if p.xpath('.//w:br[@w:type="page"]')),None)
        if count and threshold is not None:
            tail = tail[threshold+1:]
        texts = {align.key(''.join(p.xpath('./w:r/w:t/text()'))) for p in tail}
        candidates = [(s,b,p) for s,b,p in rows if s==floor and align.key(sx.txt(p)) in texts]
    # A list of figures, symbols or terms may intervene before chapter one.
    front_lists = ('插图和附表清单','图表清单','主要符号注释表','术语表','符号说明')
    if candidates and align.key(sx.txt(candidates[0][2])) in front_lists:
        start = next((j for j,(_,_,p) in enumerate(candidates)
                      if re.match('^第[一1]章',align.key(sx.txt(p)))),None)
        check(start is not None,'Cannot locate first chapter after front lists')
        candidates = candidates[start:]
    policy = numbering_policy(ref,candidates)
    samples = {}
    chapter = next((s for s,b,p in candidates if ref.heading_level(p)==1),None)
    for s,b,p in candidates:
        text = sx.txt(p).strip()
        if re.match(r'^(样式[:：]|示例[:：]|[（(](图|表|注|公式)|设置公式|光标在|资料来源|脚注序号|段落文字格式|引用格式[:：])',text):
            continue
        if re.search(r'[.．…—-]{3,}|^参考文献标注|^论文题目|^（注|^[一二三四]级标题[：:]',text): continue
        if re.match('^(参考文献|致谢|附录)',align.key(text)) and (chapter or 'body' in samples or 'heading1' in samples):
            break
        if ref.name(ref.sid(p)).lower().startswith(('toc','目录')) or '\t' in text or p.find('./'+q('r')+'/'+q('tab')) is not None:
            continue
        level = heading(ref,p)
        if level:
            role = 'heading'+str(level)
        elif len(text)>=12 and not re.search('[一二三四]级标题',text) and not re.match(r'^(?:图|表|说明[：:]|正文[：:]|[①-⑨])',text):
            role = 'body'
        else:
            continue
        if role in samples or role not in rl.ROLES:
            continue
        item = pick(p,role)
        if item:
            samples[role] = item
        if {'body','heading1','heading2','heading3','heading4'} <= samples.keys():
            break
    empty_style = None
    if 'body' not in samples and chapter:
        idx = chapter
        blocks = sections[idx-1][1]
        spaces = [p for p in blocks if p.tag==q('p') and not sx.txt(p).strip() and
                  ref.sid(p)==ref.default and not ref.heading_level(p) and rl.allowed_paragraph(p)]
        if len(spaces)>=3 and len({ref.sid(p) for p in spaces})==1:
            empty_style = ref.role(ref.sid(spaces[0]),[], 'defined_unused',['Empty body style only'])
    check('body' in samples or empty_style,'No reliable body paragraph after TOC')
    indices['body'] = idx if empty_style else positions['body']['section']
    if empty_style:
        samples['body'] = empty_style
    stories = transfer.learn_stories(ref,indices['body'],styles,front_style)
    if 'heading4' in samples and policy['scheme'].endswith('3'):
        policy['scheme'] = policy['scheme'][:-1]+'4'
    profile = ref.extract(indices['body'])
    profile.update(roles=samples,numbering=[],source_sha256=sha,source_default_style='Normal')
    requirements = written.extract(ref,sha,review=review)
    geometry={z:tp.geometry(sections[i-1][0]) for z,i in indices.items()}
    written.apply(requirements,profile,styles,geometry)
    pages = {z:dict(format='upperRoman',start=1 if z=='abstract' else None) for z in zones}
    pages.update(declaration=dict(format='none',start=None),cover=dict(format='none',start=None),body=dict(format='decimal',start=1))
    page_sources = {}
    previous = None
    for zone in zones:
        pn = sx.child(sections[indices[zone]-1][0],'pgNumType')
        fmt = pn.get(q('fmt')) if pn is not None else None
        if fmt in ('upperRoman','lowerRoman','decimal'):
            pages[zone]['format'] = fmt
            page_sources[zone] = fmt
        elif previous:
            pages[zone]['format'] = previous
        if previous and pages[zone]['format']!=previous:
            pages[zone]['start'] = 1
        previous = pages[zone]['format']
    plan = dict(schema=tp.SCHEMA_V2,source_sha256=sha,styles=styles,body_title=False,reference_new_page=False,
                geometry=geometry,
                structure=dict(page_numbers=pages,abstract_modes=modes,heading_numbering=policy['scheme'],cover_table=None))
    tp.validate(plan)
    check(sha==sx.digest(path.read_bytes()),'Reference changed during detection')
    return dict(name='candidate',schema=templates.PLAN_SCHEMA,profile=profile,thesis_plan=plan,
                status='EXTRACTED_REVIEW_REQUIRED'), dict(samples=positions,sections=indices,body_style_only=bool(empty_style),
                written=requirements,story_samples=stories, fallback_roles=sorted((set(rl.ROLES)|set(styles))-positions.keys()-stories.keys()),
                heading_policy=policy,front_matter=front,
                front_number_formats=page_sources,
                default_policy=([policy['scheme']] if policy['source']=='default' else [])+
                    [z+':'+pages[z]['format'] for z in zones if z not in page_sources]+['body:decimal'])


def front_pages(pages, declarations, offsets=None, inner=False):
    offsets = list(range(len(declarations))) if offsets is None else offsets
    start = 1+int(inner)
    abstract = start+(offsets[-1]+1 if offsets else 0)
    if len(pages)<=abstract or '摘要' not in ''.join(pages[abstract]):
        return False
    return all(align.key(d['title']) in ''.join(pages[start+i])
               for i,d in zip(offsets,declarations,strict=True))


def fit(path,spec,out,values,approved=(),preview=False,sheet=None,imported=None,review=None,figure_files=None):
    from . import auto_cover as cover, cli
    check(out.suffix.lower()=='.docx' and not out.exists(),'New DOCX output required')
    if sheet:
        check(preview and sheet.suffix.lower()=='.png' and not sheet.exists() and
              sheet.parent.resolve()==out.parent.resolve(),'Use adjacent new PNG with preview')
    with tempfile.TemporaryDirectory(dir=out.parent.resolve()) as td:
        root = Path(td)
        # Freeze the source used for detection, images and pagination.
        source = root/'reference.docx'
        source.write_bytes(path.read_bytes())
        view = align.passive_reference(source)
        semantic=isinstance(review,dict) and 'structure' in review
        if semantic:
            from . import hybrid_plan
            check(not approved,'Semantic field reconstruction does not import approved artwork')
            inner=None
            item,report=hybrid_plan.infer(source,review)
        else:
            group,sec = cover.region(view)
            inner = transfer.inner_region(view,group)
            item,report = infer(source,sec,review)

        if imported:
            from . import draft
            data,_,equations,expected,stats = imported
            for name,blob in (figure_files or {}).items():
                check(re.fullmatch(r'PFFigure[a-f0-9]{32}\.(png|jpg)',name),'Invalid staged figure name')
                (root/name).write_bytes(blob)
            spec = root/'draft.json'
            spec.write_text(json.dumps(data),encoding='utf-8')
        manuscript = cli.read_json(spec)
        if semantic:
            report['cover']=hybrid_plan.fill_cover(manuscript,values,report)
            spec=root/'structured.json'
            spec.write_text(json.dumps(manuscript),encoding='utf-8')
        if values.get('body_header'):
            manuscript['thesis']['body_header'] = values['body_header']
            spec = root/'with_header.json'
            spec.write_text(json.dumps(manuscript),encoding='utf-8')
        policy = report['heading_policy']
        if any(b['type']=='heading' and b.get('level')==4 for b in manuscript['blocks']) and policy['scheme'].endswith('3'):
            policy['scheme'] = policy['scheme'][:-1]+'4'
            policy['fourth_level'] = 'draft_depth_default'
            item['thesis_plan']['structure']['heading_numbering'] = policy['scheme']
        templates.atomic_json(templates.path_for('candidate',root),item)
        declarations = manuscript['thesis'].get('declarations',[])
        report['front_matter']['manuscript_declarations'] = len(declarations)
        report['body_header_supplied'] = bool(manuscript['thesis'].get('body_header'))
        raw = root/'built.docx'
        cli.build_document(spec,raw,template='candidate',root=root)
        doc = Document(raw)
        if imported:
            draft.restore(doc,equations)
        title = next(p.text for p in doc.paragraphs if p.style.style_id=='PFPlancover_title')
        if not semantic:
            report['cover'] = cover.insert(doc,group,list(cover.graphics(source,group)),dict(values,title=title),approved)
        front = report['front_matter']
        if inner:
            front['inner_cover'] = transfer.insert_inner(doc,inner,dict(values,title=title))
        offsets = transfer.declaration_layout(view,doc,declarations)
        front['declaration_pages'] = [2+int(bool(inner))+x for x in offsets]
        doc.save(raw)
        report['cover']['spacing_compacted'] = False
        if preview:
            align.gate(raw)
            _,pages = align.render(raw,root)
            if not front_pages(pages,declarations,offsets,bool(inner)):
                cover.compact(doc)
                doc.save(raw)
                report['cover']['spacing_compacted'] = True
        final = root/'output.docx'
        image = root/'preview.png' if sheet else None
        report.update(align.align(source,raw,final,'keep',preview,image,reconstructed=semantic))
        check(cli.audit_document(final)['status']=='PASS','Final document audit failed')
        result = Document(final)
        actual = [p.text for p in result.paragraphs if p.style.style_id in
                  ('PFPlandeclaration_heading','PFPlandeclaration_body')]
        check(actual==[t for d in declarations for t in [d['title'],*d['paragraphs']]],
              'Declaration text changed')
        if imported:
            draft.verify(result,data,equations,expected)
            report['draft'] = dict(stats,content_check='PASS',
                                   unused_cover_keys=sorted(set(imported[1])-set(report['cover']['filled'])),
                                   overridden_cover_keys=sorted(k for k,v in imported[1].items() if values.get(k)!=v))
        audit_ref = sx.Reference(final)
        check(ts.numbering_audit(audit_ref,audit_ref.ps,manuscript,report['heading_policy']['scheme']),
              'Native heading list and source manuscript differ')
        report['native_numbering'] = 'PASS'
        from . import rule_audit
        report['written_audit'] = rule_audit.audit(final,report['written']['rules'])
        check(len(result.inline_shapes)>=report['cover']['images'],'Missing approved graphic')
        check(len([p for p in result.paragraphs if p._p.xpath('./w:pPr/w:numPr/w:numId')])==
              len([p for p in doc.paragraphs if p._p.xpath('./w:pPr/w:numPr/w:numId')]),'Numbering changed')
        report.update(review_required=True,source_sha256=item['profile']['source_sha256'],approval='NOT_REVIEWED')
        if preview:
            _,pages = align.render(final,root)
            check(front_pages(pages,declarations,offsets,bool(inner)),'Review cover, declaration or abstract pagination')
            if inner:
                check(all(align.key(v) in ''.join(pages[1]) for v in (title,values['name'],values['advisor'])),
                      'Review inner cover pagination')
            first = ''.join(pages[0])
            check(all(align.key(v) in first for v in (title,values['name'],values['advisor'])),
                  'Cover title, author or advisor not visible on first page')
            report['cover']['first_page_verified'] = True
        if sheet:
            os.link(image,sheet)
        os.link(final,out)
        return report


def inspect(path,graphics_dir=None,review=None):
    from . import auto_cover as cover
    if review is not None:
        from . import hybrid_plan, rich_fit
        item,report=hybrid_plan.infer(path,review)
        try:
            group=rich_fit.cover_blocks(path,review['structure'])
        except ValueError as exc:
            if str(exc)!='No bounded cover':
                raise
            group=[]
            report['cover_warning']='没有定位到完整封面，仅使用初稿提供的字段。'
    else:
        view = align.passive_reference(path)
        group,sec = cover.region(view)
        item,report = infer(path,sec)
        report['front_matter']['inner_cover_supported'] = bool(transfer.inner_region(view,group))
    images = []
    if graphics_dir:
        graphics_dir.mkdir(exist_ok=False)
    for n,h,data in cover.graphics(path,group):
        record = dict(block=n,sha256=h)
        if graphics_dir:
            import io
            from PIL import Image
            with Image.open(io.BytesIO(data)) as im:
                check(im.format in ('PNG','JPEG') and im.width*im.height<=16000000,'Unsupported cover image')
                im.thumbnail((600,240))
                thumb = im.convert('RGBA')
                thumb.info.clear()
                record['preview'] = h+'.png'
                with (graphics_dir/record['preview']).open('xb') as fp:
                    thumb.save(fp,format='PNG')
        images.append(record)
    report.update(status='REVIEW_REQUIRED', source_sha256=item['profile']['source_sha256'],
                  cover_blocks=len(group), graphics=images)
    return report


def cli_json(path):
    return json.loads(path.read_text(encoding='utf-8-sig')) if path else None


def run(args):
    from .auto_cover import KEYS
    if args.cmd=='requirements':
        check(not (getattr(args,'assembly',False) or getattr(args,'previous',None)) or getattr(args,'packet',None)=='hybrid',
              'Use --packet hybrid for structure review')
        ref,sha=rl.reference(args.reference)
        if getattr(args,'packet',None):
            from . import harness_rules
            return harness_rules.packet(ref,sha,args.packet,getattr(args,'assembly',False),cli_json(getattr(args,'previous',None)))
        return written.extract(ref,sha,args.show_text,cli_json(getattr(args,'rules',None)))
    if args.cmd=='audit-rules':
        from . import rule_audit
        ref=sx.Reference(args.reference)
        sha=sx.digest(args.reference.read_bytes())
        if args.expectations:
            return rule_audit.audit(args.output,written.expectations(cli_json(args.expectations),sha))
        requirements=written.extract(ref,sha,review=cli_json(getattr(args,"rules",None)))
        result=rule_audit.audit(args.output,requirements['rules'])
        result['conflicts']=requirements['conflicts']
        result['review_locations']=requirements['review_locations']
        result['review_required']=True
        return result
    if args.cmd=='auto-inspect':
        return inspect(args.reference,args.graphics_dir,cli_json(getattr(args,'rules',None)))
    if getattr(args,'rich',False):
        from . import rich_fit
        check(not args.preserve and not args.sheet and args.rules and args.source.suffix.lower()=='.docx',
              'Rich reconstruction requires a DOCX and --rules. Use --preview for the adjacent PDF.')
        values=cli_json(args.fields) if args.fields else {}
        check(isinstance(values,dict) and all(isinstance(v,str) for v in values.values()),'Expected text fields')
        return rich_fit.build(args.reference,args.source,args.out,cli_json(args.rules),values,
                              args.approved_image,args.out.with_suffix('.pdf') if args.preview else None)
    if getattr(args,'preserve',False):
        return transfer.preserve(args)
    imported = None
    if args.source.suffix.lower()=='.docx':
        from . import draft
        imported = draft.import_docx(args.source)
        data = imported[0]
    else:
        data = json.loads(args.source.read_text(encoding='utf-8-sig'))
    metadata = data['thesis']['cover']
    values = {KEYS[f['label'].strip().rstrip('：:')]:f['value'] for f in metadata.get('fields',[])
              if f['label'].strip().rstrip('：:') in KEYS}
    values.update({k:metadata[k] for k in ('institution','date') if k in metadata})
    if imported:
        values.update(imported[1])
    if args.fields:
        extra = json.loads(args.fields.read_text(encoding='utf-8-sig'))
        check(isinstance(extra,dict),'Expected a cover field dictionary')
        values.update(extra)
    return fit(args.reference,args.source,args.out,values,args.approved_image,args.preview,args.sheet,imported,cli_json(getattr(args,"rules",None)))
