"""Assemble a candidate from reviewed semantic anchors without importing template content."""
from . import role_learning as rl, style_extraction as sx, thesis_plan as tp
from . import thesis_structure as ts, templates, transfer, written

q,check=sx.q,ts.check
LABELS={'name':'姓名','advisor':'指导教师','id':'学号','college':'学院','major':'专业'}


def unwrap_sections(ref):
    # Only unwrap direct body controls containing section breaks in this in-memory view.
    body=ref.doc.find(q('body'))
    count=0
    for control in list(body.findall(q('sdt'))):
        content=control.find(q('sdtContent'))
        if content is None or content.find('w:p/w:pPr/w:sectPr',sx.NS) is None:
            continue
        for block in list(content):
            control.addprevious(block)
        body.remove(control)
        count+=1
    return count


def zone_geometry(sections,indices):
    geometry={}
    substitutions={}
    for zone,n in indices.items():
        section=sections[n-1][0]
        size=sx.child(section,'pgSz')
        if zone in ('cover','declaration') and n==indices['cover'] and size is not None and size.get(q('orient'))=='landscape':
            # Reconstructed text covers need portrait layout. Keep source anchors intact.
            target=indices['declaration'] if indices['declaration']!=n else indices['body']
            check(target!=n,'No independent portrait section for landscape cover')
            section=sections[target-1][0]
            substitutions[zone]=dict(source=n,used=target,reason='landscape_cover_requires_portrait_review')
        geometry[zone]=tp.geometry(section)
    return geometry,substitutions


def infer(path,review):
    from . import auto_fit as af
    check(isinstance(review,dict) and 'rows' in review and 'structure' in review,
          'A hybrid response with structure anchors is required')
    ref,sha=rl.reference(path)
    requirements=written.extract(ref,sha,review=review)
    anchors=review['structure']
    original=list(ref.doc.iter(q('p')))
    unwrapped=unwrap_sections(ref)
    check(original==list(ref.doc.iter(q('p'))),'Control changed paragraph anchors')
    sections=ref.section_blocks()
    section_for={p:i for i,(_,blocks) in enumerate(sections,1)
                 for block in blocks for p in block.iter(q('p'))}
    paragraphs=list(ref.doc.iter(q('p')))
    nodes={k:paragraphs[int(loc[1:])] for k,loc in anchors.items()}
    places={k:section_for[p] for k,p in nodes.items()}
    body=next((places[k] for k in ('body','heading1','heading2','heading3') if k in places),len(sections))
    indices={z:places.get(z,1 if z in ('cover','declaration') else body) for z in ts.ZONES}
    indices['cover']=places.get('title',places.get('name',1))
    geometry,substitutions=zone_geometry(sections,indices)
    profile=ref.extract(body)
    profile.update(numbering=[],source_sha256=sha,source_default_style='Normal',reviewed_role_typography=True)
    styles=af.defaults()
    samples={}
    mapping={'title':'cover_title','name':'cover_field','declaration':'declaration_heading',
             'abstract':'abstract_heading','abstract_en':'abstract_en_heading','toc':'toc_heading'}
    for role in ('cover_institution','cover_label','cover_title','cover_field'):
        styles[role]['values'].update(align='center',before_pt=12,after_pt=12,
            font_pt=18 if role!='cover_field' else 14,bold=role!='cover_field')
    for key,p in nodes.items():
        role=mapping.get(key,key)
        if role not in styles and role not in rl.ROLES:
            continue
        runs=p.findall(q('r'))
        accepted=[i for i,r in enumerate(runs) if rl.simple_run(r)]
        if not accepted:
            continue
        j=af.select_run(runs,accepted,role)
        try:
            item,_=rl.sample(ref,p,dict(runs=[j]),role)
        except ValueError:
            continue
        if role in styles:
            # Source cell offsets are relative to the original table or frame.
            # Reuse typography, never its offsets on a full-width cover.
            af.front_style(styles[role],dict(item,p={}) if role.startswith('cover_') else item)
        else:
            profile['roles'][role]=item
        samples[role]=dict(location=anchors[key],section=places[key],run=j)
    for role in ('body','heading1','heading2','heading3'):
        if role not in samples:
            profile['roles'].pop(role,None)
    if 'body' not in samples:
        fallback=ref.role(ref.default,[],'default_fallback',['No selected body run'])
        fallback['r'].setdefault('sz',{'val':'24'})
        fonts=fallback['r'].setdefault('rFonts',{})
        for k,v in [('eastAsia','宋体'),('ascii','Times New Roman'),('hAnsi','Times New Roman')]:
            if not fonts.get(k):
                fonts[k]=v
        profile['roles']['body']=fallback
    for role,item in profile['roles'].items():
        if 'first_line_chars' in requirements['rules'].get(role,{}):
            ind=item['p'].get('ind',{})
            for key in ('hanging','hangingChars'):
                ind.pop(key,None)
    policy=af.numbering_policy(ref,[(places[k],0,p) for k,p in nodes.items() if k.startswith('heading')])
    article=article_title(ref,paragraphs,anchors)
    if article:
        idx,profile['roles']['title']=article
        samples['title']=dict(location='d'+str(idx),section=section_for[paragraphs[idx]])
    keyword_labels=keyword_samples(ref,paragraphs,anchors)
    stories=transfer.learn_stories(ref,body,styles,af.front_style)
    written.apply(requirements,profile,styles,geometry)
    pages={z:dict(format='upperRoman',start=1 if z=='abstract' else None) for z in ('abstract','abstract_en','toc')}
    pages.update(declaration=dict(format='none',start=None),cover=dict(format='none',start=None),body=dict(format='decimal',start=1))
    plan=dict(schema=tp.SCHEMA_V2,source_sha256=sha,styles=styles,body_title=bool(article),reference_new_page=False,
              geometry=geometry,structure=dict(page_numbers=pages,abstract_modes=dict(abstract='separate',abstract_en='separate'),
                                              heading_numbering=policy['scheme'],cover_table=None))
    tp.validate(plan)
    report=dict(unwrapped_controls=unwrapped,geometry_substitutions=substitutions,
                scoped_rule_status='REVIEWED' if review['rows'] else 'NO_WRITTEN_RULES_REVIEW_REQUIRED',
                samples=samples,keyword_labels=keyword_labels,sections=indices,structure=anchors,written=requirements,story_samples=stories,
                heading_policy=policy,front_matter={},assembly='semantic_reconstruction',
                fallback_roles=sorted((set(rl.ROLES)|set(styles))-samples.keys()-stories.keys()),
                default_policy=['separate abstracts','front Roman','body decimal','reconstructed cover'])
    return dict(name='candidate',schema=templates.PLAN_SCHEMA,profile=profile,thesis_plan=plan,
                status='EXTRACTED_REVIEW_REQUIRED'),report


def fill_cover(manuscript,values,report):
    from .auto_cover import KEYS
    cover=manuscript['thesis']['cover']
    fields={KEYS.get(f['label'].strip().rstrip('：:'),f['label']):f for f in cover.get('fields',[])}
    for k,label in LABELS.items():
        if values.get(k):
            fields[k]=dict(label=label,value=values[k])
    check({'name','advisor'}<=fields.keys(),'Supply author and advisor for the reconstructed cover')
    for k in ('date','institution'):
        if values.get(k):
            cover[k]=values[k]
    ordered=list(dict.fromkeys([k for k in report['structure'] if k in fields]+list(fields)))
    cover['fields']=[fields[k] for k in ordered]
    return dict(filled=['title',*ordered]+[k for k in ('date','institution') if cover.get(k)],
                images=0,pending_graphics=[],mode='semantic_fields',source_artwork='not_copied')


def article_title(ref,paragraphs,anchors):
    """Recognize an explicit title placeholder immediately before a body heading."""
    import re
    if 'heading1' not in anchors:
        return None
    start=int(anchors['heading1'][1:])
    for i in range(start-1,max(-1,start-6),-1):
        p=paragraphs[i]
        if p.getparent() is not ref.doc.find(q('body')) or p.find('w:pPr/w:sectPr',sx.NS) is not None:
            break
        text=written.normalize(sx.txt(p))
        if not text:
            continue
        if not re.fullmatch(r'(?:在?此处(?:填入|填写|写|输入)|请(?:填写|输入))?(?:论文|文章)(?:题目|标题|题名)[^。；!?]{0,32}',text):
            break
        props={k:v for k,v in written.properties(text)
               if k in ('align','font_pt','bold','east_asia_font','latin_font')}
        if not ('font_pt' in props or '居中' in text or text.startswith(('此处','在此处','请'))):
            break
        try:
            item,_=rl.sample(ref,p,{},'title')
            if props:
                rl.apply_rule(item,dict(source='reference_instructions',values=props))
        except ValueError:
            break
        return i,item
    return None


def keyword_samples(ref,paragraphs,anchors):
    """Accept only bracketed bilingual labels near an actual abstract anchor."""
    import re
    styles={}
    for role,anchor,pattern in [('keywords','abstract','关键词'),('keywords_en','abstract_en',r'key\s*words')]:
        if anchor not in anchors:
            continue
        start=int(anchors[anchor][1:])
        end=min([int(anchors[k][1:]) for k in ('abstract_en','toc','heading1')
                 if k in anchors and int(anchors[k][1:])>start]+[start+30,len(paragraphs)])
        for i in range(start+1,end):
            p=paragraphs[i]
            runs=[(j,sx.txt(r)) for j,r in enumerate(p.findall(q('r'))) if rl.simple_run(r)]
            text=''.join(s for j,s in runs)
            match=re.match(r'^\s*(【'+pattern+r'】|\['+pattern+r'\])\s*[:：]?',text,re.I)
            if not match:
                continue
            offset=0
            label=content=None
            for j,t in runs:
                if offset<match.end(1) and re.search(r'[A-Za-z\u4e00-\u9fff]',t) and label is None:
                    label=j
                if offset+len(t)>match.end() and re.search(r'[A-Za-z\u4e00-\u9fff]',t):
                    content=j
                    break
                offset+=len(t)
            if label is None or content is None:
                continue
            try:
                a,b=[rl.sample(ref,p,dict(runs=[j]),'keywords')[0] for j in (label,content)]
            except ValueError:
                continue
            styles[role]=dict(sample='d'+str(i),label=match[0].strip(),label_run=a['r'],content_run=b['r'])
            break
    return styles


def apply_keywords(doc,samples):
    for p in doc.paragraphs:
        item=samples.get(p.style.style_id.removeprefix('PFPlan'))
        if not item:
            continue
        check(len(p.runs)==2,'Unexpected generated keyword structure')
        p.runs[0].text=item['label']+' '
        for run,key in zip(p.runs,('label_run','content_run')):
            props=run._r.get_or_add_rPr()
            for name in sx.R_ORDER:
                if name in item[key]:
                    for old in props.findall(q(name)):
                        props.remove(old)
                    props.append(sx.elt(name,item[key][name]))
