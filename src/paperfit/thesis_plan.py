"""Reviewed thesis composition plan. Formats only; never import reference assets."""
from copy import deepcopy
from pathlib import Path
import re
from docx.enum.style import WD_STYLE_TYPE
from . import role_learning as rl, style_extraction as sx, templates

SCHEMA = 'paperfit-thesis-plan/1'
ROLES = ('cover_institution','cover_label','cover_title','cover_field','declaration_heading',
         'declaration_body','abstract_heading','abstract_body','keywords','abstract_en_heading',
         'abstract_en_body','keywords_en','toc_heading','toc1','toc2','toc3',
         'reference_heading','appendix_heading','appendix_body','ack_heading','ack_body',
         'header','footer')
FIELDS = rl.RULE_FIELDS
REQUIRED = FIELDS - {'italic'}
SOURCES = {'rule','sample','default'}


def check(ok,message):
    if not ok:raise ValueError(message)


def style_name(role):
    return 'TOC '+role[-1] if role in ('toc1','toc2','toc3') else 'PF Plan '+role


def format_role(entry):
    check(isinstance(entry,dict) and set(entry)=={'values','evidence'},'Invalid role entry')
    v,e=entry['values'],entry['evidence']
    check(isinstance(v,dict) and REQUIRED<=set(v)<=FIELDS and isinstance(e,dict) and set(e)==set(v)
          and all(x in SOURCES for x in e.values()),'Every role requires explicit typography and property evidence')
    item={'p':{},'r':{}}
    rl.apply_rule(item,{'source':'user_confirmed','values':v})
    p,r=item['p'],item['r'];r['szCs']=dict(r['sz']);r.setdefault('i',{'val':'0'});r.setdefault('iCs',{'val':'0'});r['color']={'val':'000000'}
    r['lang']={'val':'en-US','eastAsia':'zh-CN'}
    p['widowControl']={'val':'1'};p['snapToGrid']={'val':'0'}
    return p,r


def geometry(se):
    g={k:sx.attr(sx.child(se,k),allowed) for k,allowed in (
        ('pgSz',{'w','h'}),('pgMar',{'top','bottom','left','right','header','footer','gutter'}),
        ('docGrid',{'type','linePitch','charSpace'})) if sx.child(se,k) is not None}
    validate_geometry(g);return g


def validate_geometry(g):
    check(isinstance(g,dict) and {'pgSz','pgMar'}<=set(g)<={'pgSz','pgMar','docGrid'},'Invalid section geometry')
    s,m=g['pgSz'],g['pgMar'];check(set(s)=={'w','h'} and set(m)=={'top','bottom','left','right','header','footer','gutter'},'Incomplete section geometry')
    check(all(isinstance(v,str) and v.isdecimal() for v in [*s.values(),*m.values()]),'Invalid section dimensions')
    w,h=int(s['w']),int(s['h']);check(7000<=w<h<=25000 and 4800<=w-int(m['left'])-int(m['right'])-int(m['gutter'])<=15000 and h-int(m['top'])-int(m['bottom'])>=3000,'Unsupported section geometry')
    if 'docGrid' in g:
        d=g['docGrid'];check(set(d)<={'type','linePitch','charSpace'} and d.get('type','default') in ('lines','default','linesAndChars','snapToChars') and d.get('linePitch','0').isdecimal(),'Unsupported document grid')


def validate(plan):
    check(isinstance(plan,dict) and set(plan)=={'schema','source_sha256','styles','geometry','body_title','reference_new_page'},'Invalid thesis plan')
    check(plan['schema']==SCHEMA and isinstance(plan['source_sha256'],str) and re.fullmatch(r'[0-9a-f]{64}',plan['source_sha256']) is not None,'Invalid plan identity')
    check(type(plan['body_title']) is bool and type(plan['reference_new_page']) is bool,'Invalid composition options')
    check(isinstance(plan['styles'],dict) and set(plan['styles'])==set(ROLES),'Thesis plan requires all independent roles')
    for role in ROLES:format_role(plan['styles'][role])
    check(all(not plan['styles'][k]['values']['bold'] for k in ('keywords','keywords_en')),'Keyword value style must be regular; label is independently bold')
    check(isinstance(plan['geometry'],dict) and set(plan['geometry'])=={'cover','front','body'},'Expected three output zones')
    for g in plan['geometry'].values():validate_geometry(g)
    return plan


def learn(reference,base,name,review,root=None):
    ref,sha=rl.reference(reference);item=deepcopy(templates.get(base,root))
    check(item['profile'].get('source_sha256')==sha,'Body template and reference must match')
    check('thesis_layout' not in item and 'thesis_plan' not in item and item['profile'].get('reviewed_role_typography') and not item['profile'].get('numbering'),'Choose a reviewed body-only role template without imported numbering')
    check(isinstance(review,dict) and set(review)=={'schema','source_sha256','review_status','sections','styles','body_title','reference_new_page'} and review['schema']==SCHEMA and review['source_sha256']==sha and review['review_status']=='APPROVED','Review must match the original reference')
    sections=ref.section_blocks();indices=review['sections']
    check(isinstance(indices,dict) and set(indices)=={'cover','front','body'} and all(type(i) is int and 1<=i<=len(sections) for i in indices.values()),'Select actual source sections')
    check(indices['body']==item['profile'].get('source_section'),'Body geometry section differs from body profile')
    geos={}
    for zone,i in indices.items():
        se,_=sections[i-1];cols=sx.child(se,'cols')
        check(cols is None or (cols.get(sx.q('num'),'1')=='1' and not cols.findall(sx.q('col'))),'Only single-column reference sections')
        geos[zone]=geometry(se)
    plan=validate({'schema':SCHEMA,'source_sha256':sha,'styles':review['styles'],'geometry':geos,'body_title':review['body_title'],'reference_new_page':review['reference_new_page']})
    check(sx.digest(Path(reference).read_bytes())==sha,'Reference changed during review')
    item.update(schema=templates.PLAN_SCHEMA,name=templates.name_key(name),thesis_plan=plan,reference_scope='reviewed body roles and thesis composition plan; no imported source assets')
    templates.atomic_json(templates.path_for(name,root),item);return item


def install_styles(doc,plan):
    validate(plan)
    for role,entry in plan['styles'].items():
        name=style_name(role);s=doc.styles[name] if name in doc.styles else doc.styles.add_style(name,WD_STYLE_TYPE.PARAGRAPH)
        for tag in ('basedOn','pPr','rPr'):
            node=sx.child(s.element,tag)
            if node is not None:s.element.remove(node)
        p,r=format_role(entry)
        if role.endswith('_heading') or role in ('cover_institution','cover_label','cover_title'):
            p.update(keepNext={'val':'1'},keepLines={'val':'1'})
        if role in ('reference_heading','appendix_heading','ack_heading'):p['outlineLvl']={'val':'0'}
        pp=sx.elt('pPr');rr=sx.elt('rPr')
        for key in sx.P_ORDER:
            if key in p:pp.append(sx.elt(key,p[key]))
        for key in sx.R_ORDER:
            if key in r:rr.append(sx.elt(key,r[key]))
        if role in ('toc1','toc2','toc3'):
            g=plan['geometry']['front'];m=g['pgMar'];w=int(g['pgSz']['w'])-sum(int(m[k]) for k in ('left','right','gutter'))
            tabs=sx.elt('tabs');tabs.append(sx.elt('tab',{'val':'right','pos':w,'leader':'dot'}));sx.set_ordered(pp,tabs)
        from docx.oxml import parse_xml
        s.element.extend([parse_xml(sx.serial(pp)),parse_xml(sx.serial(rr))])


def section_geometry(section,g):
    se=section._sectPr
    for tag in ('pgSz','pgMar'):
        node=sx.child(se,tag);check(node is not None,'Missing section dimensions')
        for k,v in g[tag].items():node.set(sx.q(k),v)
    # Preserve the grid definition, but do not enable snapping: line spacing and
    # native object placement remain the explicit rules of the generated styles.
    old=sx.child(se,'docGrid')
    if old is not None:se.remove(old)
    if 'docGrid' in g:se.append(sx.elt('docGrid',g['docGrid']))


def audit(path,plan,spec=None,profile=None):
    """Check declared plan properties in actual output. No visual certification."""
    validate(plan);ref=sx.Reference(path);checks=[];seen=set();issues=[]
    def record(label,ok):
        checks.append({'check':label,'status':'PASS' if ok else 'FAIL'})
        if not ok:issues.append(label)
    sections=ref.section_blocks();record('three_sections',len(sections)==3)
    for zone,(se,_) in zip(('cover','front','body'),sections):
        g=plan['geometry'][zone]
        record(zone+'_geometry',all(sx.child(se,k) is not None and sx.attr(sx.child(se,k),set(v))==v for k,v in g.items()))
        pn=sx.child(se,'pgNumType')
        record(zone+'_page_number',pn is None if zone=='cover' else pn is not None and pn.get(sx.q('fmt'))==('upperRoman' if zone=='front' else 'decimal') and pn.get(sx.q('start'))=='1')
    roots=[ref.doc]+[sx.xml(b) for n,b in ref.pkg.items() if n.startswith(('word/header','word/footer')) and n.endswith('.xml')]
    names={style_name(role):role for role in ROLES}
    from collections import Counter
    counts=Counter()
    for root in roots:
        for p in root.iter(sx.q('p')):
            role=names.get(ref.name(ref.sid(p)))
            if role is None:continue
            seen.add(role);counts[role]+=1;expected_p,expected_r=format_role(plan['styles'][role]);actual_p,actual_r=ref.effective(ref.sid(p));actual_p=sx.merge(actual_p,sx.props(sx.child(p,'pPr'),sx.P_ATTR))
            for tag,attrs in expected_p.items():
                record(role+'.'+tag,all(actual_p.get(tag,{}).get(k)==v for k,v in attrs.items()))
            runs=[r for r in p.findall(sx.q('r')) if sx.txt(r)]
            for j,run in enumerate(runs):
                if not sx.txt(run):continue
                rr=ref.resolve_fonts(sx.merge(actual_r,sx.props(sx.child(run,'rPr'),sx.R_ATTR)),[])
                for tag in ('rFonts','sz'):
                    record(role+'.'+tag,all(rr.get(tag,{}).get(k)==v for k,v in expected_r[tag].items()))
                bold=rr.get('b',{}).get('val','1') not in ('0','false','off') if 'b' in rr else False
                wanted=(j==0) if role in ('keywords','keywords_en') else expected_r['b']['val']=='1'
                record(role+'.bold',bold==wanted)
    for zone,(_,blocks) in zip(('cover','front','body'),sections):
        for p in blocks:
            if p.tag!=sx.q('p'):continue
            role=names.get(ref.name(ref.sid(p)))
            if role in ('reference_heading','appendix_heading','ack_heading'):
                if role!='reference_heading' or plan['reference_new_page']:
                    record(role+'.new_page',sx.val(sx.child(p,'pPr'),'pageBreakBefore','1') not in ('0','false','off') and sx.child(sx.child(p,'pPr'),'pageBreakBefore') is not None)
    if spec is not None:
        config=spec['thesis'];expected={'cover_title':1,'cover_label':1,'cover_institution':int(bool(config['cover'].get('institution'))),'cover_field':len(config['cover'].get('fields',[])),
            'reference_heading':int(bool(spec.get('references'))),'ack_heading':int(bool(config.get('acknowledgements'))),'ack_body':len(config.get('acknowledgements',[])),
            'declaration_heading':len(config.get('declarations',[])),'declaration_body':sum(len(x['paragraphs']) for x in config.get('declarations',[])),
            'appendix_heading':len(config.get('appendices',[])),'appendix_body':sum(len(x['paragraphs']) for x in config.get('appendices',[])),
            'toc_heading':int(config.get('toc',True))}
        for key,keyword in [('abstract','keywords'),('abstract_en','keywords_en')]:
            expected[key+'_heading']=int(key in config);expected[key+'_body']=len(config.get(key,{}).get('paragraphs',[]));expected[keyword]=int(bool(config.get(key,{}).get('keywords')))
        toc_levels=Counter(b.get('level',1) for b in spec['blocks'] if b['type']=='heading' and b.get('level',1)<=3)
        toc_levels[1]+=int(bool(spec.get('references')))+int(bool(config.get('acknowledgements')))+len(config.get('appendices',[]))
        for i in range(1,4):expected['toc'+str(i)]=toc_levels[i] if config.get('toc',True) else 0
        expected.update(header=3,footer=3)
        for role,n in expected.items():record(role+'.count',counts[role]==n)
        if len(sections)==3:
            ps=[p for p in sections[2][1] if p.tag==sx.q('p') and sx.txt(p).strip()]
            record('body_title_placement',bool(ps) and (sx.txt(ps[0])==spec['title'])==plan['body_title'])
    body_checked=0;body_counts=Counter()
    if profile is not None and len(sections)==3:
        effective,_,_=sx.prepare(profile,page_mode='reference');mapping={sx.style_id(k):k for k in ('title','body','heading1','heading2','heading3','heading4','reference','caption','cell')}
        mapping.update({f'AWLearnedUnnumberedHeading{i}':f'heading{i}' for i in range(1,5)})
        for block in sections[2][1]:
            for p in block.iter(sx.q('p')):
                role=mapping.get(ref.sid(p))
                if role is None:continue
                body_checked+=1;body_counts[role]+=1;ep,er=effective[role];ap,ar=ref.effective(ref.sid(p));ap=sx.merge(ap,sx.props(sx.child(p,'pPr'),sx.P_ATTR))
                for tag in ('spacing','ind','jc'):
                    if tag in ep:record('body_'+role+'.'+tag,all(ap.get(tag,{}).get(k)==v for k,v in ep[tag].items()))
                for run in p.findall(sx.q('r')):
                    if not sx.txt(run):continue
                    rr=ref.resolve_fonts(sx.merge(ar,sx.props(sx.child(run,'rPr'),sx.R_ATTR)),[])
                    for tag in ('rFonts','sz'):record('body_'+role+'.'+tag,all(rr.get(tag,{}).get(k)==v for k,v in er[tag].items()))
    if spec is not None and profile is not None:
        for i in range(1,5):record(f'body_heading{i}.count',body_counts[f'heading{i}']==sum(b['type']=='heading' and b.get('level',1)==i for b in spec['blocks']))
        record('body_title.count',body_counts['title']==int(plan['body_title']))
        record('body_reference.count',body_counts['reference']==len(spec.get('references',[]))+sum(b['type']=='paragraph' and b.get('style')=='reference' for b in spec['blocks']))
    return {'status':'PASS' if not issues else 'FAIL','checks':len(checks),'failed':issues,'roles_used':sorted(seen),
            'default_properties':{role:[k for k,v in entry['evidence'].items() if v=='default'] for role,entry in plan['styles'].items() if role in seen and 'default' in entry['evidence'].values()},
            'body_paragraphs_checked':body_checked,'scope':'declared planned role typography, body typography and section geometry; visual/desktop separate',
            'grid_alignment':'DISABLED','desktop_word':'NOT_RUN'}
