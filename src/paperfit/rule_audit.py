"""Measure an emitted DOCX against typed expectations without using the writer or plan."""
from collections import Counter
import re

from . import style_extraction as sx
q=sx.q
STYLES={'AWLearnedBody':'body',**{'AWLearnedUnnumberedHeading'+str(i):'heading'+str(i) for i in range(1,5)},
        **{'TOC'+str(i):'toc'+str(i) for i in range(1,4)}}


def rows(ref):
    for p in ref.ps:
        sid=ref.sid(p)
        role=STYLES.get(sid,sid.removeprefix('PFPlan') if sid.startswith('PFPlan') else None)
        if role and sx.txt(p).strip():
            yield role,p
            if role in ('abstract_body','abstract_en_body'):
                for run in p.findall(q('r')):
                    if sx.txt(run).strip() in ('[摘要]','[Abstract]'):
                        yield role.replace('_body','_heading'),p
                        break
    rels={e.get('Id'):e.get('Target','') for e in sx.xml(ref.pkg['word/_rels/document.xml.rels'])
          if e.get('TargetMode','Internal')=='Internal'}
    for role in ('header','footer'):
        refs=[e for se,_ in ref.section_blocks() for e in se.findall(q(role+'Reference'))
              if e.get(q('type'))=='default']
        if not refs:
            continue
        name=rels.get(refs[-1].get('{'+sx.R+'}id'),'').removeprefix('/word/')
        if not re.fullmatch(role+r'\d+\.xml',name):
            continue
        for p in sx.xml(ref.pkg['word/'+name]).iter(q('p')):
            if role=='footer':
                field=''.join(x.text or '' for x in p.iter(q('instrText')))
                field+=' '.join(x.get(q('instr'),'') for x in p.iter(q('fldSimple')))
                if re.search(r'\bPAGE\b',field,re.I):
                    yield role,p
            elif sx.txt(p).strip():
                yield role,p


def measurements(ref,p,role):
    pp,rr=ref.effective(ref.sid(p))
    pp=sx.merge(pp,sx.props(sx.child(p,'pPr'),sx.P_ATTR))
    sp=pp.get('spacing',{})
    ind=pp.get('ind',{})
    runs=[r for r in p.iter(q('r')) if next(r.iterancestors(q('p')),None) is p and (sx.txt(r).strip() or
          role=='footer' and r.find(q('fldChar')) is not None)]
    if role in ('abstract_heading','abstract_en_heading') and ref.sid(p).endswith('_body'):
        runs=[r for r in runs if sx.txt(r).strip() in ('[摘要]','[Abstract]')]
    for r in runs or [None]:
        if r is not None and role in ('abstract_body','abstract_en_body') and sx.txt(r).strip() in ('[摘要]','[Abstract]'):
            continue
        props=ref.resolve_fonts(sx.merge(rr,sx.props(sx.child(r,'rPr'),sx.R_ATTR)),[])
        fonts=props.get('rFonts',{})
        size=float(props.get('sz',{}).get('val',0))/2
        line=float(sp.get('line',240))
        mode=sp.get('lineRule','auto')
        values=dict(font_pt=size or None,east_asia_font=fonts.get('eastAsia'),latin_font=fonts.get('ascii'),
                    align=pp.get('jc',{}).get('val','left'),before_pt=float(sp.get('before',0))/20,
                    after_pt=float(sp.get('after',0))/20,
                    bold='b' in props and props['b'].get('val','1') not in ('false','off','0'),
                    multiple=line/240 if mode=='auto' else None,
                    minimum_pt=line/20 if mode=='atLeast' else None,
                    exact_pt=line/20 if mode=='exact' else None)
        for key,attr in [('first_line_chars','firstLine'),('left_indent_chars','left')]:
            if attr+'Chars' in ind:
                values[key]=int(ind[attr+'Chars'])/100
            elif size:
                values[key]=int(ind.get(attr,0))/(20*size)
        yield values


def audit(path,rules):
    ref=sx.Reference(path)
    data={role:[] for role in rules}
    for role,p in rows(ref):
        if role in data:
            data[role].extend(measurements(ref,p,role))
    checks=[]
    margins=[]
    for se,_ in ref.section_blocks():
        mar=sx.child(se,'pgMar')
        if mar is not None:
            margins.append({key+'_cm':round(float(mar.get(q(key)))*2.54/1440,3)
                            for key in ('left','right','top','bottom','header','footer') if mar.get(q(key))})
    if 'page' in data:
        data['page']=margins
    for role,items in rules.items():
        for key,item in items.items():
            target=item['value'] if isinstance(item,dict) else item
            observed=[v.get(key) for v in data[role]]
            def matches(v):
                if type(v) in (int,float) and type(target) in (int,float):
                    return abs(v-target)<(.051 if key.endswith('_chars') else .005 if key.endswith('_cm') else .0001)
                return v==target
            bad=sum(not matches(v) for v in observed)
            checks.append(dict(role=role,field=key,expected=target,observed=list(dict.fromkeys(observed))[:8],
                               checked=len(observed),different=bad,
                               status='UNMEASURED' if not observed else 'MISMATCH' if bad else 'MATCH'))
    counts=Counter(c['status'] for c in checks)
    return dict(output_sha256=sx.digest(path.read_bytes()),status='NO_RULES' if not checks else 'REVIEW' if counts['MATCH']!=len(checks) else 'MATCH',
                counts=dict(counts),checks=checks,scope='generated role XML and default body stories')
