"""Read-back of effective DOCX properties against independent reference locations."""
from . import style_extraction as sx
from .thesis_structure import check

STYLES = dict(body='AWLearnedBody',heading1='AWLearnedUnnumberedHeading1',
              heading2='AWLearnedUnnumberedHeading2',abstract_body='PFPlanabstract_body',
              abstract_en_body='PFPlanabstract_en_body')
q = sx.q


def observed(doc,p,run=None):
    pp,rr = doc.effective(doc.sid(p))
    pp = sx.merge(pp,sx.props(sx.child(p,'pPr'),sx.P_ATTR))
    runs = p.findall(q('r'))
    if run is None:
        choices = [r for r in runs if r.find(q('t')) is not None and sx.txt(r).strip()]
        check(choices,'Missing text run')
        r = max(choices,key=lambda x:len(sx.txt(x)))
    else:
        check(0<=run<len(runs) and runs[run].find(q('t')) is not None,'Invalid run')
        r = runs[run]
    rr = doc.resolve_fonts(sx.merge(rr,sx.props(sx.child(r,'rPr'),sx.R_ATTR)),[])
    size = int(rr.get('sz',{}).get('val',0))
    ind,sp = pp.get('ind',{}),pp.get('spacing',{})
    if 'firstLineChars' in ind and int(ind['firstLineChars']):
        indent = round(int(ind['firstLineChars'])*size/10) if size else None
    else:
        indent = int(ind.get('firstLine',0))-int(ind.get('hanging',0))
    return dict(font=rr.get('rFonts',{}).get('eastAsia'),latin=rr.get('rFonts',{}).get('ascii'),
                size=size or None,align=pp.get('jc',{}).get('val','left'),
                first_line=indent,line=(sp.get('lineRule','auto'),sp.get('line','240')))


def score(reference,output,locations):
    src,dst = sx.Reference(reference),sx.Reference(output)
    check(locations['source_sha256']==sx.digest(reference.read_bytes()),'Reference hash mismatch')
    sections = src.section_blocks()
    results = {}
    for role,pos in locations['samples'].items():
        if role not in STYLES:
            continue
        section,b = pos['section'],pos['block']
        check(1<=section<=len(sections) and 0<=b<len(sections[section-1][1]),'Invalid location')
        p=sections[section-1][1][b]
        target=observed(src,p,pos.get('run'))
        rows=[observed(dst,x) for x in dst.ps if dst.sid(x)==STYLES[role] and sx.txt(x).strip()]
        props={}
        for k,v in target.items():
            if k==('font' if role=='abstract_en_body' else 'latin'):
                continue
            equal = lambda got: got is not None and (abs(got-v)<=10 if k=='first_line' else got==v)
            props[k]=dict(expected=v,paragraphs=len(rows),
                          matches=None if v is None else sum(equal(row[k]) for row in rows),
                          match=None if v is None or not rows else all(equal(row[k]) for row in rows))
        results[role]=props
    check(results,'No supported samples')
    return dict(status='MEASURED',scope='effective XML; all paragraphs per sampled role',roles=results)
