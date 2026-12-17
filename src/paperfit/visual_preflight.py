"""Deterministic layout risk checks; not a replacement for actual Word rendering."""
from . import style_extraction as sx


def check_document(path):
    ref=sx.Reference(path);issues=[]
    for i,p in enumerate(ref.doc.iter(sx.q('p'))):
        pp,rr=ref.effective(ref.sid(p));pp=sx.merge(pp,sx.props(sx.child(p,'pPr'),sx.P_ATTR));spacing=pp.get('spacing',{})
        if spacing.get('lineRule')!='exact':continue
        maximum=0
        for run in p.findall(sx.q('r')):
            if not sx.txt(run).strip():continue
            actual=sx.merge(rr,sx.props(sx.child(run,'rPr'),sx.R_ATTR));size=actual.get('sz',{}).get('val')
            if size and size.isdecimal():maximum=max(maximum,int(size)*10)
        if maximum and int(spacing.get('line','0'))<maximum:
            issues.append({'code':'FIXED_LINE_BELOW_FONT','paragraph_index':i,'exact_pt':int(spacing['line'])/20,'font_pt':maximum/20})
    return {'status':'REVIEW_REQUIRED' if issues else 'PASS','issues':issues,'scope':'main-story exact line heights below text font size; Word visual review still required'}
