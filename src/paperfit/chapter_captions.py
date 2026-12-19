"""Infer caption numbering per family; update a newly generated manuscript.

The original BOOKMARK spans the full printed identifier, so both forward and
backward REF fields consume the same chapter and local sequence. Hidden chapter
counters avoid localized style names and Chinese-numeral heading ambiguity.
"""
from collections import Counter
from copy import deepcopy
from pathlib import Path
import re
import unicodedata

from . import crossref_gate as gate, style_extraction as sx
from .word_engine import field

W=gate.W
FAMILIES=('Figure','Table')
GUIDANCE=re.compile(r'编[号码]|命名|标题格式|标注|图序|表序|格式为|表示这|number(?:ed|ing)',re.I)
EXAMPLE=re.compile(r'(图|表|\b(?:Fig\.?|Figure|Table)\s+)\s*([1-9]\d*)(?:([.\-])([1-9]\d*))?(?!\d|[.\-]\d)',re.I)


def _written(text):
    """Explicit wording overrides conflicting illustrative captions.

    A chapter rule with no delimiter is intentionally left unspecified so a
    concrete example can provide the separator. Decline optional alternatives.
    """
    for sentence in re.split(r'[。；;\n]',text):
        if not re.search(r'(?:编[号码]|序号|图号|表号|章号)',sentence): continue
        if re.search(r'(?:亦?可(?:以)?(?:按|分|逐)章|或(?:者)?(?:分|按)章|图较多时|表较多时)',sentence):
            continue
        families={gate.kind(m[0]) for m in re.finditer('[图表]',sentence)}
        if not families: continue
        if re.search(r'不(?:按|分)章|全文.{0,4}(?:统一|连续|顺序)编[号码]|通篇.{0,4}编[号码]',sentence):
            mode='global'
        elif re.search(r'(?:按|分|逐)章|章号',sentence):
            dash=re.search(r'短?横[线杠]|连[接字]符|[“「"]-[”」"]',sentence)
            dot=re.search(r'小数点|圆点|英文句点|[“「"]\.[”」"]',sentence)
            if bool(dash)==bool(dot):
                continue
            mode='-' if dash else '.'
        else:
            continue
        for k in families:
            yield k,mode


def learn(path):
    """Store only evidence counts. Never import caption wording or image data."""
    ref=sx.Reference(Path(path))
    evidence={k:Counter() for k in FAMILIES}
    instructions={k:set() for k in FAMILIES}
    for p in ref.doc.iter(sx.q('p')):
        text=unicodedata.normalize('NFKC',sx.txt(p)).strip()
        for k,mode in _written(text): instructions[k].add(mode)
        # Ignore TOC/page-number tails, prose references and years in names.
        for m in EXAMPLE.finditer(text):
            if m.start() and not GUIDANCE.search(text): continue
            if m.start()==0 and re.match(r'所示|列出|给出|展示了|说明了',text[m.end():]): continue
            k=gate.kind(m[1])
            evidence[k][m[3] or 'global']+=1
    result={}
    for k,counts in evidence.items():
        modes=counts.most_common()
        if len(instructions[k])>1:
            source='ambiguous'
        elif instructions[k]:
            source='written'
        elif not modes:
            source='default'
        elif len(modes)>1 and modes[0][1]==modes[1][1]:
            source='ambiguous'
        else:
            source='template'
        selected=modes[0][0] if source=='template' else 'global'
        if source=='written':
            selected=next(iter(instructions[k]))
        result[k]=dict(source=source,separator='' if selected=='global' else selected,
                       evidence=dict(counts),instructions=sorted(instructions[k]))
    return result


def _set_cache(spans,f,number):
    pieces=[x[2] for x in spans if x[3] is f]
    if len(pieces)!=1 or not (pieces[0].text or '').isdecimal():
        raise ValueError('Unexpected generated field cache')
    pieces[0].text=number


def apply(doc,reference_path,decisions=None):
    """Transform only PaperFit's fresh, globally numbered captions."""
    modes=learn(reference_path)
    for family,guess in modes.items():
        decision=(decisions or {}).get(family.lower())
        if decision:
            value=decision['mode']
            guess.update(source='ambiguous' if value=='defer' else 'agent',
                         separator=value if value in ('.','-') else '',decision=decision)
    report=dict(modes=modes,labels=0,references=0,
                review_required=any(v['source']=='ambiguous' for v in modes.values()))
    if not any(v['separator'] for v in modes.values()):
        return report
    root=doc._element
    before=gate.audit_root(root)
    if before['status']!='PASS':
        raise ValueError('Caption conversion requires verified global labels')
    counters=Counter()
    updates={}
    headings=[]
    for p in doc.paragraphs:
        if gate.is_heading1(p._p):
            headings.append(p)
            continue
        text,spans,fields=gate.view(p._p)
        m=gate.CAPTION.match(text)
        if not m or 'caption' not in p.style.style_id.lower(): continue
        k=gate.kind(m[1])
        sep=modes.get(k,{}).get('separator')
        if not sep: continue
        if not headings: raise ValueError('Chapter caption precedes the first heading')
        f=gate._field_for(spans,*m.span(2))
        if not f or f['code'].strip()!='SEQ '+k+r' \* ARABIC':
            raise ValueError('Expected an original PaperFit caption field')
        start=f['node'].getparent()
        mark=start.getprevious()
        if mark is None or mark.tag!=W+'bookmarkStart':
            raise ValueError('Caption bookmark is missing')
        ch=len(headings)
        counters[ch,k]+=1
        local=str(counters[ch,k])
        updates[mark.get(W+'name')]=str(ch)+sep+local
        # Keep the entire chapter, separator and local number in the original
        # bookmark. Explicit resets work with custom outline/list styles.
        code=start.getnext().find(W+'instrText')
        if local=='1': code.text=' SEQ '+k+r' \r 1 \* ARABIC '
        _set_cache(spans,f,local)
        for r in gate._field_runs(start,r'SEQ PFChapter \c \* ARABIC',ch):
            start.addprevious(r)
        delim=deepcopy(start)
        delim.remove(delim.find(W+'fldChar'))
        t=gate._element(delim,'t')
        t.text=sep
        delim.append(t)
        start.addprevious(delim)
    if not updates: return report
    for p in headings:
        # Word hides SEQ with the h switch. Also mark runs hidden so that
        # compatible renderers do not print an extra number beside the title.
        field(p,r'SEQ PFChapter \h','')
        for run in p.runs[-5:]:
            run.font.hidden=True
    for p in root.iter(W+'p'):
        _,spans,fields=gate.view(p)
        for f in fields:
            ref=re.match(r'^REF\s+(\S+)',f['code'].strip(),re.I)
            if ref and ref[1] in updates:
                _set_cache(spans,f,updates[ref[1]])
                report['references']+=1
    after=gate.audit_root(root)
    if (after['status']!='PASS' or after['labels']!=before['labels'] or
            after['reference_counts']!=before['reference_counts']):
        raise ValueError('Caption conversion changed the target inventory or broke references')
    report['labels']=len(updates)
    return report
