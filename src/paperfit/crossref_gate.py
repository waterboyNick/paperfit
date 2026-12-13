"""Final DOCX cross-reference audit and source-bound migration planning.

Scope: the main story, globally numbered equation/figure/table/algorithm
labels and explicit Chinese/English references. Bibliography, heading/list
numbers, implicit references and custom numbering need separate review.
Never infer scientific equivalence or rewrite a source's mathematics.
"""
from collections import Counter
import argparse
import hashlib
import json
from pathlib import Path
import re
from zipfile import ZipFile
from lxml import etree as ET

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
O = '{urn:schemas-microsoft-com:office:office}'
PART = 'word/document.xml'
FAMILIES = {'Equation': 'Eq', 'Figure': 'Fig', 'Table': 'Table', 'Algorithm': 'Alg'}
SERIES = {**{x.casefold(): x for x in FAMILIES},
          **{('AW13'+v).casefold(): k for k,v in FAMILIES.items()}}
EQ = r'[（(]\s*([1-9][0-9]*)\s*[)）]'
EQ_GROUP = re.compile(r'(?:公式|式|\b(?:Eqs?\.?|Equations?)\s*)\s*'+EQ+r'(?:\s*(?:[、，,和及至到—–－～~\-]|and\b|to\b)\s*'+EQ.replace('([1-9][0-9]*)','[1-9][0-9]*')+r')*', re.I)
OBJ_REF = re.compile(r'(图|表|算法|\b(?:Figures?|Figs?\.?|Tables?|Algorithms?)\s+)\s*([1-9][0-9]*)(?![0-9]|\.[0-9])',re.I)
EN_EQ = re.compile(r'\b(?:Equations?|Eqs?\.?)\s+([1-9][0-9]*)(?![0-9]|\.[0-9])',re.I)
CAPTION = re.compile(r'^\s*(图|表|算法|Figures?|Figs?\.?|Tables?|Algorithms?)\s*([1-9][0-9]*)(?![0-9]|\.[0-9])', re.I)
ALG_TITLE = re.compile(r'^\s*(算法|Algorithm)\s*([1-9][0-9]*)(?:[ \t]{2,}|\s*[:：])\S',re.I)
UNIT = re.compile(r'^\s*(?:s|ms|sec|seconds?|min|minutes?|h|hours?|kWh|kg|%|％)(?![A-Za-z])',re.I)
UNSUPPORTED_EQ = re.compile(r'(?:公式|式|\b(?:Eqs?\.?|Equations?))\s*[（(]\s*(?:[A-Z][.\-]?\d+|\d+[.\-]\d+)\s*[)）]',re.I)
OBJECT_RANGE = re.compile(r'\s*(?:[—–～~]|至|到|\bto\b)\s*([1-9][0-9]*)(?![0-9]|\.[0-9])', re.I)


def digest(raw):
    return hashlib.sha256(raw).hexdigest()


def active(node):
    return not any(x.tag in {W+'del',W+'moveFrom'} for x in node.iterancestors())


def read_xml(pkg,path):
    if pkg.getinfo(path).file_size > 32*1024*1024:
        raise ValueError('XML part exceeds 32 MiB')
    return ET.fromstring(pkg.read(path),ET.XMLParser(resolve_entities=False,no_network=True,load_dtd=False))


def kind(prefix):
    p=prefix.strip().casefold()
    if p=='图' or p.startswith('fig'): return 'Figure'
    if p=='表' or p.startswith('table'): return 'Table'
    return 'Algorithm'


def view(p):
    """Map visible characters to original text nodes and fields."""
    spans=[]; fields=[]; stack=[]; offset=0; chunks=[]
    for event,n in ET.iterwalk(p,events=('start','end')):
        if not active(n): continue
        if event=='end':
            if n.tag==W+'fldSimple' and stack:
                stack.pop()
            continue
        if n.tag==W+'fldSimple':
            f={'code':n.get(W+'instr',''),'cached':True,'node':n}
            fields.append(f); stack.append(f)
        elif n.tag==W+'fldChar':
            typ=n.get(W+'fldCharType')
            if typ=='begin':
                f={'code':'','cached':False,'node':n};fields.append(f);stack.append(f)
            elif typ=='separate' and stack: stack[-1]['cached']=True
            elif typ=='end' and stack: stack.pop()
        elif n.tag==W+'instrText' and stack: stack[-1]['code']+=n.text or ''
        elif n.tag==W+'t' and (not stack or stack[-1]['cached']):
            t=n.text or ''; chunks.append(t); spans.append((offset,offset+len(t),n,stack[-1] if stack else None)); offset+=len(t)
        elif n.tag in {W+'tab',W+'br',W+'cr',W+'object',W+'drawing'} and (not stack or stack[-1]['cached']):
            chunks.append('\t' if n.tag==W+'tab' else '\ufffc');offset+=1
    return ''.join(chunks),spans,fields


def candidates(root):
    """Yield recognized printed identifiers with exact source positions."""
    for i,p in enumerate(root.iter(W+'p')):
        if not active(p): continue
        text,spans,fields=view(p)
        style=p.find(W+'pPr/'+W+'pStyle');style=(style.get(W+'val','') if style is not None else '').casefold()
        bare=text.replace('\ufffc','')
        m=re.fullmatch(r'\s*'+EQ+r'\s*',bare)
        if m and ('equation' in style or any(p.iter(O+'OLEObject'))):
            m2=re.search(EQ,text); yield i,p,'label','Equation',m2.group(1),m2.span(1),spans,fields; continue
        m=CAPTION.match(text) if 'caption' in style else ALG_TITLE.match(text)
        if m:
            yield i,p,'label',kind(m.group(1)),m.group(2),m.span(2),spans,fields
            start=m.end(2)
        else: start=0
        for group in EQ_GROUP.finditer(text,start):
            for match in re.finditer(EQ,group.group()):
                a,b=match.span(1); yield i,p,'reference','Equation',match.group(1),(group.start()+a,group.start()+b),spans,fields
        for match in EN_EQ.finditer(text,start):
            yield i,p,'reference','Equation',match.group(1),match.span(1),spans,fields
        for match in OBJ_REF.finditer(text,start):
            k=kind(match.group(1))
            if k=='Algorithm' and UNIT.match(text[match.end(2):]): continue
            yield i,p,'reference',k,match.group(2),match.span(2),spans,fields
            # Unambiguous numeric range endpoint; do not treat subpanel letters
            # or adjacent measured quantities as object numbers.
            more=OBJECT_RANGE.match(text,match.end(2))
            if more:
                yield i,p,'reference',k,more.group(1),more.span(1),spans,fields


def _field_for(spans,a,b):
    hit=[x for x in spans if x[0]<b and x[1]>a]
    if not hit or hit[0][0]>a or hit[-1][1]<b: return None
    field=hit[0][3]
    return field if field is not None and all(x[3] is field for x in hit) else None


def _bookmark_names(root):
    names=Counter(n.get(W+'name','') for n in root.iter(W+'bookmarkStart') if active(n))
    starts=Counter(n.get(W+'id','') for n in root.iter(W+'bookmarkStart') if active(n))
    ends=Counter(n.get(W+'id','') for n in root.iter(W+'bookmarkEnd') if active(n))
    return names,starts,ends


def _external_key(row):
    return (row['paragraph_sha256'],row['kind'],row['number'],row['start'],row['end'])


def audit_root(root, external_refs=()):
    """Strict local-object audit. External publication references require an exact
    paragraph hash and token span with explicit source locator and reviewer."""
    exceptions={}
    for row in external_refs:
        key=_external_key(row)
        if key in exceptions or not all(isinstance(row.get(k),str) and row[k].strip() for k in ('source_locator','reviewer','reason')):
            raise ValueError('Invalid/duplicate reviewed external-reference exception')
        exceptions[key]=row
    used=Counter()
    names,starts,ends=_bookmark_names(root)
    issues=[]; labels={}; seq=Counter(); refs=[]; static=[]; counts=Counter(); seen=set()
    for i,p,role,k,n,span,spans,fields in candidates(root):
        a,b=span; key=(k,n); ident=(i,a,b)
        if ident in seen: continue
        seen.add(ident)
        f=_field_for(spans,a,b); code=f['code'].strip() if f else ''
        info=dict(paragraph=i,role=role,kind=k,number=n,start=a,end=b)
        if role=='reference' and f is None:
            external_key=_external_key({**info,'paragraph_sha256':digest(view(p)[0].encode('utf-8'))})
            if external_key in exceptions:
                used[external_key]+=1
                continue
        counts[role+'_'+k]+=1
        if role=='label':
            if key in labels: issues.append({**info,'reason':'duplicate printed label'})
            labels[key]=(p, f, info); seq[k]+=1
            if int(n)!=seq[k]: issues.append({**info,'reason':'nonconsecutive printed labels'})
            match=re.match(r'^SEQ\s+(\S+)',code,re.I)
            if not match or SERIES.get(match[1].casefold())!=k: static.append(info)
        else:
            refs.append((key, f, info))
            if not re.match(r'^REF\s+\S+',code,re.I): static.append(info)
    for key,row in exceptions.items():
        if used[key]!=1: issues.append({'reason':'external exception not used exactly once','exception':row})
    # Every REF must resolve, even when prose has no recognized prefix.
    for i,p in enumerate(root.iter(W+'p')):
        if not active(p): continue
        text,_,fields=view(p)
        for m in UNSUPPORTED_EQ.finditer(text):
            issues.append(dict(paragraph=i,reason='chapter/appendix numbering requires a scoped review',text=m.group()))
        for f in fields:
            code=f['code'].strip(); match=re.match(r'^REF\s+(\S+)',code,re.I)
            if match and names[match[1]]!=1:
                issues.append(dict(paragraph=i,reason='dangling or ambiguous REF',target=match[1]))
    # Check that the actual field is inside the target's bookmark.
    positions={}; open_ids={}; cover={}; valid_bookmarks={}
    for order,node in enumerate(root.iter()):
        if not active(node):continue
        if node.tag==W+'bookmarkStart':
            bid=node.get(W+'id','');open_ids[bid]=(node.get(W+'name',''),order)
        elif node.tag==W+'bookmarkEnd':
            bid=node.get(W+'id',''); start=open_ids.pop(bid,None)
            if start is not None: valid_bookmarks[start[0]]=(start[1],order)
        positions[node]=order
    for key,(p,f,info) in labels.items():
        if f and re.match(r'^SEQ\b',f['code'].strip(),re.I):
            pos=positions.get(f['node'],-1)
            targets=[name for name,(a,b) in valid_bookmarks.items() if a<pos<b and names[name]==1]
            if not targets: issues.append({**info,'reason':'numbered label lacks enclosing bookmark'})
            cover[key]=set(targets)
    for key,f,info in refs:
        if key not in labels: issues.append({**info,'reason':'unresolved printed target'})
        elif f:
            match=re.match(r'^REF\s+(\S+)',f['code'].strip(),re.I)
            if match and match[1] not in cover.get(key,set()): issues.append({**info,'reason':'REF target differs from printed label','target':match[1]})
    if starts!=ends or any(v!=1 for v in names.values()) or any(v!=1 for v in starts.values()):
        issues.append({'reason':'duplicate or unpaired bookmarks'})
    return {'status':'BLOCKED' if static or issues else 'PASS','scope':'main-story explicit global equation/figure/table/algorithm references',
            'labels':dict(seq),'reference_counts':{k.removeprefix('reference_'):v for k,v in counts.items() if k.startswith('reference_')},
            'static_tokens':static,'issues':issues,'recognized_references':len(refs),
            'reviewed_external_references':list(exceptions.values())}


def audit(path,external_refs=()):
    with ZipFile(path) as z: return audit_root(read_xml(z,PART),external_refs)


def require_complete(path,external_refs=()):
    report=audit(path,external_refs)
    if report['status']!='PASS':
        raise ValueError('Cross-reference gate blocked: '+json.dumps({'static_tokens':report['static_tokens'][:8],'issues':report['issues'][:8]},ensure_ascii=False))
    return report


def plan(path):
    """Create a source-bound review plan for a previously static document.

    The reviewer must inspect every candidate; conversion never runs merely
    from an audit. Mixed/unsupported fields or ambiguous numbering fail closed.
    """
    path=Path(path);raw=path.read_bytes()
    with ZipFile(path) as z:
        root=read_xml(z,PART); report=audit_root(root)
        if report['issues']: raise ValueError('Unresolved/ambiguous candidates: '+json.dumps(report['issues'],ensure_ascii=False))
        if list(root.iter(W+'instrText')) or list(root.iter(W+'fldSimple')): raise ValueError('Mixed main-story fields need a separately reviewed migration plan')
        tokens=[];seen=set()
        for i,p,role,k,n,(a,b),spans,fields in candidates(root):
            if (i,a,b) in seen:continue
            seen.add((i,a,b)); matches=[x for x in spans if x[0]<=a<b<=x[1]]
            if len(matches)!=1: raise ValueError(f'Number crosses runs at paragraph {i}')
            l,r,node,f=matches[0]
            tokens.append(dict(xpath=root.getroottree().getpath(node),start=a-l,end=b-l,expected=n,
                               role=role,target_id=FAMILIES[k]+n,series='AW13'+FAMILIES[k],paragraph=i))
    return dict(source_sha256=digest(raw),tokens=tokens,preserve_tabs=True,hyperlink_refs=True,
                review_status='REVIEW_REQUIRED',audit=report)


def repair(source,candidate,reviewed):
    from .foundation.numbering import convert_numbering
    if reviewed.get('review_status')!='APPROVED' or not reviewed.get('reviewer') or not reviewed.get('review_note'):
        raise ValueError('Explicit reviewed plan required')
    generated=plan(source)
    for key in ('source_sha256','tokens','preserve_tabs','hyperlink_refs'):
        if reviewed.get(key)!=generated[key]: raise ValueError('Review plan differs from current source scan: '+key)
    from tempfile import TemporaryDirectory
    candidate=Path(candidate)
    if candidate.exists():raise ValueError('Output already exists')
    with TemporaryDirectory(dir=candidate.parent) as td:
        stage=Path(td)/'candidate.docx'; result=convert_numbering(source,stage,reviewed)
        result['cross_reference_audit']=require_complete(stage)
        with ZipFile(source) as a, ZipFile(stage) as b:
            if a.namelist()!=b.namelist() or any(a.read(n)!=b.read(n) for n in a.namelist() if n!=PART):
                raise ValueError('Non-document part changed')
            old=read_xml(a,PART);new=read_xml(b,PART)
            old_text=[view(p)[0] for p in old.iter(W+'p')];new_text=[view(p)[0] for p in new.iter(W+'p')]
            if old_text!=new_text:raise ValueError('Visible text or object/tab boundaries changed')
        stage.rename(candidate)
    return result


def main():
    p=argparse.ArgumentParser(description=__doc__);sub=p.add_subparsers(dest='command',required=True)
    for name in ('audit','plan','repair'):
        s=sub.add_parser(name);s.add_argument('source',type=Path)
        if name=='repair':s.add_argument('candidate',type=Path);s.add_argument('--plan',type=Path,required=True)
        if name=='audit':s.add_argument('--external-refs',type=Path)
        s.add_argument('--json',type=Path)
    a=p.parse_args()
    if a.command=='audit':
        report=audit(a.source,json.loads(a.external_refs.read_text(encoding='utf-8')) if a.external_refs else ())
    elif a.command=='plan':report=plan(a.source)
    else:report=repair(a.source,a.candidate,json.loads(a.plan.read_text(encoding='utf-8')))
    if a.json:a.json.write_text(json.dumps(report,ensure_ascii=False,indent=2)+'\n',encoding='utf-8')
    print(json.dumps(report if a.command!='plan' else {'tokens':len(report['tokens']),'review_status':report['review_status']},ensure_ascii=False,indent=2))
    return int(a.command=='audit' and report['status']!='PASS')


if __name__=='__main__':raise SystemExit(main())
