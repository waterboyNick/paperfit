"""Final DOCX cross-reference audit and source-bound migration planning.

Scope: the main story, global algorithm and global or chapter-numbered equation/figure/table
labels and explicit Chinese/English references. Bibliography, heading/list
numbers, implicit references and custom numbering need separate review.
Never infer scientific equivalence or rewrite a source's mathematics.
"""
from collections import Counter
from copy import deepcopy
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
OBJECT_NUMBER = r'([1-9][0-9]*(?:[.\-][1-9][0-9]*)?)(?![0-9]|[.\-][0-9])'
CHAPTER = re.compile(r'([1-9][0-9]*)([.\-])([1-9][0-9]*)')
MATH='{http://schemas.openxmlformats.org/officeDocument/2006/math}'
CHAPTER_EQ=re.compile(r'\s*[（(]\s*([1-9][0-9]*[.\-][1-9][0-9]*)\s*[)）]\s*')
OBJ_REF = re.compile(r'(图|表|算法|\b(?:Figures?|Figs?\.?|Tables?|Algorithms?)\s+)\s*'+OBJECT_NUMBER,re.I)
EN_EQ = re.compile(r'\b(?:Equations?|Eqs?\.?)\s+([1-9][0-9]*)(?![0-9]|\.[0-9])',re.I)
CAPTION = re.compile(r'^\s*(图|表|算法|Figures?|Figs?\.?|Tables?|Algorithms?)\s*'+OBJECT_NUMBER, re.I)
ALG_TITLE = re.compile(r'^\s*(算法|Algorithm)\s*([1-9][0-9]*)(?:[ \t]{2,}|\s*[:：])\S',re.I)
UNIT = re.compile(r'^\s*(?:s|ms|sec|seconds?|min|minutes?|h|hours?|kWh|kg|%|％)(?![A-Za-z])',re.I)
UNSUPPORTED_EQ = re.compile(r'(?:公式|式|\b(?:Eqs?\.?|Equations?))\s*[（(]\s*(?:[A-Z][.\-]?\d+|\d+[.\-]\d+)\s*[)）]',re.I)
OBJECT_RANGE = re.compile(r'\s*(?:[—–～~]|至|到|\bto\b)\s*'+OBJECT_NUMBER, re.I)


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


def _adjacent(p,k):
    """Require an actual neighboring object for captions in unstyled input."""
    if k=='Table':
        n=p.getnext()
        return n is not None and n.tag==W+'tbl'
    if k=='Figure':
        n=p.getprevious()
        return (n is not None and n.tag==W+'p' and
                any(x.tag in (W+'drawing',W+'pict') for x in n.iter()) and
                not view(n)[0].replace('\ufffc','').strip())
    return False


def _is_caption(p,style,text,fields):
    m=CAPTION.match(text)
    if not m: return None
    k=kind(m[1])
    if 'caption' in style or '题注' in style or any(
            re.match(r'^SEQ\s+(?:Figure|Table|AW13Fig|AW13Table)\b',f['code'].strip(),re.I) for f in fields):
        return m
    if _adjacent(p,k) and re.match(r'[\s：:]+\S',text[m.end(2):]):
        return m
    return None


def _prose_quantity(text,match):
    """Exclude a compound word followed by a measured quantity, never a bare citation."""
    before=text[:match.start()].rstrip()
    after=text[match.end(2):].lstrip()
    if not match[2].isdecimal() or before.endswith(('见','如','参照','参考','详阅','如前','根据')):
        return False
    if match[1]=='表':
        if before.endswith(('发','填','制','报','图','附','量','时刻','名','数据','统计','明细')):
            return bool(re.match(r'篇|份|张|次|套|项',after))
        if before.endswith(('代','显','表','列')):
            return bool(re.match(r'(?:年|月|日|时|人|个|类|组|种|项|家|名|位|%|％)',after))
    if match[1]=='图' and before.endswith(('绘','作','制','拍','截','构','插','配','附','草','地','拓扑','示意')):
        return bool(re.match(r'次|张|幅|份|套|个|遍',after))
    if match[1]=='算法':
        return bool(re.match(r'(?:秒|毫秒|微秒|纳秒|分钟|小时|天|次|遍)',after))
    return False


def equation_cell(p):
    """A standalone number in the last cell beside one native equation."""
    cell=p.getparent()
    if cell is None or cell.tag!=W+'tc' or len(cell.findall(W+'p'))!=1:
        return False
    left=cell.getprevious()
    if cell.getnext() is not None or left is None or left.tag!=W+'tc':
        return False
    objects=list(left.iter(O+'OLEObject'))
    maths=list(left.iter(MATH+'oMath'))
    return (not any((t.text or '').strip() for t in left.iter(W+'t'))
            and len(objects)+len(maths)==1
            and (not objects or objects[0].get('ProgID','').startswith('Equation.')))


def candidates(root):
    """Yield recognized printed identifiers with exact source positions."""
    for i,p in enumerate(root.iter(W+'p')):
        if not active(p): continue
        text,spans,fields=view(p)
        style=p.find(W+'pPr/'+W+'pStyle');style=(style.get(W+'val','') if style is not None else '').casefold()
        bare=text.replace('\ufffc','')
        if 'equation' in style and p.find('.//'+MATH+'oMath') is not None:
            chapter=CHAPTER_EQ.fullmatch(text)
            if chapter:
                yield i,p,'label','Equation',chapter[1],chapter.span(1),spans,fields
                continue
        m=re.fullmatch(r'\s*'+EQ+r'\s*',bare)
        if m and ('equation' in style or any(p.iter(O+'OLEObject')) or equation_cell(p)):
            m2=re.search(EQ,text); yield i,p,'label','Equation',m2.group(1),m2.span(1),spans,fields; continue
        m=_is_caption(p,style,text,fields) or ALG_TITLE.match(text)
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
            if _prose_quantity(text,match): continue
            if k=='Algorithm' and UNIT.match(text[match.end(2):]): continue
            f=_field_for(spans,*match.span(2))
            if f and re.match(r'^PAGEREF\s+\S+',f['code'].strip(),re.I) and text[:match.start(2)].endswith('\t'):
                continue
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


def is_heading1(p):
    sid=p.find(W+'pPr/'+W+'pStyle')
    return (sid is not None and sid.get(W+'val','').casefold().replace(' ','') in
            ('heading1','awlearnedheading1','awlearnedunnumberedheading1','标题1'))


def _chapter_index(root,issues):
    """Check generated chapter counters against actual top-level headings."""
    headings={}; chapter=0; markers=0
    for i,p in enumerate(root.iter(W+'p')):
        if not active(p): continue
        heading=is_heading1(p)
        if heading: chapter+=1
        marks=sum(bool(re.fullmatch(r'SEQ PFChapter \\h',f['code'].strip(),re.I))
                  for f in view(p)[2])
        # A reviewed manuscript may use localized styles or direct outline levels.
        if marks and p.find(W+'pPr/'+W+'outlineLvl[@'+W+'val="0"]') is not None and not heading:
            heading=True
            chapter+=1
        markers+=marks
        if marks and (not heading or marks!=1):
            issues.append(dict(paragraph=i,reason='misplaced or repeated chapter counter'))
        headings[i]=chapter
    if markers and chapter!=markers:
        issues.append(dict(reason='missing chapter counter'))
    return headings,markers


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
    local=Counter(); forms={}; chapter_fields={}
    headings,markers=_chapter_index(root,issues)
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
            seq[k]+=1
            chapter=CHAPTER.fullmatch(n)
            separator=chapter[2] if chapter else ''
            if forms.setdefault(k,separator)!=separator:
                issues.append({**info,'reason':'mixed numbering within the same caption family'})
            if chapter:
                ch,_,suffix=chapter.groups()
                local[k,ch]+=1
                if int(suffix)!=local[k,ch] or k not in ('Figure','Table','Equation'):
                    issues.append({**info,'reason':'invalid chapter-local sequence'})
                prefix=_field_for(spans,a,a+len(ch))
                f=_field_for(spans,b-len(suffix),b)
                code=f['code'].strip() if f else ''
                if not prefix or not re.fullmatch(r'SEQ PFChapter \\c \\\* ARABIC',prefix['code'].strip(),re.I):
                    static.append(info)
                else:
                    chapter_fields[key]=prefix
                    if not markers or headings.get(i)!=int(ch):
                        issues.append({**info,'reason':'label disagrees with its heading'})
                    expected='SEQ '+k+(r' \r 1' if local[k,ch]==1 else '')+r' \* ARABIC'
                    if code.casefold()!=expected.casefold():
                        issues.append({**info,'reason':'unexpected chapter-local field or reset'})
            elif int(n)!=seq[k]: issues.append({**info,'reason':'nonconsecutive printed labels'})
            labels[key]=(p, f, info)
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
            first=positions.get(chapter_fields.get(key,f)['node'],-1)
            targets=[name for name,(a,b) in valid_bookmarks.items() if a<first<=pos<b and names[name]==1]
            if not targets: issues.append({**info,'reason':'numbered label lacks enclosing bookmark'})
            cover[key]=set(targets)
    memberships=Counter(name for names_in_range in cover.values() for name in names_in_range)
    for name,nlabels in memberships.items():
        if nlabels>1:
            issues.append({'reason':'bookmark spans multiple labels','target':name})
    for key,f,info in refs:
        if key not in labels: issues.append({**info,'reason':'unresolved printed target'})
        elif f:
            match=re.match(r'^REF\s+(\S+)',f['code'].strip(),re.I)
            if match and match[1] not in cover.get(key,set()): issues.append({**info,'reason':'REF target differs from printed label','target':match[1]})
    if starts!=ends or any(v!=1 for v in names.values()) or any(v!=1 for v in starts.values()):
        issues.append({'reason':'duplicate or unpaired bookmarks'})
    return {'status':'BLOCKED' if static or issues else 'PASS','scope':'main-story explicit global references and chapter-numbered figures/tables/equations',
            'labels':dict(seq),'reference_counts':{k.removeprefix('reference_'):v for k,v in counts.items() if k.startswith('reference_')},
            'static_tokens':static,'issues':issues,'recognized_references':len(refs),
            'reviewed_external_references':list(exceptions.values())}


def _element(parent, tag, **attrs):
    return parent.makeelement(W+tag,{W+k:str(v) for k,v in attrs.items()})


def _field_runs(run, instruction, number):
    """Build one field with the original run properties on its cached result."""
    result=[]
    for name,value in [('fldChar','begin'),('instrText',' '+instruction+' '),
                       ('fldChar','separate'),('t',str(number)),('fldChar','end')]:
        item=deepcopy(run)
        for child in list(item):
            if child.tag!=W+'rPr': item.remove(child)
        n=_element(item,name)
        if name=='fldChar':
            n.set(W+'fldCharType',value)
        else:
            n.text=value
            n.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
        item.append(n)
        result.append(item)
    return result


def link_static(doc):
    """Convert only exact, plain integer caption tokens in an unambiguous draft.

    Work on a copy so the original is intact on every ambiguous, unverified or
    unsupported case. Never guess a label from an isolated number in prose.
    """
    root=getattr(doc,'_element',doc)
    def result(reason=None,labels=0,refs=0):
        return dict(status='REVIEW_REQUIRED' if reason else 'PASS',reason=reason,
                    converted=bool(labels),labels=labels,references=refs)
    trial=deepcopy(root)
    before=audit_root(trial)
    if before['issues']:
        return result('存在无法唯一定位的编号或引用，已保留原编号。')
    if not before['static_tokens']:
        return result()
    if any(row['kind'] not in ('Table','Figure') or not row['number'].isdecimal()
           for row in before['static_tokens']):
        return result('含其他编号体系，已保留原编号。')
    names,starts,_=_bookmark_names(trial)
    if any(not bid.isdecimal() or len(bid)>9 for bid in starts):
        return result('书签编号超出自动处理范围。')
    bid=max([0]+list(map(int,starts)))
    changes={};targets={};refs=0;edited=set()
    protected={W+t for t in ('sdt','ins','del','moveFrom','moveTo','txbxContent','customXml',
                              'pPrChange','rPrChange','hyperlink','drawing','pict','object',
                              'sectPr','framePr','fldChar','instrText','fldSimple')}
    for i,p,role,k,n,(a,b),spans,fields in candidates(trial):
        if k not in ('Table','Figure'): continue
        if (fields or p.getparent().tag!=W+'body' or
            any(x.tag in protected for x in p.iterancestors()) or
            any(x.tag in protected or x.tag.endswith(('}oMath','}oMathPara')) for x in p.iter())):
            return result('编号与修订、对象或现有域混排，已保留原文。')
        edited.add(i)
        if role=='label':
            if not _adjacent(p,k):
                return result('题注旁未找到对应的图或表，已保留原文。')
            bid+=1
            name='PF'+k+n
            if name in names: return result('已有同名书签，已保留原文。')
            targets[k,n]=(bid,name)
        else: refs+=1
        matches=[x for x in spans if x[0]<=a<b<=x[1]]
        if len(matches)!=1:
            return result('编号跨越多个文字片段，已保留原文。')
        start,_,node,_=matches[0]; run=node.getparent()
        if (run.tag!=W+'r' or run.getparent() is not p or
                [c.tag for c in run if c.tag!=W+'rPr']!=[W+'t']):
            return result('编号与其他对象混排，已保留原文。')
        changes.setdefault(run,[]).append((a-start,b-start,role,k,n))
    if not targets: return result('未找到可验证的图表题注。')
    for run,items in changes.items():
        parent=run.getparent()
        index=parent.index(run)
        text=run.find(W+'t').text
        out=[]
        def fragment(value):
            if value:
                r=deepcopy(run)
                t=r.find(W+'t');t.text=value
                t.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
                out.append(r)
        pos=0
        for a,b,role,k,n in sorted(items):
            if (k,n) not in targets or a<pos or text[a:b]!=n:
                return result('图表引用存在歧义，已保留原文。')
            bid,name=targets[k,n]
            fragment(text[pos:a])
            if role=='label':
                out.append(_element(parent,'bookmarkStart',id=bid,name=name))
                out.extend(_field_runs(run,'SEQ '+k+r' \* ARABIC',n))
                out.append(_element(parent,'bookmarkEnd',id=bid))
            else:
                out.extend(_field_runs(run,'REF '+name+r' \h',n))
            pos=b
        fragment(text[pos:])
        parent[index:index+1]=out
    def visible(node):
        return [view(p)[0] for p in node.iter(W+'p')]
    if visible(root)!=visible(trial) or audit_root(trial)['status']!='PASS':
        return result('替换后逐字复核或引用核对未通过，已保留原文。')
    original=list(root.iter(W+'p'))
    proposed=list(trial.iter(W+'p'))
    for i in edited:
        original[i][:]=list(proposed[i])
    return result(labels=len(targets),refs=refs)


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
            if CHAPTER.fullmatch(n): raise ValueError('Chapter captions require reviewed structural conversion')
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
    from .runtime import staging
    candidate=Path(candidate)
    if candidate.exists():raise ValueError('Output already exists')
    with staging(candidate.parent) as td:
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
