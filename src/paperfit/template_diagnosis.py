"""Read-only compatibility routing and reviewed paragraph samples for body templates."""
from __future__ import annotations

from collections import Counter
from pathlib import Path
import re

from . import style_extraction as sx, templates, thesis_layout

REVIEW = 'paperfit-body-review/1'
ROLES = {'body','title','heading1','heading2','heading3','abstract','keywords','caption','reference'}


def check(ok, message):
    if not ok:
        raise ValueError(message)


def open_reference(path):
    path = Path(path)
    check(path.suffix.lower()=='.docx', '请提供 DOCX；旧版 DOC 须先用 Word 另存为 DOCX。')
    sha = sx.digest(path.read_bytes())
    ref = sx.Reference(path)
    check(sx.digest(path.read_bytes())==sha, '参考文件在检查期间发生变化。')
    return ref, sha


def validate_body(profile):
    effective, geo, notes = sx.prepare(profile, page_mode='reference')
    size, margin = geo['pgSz'], geo['pgMar']
    w,h = int(size['w']),int(size['h'])
    values = [int(margin.get(k,'0')) for k in ('top','bottom','left','right','gutter')]
    check(all(v>=0 for v in values) and 4800<=w-sum(values[2:])<=15000 and h-sum(values[:2])>=3000, '页面可用区域不受支持。')
    if profile.get('numbering'):
        sx.add_numbering(sx.elt('numbering'),profile)
    return effective, notes


def simple(p, ref):
    return (p.tag==sx.q('p') and bool(sx.txt(p).strip()) and not ref.num_info(p)[0]
            and all(c.tag in {sx.q('pPr'),sx.q('r')} for c in p)
            and all(c.tag in {sx.q('rPr'),sx.q('t')} for r in p.findall(sx.q('r')) for c in r)
            and not p.xpath('.//w:rStyle|.//w:hyperlink|.//w:sectPr|.//w:object|.//w:drawing|.//w:pict|.//w:sdt|.//w:ins|.//w:del|.//w:fldChar|.//w:fldSimple|.//w:instrText|.//w:tab|.//w:br|.//*[local-name()="oMath" or local-name()="oMathPara"]', namespaces=sx.NS))


def body_rows(ref, section):
    items = ref.section_blocks()
    check(type(section) is int and 1<=section<=len(items), '分节序号不正确。')
    rows = []
    for p in items[section-1][1]:
        if p.tag != sx.q('p') or not sx.txt(p).strip():
            continue
        t = sx.txt(p).strip(); h = ref.heading_level(p)
        role = 'heading'+str(h) if h else None
        if role is None and re.match(r'^(摘要|abstract)\s*[:：]',t,re.I):role='abstract'
        if role is None and re.match(r'^(关键词|key\s*words)\s*[:：]',t,re.I):role='keywords'
        if role is None and re.match(r'^\[\d+\]',t):role='reference'
        if role is None and ref.name(ref.sid(p)).casefold() in ('title','aw title'):role='title'
        if role is None and len(t)>=35:role='body'
        # Manual short headings are intentionally suggested for review only.
        if h is None and len(t)<90:
            m=re.match(r'^([1-9]\d*(?:\.\d+){0,2})\s+\S',t)
            if m:role='heading'+str(m[1].count('.')+1)
            elif re.match(r'^第[一二三四五六七八九十0-9]+章\s*\S',t):role='heading1'
        eligible=simple(p,ref)
        rows.append((p,role if eligible else None,eligible))
    return rows


def body_inspect(path, section):
    ref,sha = open_reference(path)
    rows=body_rows(ref,section)
    check(sx.digest(Path(path).read_bytes())==sha,'参考文件在检查期间发生变化。')
    return {'schema':REVIEW,'source_sha256':sha,'section':section,'review_status':'REVIEW_REQUIRED',
            'paragraphs':[{'index':i,'preview':sx.txt(p)[:160],'suggested_role':role,'eligible':eligible}
                          for i,(p,role,eligible) in enumerate(rows)],
            'role_samples':{},'note':'仅在核对原件后填写 role_samples；原生编号、域、对象及复杂段落不可作为手动样本。'}


def reviewed_sample(ref,p):
    item=ref.role(ref.sid(p),[p],'observed')
    _,base=ref.effective(ref.sid(p))
    runs=[]
    for r in p.xpath('./w:r[w:t]',namespaces=sx.NS):
        if not sx.txt(r).strip():continue
        rr=ref.resolve_fonts(sx.merge(base,sx.props(sx.child(r,'rPr'),sx.R_ATTR)),[])
        # Normalize equivalent on/off notation; learn direct emphasis as well as fonts.
        for k in ('b','bCs','i','iCs','caps'):
            enabled=k in rr and rr[k].get('val','1').lower() not in ('0','false','off')
            rr[k]={'val':'1' if enabled else '0'}
        runs.append(rr)
    check(runs and all(r==runs[0] for r in runs),'代表段落存在混合字符样式，请选择单一格式的样本。')
    item['r']=runs[0]
    check('sz' in item['r'] and 12<=int(item['r']['sz']['val'])<=144,'参考样本字号未识别或超出支持范围。')
    return item


def reviewed_body(path,name,review,root=None):
    ref,sha=open_reference(path)
    check(review.get('schema')==REVIEW and review.get('source_sha256')==sha and review.get('review_status')=='APPROVED','请核对并批准与当前参考文件绑定的正文角色映射。')
    section=review.get('section');rows=body_rows(ref,section)
    mapping=review.get('role_samples')
    check(isinstance(mapping,dict) and set(mapping)<=ROLES and 'body' in mapping,'至少明确选择正文样本。')
    profile=ref.extract(section);profile['source_sha256']=sha
    # Manual selection overrides only the approved roles, never numbering.
    used=set()
    for role,indexes in mapping.items():
        check(isinstance(indexes,list) and 1<=len(indexes)<=100,'每个角色需要1至100个代表段落。')
        samples=[]
        for i in indexes:
            check(type(i) is int and 0<=i<len(rows) and i not in used and rows[i][2],'段落索引重复、越界或结构不支持。')
            used.add(i);p=rows[i][0]
            item=reviewed_sample(ref,p)
            samples.append(item)
        # Require identical learned formatting rather than silently averaging
        # mixed styles. Separate sample identity and source style names.
        check(all((v['p'],v['r'])==(samples[0]['p'],samples[0]['r']) for v in samples),'同一角色样式不一致，请选择明确的代表段落：'+role)
        item=samples[0];item['samples']=len(samples);profile['roles'][role]=item
    # When manually mapping headings, do not invent a native heading list from
    # other headings in the source. Preserve new manuscript's printed labels.
    if any(k.startswith('heading') for k in mapping):profile['numbering']=[]
    profile['source_default_style']='Normal'
    for item in profile['roles'].values():
        item.pop('source_style_id',None);item.pop('source_style_name',None);item['notes']=[]
    _,notes=validate_body(profile)
    check(sx.digest(Path(path).read_bytes())==sha,'参考文件在学习期间发生变化。')
    result={'schema':templates.SCHEMA,'name':templates.name_key(name),'profile':profile,
            'reference_scope':'one reviewed representative section; selected paragraph formats only',
            'review_notes':notes+['Only explicitly reviewed roles have confirmed samples; all other roles are heuristic or fallback.'],
            'reviewed_roles':sorted(mapping),'status':'EXTRACTED_REVIEW_REQUIRED'}
    templates.atomic_json(templates.path_for(name,root),result)
    return result


def diagnose(path):
    """Report actual scoped checks, not a certification or an approval."""
    ref,sha=open_reference(path)
    items=ref.section_blocks();sections=[]
    for i,(_,blocks) in enumerate(items,1):
        row={'section':i,'paragraphs':sum(p.tag==sx.q('p') and bool(sx.txt(p).strip()) for p in blocks),
             'tables':sum(p.tag==sx.q('tbl') for p in blocks),
             'objects':sum(len(p.xpath('.//w:drawing|.//w:object|.//w:pict',namespaces=sx.NS)) for p in blocks)}
        try:
            profile=ref.extract(i);validate_body(profile)
            roles=profile['roles'];observed=sorted(k for k,v in roles.items() if v['origin']=='observed')
            counts=Counter(role for _,role,eligible in body_rows(ref,i) if eligible and role)
            row.update(status='CANDIDATE' if 'body' in observed else 'LIMITED',observed_roles=observed,
                       body_samples=roles['body']['samples'],reviewable_heading_candidates=sum(counts['heading'+str(j)] for j in (1,2,3)))
        except (ValueError,KeyError,TypeError) as exc:
            row.update(status='BLOCKED',reason=str(exc)[:300])
        sections.append(row)
    try:
        review=thesis_layout.inspect(path)
        # Check exact suggested mappings without saving or granting approval.
        try:
            _,layout=thesis_layout._prepare(path,review,preview=True)
            proposed={'status':'PASS','observed_roles':sorted(layout['formats']), 'unmapped_paragraphs':layout['unmapped_front_paragraphs']}
        except (ValueError,KeyError,TypeError) as exc:
            proposed={'status':'BLOCKED','reason':str(exc)[:300]}
        full={'status':'REVIEW_REQUIRED','suggested_mapping_check':proposed,'table_review_required':review['cover_table_review'] is not None}
    except (ValueError,KeyError,TypeError) as exc:
        full={'status':'BLOCKED','reason':str(exc)[:300]}
    candidates=[r['section'] for r in sections if r['status']=='CANDIDATE']
    if full['status']=='REVIEW_REQUIRED' and full['suggested_mapping_check']['status']=='PASS':route='REVIEW_THESIS'
    elif len(candidates)==1:route='REVIEW_BODY_SECTION'
    elif candidates:route='CHOOSE_BODY_SECTION'
    else:route='REVIEW_SAMPLES_OR_USE_BUILTIN'
    check(sx.digest(Path(path).read_bytes())==sha,'参考文件在检查期间发生变化。')
    return {'status':'PASS','scope':'read-only compatibility diagnosis; no template learned',
            'source_sha256':sha,'full_thesis':full,'sections':sections,'body_candidates':candidates,
            'recommended_next_step':route,'note':'建议不等于用户确认；正文候选仅代表观察到可提取的文字样式，不保证该节是正文。'}
