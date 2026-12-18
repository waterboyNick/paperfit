"""Reviewed cross-section typography; no source text, objects or list definitions copied."""
from __future__ import annotations

from copy import deepcopy
from decimal import Decimal, InvalidOperation
from pathlib import Path

from . import style_extraction as sx, templates

SCHEMA = 'paperfit-role-review/1'
ROLES = ('body','title','abstract','keywords','heading1','heading2','heading3','heading4','caption','cell','reference')
RULE_FIELDS = {'east_asia_font','latin_font','font_pt','bold','italic','align','first_line_chars',
               'left_indent_chars','right_indent_chars','line_spacing','before_pt','after_pt'}


def check(ok, message):
    if not ok:
        raise ValueError(message)


def reference(path):
    path=Path(path)
    check(path.suffix.lower()=='.docx','请选择可信的 DOCX 参考文档。')
    sha=sx.digest(path.read_bytes())
    ref=sx.Reference(path)
    check(sx.digest(path.read_bytes())==sha,'参考文件已改变，请重新检查。')
    return ref,sha


def simple_run(run):
    return (all(x.tag in {sx.q('rPr'),sx.q('t'),sx.q('lastRenderedPageBreak')} for x in run)
            and not run.xpath('./w:rPr/w:rStyle|./w:rPr/w:rPrChange|./w:rPr/w:vertAlign|./w:rPr/w:vanish|./w:rPr/w:position',namespaces=sx.NS)
            and bool(sx.txt(run).strip()))


def allowed_paragraph(p):
    return (p.tag==sx.q('p') and all(c.tag in {sx.q(k) for k in ('pPr','r','bookmarkStart','bookmarkEnd','proofErr')} for c in p)
            and not p.xpath('./w:pPr/w:sectPr|./w:pPr/w:framePr|.//w:pPrChange|.//w:rPrChange|.//w:ins|.//w:del|.//w:moveFrom|.//w:moveTo|.//w:sdt|.//w:fldChar|.//w:fldSimple|.//w:instrText|.//w:object|.//*[local-name()="oMath" or local-name()="oMathPara"]',namespaces=sx.NS))


def rows(ref):
    for section,(_,blocks) in enumerate(ref.section_blocks(),1):
        for block,p in enumerate(blocks):
            if p.tag!=sx.q('p') or not sx.txt(p).strip():
                continue
            yield section,block,p


def inspect(path):
    ref,sha=reference(path)
    result=[]
    for section,block,p in rows(ref):
        permitted=allowed_paragraph(p)
        runs=p.findall(sx.q('r'))
        eligible=[i for i,r in enumerate(runs) if simple_run(r)] if permitted else []
        numbered=bool(ref.num_info(p)[0]);level=ref.heading_level(p)
        if level is None and ref.name(ref.sid(p)).casefold().replace(' ','') in ('heading4','标题4'):
            level=4
        result.append({'section':section,'block':block,'preview':sx.txt(p)[:160],
                       'suggested_role':'heading'+str(level) if level else None,
                       'numbered':numbered,'eligible_runs':eligible,
                       'runs':[{'index':i,'preview':sx.txt(r)[:100]} for i,r in enumerate(runs) if i in eligible]})
    check(sx.digest(Path(path).read_bytes())==sha,'参考文件已改变，请重新检查。')
    return {'schema':SCHEMA,'source_sha256':sha,'review_status':'REVIEW_REQUIRED','geometry_section':None,
            'paragraphs':result,'role_samples':{},'rules':{},
            'note':'按实际角色核对分节和块索引；规则必须明确确认。短预览仅本地使用。'}


def sample(ref,p,choice,role):
    check(allowed_paragraph(p),'样本段落含不支持的结构。')
    numbered=bool(ref.num_info(p)[0])
    check(not numbered or role.startswith('heading'),'编号段落只能经确认作为标题样本。')
    runs=p.findall(sx.q('r'))
    selected=choice.get('runs')
    if selected is None:
        # Ignore empty text and cached page break markers only. Other non-text runs
        # require an explicit reviewed selection, not silent omission.
        selected=[i for i,r in enumerate(runs) if sx.txt(r).strip()]
        check(all(all(c.tag in {sx.q('rPr'),sx.q('t'),sx.q('lastRenderedPageBreak')} for c in r) for r in runs),
              '样本含非文字内容，请明确核对并选择普通文字 runs。')
    check(isinstance(selected,list) and selected and all(type(i) is int and 0<=i<len(runs) for i in selected)
          and len(selected)==len(set(selected)),'样本文字 run 索引无效。')
    check(all(simple_run(runs[i]) for i in selected),'所选 run 含不支持的文字格式或对象。')
    pp,base=ref.effective(ref.sid(p))
    pp=sx.merge(pp,sx.props(sx.child(p,'pPr'),sx.P_ATTR))
    # Learn typography only; do not copy paragraph pagination, list definitions,
    # tabs, fields, or character-style references from the source.
    pp={k:v for k,v in pp.items() if k in ('spacing','ind','jc')}
    pp.setdefault('ind',{'left':'0','right':'0','firstLine':'0','firstLineChars':'0'})
    rr=[]
    for i in selected:
        r=ref.resolve_fonts(sx.merge(base,sx.props(sx.child(runs[i],'rPr'),sx.R_ATTR)),[])
        r={k:v for k,v in r.items() if k in ('rFonts','sz','b','bCs','i','iCs')}
        check('sz' in r and 12<=int(r['sz']['val'])<=144,'样本字号未识别或超出范围。')
        check(all(r.get('rFonts',{}).get(k) for k in ('ascii','hAnsi','eastAsia')),'样本字体未完全解析。')
        for k in ('b','bCs','i','iCs'):
            r[k]={'val':'1' if k in r and r[k].get('val','1').lower() not in ('0','false','off') else '0'}
        rr.append(r)
    check(all(r==rr[0] for r in rr),'所选文字格式不一致，请选择单一格式的样本。')
    return {'origin':'observed','samples':1,'p':pp,'r':rr[0],'notes':[]},numbered


def scaled(value,factor,lo,hi):
    check(type(value) in (int,float),'格式数值必须为数字。')
    try:
        d=Decimal(str(value));v=d*factor
        check(d.is_finite() and lo<=d<=hi and v==v.to_integral_value(),'格式数值超出范围或精度不受支持。')
    except (InvalidOperation,OverflowError) as exc:
        raise ValueError('格式数值无效。') from exc
    return str(int(v))


def apply_rule(item,rule):
    check(isinstance(rule,dict) and set(rule)=={'source','values'} and rule['source'] in ('reference_instructions','user_confirmed'),
          '书面规范须注明经过确认的来源。')
    values=rule['values']
    check(isinstance(values,dict) and values and set(values)<=RULE_FIELDS,'存在不支持的格式规则。')
    p,r=item['p'],item['r'];before=deepcopy({'p':p,'r':r})
    for key in ('east_asia_font','latin_font'):
        if key in values:
            font=values[key]
            check(isinstance(font,str) and 0<len(font)<=80 and font.strip()==font and all(c.isprintable() for c in font),'字体名称无效。')
            for script in (('eastAsia',) if key=='east_asia_font' else ('ascii','hAnsi')):
                r.setdefault('rFonts',{})[script]=font
    if 'font_pt' in values:
        r['sz']={'val':scaled(values['font_pt'],2,6,72)}
    for key,short in (('bold','b'),('italic','i')):
        if key in values:
            check(type(values[key]) is bool,'加粗、斜体必须为布尔值。')
            for k in (short,short+'Cs'):r[k]={'val':'1' if values[key] else '0'}
    if 'align' in values:
        check(values['align'] in ('left','center','right','both'),'不支持的对齐方式。')
        p['jc']={'val':values['align']}
    if any(k in values for k in ('first_line_chars','left_indent_chars','right_indent_chars')):
        # The indent group is replaced as a unit: no stale twip/hanging values.
        check(all(k in values for k in ('first_line_chars','left_indent_chars','right_indent_chars')),
              '修正缩进时须明确首行、左侧和右侧三个字符数。')
        ind={}
        for k,a in (('first_line_chars','firstLine'),('left_indent_chars','left'),('right_indent_chars','right')):
            ind[a+'Chars']=scaled(values[k],100,0,20)
            ind[a]=str(round(Decimal(str(values[k]))*int(r['sz']['val'])*10))
        p['ind']=ind
    if 'line_spacing' in values:
        line=values['line_spacing']
        check(isinstance(line,dict) and set(line)=={'mode','value'} and line['mode'] in ('multiple','exact_pt','minimum_pt'),'行距模式无效。')
        exact=line['mode']!='multiple'
        p.setdefault('spacing',{}).update(line=scaled(line['value'],20 if exact else 240,6 if exact else .5,100 if exact else 4),lineRule={'minimum_pt':'atLeast','exact_pt':'exact','multiple':'auto'}[line['mode']])
    for key,a in (('before_pt','before'),('after_pt','after')):
        if key in values:
            p.setdefault('spacing',{}).update({a:scaled(values[key],20,0,120),a+'Autospacing':'0'})
    # Keep only changed formatting groups, never source strings or excerpts.
    changes={}
    for group,updated in (('p',p),('r',r)):
        for prop in updated:
            if before[group].get(prop)!=updated[prop]:
                changes[group+'.'+prop]={'before':before[group].get(prop),'after':deepcopy(updated[prop])}
    return changes


def learn(path,name,review,root=None):
    ref,sha=reference(path)
    check(isinstance(review,dict) and review.get('schema')==SCHEMA and review.get('source_sha256')==sha
          and review.get('review_status')=='APPROVED','请核对当前参考文件并批准角色与规则。')
    check(type(review.get('geometry_section')) is int,'请明确选择页面几何所在节。')
    profile=ref.extract(review['geometry_section'])
    mapping=review.get('role_samples');rules=review.get('rules')
    check(isinstance(mapping,dict) and isinstance(rules,dict) and set(mapping)|set(rules)<=set(ROLES)
          and 'body' in mapping,'必须明确选择正文样本；只支持已声明的排版角色。')
    lookup={(s,b):p for s,b,p in rows(ref)};approved={};provenance={};used=set()
    for role,choices in mapping.items():
        check(isinstance(choices,list) and 1<=len(choices)<=100,'每个角色需要1至100个样本。')
        samples=[];ids=[];numbered=False
        for c in choices:
            check(isinstance(c,dict) and {'section','block'}<=set(c)<={'section','block','runs'}
                  and type(c['section']) is int and type(c['block']) is int,'样本位置无效。')
            pos=(c['section'],c['block'])
            check(pos in lookup and pos not in used,'样本不存在或重复使用。')
            item,n=sample(ref,lookup[pos],c,role);numbered=numbered or n
            samples.append(item);ids.append(deepcopy(c));used.add(pos)
        check(all((x['p'],x['r'])==(samples[0]['p'],samples[0]['r']) for x in samples),'同一角色的样本格式不一致。')
        approved[role]=samples[0];approved[role]['samples']=len(samples)
        provenance[role]={'status':'REVIEWED_SAMPLE','samples':ids,'source_numbering_not_copied':numbered}
    profile['roles']=approved;profile['numbering']=[];profile['source_sha256']=sha;profile['source_default_style']='Normal'
    profile['reviewed_role_typography']=True
    profile['limitations']=['Reviewed cross-section typography only; selected section supplies page geometry.',
                            'No reference text, assets, native lists or front-matter structure copied.']
    if 'body' in rules:
        changes=apply_rule(approved['body'],rules['body'])
        provenance['body'].update(status='SAMPLE_AND_RULE',rule=deepcopy(rules['body']),changes=changes)
    base,_,_=sx.prepare(profile,page_mode='reference')
    for role,rule in rules.items():
        if role=='body':continue
        if role not in approved:
            check(isinstance(rule,dict) and isinstance(rule.get('values'),dict) and {'east_asia_font','font_pt'}<=set(rule['values']),
                  '没有样本时至少明确给出中文字体和字号。')
            p,r=base[role]
            approved[role]={'origin':'reviewed_rule','samples':0,'p':deepcopy(p),'r':deepcopy(r),'notes':[]}
            provenance[role]={'status':'RULE_ONLY','other_properties':'ENGINE_DEFAULTS_FROM_REVIEWED_BODY'}
        changes=apply_rule(approved[role],rule)
        if provenance[role]['status']!='RULE_ONLY':provenance[role]['status']='SAMPLE_AND_RULE'
        provenance[role].update(rule=deepcopy(rule),changes=changes)
    effective,geo,notes=sx.prepare(profile,page_mode='reference')
    m=geo['pgMar'];w=int(geo['pgSz']['w'])-sum(int(m.get(k,'0')) for k in ('left','right','gutter'))
    check(4800<=w<=15000 and all(int(m.get(k,'0'))>=0 for k in ('top','bottom','left','right','gutter'))
          and int(geo['pgSz']['h'])>int(m['top'])+int(m['bottom']),'参考页面几何不受支持。')
    for role in effective:
        if role not in provenance:provenance[role]={'status':'UNCONFIRMED_FALLBACK'}
    check(sx.digest(Path(path).read_bytes())==sha,'参考文件在学习期间发生变化。')
    item={'schema':templates.SCHEMA,'name':templates.name_key(name),'profile':profile,
          'role_provenance':provenance,'reference_scope':'reviewed roles across sections; one section geometry; no full-thesis replication',
          'review_notes':notes,'status':'EXTRACTED_REVIEW_REQUIRED'}
    templates.atomic_json(templates.path_for(name,root),item)
    return item
