"""Local evidence for the host agent. Never follow external relationships."""
from io import BytesIO
import json
from zipfile import ZipFile, ZIP_DEFLATED
from lxml import etree as ET
from PIL import Image
from . import crossref_gate as gate, reformat, style_extraction as sx
from .reformat import require

RELS = 'word/_rels/document.xml.rels'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
IMAGE = R[1:-1] + '/image'
VML = '{urn:schemas-microsoft-com:vml}imagedata'
SCHEMA = 'paperfit-manuscript/1'


def spaces(doc):
    for i, p in enumerate(doc.iter(sx.q('p'))):
        text = sx.txt(p)
        m = gate.CAPTION.match(text)
        if not m or m.end() == len(text) or not text[m.end()].isalpha():
            continue
        if not gate._adjacent(p, gate.kind(m[1])):
            continue
        if p.xpath('.//w:fldChar|.//w:fldSimple|.//w:instrText|.//w:ins|.//w:del', namespaces=sx.NS):
            continue
        offset = m.end()
        for node in p.iter(sx.q('t')):
            if offset < len(node.text or ''):
                if node.getparent().getparent() is p and node.getparent().tag == sx.q('r'):
                    yield i, node, offset, text[:160]
                break
            offset -= len(node.text or '')


def images(pkg, doc, rels):
    by_id = {x.get('Id'): x for x in rels}
    require(len(by_id) == len(rels), '图片关系标识重复。')
    for key, link in by_id.items():
        if link.get('Type') != IMAGE or link.get('TargetMode') != 'External':
            continue
        uses = [(n, a) for n in doc.iter() for a, v in n.attrib.items() if v == key]
        if len(uses) != 1:
            continue
        node, attr = uses[0]
        if node.tag != VML or attr != R+'href':
            continue
        local = by_id.get(node.get(R+'id'))
        if local is None or local.get('Type') != IMAGE or local.get('TargetMode','Internal') != 'Internal':
            continue
        part = 'word/' + local.get('Target','')
        if not part.startswith('word/media/') or '..' in part or part not in pkg:
            continue
        try:
            with Image.open(BytesIO(pkg[part]), formats=['JPEG','PNG']) as im:
                if im.width * im.height > 25000000:
                    continue
                im.load()
                yield key, node, link, dict(part=part, size=list(im.size), sha256=sx.digest(pkg[part]))
        except (OSError, ValueError, Image.DecompressionBombError):
            continue


def fingerprint(report):
    rows = [report['issues'], report['static_tokens']]
    return sx.digest(json.dumps(rows, sort_keys=True).encode())


def evidence(doc):
    audit = gate.audit_root(doc)
    ps = list(doc.iter(sx.q('p')))
    context = {}
    for row in audit['issues'] + audit['static_tokens']:
        i = row.get('paragraph')
        if isinstance(i,int) and 0 <= i < len(ps):
            start = max(0, row.get('start',0)-70)
            context[str(i)] = dict(previous=sx.txt(ps[i-1])[-60:] if i else '',
                                   text=sx.txt(ps[i])[start:start+160],
                                   following=sx.txt(ps[i+1])[:60] if i+1<len(ps) else '')
    return dict(audit=audit, context=context, review_id=fingerprint(audit),
                labels=[dict(paragraph=i,kind=k,number=n,text=sx.txt(p)[:100])
                        for i,p,role,k,n,*_ in gate.candidates(doc) if role=='label'],
                short_paragraphs={str(i):sx.txt(p) for i,p in enumerate(ps)
                                  if p.getparent().tag==sx.q('body') and 0<len(sx.txt(p).strip())<=60})


def prepare(source, path, plan, diagnose):
    sha = sx.digest(source.read_bytes())
    pkg = sx.package(source)
    reformat.require_editable(pkg)
    doc = sx.xml(pkg[gate.PART])
    rels = sx.xml(pkg[RELS]) if RELS in pkg else []
    candidates = {str(i):(n,k,t) for i,n,k,t in spaces(doc)}
    local = {key:(n,l,data) for key,n,l,data in images(pkg,doc,rels)}
    if plan is None:
        require(diagnose, '缺少初稿复核。')
        plan = dict(schema=SCHEMA, source_sha256=sha, caption_spaces={}, embedded_images={})
    require(isinstance(plan,dict) and plan.get('schema')==SCHEMA and plan.get('source_sha256')==sha
            and not set(plan)-{'schema','source_sha256','caption_spaces','embedded_images','draft','links','sections'},
            '请重新核对初稿和复核文件。')
    for field, options in [('caption_spaces',candidates), ('embedded_images',local)]:
        decisions = plan.get(field,{})
        require(isinstance(decisions,dict) and all(k in options and isinstance(v,str) and v.strip()
                for k,v in decisions.items()), '操作缺少判断依据或与当前候选不符。')
    for key in plan.get('caption_spaces',{}):
        node, k, _ = candidates[key]
        node.text = node.text[:k]+' '+node.text[k:]
        node.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
    for key in plan.get('embedded_images',{}):
        node, link, _ = local[key]
        del node.attrib[R+'href']
        rels.remove(link)
    require(sx.digest(source.read_bytes()) == sha, '初稿已变更。')
    if 'links' in plan:
        from . import reviewed_links
        reviewed_links.apply(doc,plan['links'])
    if plan.get('sections'):
        from copy import deepcopy
        section_aliases(deepcopy(doc),plan['sections'])
    if diagnose:
        return dict(status='REVIEW_REQUIRED', next_action='REVIEW_MANUSCRIPT', plan=plan,
                    caption_candidates={k:v[2] for k,v in candidates.items()},
                    embedded_candidates={k:v[2] for k,v in local.items()}, **evidence(doc))
    if plan.get('caption_spaces') or plan.get('embedded_images') or 'links' in plan:
        pkg[gate.PART] = ET.tostring(doc, encoding='UTF-8', xml_declaration=True)
        if plan.get('embedded_images'):
            pkg[RELS] = ET.tostring(rels, encoding='UTF-8', xml_declaration=True)
        with ZipFile(path,'x',ZIP_DEFLATED) as z:
            for name, data in pkg.items():
                z.writestr(name,data)
        reformat.load(path)
        return path
    return source


def unchanged_draft(source, result, audit, decision):
    """Only permit an explicitly labelled review copy with unchanged source findings."""
    if not isinstance(decision,dict) or not isinstance(decision.get('reason'),str) or not decision['reason'].strip():
        return False
    if audit['layout_risk_audit']['status'] != 'PASS':
        return False
    before = sx.package(source)
    after = sx.package(result)
    a,b = (sx.xml(pkg[gate.PART]) for pkg in (before,after))
    baseline = gate.audit_root(a)
    if decision.get('review_id') != fingerprint(baseline) or baseline != audit['cross_reference_audit']:
        return False
    def content(doc):
        return [(sx.txt(p),gate.view(p)[0]) for p in doc.iter(sx.q('p'))]
    return content(a)==content(b) and all(after.get(k)==v for k,v in before.items() if k!=gate.PART)


def section_aliases(doc, choices):
    """Normalize reviewed standalone section labels on the temporary import tree."""
    roles={'abstract':'摘要','abstract_en':'Abstract','bibliography':'参考文献'}
    ps=list(doc.iter(sx.q('p')))
    require(isinstance(choices,dict) and set(choices)<=set(roles), '未知章节标记。')
    last=-1
    for role,label in roles.items():
        if role not in choices:
            continue
        choice=choices[role]
        require(isinstance(choice,dict) and set(choice)=={'paragraph','text','reason'} and
                isinstance(choice['reason'],str) and choice['reason'].strip(),'缺少段落判断依据。')
        i=choice['paragraph']
        require(type(i) is int and last<i<len(ps) and i>0,'章节标记顺序错误。')
        p=ps[i]
        text=''.join(t.text or '' for t in p.iter(sx.q('t')))
        require(p.getparent().tag==sx.q('body') and text==choice['text'] and 0<len(text.strip())<=40
                and not any(c in text for c in '。！？；，[]【】')
                and all(x.tag in (sx.q('pPr'),sx.q('r')) for x in p)
                and all(x.tag in (sx.q('rPr'),sx.q('t')) for r in p.findall(sx.q('r')) for x in r),
                '仅接受经原文核对的独立短标题。')
        ts=list(p.iter(sx.q('t')))
        ts[0].text=label
        for node in ts[1:]:
            node.text=''
        last=i
