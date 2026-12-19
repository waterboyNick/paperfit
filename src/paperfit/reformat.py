"""Conservative in-place-style migration into a NEW DOCX, never a content rebuild."""
from __future__ import annotations

from collections import Counter
from copy import deepcopy
from pathlib import Path
from .runtime import staging
import re
from zipfile import ZipFile, ZIP_DEFLATED

from lxml import etree as E
from . import style_extraction as sx

PART = 'word/document.xml'
W = sx.W
q = sx.q
# Only these direct formatting properties may be changed. List/field/character
# styles, emphasis, superscripts, breaks, and all object markup are retained.
P = ('spacing', 'ind', 'jc')
R = ('rFonts', 'sz', 'szCs')
ROLES = {'title', 'body', 'abstract', 'keywords', 'heading1', 'heading2', 'heading3',
         'caption', 'cell', 'reference', 'note'}
SCHEMA = 'paperfit-reformat-review/1'


def require(ok, message):
    if not ok:
        raise ValueError(message)


def paragraphs(doc):
    return list(doc.xpath('/w:document/w:body//w:p', namespaces=sx.NS))


def load(path):
    path = Path(path)
    require(path.suffix.lower() == '.docx', '仅支持可信的 DOCX 文件。')
    ref = sx.Reference(path)
    require(ref.doc.tag == q('document'), '不支持该 Word XML 类型。')
    require(not any(n.lower().startswith('_xmlsignatures/') for n in ref.pkg), '签名文档不能直接修改。')
    if 'word/settings.xml' in ref.pkg:
        settings = sx.xml(ref.pkg['word/settings.xml'])
        require(not any(p.get(q('enforcement'), '0') in ('1', 'true', 'on')
                        for p in settings.iter(q('documentProtection'))), '文档受编辑保护。')
    for n, data in ref.pkg.items():
        if n.endswith('.rels'):
            require(not any(x.get('TargetMode') == 'External' and
                            not x.get('Type', '').endswith('/hyperlink') for x in sx.xml(data)),
                    '存在外部资源关联；请先使用本地、安全的文档副本。')
    require(not list(ref.doc.iter(q('altChunk'))), '不支持外部导入内容（altChunk）。')
    return ref


def normalized(s):
    return re.sub(r'[\s_-]+', '', s).casefold()


def classify(ref, p):
    # Keep text boxes, content controls, tracked changes and nested structures
    # out of this operation, even when their inner paragraphs use Normal.
    if any(x.tag in {q(k) for k in ('sdt','ins','del','moveFrom','moveTo','txbxContent','customXml')}
           for x in p.iterancestors()) or any(x.tag in {q(k) for k in ('sdt','ins','del','moveFrom','moveTo','txbxContent','pPrChange','rPrChange')}
                                                for x in p.iterdescendants()):
        return None, 'protected_structure'
    if p.getparent().tag not in (q('body'), q('tc')):
        return None, 'unsupported_container'
    if sum(x.tag == q('tbl') for x in p.iterancestors()) > 1:
        return None, 'nested_table'
    if p.xpath('.//w:object|.//w:drawing|.//w:pict|.//*[local-name()="oMath" or local-name()="oMathPara"]', namespaces=sx.NS):
        return None, 'object_or_math_paragraph'
    if p.xpath('./w:pPr/w:sectPr|./w:pPr/w:framePr', namespaces=sx.NS):
        return None, 'section_or_frame_paragraph'
    t = sx.txt(p).strip()
    if not t:
        return None, 'empty_or_nontext'
    sid = ref.sid(p)
    n = normalized(ref.name(sid))
    if p.getparent().tag == q('tc'):
        return 'cell', 'table_cell'
    # Never interpret a field-based TOC as ordinary prose.
    if re.match(r'^(?:toc|目录)[0-9]*$', n) or re.search(r'\bTOC\b', ' '.join(p.xpath('.//w:instrText/text()|.//w:fldSimple/@w:instr', namespaces=sx.NS)), re.I):
        return None, 'toc'
    aliases = {
        'title': {'title','awtitle','awlearnedtitle','标题','论文标题'},
        'abstract': {'abstract','awabstract','awlearnedabstract','摘要'},
        'keywords': {'keywords','awkeywords','awlearnedkeywords','关键词'},
        'caption': {'caption','awcaption','awlearnedcaption','题注','图题','表题'},
        'reference': {'bibliography','awreference','awlearnedreference','参考文献','文献编号'},
        'note': {'awnote','awlearnednote','note','注释'},
        'body': {'normal','bodytext','awbody','awlearnedbody','正文'},
    }
    level = ref.heading_level(p)
    if level:
        return 'heading'+str(level), 'existing_heading'
    for role, names in aliases.items():
        if n in names and role != 'body':
            return role, 'named_style'
    if ref.num_info(p)[0]:
        return None, 'list_preserved'
    if n in aliases['body'] or sid == ref.default:
        if re.match(r'^(摘要|abstract)\s*[:：]', t, re.I):
            return 'abstract', 'explicit_prefix'
        if re.match(r'^(关键词|keywords)\s*[:：]', t, re.I):
            return 'keywords', 'explicit_prefix'
        if (len(t) < 90 and re.match(r'^(第[一二三四五六七八九十0-9]+[章节]|\d+(?:\.\d+)*[、.\s]|[图表]\s*\d|(?:figure|table)\s+\d)', t, re.I)
                or re.match(r'^\[\d+\]', t) or t in ('摘要','Abstract','参考文献','References','目录','致谢')):
            return None, 'ambiguous_role'
        return 'body', 'body_style'
    return None, 'unknown_style'


def section_members(ref):
    members={}
    for i,(_,blocks) in enumerate(ref.section_blocks(),1):
        for block in blocks:
            if block.tag==q('p'):
                members[block]=i
            for p in block.iterdescendants(q('p')):
                members[p]=i
    return members


def inspect(path):
    ref = load(path)
    members=section_members(ref)
    rows = []
    for i, p in enumerate(paragraphs(ref.doc)):
        role, reason = classify(ref, p)
        rows.append({'index': i, 'section':members.get(p), 'style': ref.name(ref.sid(p)), 'role': role,
                     'reason': reason, 'preview': sx.txt(p)[:160]})
    return {'schema': SCHEMA, 'source_sha256': sx.digest(Path(path).read_bytes()),
            'paragraphs': rows, 'overrides': {}, 'sections': len(list(ref.doc.iter(q('sectPr'))))}


def reviewed_overrides(source, review, size):
    if review is None:
        return {}
    require(review.get('schema') == SCHEMA and review.get('source_sha256') == sx.digest(Path(source).read_bytes()),
            '角色映射与当前原件不匹配，请重新检查。')
    result = {}
    require(isinstance(review.get('overrides'), dict), 'overrides 必须为对象。')
    for key, role in review['overrides'].items():
        require(isinstance(key,str) and re.fullmatch(r'0|[1-9][0-9]*',key) and int(key)<size,
                '段落索引不正确。')
        require(role in ROLES or role == 'preserve', '未知段落角色。')
        result[int(key)] = role
    return result


def plain_runs(p):
    allowed = {q(k) for k in ('rPr','t','tab','br','cr','noBreakHyphen','softHyphen')}
    return [r for r in p.xpath('./w:r|./w:hyperlink/w:r', namespaces=sx.NS)
            if r.find(q('t')) is not None and all(c.tag in allowed for c in r)]


def prop_container(node, tag):
    result = node.find(q(tag))
    if result is None:
        result = sx.elt(tag)
        node.insert(0,result)
    return result


def replace_props(parent, values, order):
    for key, attrs in values.items():
        old = parent.find(q(key))
        if old is not None:
            parent.remove(old)
        item = sx.elt(key, attrs)
        # Full order of the touched standard property relative to common OOXML
        # properties, retaining the relative order of all untouched siblings.
        for i,c in enumerate(parent):
            if sx.local(c.tag) in order and order.index(sx.local(c.tag)) > order.index(key):
                parent.insert(i,item)
                break
        else:
            parent.append(item)


P_ORDER = 'pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange'.split()
R_ORDER = 'rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange'.split()


def neutral(doc, changed, geometry):
    """Independent exact XML comparison after masking only allowed edits."""
    root = deepcopy(doc)
    ps = paragraphs(root)
    for i, edit in changed.items():
        p = ps[i]
        pp = p.find(q('pPr'))
        if pp is not None:
            for k in edit['p']:
                for x in pp.findall(q(k)):
                    pp.remove(x)
            if not len(pp) and not pp.attrib:
                p.remove(pp)
        runs = plain_runs(p)
        for j, keys in edit['r'].items():
            run = runs[j]
            rp = run.find(q('rPr'))
            if rp is not None:
                for k in keys:
                    for x in rp.findall(q(k)):
                        rp.remove(x)
                if not len(rp) and not rp.attrib:
                    run.remove(rp)
    if geometry:
        se = next(root.iter(q('sectPr')))
        for tag, attrs in geometry.items():
            e = se.find(q(tag))
            for a in attrs:
                e.attrib.pop(q(a),None)
    return E.tostring(root,method='c14n')


def geometry_change(doc, geo):
    sections = list(doc.iter(q('sectPr')))
    require(len(sections)==1, '多节文档暂只支持文字排版；不能自动统一页边距。')
    se = sections[0]
    cols = se.find(q('cols'))
    require(cols is None or (cols.get(q('num'),'1')=='1' and not len(cols)), '多栏文档暂只支持文字排版。')
    def width(g):
        return int(g['pgSz']['w'])-sum(int(g['pgMar'].get(k,'0')) for k in ('left','right','gutter'))
    old = {k: {sx.local(a): v for a,v in se.find(q(k)).attrib.items()} for k in ('pgSz','pgMar')}
    new = {k: {**old[k], **geo[k]} for k in old}
    new['pgSz']['orient'] = geo['pgSz'].get('orient', 'landscape' if int(new['pgSz']['w']) > int(new['pgSz']['h']) else 'portrait')
    require(4800 <= width(new) <= 15000 and int(new['pgSz']['h']) > int(new['pgMar']['top'])+int(new['pgMar']['bottom']), '模板页面可用区域异常。')
    require(all(int(new['pgMar'].get(k,'0'))>=0 for k in ('left','right','top','bottom','gutter')), '不支持负页边距。')
    if any(old[k]!=new[k] for k in old):
        require(not doc.xpath('.//*[local-name()="anchor" or local-name()="pict" or local-name()="txbxContent"]'), '存在浮动对象；保留原页面布局。')
        require(not (width(new)<width(old) and doc.xpath('.//w:tbl|.//w:object|.//w:drawing|.//*[local-name()="oMath"]',namespaces=sx.NS)), '缩窄页面可能导致表格或公式溢出；保留原页面布局。')
    changed = {}
    for k in old:
        values = {a:v for a,v in new[k].items() if old[k].get(a)!=v}
        if values:
            for a,v in values.items():
                se.find(q(k)).set(q(a),v)
            changed[k] = values
    return changed


def chinese_layout():
    """Read the very same Word styles built for CN_REPORT. No external reference."""
    from docx import Document
    from .word_engine import Builder, PROFILES
    doc=Document()
    Builder.configure_layout(doc,PROFILES['CN_REPORT'],True)
    names={'body':'Normal', **{f'heading{i}':f'Heading {i}' for i in range(1,5)}}
    effective={}
    for role in sorted(ROLES | {'heading4'}):
        style=doc.styles[names.get(role,'AW '+role.title())].element
        pp=sx.props(sx.child(style,'pPr'),sx.P_ATTR)
        rp=sx.props(sx.child(style,'rPr'),sx.R_ATTR)
        if role.startswith('heading'):
            pp.setdefault('jc',{'val':'left'})
        effective[role]=(pp,rp)
    sec=doc.sections[0]._sectPr
    geo=sx.props(sec,{'pgSz':{'w','h'},'pgMar':{'top','bottom','left','right','footer'}})
    return effective,geo


def basic_role(ref,p,reason):
    """Only recover roles with strong evidence. Never reinterpret protected objects."""
    if reason=='unknown_style' and normalized(ref.name(ref.sid(p))) in ('heading4','标题4'):
        return 'heading4'
    if reason!='ambiguous_role':
        return None
    text=sx.txt(p).strip()
    if re.fullmatch(r'\[\d+\]\s+.+',text):
        return 'reference'
    if re.fullmatch(r'(?:图|表)\s*\d+(?:[.-]\d+)*\s+.+',text):
        return 'caption'
    return None


def apply(source, profile, output, *, review=None, page_layout=False, section_index=None):
    source, output = Path(source), Path(output)
    require(output.suffix.lower()=='.docx' and source.resolve()!=output.resolve() and not output.exists(), '请使用新的 DOCX 输出路径。')
    source_hash = sx.digest(source.read_bytes())
    ref = load(source)
    original = ref.doc
    doc = deepcopy(original)
    builtin=profile is None
    if builtin:
        effective,geo=chinese_layout()
    else:
        effective, geo, _ = sx.prepare(profile,page_mode='reference')
    ps = paragraphs(doc)
    overrides = reviewed_overrides(source,review,len(ps))
    members=section_members(ref)
    if section_index is not None:
        require(type(section_index) is int and 1<=section_index<=len(ref.section_blocks()), '目标分节序号不正确。')
    changed = {}
    counts = Counter()
    preserved = Counter()
    # Apply only role mappings grounded in the learned profile. No guessed
    # fallback typography for roles the reference did not contain.
    observed = set(effective) if builtin else {k for k,v in profile['roles'].items() if v['origin']=='observed'}
    observed.add('body')
    blocked = {'protected_structure','unsupported_container','nested_table','object_or_math_paragraph','section_or_frame_paragraph','empty_or_nontext','toc','list_preserved'}
    for i,(p, old) in enumerate(zip(ps,paragraphs(original),strict=True)):
        if section_index is not None and members.get(old)!=section_index:
            require(i not in overrides, f'段落 {i} 不在所选分节内。')
            preserved['outside_selected_section']+=1
            continue
        role, reason = classify(ref,old)
        if builtin and role is None:
            role=basic_role(ref,old,reason)
        if builtin and role=='body':
            text=sx.txt(old).strip()
            if text in ('原创性声明','论文使用授权书','中文摘要','英文摘要') or re.fullmatch(r'附录\s*[A-Z0-9一二三四五六七八九十]+(?:\s+.*)?',text):
                role,reason=None,'front_heading'
            elif i<20 and (re.match(r'^(?:教学点|专业|学生姓名|姓名|学号|导师|指导教师|指导老师|学院|班级|日期)\s*[:：]',text)
                           or re.fullmatch(r'\d{4}年\d{1,2}月(?:\d{1,2}日)?',text)):
                role,reason=None,'cover_metadata'
        if i in overrides:
            selected = overrides[i]
            if selected == 'preserve':
                preserved['explicit_preserve']+=1
                continue
            require(reason not in blocked, f'段落 {i} 的结构不支持重排。')
            role = selected
        if role is None or role not in observed:
            preserved[reason if role is None else 'role_not_observed_in_template']+=1
            continue
        pp,rp = effective[role]
        pvals = {k:pp[k] for k in P if k in pp}
        if ref.num_info(old)[0]:
            pvals.pop('ind',None)
        # Existing styles and numbering remain; only direct typography changes.
        edit = {'p':list(pvals),'r':{}}
        if pvals:
            replace_props(prop_container(p,'pPr'),pvals,P_ORDER)
        for j,run in enumerate(plain_runs(p)):
            vals = {k:rp[k] for k in R if k in rp}
            oldrp = run.find(q('rPr'))
            # Preserve explicit relative sizing of superscript/subscript and
            # special symbol fonts. Their content/character roles are semantic.
            if oldrp is not None and oldrp.find(q('vertAlign')) is not None:
                vals.pop('sz',None);vals.pop('szCs',None)
            if oldrp is not None and oldrp.find(q('rStyle')) is not None:
                continue
            if oldrp is not None and oldrp.find(q('rFonts')) is not None:
                names = oldrp.find(q('rFonts')).attrib.values()
                if any(normalized(n) in ('symbol','wingdings','wingdings2','wingdings3','webdings') for n in names):
                    continue
            if vals:
                replace_props(prop_container(run,'rPr'),vals,R_ORDER)
                edit['r'][j] = list(vals)
        changed[i]=edit
        counts[role]+=1
    require(changed or page_layout, '没有可安全重排的段落；请检查角色映射和模板。')
    # Use CN_REPORT paper size for simple single-section drafts. Do not resize
    # existing figures, tables, floating anchors, section or column layouts.
    section=doc.find(q('body')+'/'+q('sectPr'))
    auto_page=(builtin and section_index is None and section is not None
               and len(list(doc.iter(q('sectPr'))))==1
               and all(section.find(q(k)) is not None for k in ('pgSz','pgMar'))
               and section.find(q('pgSz')).get(q('orient'),'portrait')=='portrait'
               and not doc.xpath('.//w:tbl|.//w:object|.//w:drawing|.//w:pict|.//w:txbxContent|'
                                 './/w:cols[@w:num>1 or w:col]|.//*[local-name()="oMath"]',namespaces=sx.NS))
    geometry = geometry_change(doc,geo) if page_layout or auto_page else {}
    require(neutral(original,changed,geometry)==neutral(doc,changed,geometry), '非排版 XML 结构发生变化，拒绝输出。')
    output.parent.mkdir(parents=True,exist_ok=True)
    with staging(output.parent) as td:
        staged=Path(td)/'reformatted.docx'
        with ZipFile(staged,'w',ZIP_DEFLATED) as z:
            for n,b in ref.pkg.items():
                z.writestr(n,sx.serial(doc) if n==PART else b)
        reread=sx.package(staged)
        require(ref.pkg.keys()==reread.keys() and all(ref.pkg[n]==reread[n] for n in ref.pkg if n!=PART), '非正文包部件发生变化。')
        require(neutral(original,changed,geometry)==neutral(sx.xml(reread[PART]),changed,geometry), '回读结构校验失败。')
        require(sx.digest(source.read_bytes())==source_hash and not output.exists(), '原文件或输出路径发生变化。')
        staged.replace(output)
    return {'status':'PASS','output':str(output),'scope':'conservative typography; not complete template conformity',
            'source_sha256':source_hash,'roles_formatted':dict(counts),'preserved_paragraphs':dict(preserved),
            'section_index':section_index,'page_layout_changed':bool(geometry),'unchanged_parts':len(ref.pkg)-1,
            'native_ole_parts_preserved':sum(n.startswith('word/embeddings/') for n in ref.pkg),
            'nonformat_xml_equal':True,'reference_conversion':'NOT_PERFORMED','desktop_word':'NOT_RUN',
            'limitations':['Original fields, headings/lists, equations, images, table geometry and non-main-story content retained.',
                           'Bold/italic/color, character-styled runs and object paragraphs retained; unknown roles require review.',
                           'Pagination may change; visual conformity requires review.']}
