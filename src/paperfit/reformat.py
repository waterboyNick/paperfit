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
ROLES = {'title', 'body', 'abstract', 'keywords', 'heading1', 'heading2', 'heading3', 'heading4',
         'caption', 'cell', 'reference', 'note'}
SCHEMA = 'paperfit-reformat-review/1'


def require(ok, message):
    if not ok:
        raise ValueError(message)


def paragraphs(doc):
    return list(doc.xpath('/w:document/w:body//w:p', namespaces=sx.NS))


def require_editable(parts):
    require(not any(n.lower().startswith('_xmlsignatures/') for n in parts), '签名文档不能直接修改。')
    if 'word/settings.xml' in parts:
        settings = sx.xml(parts['word/settings.xml'])
        require(not any(p.get(q('enforcement'), '0') in ('1', 'true', 'on')
                        for p in settings.iter(q('documentProtection'))), '文档受编辑保护。')


def load(path):
    path = Path(path)
    require(path.suffix.lower() == '.docx', '仅支持可信的 DOCX 文件。')
    ref = sx.Reference(path)
    require(ref.doc.tag == q('document'), '不支持该 Word XML 类型。')
    require_editable(ref.pkg)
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
    tables=[dict(index=i,rows=len(t.findall(q('tr'))),
                 columns=len(t.xpath('./w:tblGrid/w:gridCol',namespaces=sx.NS)),
                 preview=[sx.txt(c)[:48] for c in t.xpath('./w:tr[1]/w:tc',namespaces=sx.NS)[:8]])
            for i,t in enumerate(ref.doc.findall('./w:body/w:tbl',sx.NS))]
    return {'schema': SCHEMA, 'tables':tables, 'source_sha256': sx.digest(Path(path).read_bytes()),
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


def geometry_change(doc, geo, *, measured=False):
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
        require(not (not measured and width(new)<width(old) and doc.xpath('.//w:tbl|.//w:object|.//w:drawing|.//*[local-name()="oMath"]',namespaces=sx.NS)), '缩窄页面可能导致表格或公式溢出；保留原页面布局。')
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
    for role in sorted(ROLES):
        style=doc.styles[names.get(role,'AW '+role.title())].element
        pp=sx.props(sx.child(style,'pPr'),sx.P_ATTR)
        rp=sx.props(sx.child(style,'rPr'),sx.R_ATTR)
        if role.startswith('heading'):
            pp.setdefault('jc',{'val':'left'})
        effective[role]=(pp,rp)
    sec=doc.sections[0]._sectPr
    geo=sx.props(sec,{'pgSz':{'w','h'},'pgMar':{'top','bottom','left','right','footer'}})
    return effective,geo


def _short_label(text):
    return 1 <= len(text) <= 65 and not re.search(r'[，。；;！？!?]|\.{2,}|…|[.:：]$',text)


def builtin_roles(ref, ps, roles):
    """Resolve plain-text roles by context. Keep unsupported structures untouched."""
    from .auto_cover import LABEL
    from .draft import declaration_title
    from .crossref_gate import _adjacent

    result=roles.copy()
    visible=[i for i,p in enumerate(ps) if p.getparent().tag==q('body') and sx.txt(p).strip()]
    texts={i:sx.txt(ps[i]).strip() for i in visible}
    candidates={}
    abstract_starts=[]
    abstract_ends=set()
    for pos,i in enumerate(visible):
        p=ps[i]
        role,reason=roles[i]
        if reason=='unknown_style' and normalized(ref.name(ref.sid(p))) in ('heading4','标题4'):
            result[i]='heading4','existing_heading'
        if role=='keywords':
            abstract_ends.add(pos)
        if reason not in ('body_style','ambiguous_role','explicit_prefix','existing_heading'):
            continue
        if p.xpath('.//w:instrText|.//w:fldChar|.//w:fldSimple|.//w:br|.//w:tab', namespaces=sx.NS):
            continue
        t=texts[i]
        compact=''.join(t.split()).casefold()
        if reason!='existing_heading':
            if pos<20 and (LABEL.match(compact) or re.fullmatch(r'\d{4}年\d{1,2}月(?:\d{1,2}日)?',compact)):
                result[i]=None,'cover_metadata'
                continue
            if re.match(r'^(?:【关键词】|关键词[：:]|【keywords】|keywords[：:])',compact):
                result[i]='keywords','explicit_prefix'
                abstract_ends.add(pos)
                continue
            if re.match(r'^(?:【摘要】|摘要[：:]|【abstract】|abstract[：:]).+',compact):
                result[i]='abstract','explicit_prefix'
                continue
            if re.fullmatch(r'\[\d+\]\s+.+',t):
                result[i]='reference','numbered_reference'
                continue
            caption=re.fullmatch(r'(图|表|figure|table)\s*\d+(?:[.-]\d+)*[\s:：]+.+',t,re.I)
            if caption and _adjacent(p,'Figure' if caption[1].lower() in ('图','figure') else 'Table'):
                result[i]='caption','numbered_caption'
                continue
            if reason=='ambiguous_role' and re.match(r'^[图表]\s*\d',t) and t.endswith('。'):
                result[i]='body','sentence'
                continue
            if compact.rstrip('：:') in ('摘要','中文摘要','英文摘要','abstract'):
                result[i]='heading1','abstract_heading'
                abstract_starts.append(pos)
                continue
            if (compact in ('参考文献','references','致谢','acknowledgements','acknowledgments')
                    or declaration_title(t)
                    or (_short_label(t) and re.fullmatch(r'附录(?:\s*[A-Z0-9一二三四五六七八九十]+(?:\s+.+)?)?',t))):
                result[i]='heading1','section_label'
                continue
        # Require a title after the marker. Avoid turning a sentence mentioning
        # a chapter, an isolated decimal quantity or a numbered list into headings.
        chapter=re.fullmatch(r'第\s*([一二三四五六七八九十百零〇两\d]+)\s*([章节])(?:\s+|[：:、])(.+)',t)
        if chapter and _short_label(chapter[3]):
            if reason!='existing_heading':
                result[i]=('heading1' if chapter[2]=='章' else 'heading2'),'chapter_label'
            continue
        decimal=re.fullmatch(r'([1-9]\d?(?:[.．][1-9]\d?){0,3})\s+(.+)',t)
        if (decimal and _short_label(decimal[2]) and re.match(r'[\u3400-\u9fffA-Za-z]',decimal[2])
                and not re.match(r'^(?:[kcmμ]?m|kg|[km]?g|h|hz|s|ms|ml|l|v|w|kwh)\b',decimal[2],re.I)):
            candidates[i]=tuple(decimal[1].replace('．','.').split('.'))

    # Hierarchy provides the evidence for a manually typed decimal outline.
    parents={n[:-1] for n in candidates.values()}
    active={}
    for i in visible:
        n=candidates.get(i)
        if result[i][0]=='heading1':
            active={1:n} if n else {}
            if result[i][1] in ('chapter_label','existing_heading') and not n:
                active[1]=None   # Chinese chapter marker or Word heading
        if not n:
            continue
        level=len(n)
        if (level==1 and n in parents or
                level>1 and level-1 in active and active[level-1] in (None,n[:-1]) or
                roles[i][0]=='heading'+str(level)):
            active={k:v for k,v in active.items() if k<level}
            active[level]=n
            if roles[i][1]!='existing_heading':
                result[i]='heading'+str(level),'decimal_outline'

    # A keywords line bounds the abstract. Without a closing marker only the
    # immediately following prose paragraph can be classified confidently.
    for start in abstract_starts:
        block=[]
        for pos in range(start+1,len(visible)):
            i=visible[pos]
            if result[i][1]!='body_style':
                if pos in abstract_ends:
                    for j in block:
                        result[j]='abstract','abstract_body'
                break
            block.append(i)
        if block:
            result[block[0]]='abstract','abstract_body'

    # A short first line only becomes a title with corroborating front matter
    # or a real chapter marker. Do not guess a title for an ordinary paragraph.
    if visible:
        first=visible[0]
        if (result[first][1]=='body_style' and _short_label(texts[first])
                and not ps[first].xpath('.//w:fldChar|.//w:fldSimple|.//w:br|.//w:tab',namespaces=sx.NS)
                and not any(r=='title' for r,_ in roles)):
            following=visible[1:4]
            bylines=[]
            for i in following:
                role,reason=result[i]
                if reason=='cover_metadata' or role=='abstract' or (role=='heading1' and reason!='section_label'):
                    result[first]='title','title_context'
                    for j in bylines:
                        result[j]=None,'cover_metadata'
                    break
                if reason!='body_style' or not re.fullmatch(r'[\u3400-\u9fff·]{2,5}',texts[i]):
                    break
                bylines.append(i)
    return result


def page_footer(pkg, doc):
    """Add only a missing single-section PAGE footer, without re-saving any source parts."""
    from docx import Document
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.opc.constants import NAMESPACE as NS, RELATIONSHIP_TYPE as RT, CONTENT_TYPE as CT
    from docx.shared import Pt
    from .word_engine import field

    section=doc.find(q('body')+'/'+q('sectPr'))
    relpath='word/_rels/document.xml.rels'
    typespath='[Content_Types].xml'
    part='word/footer1.xml'
    if (section is None or len(list(doc.iter(q('sectPr'))))!=1 or relpath not in pkg
            or any(section.find(q(k)) is not None for k in ('footerReference','titlePg','pgNumType','sectPrChange'))
            or any(re.fullmatch(r'word/footer\d*\.xml',name,re.I) for name in pkg)):
        return {}
    settings=sx.xml(pkg['word/settings.xml']) if 'word/settings.xml' in pkg else None
    if settings is not None and settings.find(q('evenAndOddHeaders')) is not None:
        return {}
    rels=sx.xml(pkg[relpath])
    types=sx.xml(pkg[typespath])
    if (any(x.get('Type')==RT.FOOTER for x in rels)
            or any(x.get('ContentType')==CT.WML_FOOTER or x.get('PartName')=='/'+part for x in types)):
        return {}
    # A page number in a custom header is already sufficient. Don't duplicate it.
    for name,raw in pkg.items():
        if re.fullmatch(r'word/header\d*\.xml',name,re.I):
            codes=sx.xml(raw).xpath('.//w:instrText/text()|.//w:fldSimple/@w:instr',namespaces=sx.NS)
            if re.search(r'\bPAGE\b',''.join(codes),re.I):
                return {}
    ids={x.get('Id') for x in rels}
    rid=next('rId'+str(i) for i in range(1,len(ids)+2) if 'rId'+str(i) not in ids)
    rel=E.SubElement(rels,'{'+NS.OPC_RELATIONSHIPS+'}Relationship',Id=rid,Type=RT.FOOTER,Target='footer1.xml')
    override=E.SubElement(types,'{'+NS.OPC_CONTENT_TYPES+'}Override',PartName='/'+part,ContentType=CT.WML_FOOTER)
    footer=Document().sections[0].footer
    p=footer.paragraphs[0]
    p.style=None  # avoid references to an absent or customized Footer style
    p.alignment=WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent=Pt(0)
    p.paragraph_format.space_before=p.paragraph_format.space_after=Pt(0)
    p.paragraph_format.line_spacing=1.0
    field(p,'PAGE',1)
    p._p.xpath('.//w:fldChar')[0].set(q('dirty'),'true')
    node=sx.elt('footerReference',{'type':'default'})
    node.set('{'+sx.R+'}id',rid)
    section.insert(len(section.findall(q('headerReference'))),node)
    extra={part:sx.serial(footer._element),relpath:sx.serial(rels),typespath:sx.serial(types)}
    for path,child in ((relpath,rel),(typespath,override)):
        root=child.getparent()
        root.remove(child)
        require(E.tostring(root,method='c14n')==E.tostring(sx.xml(pkg[path]),method='c14n'),
                '原有部件关系或类型发生变化。')
    return extra


def apply(source, profile, output, *, review=None, page_layout=False, section_index=None, publication=False, keep_story=False):
    source, output = Path(source), Path(output)
    require(output.suffix.lower()=='.docx' and source.resolve()!=output.resolve() and not output.exists(), '请使用新的 DOCX 输出路径。')
    source_hash = sx.digest(source.read_bytes())
    ref = load(source)
    original = ref.doc
    doc = deepcopy(original)
    builtin=profile is None
    if publication:
        from . import basic_layout
        require(builtin and section_index is None and not page_layout, '自动页面适配只适用于基础版整稿。')
        policy=basic_layout.options(review)
    if builtin:
        effective,geo=chinese_layout()
    else:
        effective, geo, _ = sx.prepare(profile,page_mode='reference')
    ps = paragraphs(doc)
    overrides = reviewed_overrides(source,review,len(ps))
    if publication:
        protected={ps[i] for i,v in overrides.items() if v=='preserve'}
        tables=basic_layout.candidates(doc,policy,protected)
        headers={p for table in tables for p in table.find(q('tr')).iter(q('p'))}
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
    originals=paragraphs(original)
    roles=[classify(ref,p) for p in originals]
    if builtin:
        roles=builtin_roles(ref,originals,roles)
    blocked = {'protected_structure','unsupported_container','nested_table','object_or_math_paragraph','section_or_frame_paragraph','empty_or_nontext','toc','list_preserved'}
    for i,(p, old) in enumerate(zip(ps,originals,strict=True)):
        if section_index is not None and members.get(old)!=section_index:
            require(i not in overrides, f'段落 {i} 不在所选分节内。')
            preserved['outside_selected_section']+=1
            continue
        role, reason = roles[i]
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
        if publication and role=='cell' and i not in overrides:
            table=next(p.iterancestors(q('tbl')),None)
            if table not in tables:
                preserved['original_table']+=1
                continue
        pp,rp = effective[role]
        pvals = {k:pp[k] for k in P if k in pp}
        heading=builtin and (role=='title' or role.startswith('heading'))
        if heading and publication and policy.get('headings')=='preserve':
            preserved['heading']+=1
            continue
        if heading:
            pr=old.find(q('pPr'))
            for key in ('keepNext','keepLines'):
                if sx.child(pr,key) is None and key in pp:
                    pvals[key]=pp[key]
            if role.startswith('heading') and reason!='existing_heading' and sx.child(pr,'outlineLvl') is None:
                pvals['outlineLvl']={'val':str(int(role[-1])-1)}
        if ref.num_info(old)[0]:
            pvals.pop('ind',None)
        # Existing styles and numbering remain; only direct typography changes.
        edit = {'p':list(pvals),'r':{}}
        if pvals:
            replace_props(prop_container(p,'pPr'),pvals,P_ORDER)
        if publication and role=='title':
            from .finish_copy import inherited_title,clean_title
            if inherited_title(ref,old):
                clean_title(p)
                edit['p'].append('pBdr')
        for j,run in enumerate(plain_runs(p)):
            vals = {k:rp[k] for k in R if k in rp}
            oldrp = run.find(q('rPr'))
            if publication and role=='cell' and p in headers:
                # Removing colored header shading requires a visible foreground.
                vals.update(color=rp['color'],b={'val':'1'},bCs={'val':'1'})
            if heading:
                if publication:
                    vals.update(color=rp['color'],i={'val':'0'},iCs={'val':'0'})
                for key in ('b','bCs'):
                    if key in rp and (publication or sx.child(oldrp,key) is None):
                        vals[key]=rp[key]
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
    require(changed or page_layout or (publication and tables), '没有可安全重排的段落；请检查角色映射和模板。')
    # The conservative reformat command only changes paper for plain drafts.
    # The end-user format path separately measures eligible inline content.
    section=doc.find(q('body')+'/'+q('sectPr'))
    auto_page=(builtin and section_index is None and section is not None
               and len(list(doc.iter(q('sectPr'))))==1
               and all(section.find(q(k)) is not None for k in ('pgSz','pgMar'))
               and section.find(q('pgSz')).get(q('orient'),'portrait')=='portrait'
               and not doc.xpath('.//w:tbl|.//w:object|.//w:drawing|.//w:pict|.//w:txbxContent|'
                                 './/w:cols[@w:num>1 or w:col]|.//*[local-name()="oMath"]',namespaces=sx.NS))
    layout_notes=[]
    academic_tables=[]
    resized_images=0
    if publication:
        # Compare paragraph typography before any table or image work. Each
        # subsequent pass has its own, narrower allowance for XML changes.
        require(neutral(original,changed,{})==neutral(doc,changed,{}), '正文非排版内容发生变化。')
        auto_page,academic_tables,resized_images=basic_layout.apply(doc,ref.pkg,geo,policy,protected,tables,layout_notes)
        original=deepcopy(doc)
        changed={}
    geometry = geometry_change(doc,geo,measured=publication) if page_layout or auto_page else {}
    require(neutral(original,changed,geometry)==neutral(doc,changed,geometry), '非排版 XML 结构发生变化，拒绝输出。')
    # Optional structural additions happen strictly after the typography-only
    # comparison. Each has its own checks. Never reserialize untouched parts.
    extra={}
    links={}
    if builtin and section_index is None and not keep_story:
        from . import crossref_gate
        extra=page_footer(ref.pkg,doc)
        if 'preserve' not in overrides.values():
            links=crossref_gate.link_static(doc)
    expected={**ref.pkg,**extra}
    expected[PART]=sx.serial(doc)
    output.parent.mkdir(parents=True,exist_ok=True)
    with staging(output.parent) as td:
        staged=Path(td)/'reformatted.docx'
        with ZipFile(staged,'w',ZIP_DEFLATED) as z:
            for n,b in expected.items():
                z.writestr(n,b)
        reread=sx.package(staged)
        require(expected==reread,'回读部件校验失败。')
        actual=sx.xml(reread[PART])
        require(E.tostring(doc,method='c14n')==E.tostring(actual,method='c14n'),'回读结构校验失败。')
        require([sx.txt(p) for p in paragraphs(actual)]==[sx.txt(p) for p in originals],'可见文字发生变化。')
        if links.get('converted'):
            crossref_gate.require_complete(staged)
        if extra:
            footer=sx.xml(reread['word/footer1.xml'])
            require(footer.xpath('.//w:instrText/text()',namespaces=sx.NS)==[' PAGE '],'页码域校验失败。')
        require(sx.digest(source.read_bytes())==source_hash and not output.exists(), '原文件或输出路径发生变化。')
        staged.replace(output)
    return {'status':'PASS','output':str(output),'scope':'conservative typography; not complete template conformity',
            'source_sha256':source_hash,'roles_formatted':dict(counts),'preserved_paragraphs':dict(preserved),
            'section_index':section_index,'page_layout_changed':bool(geometry),'unchanged_parts':len(ref.pkg.keys()-extra.keys())-1,
            'page_number_added':bool(extra),'reference_review':links,
            'native_ole_parts_preserved':sum(n.startswith('word/embeddings/') for n in ref.pkg),
            'nonformat_xml_equal':True,'reference_conversion':'LINKED' if links.get('converted') else 'NOT_PERFORMED',
            'desktop_word':'NOT_RUN','academic_tables':academic_tables,'resized_images':resized_images,
            'layout_notes':layout_notes,
            'limitations':['Original fields, numbering, equations, media assets and existing non-main-story content retained.',
                           'Character-styled runs remain untouched; unknown roles require review.',
                           'Pagination may change; visual conformity requires review.']}
