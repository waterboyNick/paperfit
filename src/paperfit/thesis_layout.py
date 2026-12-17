"""Reviewed, content-free formatting profiles for the generated three-section thesis."""
from __future__ import annotations

from collections import Counter
from copy import deepcopy
from pathlib import Path
import re
from zipfile import ZipFile, ZIP_DEFLATED

from lxml import etree
from . import style_extraction as sx, templates, front_structures as fs
from .runtime import staging

SCHEMA = 'paperfit-thesis-layout/1'
REVIEW = 'paperfit-thesis-review/1'
Q = sx.q
P = {'spacing', 'ind', 'jc', 'keepNext', 'keepLines', 'widowControl'}
R = {'rFonts', 'sz', 'szCs', 'b', 'bCs', 'i', 'iCs', 'color'}
COVER = {'cover_institution', 'cover_label', 'cover_title', 'cover_field'}
FRONT = {'abstract_heading', 'abstract_body', 'abstract_keywords',
         'abstract_en_heading', 'abstract_en_body', 'abstract_en_keywords',
         'toc_heading', 'toc1', 'toc2', 'toc3'}
STORIES = {'front_footer': (1, 'footer'), 'body_header': (2, 'header'), 'body_footer': (2, 'footer')}
COVER_NAMES = {'pfcoverinstitution':'cover_institution', 'pfcoverlabel':'cover_label',
               'pfcovertitle':'cover_title', 'pfcoverfield':'cover_field'}
PART = 'word/document.xml'


def check(ok, message):
    if not ok:
        raise ValueError(message)


def key(s):
    return re.sub(r'\s+', '', s).casefold()


def role_rows(ref):
    rows = []
    for section, (_, blocks) in enumerate(ref.section_blocks()[:2], 1):
        zone = None
        paragraphs = [p for block in blocks for p in (fs.toc_paragraphs(block) if section==2 and block.tag==Q('sdt') else [block])]
        for p in paragraphs:
            if p.tag != Q('p') or not sx.txt(p).strip():
                continue
            name = key(ref.name(ref.sid(p)))
            text = sx.txt(p).strip()
            role = None
            if section == 1:
                role = COVER_NAMES.get(name)
                if role is None and name == 'title':
                    role = 'cover_title'
            else:
                if p.getparent().tag==Q('sdtContent'):zone='toc'
                if re.fullmatch(r'toc[1-3]', name):
                    role = name
                elif key(text) in ('摘要', 'abstract', '目录', 'contents', 'tableofcontents'):
                    zone = {'摘要':'abstract', 'abstract':'abstract_en', '目录':'toc',
                            'contents':'toc', 'tableofcontents':'toc'}[key(text)]
                    role = zone + '_heading'
                elif zone in ('abstract', 'abstract_en'):
                    role = zone + ('_keywords' if name == 'pffrontkeywords' or
                                   re.match(r'^(关键词|key\s*words)\s*[:：]', text, re.I) else '_body')
            rows.append((section, p, role))
    return rows


def sections(ref):
    items = ref.section_blocks()
    check(len(items) == 3, '仅支持封面、前置页、正文三个独立节；其他结构请继续使用代表节模板。')
    settings = sx.xml(ref.pkg['word/settings.xml'])
    even = sx.child(settings,'evenAndOddHeaders')
    check(even is None or even.get(Q('val'),'1') in ('0','false','off'), '暂不支持奇偶页独立页眉。')
    for section, (se, blocks) in enumerate(items):
        check(sx.val(se,'type','nextPage')=='nextPage', '仅支持下一页分节。')
        cols = sx.child(se, 'cols')
        check(cols is None or (cols.get(Q('num'), '1') == '1' and not len(cols)), '不支持多栏模板。')
        check(sx.child(se, 'titlePg') is None, '暂不支持首页特殊页眉页脚。')
        if section < 2:
            allowed = {Q('p'), Q('tbl') if section==0 else Q('sdt')}
            check(all(b.tag in allowed for b in blocks), '封面或前置页含不支持的结构。')
            check(not any(b.xpath('.//w:drawing|.//w:object|.//w:pict|.//w:sdt|.//w:ins|.//w:del|.//w:altChunk', namespaces=sx.NS) for b in blocks), '封面或前置页存在复杂对象，暂不支持。')
            if section==0:
                fs.cover_table(blocks)
            else:
                controls=[b for b in blocks if b.tag==Q('sdt')]
                check(len(controls)<=1, '仅支持一个前置页原生目录控件。')
                for b in controls:fs.toc_paragraphs(b)
    return items


def geometry(se):
    result = {}
    for tag, keys in [('pgSz', {'w','h','orient'}), ('pgMar', {'top','bottom','left','right','header','footer','gutter'})]:
        node = sx.child(se, tag)
        check(node is not None, '参考节缺少页面设置。')
        result[tag] = sx.attr(node, keys)
    size, margin = result['pgSz'], result['pgMar']
    size.setdefault('orient','portrait')
    check(set(margin)=={'top','bottom','left','right','header','footer','gutter'}, '参考节缺少完整页边距。')
    w,h = int(size['w']),int(size['h'])
    check(6000 <= w <= 18000 and 8000 <= h <= 22000 and h >= w and size.get('orient','portrait') == 'portrait', '仅支持合理尺寸的纵向页面。')
    check(all(0 <= int(margin.get(k,'0')) <= 5000 for k in ('top','bottom','left','right','header','footer','gutter')), '页边距超出支持范围。')
    check(w-sum(int(margin.get(k,'0')) for k in ('left','right','gutter')) >= 4800 and h-int(margin['top'])-int(margin['bottom']) >= 6000, '页面可用区域过小。')
    return result


def story(ref, se, kind):
    links = se.findall(Q(kind+'Reference'))
    if not links:
        return None, None
    check(len(links)==1 and links[0].get(Q('type'))=='default', '仅支持单一默认页眉页脚。')
    rid = links[0].get('{'+sx.R+'}id')
    rels = sx.xml(ref.pkg['word/_rels/document.xml.rels'])
    candidates = [x for x in rels if x.get('Id') == rid]
    check(len(candidates)==1, '页眉页脚关联缺失。')
    link = candidates[0]
    target = link.get('Target','')
    check(link.get('TargetMode') != 'External' and link.get('Type','').endswith('/'+kind) and re.fullmatch(r'(?:/word/)?'+kind+r'[0-9]+\.xml', target), '不支持该页眉页脚关联。')
    part = target.lstrip('/') if target.startswith('/') else 'word/'+target
    root = sx.xml(ref.pkg[part])
    check(len(root)==1 and root[0].tag==Q('p') and not root.xpath('.//w:drawing|.//w:pict|.//w:object|.//w:sdt', namespaces=sx.NS), '仅学习单段落默认页眉页脚。')
    return part, root


def page_cache(node):
    check(node is not None, '前置页和正文需要独立页脚 PAGE 域。')
    p=node[0]
    codes=p.xpath('.//w:instrText/text()',namespaces=sx.NS)
    flags=p.xpath('.//w:fldChar/@w:fldCharType',namespaces=sx.NS)
    texts=p.xpath('.//w:t',namespaces=sx.NS)
    check(''.join(codes).strip()=='PAGE' and flags==['begin','separate','end'] and len(texts)==1 and re.fullmatch(r'[0-9IVXLCDMivxlcdm]+',texts[0].text or ''), '仅支持单一 PAGE 域页脚（不含其他文字或字段）。')
    return texts[0]


def inspect(reference):
    ref = sx.Reference(reference)
    items = sections(ref)
    rows = role_rows(ref)
    suggestions = {}
    for i, (_, _, role) in enumerate(rows):
        if role:
            suggestions.setdefault(role, []).append(i)
    table = fs.cover_table(items[0][1])
    table_review = None if table is None else {'geometry':table[0],
                    'rows':[[sx.txt(p)[:160] for p in pair] for pair in table[1]],
                    'approved':False}
    return {'schema':REVIEW, 'source_sha256':sx.digest(Path(reference).read_bytes()),
            'cover_table_review':table_review,
            'native_toc_control':any(b.tag==Q('sdt') for b in items[1][1]),
            'review_status':'REVIEW_REQUIRED', 'role_samples':suggestions,
            'paragraphs':[{'index':i,'section':n,'style':ref.name(ref.sid(p)),
                           'preview':sx.txt(p)[:160],'suggested_role':r} for i,(n,p,r) in enumerate(rows)],
            'sections':[geometry(se) for se,_ in items],
            'note':'Review source roles; local previews are not stored in the learned template.'}


def sample_style(ref, p, body_fonts):
    props = ref.role(ref.sid(p), [p], 'observed')
    pp = {k:deepcopy(v) for k,v in props['p'].items() if k in P}
    rr = {k:deepcopy(v) for k,v in props['r'].items() if k in R}
    # Learn uniform direct emphasis, but not mixed character formatting.
    for k in ('b','bCs','i','iCs'):
        values = [sx.props(sx.child(run,'rPr'),sx.R_ATTR).get(k) for run in p.xpath('./w:r[w:t]',namespaces=sx.NS)]
        if values and all(v is not None and v==values[0] for v in values):
            rr[k] = values[0]
    rr['rFonts'] = {k:v for k,v in {**body_fonts, **rr.get('rFonts',{})}.items() if k in ('ascii','hAnsi','eastAsia','cs')}
    check(all(rr['rFonts'].get(k) for k in ('ascii','hAnsi','eastAsia')), '参考角色字体无法解析。')
    check('sz' in rr and 12 <= int(rr['sz']['val']) <= 144, '参考角色字号未识别或不合理。')
    rr['szCs'] = dict(rr['sz'])
    for k in ('b','bCs','i','iCs'):
        rr.setdefault(k, {'val':'0'})
    return {'p':pp,'r':rr}


def _prepare(reference, review, *, preview=False):
    reference = Path(reference)
    sha = sx.digest(reference.read_bytes())
    ref = sx.Reference(reference)
    items = sections(ref)
    rows = role_rows(ref)
    check(review.get('schema')==REVIEW and review.get('source_sha256')==sha and (preview or review.get('review_status')=='APPROVED'), '请先核对与当前参考 Word 绑定的角色映射。')
    mapping = review.get('role_samples')
    check(isinstance(mapping,dict) and set(mapping) <= COVER|FRONT and 'cover_title' in mapping and any(k.endswith('_heading') for k in mapping), '角色映射缺少封面题目或前置页标题。')
    body = sx.extract(reference, 3)
    effective, _, _ = sx.prepare(body, page_mode='reference')
    fonts = effective['body'][1]['rFonts']
    # Remove private style identifiers and diagnostic strings from persisted body metadata.
    body['source_default_style'] = 'Normal'
    for value in body['roles'].values():
        value.pop('source_style_id',None); value.pop('source_style_name',None); value['notes'] = []
    formats, used = {}, set()
    for role, indexes in mapping.items():
        check(isinstance(indexes,list) and indexes, '每个角色需要代表段落。')
        samples=[]
        for i in indexes:
            check(type(i) is int and 0<=i<len(rows) and i not in used, '段落映射重复或越界。')
            n,p,_=rows[i]
            check(n==(1 if role in COVER else 2), '角色映射跨越了不正确的节。')
            used.add(i);samples.append(sample_style(ref,p,fonts))
        check(all(x==samples[0] for x in samples), '同一角色存在不同样式，请选定代表段落：'+role)
        formats[role]=samples[0]
    geos=[geometry(se) for se,_ in items]
    table = fs.cover_table(items[0][1])
    table_layout = None
    if table is not None:
        approval = review.get('cover_table_review')
        check(isinstance(approval,dict) and (preview or approval.get('approved') is True) and approval.get('geometry')==table[0], '请先确认封面双列字段表的用途及几何。')
        check('cover_field' not in mapping, '暂不支持同时含普通字段段落及字段表的封面。')
        column_styles=[]
        for column in range(2):
            samples=[sample_style(ref,pair[column],fonts) for pair in table[1]]
            check(all(x==samples[0] for x in samples), '封面字段表同列样式不一致，暂不支持。')
            column_styles.append(samples[0])
        table_layout={'geometry':table[0],'formats':column_styles}
    page_formats=[]
    for i,(se,_) in enumerate(items):
        pn=sx.child(se,'pgNumType')
        fmt=pn.get(Q('fmt'),'decimal') if pn is not None else None
        start=pn.get(Q('start')) if pn is not None else None
        if i==0:
            check(pn is None, '暂不支持封面独立页码。')
            page_formats.append(None)
        else:
            check(fmt in (('upperRoman','lowerRoman','decimal') if i==1 else ('decimal',)) and start=='1', '仅支持明确从1开始的前置页/正文页码格式。')
            page_formats.append(fmt)
    for role,(i,kind) in STORIES.items():
        _,node=story(ref,items[i][0],kind)
        if kind=='footer':page_cache(node)
        elif node is not None:
            check(node[0].find('.//'+Q('instrText')) is None and node[0].find('.//'+Q('fldSimple')) is None, '暂不支持动态正文页眉。')
        if node is not None and (sx.txt(node[0]).strip() or node[0].find('.//'+Q('instrText')) is not None):
            formats[role]=sample_style(ref,node[0],fonts)
    # Cover and front headers are not copied; explicitly report unsupported content.
    warnings=[]
    for i,kind in ((0,'header'),(0,'footer'),(1,'header')):
        _,node=story(ref,items[i][0],kind)
        if node is not None and node[0].find('.//'+Q('instrText')) is not None:
            raise ValueError('封面或前置页存在额外字段，暂不支持。')
        if node is not None and sx.txt(node[0]).strip():
            warnings.append('未迁移封面或前置页中的额外页眉页脚内容。')
    layout={'schema':SCHEMA,'geometry':geos,'page_formats':page_formats,'formats':formats,
            'unmapped_front_paragraphs':len(rows)-len(used),'warnings':warnings}
    if table_layout is not None:
        layout['cover_table']=table_layout
        warnings.append('封面字段表按已观察列宽和显式边框重建；行高、单元格边距与表格样式继承未迁移。')
    if any(b.tag==Q('sdt') for b in items[1][1]):
        warnings.append('目录控件仅提供文字样式样本；新稿生成独立原生 TOC 域，不复制原控件和目录缓存。')
    validate_layout(layout)
    check(sx.digest(reference.read_bytes())==sha,'参考文档在学习期间发生变化。')
    return body,layout


def learn(reference, name, review, root=None):
    body,layout=_prepare(reference,review)
    item={'schema':templates.SCHEMA,'name':templates.name_key(name),'profile':body,'thesis_layout':layout,
          'reference_scope':'reviewed three-section thesis formatting; no source text or assets',
          'status':'EXTRACTED_REVIEW_REQUIRED','review_notes':['学校专属封面结构、页眉内容及目录选项未学习。']}
    templates.atomic_json(templates.path_for(name,root),item)
    return item


def validate_layout(layout):
    check(isinstance(layout,dict) and layout.get('schema')==SCHEMA, '不支持的完整模板版本。')
    check(isinstance(layout.get('geometry'),list) and len(layout['geometry'])==3, '模板分节数量不正确。')
    for geo in layout['geometry']:
        check(isinstance(geo,dict) and set(geo)=={'pgSz','pgMar'}, '模板页面设置不正确。')
        se=sx.elt('sectPr')
        for tag,values in geo.items():se.append(sx.elt(tag,values))
        check(geometry(se)==geo,'模板页面设置包含不支持的属性。')
    pages=layout.get('page_formats')
    check(isinstance(pages,list) and len(pages)==3 and pages[0] is None and pages[1] in ('upperRoman','lowerRoman','decimal') and pages[2]=='decimal','模板页码规则不正确。')
    fmt=layout.get('formats')
    check(isinstance(fmt,dict) and set(fmt)<=COVER|FRONT|set(STORIES) and 'cover_title' in fmt,'模板角色不正确。')
    table=layout.get('cover_table')
    column_formats=[]
    if table is not None:
        check(isinstance(table,dict) and set(table)=={'geometry','formats'}, '封面表格模板无效。')
        geo=layout['geometry'][0];m=geo['pgMar'];w=int(geo['pgSz']['w'])-sum(int(m[k]) for k in ('left','right','gutter'))
        fs.validate_geometry(table['geometry'],w)
        column_formats=table['formats']
        check(isinstance(column_formats,list) and len(column_formats)==2 and 'cover_field' not in fmt, '封面表格角色无效。')
    for definition in [*fmt.values(),*column_formats]:
        check(isinstance(definition,dict) and set(definition)=={'p','r'},'模板格式不正确。')
        for side,keys,attrs in [('p',P,sx.P_ATTR),('r',R,sx.R_ATTR)]:
            values=definition[side]
            check(isinstance(values,dict) and set(values)<=keys,'模板含不支持的排版属性。')
            for k,v in values.items():
                check(isinstance(v,dict) and set(v)<=attrs[k] and all(isinstance(x,str) and len(x)<=128 for x in v.values()),'模板排版属性不正确。')
        r=definition['r'];fonts=r.get('rFonts',{})
        check(set(fonts)<={'ascii','hAnsi','eastAsia','cs'} and all(fonts.get(k) for k in ('ascii','hAnsi','eastAsia')) and 12<=int(r['sz']['val'])<=144,'模板字体或字号不正确。')


def apply(source, output, layout, *, cover_fields=None):
    """Apply to freshly assembled PaperFit thesis only; body already styled."""
    source,output=Path(source),Path(output)
    check(source.resolve()!=output.resolve() and output.suffix.lower()=='.docx' and not output.exists(), '请使用新的输出文件。')
    validate_layout(layout)
    source_hash=sx.digest(source.read_bytes())
    ref=sx.Reference(source);items=sections(ref);rows=role_rows(ref)
    for section,p,role in rows:
        name=key(ref.name(ref.sid(p)))
        check(role is not None and (name in COVER_NAMES if section==1 else name in ('pffrontheading','pffrontbody','pffrontkeywords','toc1','toc2','toc3')), '目标不是支持的 PaperFit 三节论文。')
    check(geometry(items[2][0])==layout['geometry'][2],'正文几何应在论文组装前应用，拒绝重复更改。')
    original_body=[etree.tostring(b,method='c14n') for b in items[2][1]]
    fmt=layout['formats'];styles=ref.styles;changed={};applied=Counter();missing=set()
    def apply_role(p,role):
        if role not in fmt:
            missing.add(role);return
        definition=fmt[role]
        if re.fullmatch(r'toc[1-3]',role):
            pass  # Native TOC styles are handled once below, including unused levels.
        else:
            sid='PFTemplate'+''.join(x.title() for x in role.split('_'))
            if not applied[role]:
                check(sid not in ref.st,'目标样式冲突。')
                sx.new_style(styles,sid,sid,definition['p'],definition['r'])
            pp=sx.child(p,'pPr')
            if pp is None:pp=sx.elt('pPr');p.insert(0,pp)
            sx.set_ordered(pp,sx.elt('pStyle',{'val':sid}))
        applied[role]+=1
    field_paragraphs=[p for section,p,role in rows if section==1 and role=='cover_field']
    table=layout.get('cover_table')
    table_status='NOT_REQUESTED'
    if table is not None:
        check(isinstance(cover_fields,list), '封面表格需要新稿的实际字段数据。')
        check(len(cover_fields)==len(field_paragraphs) and all(isinstance(x,dict) and set(x)=={'label','value'} and all(isinstance(v,str) for v in x.values()) for x in cover_fields), '新稿封面字段与已生成内容不匹配。')
        check([sx.txt(p) for p in field_paragraphs]==[x['label']+'：'+x['value'] for x in cover_fields], '新稿封面字段内容校验失败。')
        if cover_fields:
            style_ids=['PFTemplateCoverTableLabel','PFTemplateCoverTableValue']
            for sid,definition in zip(style_ids,table['formats'],strict=True):
                check(sid not in ref.st,'目标表格样式冲突。')
                sx.new_style(styles,sid,sid,definition['p'],definition['r'])
            node=fs.make_cover_table(table['geometry'],cover_fields,style_ids)
            field_paragraphs[0].addprevious(node)
            for p in field_paragraphs:p.getparent().remove(p)
            table_status='APPLIED'
    for _,p,role in rows:
        if table is None or role!='cover_field':apply_role(p,role)
    for level in (1,2,3):
        role='toc'+str(level)
        sid=next((k for k in ref.st if key(ref.name(k))==role),None)
        if sid is None:continue
        if role in fmt:
            st=sx.new_style(styles,sid,ref.name(sid),fmt[role]['p'],fmt[role]['r'])
        else:st=ref.st[sid]
        geo=layout['geometry'][1];m=geo['pgMar'];w=int(geo['pgSz']['w'])-sum(int(m[k]) for k in ('left','right','gutter'))
        pp=sx.child(st,'pPr');tabs=sx.elt('tabs');tabs.append(sx.elt('tab',{'val':'right','leader':'dot','pos':str(w)}));sx.set_ordered(pp,tabs)
    for i in (0,1):
        se=items[i][0]
        for tag,attrs in layout['geometry'][i].items():
            node=sx.child(se,tag)
            for k in list(node.attrib):
                if k.startswith('{'+sx.W+'}'):del node.attrib[k]
            for k,v in attrs.items():node.set(Q(k),v)
    for role,(i,kind) in STORIES.items():
        part,node=story(ref,items[i][0],kind)
        if kind=='footer':page_cache(node)
        if node is not None:
            check(key(ref.name(ref.sid(node[0])))=='pfheaderfooter','目标页眉页脚样式不符合生成器。')
            if sx.txt(node[0]).strip() or node[0].find('.//'+Q('instrText')) is not None:
                apply_role(node[0],role)
            if role=='front_footer':
                pn=sx.child(items[i][0],'pgNumType');pn.set(Q('fmt'),layout['page_formats'][i])
                cache={'upperRoman':'I','lowerRoman':'i','decimal':'1'}[layout['page_formats'][i]]
                page_cache(node).text=cache
            changed[part]=sx.serial(node)
    check([etree.tostring(b,method='c14n') for b in items[2][1]]==original_body,'正文 XML 发生变化。')
    changed[PART]=sx.serial(ref.doc);changed['word/styles.xml']=sx.serial(styles)
    with staging(output.parent) as td:
        staged=Path(td)/'thesis.docx'
        with ZipFile(staged,'w',ZIP_DEFLATED) as z:
            for n,v in ref.pkg.items():z.writestr(n,changed.get(n,v))
        after=sx.Reference(staged)
        check(after.pkg.keys()==ref.pkg.keys() and all(after.pkg[n]==v for n,v in ref.pkg.items() if n not in changed),'非版式包部件发生变化。')
        check([etree.tostring(b,method='c14n') for b in after.section_blocks()[2][1]]==original_body,'正文回读校验失败。')
        check(sx.digest(source.read_bytes())==source_hash and not output.exists(),'原件或输出路径发生变化。');staged.replace(output)
    return {'status':'PASS','scope':'reviewed front matter and three-section layout; body preserved',
            'roles_applied':dict(applied),'generic_roles':sorted(missing),'cover_table':table_status,'unchanged_parts':len(ref.pkg)-len(changed),
            'body_xml_preserved':True,'reference_warnings':layout['warnings'], 'unmapped_front_paragraphs':layout['unmapped_front_paragraphs'], 'desktop_word':'NOT_RUN'}
