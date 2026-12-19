"""Page fitting for built-in format only. Preserve native runs, aspect ratios and attachments."""
from copy import deepcopy
from itertools import accumulate
import re

from lxml import etree as E

from .style_extraction import NS, check, elt, q, txt, xml

# Only these table properties may change, on plain rectangular data tables.
TABLE_ORDER = ('tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize '
               'tblW jc tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook '
               'tblCaption tblDescription tblPrChange').split()
CELL_ORDER = ('cnfStyle tcW gridSpan hMerge vMerge tcBorders shd noWrap tcMar textDirection '
              'tcFitText vAlign hideMark headers cellIns cellDel cellMerge tcPrChange').split()
TABLE_MASK = ('./w:tblPr/w:tblStyle|./w:tblPr/w:tblBorders|./w:tblPr/w:shd|./w:tblPr/w:jc|'
              './w:tblPr/w:tblW|./w:tblGrid/w:gridCol/@w:w|./w:tr/w:tc/w:tcPr/w:tcBorders|'
              './w:tr/w:tc/w:tcPr/w:shd|./w:tr/w:tc/w:tcPr/w:tcW')
PIC_EXT = './wp:inline/wp:extent|./wp:inline/a:graphic/a:graphicData/*[local-name()="pic"]/*[local-name()="spPr"]/a:xfrm/a:ext'


def options(review):
    policy = (review or {}).get('layout', {})
    choices = {'paper': ('auto', 'preserve'), 'tables': ('auto', 'preserve', 'three_line'),
               'headings': ('auto', 'preserve')}
    check(isinstance(policy, dict) and all(k=='table_overrides' or (k in choices and v in choices[k])
                                          for k,v in policy.items()),
          '基础版布局选项无效。')
    return policy


def _data_grid(table, mode, protected):
    if mode == 'preserve' or any(p in protected for p in table.iter(q('p'))):
        return False
    if table.xpath('./w:tblPr/w:tblpPr|./w:tblPr/w:tblCellSpacing|.//w:tbl|.//w:sdt|.//w:ins|.//w:del|'
                   './/w:gridSpan|.//w:vMerge|.//w:hMerge|.//w:object|.//w:drawing|.//w:pict|'
                   './/w:fldChar|.//w:fldSimple|.//w:noWrap|.//w:textDirection|.//w:tblPrEx|'
                   './/*[local-name()="oMath" or contains(local-name(),"PrChange")]', namespaces=NS):
        return False
    grid=table.xpath('./w:tblGrid/w:gridCol', namespaces=NS)
    rows=table.findall(q('tr'))
    if (len(rows)<2 or len(grid)<2 or table.find(q('tblPr')) is None
            or any(len(row.findall(q('tc')))!=len(grid) for row in rows)
            or any(cell.find(q('tcPr')) is None for row in rows for cell in row.findall(q('tc')))):
        return False
    if mode=='three_line':
        return True
    prev=table.getprevious()
    has_caption=(prev is not None and prev.tag==q('p') and
                 re.match(r'^(?:表|Table)\s*[0-9一二三四五六七八九十]+(?:[.-]\d+)*(?:[\s:：、]|$)',
                          txt(prev).strip(),re.I))
    header=rows[0].xpath('./w:trPr/w:tblHeader[not(@w:val="0" or @w:val="false")]',namespaces=NS)
    # Body highlighting can encode a result. Do not erase it on inferred tables.
    shaded=table.xpath('./w:tr[position()>1]/w:tc/w:tcPr/w:shd[not(@w:fill="auto" or @w:fill="FFFFFF")]', namespaces=NS)
    return bool((header or has_caption) and not shaded)


def candidates(doc, policy, protected):
    """Capture semantic table decisions before applying cell typography."""
    tables=doc.findall('./w:body/w:tbl',NS)
    overrides=policy.get('table_overrides',{})
    valid={str(i) for i in range(len(tables))}
    check(isinstance(overrides,dict) and all(k in valid and v in ('auto','preserve','three_line')
                                             for k,v in overrides.items()),'请检查表格位置和排版选项。')
    return {t:i for i,t in enumerate(tables)
            if _data_grid(t,overrides.get(str(i),policy.get('tables')),protected)}


def _three_line(table, width):
    from .reformat import replace_props
    cols=table.xpath('./w:tblGrid/w:gridCol',namespaces=NS)
    sizes=[int(c.get(q('w'),'0')) if width else 0 for c in cols]
    pr=table.find(q('tblPr'))
    for attr in ('tblStyle','shd'):
        for existing in pr.findall(q(attr)):
            pr.remove(existing)
    replace_props(pr,{'jc':{'val':'center'},'tblBorders':{}},TABLE_ORDER)
    borders=pr.find(q('tblBorders'))
    for tag in ('top','left','bottom','right','insideH','insideV'):
        borders.append(elt(tag,{'val':'single' if tag in ('top','bottom') else 'nil','sz':8,'color':'000000'}))
    if width and sum(sizes)>width:
        # Round cumulative edges so that total width never exceeds the frame.
        ratio=width/sum(sizes)
        edges=[round(edge*ratio) for edge in accumulate(sizes,initial=0)]
        sizes=[b-a for a,b in zip(edges,edges[1:])]
        for col,size in zip(cols,sizes):
            col.set(q('w'),str(size))
    if width:
        replace_props(pr,{'tblW':{'type':'dxa','w':sum(sizes)}},TABLE_ORDER)
    for idx,row in enumerate(table.findall(q('tr'))):
        for cell,size in zip(row.findall(q('tc')),sizes):
            cp=cell.find(q('tcPr'))
            for tag in ('tcBorders','shd'):
                for existing in cp.findall(q(tag)):
                    cp.remove(existing)
            if width:
                replace_props(cp,{'tcW':{'type':'dxa','w':size}},CELL_ORDER)
            if not idx:
                replace_props(cp,{'tcBorders':{}},CELL_ORDER)
                cp.find(q('tcBorders')).append(elt('bottom',{'val':'single','sz':4,'color':'000000'}))


def _plan(doc, pkg, geo, data, protected):
    """Accept only a portrait, single-column body with measurable inline objects."""
    sections=list(doc.iter(q('sectPr')))
    if (len(sections)!=1 or sections[0].getparent().tag!=q('body') or
            not sections[0].xpath('./w:pgSz[not(@w:orient="landscape") and @w:w and @w:h]',namespaces=NS)
            or not sections[0].xpath('./w:pgMar[@w:left and @w:right]',namespaces=NS)
            or doc.xpath('.//w:cols[@w:num>1 or w:col]|.//w:pict|.//w:object|.//w:txbxContent|'
                         './/wp:anchor|.//w:framePr|.//w:sectPrChange',namespaces=NS)):
        return None
    for name,raw in pkg.items():
        if re.fullmatch(r'word/(header|footer)\d*\.xml',name) and xml(raw).xpath(
                './/w:drawing|.//w:pict|.//w:object|.//w:tbl',namespaces=NS):
            return None
    margins=sections[0].find(q('pgMar'))
    width=int(geo['pgSz']['w'])-sum(int(geo['pgMar'][k]) for k in ('left','right'))-int(margins.get(q('gutter'),'0'))
    height=int(geo['pgSz']['h'])-sum(int(geo['pgMar'][k]) for k in ('top','bottom'))
    if width<4800:
        return None
    for table in doc.iter(q('tbl')):
        if table not in data and (not _data_grid(table,'three_line',protected)
                or table.xpath('./w:tblPr/w:tblInd[@w:w!="0"]',namespaces=NS)):
            return None
        sizes=[int(v) for v in table.xpath('./w:tblGrid/w:gridCol/@w:w',namespaces=NS)]
        if table not in data and sum(sizes)>width:
            return None
        if (len(sizes)!=len(table.xpath('./w:tblGrid/w:gridCol',namespaces=NS))
                or min(sizes)<=0 or (sum(sizes)>width and width*min(sizes)<420*sum(sizes))):
            return None
    # Give display math room for numbering. Do not rewrite or measure OMML as text
    # if it uses matrices, multiline structures or unusually large glyphs.
    for math in doc.xpath('.//*[local-name()="oMath"]',namespaces=NS):
        size=max([24]+[int(v) for v in math.xpath('.//w:sz/@w:val',namespaces=NS)])
        if (len(''.join(math.itertext()))*size*10>width-900 or
                math.xpath('.//*[local-name()="m" or local-name()="eqArr"]')):
            return None
    resize={}
    for idx,pic in enumerate(doc.iter(q('drawing'))):
        p=pic.getparent().getparent()
        extents=pic.xpath(PIC_EXT,namespaces=NS)
        if (p.tag!=q('p') or p.getparent().tag!=q('body') or p in protected or txt(p).strip()
                or len(p.xpath('.//w:drawing',namespaces=NS))!=1 or len(extents)!=2
                or pic.xpath('.//a:xfrm[@rot and @rot!="0"]',namespaces=NS)):
            return None
        x,y=(int(extents[0].get(k,'0')) for k in ('cx','cy'))
        if min(x,y)<=0:
            return None
        indent=p.xpath('./w:pPr/w:ind/@w:left|./w:pPr/w:ind/@w:right|./w:pPr/w:ind/@w:firstLine',namespaces=NS)
        scale=min(1,(width-400-sum(max(0,int(v)) for v in indent))*635/x,(height-960)*635/y)
        if scale<1:
            if scale<=0 or any(extents[0].get(k)!=extents[1].get(k) for k in ('cx','cy')):
                return None
            resize[idx]=(max(1,round(x*scale)),max(1,round(y*scale)))
    return width,resize


def _masked(doc, tables, pictures):
    clone=deepcopy(doc)
    for i,table in enumerate(clone.findall('./w:body/w:tbl',NS)):
        if i in tables:
            for node in table.xpath(TABLE_MASK,namespaces=NS):
                if isinstance(node,E._Element):
                    node.getparent().remove(node)
                else:
                    node.getparent().attrib.pop(node.attrname)
    for i,pic in enumerate(clone.iter(q('drawing'))):
        if i in pictures:
            for size in pic.xpath(PIC_EXT,namespaces=NS):
                for k in ('cx','cy'):
                    size.attrib.pop(k)
    return E.tostring(clone,method='c14n')


def apply(doc, pkg, geo, policy, protected, data, notes):
    """Apply and verify approved decoration and size changes; return page eligibility."""
    forced=[str(i+1) for i,t in enumerate(doc.findall('./w:body/w:tbl', NS))
            if policy.get('table_overrides',{}).get(str(i),policy.get('tables'))=='three_line' and t not in data]
    if forced:
        notes.append('按文档出现顺序，第'+'、'.join(forced)+'张表有特殊结构或受保护内容，保留原表样式。')
    plan=None
    if policy.get('paper')!='preserve':
        try:
            plan=_plan(doc,pkg,geo,data,protected)
        except ValueError:
            # Non-integral OOXML units need a separate conversion. Keep the source geometry.
            plan=None
        if not plan:
            notes.append('原稿有独立分节、特殊版式或不能安全缩放的内容，保留原纸张和页边距。')
    width,resize=plan or (None,{})
    indices=set(data.values())
    before=_masked(doc,indices,resize)
    for table in data:
        _three_line(table,width)
    for i,pic in enumerate(doc.iter(q('drawing'))):
        if i in resize:
            for size in pic.xpath(PIC_EXT,namespaces=NS):
                size.set('cx',str(resize[i][0]))
                size.set('cy',str(resize[i][1]))
    check(before==_masked(doc,indices,resize),'表格或图片的非排版结构发生变化。')
    return bool(plan),sorted(indices),len(resize)
