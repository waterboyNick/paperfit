"""Learn restricted cover-table and native TOC container shapes, never source content."""
from __future__ import annotations

import re
from . import style_extraction as sx

Q = sx.q
BORDERS = ('top', 'left', 'bottom', 'right', 'insideH', 'insideV')


def check(ok, message):
    if not ok:
        raise ValueError(message)


def cover_table(blocks):
    tables = [b for b in blocks if b.tag == Q('tbl')]
    check(len(tables) <= 1, '仅支持封面一个双列字段表。')
    if not tables:
        return None
    table = tables[0]
    check(not any(sx.txt(b).strip() for b in blocks[blocks.index(table)+1:]), '字段表须位于封面标题等普通段落之后。')
    grid = table.findall('./'+Q('tblGrid')+'/'+Q('gridCol'))
    check(len(grid) == 2, '封面字段表必须为两列。')
    widths = [int(c.get(Q('w'), '0')) for c in grid]
    rows = table.findall(Q('tr'))
    check(1 <= len(rows) <= 10, '封面字段表须有1至10行。')
    pairs = []
    for row in rows:
        cells = row.findall(Q('tc'))
        check(len(cells) == 2, '封面字段表不支持合并单元格。')
        check(not row.xpath('./w:trPr/w:gridBefore|./w:trPr/w:gridAfter', namespaces=sx.NS), '不支持省略网格的封面字段表。')
        for col,cell in enumerate(cells):
            tcw=sx.child(sx.child(cell,'tcPr'),'tcW')
            check(tcw is not None and tcw.get(Q('type'))=='dxa' and int(tcw.get(Q('w'),'0'))==widths[col], '封面字段表单元格宽度须与列宽一致。')
            check(all(c.tag in (Q('tcPr'), Q('p')) for c in cell) and len(cell.findall(Q('p'))) == 1, '封面字段表每格仅支持一个普通段落。')
            check(not cell.xpath('.//w:gridSpan|.//w:vMerge|.//w:hMerge|.//w:fldChar|.//w:fldSimple|.//w:instrText|.//w:br|.//w:tab|.//w:tcBorders|.//w:shd', namespaces=sx.NS), '暂不支持合并、域、特殊单元格或换行。')
        pairs.append(tuple(c.find(Q('p')) for c in cells))
    pr = sx.child(table, 'tblPr')
    check(pr is not None and not any(sx.child(pr, k) is not None for k in ('tblpPr','tblOverlap','shd','tblInd','tblCellSpacing')), '暂不支持浮动、缩进或特殊底纹封面表。')
    jc = sx.val(pr, 'jc', 'left')
    source_borders = sx.child(pr, 'tblBorders')
    borders = {}
    if source_borders is not None:
        check(all(sx.local(n.tag) in BORDERS for n in source_borders), '不支持该表格边框。')
        for n in source_borders:
            attrs = sx.attr(n, {'val','sz','color','space'})
            check(len(n.attrib) == len(attrs), '暂不支持主题或特殊边框属性。')
            borders[sx.local(n.tag)] = attrs
    data = {'widths': widths, 'alignment': jc, 'borders': borders}
    validate_geometry(data)
    return data, pairs


def validate_geometry(data, available=None):
    check(isinstance(data, dict) and set(data) == {'widths','alignment','borders'}, '封面表格参数不正确。')
    widths = data['widths']
    check(isinstance(widths, list) and len(widths) == 2 and all(type(w) is int and 720 <= w <= 12000 for w in widths), '封面列宽超出支持范围。')
    check(sum(widths) <= (available if available is not None else 15000), '封面字段表超出页面可用宽度。')
    check(data['alignment'] in ('left','center','right'), '不支持该封面表格对齐方式。')
    borders = data['borders']
    check(isinstance(borders, dict) and set(borders) <= set(BORDERS), '封面表格边框不正确。')
    for attrs in borders.values():
        check(isinstance(attrs, dict) and set(attrs) <= {'val','sz','color','space'} and all(isinstance(v,str) for v in attrs.values()), '边框参数不正确。')
        check(attrs.get('val') in ('nil','none','single'), '仅支持无边框或单线边框。')
        check(re.fullmatch(r'auto|[0-9a-fA-F]{6}',attrs.get('color','auto')) is not None, '不支持该边框颜色。')
        check(0 <= int(attrs.get('sz','4')) <= 32 and 0 <= int(attrs.get('space','0')) <= 4, '边框尺寸超出支持范围。')


def toc_paragraphs(block):
    """Recognize a simple native Word TOC SDT; extract only paragraph samples."""
    pr = sx.child(block,'sdtPr')
    gallery = block.xpath('./w:sdtPr/w:docPartObj/w:docPartGallery/@w:val',namespaces=sx.NS)
    check(pr is not None and len(gallery) == 1 and re.sub(r'\s+','',gallery[0]).casefold() in ('tableofcontents','目录'), '前置页内容控件不是受支持的原生目录。')
    content = sx.child(block,'sdtContent')
    check(content is not None and len(content) and all(p.tag == Q('p') for p in content), '目录控件内仅支持普通段落。')
    check(not block.xpath('.//w:sdtContent//w:sdt|.//w:altChunk|.//w:sectPr|.//w:drawing|.//w:object|.//w:pict|.//w:ins|.//w:del',namespaces=sx.NS), '目录控件包含不支持的复杂结构。')
    codes = ' '.join(block.xpath('.//w:instrText/text()|.//w:fldSimple/@w:instr',namespaces=sx.NS))
    check(re.search(r'\bTOC\b',codes,re.I) is not None, '目录控件没有原生 TOC 域。')
    return list(content)


def make_cover_table(data, fields, style_ids):
    """Build new fixed-width table using only approved geometry and new text."""
    tbl = sx.elt('tbl'); pr = sx.elt('tblPr')
    pr.append(sx.elt('tblW',{'type':'dxa','w':sum(data['widths'])}))
    pr.append(sx.elt('jc',{'val':data['alignment']}))
    borders = sx.elt('tblBorders')
    for name in BORDERS:
        borders.append(sx.elt(name,data['borders'].get(name,{'val':'nil'})))
    pr.append(borders);pr.append(sx.elt('tblLayout',{'type':'fixed'}));tbl.append(pr)
    grid = sx.elt('tblGrid')
    for width in data['widths']:grid.append(sx.elt('gridCol',{'w':width}))
    tbl.append(grid)
    for row in fields:
        tr=sx.elt('tr');trpr=sx.elt('trPr');trpr.append(sx.elt('cantSplit'));tr.append(trpr)
        for col,value in enumerate((row['label'],row['value'])):
            tc=sx.elt('tc');tcpr=sx.elt('tcPr');tcpr.append(sx.elt('tcW',{'type':'dxa','w':data['widths'][col]}));tc.append(tcpr)
            p=sx.elt('p');pp=sx.elt('pPr');pp.append(sx.elt('pStyle',{'val':style_ids[col]}));p.append(pp)
            r=sx.elt('r');t=sx.elt('t');t.set('{http://www.w3.org/XML/1998/namespace}space','preserve');t.text=value;r.append(t);p.append(r);tc.append(p);tr.append(tc)
        tbl.append(tr)
    return tbl
