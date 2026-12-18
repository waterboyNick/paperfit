"""Explicit reviewed structure for planned theses. No reference text/assets are imported."""
from __future__ import annotations

from copy import deepcopy
import re

from . import front_structures as fs, style_extraction as sx

ZONES = ('cover', 'declaration', 'abstract', 'abstract_en', 'toc', 'body')
FORMATS = ('none', 'decimal', 'upperRoman', 'lowerRoman')
SCHEMES = {
    'decimal3': [('decimal', '%1'), ('decimal', '%1.%2'), ('decimal', '%1.%2.%3')],
    'chapter3': [('decimal', '第%1章'), ('decimal', '%1.%2'), ('decimal', '%1.%2.%3')],
    'chapter_cn3': [('chineseCounting', '第%1章'), ('decimal', '%1.%2'), ('decimal', '%1.%2.%3')],
    'comma3': [('decimal', '%1、'), ('decimal', '%1.%2'), ('decimal', '%1.%2.%3')],
    'decimal4': [('decimal', '%1'), ('decimal', '%1.%2'), ('decimal', '%1.%2.%3'), ('decimal', '%1.%2.%3.%4')],
    'chinese4': [('chineseCounting', '%1、'), ('chineseCounting', '（%2）'), ('decimal', '%3.'), ('decimal', '（%4）')],
}
for _base in ('chapter3','chapter_cn3','comma3'):
    SCHEMES[_base[:-1]+'4'] = SCHEMES[_base]+[('decimal','%1.%2.%3.%4')]
for _base in ('decimal4','chapter4','chapter_cn4','comma4'):
    SCHEMES[_base+'_paren'] = SCHEMES[_base][:3]+[('decimal','（%4）')]
Q = sx.q


def check(ok, message):
    if not ok:
        raise ValueError(message)


def width(g):
    return int(g['pgSz']['w']) - sum(int(g['pgMar'][k]) for k in ('left', 'right', 'gutter'))


def validate(structure, geometry):
    from .thesis_plan import format_role
    check(isinstance(structure, dict) and {'page_numbers','abstract_modes','heading_numbering','cover_table'} <= set(structure) <= {'page_numbers','abstract_modes','heading_numbering','cover_table','abstract_metadata_styles','cover_layout'}, 'Invalid reviewed structure')
    pages = structure['page_numbers']
    check(isinstance(pages, dict) and set(pages) == set(ZONES), 'Specify page policy for all six zones')
    for zone, policy in pages.items():
        check(isinstance(policy, dict) and set(policy) == {'format','start'} and policy['format'] in FORMATS, 'Invalid page number policy: '+zone)
        start = policy['start']
        check(start is None or (type(start) is int and 1 <= start <= 3999), 'Invalid page start')
        check(policy['format'] != 'none' or start is None, 'Hidden page number cannot have a restart')
    check(pages['cover']['format'] == 'none', 'Cover page number must be hidden')
    modes = structure['abstract_modes']
    check(isinstance(modes, dict) and set(modes) == {'abstract','abstract_en'} and all(x in ('separate','bracket_inline') for x in modes.values()), 'Invalid abstract mode')
    check(structure['heading_numbering'] in ('printed', *SCHEMES), 'Unsupported heading numbering scheme')
    extra=structure.get('abstract_metadata_styles',{})
    check(isinstance(extra,dict) and set(extra)<= {'abstract_title','abstract_meta','abstract_en_title','abstract_en_meta'},'Invalid abstract metadata styles')
    for entry in extra.values():format_role(entry)
    table = structure['cover_table']
    if table is not None:
        check(isinstance(table, dict) and set(table) == {'geometry','value_rule','label_style','value_style'}, 'Invalid cover table')
        fs.validate_geometry(table['geometry'], width(geometry['cover']))
        check(table['value_rule'] in ('none','bottom_line'), 'Unsupported value-cell line')
        format_role(table['label_style']); format_role(table['value_style'])
    if 'cover_layout' in structure:
        from . import cover_layout
        cover_layout.validate(structure['cover_layout'],geometry['cover'],table)
    return structure


def zones(config):
    return ['cover'] + [x for x, present in (
        ('declaration', bool(config.get('declarations'))), ('abstract', 'abstract' in config),
        ('abstract_en', 'abstract_en' in config), ('toc', config.get('toc', True))) if present] + ['body']


def active_pages(structure, config):
    active = zones(config)
    pages = structure['page_numbers']
    previous = None
    for zone in active:
        policy = pages[zone]
        if policy['format'] != 'none':
            check(policy['start'] is not None or previous == policy['format'],
                  'First numbered zone or change of page format requires an explicit restart: '+zone)
            previous = policy['format']
        else:
            previous = None
    return active


def styles(plan):
    result = dict(plan['styles']);result.update(plan.get('structure',{}).get('abstract_metadata_styles',{}))
    table = plan.get('structure', {}).get('cover_table')
    if table:
        result.update(cover_field_label=table['label_style'], cover_field_value=table['value_style'])
    return result


def create_cover_table(doc, plan, fields):
    from .thesis_plan import style_name
    table = plan['structure']['cover_table']
    ids = [doc.styles[style_name(r)].style_id for r in ('cover_field_label','cover_field_value')]
    node = fs.make_cover_table(table['geometry'], fields, ids)
    if table['value_rule'] == 'bottom_line':
        for row in node.findall(Q('tr')):
            pr = sx.child(row.findall(Q('tc'))[1], 'tcPr')
            borders = sx.elt('tcBorders')
            borders.append(sx.elt('bottom', {'val':'single','sz':'4','space':'0','color':'auto'}))
            pr.append(borders)
    doc.element.body.insert(len(doc.element.body)-1,node)


def cover_table_audit(blocks, table, fields):
    """Verify values, geometry, rule and absence of source/extra content."""
    tables = [x for x in blocks if x.tag == Q('tbl')]
    if not fields:
        return not tables
    if len(tables) != 1:
        return False
    node = tables[0]; g = table['geometry']
    cols = node.findall('./'+Q('tblGrid')+'/'+Q('gridCol'))
    if [int(c.get(Q('w'),'0')) for c in cols] != g['widths']:
        return False
    pr = sx.child(node,'tblPr')
    if sx.val(pr,'jc') != g['alignment'] or sx.child(pr,'tblLayout') is None or sx.child(pr,'tblLayout').get(Q('type')) != 'fixed':
        return False
    for name in fs.BORDERS:
        n = sx.child(sx.child(pr,'tblBorders'),name)
        if n is None or sx.attr(n,{'val','sz','color','space'}) != g['borders'].get(name,{'val':'nil'}):
            return False
    rows = node.findall(Q('tr'))
    if len(rows) != len(fields): return False
    for row, field in zip(rows, fields):
        cells = row.findall(Q('tc'))
        if len(cells) != 2 or [sx.txt(c) for c in cells] != [field['label'],field['value']]: return False
        for i,c in enumerate(cells):
            p=c.findall(Q('p'))
            if len(p)!=1 or sx.val(sx.child(p[0],'pPr'),'pStyle') != ('PFPlancover_field_label' if i==0 else 'PFPlancover_field_value'):return False
            cp=sx.child(c,'tcPr'); cw=sx.child(cp,'tcW')
            if cw is None or cw.get(Q('type'))!='dxa' or cw.get(Q('w'))!=str(g['widths'][i]): return False
            b=sx.child(cp,'tcBorders')
            wanted={'val':'single','sz':'4','space':'0','color':'auto'} if i==1 and table['value_rule']=='bottom_line' else None
            if wanted is None:
                if b is not None:return False
            elif b is None or len(b)!=1 or sx.child(b,'bottom') is None or sx.attr(sx.child(b,'bottom'),set(wanted))!=wanted:return False
    return True


def cn(n):
    check(1 <= n <= 99, 'Chinese native heading numbering supports 1–99 per level')
    d='零一二三四五六七八九'
    if n<10:return d[n]
    return (d[n//10] if n>=20 else '')+'十'+(d[n%10] if n%10 else '')


def headings(spec, scheme):
    """Compute real labels from semantic levels; reject hand-numbered input."""
    items = [(b.get('level',1),b['text']) for b in spec['blocks'] if b['type']=='heading']
    if scheme=='printed':
        return [(l,t,None) for l,t in items]
    levels = SCHEMES[scheme]; counter=[0]*4; result=[]; prev=0
    for level,title in items:
        check(1<=level<=4 and level<=prev+1,'Invalid heading hierarchy')
        numeric = level<=len(levels)
        if numeric:
            check(not re.match(r'^\s*(?:[0-9]+(?:\.[0-9]+)+(?:\s|[^0-9])|[0-9]+(?:\.[0-9]+)*(?:[.、．]|\s)|[一二三四五六七八九十百]+[、．.]|[（(][0-9一二三四五六七八九十百]+[）)]|第[0-9一二三四五六七八九十百]+[章节])',title),
                  'Native numbering needs bare heading text, without printed prefix: '+title[:40])
            counter[level-1]+=1; counter[level:]=[0]*(4-level)
            fmt, pattern=levels[level-1]
            label=re.sub(r'%([1-4])',lambda m: cn(counter[int(m[1])-1]) if fmt=='chineseCounting' else str(counter[int(m[1])-1]),pattern)
        else:label=None
        result.append((level,title,label));prev=level
    return result


def add_native_numbering(doc, original, spec, scheme):
    """Fresh list, explicit numPr on generated headings only, no source list copy."""
    expected=headings(spec,scheme)
    if scheme=='printed':return expected,None
    n=doc.part.numbering_part.element
    aid=max([int(x.get(Q('abstractNumId'))) for x in n.findall(Q('abstractNum'))]+[-1])+1
    nid=max([int(x.get(Q('numId'))) for x in n.findall(Q('num'))]+[0])+1
    ab=sx.elt('abstractNum',{'abstractNumId':aid});ab.append(sx.elt('multiLevelType',{'val':'hybridMultilevel'}))
    for i,(fmt,pattern) in enumerate(SCHEMES[scheme]):
        lvl=sx.elt('lvl',{'ilvl':i})
        lvl.append(sx.elt('start',{'val':1}));lvl.append(sx.elt('numFmt',{'val':fmt}))
        # Use the default restart on the preceding level. Bind both directions
        # so a fresh paragraph using this style participates in the same list.
        sid=f'AWLearnedUnnumberedHeading{i+1}'
        style=next((st for st in doc.styles if st.style_id==sid),None)
        if style is not None:
            lvl.append(sx.elt('pStyle',{'val':sid}))
            link=sx.elt('numPr')
            link.append(sx.elt('ilvl',{'val':i}))
            link.append(sx.elt('numId',{'val':nid}))
            sx.set_ordered(style.element.get_or_add_pPr(),link)
        if scheme.startswith('chapter_cn') and i>0:
            # Render the parent as an Arabic digit in 1.1, not 一.1.
            lvl.append(sx.elt('isLgl'))
        lvl.append(sx.elt('suff',{'val':'space'}));lvl.append(sx.elt('lvlText',{'val':pattern}));lvl.append(sx.elt('lvlJc',{'val':'left'}))
        ab.append(lvl)
    first=n.find(Q('num')); n.insert(n.index(first) if first is not None else len(n),ab)
    num=sx.elt('num',{'numId':nid});num.append(sx.elt('abstractNumId',{'val':aid}));n.append(num)
    ps=[p for p in original if p.tag==Q('p') and re.fullmatch(r'AWLearnedUnnumberedHeading[1-4]',sx.val(sx.child(p,'pPr'),'pStyle',''))]
    check(len(ps)==len(expected),'Native numbering requires generated reviewed heading paragraphs')
    for p,(level,title,label) in zip(ps,expected):
        pp=sx.child(p,'pPr')
        check(''.join(x.text or '' for x in p.iter(Q('t')))==title and sx.val(pp,'pStyle')==f'AWLearnedUnnumberedHeading{level}','Generated heading differs from manuscript')
        if label is not None:
            np=sx.elt('numPr');np.append(sx.elt('ilvl',{'val':level-1}));np.append(sx.elt('numId',{'val':nid}));sx.set_ordered(pp,np)
    return expected,nid


def numbering_audit(ref, blocks, spec, scheme):
    if scheme=='printed':return True
    expected=headings(spec,scheme)
    ps=[p for p in blocks if p.tag==Q('p') and re.fullmatch(r'AWLearnedUnnumberedHeading[1-4]',ref.sid(p))]
    if len(ps)!=len(expected):return False
    ids=set()
    for p,(level,title,label) in zip(ps,expected):
        if sx.txt(p)!=title or ref.sid(p)!=f'AWLearnedUnnumberedHeading{level}':return False
        nid,lev,ab=ref.num_info(p)
        if label is None:
            if nid is not None:return False
        else:
            direct=sx.child(sx.child(p,'pPr'),'numPr')
            if direct is None or sx.val(direct,'numId')!=nid or sx.val(direct,'ilvl')!=str(level-1):return False
            if nid is None or lev!=level-1 or ab is None:return False
            ids.add(nid)
    if len(ids)!=1:return False
    nid=next(iter(ids));num=next(x for x in ref.num.findall(Q('num')) if x.get(Q('numId'))==nid)
    if num.findall(Q('lvlOverride')):return False
    ab=ref.abs.get(ref.num_map[nid]); lvls=ab.findall(Q('lvl'))
    if len(lvls)!=len(SCHEMES[scheme]):return False
    for i,(lvl, (fmt,pattern)) in enumerate(zip(lvls,SCHEMES[scheme])):
        sid=f'AWLearnedUnnumberedHeading{i+1}'
        if sid in ref.st:
            link=sx.child(sx.child(ref.st[sid],'pPr'),'numPr')
            if sx.val(lvl,'pStyle')!=sid or sx.val(link,'numId')!=nid or sx.val(link,'ilvl')!=str(i):return False
        legal = sx.child(lvl,'isLgl')
        if (legal is not None) != (scheme.startswith('chapter_cn') and i>0):return False
        if legal is not None and legal.get(Q('val'),'1') not in ('1','true','on'):return False
        if lvl.get(Q('ilvl'))!=str(i) or sx.val(lvl,'start')!='1' or sx.val(lvl,'numFmt')!=fmt or sx.val(lvl,'lvlText')!=pattern or sx.val(lvl,'suff')!='space' or sx.val(lvl,'lvlRestart') is not None:return False
    return True
