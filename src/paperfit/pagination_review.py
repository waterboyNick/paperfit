"""Agent-selected semantic boundaries, checked against the actual rendered pages."""
from copy import deepcopy
import re

from . import align, reformat as rf, style_extraction as sx
from .reformat import q, require

STARTS = ('flow', 'same_page', 'new_page', 'roman_restart')


def hints(blocks):
    """Evidence only. An abstract and body sharing a page can be intentional."""
    notes = []
    previous = None
    for b in blocks:
        text = align.key(b['text'])
        if re.match(r'^(?:摘要|内容提要|中文摘要|英文摘要|内容摘要|abstract)(?:$|[:：])', text):
            previous = b
        elif re.match(r'^(?:关键词|关键字|keywords?)[:：]', text):
            previous = b
        elif previous and (b.get('heading') or re.match(r'^(?:第.{1,6}章|[一二三四五六七八九十]+、)', text)):
            a, c = previous['possible_pages'], b['possible_pages']
            notes.append(dict(kind='review_front_body', front=previous['id'], following=b['id'],
                              shared_page=a[0] if len(a)==len(c)==1 and a==c else None))
            previous = None
    return notes


def boundaries(doc, spec):
    require(isinstance(spec, dict) and set(spec)=={'genre','basis','boundaries'}
            and isinstance(spec['genre'], str) and spec['genre'].strip()
            and spec['basis'] in ('user','template','convention'),
            '说明文稿体裁和分页依据。')
    items = spec['boundaries']
    require(isinstance(items,list) and items, '需要经过核对的分页位置。')
    blocks = list(doc.find(q('body')))
    last = -1
    restarts = 0
    for item in items:
        require(isinstance(item,dict) and set(item)-{'source_excerpt'}=={'id','role','start'}
                and isinstance(item['role'],str) and item['role'].strip()
                and item['start'] in STARTS, '缺少角色或分页方式无效。')
        if 'source_excerpt' in item:
            require(spec['basis'] in ('user','template') and isinstance(item['source_excerpt'],str)
                    and item['source_excerpt'].strip(), '只有用户或模板明确要求时才能记录该边界原文。')
        i = item['id']
        require(type(i) is int and last < i < len(blocks) and blocks[i].tag==q('p')
                and sx.txt(blocks[i]).strip(), '按基线顺序指定不重复的非空段落。')
        last = i
        restarts += item['start']=='roman_restart'
    require(restarts<=1, '只支持一次前置页与正文的页码切换。')
    return items


def restart(body, previous, current):
    """Split a simple final section. Never create/replace headers, footers or fields."""
    section = body.find(q('sectPr'))
    require(previous is not None and previous.tag==q('p') and sx.txt(previous).strip()
            and not previous.xpath('.//w:br[@w:type="page"]|.//w:sectPr|.//w:pPrChange',namespaces=sx.NS)
            and not current.xpath('following-sibling::*/w:pPr/w:sectPr|./w:pPr/w:sectPr',namespaces=sx.NS)
            and section is not None, '正文切换需要位于简单末节，前一段须为普通文字且无现有分节或硬分页。')
    require(sx.val(section,'type','nextPage')=='nextPage'
            and not section.xpath('./w:titlePg|./w:sectPrChange|./w:cols[@w:num>1 or w:col]|./w:pgNumType[@w:chapStyle or @w:chapSep]',namespaces=sx.NS)
            and section.find(q('footerReference')+'[@'+q('type')+'="default"]') is not None,
            '请保留复杂分节，或先用专门工具配置普通页码页脚。')
    require(not current.xpath('./w:pPr/w:pageBreakBefore[not(@w:val="0" or @w:val="false" or @w:val="off")]',namespaces=sx.NS),
            '正文已有段前分页，请先核实分页来源。')
    number = section.find(q('pgNumType'))
    if number is None:
        number = sx.elt('pgNumType')
        before = {q(k) for k in 'cols formProt vAlign noEndnote titlePg textDirection bidi rtlGutter docGrid printerSettings'.split()}
        section.insert(next((i for i,v in enumerate(section) if v.tag in before),len(section)),number)
    number.set(q('start'),'1')
    number.set(q('fmt'),'decimal')
    front = deepcopy(section)
    front.find(q('pgNumType')).set(q('fmt'),'upperRoman')
    rf.prop_container(previous,'pPr').append(front)


def check_footer(doc, parts):
    section = doc.find(q('body')).find(q('sectPr'))
    require(section is not None,'缺少末节。')
    footer = section.find(q('footerReference')+'[@'+q('type')+'="default"]')
    require(footer is not None,'缺少默认页脚。')
    rid = footer.get('{'+sx.R+'}id')
    rels = sx.xml(parts['word/_rels/document.xml.rels'])
    name = next((r.get('Target','').removeprefix('/word/') for r in rels
                 if r.get('Id')==rid and r.get('TargetMode','Internal')=='Internal'), '')
    require(re.fullmatch(r'footer[0-9]*\.xml',name) and 'word/'+name in parts,'需要本地页脚。')
    root = sx.xml(parts['word/'+name])
    fields = root.xpath('.//w:instrText/text()|.//w:fldSimple/@w:instr',namespaces=sx.NS)
    require(any(re.fullmatch(r'\s*PAGE\s*',f,re.I) for f in fields),'需要跟随分节编号的普通 PAGE 页脚。')


def apply(doc, spec, parts):
    body = doc.find(q('body'))
    for item in boundaries(doc,spec):
        i = item['id']
        p = body[i]
        prev = p.getprevious()
        if item['start']=='roman_restart':
            check_footer(doc,parts)
            restart(body,prev,p)
        elif item['start']=='new_page' and prev is not None:
            if prev.xpath('./w:pPr/w:sectPr|.//w:br[@w:type="page"]',namespaces=sx.NS):
                continue
            rf.replace_props(rf.prop_container(p,'pPr'),{'pageBreakBefore':{'val':1}},rf.P_ORDER)


def check(doc, spec, pages):
    """Use original block numbers even after unrelated empty break removals."""
    if spec is None:
        return None
    visible = [align.key(''.join(page)) for page in pages]
    def locate(key):
        matches = [i for i,text in enumerate(visible,1) if key and key in text]
        return matches[0] if len(matches)==1 else None
    def visible_edges(page):
        lines = pages[page-1]
        return (lines[0],lines[-1]) if lines else ()
    def label(page,value):
        return any(align.key(v)==value for v in visible_edges(page))
    def roman_run(end):
        # Locate a continuous I, II, ... sequence immediately before the body.
        start = next((j for j in range(end,0,-1) if label(j,'i')),None)
        if start is None:
            return False
        for j in range(start,end+1):
            n = j-start+1
            roman = ''
            for step,token in ((1000,'m'),(900,'cm'),(500,'d'),(400,'cd'),(100,'c'),
                               (90,'xc'),(50,'l'),(40,'xl'),(10,'x'),(9,'ix'),(5,'v'),(4,'iv'),(1,'i')):
                count,n = divmod(n,step)
                roman += token*count
            if not label(j,roman):
                return False
        return True
    body = doc.find(q('body'))
    rows = []
    for item in boundaries(doc,spec):
        i, start = item['id'], item['start']
        prior = next((align.key(sx.txt(n)) for n in body[i].itersiblings(preceding=True)
                      if align.key(sx.txt(n))), '')
        previous = locate(prior[-24:])
        here = locate(align.key(sx.txt(body[i]))[:24])
        status = 'REVIEW_REQUIRED'
        if start=='flow':
            status = 'OBSERVED'
        elif here and (previous or not prior):
            if start=='same_page':
                ok = previous==here
            else:
                ok = here>previous if previous else here==1
            status = 'PASS' if ok else 'MISMATCH'
            if ok and start=='roman_restart' and not (previous and here==previous+1 and label(here,'1') and
                    roman_run(previous)):
                status = 'REVIEW_REQUIRED'
        rows.append(dict(**item,previous_page=previous,page=here,status=status))
    return dict(genre=spec['genre'],basis=spec['basis'],boundaries=rows,
                status='REVIEW_REQUIRED' if any(r['status'] in ('REVIEW_REQUIRED','MISMATCH') for r in rows)
                else 'OBSERVED' if all(r['status']=='OBSERVED' for r in rows) else 'PASS')


def review_choice(doc, spec, pages, blocks):
    """Verify the selected mechanics separately from support for a shared page.

    Look at the original block IDs in the rendered trial, even when the agent
    leaves the boundary out of its plan or removes unrelated blank paragraphs.
    """
    result = check(doc,spec,pages)
    # In multilingual front matter an unfamiliar second abstract title may
    # itself have a heading style. Earlier transitions remain visual hints.
    terminal = hints(blocks)[-1:]
    shared = [note for note in terminal if note['shared_page'] is not None]
    if not shared:
        return result
    if result is None:
        result = dict(status='OBSERVED',boundaries=[])
    if result['status']=='REVIEW_REQUIRED':
        return result
    supplied = {row['id'] for row in result['boundaries']
                if row.get('source_excerpt') and row['start'] in ('same_page','flow')}
    missing = sorted({note['following'] for note in shared}-supplied)
    result.update(plan_check=result['status'], shared=shared, compare_blocks=missing,
                  status='COMPARE_REQUIRED' if missing else 'AGENT_CITED')
    return result
