"""Strict main-story import of an unformatted bilingual thesis DOCX."""
from copy import deepcopy
import re
from uuid import uuid4

from . import style_extraction as sx, thesis_structure as ts, word_desktop, crossref_gate
from .auto_cover import KEYS

q, check = sx.q, ts.check
M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'
MATH = (M+'oMath', M+'oMathPara')
TOKEN = re.compile(r'\[([1-9]\d*)\]|表\s*([1-9]\d*)(?![\d.\-])')
HEADING = re.compile(r'^(\d+(?:\.\d+){0,3})[、．.\s]+([^\d\s].*)$')


def norm(text):
    return ''.join(text.split())


def paragraph(p):
    return ''.join(n.text or '' if n.tag==q('t') else ' ' for n in
                   p.xpath('./w:r/w:t|./w:r/w:tab|./w:r/w:br', namespaces=sx.NS)).strip()


def matrix(table):
    check(not table.xpath('.//w:gridSpan|.//w:vMerge|.//w:hMerge|.//w:tbl',namespaces=sx.NS),
          'Merged or nested draft table requires review')
    rows = []
    for tr in table.findall(q('tr')):
        cells = []
        for cell in tr.findall(q('tc')):
            ps = cell.findall(q('p'))
            check(len(ps)==1 and not ps[0].findall(q('pPr')+'/'+q('numPr')),
                  'Multi-paragraph or numbered table cell requires review')
            cells.append(paragraph(ps[0]))
        rows.append(cells)
    check(len(rows)>=2 and len(rows[0]) and len(set(map(len,rows)))==1,'Expected rectangular table')
    return rows


def declaration_title(text):
    return bool(re.fullmatch(
        r'[一-鿿（）()]{0,45}(?:原创性声明|独创性声明|诚信声明书?|诚信承诺书?|知识产权声明书|'
        r'授权书|授权声明|使用授权说明|原创声明|论文(?:（设计）)?的声明)|承诺书',norm(text)))


def split_front(lines):
    starts = [i for i,t in enumerate(lines) if declaration_title(t)]
    fields = metadata(lines[:starts[0]] if starts else lines)
    items = []
    for i,j in zip(starts,starts[1:]+[len(lines)]):
        paragraphs = lines[i+1:j]
        check(paragraphs,'Empty declaration')
        check(not any(re.match(r'^(?:姓名|学号|专业|学院|导师|指导教师)[:：]',norm(t))
                      for t in paragraphs),'Ambiguous cover fields in declaration')
        items.append(dict(title=lines[i],paragraphs=paragraphs))
    return fields,items


def metadata(lines):
    fields = {}
    def put(key,value):
        check(key not in fields or fields[key]==value,'Conflicting draft cover field '+key)
        fields[key] = value
    for line in lines:
        for part in re.split(r'\s{2,}|\t',line):
            if not part:
                continue
            pair = re.fullmatch(r'([^:：]+)[:：]\s*(.+)',part)
            if pair and norm(pair[1]) in KEYS:
                put(KEYS[norm(pair[1])],pair[2].strip())
            elif part.endswith('大学'):
                put('institution',part)
            elif part.endswith('学院'):
                put('college',part)
            elif part.endswith('专业'):
                put('major',part[:-2])
            elif re.fullmatch(r'\d{4}年\d{1,2}月(?:\d{1,2}日)?',part):
                put('date',part)
            else:
                raise ValueError('Unrecognized draft front matter. Review cover fields.')
    return fields


def import_docx(path):
    word_desktop.gate(path)
    ref = sx.Reference(path)
    for name,raw in ref.pkg.items():
        if re.fullmatch(r'word/(?:header|footer)\d*\.xml',name):
            part = sx.xml(raw)
            check(not sx.txt(part).strip() and not part.xpath('.//w:drawing|.//w:pict|.//w:fldChar',namespaces=sx.NS),
                  'Nonempty draft header/footer requires review')
    body = ref.doc.find(q('body'))
    reserved = ('drawing pict object altChunk sdt fldSimple fldChar instrText del ins moveFrom moveTo '
                'hyperlink footnoteReference endnoteReference commentReference customXml smartTag contentPart txbxContent sym AlternateContent subDoc').split()
    for node in body.iter():
        check(sx.local(node.tag) not in reserved,'Unsupported draft content: '+sx.local(node.tag))
    entries = []
    equations = {}
    for node in body:
        if node.tag==q('sectPr'):
            continue
        if node.tag==q('tbl'):
            check(not any(e.tag in MATH for e in node.iter()),'Equation in table requires review')
            entries.append(('table',matrix(node)))
            continue
        check(node.tag==q('p'),'Unexpected main story element')
        check(all(t.getparent().tag==q('r') and t.getparent().getparent() is node
                  or any(a.tag in MATH for a in t.iterancestors()) for t in node.iter(q('t'))),
              'Unexpected nested text in draft')
        text = paragraph(node)
        maths = [e for e in node if e.tag in MATH]
        if any(e.tag in MATH for e in node.iter()):
            check(len(maths)==1 and not text and all(e.tag.startswith(M) or
                  e.tag in {q(k) for k in ('rPr','rFonts','sz','szCs','b','bCs','i','iCs','color','lang','rStyle')}
                  for e in maths[0].iter()),'Only standalone native Word equations supported')
            check(not any(k.startswith('{'+sx.R+'}') for e in maths[0].iter() for k in e.attrib),
                  'Equation has relationships')
            text = 'PFMath'+uuid4().hex
            equations[text] = deepcopy(maths[0])
        if not text:
            continue
        level = ref.heading_level(node)
        if level is None and re.fullmatch(r'(?:heading|标题)\s*4',ref.name(ref.sid(node)),re.I):
            level = 4
        check(not ref.num_info(node)[0] or level,'Numbered non-heading requires review')
        entries.append((level,text))
    def anchor(pattern):
        hits = [i for i,(typ,t) in enumerate(entries) if typ!='table' and re.fullmatch(pattern,norm(t),re.I)]
        check(len(hits)==1,'Missing or ambiguous draft marker: '+pattern)
        return hits[0]
    zh,en,bib = [anchor(s) for s in ('摘要[:：]?','abstract[:：]?','参考文献[:：]?')]
    check(0<zh<en<bib and all(k!='table' for k,t in entries[:en+1]+entries[bib:]),'Draft section order')
    fields,declarations = split_front([t for k,t in entries[1:zh]])
    check(not any(k=='table' for k,t in entries[:en]),'Unexpected front table')
    thesis = {'cover':dict(label='本科毕业论文',**({'institution':fields['institution']} if 'institution' in fields else {}))}
    if declarations:
        thesis['declarations'] = declarations
    for role,start,end,label in [('abstract',zh,en,'关键词'),('abstract_en',en,bib,'key\\s*words')]:
        matches = [(i,re.fullmatch(label+r'\s*[:：]\s*(.+)',t,re.I))
                   for i,(typ,t) in enumerate(entries[start+1:end],start+1) if typ!='table']
        found = [(i,m) for i,m in matches if m]
        check(len(found)==1,'Missing or ambiguous keywords: '+role)
        last,m = found[0]
        check(start+1<last and (role!='abstract' or last==end-1),'Unexpected abstract content')
        paras = [t for k,t in entries[start+1:last] if k!='table']
        check(len(paras)==last-start-1,'Table in abstract')
        thesis[role] = dict(paragraphs=paras,keywords=[x.strip() for x in re.split('[;；]',m[1]) if x.strip()])
    refs = []
    for k,t in entries[bib+1:]:
        m = re.fullmatch(r'\[(\d+)\]\s*(.+)',t)
        check(m and int(m[1])==len(refs)+1,'Expected consecutive bracketed references')
        refs.append(dict(id='r'+m[1],text=m[2]))
    blocks,expected,labels = [],[],[]
    tables = cites = links = 0
    for k,t in entries[last+1:bib]:
        if k=='table':
            check(blocks and blocks[-1]['type']=='paragraph','Table needs preceding caption')
            cap = re.fullmatch(r'表\s*(\d+)\s+(.+)',blocks[-1]['content'][0])
            tables += 1
            check(cap and int(cap[1])==tables,'Missing or out-of-order table caption')
            blocks[-1] = dict(type='table',id='t'+cap[1],caption=cap[2],rows=t)
            continue
        m = HEADING.fullmatch(t)
        if k or m:
            level = m[1].count('.')+1 if m else k
            check(not k or level==k,'Heading style and printed level disagree')
            labels.append(m[1] if m else None)
            blocks.append(dict(type='heading',level=level,text=m[2] if m else t))
        else:
            blocks.append(dict(type='paragraph',content=[t]))
            if t not in equations:
                expected.append(t)
    check(labels and refs,'Missing headings or references')
    for block in blocks:
        if block['type']!='paragraph':
            continue
        text = block['content'][0]
        parts = []
        end = 0
        for m in TOKEN.finditer(text):
            if m[2]:
                candidate=crossref_gate.OBJ_REF.match(text,m.start())
                if candidate and crossref_gate._prose_quantity(text,candidate):
                    continue
            if m.start()>end:
                parts.append(text[end:m.start()])
            if m[1]:
                check(int(m[1])<=len(refs),'Unknown reference')
                parts.append(dict(cite='r'+m[1]))
                cites += 1
            else:
                check(int(m[2])<=tables,'Unknown table reference')
                parts.extend(['表',dict(ref='t'+m[2])])
                links += 1
            end=m.end()
        if end:
            block['content'] = parts+([text[end:]] if text[end:] else [])
    spec = dict(title=entries[0][1],thesis=thesis,blocks=blocks,references=refs)
    for label,(_,_,number) in zip(labels,ts.headings(spec,'decimal4')):
        check(label is None or label==number,'Nonconsecutive printed heading number')
    check(all(sum(b.get('content')==[mark] for b in blocks)==1 for mark in equations),
          'Equation outside body')
    stats = dict(declarations=len(declarations),headings=len(labels),tables=tables,citations=cites,table_links=links,
                 references=len(refs),equations=len(equations),body_strings=len(expected))
    return spec,fields,equations,expected,stats


def restore(doc,equations):
    for token,math in equations.items():
        hits = [p for p in doc.paragraphs if p.text==token]
        check(len(hits)==1,'Missing native equation slot')
        hits[0].clear()
        hits[0]._p.append(deepcopy(math))


def signature(node):
    return (node.tag,sorted(node.attrib.items()),node.text,tuple(map(signature,node)))


def verify(doc,spec,equations,expected):
    body = doc._element.body
    actual = [e for p in body.findall(q('p')) for e in p if e.tag in MATH]
    check(list(map(signature,actual))==list(map(signature,equations.values())),'Equation XML changed')
    tables = [b['rows'] for b in spec['blocks'] if b['type']=='table']
    if tables:
        result = [[[c.text for c in row.cells] for row in t.rows] for t in doc.tables[-len(tables):]]
        check(tables==result,'Table cell data changed')
    visible = norm(''.join(body.xpath('.//w:t/text()')))
    for t in [spec['title']]+[s for r in ('abstract','abstract_en') for s in
            spec['thesis'][r]['paragraphs']+spec['thesis'][r]['keywords']]+expected+[r['text'] for r in spec['references']]:
        pos = visible.find(norm(t))
        check(pos>=0,'Draft text missing or reordered in output')
        visible = visible[pos+len(norm(t)):]
