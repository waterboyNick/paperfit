"""Rebuild a local outer cover from typed fields, allowlisted formatting and approved images."""
import io
import re

from docx.oxml import OxmlElement
from docx.shared import Pt
from docx.text.paragraph import Paragraph
from PIL import Image

from . import align, style_extraction as sx
from .thesis_structure import check

q = sx.q
ALIASES = {
    'grade_major':'年级与专业 年级专业','name_id':'姓名与学号 姓名学号',
    'station':'站点名称 教学点', 'period':'起止日期 起止时间',
    'level':'层次 学历层次 培养层次', 'study_mode':'教学形式 学习形式',
    'subdiscipline':'二级学科','exam_id':'准考证号 考生编号',
    'defense_chair':'答辩委员会主席','defense_grade':'答辩成绩',
    'title_en':'Title 外文题目 英文题目 英文标题 课题名称（英文）',
    'title':'题目 论文题目 中文题目 中文标题 课题名称 论文（设计）题目 毕业论文题目',
    'name':'姓名 作者 学生 学生姓名 论文作者 作者姓名',
    'id':'学号 学生学号', 'college':'学院 培养单位 所在学院 院系 学院（系） 所属学院',
    'major':'专业 专业名称 学科专业 本科专业', 'department':'系别 系',
    'class':'班级', 'grade':'年级', 'major_class':'专业班级',
    'advisor':'指导教师 指导老师 导师 指导教师1', 'advisor2':'指导教师2 合作指导教师', 'degree':'申请学位类别 学位类别 申请学位',
    'rank':'职称','direction':'研究方向','code':'编号','classification':'分类号 中图分类号','udc':'UDC UDC分类号',
    'security':'密级','company':'企业导师 校外导师 校外指导教师','reviewer':'评阅教师',
    'date':'日期 完成日期 完成时间 提交日期 论文完成时间',
}
KEYS = {k:v for v,names in ALIASES.items() for k in names.split()}
LABEL = re.compile('('+'|'.join(map(re.escape,sorted(KEYS,key=len,reverse=True)))+r')[:：]')
# Templates may show an example immediately after a field, without a colon.
# Extract only the label and always obtain the value from manuscript metadata.
EXAMPLE_FIELDS = {
    'exam_id': re.compile(r'[A-Za-z0-9_-]{5,32}'),
    'defense_chair': re.compile(r'[一-鿿xX×〇_·]{2,16}'),
    'degree': re.compile(r'[一-鿿xX×〇_]{0,18}(?:学士|硕士|博士)(?:学位)?'),
}
KIND = re.compile(r'^(?:[0-9Xx]{4}届)?(?:[\u4e00-\u9fff]{2,14}大学)?(?:本科生?|届)?毕业(?:设计|论文)(?:[（(](?:论文|设计)[）)])?(?:报告)?$')
# Keep an education or institution prefix separate from the degree phrase.
# These are generic document designations, never arbitrary thesis titles.
DESIGNATION = re.compile(r'(?P<prefix>高等学历继续教育|继续教育学院|高等教育自学考试)?'
                         r'(?P<degree>本科生?|学士|硕士研究生|博士研究生|博士|硕士)?'
                         r'(?P<work>学位论文|毕业设计报告书|毕业论文|毕业设计说明书)')
# Only passive formatting. Do not serialize source runs, drawings, fields, markup or links.
ALLOWED = set(('tblPr tblW jc tblInd tblBorders tblCellMar tblLayout tblGrid gridCol trPr trHeight '
               'tcPr tcW tcBorders tcMar vAlign gridSpan vMerge top bottom left right insideH insideV '
               'pPr spacing ind pBdr rPr rFonts sz szCs b bCs i u').split())
ATTRS = set(('w type val hRule sz space color ascii hAnsi eastAsia cs before after line lineRule '
             'firstLine firstLineChars left right hanging').split())


def clean(el):
    node = OxmlElement('w:'+sx.local(el.tag))
    for key,value in el.attrib.items():
        if key in {q(x) for x in ATTRS} and len(value)<=80:
            node.set(key,value)
    for child in el:
        if child.tag in {q(x) for x in ALLOWED}:
            node.append(clean(child))
    return node


def text(p):
    return re.sub(r'\s+','',''.join(p.xpath('./w:r/w:t/text()')))


def lines(el):
    return [el] if el.tag==q('p') else el.xpath('.//w:tc/w:p')


def region(view):
    blocks = [p for p in view._element.body if p.tag in (q('p'),q('tbl'))]
    strings = [''.join(map(text,lines(p))) for p in blocks]
    # Search before the first abstract. Prefer a title page over a booklet wrapper.
    end = next((i for i,t in enumerate(strings) if re.match(r'^(?:【|\[)?摘要',t)),len(blocks))
    titles = [i for i,t in enumerate(strings[:end]) if KIND.fullmatch(t)
              or any(KIND.fullmatch(text(p)) for p in lines(blocks[i]))]
    for i in titles:
        start = i
        for j in reversed(range(max(0,i-12),i)):
            t = strings[j]
            if blocks[j].xpath('.//w:sectPr|.//w:br[@w:type="page"]') or (t and not
                    re.match(r'^(?:编号|分类号|[\u4e00-\u9fff]{2,14}大学(?:继续教育学院)?$|涉密论文☐公开论文☐$)',t)):
                break
            start = j
        stop = i+1
        while stop<min(end,i+45):
            node,t = blocks[stop],strings[stop]
            if re.search('声明|承诺书|授权书|签名|任务书|开题报告|诚信承诺',t) or re.search('学院本科毕业',t) or (KIND.fullmatch(t) and t):
                break
            if node.xpath('.//w:br[@w:type="page"]') and not t:
                break
            stop += 1
            if node.xpath('.//w:sectPr|.//w:br[@w:type="page"]'):
                break
        while stop>i+1 and not strings[stop-1] and not blocks[stop-1].xpath('.//w:tbl'):
            stop -= 1
        group = blocks[start:stop]
        for block in group:
            if block.tag==q('p') and not text(block):
                label = Paragraph(block,view._body).style.name
                if label and label.casefold() in ('title','标题'):
                    block.set('empty-title','1')
        s = ''.join(strings[start:stop])
        if '指导' in s and re.search('姓名|学生|作者|学号',s):
            return group,1+sum(bool(n.xpath('.//w:sectPr')) for n in blocks[:start])
    raise ValueError('No supported outer cover with author and advisor fields')


def graphics(path,group):
    pkg = sx.package(path)
    rels = {r.get('Id'):r.get('Target') for r in sx.xml(pkg['word/_rels/document.xml.rels'])
            if r.get('Type','').endswith('/image') and r.get('TargetMode','Internal')=='Internal'}
    for n,block in enumerate(group):
        seen = set()
        for el in block.iter():
            if not isinstance(el.tag,str) or sx.local(el.tag) not in ('blip','imagedata'):
                continue
            for key,value in el.attrib.items():
                if 'relationships}' not in key or value not in rels:
                    continue
                target = rels[value]
                if not re.fullmatch(r'media/[\w.-]+\.(?:png|jpe?g)',target,re.I):
                    continue
                data = pkg['word/'+target]
                sha = sx.digest(data)
                if sha not in seen:
                    yield n,sha,data
                    seen.add(sha)


def field_value(k,values,report):
    if k in ('grade_major','name_id'):
        return '    '.join(field_value(part,values,report) for part in k.split('_'))
    if k not in values or not values[k]:
        report['unfilled'].append(k)
        return '________'
    report['filled'].append(k)
    return values[k]


def rewrite(t,values,report):
    if not t:
        return ''
    if DESIGNATION.fullmatch(t):
        return t
    if t.startswith('届') and KIND.fullmatch(t):
        return field_value('year',values,report)+t
    if re.fullmatch('涉密论文☐公开论文☐',t):
        return '涉密论文 ☐    公开论文 ☐'
    if t.endswith('大学继续教育学院'):
        return field_value('institution',values,report)+'继续教育学院'
    if re.match('^题目[（(]',t):
        return field_value('title',values,report)
    if re.match(r'^完成日期[0-9Xx]',t):
        return '完成日期：'+field_value('date',values,report)
    if t in KEYS:
        return t+'：'+field_value(KEYS[t],values,report)
    for key,pattern in EXAMPLE_FIELDS.items():
        for label in ALIASES[key].split():
            if t.startswith(label) and pattern.fullmatch(t[len(label):]):
                return label+'：'+field_value(key,values,report)
    if re.match('^[0-9Xx]{4}届',t) and KIND.fullmatch(t):
        return field_value('year',values,report)+t[4:]
    if KIND.fullmatch(t):
        base = re.sub('^.*大学','',t)
        return (values.get('institution','') if t!=base else '')+base
    if re.fullmatch(r'[\u4e00-\u9fff]{2,14}大学',t):
        return field_value('institution',values,report)
    if re.fullmatch('学校代码[：:]?\\d{4,6}',t):
        return t
    if re.fullmatch(r'(?:FINAL|PROJECT|THESIS|OF|UNDERGRADUATE|BACHELOR|DEGREE|/)+',t,re.I):
        return ' '.join(re.findall(r'FINAL|PROJECT|THESIS|OF|UNDERGRADUATE|BACHELOR|DEGREE|/',t,re.I))
    if re.fullmatch('[（(]?\\d{3,4}届[）)]?',t):
        return '（'+field_value('year',values,report)+'届）'
    if re.fullmatch('[二〇一零三四五六七八九十年月日0-9×X]{4,}',t) and '年' in t:
        return field_value('date',values,report)
    if '外文标题' in t or '英文标题' in t:
        return field_value('title_en',values,report)
    if re.match(r'^(?:示例[:：]|(?:论文题目|论文标题|题目|标题)+$)',t) or '中文标题' in t:
        return field_value('title',values,report)
    if t=='教务处制表':
        return t
    if re.fullmatch('[\u4e00-\u9fff]{2,14}大学[\u4e00-\u9fff]{1,14}学院',t):
        return values.get('institution','')+field_value('college',values,report)
    parts = []
    for m in LABEL.finditer(t):
        k = KEYS[m[1]]
        if k=='title' and t.endswith('英文'):
            k='title_en'
        parts.append(m[1]+'：'+field_value(k,values,report))
    if not parts:
        report['omitted_blocks'] += 1
    return '    '.join(parts)


def make_p(doc,src,value,kind):
    p = Paragraph(OxmlElement('w:p'),doc._body)
    props = src.find(q('pPr'))
    if props is not None:
        p._p.append(clean(props))
    fmt = p.paragraph_format
    if not value:
        fmt.line_spacing = Pt(8)
        fmt.space_before = fmt.space_after = Pt(0)
        return p._p
    run = p.add_run(value)
    attrs = src.xpath('./w:r[w:t]/w:rPr')
    if attrs:
        run._r.insert(0,clean(attrs[0]))
    if kind in ('heading','title','institution'):
        fmt.alignment = 1
    font = run.font
    if not font.size:
        font.size = Pt(dict(heading=24,title=17,institution=24).get(kind,14))
    if kind in ('heading','title','institution'):
        font.bold=True
    if font.size.pt>36 and kind!='institution':
        font.size=Pt(36)
    if kind=='cell' and (value.rstrip(':：') in KEYS or len(value)>16):
        font.size=Pt(min(font.size.pt,12 if len(value)>5 else 13))
        fmt.first_line_indent = fmt.left_indent = fmt.right_indent = Pt(0)
    if '☐' in value:
        fmt.first_line_indent = fmt.left_indent = fmt.right_indent = Pt(0)
        fmt.alignment = 2
        font.size = Pt(11)
    if kind=='field' and re.match(r'^(题目|论文|课题名称)',value):
        font.size=Pt(min(font.size.pt,17))
        fmt.line_spacing=1.35
    if kind=='title' and len(value)>16:
        font.size=Pt(min(font.size.pt,18))
    if kind=='field' and len(value)>32:
        font.size=Pt(min(font.size.pt,14))
    if fmt.line_spacing_rule is not None and fmt.line_spacing_rule==4 and fmt.line_spacing < font.size*1.15:
        fmt.line_spacing = Pt(font.size.pt*1.35)
    return p._p


def spacer(cell):
    if cell.tag!=q('tc') or cell.getnext() is None or cell.getnext().tag!=q('tc'):
        return False
    widths=cell.xpath('./w:tcPr/w:tcW[@w:type="dxa"]/@w:w')
    return bool(widths and widths[0].isdigit() and 0<int(widths[0])<480 and
                not cell.xpath('.//w:t[normalize-space()]|.//w:tbl|.//w:drawing'))


def _balance_designation(doc,node,report):
    """Prevent breaks inside a degree phrase when a cover heading exceeds its line."""
    para = Paragraph(node,doc._body)
    designation = DESIGNATION.fullmatch(para.text)
    if not designation or not designation['prefix'] or len(para.runs)!=1:
        return
    section = doc.sections[0]
    if any(k is None for k in (section.page_width,section.left_margin,section.right_margin)):
        return
    area = (section.page_width-section.left_margin-section.right_margin-(section.gutter or 0))/12700
    fmt = para.paragraph_format
    area -= sum(max(0,x or 0) for x in (fmt.left_indent,fmt.right_indent,fmt.first_line_indent))/12700
    run = para.runs[0]
    space = run._r.xpath('./w:rPr/w:spacing/@w:val')
    extra = int(space[0])/20 if space and re.fullmatch(r'-?\d+',space[0]) else 0
    advance = run.font.size.pt+extra
    first,second = designation['prefix'],para.text[designation.end('prefix'):]
    if max(len(first),len(second))*advance <= area < len(para.text)*advance:
        run.text = first+'\n'+second
        report['balanced_heading'] = True


def _fit_label(tc,para,label,report):
    """Reclaim horizontal cell padding for short labels without resizing the grid."""
    widths = tc.xpath('./w:tcPr/w:tcW[@w:type="dxa"]/@w:w')
    if not widths or not widths[0].isdigit() or not int(widths[0]):
        return
    width = int(widths[0])
    run = para.runs[0]
    needed = round(run.font.size.pt*20*len(para.text))
    if width-needed>=250:
        return
    # Respect inherited borders and vertical alignment. Only horizontal insets change.
    normal_margin = max(0,min(108,(width-needed-32)//2))
    if width<needed+32:
        report.setdefault('narrow_label_review',[]).append(label)
        return
    tcpr = tc.find(q('tcPr'))
    margins = tcpr.find(q('tcMar'))
    if margins is None:
        margins = OxmlElement('w:tcMar')
        tcpr.insert_element_before(margins,'w:vAlign')
    for edge in ('left','right'):
        element = margins.find(q(edge))
        if element is None:
            element = OxmlElement('w:'+edge)
            index = len(margins)
            if edge=='left':
                index = next((i for i,e in enumerate(margins) if e.tag in (q('bottom'),q('right'))),index)
            margins.insert(index,element)
        old = element.get(q('w'),'108')
        element.set(q('type'),'dxa')
        element.set(q('w'),str(min(normal_margin,int(old) if old.isdigit() else 108)))
    report.setdefault('adjusted_label_padding',[]).append(label)


def table(doc,src,values,report):
    dest = OxmlElement('w:tbl')
    for elem in src:
        if elem.tag in (q('tblPr'),q('tblGrid')):
            dest.append(clean(elem))
        if elem.tag!=q('tr'):
            continue
        tr = OxmlElement('w:tr')
        dest.append(tr)
        props = elem.find(q('trPr'))
        if props is not None:
            tr.append(clean(props))
            for h in tr.xpath('./w:trPr/w:trHeight'):
                h.set(q('hRule'),'atLeast')
        pending = None
        for cell in elem.findall(q('tc')):
            tc = OxmlElement('w:tc')
            tr.append(tc)
            if cell.find(q('tcPr')) is not None:
                tc.append(clean(cell.find(q('tcPr'))))
            for node in cell:
                if node.tag==q('tbl'):
                    tc.append(table(doc,node,values,report))
                if node.tag!=q('p'):
                    continue
                t = text(node)
                label = t.rstrip('：:')
                if pending and spacer(cell):
                    value = ''
                elif pending:
                    value = field_value(pending,values,report)
                    pending = None
                elif (label in KEYS and cell.getnext() is not None and
                      not any(LABEL.match(text(x)) or text(x).startswith('学校代码')
                              for x in cell.getnext().findall(q('p')))):
                    pending = KEYS[label]
                    value = t
                else:
                    value = rewrite(t,values,report)
                paragraph = make_p(doc,node,value,'heading' if KIND.fullmatch(t) else 'cell')
                tc.append(paragraph)
                if label in KEYS and value==t:
                    _fit_label(tc,Paragraph(paragraph,doc._body),label,report)
            if len(tc)==0 or tc[-1].tag!=q('p'):
                tc.append(OxmlElement('w:p'))
    return dest


def insert(doc,group,assets,values,approved):
    check(all(isinstance(v,str) and len(v)<=256 and not re.search(r'[\x00-\x1f]',v)
              for v in values.values()),'Use short, plain cover values')
    body = doc._element.body
    cut = next(p for p in body if p.tag==q('p') and p.xpath('./w:pPr/w:sectPr'))
    check(any(p.style.style_id=='PFPlancover_title' for p in doc.paragraphs),'Expected generated cover')
    for p in list(cut.itersiblings(preceding=True)):
        body.remove(p)
    report = dict(filled=[],unfilled=[],omitted_blocks=0,images=0,tables=0)
    check(set(approved)<={h for _,h,_ in assets},'Approved image not found in selected cover')
    blank_title = next((i for i,b in enumerate(group) if b.tag==q('p') and not text(b)
                       and b.get('empty-title')=='1'),None)
    if any('题目' in text(p) for b in group for p in lines(b)):
        blank_title = None
    for i,block in enumerate(group):
        box = re.sub(r'\s+','',''.join(block.xpath('.//w:txbxContent//w:t/text()')))
        code = re.search(r'学校代码[：:\s]*(\d{4,6})',box)
        if code:
            fields = ['学校代码 '+code[1]]
            for label,key in [('密级','security'),('中图分类号','classification'),('UDC','udc')]:
                if label in box:
                    fields.append(label+' '+field_value(key,values,report))
            header = make_p(doc,OxmlElement('w:p'),'    '.join(fields),'info')
            Paragraph(header,doc._body).runs[0].font.size = Pt(10)
            cut.addprevious(header)
        images = [(h,data) for n,h,data in assets if n==i and h in approved]
        if images:
            p = Paragraph(OxmlElement('w:p'),doc._body)
            p.alignment = 1
            p.paragraph_format.line_spacing = 1.0
            extents = [n for n in block.xpath('.//wp:extent') if
                       n.getparent().xpath('.//*[local-name()="blip"]')]
            for index,(h,data) in enumerate(images):
                with Image.open(io.BytesIO(data)) as im:
                    check(im.format in ('PNG','JPEG') and im.width*im.height<=16000000,'Unsupported cover image')
                    # Normalize to pixels only, discarding EXIF and source metadata.
                    image = im.convert('RGBA')
                    image.info.clear()
                    buf = io.BytesIO()
                    image.save(buf,format='PNG')
                    width = min(200 if len(images)>1 else 265, (65 if len(images)>1 else 92)*im.width/im.height)
                    if len(extents)==len(images):
                        width = min(350,max(12,int(extents[index].get('cx'))/12700),
                                    125*im.width/im.height)
                p.add_run().add_picture(buf,width=Pt(width))
                report['images'] += 1
            if block.tag!=q('tbl'):
                cut.addprevious(p._p)
        if block.tag==q('tbl'):
            rebuilt = table(doc,block,values,report)
            if images:
                cells = block.xpath('.//w:tc')
                owner = next((j for j,c in enumerate(cells) if c.xpath('.//w:drawing|.//w:pict')),None)
                check(owner is not None,'Unknown table image position')
                rebuilt.xpath('.//w:tc')[owner].find(q('p')).addprevious(p._p)
            cut.addprevious(rebuilt)
            report['tables'] += 1
        else:
            t = text(block)
            v = field_value("title",values,report) if i==blank_title else rewrite(t,values,report)
            if not v and (images or t):
                continue
            kind = ('heading' if KIND.fullmatch(t) else 'title' if v==values.get('title')
                    else 'institution' if v==values.get('institution') else 'field')
            paragraph = make_p(doc,block,v,kind)
            if t==v:
                _balance_designation(doc,paragraph,report)
            cut.addprevious(paragraph)
    report['pending_graphics'] = sorted({h for _,h,_ in assets}-set(approved))
    report['filled'] = sorted(set(report['filled']))
    report['unfilled'] = sorted(set(report['unfilled']))
    check({'title','name','advisor'}<=set(report['filled']),'Missing title, name or advisor on outer cover')
    return report


def compact(doc):
    """Reduce excess vertical spacing only on an actually overflowing cover."""
    for node in doc._element.body:
        if node.tag==q('p') and node.xpath('./w:pPr/w:sectPr'):
            break
        for p in lines(node):
            fmt = Paragraph(p,doc._body).paragraph_format
            if p.xpath('.//w:drawing'):
                continue
            fmt.space_before = fmt.space_after = Pt(0)
            fmt.line_spacing = 1.12 if text(p) else Pt(4)
        for h in node.xpath('.//w:trHeight'):
            h.set(q('val'),str(min(int(h.get(q('val'),'0')),540)))
