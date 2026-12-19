"""Display native equations in a freshly assembled body, without editing math."""
import re
from collections import Counter
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.shared import Pt
from . import crossref_gate as gate, style_extraction as sx, written
from .word_engine import field, el
from .thesis_structure import check


def learn(path):
    examples=set()
    ref=sx.Reference(path)
    for p in ref.doc.iter(sx.q('p')):
        if any(sx.local(x.tag) in ('oMath','object') for x in p.iter() if isinstance(x.tag,str)):
            number=re.search(r'\(\d+([.-])\d+\)$',written.normalize(sx.txt(p)))
            if number:
                examples.add(number[1])
    for _,line in written.locations(ref):
        for clause in re.split('[。；]',written.normalize(line)):
            if not re.search(r'公式|算式|方程式',clause) or '附录' in clause:
                continue
            if re.search(r'(?:公式|算式|方程式).{0,32}(?:编号|序号|编排|按章)|(?:第.{1,6}(?:章|节|部分)).{0,12}公式',clause):
                examples.update(re.findall(r'(?<![.\d])\d+([.-])\d+(?![.\d])',clause))
    return sorted(examples)


def apply(doc,template,decision=None):
    """Use the last (body) section's text width for native center/right tabs."""
    paragraphs=doc.paragraphs
    equations=[p for p in paragraphs if p._p.xpath('./m:oMath') and not p.text.strip()]
    if not equations:
        return dict(count=0,numbers=[])
    evidence=learn(template)
    sep=evidence[0] if len(evidence)==1 else None
    if decision:
        sep=None if decision['mode']=='defer' else decision['mode']
    section=doc.sections[-1]
    width=section.page_width-section.left_margin-section.right_margin-(section.gutter or 0)
    check(width>0,'No room for native equations')
    next_id=max((int(k) for k in doc._element.xpath('.//w:bookmarkStart/@w:id') if k.isdecimal()),default=0)+1
    names=set(doc._element.xpath('.//w:bookmarkStart/@w:name'))
    chapter=0
    counts=Counter()
    numbers=[]
    for p in paragraphs:
        if gate.is_heading1(p._p):
            chapter+=1
            if sep and not any(f['code'].strip().casefold()==r'seq pfchapter \h' for f in gate.view(p._p)[2]):
                field(p,r'SEQ PFChapter \h','')
                for run in p.runs[-5:]:
                    run.font.hidden=True
        if p not in equations:
            continue
        math=p._p.xpath('./m:oMath')
        check(len(math)==1,'Expected one equation per display')
        if 'AW Equation' in doc.styles:
            p.style='AW Equation'
        fmt=p.paragraph_format
        fmt.first_line_indent=fmt.left_indent=fmt.right_indent=Pt(0)
        fmt.line_spacing=1.0
        fmt.keep_together=True
        if not sep:
            p.alignment=WD_ALIGN_PARAGRAPH.CENTER
            continue
        check(chapter>0,'Missing chapter for numbered equation')
        counts[chapter]+=1
        number=counts[chapter]
        p.alignment=WD_ALIGN_PARAGRAPH.LEFT
        fmt.tab_stops.clear_all()
        fmt.tab_stops.add_tab_stop(round(width/2),WD_TAB_ALIGNMENT.CENTER)
        fmt.tab_stops.add_tab_stop(width,WD_TAB_ALIGNMENT.RIGHT)
        math[0].addprevious(p.add_run('\t')._r)
        p.add_run('\t(')
        name='PF_Eq_'+str(len(numbers)+1)
        check(name not in names,'Equation bookmark conflict')
        p._p.append(el('bookmarkStart',id=next_id,name=name))
        field(p,r'SEQ PFChapter \c \* ARABIC',chapter)
        p.add_run(sep)
        field(p,r'SEQ Equation \r 1 \* ARABIC' if number==1 else r'SEQ Equation \* ARABIC',number)
        p._p.append(el('bookmarkEnd',id=next_id))
        p.add_run(')')
        numbers.append(str(chapter)+sep+str(number))
        next_id+=1
    return dict(count=len(equations),numbers=numbers,separators=evidence,decision=decision,
                review_required=decision['mode']=='defer' if decision else len(evidence)>1)
