"""Evidence-bound appendix labels, applied before the thesis and TOC are built."""
import re
import unicodedata
from collections import Counter

from . import style_extraction as sx, written

# The structured importer currently accepts at most five appendices.
SERIES = {'decimal':'123456789', 'latin':'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'chinese':'一二三四五六七八九'}
NAME = r'附\s*录'
TOKEN = re.compile(NAME+r'\s*([A-Za-z0-9０-９Ａ-Ｚ一二三四五六七八九十]+)')
TITLE = re.compile(r'^\s*'+NAME+r'\s*([A-Z1-9一二三四五六七八九])(?=$|[\s：:、])')
SIGNS = {'decimal':r'阿拉伯数字|1[、，,]2', 'latin':r'(?:英文字母|大写字母)|A[、，,]B',
         'chinese':r'(?:中文|汉字|汉语)数字|一[、，,]二'}
GUIDANCE = ('可选返回 appendix 对象。需要裁决附录编号时填写 style（decimal、latin、chinese）与'
            ' evidence（支持该编号的段落编号），区分附录序号、页码和附录内部图表编号。'
            '冲突无法裁决或原稿需保留时填 {"style":"preserve"}。')


def cues(text, reviewed=False):
    """Only local clauses about appendix numbering or paired examples are decisive."""
    styles=set()
    uncertain=False
    for clause in re.split('[。；;！？]',unicodedata.normalize('NFKC',text)):
        t=re.sub(r'[\s“”"‘’]+','',clause)
        if '附录' not in t:
            continue
        # Page, figure and table numbering may follow a different convention.
        t=re.sub('^.*页码[^,]*,(?=.*附录)','',t)
        if re.search('附录(?:中|内).*?(?:公式|图|表)|附录(?:的)?序号后',t):
            continue
        negative=re.search('不得|不用|不可|不要|禁止|不使用|不采用|不能|不应|不允许',t)
        if reviewed and (negative or '页码' in t):
            continue
        for style,series in SERIES.items():
            pair='附录'+series[0]+r'[、,和及或至~…-]+附录'+series[1]+r'(?![A-Za-z0-9])'
            if re.search(pair,t):
                styles.add(style)
            rule=r'附录(?:的|各)?(?:序号|编号|标号|顺序|依次|采用|以|按|用|应|须)[^。;]{0,22}'
            if re.search(rule+r'(?:'+SIGNS[style]+')',t):
                styles.add(style)
            # A human/model may resolve a less explicit instruction using its context.
            if reviewed and re.search('附录(?:'+series[0]+'(?![A-Za-z0-9])|.{0,25}(?:'+SIGNS[style]+'))',t):
                styles.add(style)
        if negative or re.search(r'任选|二选一|或|页码',t):
            uncertain=True
    return styles,uncertain


def validate(choice,evidence):
    check=sx.check
    check(isinstance(choice,dict) and set(choice)<={'style','evidence'} and
          isinstance(choice.get('style'),str) and choice['style'] in (*SERIES,'preserve'),
          'Invalid appendix numbering decision')
    loc=choice.get('evidence')
    if choice['style']=='preserve' and 'evidence' not in choice:
        return
    check(isinstance(loc,str) and loc in evidence and isinstance(evidence[loc],dict),
          'Missing appendix evidence')
    text=evidence[loc]['text']
    check(re.search(NAME,text) and (choice['style']=='preserve' or choice['style'] in cues(text,True)[0]),
          'Evidence does not support the appendix decision')


def plan(template,review):
    from .harness_rules import PREFIX
    evidence={PREFIX[loc['part']]+str(loc['paragraph']):dict(text=text)
              for loc,text in written.locations(sx.Reference(template)) if re.search(NAME,text)}
    choice=review.get('appendix') if isinstance(review,dict) else None
    if choice is not None:
        validate(choice,evidence)
        return dict(status='PRESERVED',origin='agent',style=choice['style'],
                    evidence=[choice['evidence']] if choice.get('evidence') else [])
    samples={k:{} for k in SERIES}
    found={}
    ambiguous=False
    for loc,row in evidence.items():
        text=row['text']
        styles,unsure=cues(text)
        if styles:
            found[loc]=styles
            ambiguous |= unsure
        m=TITLE.match(text)
        if m:
            for k,series in SERIES.items():
                if m[1] in series[:2]:
                    samples[k][m[1]]=loc
    for k,hits in samples.items():
        if len(hits)==2:
            for loc in hits.values():
                found.setdefault(loc,set()).add(k)
    styles=set().union(*found.values())
    conflict=ambiguous or len(styles)>1
    return dict(status='PRESERVED',origin='template',style=next(iter(styles)) if styles and not conflict else None,
                evidence=list(found),conflict=conflict)


def ambiguous(m,mapping,bibliography=False):
    before,after=m.string[:m.start()],m.string[m.end():]
    return (m[1] not in mapping or
            (bibliography and not re.search(r'(?:见|参阅|参照|详载于)\s*$',before)) or
            re.search(r'》(?:的)?\s*$',before) or
            re.match(r'\s*(?:[.．－-]\d|[至到、,，和及~－-]\s*[A-Z0-9一二三四五六七八九])',after))


def apply(doc,tail,sections,notes,report):
    """Plan every replacement first. Never edit protected stories or guess missing targets."""
    titles=[item['title'] for item in sections.get('appendices',[])]
    if not titles:
        return
    def keep(reason):
        report.update(status='REVIEW_REQUIRED',message=reason+'，已保留原附录编号。')
    if report.get('conflict'):
        return keep('模板中的附录编号要求有歧义')
    style=report['style']
    if not style or style=='preserve':
        return
    labels=[TITLE.match(t) for t in titles]
    ids=''.join(m[1] for m in labels if m)
    if len(ids)!=len(titles) or not any(seq.startswith(ids) for seq in SERIES.values()):
        return keep('附录标题不明确或编号不连续')
    if SERIES[style].startswith(ids):
        report['status']='MATCH'
        return
    mapping={old:SERIES[style][i] for i,old in enumerate(ids)}
    # Protected parts cannot be relabeled. A partial change would leave stale references.
    if (notes and TOKEN.search(sx.txt(sx.xml(notes)))) or any(
            TOKEN.search(''.join(t._tbl.xpath('.//w:t/text()'))) for t in doc.tables):
        return keep('表格或脚注中有附录引用')
    edits=[]
    counts=Counter()
    refs=False
    front=True
    for p in doc.paragraphs:
        text=p.text
        key=''.join(text.split()).rstrip('：:')
        if key=='摘要':
            front=False
        if key=='参考文献':
            refs=True
        for m in TOKEN.finditer(text):
            # Never rewrite a bibliographic title or an ambiguous range.
            if front or ambiguous(m,mapping,refs):
                return keep('存在无法确认目标的附录引用')
            counts[m[1]]+=1
        if TOKEN.search(text):
            edits.append((p,TOKEN.sub(lambda m:'附录'+mapping[m[1]],text)))
    revised=[]
    for line in tail:
        if line in titles:
            if len(list(TOKEN.finditer(line)))!=1:
                return keep('附录标题含多个编号')
        elif any(ambiguous(m,mapping) for m in TOKEN.finditer(line)):
            return keep('附录中存在无法确认目标的引用')
        counts.update(m[1] for m in TOKEN.finditer(line))
        revised.append(TOKEN.sub(lambda m:'附录'+mapping[m[1]],line))
    # Plain import has already replaced drawings/notes by inert slots. Do not
    # flatten native objects in a paragraph containing a reference.
    for p,_ in edits:
        if (any(n.tag not in (sx.q('pPr'),sx.q('r')) for n in p._p)
                or any(n.tag not in (sx.q('rPr'),sx.q('t'),sx.q('tab'),sx.q('br'))
                       for r in p.runs for n in r._r)):
            return keep('附录引用包含复杂对象')
    for p,text in edits:
        p.text=text
    tail[:]=revised
    report.update(status='UPDATED',mapping=dict(mapping),updates=sum(counts.values()),
                  expected={mapping[k]:n for k,n in counts.items()})


def verify(doc,report):
    if report['status']!='UPDATED':
        return
    expected=report['expected']
    observed=Counter()
    headings=[]
    toc=[]
    for p in doc.paragraphs:
        if p.style.style_id.startswith('TOC'):
            toc.append(p.text.split('\t')[0])
        else:
            observed.update(m[1] for m in TOKEN.finditer(p.text))
            if p.style.style_id=='PFPlanappendix_heading':
                headings.append(p.text)
    labels=[m[1] for h in headings if (m:=TITLE.match(h))]
    sx.check(observed==expected and len(headings)==len(expected) and labels==list(report['mapping'].values())
             and all(toc.count(h)==1 for h in headings),
             'Appendix labels and references must agree with the generated contents')
    report['verified']=True
