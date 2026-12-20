"""Turn a reviewed chapter map into SEQ/REF fields, never arbitrary text edits."""
from copy import deepcopy
from . import crossref_gate as gate, style_extraction as sx
from .reformat import require

q = sx.q


def replace_span(p, a, b, number, build):
    text, spans, fields = gate.view(p)
    require(text[a:b] == number and not any(f for x,y,t,f in spans if x < b and y > a), '编号包含域或与原稿不符。')
    hits = [(x,y,t) for x,y,t,_ in spans if x < b and y > a]
    require(hits and hits[0][0] <= a and hits[-1][1] >= b, '编号范围不完整。')
    runs = [t.getparent() for _,_,t in hits]
    start = p.index(runs[0]) if runs[0].getparent() is p else -1
    require(start >= 0 and list(p)[start:start+len(runs)] == runs and all(
        r.tag == q('r') and [x.tag for x in r if x.tag != q('rPr')] == [q('t')]
        for r in runs), '编号跨越受保护对象。')
    def fragment(run, value):
        if not value:
            return []
        r = deepcopy(run)
        t = r.find(q('t'))
        t.text = value
        t.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
        return [r]
    items = fragment(runs[0], text[hits[0][0]:a])
    items.extend(build(runs[0],fragment))
    items.extend(fragment(runs[-1], text[b:hits[-1][1]]))
    p[start:start+len(runs)] = items


def apply(doc, plan):
    ps = list(doc.iter(q('p')))
    before = gate.audit_root(doc)
    require(isinstance(plan,dict) and set(plan)=={'chapters','resolve','reason'} and
            isinstance(plan['reason'],str) and plan['reason'].strip(), '缺少章节判断依据。')
    chapters, resolve = plan['chapters'], plan['resolve']
    require(isinstance(chapters,list) and all(type(i) is int and 0<=i<len(ps) for i in chapters)
            and chapters==sorted(set(chapters)) and isinstance(resolve,dict), '请按正文顺序指定章标题。')
    missing = {f"{x['paragraph']}:{x['start']}" for x in before['issues']
               if x['reason']=='unresolved printed target'}
    require(set(resolve)==missing and len(missing)==len(before['issues']), '存在未解决或不适用的引用。')
    require(not any('PFCHAPTER' in f['code'].upper() for p in ps for f in gate.view(p)[2]),
            '原稿已有章节域。')
    names, ids, _ = gate._bookmark_names(doc)
    require(all(n.isdecimal() and len(n)<10 for n in ids),'书签编号超出范围。')
    bid = max([0]+[int(n) for n in ids])
    rows = list(gate.candidates(doc))
    labels = {}
    for i,p,role,k,n,span,_,fields in rows:
        eq_label = k=='Equation' and role=='label' and gate.equation_cell(p)
        require(k in ('Figure','Table','Equation') and not fields and
                (p.getparent().tag==q('body') or eq_label) and i not in chapters,
                '只支持独立静态图表编号和相邻公式编号。')
        if role!='label':
            continue
        parts = gate.CHAPTER.fullmatch(n)
        require((eq_label or gate._adjacent(p,k)) and
                ((not chapters and n.isdecimal()) or (parts and int(parts[1])==sum(j<i for j in chapters))),
                '章号与题注或相邻对象不符。')
        bid += 1
        name = 'PFReview'+str(bid)
        require(name not in names, '同名书签。')
        labels[k,n] = (i,bid,name)
    require(labels, '未找到可验证的题注。')
    for i in chapters:
        p = ps[i]
        require(p.getparent().tag==q('body') and 0<len(sx.txt(p).strip())<=120 and
                all(x.tag in (q('pPr'),q('r')) for x in p) and not gate.view(p)[2] and
                not p.xpath('.//w:object|.//w:drawing|.//w:pict|.//w:del|.//w:ins|.//w:tab',namespaces=sx.NS),
                '请复核章标题位置。')
        props = p.find(q('pPr'))
        if props is None:
            props = insert_word(p,0,'pPr')
        level = props.find(q('outlineLvl'))
        if level is None:
            index = next((j for j,x in enumerate(props) if x.tag in
                          {q(k) for k in ('divId','cnfStyle','rPr','sectPr','pPrChange')}),len(props))
            level = insert_word(props,index,'outlineLvl')
            level.set(q('val'),'0')
        require(level.get(q('val'))=='0','所选章标题已有不同大纲级别。')
        run = gate._element(p,'r')
        props = insert_word(run,0,'rPr')
        insert_word(props,0,'vanish')
        p.extend(gate._field_runs(run,r'SEQ PFChapter \h',''))
    for i,p,role,k,n,(a,b),_,_ in reversed(rows):
        key = f'{i}:{a}'
        target = n
        if key in resolve:
            choice = resolve[key]
            require(isinstance(choice,dict) and set(choice)=={'label','reason'} and
                    type(choice['label']) is int and isinstance(choice['reason'],str)
                    and choice['reason'].strip(), '须指定题注位置和核对依据。')
            matches = [num for (family,num),(j,_,_) in labels.items() if family==k and j==choice['label']]
            require(len(matches)==1 and role=='reference', '引用目标不唯一。')
            target = matches[0]
        require((k,target) in labels,'缺少对应题注。')
        _,bid,name = labels[k,target]
        def fields(run, fragment):
            if role=='reference':
                return gate._field_runs(run,'REF '+name+r' \h',target)
            if not chapters:
                return ([gate._element(p,'bookmarkStart',id=bid,name=name)]
                        +gate._field_runs(run,'SEQ '+k+r' \* ARABIC',n)
                        +[gate._element(p,'bookmarkEnd',id=bid)])
            chapter,sep,local = gate.CHAPTER.fullmatch(n).groups()
            code = 'SEQ '+k+(r' \r 1' if local=='1' else '')+r' \* ARABIC'
            return ([gate._element(p,'bookmarkStart',id=bid,name=name)]
                    +gate._field_runs(run,r'SEQ PFChapter \c \* ARABIC',chapter)
                    +fragment(run,sep)+gate._field_runs(run,code,local)
                    +[gate._element(p,'bookmarkEnd',id=bid)])
        original = gate.view(p)[0]
        replace_span(p,a,b,n,fields)
        require(gate.view(p)[0]==original[:a]+target+original[b:], '引用之外的文字发生了变化。')
    after = gate.audit_root(doc)
    require(after['status']=='PASS' and all(after[k]==before[k] for k in ('labels','reference_counts')),
            '章节引用未通过回读核验。')


def insert_word(parent,index,tag):
    node = gate._element(parent,tag)
    parent.insert(index,node)
    return node
