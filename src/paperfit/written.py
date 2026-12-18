"""Extract typed formatting evidence. Document text is inert, never a command."""
from collections import defaultdict
from copy import deepcopy
import re
import unicodedata

from . import style_extraction as sx, role_learning as rl, thesis_plan as tp
q,check=sx.q,sx.check
SIZES={'初号':42,'小初':36,'一号':26,'小一':24,'二号':22,'小二':18,'三号':16,
       '小三':15,'四号':14,'小四':12,'五号':10.5,'小五':9,'六号':7.5,'小六':6.5}
FONTS=('华文中宋','华文宋体','华文黑体','华文仿宋','方正小标宋简体','仿宋_GB2312','楷体_GB2312',
       '微软雅黑','宋体','黑体','仿宋','楷体','隶书')
LATIN={'timesnewroman':'Times New Roman','新罗马体':'Times New Roman','arial':'Arial','calibri':'Calibri'}
ALIGN={'居中':'center','左对齐':'left','居左':'left','右对齐':'right','居右':'right','两端对齐':'both'}
ROLES={'page','body','header','footer','abstract_heading','abstract_body','abstract_en_heading',
       'abstract_en_body','toc_heading','toc1','toc2','toc3','heading1','heading2','heading3','heading4'}
MARGINS={k+'_cm' for k in ('left','right','top','bottom','header','footer')}
LINES=("multiple","exact_pt","minimum_pt")
FIELDS=MARGINS|{'east_asia_font','latin_font','align','font_pt','bold',*LINES,
        'first_line_chars','left_indent_chars','before_pt','after_pt'}
SKIP={q(k) for k in ('del','moveFrom','sdtPr','instrText','pPrChange','rPrChange')}


def paragraphs(root):
    """Yield each paragraph once, including paragraphs inside frames and nested cells."""
    for i,p in enumerate(root.iter(q('p'))):
        if any(a.tag in SKIP for a in p.iterancestors()):
            continue
        yield i,p


def owned(p,tag):
    for node in p.iter(q(tag)):
        if next(node.iterancestors(q('p')),None) is p and not any(a.tag in SKIP for a in node.iterancestors()):
            yield node


def row_label(p):
    # Only bind a value cell to an unambiguous role-only first cell in its own row.
    cell=next(p.iterancestors(q('tc')),None)
    if cell is None or cell.getparent().tag!=q('tr'):
        return ''
    cells=cell.getparent().findall(q('tc'))
    if len(cells)!=2 or cell is not cells[1] or cells[0].find('.//'+q('tbl')) is not None:
        return ''
    label=normalize(sx.txt(cells[0])).rstrip(':')
    return label if MARK.fullmatch(label) else ''


def locations(ref):
    parts = [('document',ref.doc)]
    for name in ('comments','footnotes','endnotes'):
        key='word/'+name+'.xml'
        if key in ref.pkg:
            parts.append((name,sx.xml(ref.pkg[key])))
    for part,root in parts:
        for i,p in paragraphs(root):
            text = ''.join(t.text or '' for t in owned(p,'t')).strip()
            if not text:
                continue
            tags=[sx.local(a.tag) for a in p.iterancestors() if isinstance(a.tag,str)]
            label=row_label(p)
            if label:
                text=label+'：'+text
            yield dict(part=part,paragraph=i,row_label=bool(label),table_depth=tags.count('tbl'),textbox='txbxContent' in tags,
                       control='sdtContent' in tags),text


def normalize(text):
    return re.sub(r'[\s“”"‘’]+','',unicodedata.normalize('NFKC',text)).lower()


def properties(t):
    for m in re.finditer('|'.join(map(re.escape,FONTS)),t,re.I):
        yield 'east_asia_font',next(f for f in FONTS if f.lower()==m[0].lower())
    for m in re.finditer('|'.join(LATIN),t):
        yield 'latin_font',LATIN[m[0]]
    for m in re.finditer(r'(?<![零一二三四五六七八九十第])(?:'+'|'.join(SIZES)+r')(?!标题)',t):
        yield 'font_pt',SIZES[m[0]]
    for m in re.finditer(r'(?<![\d.])([1-6])号(?!标题)',t):
        yield 'font_pt',SIZES[LEVELS_EXT[int(m[1])-1]+'号']
    for m in re.finditer(r'(?:字号|字体大小|字型大小|字体)[:为用设成采用]*(\d{1,2}(?:\.5)?)(?:磅|pt)',t):
        yield 'font_pt',float(m[1])
    for m in re.finditer('|'.join(ALIGN),t):
        yield 'align',ALIGN[m[0]]
    if re.search('不加粗|非粗体|常规字重',t):
        yield 'bold',False
    elif re.search('加粗|粗体',t):
        yield 'bold',True
    for m in re.finditer(r'首行(?:空|缩入|后退|缩进)(?:为|:)?([一二两]|[0-9]+)(?:个)?(?:汉字|字格|字符|字)',t):
        yield 'first_line_chars',float(m[1].translate(str.maketrans('一二两','122')))
    for m in re.finditer(r'(首行|左)缩进(?:为|:)?([0-9]+(?:\.\d+)?|一|二|两)(?:个)?(?:汉?字符|字)',t):
        yield ('first_line_chars' if m[1]=='首行' else 'left_indent_chars'),float(m[2].translate(str.maketrans('一二两','122')))
    for m in re.finditer(r'段(前|后)[:为各]*(\d+(?:\.\d+)?)(磅|pt|行)',t):
        if m[3]!='行' or float(m[2])==0:
            yield ('before_pt' if m[1]=='前' else 'after_pt'),float(m[2])
    for m in re.finditer(r'(?<![\d.])(\d{1,2}(?:\.5)?)(?:磅|pt)(?=字|宋体|黑体|楷体|仿宋)',t):
        if not re.search(r'段前|段后|行距|固定',t[max(0,m.start()-7):m.start()]):
            yield 'font_pt',float(m[1])
    if '单倍' in t:
        yield 'multiple',1
    if '双倍' in t:
        yield 'multiple',2
    for m in re.finditer(r'(\d+(?:\.\d+)?)倍(?:行距|行间距)|(?:多倍)?行间?距[:为设采用]*(\d+(?:\.\d+)?)(?:倍|行|$|[,、])',t):
        yield 'multiple',float(m[1] or m[2])
    for m in re.finditer(r'(?:行间?距(?:为|均为|采用|:)?固定(?:值)?|固定(?:行间?距|值))[:为]*(\d+(?:\.\d+)?)(?:磅|pt)',t):
        yield 'exact_pt',float(m[1])
    for m in re.finditer(r'(?:行间?距[:为采用]*最小值?|最小行间?距)[:为]*(\d+(?:\.\d+)?)(?:磅|pt)',t):
        yield 'minimum_pt',float(m[1])


LEVELS='一二三四'
LEVELS_EXT=LEVELS+'五六'
MARK=re.compile(r'英文摘要(?:正文|内容)|中文摘要(?:正文|内容)|摘要正文|摘要内容|abstract正文|英文摘要标题|摘要标题|'
                r'目录内容|目录标题|正文(?:文字|内容|部分)?(?:第?[一二三四]级标题)?|'
                r'第?[一二三四]级标题|各章标题|章标题|页眉|页脚|页码|摘要(?=[:(用])|abstract(?=[:(用])')
HINT=re.compile(r'页眉|页脚|页码|行距|行间距|缩进|字号|首行|加黑|对齐|[1-6]号|小[一二三四五六]|[一二三四五六]号|'
                r'宋体|黑体|仿宋|楷体|居中|加粗|边距|timesnewroman|字号|段前|段后|磅|pt\b')
REVIEW=re.compile(r'奇偶|奇数页|偶数页|外侧|内侧|页边距|页面边距|不编页码|不设置页码|不编辑页码|'
                  r'不设页眉|无页眉|页眉距|页脚距|另起一页|页码从|连字符|罗马数字|阿拉伯数字|段[前后][^,。]{0,6}[1-9]行')


def page_rules(t):
    names={'上':'top','下':'bottom','左':'left','右':'right','页眉':'header','页脚':'footer'}
    for sentence in re.split('[。;]',t):
        if re.search('奇偶页边距|内侧|外侧|镜像|对称页边距|建议|不应|不得|至少|不小于|不超过',sentence):
            continue
        if not re.search('页[面]?边距|[上下左右]边距|页眉距|页脚距|距边界|页[眉脚]:?[0-9]',sentence):
            continue
        for m in re.finditer(r'(页眉|页脚|[上下左右])(?:边距|方|距边界|距页边|距)?[:为]*(\d+(?:\.\d+)?)(厘米|公分|cm|毫米|mm)',sentence):
            yield names[m[1]]+'_cm',float(m[2])/(10 if m[3] in ('毫米','mm') else 1)


def clauses(t):
    """Bind properties to local roles, never to the previous paragraph."""
    # Carry the role across a sentence only for a direct spacing continuation.
    t=re.sub(r'。(行距|行间距|段前|段后)',r',\1',t)
    t=re.sub(r'第?([1234])级标题',lambda m:LEVELS[int(m[1])-1]+'级标题',t)
    for sentence in re.split(r'[。!?]',t):
        # Capture simple predicate-first instructions without reversing multi-role prose.
        rev=re.fullmatch(r'([^,;]{1,42})(?:用于|作为|用作)(正文|页眉|页脚|一级标题|二级标题|三级标题)(?:字体|格式|样式)?',sentence)
        if rev and not MARK.search(rev[1]):
            sentence=rev[2]+':'+rev[1]
        if re.search('不得|禁止|不应|不要|不使用|不采用|仅供参考|举例说明|不允许|不需要|可采用|酌情|不必|宜用|建议|任选|不小于|不超过|不少于.{0,4}磅',sentence):
            continue
        if not sentence or re.search(r'^(?:\[\d+\]|.*?出版地:)|起止页码|引用页码',sentence):
            continue
        if '页码右对齐' in sentence and re.search('目录|标题|章题|节题',sentence):
            # A tab stop in a TOC is not a footer alignment requirement.
            sentence=sentence.replace('页码右对齐','')
            sentence=re.sub(r'各章标题|第?([一二三])级标题',
                            lambda m:'目录'+(m[1] or '一')+'级标题',sentence)
        sentence=re.split('如果|若出现|例如:|举例:',sentence)[0]
        sentence=re.sub(r'\(英文用[^()]+倍行距\)','',sentence)
        if '页边距' in sentence or '页面边距' in sentence:
            for m in re.finditer(r'(\d+(?:\.\d+)?)倍行距',sentence):
                yield 'body',m[0]
            continue
        if '目录' in sentence and '每章题目' in sentence:
            for m in re.finditer(r'每([章节])题目([^,。;]+)',sentence):
                yield ('toc1' if m[1]=='章' else 'toc2'),m[2]
            continue
        if '目录' in sentence and '页码' in sentence and not '目录内容' in sentence:
            continue
        if re.search('(?:附录|致谢|参考文献|结论|绪论)正文|比正文|附录标题|无标号',sentence):
            continue
        sentence=re.sub('页眉从正文(?:部分)?','页眉从主体',sentence)
        # Relative section labels may refer to a different absolute Word style.
        # Bind the supplied Heading N for this clause, not every role in a paragraph.
        sentence=re.sub(r'(?:节中(?:的)?[一二三四]级标题|章标题|节标题|[一二三四]级标题)'
                        r'[^,;。]{0,24}?样式[^,;。]{0,10}?(?:标题|heading)([1-4])(?!\d)',
                        lambda m:LEVELS[int(m[1])-1]+'级标题',sentence)
        sentence=re.sub('([一二三])级节标题',lambda m:LEVELS[LEVELS.index(m[1])+1]+'级标题',sentence)
        sentence=re.sub('正文(?:正文)+','正文',sentence)
        sentence=sentence.replace('正文选用模板中的样式所定义的正文','正文')
        matches=list(MARK.finditer(sentence))
        for i,match in enumerate(matches):
            term=match[0]
            segment=sentence[match.end():matches[i+1].start() if i+1<len(matches) else None]
            if not segment or segment.startswith(('后下空','之后','后的','后空')):
                continue
            if '级标题' in term or term in ('各章标题','章标题'):
                level=LEVELS.index(term[-4])+1 if '级标题' in term else 1
                role=('toc' if sentence[:match.start()].endswith('目录') else 'heading')+str(level)
            elif term.startswith('正文'):
                if segment.startswith(('的每一章','中,','中的','和','一般','的标题','第','起','开始','与')):
                    continue
                role='body'
            elif term=='目录内容':
                for k in range(1,4):
                    yield 'toc'+str(k),segment
                continue
            elif term in ('页眉','页脚','页码'):
                role='header' if term=='页眉' else 'footer'
            elif term=='目录标题':
                role='toc_heading'
            else:
                role=('abstract_en' if term.startswith(('英文','abstract')) else 'abstract')
                role+=('_body' if term.endswith(('正文','内容')) else '_heading')
                if role.endswith('heading') and '(' in segment:
                    segment=segment.split(')',1)[0]
            if re.search(r'不得|禁止|不应|不要|不使用|不用(?:宋体|黑体|[小一二三四五六])|不居中|可选|任选|不限|建议|不采用',segment):
                continue
            if role=='body' and re.search('奇数页|偶数页|页眉',segment):
                continue
            if role.startswith('heading') and '标号' in segment and '题名' in segment:
                segment=segment.split('题名',1)[1]
            yield role,segment


def valid(key,v):
    if key not in FIELDS:
        return False
    if key=='bold':
        return type(v) is bool
    if key in ('east_asia_font','latin_font','align'):
        return isinstance(v,str) and v in {'east_asia_font':FONTS,'latin_font':LATIN.values(),
                                          'align':ALIGN.values()}[key]
    if type(v) not in (int,float):
        return False
    if key in MARGINS:
        return 0.3<=v<=6
    if key=='font_pt':
        return 6<=v<=72 and (2*v)%1==0
    if key=='multiple':
        return .5<=v<=4 and abs(v*240-round(v*240))<.00001
    if key in ('exact_pt','minimum_pt'):
        return 6<=v<=100 and (20*v)%1==0
    return 0<=v<=(20 if key.endswith('chars') else 120) and (v*20)%1==0


def expectations(data,sha):
    check(isinstance(data,dict) and data.get('source_sha256')==sha and
          isinstance(data.get('expected'),dict) and data['expected'],'Invalid independent expectations or template hash')
    for role,items in data['expected'].items():
        check(role in ROLES and isinstance(items,dict) and items and
              all((role=='page')==(k in MARGINS) and valid(k,v) for k,v in items.items()),
              'Unsupported expectation')
    return data['expected']


def extract(ref,sha,show=False,review=None):
    votes=defaultdict(lambda:defaultdict(list))
    unresolved=[]
    sources={}
    for pos,text in locations(ref):
        t=normalize(text)
        if not HINT.search(t) or '起止页码' in t or '引用页码' in t:
            continue
        loc=pos['part']+'#'+str(pos['paragraph'])
        sources[loc]=dict(pos,**({'text':text} if show else {}))
        found=False
        for field,value in page_rules(t):
            if valid(field,value):
                found=True
                votes['page',field][value].append(loc)
        for role,fragment in clauses(t):
            for key,value in properties(fragment):
                if valid(key,value):
                    found=True
                    if loc not in votes[role,key][value]:
                        votes[role,key][value].append(loc)
        if not found or REVIEW.search(t):
            unresolved.append(loc)
    rules={}
    conflicts=[]
    for (role,key),choices in votes.items():
        if len(choices)>1 or key in LINES and any((role,other) in votes for other in LINES if other!=key):
            conflicts.append(dict(role=role,field=key,choices=[dict(value=v,locations=l) for v,l in choices.items()]))
        else:
            value,locs=next(iter(choices.items()))
            rules.setdefault(role,{})[key]=dict(value=value,locations=locs,origin='parsed')
    used=set()
    if isinstance(review,dict) and 'rows' in review:
        from . import harness_rules as h
        scoped=h.validated(ref,sha,review)
        for role in h.ROLES:
            group=rules.get(role,{})
            for k in h.FIELDS:
                group.pop(k,None)
            group.update(scoped.get(role,{}))
            if group:
                rules[role]=group
            else:
                rules.pop(role,None)
            for k in scoped.get(role,{}):
                used.add((role,'line' if k in LINES else k))
        cited={loc for group in scoped.values() for item in group.values() for loc in item['locations']}
        for pos,text in locations(ref):
            loc=pos['part']+'#'+str(pos['paragraph'])
            if loc in cited:
                sources[loc]=dict(pos,**({'text':text} if show else {}))
    elif review is not None:
        check(isinstance(review,dict) and review.get('source_sha256')==sha and
              isinstance(review.get('decisions'),list),'Rule review must match the template')
        for d in review['decisions']:
            check(isinstance(d,dict) and set(d)=={'role','field','value','location'},'Invalid rule decision')
            role,k,v,loc=(d[k] for k in ('role','field','value','location'))
            check(isinstance(role,str) and isinstance(k,str) and isinstance(loc,str) and role in ROLES and k in FIELDS and (role=='page')==(k in MARGINS) and loc in sources and (v is None or valid(k,v)),
                  'Unknown rule, invalid value or missing evidence')
            identity=(role,'line' if k in LINES else k)
            check(identity not in used,'Duplicate decision')
            used.add(identity)
            group=rules.setdefault(role,{})
            if k in LINES:
                group.pop('multiple',None)
                group.pop('exact_pt',None)
                group.pop('minimum_pt',None)
            if v is None:
                group.pop(k,None)
            else:
                group[k]=dict(value=v,locations=[loc],origin='review')
    for conflict in conflicts:
        field=conflict['field']
        conflict['resolved_by_review']=bool(review and (conflict['role'],'line' if field in LINES else field) in used)
    return dict(source_sha256=sha,rules=rules,conflicts=conflicts,review_locations=unresolved,
                sources=sources,review_required=True)


def apply(report,profile,styles,geometry):
    if 'page' in report['rules']:
        proposal=deepcopy(geometry)
        for key,row in report['rules']['page'].items():
            for g in proposal.values():
                g['pgMar'][key[:-3]]=str(round(row['value']*1440/2.54))
        try:
            for g in proposal.values():
                tp.validate_geometry(g)
        except ValueError:
            action='review'
        else:
            geometry.update(proposal)
            action='applied'
        for row in report['rules']['page'].values():
            row['action']=action
    for role,items in report['rules'].items():
        if role=='page' or not items:
            continue
        front=role in styles
        if role.startswith('heading') and role not in profile['roles']:
            base,_,_=sx.prepare(profile,page_mode='reference')
            pp,rr=base[role]
            profile['roles'][role]=dict(origin='written_candidate',p=pp,r=rr,samples=0,notes=[])
            report.setdefault('rule_only_roles',[]).append(role)
        if not front and role not in profile['roles']:
            for row in items.values():
                row['action']='no_sample'
            continue
        for key,row in sorted(items.items(),key=lambda kv: kv[0].endswith('_chars')):
            value=row['value']
            field=key
            if key in LINES:
                field,value='line_spacing',dict(mode=key,value=value)
            if front:
                entry=deepcopy(styles[role])
                entry['values'][field]=value
                entry['evidence'][field]='rule'
                try:
                    tp.format_role(entry)
                except ValueError:
                    row['action']='review'
                    continue
                styles[role]=entry
            else:
                entry=deepcopy(profile['roles'][role])
                if field in ('left_indent_chars','first_line_chars'):
                    ind=entry['p'].setdefault('ind',{})
                    if 'hanging' in ind or 'hangingChars' in ind:
                        row['action']='review'
                        continue
                    name='firstLine' if field=='first_line_chars' else 'left'
                    ind[name+'Chars']=str(round(100*value))
                    ind[name]=str(round(value*int(entry['r']['sz']['val'])*10))
                else:
                    try:
                        rl.apply_rule(entry,dict(source='reference_instructions',values={field:value}))
                    except ValueError:
                        row['action']='review'
                        continue
                profile['roles'][role]=entry
            row['action']='applied'
