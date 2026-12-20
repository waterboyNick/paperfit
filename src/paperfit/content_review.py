"""Evidence for an agent's content review. Never rewrite or invent manuscript text."""
import re
from . import declaration_review, style_extraction as sx, written

HAN = re.compile(r'[\u3400-\u9fff]')
WORDS = re.compile(r"[A-Za-z]+(?:[-'’][A-Za-z]+)*")
# Require a topic and compatible unit. Keep qualifiers for the agent instead
# of silently applying the strictest rule for every degree or time window.
LIMIT = re.compile(
    r'(?P<topic>中文摘要|英文摘要|外文(?:参考)?文献|参考文献|引用文献|正文|关键词|摘要)'
    r'(?:和关键词|(?:大概|约)?\d{1,2}[-~]{1,2}\d{1,2}行|\([^。()\d]{1,20}\))?'
    r'(?P<mod>(?:的|数量|部分|总数|字数|长度|一般|要求|原则上|应该|应|需|为|建议|在|控制|[:(]){0,9})'
    r'(?P<bound>不少于|不得少于|不低于|至少|约为|约|不超过|不得超过|至多|≥|≤)?'
    r'(?P<num>\d{1,5})(?:[~～—–至-]{1,2}(?P<end>\d{1,5}))?'
    r'(?P<unit>个?汉字|个?字|个?实词|个?单词|个?词|篇|条|个|组)(?P<suffix>左右|以上|以下)?')
FOREIGN = re.compile(r'(?:至少|不得少于|不少于|不低于)(\d{1,4})篇外文(?:参考)?文献')
SCOPE = re.compile(r'本科|专科|硕士|博士|学术型|专业型|近\d+年|\d{4}年(?:之前|之后|前|后)')
UNITS = {'中文摘要':('汉字','字'),'英文摘要':('实词','单词','词'),'参考文献':('篇','条'),
         '外文文献':('篇','条'),'正文':('字','汉字'),'关键词':('个','组')}
ACTUAL = {'中文摘要':'个汉字','英文摘要':'个英文单词','参考文献':'条','外文文献':'条',
          '正文':'个汉字','关键词':'个'}


def _measure(spec):
    thesis=spec['thesis']
    refs=[r['text'] for r in spec.get('references',[])]
    return {
        '中文摘要':len(HAN.findall(''.join(thesis['abstract']['paragraphs']))),
        '英文摘要':len(WORDS.findall(' '.join(thesis['abstract_en']['paragraphs']))),
        '参考文献':len(refs),
        '外文文献':sum(not HAN.search(t) and len(WORDS.findall(t))>=3 for t in refs),
        '关键词':len(thesis['abstract'].get('keywords',[])),
        '正文':sum(len(HAN.findall(part)) for block in spec.get('blocks',[]) if block['type']=='paragraph'
                  for part in block['content'] if isinstance(part,str)),
    }


def _constraints(lines):
    for loc,text in lines:
        normalized=written.normalize(text)
        for m in LIMIT.finditer(normalized):
            topic=m['topic']
            unit=m['unit'].removeprefix('个') or '个'
            if topic=='摘要':
                topic='英文摘要' if unit in UNITS['英文摘要'] else '中文摘要'
            topic={'引用文献':'参考文献','外文参考文献':'外文文献'}.get(topic,topic)
            bound,suffix=m['bound'],m['suffix']
            n=int(m['num'])
            end=int(m['end']) if m['end'] else None
            if unit not in UNITS[topic] or not n or not (bound or end or suffix):
                continue
            upper=bound in ('不超过','不得超过','至多','≤') or suffix=='以下'
            low,high=(None,n) if upper else (n,end)
            if end is not None and (upper or end<n):
                continue
            before=re.split(r'[。;!?]',normalized[:m.start()])[-1]
            scopes=SCOPE.findall(before)
            # A recent-publications requirement cannot be compared to the total.
            qualifier=scopes[-1] if scopes else ''
            approx=bound in ('约','约为') or suffix=='左右'
            mild='建议' in m['mod'] or before.endswith(('建议','推荐')) or '一般' in m['mod']
            strength='approximate' if approx else 'suggested' if mild else 'required'
            yield topic,low,high,unit,strength,qualifier,loc
        for m in FOREIGN.finditer(normalized):
            before=re.split(r'[。;!?]',normalized[:m.start()])[-1]
            scopes=SCOPE.findall(before)
            mild='建议' in before or '推荐' in before
            if int(m[1]):
                yield '外文文献',int(m[1]),None,'篇','suggested' if mild else 'required',scopes[-1] if scopes else '',loc


def _unresolved(lines):
    """Point the agent to unmatched quantity language without guessing a limit.

    Locations use the same paragraph indices as written.locations. Do not
    include original prose, names or signatures in a report.
    """
    seen=set()
    for loc,text in lines:
        for clause in re.split(r'[。;!?]',written.normalize(text)):
            if not re.search(r'摘要|关键词|正文|总字数|参考文献|引用文献|外文文献',clause):
                continue
            if clause in seen or not re.search(r'(?:\d|[百千万])个?(?:汉?字|实?词|单词|篇|条)',clause):
                continue
            # A candidate is only a pointer for reading in context, never
            # counted as an applied rule or a violation.
            if not any(_constraints([(loc,clause)])):
                seen.add(clause)
                yield loc
                break


def evaluate(template_path, spec):
    measured=_measure(spec)
    lines=list(written.locations(sx.Reference(template_path)))
    declarations=declaration_review.review(lines,spec['thesis'].get('declarations',[]))
    found={}
    for topic,low,high,unit,strength,scope,loc in _constraints(lines):
        key=(topic,low,high,unit,strength,scope)
        if key in found:
            continue
        count=measured[topic]
        approximate=strength=='approximate'
        if approximate and not high:
            requested='约'+str(low)
            within=count==low
        else:
            requested=f'{low}–{high}' if low and high else ('至少'+str(low) if low else '至多'+str(high))
            if approximate:
                requested='约'+requested
            within=(low is None or count>=low) and (high is None or count<=high)
        shown='个'+unit if unit in ('汉字','实词','单词') else unit
        if scope:
            message=f'模板有涉及{scope}的{topic}要求（{requested}{shown}），请核对适用范围。'
        elif within and unit!='实词':
            message=''
        else:
            prefix='初步识别到' if topic=='外文文献' else '约' if topic.endswith('摘要') or topic=='正文' else '有'
            label={'required':'模板要求','suggested':'模板建议','approximate':'模板标注'}[strength]
            message=f'{topic}{prefix}{count}{ACTUAL[topic]}，{label}{requested}{shown}。'
            if unit=='实词':
                message+='单词总数不等于实词数，请核对。'
        found[key]=dict(topic=topic,location=loc,strength=strength,qualifier=scope,unit=unit,
                        requested=requested,measured=count if not scope else None,
                        status='REVIEW_REQUIRED' if message else 'WITHIN_ESTIMATE',message=message)
    reminders=[]
    for topic in measured:
        checks=[r for r in found.values() if r['topic']==topic]
        low=max((k[1] or 0 for k in found if k[0]==topic),default=0)
        high=min((k[2] for k in found if k[0]==topic and k[2]),default=None)
        if (high is not None and high<low) or any(r['qualifier'] for r in checks):
            reminders.append(dict(topic=topic,location=checks[0]['location'],
                                  message=f'模板中{topic}的适用条件或数值有差异，请按实际情况核对。'))
        else:
            # Repeated wording, recommendations and nested bounds may describe
            # the same shortfall. Preserve all evidence but summarize once.
            flagged=[r for r in checks if r['message']]
            if flagged:
                reminders.append(max(flagged,key=lambda r:(r['strength']=='required',len(r['requested']))))
    if declarations['message']:
        reminders.append(dict(topic='声明与授权',message=declarations['message']))
    return dict(estimated=measured,checks=list(found.values()),declarations=declarations,reminders=reminders,
                agent_review_locations=list(_unresolved(lines)),
                scope='正文仅估算普通段落的汉字数。英文按单词计，外文文献按文字特征估算，未评估内容质量或签署状态。')
