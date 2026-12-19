"""Advisory counts only. Never infer, add or edit manuscript content."""
import re
from . import style_extraction as sx, written

HAN = re.compile(r'[\u3400-\u9fff]')
WORDS = re.compile(r"[A-Za-z]+(?:[-'’][A-Za-z]+)*")
# Demand an explicit topic and unit in the same clause. Do not treat examples
# of publication dates or reference numbers as minimum counts.
LIMIT = re.compile(
    r'(?P<topic>中文摘要|英文摘要|外文文献|参考文献|引用文献)'
    r'(?:的|数量|总数|字数|长度|一般|要求|原则上|应|为|建议|在){0,7}'
    r'(?P<bound>不少于|不低于|至少|约为|约|不超过|至多|≥|≤)?'
    r'(?P<num>\d{1,5})(?:[~～—–至-](?P<end>\d{1,5}))?'
    r'个?(?P<unit>汉字|字|实词|单词|词|篇|条)(?P<suffix>左右|以上|以下)?')
FOREIGN = re.compile(r'(?:至少|不少于|不低于)(\d{1,4})篇外文文献')


def evaluate(template_path, spec):
    thesis=spec['thesis']
    refs=[r['text'] for r in spec.get('references',[])]
    measured={
        '中文摘要':len(HAN.findall(''.join(thesis['abstract']['paragraphs']))),
        '英文摘要':len(WORDS.findall(' '.join(thesis['abstract_en']['paragraphs']))),
        '参考文献':len(refs),
        '外文文献':sum(not HAN.search(t) and len(WORDS.findall(t))>=3 for t in refs),
    }
    found={}
    def record(topic,bound,n,end,unit,suffix,location):
        if topic=='引用文献':
            topic='参考文献'
        if not (bound or end or suffix) or not n:
            return
        if unit not in {'中文摘要':('汉字','字'),'英文摘要':('实词','单词','词'),
                        '参考文献':('篇','条'),'外文文献':('篇','条')}[topic]:
            return
        upper=bound in ('不超过','至多','≤') or suffix=='以下'
        low,high=(None,n) if upper else (n,end)
        if high and low and high<low:
            return
        if (bound in ('约','约为') or suffix=='左右') and not end:
            # Approximate lengths are reminders, not strict cutoffs.
            if measured[topic]==n:
                return
            requested='约'+str(n)
        else:
            if (low is None or measured[topic]>=low) and (high is None or measured[topic]<=high):
                return
            requested=f'{low}–{high}' if low and high else ('至少'+str(low) if low else '至多'+str(high))
        actual={'中文摘要':'个汉字','英文摘要':'个英文单词','参考文献':'条','外文文献':'条'}[topic]
        prefix='初步识别到' if topic=='外文文献' else '约' if topic.endswith('摘要') else '有'
        message=f'{topic}{prefix}{measured[topic]}{actual}，模板建议{requested}{unit}。'
        found.setdefault((topic,low,high),dict(topic=topic,message=message,location=location))
    for loc,text in written.locations(sx.Reference(template_path)):
        normalized=written.normalize(text)
        for m in LIMIT.finditer(normalized):
            record(m['topic'],m['bound'],int(m['num']),int(m['end']) if m['end'] else None,
                   m['unit'],m['suffix'],loc)
        for m in FOREIGN.finditer(normalized):
            record('外文文献','至少',int(m[1]),None,'篇',None,loc)
    return dict(estimated=measured,reminders=list(found.values()),
                scope='摘要长度与外文条数为粗略估算，未评估文献真实性或内容质量。')
