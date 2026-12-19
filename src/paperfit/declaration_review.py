"""Compare declaration evidence without exporting text, signing or filling it in."""
from collections import defaultdict
import re
import unicodedata

from . import draft

# Look only for standalone headings. A reference to a document in a footnote,
# an inline instruction, or a TOC row is not evidence that a form is supplied.
_FORM = re.compile(
    r'[一-鿿()]{0,45}(?:郑重声明|研究成果声明|独创性\(或创新性\)声明|使用授权(?:的说明)?|承诺书)')
_END = re.compile(r'^(?:【|\[)?(?:(?:中文|英文)?摘要|abstract|关键词|目录|致谢|参考文献|附录|第[一二1]章)', re.I)
_SIGN = re.compile('签名|签字|签署|手签|签章|盖章')
_SAMPLE = re.compile(r'样例|占位|虚构|模拟(?:稿|文本|样本|声明)|排版测试|测试用|仅供(?:测试|示例)|'
                     r'不具(?:有)?签署效力|未(?:发生|作出).{0,6}授权')
_LABELS = {'auth':'授权书', 'claim':'声明'}


def _compact(text):
    return ''.join(unicodedata.normalize('NFKC',text).split())


def _kind(title):
    return 'auth' if '授权' in title else 'claim'


def _forms(lines):
    forms = defaultdict(list)
    active = None
    for loc, raw in lines:
        if loc['part'] != 'document' or loc['textbox']:
            continue
        line = _compact(raw)
        title = re.sub(r'\([^()]{0,40}\)$','',line.rstrip(':'))
        if draft.declaration_title(title) or _FORM.fullmatch(title):
            active = dict(location=loc, paragraphs=[])
            forms[_kind(title)].append(active)
        elif _END.match(line) or re.match(r'^(?:1[.、]|[一二]、绪论)',line):
            active = None
        elif active is not None:
            active['paragraphs'].append(line)
    return forms


def review(lines, items):
    """Return compact provenance and a single user-facing reminder for all forms."""
    forms = _forms(lines)
    manuscript = defaultdict(list)
    for item in items:
        manuscript[_kind(item['title'])].append(_compact(''.join(item['paragraphs'])))
    results, messages = [], []
    for kind, label in _LABELS.items():
        sources = forms[kind]
        texts = manuscript[kind]
        if not sources and not texts:
            continue
        evidence = [''.join(s['paragraphs']) for s in sources if s['paragraphs']]
        sample = any(_SAMPLE.search(t) for t in texts)
        signature = any(_SIGN.search(t) for t in [*evidence,*texts])
        if not texts:
            status, reason = 'MISSING',f'模板有{label}，初稿未找到对应内容'
        elif not sources:
            status, reason = 'UNCONFIRMED',f'初稿有{label}，模板未识别到对应页'
        elif len(sources)!=1 or len(texts)!=1 or not evidence:
            status, reason = 'AMBIGUOUS',f'模板与初稿的{label}无法逐项对应'
        elif evidence != texts:
            status, reason = 'DIFFERENT',f'{label}文字与模板不同'
        else:
            status, reason = 'SAME_TEXT',''
        if reason:
            messages.append(reason)
        results.append(dict(kind=kind,comparison=status,template_locations=[s['location'] for s in sources],
                            draft_count=len(texts),sample_language=sample,signature_language=signature))
    samples = [_LABELS[r['kind']] for r in results if r['sample_language']]
    if samples:
        messages.append('初稿的'+'、'.join(samples)+'含测试或占位文字')
    if any(r['signature_language'] for r in results):
        messages.append('签署事项须由本人核实')
    message = ''
    if messages:
        message = '。'.join(messages)+'。已保留初稿，未代签或代授权。正式提交前请确认所用版本。'
    return dict(forms=results,message=message,
                status='REVIEW_REQUIRED' if message else ('TEXT_MATCH' if results else 'NO_EVIDENCE'))
