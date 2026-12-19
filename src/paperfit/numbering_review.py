"""Optional per-family decisions from the agent reviewing the actual template."""
import re
import unicodedata
from . import chapter_captions as captions
from .thesis_structure import check

TASK = ('可选返回 numbering，按 figure、table、equation 分别裁决。每项形如 '
        '{"mode":"-","evidence":"d7"}，mode 可取 "." 或 "-" 表示按章编号，图表还可选 '
        '"global" 表示全文连续。引用对应说明或样例，区分图号、表号、公式号与章节号。'
        '有冲突且无法区分适用范围时填 {"mode":"defer"} 并复查，没必要裁决的项省略。')
FAMILIES = {'figure':'Figure','table':'Table','equation':'Equation'}


def validate(choices, evidence):
    check(isinstance(choices,dict) and set(choices)<=FAMILIES.keys(),'Unknown numbering family')
    for key,item in choices.items():
        check(isinstance(item,dict) and set(item)<={'mode','evidence'},'Invalid numbering review')
        mode=item.get('mode')
        if mode=='defer' and 'evidence' not in item:
            continue
        location=item.get('evidence')
        check(isinstance(location,str) and location in evidence,'Missing numbering evidence')
        text=unicodedata.normalize('NFKC',evidence[location]['text'])
        family=FAMILIES[key]
        if family=='Equation':
            modes=set()
            for line in re.split('[。;]',text):
                if re.search(r'公式|算式|方程式|\bequations?\b',line,re.I):
                    modes.update(re.findall(r'(?<![.\d])\d+([.-])\d+(?![.\d])',line))
                    if re.search('按章|逐章|章号|分章',line):
                        if re.search('横线|横杠|连字符',line): modes.add('-')
                        if re.search('英文句点|圆点|小数点',line): modes.add('.')
        else:
            modes={v for k,v in captions._written(text) if k==family}
            for m in captions.EXAMPLE.finditer(text):
                if captions.gate.kind(m[1])==family:
                    modes.add(m[3] or 'global')
        check(isinstance(mode,str) and mode in modes, 'Unsupported or unrelated numbering evidence')
