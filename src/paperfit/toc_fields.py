"""Portable page references around a shared, editable TOC result.

A native Word TOC must be able to rebuild its entire result, including labels.
Some readers import that result as a frozen index: they ignore even dirty
PAGEREF fields *inside* it. Use OOXML markup compatibility for just the outer
field delimiters. Both interpretations share the same paragraphs, bookmarks,
links, formatting and cached page values. Never duplicate any manuscript text.
"""
from collections import Counter
import re
from lxml import etree as ET

from . import style_extraction as sx

q = sx.q
MC = '{http://schemas.openxmlformats.org/markup-compatibility/2006}'
W15 = 'http://schemas.microsoft.com/office/word/2012/wordml'
# CT_Settings children following updateFields. Later extension elements also
# follow the standard sequence.
_LATER = {q(k) for k in (
    'hdrShapeDefaults footnotePr endnotePr compat docVars rsids attachedSchema '
    'themeFontLang clrSchemeMapping doNotIncludeSubdocsInStats doNotAutoCompressPictures '
    'forceUpgrade captions readModeInkLockDown smartTagType shapeDefaults '
    'doNotEmbedSmartTags decimalSymbol listSeparator').split()}


def request_refresh(settings):
    """Set a single document-level request, without touching application settings."""
    for old in settings.findall(q('updateFields')):
        settings.remove(old)
    index = next((i for i, child in enumerate(settings)
                  if child.tag in _LATER or (isinstance(child.tag, str)
                  and not child.tag.startswith('{'+sx.W+'}'))), len(settings))
    settings.insert(index, sx.elt('updateFields', dict(val='true')))


def refresh_package(parts, reserved_ids=()):
    """For a gated package copy only. Preserve unrelated parts byte for byte."""
    from docx.opc.constants import NAMESPACE as NS, RELATIONSHIP_TYPE as RT, CONTENT_TYPE as CT
    name = 'word/settings.xml'
    if name in parts:
        root = sx.xml(parts[name])
        sx.check(root.tag == q('settings'), 'Invalid document settings')
    else:
        # Settings are optional in OOXML. Add the corresponding OPC declarations.
        rel = 'word/_rels/document.xml.rels'
        typ = '[Content_Types].xml'
        rels, types = sx.xml(parts[rel]), sx.xml(parts[typ])
        sx.check(not any(r.get('Type') == RT.SETTINGS for r in rels) and
                 not any(t.get('PartName') == '/'+name for t in types),
                 'Unexpected settings relationship')
        ids = {r.get('Id') for r in rels}.union(reserved_ids)
        rid = next('rId'+str(i) for i in range(1,len(ids)+2) if 'rId'+str(i) not in ids)
        ET.SubElement(rels, '{'+NS.OPC_RELATIONSHIPS+'}Relationship',
                      Id=rid, Type=RT.SETTINGS, Target='settings.xml')
        ET.SubElement(types, '{'+NS.OPC_CONTENT_TYPES+'}Override',
                      PartName='/'+name, ContentType=CT.WML_SETTINGS)
        parts[rel], parts[typ] = sx.serial(rels), sx.serial(types)
        root = ET.Element(q('settings'), nsmap={'w':sx.W})
    request_refresh(root)
    parts[name] = sx.serial(root)


def _boundary(nodes):
    """Word 2013+ branch. Other readers get independent native page fields."""
    parent = nodes[0].getparent()
    wrap = ET.Element(MC+'AlternateContent', nsmap={'mc':MC[1:-1], 'w15':W15})
    choice = ET.SubElement(wrap, MC+'Choice', Requires='w15')
    ET.SubElement(wrap, MC+'Fallback')
    parent.insert(parent.index(nodes[0]), wrap)
    # lxml may reuse an equivalent namespace already declared on an ancestor.
    prefix=next((k for k,v in choice.nsmap.items() if k and v==W15),None)
    sx.check(prefix, 'No prefix for Word compatibility markup')
    choice.set('Requires',prefix)
    choice.extend(nodes)


def _runs(p):
    runs = []
    for child in p:
        if child.tag == q('pPr'):
            continue
        if child.tag == MC+'AlternateContent':
            sx.check(len(child)==2 and child[0].tag==MC+'Choice' and
                     child[0].get('Requires') and child[0].nsmap.get(child[0].get('Requires'))==W15
                     and child[1].tag==MC+'Fallback' and not len(child[1]),
                     'Unsupported alternate TOC markup')
            runs.extend(child[0])
        else:
            runs.append(child)
    sx.check(all(r.tag == q('r') for r in runs), 'Unsupported TOC content')
    return runs


def _marker(run, kind):
    node = run.find(q('fldChar'))
    sx.check(len(run)==1 and node is not None and node.get(q('fldCharType'))==kind
             and node.get(q('fldLock'),'0') in ('0','off','false'), 'Invalid or locked TOC field')
    if kind=='begin':
        node.set(q('dirty'),'true')


def _code(run):
    code = run.find(q('instrText'))
    sx.check(len(run)==1 and code is not None, 'Unexpected TOC instruction')
    return (code.text or '').strip()


def bind(doc, rows, targets):
    """Validate the exact generated shape before wrapping or recaching it."""
    sx.check(rows and len(rows)==len(targets), 'Missing TOC targets')
    starts = list(doc._element.iter(q('bookmarkStart')))
    names = Counter(m.get(q('name'),'').casefold() for m in starts)
    ids = Counter(m.get(q('id')) for m in starts)
    ends = Counter(m.get(q('id')) for m in doc._element.iter(q('bookmarkEnd')))
    first, last = rows[0]._p, rows[-1]._p
    opened, closed = _runs(first)[:3], _runs(last)[-1:]
    sx.check(len(opened)==3 and closed, 'Incomplete TOC')
    _marker(opened[0],'begin')
    sx.check(re.fullmatch(r'TOC \\o "1-[1-4]" \\h \\z \\u', _code(opened[1])), 'Unexpected TOC instruction')
    _marker(opened[2],'separate')
    _marker(closed[0],'end')
    wrapped = opened[0].getparent() is not first
    for group, parent in ((opened,first),(closed,last)):
        actual = group[0].getparent()
        sx.check((not wrapped and all(r.getparent() is parent for r in group)) or
                 (wrapped and list(actual)==group and actual.getparent().getparent() is parent),
                 'Mixed TOC delimiters')
    results=[]
    for i,(row,target) in enumerate(zip(rows,targets)):
        p = row._p
        runs = _runs(p)
        if i==0:
            runs = runs[3:]
        if i==len(rows)-1:
            runs = runs[:-1]
        sx.check(len(runs)>=7 and all(r.getparent() is p for r in runs) and
                 len(runs[-6])==1 and runs[-6][0].tag==q('tab') and
                 all(len(r)==1 and r[0].tag==q('t') for r in runs[:-6]), 'Unexpected TOC label')
        _marker(runs[-5],'begin')
        link = re.fullmatch(r'PAGEREF (PFToc[0-9]+) \\h', _code(runs[-4]))
        sx.check(link and names[link[1].casefold()]==1, 'Missing or ambiguous TOC bookmark')
        _marker(runs[-3],'separate')
        _marker(runs[-1],'end')
        sx.check(len(runs[-2])==1 and runs[-2][0].tag==q('t') and
                 re.fullmatch(r'[0-9]*',runs[-2][0].text or ''), 'Unexpected TOC result')
        mark=next((n for n in target._p.findall(q('bookmarkStart')) if n.get(q('name'))==link[1]),None)
        sx.check(mark is not None, 'Incorrect TOC target')
        mid=mark.get(q('id'))
        sx.check(mid and ids[mid]==ends[mid]==1 and any(
            n.tag==q('bookmarkEnd') and n.get(q('id'))==mid for n in mark.itersiblings()),
            'Invalid TOC bookmark range')
        results.append(runs[-2][0])
    if not wrapped:
        _boundary(opened)
        _boundary(closed)
    return results
