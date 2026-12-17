"""Refresh only a generated TOC cache using real read-only LibreOffice pagination.

Optional benchmark QA, not a production dependency. Retain dirty native TOC,
original input, OLE payloads and every other package part. Final Word may reflow.
"""
import argparse
import json
from pathlib import Path
import re
import subprocess
from zipfile import ZipFile, ZIP_DEFLATED
from lxml import etree
from paperfit import style_extraction as sx, crossref_gate, released_math
from paperfit.runtime import staging


def update(source,out,uno_python='/usr/bin/python3'):
    source,out=Path(source).resolve(),Path(out).resolve()
    if out.exists() or source==out:raise ValueError('Use a new output')
    before=sx.package(source);doc=sx.xml(before['word/document.xml']);ref=sx.Reference(source)
    ps=[p for p in doc.xpath('/w:document/w:body/w:p',namespaces=sx.NS) if ref.name(ref.sid(p)) in ('TOC 1','TOC 2','TOC 3')]
    if not ps or len(ps[0].xpath('.//w:instrText[contains(.,"TOC")]',namespaces=sx.NS))!=1 or len(ps[-1].xpath('.//w:fldChar[@w:fldCharType="end"]',namespaces=sx.NS))!=1:raise ValueError('Expected generated native TOC')
    result=subprocess.run([uno_python,str(Path(__file__).with_name('read_toc_uno.py')),str(source)],capture_output=True,text=True,encoding='utf-8',timeout=90,check=True)
    rows=[line.rsplit('\t',1) for line in json.loads(result.stdout).splitlines()]
    if len(rows)!=len(ps) or any(len(row)!=2 or sx.txt(p)!=row[0] or not re.fullmatch(r'[1-9][0-9]*',row[1]) for p,row in zip(ps,rows)):
        raise ValueError('Refreshed headings/page numbers differ from the generated cache')
    original=etree.tostring(doc,method='c14n');added=[]
    for p,(title,page) in zip(ps,rows):
        r=sx.elt('r');r.append(sx.elt('tab'));t=sx.elt('t');t.text=page;r.append(t)
        end=p.xpath('./w:r[w:fldChar/@w:fldCharType="end"]',namespaces=sx.NS)
        if end:end[0].addprevious(r)
        else:p.append(r)
        added.append(r)
    updated=sx.serial(doc)
    for r in added:r.getparent().remove(r)
    if etree.tostring(doc,method='c14n')!=original:raise ValueError('Unexpected XML change')
    with staging(out.parent) as td:
        target=td/'cached.docx'
        with ZipFile(target,'w',ZIP_DEFLATED) as z:
            for n,b in before.items():z.writestr(n,updated if n=='word/document.xml' else b)
        after=sx.package(target)
        if before.keys()!=after.keys() or any(before[n]!=after[n] for n in before if n!='word/document.xml'):raise ValueError('Non-document part changed')
        crossref_gate.require_complete(target)
        count=len(doc.xpath('//o:OLEObject',namespaces=sx.NS))
        if count:released_math.validate_docx(target,count)
        target.replace(out)
    return {'status':'PASS','entries':len(rows),'pages':rows,'scope':'LibreOffice-computed native TOC cache; Word pagination remains to be refreshed','native_objects':count}


if __name__=='__main__':
    p=argparse.ArgumentParser();p.add_argument('source');p.add_argument('out');p.add_argument('--uno-python',default='/usr/bin/python3');a=p.parse_args();print(json.dumps(update(a.source,a.out,a.uno_python),ensure_ascii=False,indent=2))
