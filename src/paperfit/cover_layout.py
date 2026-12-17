"""Reviewed cover block layout. Source text and assets are never copied automatically."""
from __future__ import annotations

import hashlib
import re
from pathlib import Path
from io import BytesIO
from PIL import Image
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt
from . import style_extraction as sx

Q = sx.q
TEXT_ROLES = {'institution','label','title','date'}
GAP_STYLE = 'PF Cover Gap'
IMAGE_STYLE = 'PF Cover Graphic'


def check(ok, msg):
    if not ok: raise ValueError(msg)


def field_key(text):
    return re.sub(r'[\s\u3000:：]+','',text)


def inventory(blocks):
    result=[]
    for i,b in enumerate(blocks):
        text=sx.txt(b).strip(); images=b.xpath('.//w:drawing|.//w:pict',namespaces=sx.NS)
        extents=b.xpath('.//*[local-name()="extent" and @cx and @cy]')
        if b.tag==Q('tbl'):
            kind='table'; fields=[sx.txt(r.findall(Q('tc'))[0]) for r in b.findall(Q('tr')) if r.findall(Q('tc'))]
        elif b.tag!=Q('p') or len(images)>1 or (text and images): kind='complex';fields=[]
        elif images:kind='image';fields=[]
        elif text:kind='text';fields=[]
        elif b.xpath('.//w:fldChar|.//w:fldSimple|.//w:object|.//w:br',namespaces=sx.NS):kind='complex';fields=[]
        else:kind='gap';fields=[]
        result.append({'block':i,'kind':kind,'preview':text[:120],'field_labels':fields,
                       'image_count':len(images),'image_extent_emu':[{'cx':x.get('cx'),'cy':x.get('cy')} for x in extents],
                       'section_boundary':bool(b.xpath('./w:pPr/w:sectPr',namespaces=sx.NS))})
    return result


def validate(layout, geometry, table):
    check(isinstance(layout,dict) and set(layout)=={'source_range','field_labels','slots'},'Invalid reviewed cover layout')
    r=layout['source_range'];check(isinstance(r,list) and len(r)==2 and all(type(v) is int for v in r) and 0<=r[0]<=r[1]<=10000,'Invalid cover source range')
    labels=layout['field_labels'];check(isinstance(labels,list) and 0<=len(labels)<=10 and all(isinstance(x,str) and 0<len(field_key(x))<=40 for x in labels) and len(set(map(field_key,labels)))==len(labels),'Invalid required cover field labels')
    slots=layout['slots'];check(isinstance(slots,list) and 2<=len(slots)<=60,'Invalid cover slots')
    seen=[];indices=[];keys=[];gap_total=0
    for s in slots:
        check(isinstance(s,dict) and 'kind' in s and 'blocks' in s and isinstance(s['blocks'],list) and s['blocks'] and all(type(x) is int for x in s['blocks']),'Cover slots require explicit source block mapping')
        k=s['kind'];extra={'gap':{'height_pt'},'image':{'key','width_pt','height_pt'},'omit':{'reason'}}.get(k,set())
        check(k in TEXT_ROLES|{'fields','gap','image','omit'} and set(s)=={'kind','blocks'}|extra,'Invalid cover slot')
        indices.extend(s['blocks']);seen.append(k)
        if k=='gap':
            check(type(s['height_pt']) in (int,float) and 0<s['height_pt']<=250,'Invalid cover gap');gap_total+=s['height_pt']
        elif k=='image':
            check(isinstance(s['key'],str) and re.fullmatch(r'[A-Za-z][A-Za-z0-9_-]{0,39}',s['key']) and s['key'] not in keys,'Invalid cover image key'); keys.append(s['key'])
            m=geometry['pgMar'];width=(int(geometry['pgSz']['w'])-sum(int(m[x]) for x in ('left','right','gutter')))/20
            check(all(type(s[x]) in (float,int) and 1<=s[x]<=500 for x in ('width_pt','height_pt')) and s['width_pt']<=width,'Invalid cover image extent')
        elif k=='omit':check(isinstance(s['reason'],str) and 1<=len(s['reason'].strip())<=120,'Explicit omission requires a reason')
    check(indices==list(range(r[0],r[1]+1)),'Every selected source block must be mapped exactly once in order')
    check(seen.count('title')==seen.count('label')==1 and all(seen.count(k)<=1 for k in ('institution','date','fields')),'Invalid repeated/missing cover text slot')
    check(bool(labels)==('fields' in seen) and (not table or bool(labels)),'Cover field labels/slot mismatch')
    check(gap_total<=500 and len(keys)<=4,'Cover layout exceeds supported spacing/image bounds')
    return layout


def validate_source(layout,blocks,table):
    inv=inventory(blocks);lo,hi=layout['source_range'];check(hi<len(inv),'Cover source block range exceeds selected section')
    for s in layout['slots']:
        kinds=[inv[i]['kind'] for i in s['blocks']]; k=s['kind']
        if k=='omit':continue
        if k=='gap':check(all(x=='gap' for x in kinds),'Cover gap must map blank blocks')
        elif k=='image':check(kinds==['image'] and inv[s['blocks'][0]]['image_count']==1,'Cover image must map one source graphic')
        elif k=='fields':
            if table:
                check(kinds==['table'],'Cover table must map one source table')
                actual=inv[s['blocks'][0]]['field_labels']
            else:
                check(all(x=='text' for x in kinds),'Cover fields must map source paragraphs')
                actual=[re.split(r'[:：]',inv[i]['preview'],maxsplit=1)[0] for i in s['blocks']]
            check(list(map(field_key,actual))==list(map(field_key,layout['field_labels'])),'Cover required field labels differ from selected source')
        else:check(kinds==['text'],'Cover text role must map one source text paragraph')


def validate_input(layout,cover):
    seen={s['kind'] for s in layout['slots']};fields=cover.get('fields',[])
    check(bool(cover.get('label')),'Cover label must be explicit for reviewed layout')
    check(list(map(field_key,[f['label'] for f in fields]))==list(map(field_key,layout['field_labels'])),'Cover fields must include all reviewed labels in order; no silent omission')
    for k in ('institution','date'):
        check(bool(cover.get(k))==(k in seen),'Cover '+k+' must match reviewed slot')
    keys={s['key'] for s in layout['slots'] if s['kind']=='image'}
    check(set(cover.get('images',{}))==keys,'Every reviewed cover graphic needs an explicit user-approved local PNG/JPEG asset')


def asset_bytes(base, path):
    from .word_engine import local_path
    check(base is not None,'Cover image requires manuscript directory')
    source=local_path(Path(base),path);check(source.stat().st_size<=10_000_000,'Cover image too large');raw=source.read_bytes()
    with Image.open(BytesIO(raw)) as im:
        check(im.format in ('PNG','JPEG') and im.width*im.height<=16_000_000 and im.width>0 and im.height>0,'Cover images must be bounded PNG/JPEG');im.verify()
    return raw


def make(doc,plan,spec,base):
    from . import thesis_plan as tp, thesis_structure as ts
    layout=plan['structure']['cover_layout'];cover=spec['thesis']['cover'];validate_input(layout,cover)
    result={}
    for name in (GAP_STYLE,IMAGE_STYLE):
        st=doc.styles.add_style(name,WD_STYLE_TYPE.PARAGRAPH);st.font.size=Pt(1);f=st.paragraph_format;f.space_before=Pt(0);f.space_after=Pt(0);f.left_indent=Pt(0);f.right_indent=Pt(0);f.first_line_indent=Pt(0);f.keep_with_next=False;f.keep_together=True;f.alignment=WD_ALIGN_PARAGRAPH.CENTER;f.line_spacing=1.0
    for s in layout['slots']:
        k=s['kind']
        if k=='gap':
            p=doc.add_paragraph(style=GAP_STYLE);p.paragraph_format.line_spacing=Pt(s['height_pt'])
        elif k=='image':
            raw=asset_bytes(base,cover['images'][s['key']]);p=doc.add_paragraph(style=IMAGE_STYLE);p.add_run().add_picture(BytesIO(raw),width=Pt(s['width_pt']),height=Pt(s['height_pt']));result[s['key']]=hashlib.sha256(raw).hexdigest()
        elif k=='fields':
            if plan['structure']['cover_table']:ts.create_cover_table(doc,plan,cover['fields'])
            else:
                for row in cover['fields']:doc.add_paragraph(row['label']+'：'+row['value'],style=tp.style_name('cover_field'))
        elif k=='omit':continue
        else:
            value=spec['title'] if k=='title' else cover.get(k,'毕业论文')
            role='cover_field' if k=='date' else 'cover_'+k
            doc.add_paragraph(value,style=tp.style_name(role))
    return result


def audit(ref,blocks,layout,table,spec,asset_hashes=None):
    from . import thesis_plan as tp, thesis_structure as ts
    cover=spec['thesis']['cover'];validate_input(layout,cover)
    actual=list(blocks)
    if actual and actual[-1].tag==Q('p') and sx.child(sx.child(actual[-1],'pPr'),'sectPr') is not None and not sx.txt(actual[-1]).strip():actual.pop()
    i=0
    for slot in layout['slots']:
        k=slot['kind']
        if k=='omit':continue
        if i>=len(actual):return False
        b=actual[i]
        if k=='fields':
            if table:
                if not ts.cover_table_audit([b],table,cover['fields']):return False
                i+=1;continue
            for row in cover['fields']:
                if i>=len(actual) or sx.txt(actual[i])!=row['label']+'：'+row['value'] or ref.name(ref.sid(actual[i]))!=tp.style_name('cover_field'):return False
                i+=1
            continue
        if b.tag!=Q('p'):return False
        name=ref.name(ref.sid(b))
        if k=='gap':
            sp=sx.child(sx.child(b,'pPr'),'spacing');
            if name!=GAP_STYLE or sx.txt(b) or sp is None or sp.get(Q('lineRule'))!='exact' or sp.get(Q('line'))!=str(round(slot['height_pt']*20)):return False
        elif k=='image':
            ex=b.xpath('.//*[local-name()="extent" and @cx and @cy]'); emu=lambda a:str(round(a*12700))
            if name!=IMAGE_STYLE or len(ex)!=1 or abs(int(ex[0].get('cx'))-int(emu(slot['width_pt'])))>2 or abs(int(ex[0].get('cy'))-int(emu(slot['height_pt'])))>2:return False
            embeds=b.xpath('.//*[local-name()="blip"]/@*[local-name()="embed"]')
            if len(embeds)!=1:return False
            if asset_hashes is not None:
                from posixpath import normpath,join
                rel=sx.xml(ref.pkg['word/_rels/document.xml.rels']);targets=[n.get('Target') for n in rel if n.get('Id')==embeds[0] and n.get('Type','').endswith('/image') and n.get('TargetMode')!='External']
                if len(targets)!=1:return False
                target=normpath(join('word',targets[0]));raw=ref.pkg.get(target)
                if raw is None or hashlib.sha256(raw).hexdigest()!=asset_hashes.get(slot['key']):return False
        else:
            wanted=spec['title'] if k=='title' else cover.get(k,'毕业论文');role='cover_field' if k=='date' else 'cover_'+k
            if name!=tp.style_name(role) or sx.txt(b)!=wanted:return False
        i+=1
    return i==len(actual)
