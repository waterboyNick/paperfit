"""Reference DOCX -> sanitized, explainable style profile -> PaperFit-generated DOCX.

Only typographic/layout properties are extracted; no source manuscript text, images,
OLE payloads, macros, external links, headers/footers or arbitrary XML are imported.
Single-section, single-column reference/output supported in v0.3.
"""
from __future__ import annotations
import argparse, hashlib, json, re
from collections import Counter, defaultdict
from copy import deepcopy
from pathlib import Path
from .runtime import staging
from zipfile import ZipFile, ZIP_DEFLATED
from lxml import etree as E

W='http://schemas.openxmlformats.org/wordprocessingml/2006/main'
R='http://schemas.openxmlformats.org/officeDocument/2006/relationships'
A='http://schemas.openxmlformats.org/drawingml/2006/main'
O='urn:schemas-microsoft-com:office:office'
V='urn:schemas-microsoft-com:vml'
WP='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'
NS={'w':W,'a':A,'o':O,'v':V,'wp':WP}
q=lambda tag:'{'+W+'}'+tag
local=lambda x:E.QName(x).localname
# Deliberately limited safe properties. No references or embedded content.
P_ATTR={'spacing':{'before','after','line','lineRule','beforeAutospacing','afterAutospacing'},'ind':{'left','right','start','end','firstLine','hanging','leftChars','rightChars','firstLineChars','hangingChars','startChars','endChars'},'jc':{'val'},'keepNext':{'val'},'keepLines':{'val'},'pageBreakBefore':{'val'},'widowControl':{'val'},'snapToGrid':{'val'},'contextualSpacing':{'val'},'textAlignment':{'val'},'adjustRightInd':{'val'}}
R_ATTR={'rFonts':{'ascii','hAnsi','eastAsia','cs','asciiTheme','hAnsiTheme','eastAsiaTheme','cstheme','csTheme'},'sz':{'val'},'szCs':{'val'},'b':{'val'},'bCs':{'val'},'i':{'val'},'iCs':{'val'},'color':{'val'},'kern':{'val'},'spacing':{'val'},'caps':{'val'},'lang':{'val','eastAsia','bidi'}}
P_ORDER=['keepNext','keepLines','pageBreakBefore','widowControl','numPr','tabs','adjustRightInd','snapToGrid','spacing','ind','contextualSpacing','jc','textAlignment','outlineLvl']
R_ORDER=['rFonts','b','bCs','i','iCs','caps','color','spacing','kern','sz','szCs','lang']

def check(ok,msg):
    if not ok: raise ValueError(msg)
def xml(data): return E.fromstring(data,parser=E.XMLParser(resolve_entities=False,no_network=True,load_dtd=False))
def elt(tag,attrs=None): return E.Element(q(tag),{q(k):str(v) for k,v in (attrs or {}).items()})
def child(parent,tag): return parent.find(q(tag)) if parent is not None else None
def val(parent,tag,default=None):
    e=child(parent,tag);return e.get(q('val'),default) if e is not None else default
def attr(el,allowed): return {local(k):v for k,v in el.attrib.items() if k.startswith('{'+W+'}') and local(k) in allowed}
def props(parent,allowed):
    return {local(e.tag):attr(e,allowed[local(e.tag)]) for e in parent if local(e.tag) in allowed} if parent is not None else {}
def merge(*maps):
    out={}
    for m in maps:
        for k,v in m.items():
            # Attribute-level inheritance for spacing/indent/fonts; a boolean element
            # without val explicitly enables the flag, replacing inherited false.
            if k=='rFonts':
                # Literal font names at a more specific style/run override inherited
                # theme selectors; a new theme selector supersedes inherited names.
                fonts=dict(out.get(k,{}))
                for literal,selectors in {
                    'ascii':('asciiTheme',),'hAnsi':('hAnsiTheme',),
                    'eastAsia':('eastAsiaTheme',),'cs':('cstheme','csTheme')
                }.items():
                    if literal in v:
                        for selector in selectors:fonts.pop(selector,None)
                    if any(selector in v for selector in selectors):
                        fonts.pop(literal,None)
                        for selector in selectors:fonts.pop(selector,None)
                out[k]={**fonts,**v}
            elif k in {'spacing','ind','lang'}:out[k]={**out.get(k,{}),**v}
            else:out[k]=dict(v)
    return out
def serial(e):return E.tostring(e,encoding='UTF-8',xml_declaration=True,standalone=True)
def mode(items):
    return Counter(items).most_common(1)[0][0] if items else None
def dictmode(items):
    v=mode([json.dumps(x,sort_keys=True,ensure_ascii=False) for x in items]);return json.loads(v) if v is not None else {}
def digest(data):return hashlib.sha256(data).hexdigest()
def txt(p):return ''.join(p.xpath('.//w:t/text()',namespaces=NS))

def package(path):
    with ZipFile(path) as z:
        check(len(z.infolist())<=10000 and sum(i.file_size for i in z.infolist())<=200_000_000,'DOCX exceeds bounded package limit')
        check(len(z.namelist())==len(set(z.namelist())) and z.testzip() is None,'Invalid DOCX ZIP')
        check(not any('vbaproject' in x.lower() for x in z.namelist()),'Macro-enabled source/target is not supported')
        return {n:z.read(n) for n in z.namelist()}

class Reference:
    def __init__(self,path):
        self.pkg=package(path); self.doc=xml(self.pkg['word/document.xml']);self.styles=xml(self.pkg['word/styles.xml'])
        self.st={e.get(q('styleId')):e for e in self.styles.findall(q('style')) if e.get(q('type'))=='paragraph'}
        self.default=next((k for k,e in self.st.items() if e.get(q('default'))=='1'),'Normal')
        self.dd=child(self.styles,'docDefaults');self.num=xml(self.pkg['word/numbering.xml']) if 'word/numbering.xml' in self.pkg else elt('numbering')
        self.num_map={e.get(q('numId')):val(e,'abstractNumId') for e in self.num.findall(q('num'))}
        self.abs={e.get(q('abstractNumId')):e for e in self.num.findall(q('abstractNum'))}
        self.theme={}
        if 'word/theme/theme1.xml' in self.pkg:
            theme=xml(self.pkg['word/theme/theme1.xml'])
            for key in ['major','minor']:
                fam=theme.find('.//{'+A+'}'+key+'Font')
                if fam is None:continue
                for suffix,tag in [('Ascii','latin'),('HAnsi','latin'),('EastAsia','ea'),('Bidi','cs')]:
                    x=fam.find('{'+A+'}'+tag);font=x.get('typeface') if x is not None else None
                    if not font and suffix=='EastAsia':
                        x=fam.xpath('a:font[@script="Hans"]',namespaces=NS);font=x[0].get('typeface') if x else None
                    if font:self.theme[key+suffix]=font
        self.ps=self.doc.xpath('/w:document/w:body/w:p',namespaces=NS)
    def sid(self,p):return val(child(p,'pPr'),'pStyle',self.default)
    def name(self,s):return val(self.st.get(s),'name',s)
    def chain(self,s):
        path=[];seen=set()
        while s in self.st and s not in seen:
            seen.add(s);path.append(self.st[s]);s=val(self.st[s],'basedOn')
        check(s not in seen,'Cyclic paragraph style inheritance');return list(reversed(path))
    def effective(self,s):
        path=self.chain(s)
        p=merge(props(child(child(self.dd,'pPrDefault'),'pPr'),P_ATTR),*(props(child(e,'pPr'),P_ATTR) for e in path))
        r=merge(props(child(child(self.dd,'rPrDefault'),'rPr'),R_ATTR),*(props(child(e,'rPr'),R_ATTR) for e in path))
        return p,r
    def num_info(self,p):
        chain=self.chain(self.sid(p));parts=[child(child(e,'pPr'),'numPr') for e in chain]+[child(child(p,'pPr'),'numPr')];nid=None;lev=None
        for e in parts:
            if e is not None:nid=val(e,'numId',nid);lev=val(e,'ilvl',lev)
        if nid in (None,'0'):return None,None,None
        ab=self.abs.get(self.num_map.get(nid));
        if lev is None and ab is not None:
            lev=next((e.get(q('ilvl')) for e in ab.findall(q('lvl')) if val(e,'pStyle')==self.sid(p)),None)
        return nid,int(lev or 0),ab
    def heading_level(self,p):
        s=self.sid(p);chain=self.chain(s);level=None
        for e in chain:
            o=val(child(e,'pPr'),'outlineLvl');
            if o is not None:level=int(o)+1
        o=val(child(p,'pPr'),'outlineLvl');
        if o is not None:level=int(o)+1
        if level is None:
            m=re.match(r'(?i)^(?:heading\s*|标题\s*)([1-9])$',self.name(s));level=int(m.group(1)) if m else None
        if level is None or level>3:return None
        nid,lev,_=self.num_info(p)
        return lev+1 if nid and lev is not None and lev<3 else level
    def resolve_fonts(self,r,notes):
        fonts=r.setdefault('rFonts',{}); pairs={'ascii':['asciiTheme'],'hAnsi':['hAnsiTheme'],'eastAsia':['eastAsiaTheme'],'cs':['cstheme','csTheme']}
        for name,keys in pairs.items():
            for key in keys:
                theme=fonts.pop(key,None)
                if theme:
                    if theme in self.theme: fonts[name]=self.theme[theme]
                    elif name not in fonts:notes.append('unresolved theme font '+theme)
        if 'ascii' not in fonts and 'hAnsi' in fonts:fonts['ascii']=fonts['hAnsi']
        if 'hAnsi' not in fonts and 'ascii' in fonts:fonts['hAnsi']=fonts['ascii']
        return r
    def role(self,s,ps,origin,notes=None):
        p,r=self.effective(s);notes=list(notes or [])
        # Only repeated paragraph-level overrides are considered style evidence.
        if ps:
            p=merge(p,dictmode([props(child(x,'pPr'),P_ATTR) for x in ps]))
            # Strong run-level font/size consensus; never infer emphasis from a few bold/italic runs.
            votes=Counter();total=0
            for pp in ps:
                for run in pp.xpath('./w:r[w:t]',namespaces=NS):
                    weight=len(txt(run));total+=weight
                    direct=props(child(run,'rPr'),R_ATTR)
                    for key in ['rFonts','sz','szCs']:
                        if key in direct and direct[key]:votes[(key,json.dumps(direct[key],sort_keys=True))]+=weight
            for (key,value),count in votes.items():
                if total and count/total>=.8:r=merge(r,{key:json.loads(value)})
        return dict(origin=origin,source_style_id=s,source_style_name=self.name(s),samples=len(ps),p=p,r=self.resolve_fonts(r,notes),notes=notes)
    def section_blocks(self):
        """Main-story section properties belong to the preceding block range."""
        body=child(self.doc,'body');sections=[];blocks=[]
        for block in body:
            if block.tag==q('sectPr'):
                sections.append((block,blocks));blocks=[];continue
            blocks.append(block)
            se=child(child(block,'pPr'),'sectPr') if block.tag==q('p') else None
            if se is not None:
                sections.append((se,blocks));blocks=[]
        check(not blocks and len(sections)==len(self.doc.xpath('//w:sectPr',namespaces=NS)), 'Unsupported nested or missing section boundary')
        return sections
    def extract(self,section_index=None):
        sections=self.section_blocks()
        if section_index is None:
            check(len(sections)==1,'Multiple reference sections; inspect and choose a representative section with --section')
            section_index=1
        check(type(section_index) is int and 1<=section_index<=len(sections),'Reference section index out of range')
        se,blocks=sections[section_index-1]
        groups=defaultdict(list);heading_groups=defaultdict(list)
        for p in (x for x in blocks if x.tag==q('p')):
            s=self.sid(p);t=txt(p).strip();h=self.heading_level(p);nid,lev,_=self.num_info(p);obj=bool(p.xpath('.//o:OLEObject',namespaces=NS));draw=bool(p.xpath('.//w:drawing',namespaces=NS))
            if h and t:heading_groups[h].append(p);continue
            # A paragraph containing a full display equation can have empty cached text.
            if obj and (self.name(s).lower()=='mtdisplayequation' or ('公式' in self.name(s) and len(t)<30)) and len(t)<30:groups['equation'].append(p);continue
            if draw and len(t)<10:groups['figure'].append(p);continue
            if self.name(s).lower()=='aw abstract' and t:groups['abstract'].append(p);continue
            if self.name(s).lower()=='aw keywords' and t:groups['keywords'].append(p);continue
            if re.match(r'^(?:摘要|abstract)\s*[:： ]',t,re.I):groups['abstract'].append(p);continue
            if re.match(r'^(?:关键词|keywords)\s*[:： ]',t,re.I):groups['keywords'].append(p);continue
            if re.match(r'^(?:图|表|figure|table)\s*\d+',t,re.I) and len(t)<120 and ('caption' in self.name(s).lower() or '题注' in self.name(s)):groups['caption'].append(p);continue
            if self.name(s).lower() in ('title','aw title') and t:groups['title'].append(p);continue
            if re.match(r'^\[\d+\]',t) and nid is None:groups['reference'].append(p);continue
            if len(t)>=35 and not nid:groups['body'].append(p)
        # Learn the common data-cell paragraph format from top-level tables.
        # Header emphasis is retained separately by the generator. Complex table
        # styles, conditional formatting and mixed cell roles remain unlearned.
        groups['cell']=[p for block in blocks if block.tag==q('tbl') for p in block.xpath('./w:tr[not(w:trPr/w:tblHeader)]/w:tc/w:p',namespaces=NS) if txt(p).strip()]
        roles={}
        def choose(key,ps,notes=None):
            if not ps:return
            s=mode([self.sid(x) for x in ps]);pp=[x for x in ps if self.sid(x)==s]
            roles[key]=self.role(s,pp,'observed',notes)
        for key in ['body','title','abstract','keywords','caption','figure','equation','reference','cell']:choose(key,groups[key])
        for level,ps in heading_groups.items():
            numbered=[p for p in ps if self.num_info(p)[0]]
            choose(f'heading{level}',numbered or ps,['numbering level takes priority over paragraph style name'])
        for key,patterns in {'caption':['caption','题注'],'figure':['图片居中','figure'],'equation':['mtdisplayequation','公式'],'reference':['文献编号','bibliography']}.items():
            if key not in roles:
                s=next((k for k in self.st if self.name(k).lower() in patterns),None)
                if s:roles[key]=self.role(s,[],'defined_unused',['named style exists but was not observed in matching body paragraphs'])
        if 'body' not in roles:roles['body']=self.role(self.default,[],'default_fallback',['no dominant prose sample detected'])
        # The source list definition is identified via the most-used numbered heading.
        source_nums=[self.num_info(x)[0] for ps in heading_groups.values() for x in ps if self.num_info(x)[0]]
        nid=mode(source_nums);numbering=[]
        ab=self.abs.get(self.num_map.get(nid))
        if ab is not None:
            for lvl in ab.findall(q('lvl')):
                lev=int(lvl.get(q('ilvl')))
                if lev>=3:continue
                fmt=val(lvl,'numFmt');pattern=val(lvl,'lvlText','').rstrip()
                if fmt!='decimal' or not re.fullmatch(r'%[1-3](?:\.%[1-3])*',pattern):continue
                numbering.append(dict(level=lev,format=fmt,pattern=pattern,indent=props(child(lvl,'pPr'),P_ATTR).get('ind',{}),suffix=val(lvl,'suff','tab')))
        cols=child(se,'cols');check(cols is None or (cols.get(q('num'),'1')=='1' and len(cols.findall(q('col')))<=1),'Selected reference section must be single-column')
        geometry={tag:attr(child(se,tag),allowed) for tag,allowed in [('pgSz',{'w','h','orient'}),('pgMar',{'top','bottom','left','right','header','footer','gutter'}),('docGrid',{'type','linePitch','charSpace'})] if child(se,tag) is not None}
        check('pgSz' in geometry and 'pgMar' in geometry,'Reference page dimensions or margins unavailable')
        return dict(schema='academic-word-style/0.3',source_sha256=None,source_default_style=self.name(self.default),source_section=section_index,source_section_count=len(sections),geometry=geometry,roles=roles,numbering=numbering,limitations=['No source content or OLE imported.','One selected single-column section; no other section layout or content imported.','Style inference is heuristic; review observed/defined_unused/default_fallback roles.','Complex character-style effects, theme inheritance and table styles are not exhaustively reproduced.'])

def extract(path,section_index=None):
    ref=Reference(path);p=ref.extract(section_index);p['source_sha256']=digest(Path(path).read_bytes());return p

def inspect_sections(path):
    ref=Reference(path);rows=[]
    for i,(se,blocks) in enumerate(ref.section_blocks(),1):
        ps=[p for p in blocks if p.tag==q('p') and txt(p).strip()]
        cols=child(se,'cols')
        rows.append(dict(section=i,paragraphs=len(ps),tables=sum(x.tag==q('tbl') for x in blocks),
                         columns=int(cols.get(q('num'),'1')) if cols is not None else 1,
                         geometry={k:attr(child(se,k),allowed) for k,allowed in [('pgSz',{'w','h','orient'}),('pgMar',{'top','bottom','left','right','header','footer','gutter'})] if child(se,k) is not None},
                         styles=dict(Counter(ref.name(ref.sid(p)) for p in ps)),
                         preview=[txt(p)[:100] for p in ps[:3]]))
    return {'source_sha256':digest(Path(path).read_bytes()),'sections':rows,'note':'Select a representative single-column section; previews are local and are not saved in a template.'}

# Style application to the structured engine's own generated DOCX. Styles are isolated
# from each other; no reference numbering IDs or style IDs are blindly copied.
def new_style(styles,id,name,p,r,outline=None):
    for old in list(styles.findall(q('style'))):
        if old.get(q('styleId'))==id:styles.remove(old)
    s=elt('style',{'type':'paragraph','styleId':id,'customStyle':'1'});s.append(elt('name',{'val':name}));s.append(elt('qFormat'))
    pp=elt('pPr');rr=elt('rPr')
    for k in P_ORDER:
        if k in p:pp.append(elt(k,p[k]))
        if k=='outlineLvl' and outline is not None:pp.append(elt(k,{'val':outline}))
    for k in R_ORDER:
        if k in r:rr.append(elt(k,r[k]))
    s.extend([pp,rr]);styles.append(s);return s

def prepare(profile,page_mode='manuscript',chapter_breaks=False,grid=False):
    check(profile.get('schema')=='academic-word-style/0.3','Unsupported profile schema')
    source=profile['roles'];out={};notes=[]
    def base(key,fallback='body'):
        if key in source:return deepcopy(source[key]['p']),deepcopy(source[key]['r'])
        notes.append(f'{key}: no reference sample, derived from {fallback}');return deepcopy(source[fallback]['p']),deepcopy(source[fallback]['r'])
    bp,br=base('body');fonts=br.get('rFonts',{});size=br.get('sz',{}).get('val','24')
    check(all(fonts.get(k) for k in ['ascii','hAnsi','eastAsia']),'Body font resolution incomplete; review source profile before applying')
    for key in ['body','title','abstract','keywords','heading1','heading2','heading3','heading4','equation','caption','figure','cell','reference','note']:
        if key.startswith('heading') and key not in source:
            parent='heading1' if 'heading1' in source else 'body';p,r=base(key,parent)
        elif key=='cell' and key not in source:p,r=deepcopy(bp),deepcopy(br);notes.append('cell: no data-cell sample; derived from body (no table-style transfer)')
        elif key=='note':p,r=deepcopy(bp),deepcopy(br);notes.append('note: derived from body')
        else:p,r=base(key)
        # Explicit complete font attributes avoid theme substitution or style leakage.
        r['rFonts']={**fonts,**r.get('rFonts',{})};r['rFonts']={k:v for k,v in r['rFonts'].items() if k in ('ascii','hAnsi','eastAsia','cs')}
        r.setdefault('sz',{'val':size});r['szCs']={'val':r['sz']['val']};r['color']={'val':'000000'};r['lang']={'val':'en-US','eastAsia':'zh-CN'}
        for k in ('b','bCs','i','iCs','caps'):r.setdefault(k,{'val':'0'})
        p.setdefault('spacing',{'line':'300','lineRule':'auto'});p['spacing'].setdefault('before','0');p['spacing'].setdefault('after','0')
        p['widowControl']={'val':'1'};p['snapToGrid']={'val':'1' if grid else '0'}
        p['keepNext']={'val':'0'};p['keepLines']={'val':'0'};p['pageBreakBefore']={'val':'0'}
        if key!='body':p['ind']={'left':'0','right':'0','firstLine':'0','firstLineChars':'0'}
        if key=='body':p['jc']={'val':bp.get('jc',{}).get('val','both')}
        elif key.startswith('heading'):
            p['jc']={'val':'left'};p['keepNext']={'val':'1'};p['keepLines']={'val':'1'}
            if chapter_breaks and key=='heading1':p['pageBreakBefore']={'val':'1'}
            # Preserve observed size/font, but no accidental uppercasing of English heading text.
            r['caps']={'val':'0'}
            if page_mode=='manuscript' and key=='heading1':
                p['spacing']['before']=str(min(int(p['spacing']['before']),200));p['spacing']['after']=str(min(int(p['spacing']['after']),100));p['spacing']['line']='300';p['spacing']['lineRule']='auto'
        elif key=='title':
            p['jc']={'val':'center'};p['keepNext']={'val':'1'}
            if key not in source:
                r['rFonts']['eastAsia']=source.get('heading1',{}).get('r',{}).get('rFonts',{}).get('eastAsia',fonts['eastAsia']);r['sz']={'val':'36'};r['szCs']={'val':'36'};r['b']={'val':'1'};p['spacing']={'before':'0','after':'240','line':'300','lineRule':'auto'}
        elif key in ('abstract','keywords'):
            p['jc']={'val':'both'};p['spacing']['after']='100' if key=='abstract' else '180'
        elif key=='equation':
            p['jc']={'val':'left'};p['spacing']={**p['spacing'],'before':'40','after':'40','line':'240','lineRule':'auto'};p['textAlignment']={'val':'center'}
            # Object preview/payload remains intact. Formula numbers must be upright body text.
            r['rFonts']=dict(fonts);r['sz']={'val':size};r['szCs']={'val':size};r['i']={'val':'0'};r['b']={'val':'0'}
        elif key in ('caption','figure','cell'):
            p['jc']={'val':'center'}
            if key=='cell':r['sz']={'val':'21'};r['szCs']={'val':'21'};p['spacing']={'before':'0','after':'0','line':'264','lineRule':'auto'}
            if key=='caption' and page_mode=='manuscript':
                p['spacing']['before']=str(min(int(p['spacing']['before']),100));p['spacing']['after']=str(min(int(p['spacing']['after']),80))
            if key=='figure':p['keepNext']={'val':'1'};p['spacing'].update(before='100',after='0',line='240',lineRule='auto')
        elif key=='reference':p['jc']={'val':'left'};p['ind']={'left':'425','hanging':'425','firstLineChars':'0'}
        elif key=='note':r['sz']={'val':'21'};r['szCs']={'val':'21'}
        # In reference mode, recover observed typography and paragraph layout instead
        # of applying manuscript-oriented normalizations to observed prose roles.
        # Math/object geometry and notes retain safe engine-specific rules.
        if page_mode=='reference' and key in source and source[key]['origin'] in ('observed','reviewed_rule','written_candidate') and key not in ('equation','figure','note'):
            p=merge(p,source[key]['p'])
            if profile.get('reviewed_role_typography') and 'ind' in source[key]['p']:
                p['ind']=deepcopy(source[key]['p']['ind'])
            observed_r=deepcopy(source[key]['r'])
            if 'rFonts' in observed_r:
                observed_r['rFonts']={k:v for k,v in observed_r['rFonts'].items() if k in ('ascii','hAnsi','eastAsia','cs')}
            r=merge(r,observed_r)
            if 'sz' in r:r['szCs']=dict(r['sz'])
            if key.startswith('heading'):
                p['keepNext']={'val':'1'}
                p['pageBreakBefore']={'val':'1' if chapter_breaks and key=='heading1' else '0'}
            p['snapToGrid']={'val':'1' if grid else '0'}
        out[key]=(p,r)
    geo=deepcopy(profile['geometry']);m=geo['pgMar'];
    if page_mode=='manuscript' and int(m.get('top','0'))>int(m.get('left','0')):
        notes.append('Manuscript page mode: top margin reduced from '+m['top']+' to '+m['left']+' twips; reference margin preserved in profile.');m['top']=m['left']
    if page_mode=='manuscript':notes.append('Manuscript page mode: first-level heading spacing capped at 10 pt before and 5 pt after, with 1.25x leading; caption spacing capped at 5/4 pt.')
    if not grid:notes.append('Document grid alignment disabled for predictable cross-platform line spacing.')
    if not chapter_breaks:notes.append('Forced chapter starts disabled; headings remain attached to next paragraph.')
    notes.append('Display equations and figures use automatic line height to avoid fixed-spacing clipping; ordinary body leading is unchanged. Formula numbers use upright body font and regenerated center/right tabs. Embedded data and previews are unchanged.')
    if page_mode=='reference' and not profile.get('numbering'):
        notes.append('No supported native heading list observed; printed heading prefixes are preserved.')
    else:
        notes.append('Supported heading numbering uses a fresh native Word list; actual paragraph numbering level takes priority over source style ID.')
    notes.append('Cell formatting reflects the dominant observed data-cell paragraph; table borders and conditional/header table styles are not learned.')
    return out,geo,notes

TARGET_ROLES={'AWTitle':'title','AWAbstract':'abstract','AWKeywords':'keywords','Heading1':'heading1','Heading2':'heading2','Heading3':'heading3','Heading4':'heading4','AWEquation':'equation','AWCaption':'caption','AWFigure':'figure','AWCell':'cell','AWReference':'reference','AWNote':'note','Normal':'body','AWBody':'body'}

def add_numbering(numbering,profile):
    aid=max([int(e.get(q('abstractNumId'))) for e in numbering.findall(q('abstractNum'))]+[-1])+1
    nid=max([int(e.get(q('numId'))) for e in numbering.findall(q('num'))]+[0])+1
    ab=elt('abstractNum',{'abstractNumId':aid});ab.append(elt('multiLevelType',{'val':'multilevel'}))
    levels={x['level']:x for x in profile.get('numbering',[])}
    for i in range(3):
        s=levels.get(i,{});pattern=s.get('pattern','.'.join('%'+str(j+1) for j in range(i+1)))
        check(re.fullmatch(r'%[1-3](?:\.%[1-3])*',pattern) is not None,'Unsafe/unsupported numbering pattern')
        ind=s.get('indent',{'left':str(420+i*120),'hanging':str(420+i*120)})
        left=int(ind.get('left','420'));hanging=int(ind.get('hanging','420'));check(0<=left<=3000 and 0<=hanging<=left,'Unsupported heading indentation')
        lvl=elt('lvl',{'ilvl':i});lvl.extend([elt('start',{'val':'1'}),elt('numFmt',{'val':'decimal'}),elt('pStyle',{'val':f'AWLearnedHeading{i+1}'}),elt('suff',{'val':'tab'}),elt('lvlText',{'val':pattern}),elt('lvlJc',{'val':'left'})]);pp=elt('pPr');tabs=elt('tabs');tabs.append(elt('tab',{'val':'num','pos':left}));pp.extend([tabs,elt('ind',{'left':left,'hanging':hanging})]);lvl.append(pp);ab.append(lvl)
    first_num=numbering.find(q('num'));numbering.insert(numbering.index(first_num) if first_num is not None else len(numbering),ab)
    n=elt('num',{'numId':nid});n.append(elt('abstractNumId',{'val':aid}));numbering.append(n);return nid

def style_id(role):return 'AWLearned'+role[0].upper()+role[1:]
def set_ordered(pp,e):
    tag=local(e.tag)
    old=pp.find(e.tag)
    if old is not None:pp.remove(old)
    if tag=='pStyle':pp.insert(0,e);return
    for i,c in enumerate(pp):
        if local(c.tag) in P_ORDER and tag in P_ORDER and P_ORDER.index(local(c.tag))>P_ORDER.index(tag):pp.insert(i,e);return
    pp.append(e)

def apply(target,profile,output,page_mode='manuscript',chapter_breaks=False,grid=False):
    target=Path(target);output=Path(output);check(target.resolve()!=output.resolve(),'Use a new output path');check(output.suffix.lower()=='.docx','Output must be .docx');check(not output.exists(),'Output already exists; use a new path')
    pack=package(target);doc=xml(pack['word/document.xml']);styles=xml(pack['word/styles.xml']);num=xml(pack['word/numbering.xml'])
    sections=doc.xpath('//w:sectPr',namespaces=NS);check(len(sections)==1,'Only single-section target supported')
    se=sections[0];cols=child(se,'cols');check(cols is None or cols.get(q('num'),'1')=='1','Only single-column target supported')
    effective,geo,notes=prepare(profile,page_mode,chapter_breaks,grid)
    old_width=int(child(se,'pgSz').get(q('w')))-sum(int(child(se,'pgMar').get(q(k),'0')) for k in ['left','right','gutter'])
    for k in ['pgSz','pgMar']:
        old=child(se,k);check(old is not None,'Missing target section property');
        for a,v in geo[k].items():old.set(q(a),v)
    width=int(geo['pgSz']['w'])-sum(int(geo['pgMar'].get(k,'0')) for k in ['left','right','gutter']);check(4800<=width<=15000,'Reference text width outside supported range')
    dg=child(se,'docGrid')
    if dg is not None:se.remove(dg)
    if grid and 'docGrid' in geo:se.append(elt('docGrid',geo['docGrid']))
    # Base style is neutral and never carries body indentation. All roles are standalone.
    normal=next((x for x in styles.findall(q('style')) if x.get(q('styleId'))=='Normal'),None)
    if normal is not None:
        for k in ['pPr','rPr']:
            e=child(normal,k)
            if e is not None:normal.remove(e)
        p=elt('pPr');p.extend([elt('spacing',{'before':'0','after':'0','line':'300','lineRule':'auto'}),elt('ind',{'firstLine':'0','firstLineChars':'0'})]);r=elt('rPr');r.extend([elt('rFonts',effective['body'][1]['rFonts']),elt('sz',effective['body'][1]['sz']),elt('lang',{'val':'en-US','eastAsia':'zh-CN'})]);normal.extend([p,r])
    for role,(p,r) in effective.items():new_style(styles,style_id(role),'AW Learned '+role,p,r,int(role[-1])-1 if role.startswith('heading') else None)
    # The heading list links to the extracted heading style. Explicit numPr is assigned only to matching prefixes.
    # Unnumbered headings have a separate style (no list linkage).
    for i in range(1,5):
        p,r=effective[f'heading{i}'];new_style(styles,f'AWLearnedUnnumberedHeading{i}',f'AW Learned unnumbered heading {i}',p,r,i-1)
    native_levels={x['level'] for x in profile.get('numbering',[])} if page_mode=='reference' else {0,1,2}
    nid=add_numbering(num,profile) if native_levels else None
    counters=[0,0,0];heads=[];roles=Counter();resized=0
    for st in styles.findall(q('style')):
        sid=st.get(q('styleId'),'')
        if sid.startswith('AWLearned') and sid!='AWLearnedBody':
            name=child(st,'name');st.insert(st.index(name)+1,elt('next',{'val':'AWLearnedBody'}))
        if re.fullmatch(r'AWLearnedHeading[1-3]',sid) and int(sid[-1])-1 in native_levels:
            level=int(sid[-1])-1;np=elt('numPr');np.extend([elt('ilvl',{'val':level}),elt('numId',{'val':nid})]);set_ordered(child(st,'pPr'),np)
    for p in doc.xpath('//w:body//w:p',namespaces=NS):
        pp=child(p,'pPr');sid=val(pp,'pStyle','Normal');in_table=bool(p.xpath('ancestor::w:tc',namespaces=NS));role='cell' if in_table else TARGET_ROLES.get(sid)
        if role is None:continue # preserve unrelated template styles
        if not txt(p).strip() and not p.xpath('.//o:OLEObject|.//w:drawing',namespaces=NS) and sid=='Normal':continue
        if pp is None:pp=elt('pPr');p.insert(0,pp)
        # Clear only formatting that would defeat role separation. Preserve sections, fields and other structural markup.
        for x in list(pp):
            if local(x.tag) in P_ATTR or local(x.tag) in ['pStyle','numPr','tabs','outlineLvl']:pp.remove(x)
        dest=style_id(role);roles[role]+=1
        if role.startswith('heading'):
            lev=int(role[-1])-1;t=txt(p);m=re.match(r'^([0-9]+(?:\.[0-9]+){0,2})\s+',t)
            if lev in native_levels and m and len(m.group(1).split('.'))==lev+1:
                candidate=counters[:];candidate[lev]+=1;candidate[lev+1:]=[0]*(2-lev)
                expected='.'.join(str(x) for x in candidate[:lev+1]);check(m.group(1)==expected,'Heading prefix does not match sequential hierarchy: '+m.group(1))
                # AW headings have a plain leading text run; remove prefix without modifying any other text.
                remain=len(m.group(0));
                for tn in p.xpath('./w:r/w:t',namespaces=NS):
                    if remain==0:break
                    s=tn.text or '';take=min(remain,len(s));tn.text=s[take:];remain-=take
                check(remain==0,'Heading prefix spans unsupported XML structure');counters=candidate
                np=elt('numPr');np.extend([elt('ilvl',{'val':lev}),elt('numId',{'val':nid})]);set_ordered(pp,np);heads.append(expected)
                # Use list's indent, not independent paragraph-level indentation.
            else:dest=f'AWLearnedUnnumberedHeading{lev+1}'
        set_ordered(pp,elt('pStyle',{'val':dest}))
        if role=='caption' and txt(p).lstrip().startswith(('表','Table')):set_ordered(pp,elt('keepNext',{'val':'1'}))
        if role=='equation':
            if p.xpath('.//w:instrText[contains(.,"SEQ Equation")]',namespaces=NS):
                tabs=elt('tabs');tabs.extend([elt('tab',{'val':'center','pos':width//2}),elt('tab',{'val':'right','pos':width})]);set_ordered(pp,tabs)
            else:set_ordered(pp,elt('jc',{'val':'center'}))
            set_ordered(pp,elt('textAlignment',{'val':'center'}))
        elif p.xpath('.//o:OLEObject',namespaces=NS):set_ordered(pp,elt('textAlignment',{'val':'center'}))
        # Preserve emphasis and hyperlinks, but remove direct font/size/theme overrides on
        # engine-generated text to apply role font. No edits to OLE/field markup itself.
        for rp in p.xpath('./w:r/w:rPr',namespaces=NS):
            for e in list(rp):
                if local(e.tag) in ['rFonts','sz','szCs','color','lang']:rp.remove(e)
    # Use reference available width; rescale table columns and existing figure geometry.
    # Never regenerate/re-encode formulas. Fail on oversized existing equation previews.
    for t in doc.xpath('//w:body//w:tbl',namespaces=NS):
        # Short tables should remain intact. Long tables can repeat headers and flow.
        rows=t.findall(q('tr'))
        if 1<len(rows)<=8 and sum(len(txt(p)) for p in t.xpath('.//w:p',namespaces=NS))<=400:
            for row in rows[:-1]:
                for p in row.xpath('./w:tc/w:p',namespaces=NS):
                    pp=child(p,'pPr')
                    if pp is None:pp=elt('pPr');p.insert(0,pp)
                    set_ordered(pp,elt('keepNext',{'val':'1'}))
        gridcols=t.xpath('./w:tblGrid/w:gridCol',namespaces=NS);total=sum(int(x.get(q('w'),'0')) for x in gridcols)
        if total>width and total>0:
            scale=width/total
            for x in gridcols:x.set(q('w'),str(round(int(x.get(q('w')))*scale)))
            for x in t.xpath('./w:tr/w:tc/w:tcPr/w:tcW[@w:type="dxa"]',namespaces=NS):x.set(q('w'),str(round(int(x.get(q('w')))*scale)))
            tw=t.find('./'+q('tblPr')+'/'+q('tblW'))
            if tw is not None:tw.set(q('type'),'dxa');tw.set(q('w'),str(width))
            resized+=1
    for d in doc.xpath('//w:body//wp:inline',namespaces=NS):
        ext=d.find('{'+WP+'}extent');
        if ext is None:continue
        cx=int(ext.get('cx'));cy=int(ext.get('cy'));maxw=width*635
        if cx>maxw:
            scale=maxw/cx;ext.set('cx',str(round(cx*scale)));ext.set('cy',str(round(cy*scale)))
            for e in d.xpath('.//a:xfrm/a:ext',namespaces=NS):e.set('cx',str(round(int(e.get('cx'))*scale)));e.set('cy',str(round(int(e.get('cy'))*scale)))
            resized+=1
    for sh in doc.xpath('//w:object/v:shape',namespaces=NS):
        m=re.search(r'width:([0-9.]+)pt',sh.get('style',''))
        if m:check(float(m.group(1))*20<=width-400,'An equation is too wide for reference geometry; regenerate with adjusted layout')
    # Retain all other package parts byte-for-byte, including native equation objects.
    updated={'word/document.xml':serial(doc),'word/styles.xml':serial(styles),'word/numbering.xml':serial(num)}
    olddoc=xml(pack['word/document.xml']);invariants={
        'ole_count':len(olddoc.xpath('//o:OLEObject',namespaces=NS)),
        'ole_ids_equal':olddoc.xpath('//o:OLEObject/@ObjectID',namespaces=NS)==doc.xpath('//o:OLEObject/@ObjectID',namespaces=NS),
        'ole_relationships_equal':olddoc.xpath('//o:OLEObject/@r:id',namespaces={**NS,'r':R})==doc.xpath('//o:OLEObject/@r:id',namespaces={**NS,'r':R}),
        'fields_equal':olddoc.xpath('//w:instrText/text()',namespaces=NS)==doc.xpath('//w:instrText/text()',namespaces=NS),
        'bookmarks_equal':olddoc.xpath('//w:bookmarkStart/@w:name',namespaces=NS)==doc.xpath('//w:bookmarkStart/@w:name',namespaces=NS),
        'omml_count':len(doc.xpath('//*[local-name()="oMath" or local-name()="oMathPara"]'))}
    check(all(invariants[k] for k in ['ole_ids_equal','ole_relationships_equal','fields_equal','bookmarks_equal']) and invariants['omml_count']==0,'Structural invariant failed')
    output.parent.mkdir(parents=True,exist_ok=True)
    with staging(output.parent) as td:
        staged=Path(td)/'staged.docx'
        with ZipFile(staged,'w',ZIP_DEFLATED) as z:
            for n,b in pack.items():z.writestr(n,updated.get(n,b))
        reread=package(staged);unchanged=[n for n in pack if n not in updated];check(all(pack[n]==reread[n] for n in unchanged),'Unchanged package part mismatch');staged.replace(output)
    return {'status':'PASS','roles_applied':dict(roles),'native_numbered_headings':heads,'unchanged_package_parts':len(unchanged),'ole_binary_parts':sum(n.startswith('word/embeddings/') for n in unchanged),'changed_parts':list(updated),'invariants':invariants,'resized_tables_or_figures':resized,'page_geometry':geo,'notes':notes,'desktop_word':'NOT_RUN'}

def main():
    p=argparse.ArgumentParser(description=__doc__);sub=p.add_subparsers(dest='cmd',required=True);e=sub.add_parser('extract');e.add_argument('reference',type=Path);e.add_argument('profile',type=Path);a=sub.add_parser('apply');a.add_argument('target',type=Path);a.add_argument('profile',type=Path);a.add_argument('output',type=Path);a.add_argument('--page-mode',choices=['reference','manuscript'],default='manuscript');a.add_argument('--chapter-breaks',action='store_true');a.add_argument('--grid',action='store_true');a.add_argument('--audit',type=Path);args=p.parse_args()
    if args.cmd=='extract':
        prof=extract(args.reference);args.profile.parent.mkdir(parents=True,exist_ok=True);args.profile.write_text(json.dumps(prof,ensure_ascii=False,indent=2),encoding='utf-8');print('Extracted roles:',', '.join(prof['roles']))
    else:
        report=apply(args.target,json.loads(args.profile.read_text(encoding='utf-8')),args.output,args.page_mode,args.chapter_breaks,args.grid)
        if args.audit:args.audit.write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8')
        print(json.dumps(report,ensure_ascii=False,indent=2))
if __name__=='__main__':main()
