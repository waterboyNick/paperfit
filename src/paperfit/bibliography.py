"""Local Pandoc citeproc adapter; never send manuscript text to a remote service.
Supports bracket-number, first-appearance CSL styles and preserves reference emphasis.
"""
from __future__ import annotations
import copy, hashlib, json, re, shutil, subprocess, unicodedata
from pathlib import Path
from .runtime import staging
from lxml import etree
from .citation_keys import citation_keys, cluster_key, validate_rendered_cluster

HERE=Path(__file__).resolve().parent
CSL_NS='{http://purl.org/net/xbiblio/csl}'
REGISTERED_STYLES={
    'gbt7714-2015': 'd9cd04f94bc21a99dc320d0a2230d5a1fb47e3634c17c5820cf975c40db3c0c7',
    'gbt7714-2025': '3b5ab6249ce23b57954c9a4a67e0df422d8759b0573cae7e7de2f2ef94895faf',
}

def registered_style(name):
    ensure(name in REGISTERED_STYLES,'Unsupported named citation style')
    year=name.rsplit('-',1)[1]
    p=HERE/'styles'/f'china-national-standard-gb-t-7714-{year}-numeric.csl'
    ensure(p.is_file() and digest(p)==REGISTERED_STYLES[name], 'Registered CSL asset missing or changed: '+name)
    return p

ID=re.compile(r'^[A-Za-z][A-Za-z0-9_]{0,36}$')
DOI=re.compile(r'^10\.\d{4,9}/\S+$',re.I)

def ensure(ok,msg):
    if not ok: raise ValueError(msg)

def digest(p):return hashlib.sha256(Path(p).read_bytes()).hexdigest()
def norm(s):return ''.join(c for c in unicodedata.normalize('NFKC',str(s)).casefold() if c.isalnum())
def normalize_doi(s):return re.sub(r'^(?:https?://(?:dx\.)?doi\.org/|doi:\s*)','',str(s).strip(),flags=re.I).lower()

def pandoc(args, data=None):
    ensure(shutil.which('pandoc'),'Pandoc is required for CSL processing')
    p=subprocess.run(['pandoc',*args],input=data,capture_output=True,text=True,encoding='utf-8',timeout=60)
    ensure(p.returncode==0,'Pandoc failed: '+p.stderr[-3000:]);ensure('[WARNING]' not in p.stderr,'Pandoc warning: '+p.stderr[-3000:]);return p.stdout

def read_metadata(path):
    path=Path(path);ensure(path.is_file() and path.stat().st_size<=8_000_000,'Missing or oversized bibliography')
    if path.suffix.lower()=='.json':r=json.loads(path.read_text(encoding='utf-8'))
    elif path.suffix.lower()=='.bib':r=json.loads(pandoc(['-f','biblatex','-t','csljson'],path.read_text(encoding='utf-8')))
    else:raise ValueError('Use CSL JSON or BibTeX (.bib)')
    ensure(isinstance(r,list) and r,'Expected nonempty bibliography list');keys=set();dois=set();titles=set()
    for x in r:
        ensure(isinstance(x,dict),'Invalid bibliographic record');k=x.get('id');ensure(isinstance(k,str) and ID.fullmatch(k) and k not in keys,'Invalid or duplicate reference key: '+str(k));keys.add(k)
        ensure(x.get('title') and x.get('type') and isinstance(x.get('author'),list) and x['author'],'Title, type and author required: '+k)
        year=x.get('issued',{}).get('date-parts',[]);ensure(year and year[0] and isinstance(year[0][0],int),'Publication year required: '+k)
        a=x['author'][0];identity=(norm(x['title']),norm(a.get('family',a.get('literal',''))),year[0][0]);ensure(identity not in titles,'Potential duplicate title/author/year: '+k);titles.add(identity)
        if x.get('DOI'):
            d=normalize_doi(x['DOI']);ensure(DOI.fullmatch(d) and d not in dois,'Invalid or duplicate DOI: '+k);dois.add(d);x['DOI']=d
    return r

def citation_groups(spec):
    groups=[]
    def visit(ss):
        if isinstance(ss,list):
            for x in ss:
                if isinstance(x,dict) and 'cite' in x:
                    groups.append(citation_keys(x['cite']))
    for b in spec.get('blocks',[]):
        if b['type']=='paragraph':visit(b['content'])
        elif b['type']=='table':
            for row in b['rows']:
                for cell in row:visit(cell)
    return groups

def citation_order(spec):
    return list(dict.fromkeys(k for group in citation_groups(spec) for k in group))

def inline_runs(nodes,styles=()):
    """Convert citeproc inline AST to text with explicit, limited emphasis."""
    out=[]
    def add(t,flags):
        if t:out.append({'text':t,**{x:True for x in flags}})
    for n in nodes:
        t,c=n['t'],n.get('c')
        if t=='Str':add(c,styles)
        elif t in ('Space','SoftBreak','LineBreak'):add(' ',styles)
        elif t in ('Emph','Strong','SmallCaps','Superscript','Subscript'):
            f={'Emph':'italic','Strong':'bold','SmallCaps':'small_caps','Superscript':'superscript','Subscript':'subscript'}[t];out.extend(inline_runs(c,(*styles,f)))
        elif t=='Quoted':
            q='“' if c[0]['t']=='DoubleQuote' else '‘';add(q,styles);out.extend(inline_runs(c[1],styles));add('”' if q=='“' else '’',styles)
        elif t in ('Span','Link'):out.extend(inline_runs(c[1],styles))
        elif t=='Code':add(c[1],styles)
        else:raise ValueError('Unsupported bibliography markup: '+t)
    return out

def flatten_blocks(blocks):
    out=[]
    for b in blocks:
        t,c=b['t'],b.get('c')
        if t in ('Plain','Para'):
            if out:out.append({'text':' '})
            out.extend(inline_runs(c))
        elif t=='Div':
            if out:out.append({'text':' '})
            out.extend(flatten_blocks(c[1]))
        else:raise ValueError('Unsupported bibliography block: '+t)
    return out

def strip_prefix(runs,num):
    s=''.join(x['text'] for x in runs);m=re.match(r'^\s*\['+str(num)+r'\]\s*',s)
    ensure(m is not None,'CSL bibliography label/order incompatible: '+s[:90]);remain=m.end();out=[]
    for run in runs:
        text=run['text'];n=min(remain,len(text));remain-=n
        if text[n:]:out.append({**run,'text':text[n:]})
    ensure(out,'Empty rendered reference');return out

def prepare(spec,metadata,style):
    """Format user-supplied metadata locally, without asserting its authenticity."""
    rows=read_metadata(metadata);by={x['id']:x for x in rows};order=citation_order(spec)
    ensure(order,'No citations in manuscript');ensure(not spec.get('references'),'Use one bibliography source; remove manually formatted references')
    ensure(set(order)<=set(by),'Missing metadata: '+str(sorted(set(order)-set(by))))
    rows=[by[k] for k in order]
    style=Path(style).resolve();ensure(style.is_file() and style.stat().st_size<=1_000_000,'Trusted local CSL style required')
    root=etree.fromstring(style.read_bytes(),parser=etree.XMLParser(resolve_entities=False,no_network=True));ensure(root.tag=='{http://purl.org/net/xbiblio/csl}style','Not a CSL style')
    ensure(root.find(CSL_NS+'citation') is not None and root.find(CSL_NS+'bibliography') is not None,
           'Use a self-contained independent CSL style with citation and bibliography rules')
    ensure(not root.getroottree().docinfo.doctype and not any(x.get('rel')=='independent-parent' for x in root.findall(CSL_NS+'info/'+CSL_NS+'link')),
           'Dependent CSL styles and document type declarations are not supported')
    render_rows=rows
    groups=citation_groups(spec)
    # Minimal synthetic document containing citation keys only. No manuscript text or formula conversion.
    with staging() as td:
        bp=Path(td)/'refs.json';bp.write_text(json.dumps(render_rows,ensure_ascii=False),encoding='utf-8')
        # The first singleton pass fixes numbering; the second renders real groups.
        probes=[(k,) for k in order]+groups
        md='\n\n'.join('['+'; '.join('@'+k for k in g)+']' for g in probes)+'\n'
        ast=json.loads(pandoc(['-f','markdown','-t','json','--citeproc','--bibliography',str(bp),'--csl',str(style)],md))
    bib=None;citations=[];citation_positions=[]
    for b in ast['blocks']:
        if b['t']=='Div' and b['c'][0][0]=='refs':bib=b['c'][1]
        elif b['t']=='Para':
            n=b['c'];ensure(len(n)==1 and n[0]['t']=='Cite','Unexpected CSL citation structure')
            runs=inline_runs(n[0]['c'][1]);ensure(runs,'Empty citation')
            ensure(all(set(r)<= {'text','superscript'} for r in runs),'Unsupported numeric citation typography')
            positions={r.get('superscript',False) for r in runs}
            ensure(len(positions)==1,'Mixed superscript/baseline citation is unsupported')
            citation_positions.append(positions.pop());citations.append(''.join(r['text'] for r in runs))
    ensure(len(citations)==len(probes) and citations[:len(order)]==[f'[{i}]' for i in range(1,len(order)+1)],'Only first-appearance [n] CSL styles are currently supported')
    ensure(len(set(citation_positions))==1,'Inconsistent citation typography')
    numbers={k:i for i,k in enumerate(order,1)}
    rendered={}
    for group,value in zip(groups,citations[len(order):],strict=True):
        key=cluster_key(list(group));value=validate_rendered_cluster(value,[numbers[k] for k in group])
        ensure(key not in rendered or rendered[key]==value,'Inconsistent citation cluster rendering')
        rendered[key]=value
    ensure(bib is not None and len(bib)==len(order),'Bibliography length mismatch')
    refs=[]
    for num,(key,b) in enumerate(zip(order,bib),1):
        ensure(b['t']=='Div' and b['c'][0][0]=='ref-'+key,'Bibliography order mismatch: '+key)
        runs=strip_prefix(flatten_blocks(b['c'][1]),num);refs.append({'id':key,'text':''.join(x['text'] for x in runs),'runs':runs})
    result=copy.deepcopy(spec);result['references']=refs;result['citation_renderings']=rendered;result['citation_superscript']=citation_positions[0]
    return result,{'status':'PASS','entries':len(refs),'first_appearance':order,'citation_groups':len(groups),'rendered_groups':rendered,'citation_superscript':citation_positions[0],'metadata_sha256':digest(metadata),'style_sha256':digest(style),'style_id':root.findtext('{http://purl.org/net/biblio/csl}info/{http://purl.org/net/biblio/csl}id') or root.findtext('{http://purl.org/net/xbiblio/csl}info/{http://purl.org/net/xbiblio/csl}id'),'metadata_verification':'USER_SUPPLIED; formatting only; no authenticity or claim verification','pandoc':pandoc(['--version']).splitlines()[0]}

