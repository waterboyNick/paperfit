"""Offline research harness. Use only synthetic/upstream test corpora.
Do not enable the experimental renderer for user documents.
"""
from __future__ import annotations
import argparse, base64, hashlib, io, json, os, statistics, subprocess, sys, time
from pathlib import Path
from PIL import Image, ImageChops

HERE=Path(__file__).resolve().parent

def corpus(path):
    if path.suffix=='.json':
        return json.loads(path.read_text(encoding='utf-8'))
    return [dict(id=i,family=f,status=s,inline=b=='1',latex=x) for i,f,s,b,x in
            (line.split('\t',4) for line in path.read_text(encoding='utf-8').splitlines())]

def crop_png(raw):
    with Image.open(io.BytesIO(raw),formats=['PNG']) as im:
        if im.width*im.height>16000000:raise ValueError('oversize')
        rgb=im.convert('RGB')
        box=ImageChops.difference(rgb,Image.new('RGB',rgb.size,'white')).getbbox()
        if not box:raise ValueError('blank preview')
        rgb=rgb.crop(box); out=Image.new('RGB',(rgb.width+8,rgb.height+8),'white');out.paste(rgb,(4,4))
        b=io.BytesIO();out.save(b,format='PNG');return b.getvalue(),out.size

def baseline_worker(request,output):
    # Research-only measurement of the pinned official renderer, never patched.
    from academic_mathtype import __version__
    from academic_mathtype.document import _preview
    import shutil
    assert __version__=='1.1.0'
    backend='tex' if shutil.which('latex') and shutil.which('dvipng') else 'mathtext'
    cases=json.loads(Path(request).read_text(encoding='utf-8'));out=Path(output);out.mkdir()
    rows=[];start=time.perf_counter()
    for c in cases:
        t=time.perf_counter()
        try:
            png,size=_preview(c['latex'],c['inline']);(out/(c['id']+'.png')).write_bytes(png)
            rows.append(dict(id=c['id'],status='PASS',ms=(time.perf_counter()-t)*1000,pixels=list(size),sha256=hashlib.sha256(png).hexdigest()))
        except Exception as e:
            rows.append(dict(id=c['id'],status='BLOCKED',ms=(time.perf_counter()-t)*1000,detail=str(e)[:300]))
    (out/'report.json').write_text(json.dumps(dict(backend=backend,elapsed_ms=(time.perf_counter()-start)*1000,rows=rows),indent=2),encoding='utf-8')

def main():
    p=argparse.ArgumentParser();p.add_argument('--corpus',type=Path,action='append',default=[]);p.add_argument('--node-modules',type=Path,required=True);p.add_argument('--out',type=Path,required=True);a=p.parse_args()
    from academic_mathtype import compile_latex, pack_ole, __version__
    if __version__!='1.1.0':raise ValueError('Require verified upstream 1.1.0')
    paths=[*a.corpus,HERE/'cases_extra.json'];cases=[x for path in paths for x in corpus(path)]
    if len(cases)>300:raise ValueError('Bounded research corpus only')
    import re
    if len({c['id'] for c in cases})!=len(cases) or any(not re.fullmatch(r'[A-Za-z0-9_-]{1,60}',c['id']) for c in cases):raise ValueError('Invalid corpus identifiers')
    a.out.mkdir(); accepted=[];gate=[]
    for c in cases:
        try:
            body=compile_latex(c['latex']);native=pack_ole(body,inline=bool(c.get('inline')))
        except ValueError as e:
            if c.get('status')!='reject':raise RuntimeError('Unexpected native rejection: '+c['id']) from e
            gate.append(dict(id=c['id'],family=c.get('family','notation'),expected='reject' if c.get('status')=='reject' else 'accept',status='REJECTED',detail=str(e)[:300]));continue
        if c.get('status')=='reject':raise ValueError('Native rejection gate unexpectedly accepted '+c['id'])
        accepted.append({**c,'inline':bool(c.get('inline'))});gate.append(dict(id=c['id'],family=c.get('family','notation'),expected='accept',status='ACCEPTED',mtef_bytes=len(body),mtef_sha256=hashlib.sha256(body).hexdigest(),ole_sha256=hashlib.sha256(native).hexdigest()))
    req=a.out/'accepted.json';req.write_text(json.dumps(accepted,ensure_ascii=False),encoding='utf-8')
    env=os.environ.copy();env['MPLBACKEND']='Agg'; cache=a.out/'cache';cache.mkdir();env['MPLCONFIGDIR']=str(cache.resolve())
    empty=a.out/'empty-bin';empty.mkdir()
    baselines={}
    for kind in ('tex','mathtext'):
        subenv=env.copy()
        if kind=='mathtext':subenv['PATH']=str(empty.resolve())
        subprocess.run([sys.executable,str(Path(__file__).resolve()),'_worker',str(req),str(a.out/kind)],env=subenv,check=True,timeout=900)
        r=json.loads((a.out/kind/'report.json').read_text(encoding='utf-8'))
        if r['backend']!=kind:raise RuntimeError('Baseline actual backend differs: '+kind)
        baselines[kind]=r
    node=__import__('shutil').which('node')
    if not node:raise RuntimeError('Node executable unavailable')
    t=time.perf_counter(); res=subprocess.run([node,str(HERE/'mathjax_probe.cjs'),str(a.node_modules)],input=req.read_bytes(),capture_output=True,check=True,timeout=120);wall=(time.perf_counter()-t)*1000
    mj=json.loads(res.stdout);mj['wall_ms']=wall; folder=a.out/'mathjax';folder.mkdir()
    for row in mj['rows']:
        if row['status']=='PASS':
            png,size=crop_png(base64.b64decode(row.pop('png'),validate=True));(folder/(row['id']+'.png')).write_bytes(png)
            row.update(pixels=list(size),sha256=hashlib.sha256(png).hexdigest())
    baselines['mathjax']=mj
    summary={}
    for k,r in baselines.items():
        ok=[x for x in r['rows'] if x['status']=='PASS']
        summary[k]=dict(passed=len(ok),failed=len(r['rows'])-len(ok),elapsed_s=round(r['elapsed_ms']/1000,3),median_ms=round(statistics.median(x['ms'] for x in ok),2) if ok else None,failed_ids=[x['id'] for x in r['rows'] if x['status']!='PASS'])
    report=dict(status='RESEARCH_ONLY',input_hashes={p.name:hashlib.sha256(p.read_bytes()).hexdigest() for p in paths},native_gate=gate,summary=summary,backends=baselines,desktop='NOT_RUN',visual_equivalence='NOT_PROVEN')
    (a.out/'report.json').write_text(json.dumps(report,indent=2),encoding='utf-8')
    print(json.dumps(summary,indent=2))

if __name__=='__main__':
    if len(sys.argv)>1 and sys.argv[1]=='_worker':baseline_worker(*sys.argv[2:])
    else:main()
