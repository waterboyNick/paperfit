"""Assemble an offline private bundle from reviewed wheels and local sample copies.
Use outside the repository. Never commit the resulting local artifacts.
"""
import argparse
import hashlib
import json
from pathlib import Path
import zipfile
SOURCE=Path(__file__).resolve().parents[1]


def build(local,out):
    local=local.resolve(strict=True)
    if local.is_relative_to(SOURCE) or out.resolve().is_relative_to(SOURCE):
        raise ValueError('Use private directories outside the repository')
    names=['sample.json','input/Hebei.docx','input/Sichuan.docx','Install.cmd','Rollback.cmd',
           '使用说明.txt','新会话验收.txt']
    parts={n:local/n for n in names}
    for wheel in sorted((local/'wheels').glob('*.whl')):
        parts['wheels/'+wheel.name]=wheel
    if len(parts)!=len(names)+5:
        raise ValueError('Expected PaperFit and four pinned runtime wheels')
    for name in ('install','maintenance','desktop_setup'):
        parts['scripts/'+name+'.py']=SOURCE/'scripts'/(name+'.py')
    for name in ('desktop','word_watch'):
        parts['scripts/'+name+'.py']=SOURCE/'src/paperfit'/(name+'.py')
    for name in ('THESIS','INPUT','REFORMAT','TEMPLATE_DIAGNOSIS'):
        parts['docs/'+name+'.md']=SOURCE/'docs'/(name+'.md')
    manifest={}
    with zipfile.ZipFile(out,'x',zipfile.ZIP_DEFLATED) as z:
        for name,path in parts.items():
            data=path.read_bytes()
            manifest[name]=hashlib.sha256(data).hexdigest()
            z.writestr(name,data)
        z.writestr('manifest.json',json.dumps(manifest,indent=2))
    with zipfile.ZipFile(out) as z:
        if z.testzip() is not None:raise ValueError('ZIP verification failed')
    return hashlib.sha256(out.read_bytes()).hexdigest()


if __name__=='__main__':
    parser=argparse.ArgumentParser()
    parser.add_argument('local',type=Path)
    parser.add_argument('out',type=Path)
    args=parser.parse_args()
    print(build(args.local,args.out))
