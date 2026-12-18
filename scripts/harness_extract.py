"""Opt-in headless dsh adapter. Uses the installed paperfit and dsh CLI tools."""
import argparse
import json
from pathlib import Path
import shutil
import subprocess
import sys
import tempfile

from paperfit import harness_rules, style_extraction as sx


def extract(reference,mode,out,assembly=False,previous=None):
    if out.exists() or out.suffix.lower()!='.json':
        raise ValueError('Choose a new JSON output path')
    cli=shutil.which('dsh')
    if not cli:
        raise ValueError('DSH_NOT_INSTALLED')
    sha=sx.digest(reference.read_bytes())
    ref=sx.Reference(reference)
    packet=harness_rules.packet(ref,sha,mode,assembly,previous)
    with tempfile.TemporaryDirectory() as td:
        run=subprocess.run([str(Path(cli).absolute()),'--profile','headless',
                            '--permission-mode','read-only','--approval-policy','never','-'],
                           cwd=td,input=json.dumps(packet,ensure_ascii=False).encode(),
                           capture_output=True,timeout=600)
    if run.returncode:
        raise ValueError('DSH_MISSING_CREDENTIAL' if b'MISSING_CREDENTIAL' in run.stderr else 'DSH_FAILED')
    result=json.loads(run.stdout)
    if not isinstance(result,dict) or result.get('mode')!=mode:
        raise ValueError('DSH_MODE_MISMATCH')
    if ('structure' in result)!=assembly:
        raise ValueError('DSH_STRUCTURE_MISMATCH')
    parsed=harness_rules.validated(ref,sha,result)
    if not parsed and not assembly:
        raise ValueError('NO_SUPPORTED_RULES')
    if sx.digest(reference.read_bytes())!=sha:
        raise ValueError('TEMPLATE_CHANGED')
    with out.open('x',encoding='utf-8') as stream:
        json.dump(result,stream,ensure_ascii=False,indent=2)
    return sum(map(len,parsed.values()))


def main():
    p=argparse.ArgumentParser(description='Send a template text packet to the configured DeepSeek Harness provider')
    p.add_argument('reference',type=Path)
    p.add_argument('--mode',choices=['plain','hybrid'],default='hybrid')
    p.add_argument('--assembly',action='store_true')
    p.add_argument('--previous',type=Path)
    p.add_argument('--out',required=True,type=Path)
    a=p.parse_args()
    try:
        prior=json.loads(a.previous.read_text(encoding='utf-8-sig')) if a.previous else None
        count=extract(a.reference,a.mode,a.out,a.assembly,prior)
    except (ValueError,OSError,subprocess.SubprocessError) as e:
        print(json.dumps(dict(status='BLOCKED',reason=str(e) if isinstance(e,ValueError) else type(e).__name__)))
        return 1
    print(json.dumps(dict(status='REVIEW_REQUIRED',properties=count)))
    return 0


if __name__=='__main__':
    sys.exit(main())
