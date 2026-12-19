"""Run one authorized hybrid review, then build locally without sending the manuscript."""
import argparse
import subprocess
import json
from pathlib import Path

import harness_extract
from paperfit import rich_fit


def main():
    p=argparse.ArgumentParser(description='Send template evidence only to the configured DSH provider; build locally')
    p.add_argument('reference',type=Path)
    p.add_argument('source',type=Path)
    p.add_argument('--out',type=Path,required=True)
    p.add_argument('--preview',action='store_true')
    p.add_argument('--fields',type=Path)
    p.add_argument('--approved-image',action='append',default=[])
    a=p.parse_args()
    response=a.out.with_suffix('.review.json')
    report=a.out.with_suffix('.audit.json')
    if a.out.suffix.lower()!='.docx' or not a.out.parent.is_dir() or any(
            f.exists() for f in [response,report,a.out]+([a.out.with_suffix('.pdf')] if a.preview else [])):
        p.error('Provide a new DOCX output stem in an existing directory')
    values=json.loads(a.fields.read_text(encoding='utf-8-sig')) if a.fields else {}
    if not isinstance(values,dict) or not all(isinstance(v,str) for v in values.values()):
        p.error('Use a dictionary of plain text fields')
    try:
        harness_extract.extract(a.reference,'hybrid',response,assembly=True)
        review=json.loads(response.read_text(encoding='utf-8'))
        data=rich_fit.build(a.reference,a.source,a.out,review,values,a.approved_image,
                            a.out.with_suffix('.pdf') if a.preview else None)
        with report.open('x',encoding='utf-8') as stream:
            json.dump(data,stream,ensure_ascii=False,indent=2)
        print(json.dumps(dict(status=data['status'],report=str(report)),ensure_ascii=False))
    except (ValueError,OSError,subprocess.SubprocessError) as exc:
        print(json.dumps(dict(status='BLOCKED',reason=str(exc) if isinstance(exc,ValueError) else type(exc).__name__)))
        return 1
    return 0


if __name__=='__main__':
    raise SystemExit(main())
