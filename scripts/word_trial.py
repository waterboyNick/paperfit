"""Run just this source tree's Word probe with an existing PaperFit Python."""
import argparse
import json
from pathlib import Path
import sys


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--workspace', type=Path, required=True)
    parser.add_argument('--confirm-idle', action='store_true')
    args = parser.parse_args()
    sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
    from paperfit import __version__, word_desktop
    try:
        result = word_desktop.run('probe', workspace=args.workspace, confirm_idle=args.confirm_idle)
    except Exception as exc:
        result = dict(status='BLOCKED', phase='trial', message=str(exc))
    result.update(source_version=__version__, installation='NOT_RUN')
    print(json.dumps(result, ensure_ascii=True, indent=2))
    return int(result.get('status') != 'PASS')


if __name__ == '__main__':
    raise SystemExit(main())
