"""Read-only identity check for a frozen local PaperFit regression snapshot."""
from __future__ import annotations

import argparse
import hashlib
import json
from pathlib import Path, PurePosixPath
import re


def check_snapshot(root, manifest):
    root = Path(root).resolve(strict=True)
    if not root.is_dir():
        raise ValueError('Snapshot root must be a directory')
    data = json.loads(Path(manifest).read_text(encoding='utf-8'))
    files = data.get('files')
    if data.get('schema') != 'paperfit-regression-snapshot/1' or not isinstance(files, dict) or not files:
        raise ValueError('Unsupported or empty snapshot manifest')
    results = []
    for name, expected in sorted(files.items()):
        relative = PurePosixPath(name)
        if (relative.is_absolute() or not relative.parts or '..' in relative.parts or
                '\\' in name or ':' in name or relative.as_posix() != name or
                not isinstance(expected, str) or not re.fullmatch(r'[0-9a-f]{40}', expected)):
            raise ValueError('Unsafe or invalid manifest entry')
        path = root.joinpath(*relative.parts)
        if path.resolve() != path or any(p.is_symlink() for p in [path, *path.parents] if p != root and p.is_relative_to(root)):
            status = 'REDIRECTED'
        elif not path.is_file():
            status = 'MISSING'
        else:
            content = path.read_bytes()
            blob = hashlib.sha1(b'blob ' + str(len(content)).encode('ascii') + b'\0' + content).hexdigest()
            status = 'MATCH' if blob == expected else 'MISMATCH'
        results.append({'path': name, 'status': status})
    expected_tests = {p for p in files if re.fullmatch(r'tests/test_[^/]+\.py', p)}
    tests_dir = root / 'tests'
    extra_tests = [] if tests_dir.is_symlink() or not tests_dir.is_dir() else sorted(
        str(p.relative_to(root).as_posix()) for p in tests_dir.glob('test_*.py')
        if p.relative_to(root).as_posix() not in expected_tests)
    matched = sum(r['status'] == 'MATCH' for r in results)
    return {'status': 'PASS' if matched == len(results) and not extra_tests else 'BLOCKED',
            'baseline_commit': data.get('baseline_commit'), 'expected_cases': data.get('expected_cases'),
            'matched': matched, 'required': len(results),
            'issues': [r for r in results if r['status'] != 'MATCH'], 'extra_test_files': extra_tests,
            'scope': 'listed file identity only; not executed tests, whole-history privacy or release certification'}


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--root', type=Path, default=Path(__file__).resolve().parents[1])
    parser.add_argument('--manifest', type=Path, required=True)
    args = parser.parse_args(argv)
    try:
        result = check_snapshot(args.root, args.manifest)
    except (OSError, ValueError, TypeError) as exc:
        result = {'status': 'BLOCKED', 'detail': str(exc)[:300]}
    print(json.dumps(result, ensure_ascii=True, indent=2))
    return int(result['status'] != 'PASS')


if __name__ == '__main__':
    raise SystemExit(main())
