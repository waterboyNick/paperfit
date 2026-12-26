"""Installed entry point. Read a data-only binding next to the trusted venv."""
import ctypes
import json
import os
from pathlib import Path
import sys


def integrity():
    if sys.platform != 'win32':
        return None
    from ctypes import wintypes as w
    api=ctypes.WinDLL('advapi32',use_last_error=True)
    kernel=ctypes.WinDLL('kernel32',use_last_error=True)
    token=w.HANDLE()
    if not api.OpenProcessToken(w.HANDLE(-1),8,ctypes.byref(token)):
        raise ctypes.WinError(ctypes.get_last_error())
    try:
        count=w.DWORD()
        api.GetTokenInformation(token,25,None,0,ctypes.byref(count))
        if not 0<count.value<65536:
            raise ctypes.WinError(ctypes.get_last_error())
        buf=ctypes.create_string_buffer(count.value)
        if not api.GetTokenInformation(token,25,buf,count,ctypes.byref(count)):
            raise ctypes.WinError(ctypes.get_last_error())
        sid=ctypes.c_void_p.from_buffer(buf)
        api.GetSidSubAuthorityCount.restype=ctypes.POINTER(ctypes.c_ubyte)
        api.GetSidSubAuthority.restype=ctypes.POINTER(w.DWORD)
        n=api.GetSidSubAuthorityCount(sid)[0]
        return api.GetSidSubAuthority(sid,n-1)[0]
    finally:
        kernel.CloseHandle(token)


def main():
    if not sys.flags.isolated or sys.prefix==sys.base_prefix:
        raise ValueError('Isolated installed runtime required')
    root=Path(sys.prefix)
    binding=json.loads((root/'binding.json').read_text(encoding='utf-8'))
    ws=Path(binding['workspace'])
    if not ws.is_absolute() or ws.resolve(strict=True)!=ws or root.is_relative_to(ws):
        raise ValueError('Workspace binding changed')
    state=ws/'.paperfit'
    for key,name in [('PAPERFIT_HOME','home'),('PAPERFIT_WORK_DIR','work'),('PAPERFIT_CACHE_DIR','cache')]:
        path=state/name
        if path.resolve(strict=True)!=path or not path.is_dir():
            raise ValueError('Workspace data directory redirected')
        os.environ[key]=str(path)
    if sys.argv[1:]==['desktop-status']:
        rid=integrity()
        available = rid is None or 8192 <= rid < 12288
        print(json.dumps(dict(status='PASS' if available else 'DEFERRED',
                              desktop_word='AVAILABLE' if available else 'DEFERRED',
                              code=None if available else 'NORMAL_USER_SESSION_REQUIRED',
                              integrity_rid=rid,
                              required=False)))
        return 0
    if sys.argv[1:]==['desktop-check'] or sys.argv[1:2] in (['word-probe'],['word-finalize']):
        rid=integrity()
        if rid is not None and not 8192<=rid<12288:
            print(json.dumps(dict(status='BLOCKED',code='NORMAL_USER_SESSION_REQUIRED',integrity_rid=rid)))
            return 1
        if sys.argv[1:]==['desktop-check']:
            from .word_desktop import _worker_env
            _worker_env('probe',root/'unused.docx',root/'unused.jsonl')
            print(json.dumps(dict(status='PASS',integrity_rid=rid,temp_probe='PASS',python=sys.executable)))
            return 0
    from .cli import main as cli
    return cli()


if __name__=='__main__':
    try:
        sys.exit(main())
    except Exception as exc:
        print(json.dumps(dict(status='BLOCKED',code='DESKTOP_ENTRY_FAILED',message=str(exc))))
        sys.exit(1)
