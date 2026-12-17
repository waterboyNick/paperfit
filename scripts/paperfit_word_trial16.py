"""Standalone desktop probe. Run manually in the desktop session with base Python -I.
No PaperFit imports, third-party packages, supplied documents or install actions.
"""
import argparse
import hashlib
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys
import time
import uuid
from xml.etree import ElementTree
from zipfile import ZipFile
import ctypes as c
from ctypes import wintypes as w


def inventory():
    kernel = c.WinDLL('kernel32', use_last_error=True)
    user = c.WinDLL('user32', use_last_error=True)
    class Entry(c.Structure):
        _fields_ = [('size', w.DWORD), ('usage', w.DWORD), ('pid', w.DWORD),
                    ('heap', c.c_size_t), ('module', w.DWORD), ('threads', w.DWORD),
                    ('parent', w.DWORD), ('priority', w.LONG), ('flags', w.DWORD),
                    ('exe', w.WCHAR * 260)]
    kernel.CreateToolhelp32Snapshot.restype = w.HANDLE
    snap = kernel.CreateToolhelp32Snapshot(2, 0)
    if snap == w.HANDLE(-1).value:
        raise c.WinError(c.get_last_error())
    pids = set()
    try:
        entry = Entry()
        entry.size = c.sizeof(entry)
        for call in (kernel.Process32FirstW, kernel.Process32NextW):
            call.argtypes = (w.HANDLE, c.POINTER(Entry))
        ok = kernel.Process32FirstW(snap, c.byref(entry))
        while ok:
            if entry.exe.lower() == 'winword.exe':
                pids.add(entry.pid)
            ok = kernel.Process32NextW(snap, c.byref(entry))
        if c.get_last_error() != 18:
            raise c.WinError(c.get_last_error())
    finally:
        kernel.CloseHandle(w.HANDLE(snap))
    dialogs = set()
    if pids:
        @c.WINFUNCTYPE(w.BOOL, w.HWND, w.LPARAM)
        def visit(hwnd, unused):
            pid = w.DWORD()
            user.GetWindowThreadProcessId(w.HWND(hwnd), c.byref(pid))
            if pid.value in pids and user.IsWindowVisible(w.HWND(hwnd)):
                name = c.create_unicode_buffer(100)
                user.GetClassNameW(w.HWND(hwnd), name, len(name))
                if name.value == '#32770':
                    dialogs.add(pid.value)
            return True
        if not user.EnumWindows(visit, 0):
            raise c.WinError(c.get_last_error())
    return sorted(pids), sorted(dialogs)
SCRIPT = r'''
$Mode = $env:PF_WORD_MODE
$Docx = $env:PF_WORD_DOCX
$context = @{session_id=[System.Diagnostics.Process]::GetCurrentProcess().SessionId;user_interactive=[Environment]::UserInteractive;worker_64bit=[Environment]::Is64BitProcess;apartment=[System.Threading.Thread]::CurrentThread.GetApartmentState().ToString();temp=$env:TEMP}
function Write-WordEvent([string]$Step, $Primary=$null) {
    $script:phase = $Step
    $line = @{phase=$Step;host_context=$context;primary=$Primary} | ConvertTo-Json -Depth 5 -Compress
    [IO.File]::AppendAllText($env:PF_WORD_EVENTS, $line + [Environment]::NewLine, [Text.UTF8Encoding]::new($false))
}
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
Write-WordEvent 'idle-check'
$app = $null; $doc = $null; $security = $null; $result = $null; $owned = $false
try {
    if (Get-Process -Name WINWORD -ErrorAction SilentlyContinue) {
        throw 'Word is already running. Close it yourself before this opt-in automation.'
    }
    Write-WordEvent 'activate'
    $app = New-Object -ComObject Word.Application
    if ($app.Documents.Count -ne 0) { throw 'Unexpected open document; refusing to automate.' }
    $owned = $true
    Write-WordEvent 'configure-instance'
    $security = $app.AutomationSecurity
    $app.AutomationSecurity = 3
    $app.DisplayAlerts = 0
    $version = [string]$app.Version
    if ($Mode -eq 'probe') {
        Write-WordEvent 'new-document'
        $doc = $app.Documents.Add()
        $doc.Content.Text = 'PaperFit Word desktop probe'
        Write-WordEvent 'save'
        $doc.SaveAs2($Docx, 12, $false, [Type]::Missing, $false)
        Write-WordEvent 'close'
        $doc.Close(0); $doc = $null
        Write-WordEvent 'reopen'
        $doc = $app.Documents.Open($Docx, $false, $true, $false)
        if (!$doc.Content.Text.Contains('PaperFit Word desktop probe')) { throw 'Probe text roundtrip mismatch' }
        $pageCount = $doc.ComputeStatistics(2)
        $tocCount = 0
    } else { throw 'Unsupported mode' }
    $result = @{status='PASS';phase='reopen';word_version=$version;pages=$pageCount;toc_count=$tocCount;save_reopen='PASS'}
} catch {
    $result = @{status='BLOCKED';phase=$phase;code='WORD_COM_FAILED';hresult=('0x{0:X8}' -f $_.Exception.HResult);message=$_.Exception.Message}
} finally {
    try { Write-WordEvent 'cleanup' $result } catch { $result.telemetry_error = $_.Exception.Message }
    $errors = @()
    $steps = @()
    if ($null -ne $doc) {
        try {
            $doc.Close(0)
            $steps += 'document-close'
        } catch { $errors += @{step='document-close';message=$_.Exception.Message} }
    }
    if ($owned) {
        try {
            if ($null -ne $security) {
                $app.AutomationSecurity = $security
                $steps += 'restore-security'
            }
        } catch { $errors += @{step='restore-security';message=$_.Exception.Message} }
        $cleanupStep = 'count-documents'
        try {
            $remaining = $app.Documents.Count
            if ($remaining -eq 0) {
                $cleanupStep = 'application-quit'
                $noSave = 0
                $app.Quit([ref]$noSave)
                $steps += 'application-quit'
            } else {
                $errors += @{step=$cleanupStep;message="Open documents: $remaining. Word was left running."}
            }
        } catch { $errors += @{step=$cleanupStep;message=$_.Exception.Message} }
    }
    if ($errors.Count -gt 0) {
        if ($result.status -eq 'PASS') {
            $result = @{status='BLOCKED';phase='cleanup';code='WORD_CLEANUP_FAILED';operation=$result}
        }
        $result.cleanup_errors = $errors
    }
    $result.cleanup_steps = $steps
}
$result.host_context = $context
$result | ConvertTo-Json -Depth 4 -Compress
'''

def blocked(code, phase, **extra):
    return dict(status='BLOCKED', code=code, phase=phase, **extra)


def _watch(proc, events, timeout, mode, clock=time.monotonic, sleep=time.sleep):
    start = since = clock()
    phase, history, context, primary = 'worker', [], {}, None
    offset = 0
    reason = None
    last_dialog = None
    dialog_since = start
    limits = {'worker':10, 'idle-check':5, 'activate':15, 'configure-instance':8,
              'new-document':12, 'close':10, 'cleanup':10}
    while True:
        now = clock()
        if events.exists():
            with events.open('rb') as f:
                f.seek(offset)
                for line in f:
                    if not line.endswith(b'\n'):
                        break
                    event = json.loads(line.decode('utf-8-sig'))
                    offset += len(line)
                    phase, since = event['phase'], now
                    history.append(dict(phase=phase, elapsed_ms=round(1000*(now-start))))
                    context = event['host_context']
                    context.pop('temp', None)
                    primary = event.get('primary')
        if proc.poll() is not None:
            break
        pids, dialogs = inventory()
        if dialogs != last_dialog:
            last_dialog, dialog_since = dialogs, now
        reason = None
        if dialogs and now-dialog_since >= 1:
            reason = 'WORD_DIALOG'
        elif now-start >= timeout or now-since >= limits.get(phase, 15 if mode=='probe' else 45):
            reason = 'WORD_TIMEOUT'
        if reason:
            # Only stop the child PowerShell worker. No window messages or Word termination.
            proc.kill()
            proc.wait(timeout=3)
            result = blocked(reason,phase,dialog_pids=dialogs,
                             message='请查看 Word 弹窗并自行关闭。未终止 Word，勿自动重试。')
            if primary and primary.get('status')=='BLOCKED':
                result = dict(primary, cleanup_failure=result)
            break
        sleep(.2)
    if not reason:
        try:
            data = (events.parent/'stdout').read_text(encoding='utf-8-sig').strip().splitlines()
            result = json.loads(data[-1])
            if not isinstance(result,dict) or result.get('status') not in ('PASS','BLOCKED') or proc.returncode:
                raise ValueError()
        except (ValueError,IndexError,OSError):
            result = blocked('WORD_WORKER_FAILED',phase,returncode=proc.returncode,
                             message=(events.parent/'stderr').read_bytes()[-1500:].decode('utf8','replace'))
    pids, dialogs = inventory()
    if result.get('status')=='PASS' and pids:
        for _ in range(10):
            sleep(.2)
            pids, dialogs = inventory()
            if not pids:
                break
        if pids:
            result = blocked('WORD_STILL_RUNNING','cleanup',operation=result)
    result.setdefault('host_context',context)
    result.update(phases=history,elapsed_ms=round(1000*(clock()-start)),
                  observed_word_pids=pids, remaining_dialog_pids=dialogs,
                  temp_probe='PASS', policy_override=False, automatic_retries=0)
    return result


def check_temp(folder, report):
    path = folder / ('pf-' + uuid.uuid4().hex + '.tmp')
    created = False
    try:
        report['temp_step'] = 'create'
        with path.open('xb') as stream:
            created = True
            report['temp_step'] = 'write'
            stream.write(b'PaperFit')
        report['temp_step'] = 'read'
        if path.read_bytes() != b'PaperFit':
            raise OSError('Temp data mismatch')
        report['temp_step'] = 'rename'
        path = path.rename(path.with_suffix('.check'))
        report['temp_step'] = 'delete'
        path.unlink()
        created = False
        report['temp_probe'] = 'PASS'
    finally:
        if created and report['temp_step'] != 'delete':
            try:
                path.unlink()
            except OSError as exc:
                report['marker_cleanup_error'] = str(exc)


def worker(folder, temp):
    exe = Path(os.environ['SystemRoot'])/'System32'/'WindowsPowerShell'/'v1.0'/'powershell.exe'
    if not exe.is_file():
        return blocked('POWERSHELL_MISSING','host')
    events = folder/'events.jsonl'
    env = dict(os.environ, TEMP=str(temp), TMP=str(temp), TMPDIR=str(temp),
               PF_WORD_MODE='probe', PF_WORD_DOCX=str(folder/'probe.docx'),
               PF_WORD_EVENTS=str(events))
    args = [str(exe),'-NoProfile','-NoLogo','-NonInteractive','-STA','-Command',SCRIPT]
    with (folder/'stdout').open('wb') as out, (folder/'stderr').open('wb') as err:
        proc = subprocess.Popen(args, env=env, stdin=subprocess.DEVNULL, stdout=out, stderr=err)
        try:
            return _watch(proc, events, 35, 'probe')
        finally:
            if proc.poll() is None:
                proc.kill()
                proc.wait(timeout=3)


def verify(folder, result):
    if result.get('save_reopen') != 'PASS' or result.get('pages') != 1:
        raise ValueError('Incomplete Word roundtrip')
    with ZipFile(folder/'probe.docx') as z:
        if z.testzip() is not None:
            raise ValueError('Bad DOCX CRC')
        root = ElementTree.fromstring(z.read('word/document.xml'))
        text = ''.join(n.text or '' for n in root.iter('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t'))
        if text != 'PaperFit Word desktop probe':
            raise ValueError('Saved marker mismatch')


def trial(temp, report):
    report['phase'] = 'idle-check'
    pids, dialogs = inventory()
    report.update(pre_word_pids=pids, pre_dialog_pids=dialogs)
    if pids:
        report.update(code='WORD_ALREADY_RUNNING')
        return
    report.update(phase='temp-check', temp_probe='BLOCKED')
    if not temp.is_absolute() or not temp.is_dir():
        raise OSError('User Temp unavailable')
    check_temp(temp, report)
    report['phase'] = 'stage'
    folder = temp/('pf16-'+uuid.uuid4().hex)
    folder.mkdir()
    try:
        report.update(phase='worker', worker_attempts=1)
        result = worker(folder, temp)
        report['worker'] = result
        if result.get('status') != 'PASS':
            report.update(phase=result.get('phase','worker'),code=result.get('code','WORKER_FAILED'))
            return
        report['phase'] = 'verify'
        verify(folder, result)
        report.update(status='PASS', phase='verified', docx_marker='PASS')
    finally:
        try:
            shutil.rmtree(folder)
            report['staging_cleanup'] = 'PASS'
        except OSError as exc:
            report['staging_cleanup'] = str(exc)
            if report.get('status') == 'PASS':
                report.update(status='BLOCKED',phase='cleanup',code='STAGING_CLEANUP_FAILED')


def run(confirmed):
    start = time.monotonic()
    report = dict(status='BLOCKED', phase='host', source_version='dev16.1-trial',
                  python=sys.version.split()[0], interpreter=sys.executable,
                  virtualenv=sys.prefix != sys.base_prefix, installation='NOT_RUN',
                  worker_attempts=0, temp_probe='NOT_RUN', automatic_retries=0,
                  pre_word_pids=None, post_word_pids=None, policy_override=False,
                  script_sha256=hashlib.sha256(Path(__file__).read_bytes()).hexdigest())
    try:
        if not confirmed:
            report.update(code='CONFIRM_IDLE_REQUIRED')
        elif os.name != 'nt':
            report.update(code='WINDOWS_REQUIRED')
        elif report['virtualenv']:
            report.update(code='BASE_PYTHON_REQUIRED')
        else:
            try:
                trial(Path(os.environ['LOCALAPPDATA'])/'Temp', report)
            finally:
                try:
                    report['post_word_pids'],report['post_dialog_pids'] = inventory()
                    if report['post_word_pids'] and report['status']=='PASS':
                        report.update(status='BLOCKED',code='WORD_STILL_RUNNING',phase='cleanup')
                except OSError as exc:
                    report['post_inventory_error'] = str(exc)
                    if report['status']=='PASS':
                        report.update(status='BLOCKED',code='INVENTORY_FAILED',phase='cleanup')
    except Exception as exc:
        report.update(status='BLOCKED',code='WORD_TEMP_UNUSABLE' if report['phase']=='temp-check' else 'TRIAL_FAILED',
                      message=str(exc), error_type=type(exc).__name__,winerror=getattr(exc,'winerror',None))
    report['elapsed_ms'] = round(1000*(time.monotonic()-start))
    return report


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--confirm-idle',action='store_true')
    args = parser.parse_args()
    data = run(args.confirm_idle)
    print(json.dumps(data, ensure_ascii=True, indent=2))
    sys.exit(0 if data['status']=='PASS' else 1)
