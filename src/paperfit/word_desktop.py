"""Opt-in native Word roundtrip on Windows, with no global Office changes.

A PASS here certifies the automation and the specified cache checks, not visual
review. Existing user Word processes are never attached to, closed or killed.
"""
from __future__ import annotations

import hashlib
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import time
import uuid
import sys
if __package__:
    from .word_watch import inventory
    from . import style_extraction as sx
else:
    import runpy
    inventory = runpy.run_path(str(Path(__file__).with_name('word_watch.py')))['inventory']

# Keep the script in the package to support offline installs. No execution-policy
# override; a policy block is reported to the caller.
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
$diag = $null; $app = $null; $doc = $null; $security = $null; $result = $null; $owned = $false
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
        $doc.SaveAs2($Docx, 12)
        Write-WordEvent 'close'
        $doc.Close(0); $doc = $null
        Write-WordEvent 'reopen'
        $doc = $app.Documents.Open($Docx, $false, $true, $false)
        if (!$doc.Content.Text.Contains('PaperFit Word desktop probe')) { throw 'Probe text roundtrip mismatch' }
        $pageCount = $doc.ComputeStatistics(2)
        $tocCount = 0
    } else {
        Write-WordEvent 'open'
        $doc = $app.Documents.Open($Docx, $false, $false, $false)
        Write-WordEvent 'fields'
        foreach ($story in $doc.StoryRanges) {
            $range = $story
            $iterations = 0
            while ($null -ne $range) {
                $iterations += 1
                if ($iterations -gt 1000) { throw 'Story range bound exceeded' }
                $failed = $range.Fields.Update()
                if ($failed -ne 0) { throw "Fields.Update returned $failed" }
                $range = $range.NextStoryRange
            }
        }
        Write-WordEvent 'toc'
        $doc.Repaginate()
        foreach ($toc in $doc.TablesOfContents) { $toc.Update() }
        $doc.Repaginate()
        foreach ($toc in $doc.TablesOfContents) { $toc.UpdatePageNumbers() }
        $doc.Repaginate()
        $tocCount = $doc.TablesOfContents.Count
        $pageCount = $doc.ComputeStatistics(2)
        Write-WordEvent 'save'
        $doc.Save()
        Write-WordEvent 'close'
        $doc.Close(0); $doc = $null
        Write-WordEvent 'reopen'
        $doc = $app.Documents.Open($Docx, $false, $true, $false)
        $doc.Repaginate()
        if ($doc.ComputeStatistics(2) -ne $pageCount) { throw 'Page count changed after reopen' }
        if ($doc.TablesOfContents.Count -ne $tocCount) { throw 'TOC count changed after reopen' }
        foreach ($toc in $doc.TablesOfContents) {
            if ($toc.Range.Text -notmatch "(?m)`t(?:[0-9]+|[IVXLCDMivxlcdm]+)\s*(?:\r|$)") {
                throw 'No numeric/Roman TOC page cache after reopen'
            }
        }
    }
    if ($Mode -eq 'edit') {
        Write-WordEvent 'edit-copy'
        if ($tocCount -ne 1) { throw 'Edit test requires one TOC' }
        $doc.Close(0); $doc = $null
        $testPath = [IO.Path]::Combine([IO.Path]::GetDirectoryName($Docx),'edit.docx')
        [IO.File]::Copy($Docx,$testPath)
        $doc = $app.Documents.Open($testPath,$false,$false,$false)
        $marker = 'PaperFitEdit' + [guid]::NewGuid().ToString('N')
        $diag = @{stage='locate';save_reopen='PASS';pages=$pageCount;toc_count=$tocCount}
        function Read-Label($p) {
            $lf = $p.Range.ListFormat
            return @{label=[string]$lf.ListString;value=[int]$lf.ListValue;level=[int]$lf.ListLevelNumber;outline=[int]$p.OutlineLevel;style=[string]$p.Range.Style.NameLocal}
        }
        function Assert-Edit($condition,$code) {
            if (!$condition) { throw "PF_EDIT_$code" }
        }
        $anchor = $null
        foreach ($para in $doc.Paragraphs) {
            if ($para.OutlineLevel -eq 2 -and $para.Range.ListFormat.ListString) {
                $anchor = $para
                break
            }
        }
        Assert-Edit ($null -ne $anchor) 'ANCHOR_MISSING'
        $before = Read-Label $anchor
        $diag.before = $before
        Assert-Edit ($before.level -eq 2) 'ANCHOR_LEVEL'
        $peer = $null
        $scan = $doc.Range($anchor.Range.End,$doc.Content.End)
        foreach ($para in $scan.Paragraphs) {
            if ($para.OutlineLevel -eq 1) { break }
            if ($para.OutlineLevel -eq 2) { $peer = $para; break }
        }
        if ($null -ne $peer) { $diag.peer_before = Read-Label $peer }
        Write-WordEvent 'edit-insert'
        $diag.stage='insert'
        $at = $anchor.Range.End
        $where = $doc.Range($at,$at)
        $newPara = $doc.Paragraphs.Add($where)
        $newPara.Range.InsertBefore($marker)
        $newPara = $doc.Range($at,($at+1)).Paragraphs.Item(1)
        Assert-Edit ($newPara.Range.Text.Trim() -eq $marker) 'POSITION'
        $newPara.Style = $before.style
        $newPara.Range.ParagraphFormat.Reset()
        $doc.Repaginate()
        $added = Read-Label $newPara
        $diag.inserted = $added
        $diag.previous = Read-Label ($newPara.Previous())
        $doc.Save()
        Assert-Edit ($diag.previous.label -eq $before.label) 'PREVIOUS_CHANGED'
        Assert-Edit ($added.outline -eq 2 -and $added.level -eq 2) 'WRONG_LEVEL'
        Assert-Edit ($added.label -and $added.label -ne $before.label -and $added.value -eq ($before.value+1)) 'NOT_SEQUENTIAL'
        if ($null -ne $peer) {
            $following = $doc.Range($newPara.Range.End,$doc.Content.End)
            foreach ($item in $following.Paragraphs) {
                if ($item.OutlineLevel -eq 1) { break }
                if ($item.OutlineLevel -eq 2) {
                    $diag.peer_after = Read-Label $item
                    break
                }
            }
            Assert-Edit ($diag.peer_after.value -eq ($diag.peer_before.value+1) -and $diag.peer_after.level -eq 2) 'PEER_NOT_RENUMBERED'
        }
        Write-WordEvent 'edit-toc'
        $diag.stage='toc'
        $doc.TablesOfContents.Item(1).Update()
        $doc.Repaginate()
        $doc.TablesOfContents.Item(1).UpdatePageNumbers()
        $doc.Save()
        $doc.Close(0); $doc = $null
        Write-WordEvent 'edit-reopen'
        $diag.stage='reopen'
        $doc = $app.Documents.Open($testPath,$false,$true,$false)
        $cached = $doc.TablesOfContents.Item(1).Range.Text -replace '\s',''
        Assert-Edit ($cached.Contains(($added.label -replace '\s','')+$marker)) 'TOC_MISMATCH'
        foreach ($para in $doc.Paragraphs) {
            if ($para.Range.Text.Trim() -eq $marker) {
                $diag.reopened = Read-Label $para
                break
            }
        }
        Assert-Edit ($diag.reopened.label -eq $added.label -and $diag.reopened.level -eq 2) 'REOPEN_MISMATCH'
    }
    $result = @{status='PASS';phase='reopen' ;word_version=$version;pages=$pageCount;toc_count=$tocCount;save_reopen='PASS'}
    if ($Mode -eq 'edit') { $result.edit_insertion='PASS'; $result.edit_diagnostics=$diag }
} catch {
    $result = @{status='BLOCKED';phase=$phase;code='WORD_COM_FAILED';hresult=('0x{0:X8}' -f $_.Exception.HResult);message=$_.Exception.Message}
    if ($null -ne $diag) {
        $result.edit_insertion='BLOCKED'
        $result.edit_diagnostics=$diag
        if ($result.message -match '^PF_EDIT_[A-Z_]+$') {
            $result.code=$result.message
            $result.Remove('hresult')
        }
    }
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


def _safe_instruction(instruction):
    # Exact grammar for PaperFit's native built-in fields. No arbitrary
    # hyperlinks, paths, nested commands, external references, or macros.
    patterns=(
        r'PAGE',
        r'(?:REF|PAGEREF) [A-Za-z_][A-Za-z0-9_]{0,79}(?: \\h)?',
        r'SEQ (?:Table|Figure|Equation)(?: \\\* ARABIC)?',
        r'SEQ PFChapter (?:\\h|\\c \\\* ARABIC)',
        r'SEQ (?:Table|Figure|Equation) \\r 1 \\\* ARABIC',
        r'TOC \\o "1-[1-4]" \\h \\z \\u',
    )
    if not any(re.fullmatch(p,instruction.strip(),re.I) for p in patterns):
        raise ValueError('Unsupported field instruction for native Word automation')


def text_signature(pkg):
    """Non-field main-story text, in paragraph order, independent of run splits."""
    tree=sx.xml(pkg['word/document.xml']); depth=0; paragraphs=[]
    for p in tree.iter(sx.q('p')):
        texts=[]
        for n in p.iter():
            if n.tag==sx.q('fldChar'):
                k=n.get(sx.q('fldCharType'))
                if k=='begin':depth+=1
                elif k=='end':depth-=1
            elif n.tag==sx.q('t') and depth==0 and not any(a.tag==sx.q('fldSimple') for a in n.iterancestors()):
                texts.append(n.text or '')
        value=''.join(texts)
        if value.strip():paragraphs.append(value)
    return paragraphs


def gate(path):
    """Accept only bounded plain DOCX with local static assets and safe fields."""
    pkg=sx.package(path)
    if any(n.lower().startswith(('word/embeddings/','word/activex/','word/afchunk')) for n in pkg):
        raise ValueError('Desktop Word automation excludes embedded/active content')
    for n,raw in pkg.items():
        if n.endswith('.rels') and any(x.get('TargetMode')=='External' for x in sx.xml(raw)):
            raise ValueError('Desktop Word automation excludes external relationships')
        if not (n.startswith('word/') and n.endswith('.xml')): continue
        tree=sx.xml(raw)
        if tree.xpath('//*[local-name()="object" or local-name()="altChunk"]'):
            raise ValueError('Desktop Word automation excludes embedded/active content')
        stack=[]
        for node in tree.iter():
            if node.tag==sx.q('fldChar'):
                kind=node.get(sx.q('fldCharType'))
                if kind=='begin':
                    if stack and not stack[-1][1]:raise ValueError('Nested active field instruction is unsupported')
                    stack.append([[],False])
                elif kind=='separate':
                    if not stack or stack[-1][1]:raise ValueError('Malformed field')
                    _safe_instruction(''.join(stack[-1][0]));stack[-1][1]=True
                elif kind=='end':
                    if not stack:raise ValueError('Malformed field')
                    pieces,separated=stack.pop()
                    if not separated:_safe_instruction(''.join(pieces))
                else:raise ValueError('Unsupported field marker')
            elif node.tag==sx.q('instrText'):
                if not stack or stack[-1][1]:raise ValueError('Orphan field instruction')
                stack[-1][0].append(node.text or '')
            elif node.tag==sx.q('fldSimple'):
                _safe_instruction(node.get(sx.q('instr'),''))
        if stack:raise ValueError('Unclosed field')
    return pkg


def _worker_env(mode, docx, events):
    # Do not trust the launcher-overridden TEMP or modify the caller.
    env = os.environ.copy()
    local = env.get('LOCALAPPDATA')
    if not local or not Path(local).is_absolute():
        raise OSError('LOCALAPPDATA unavailable')
    temp = Path(local) / 'Temp'
    if not temp.is_dir():
        raise OSError('User Temp directory unavailable')
    marker = temp / ('pf-' + uuid.uuid4().hex + '.tmp')
    renamed = marker.with_suffix('.check')
    with marker.open('xb') as stream:
        stream.write(b'PaperFit')
    try:
        if marker.read_bytes() != b'PaperFit':
            raise OSError('Temp readback mismatch')
        marker.rename(renamed)
        marker = renamed
    finally:
        marker.unlink()
    env.update(TEMP=str(temp), TMP=str(temp), TMPDIR=str(temp),
               PF_WORD_MODE=mode, PF_WORD_DOCX=str(docx), PF_WORD_EVENTS=str(events))
    return env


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
    if pids and not reason and (result.get('status')=='PASS' or 'application-quit' in result.get('cleanup_steps',[])):
        wait_start = clock()
        for _ in range(75):
            sleep(.2)
            pids, dialogs = inventory()
            if not pids:
                break
        if pids:
            if result.get('status')=='PASS':
                result = blocked('WORD_STILL_RUNNING','cleanup',operation=result)
            else:
                result['exit_warning']='WORD_STILL_RUNNING'
        result['exit_wait_ms'] = round(1000*(clock()-wait_start))
    result.setdefault('host_context',context)
    result.update(phases=history,elapsed_ms=round(1000*(clock()-start)),
                  observed_word_pids=pids, remaining_dialog_pids=dialogs,
                  temp_probe='PASS', policy_override=False, automatic_retries=0)
    return result


def _invoke(mode, docx, folder, timeout):
    events = folder/'events.jsonl'
    try:
        env = _worker_env(mode,docx,events)
    except OSError as exc:
        return blocked('WORD_TEMP_UNUSABLE','temp-check',message=str(exc),temp_probe='BLOCKED')
    # Unlike os.environ on Windows, its plain dict copy is case-sensitive.
    root = env.get('SYSTEMROOT') or env.get('SystemRoot')
    if not root or not Path(root).is_absolute():
        return blocked('WINDOWS_ROOT_UNAVAILABLE','host')
    exe = Path(root)/'System32'/'WindowsPowerShell'/'v1.0'/'powershell.exe'
    if not exe.is_file():
        return blocked('POWERSHELL_MISSING','host')
    try:
        pids, dialogs = inventory()
        if pids:
            return blocked('WORD_ALREADY_RUNNING','idle-check',observed_word_pids=pids,dialog_pids=dialogs)
        # Fixed command only; no interpolation of paths, document text or user input.
        args = [str(exe),'-NoProfile','-NoLogo','-NonInteractive','-STA','-Command',SCRIPT]
        with (folder/'stdout').open('wb') as out, (folder/'stderr').open('wb') as err:
            proc = subprocess.Popen(args,env=env,stdin=subprocess.DEVNULL,stdout=out,stderr=err)
            try:
                return _watch(proc,events,min(timeout,35 if mode=='probe' else 120),mode)
            finally:
                if proc.poll() is None:
                    proc.kill()
                    proc.wait(timeout=3)
    except (OSError,ValueError,subprocess.SubprocessError) as exc:
        return blocked('WORD_MONITOR_FAILED','worker',message=str(exc))


def run(mode, *, source=None, out=None, workspace=None, confirm_idle=False, timeout=120, keep_evidence=False):
    if not confirm_idle:return blocked('CONFIRM_IDLE_REQUIRED','consent')
    if os.name!='nt':return blocked('WINDOWS_REQUIRED','host')
    from . import cli, crossref_gate, visual_preflight
    source=Path(source).resolve() if source else None
    out=cli.output_path(out) if out else None
    if mode not in ("probe","finalize","edit"):return blocked("INVALID_MODE","preflight")
    if mode in ('finalize','edit'):
        before=gate(source); digest=hashlib.sha256(source.read_bytes()).hexdigest()
        if visual_preflight.check_document(source)['issues']:return blocked('LAYOUT_RISK','preflight')
    root=out.parent if out else Path(workspace).resolve()
    root.mkdir(parents=True,exist_ok=True)
    folder=root/('pf-word-'+uuid.uuid4().hex[:12])
    folder.mkdir(mode=0o755 if os.name=='nt' else 0o700)
    result={}
    try:
        result=_stage(mode,source,out,folder,timeout,before if source else None,digest if source else None)
        return result
    finally:
        if keep_evidence and mode=='edit' and result.get('status')!='PASS':
            result['evidence']=[]
            for name in ('roundtrip.docx','edit.docx'):
                sample=folder/name
                target=out.parent/(out.stem+'-REVIEW-'+name)
                if sample.is_file() and not sample.is_symlink():
                    try:
                        with sample.open('rb') as src, target.open('xb') as dest:
                            shutil.copyfileobj(src,dest)
                        result['evidence'].append(target.name)
                    except OSError as exc:
                        result.setdefault('evidence_errors',[]).append(str(exc))
        try:
            shutil.rmtree(folder)
        except OSError as exc:
            result.update(staging_cleanup_error=str(exc),staging_directory=str(folder))
            if result.get('status')=='PASS':
                result.update(status='BLOCKED',code='STAGING_CLEANUP_FAILED',phase='cleanup')


def _stage(mode,source,out,folder,timeout,before,digest):
    from . import cli,crossref_gate,visual_preflight
    staged=folder/'roundtrip.docx'
    if source:
        shutil.copyfile(source,staged)
        if hashlib.sha256(staged.read_bytes()).hexdigest()!=digest or gate(staged)!=before:
            return blocked('SOURCE_CHANGED','stage')
    result=_desktop_host(mode,staged,folder,timeout)
    if result.get('status')!='PASS':return result
    def failed(code,phase):
        return blocked(code,phase,worker=result)
    if not staged.is_file():return failed('WORD_OUTPUT_MISSING','verify')
    after=sx.package(staged)
    if not isinstance(result.get('pages'),int) or result['pages']<1 or result.get('save_reopen')!='PASS':return failed('WORD_RESULT_INCOMPLETE','verify')
    if source:
        if hashlib.sha256(source.read_bytes()).hexdigest()!=digest:return failed('SOURCE_CHANGED','verify')
        if visual_preflight.check_document(staged)['issues']:return failed('LAYOUT_RISK','verify')
        if crossref_gate.audit(staged)['status']!='PASS':return failed('CROSSREF_CHANGED','verify')
        def media(p):return sorted(hashlib.sha256(v).hexdigest() for k,v in p.items() if k.startswith('word/media/'))
        if media(before)!=media(after):return failed('MEDIA_CHANGED','verify')
        if len(sx.Reference(source).section_blocks())!=len(sx.Reference(staged).section_blocks()):return failed('SECTIONS_CHANGED','verify')
        if text_signature(before)!=text_signature(after):return failed('CONTENT_CHANGED','verify')
        expected_toc=sum(1 for n in sx.xml(before['word/document.xml']).iter(sx.q('instrText')) if (n.text or '').lstrip().startswith('TOC '))
        if result.get('toc_count')!=expected_toc:return failed('TOC_COUNT_CHANGED','verify')
        old_secs=list(sx.xml(before['word/document.xml']).iter(sx.q('sectPr')));new_secs=list(sx.xml(after['word/document.xml']).iter(sx.q('sectPr')))
        for old,new in zip(old_secs,new_secs):
            for tag in ('pgSz','pgMar','pgNumType','type'):
                a,b=sx.child(old,tag),sx.child(new,tag)
                if tag=='pgNumType':
                    if page_policy(a)!=page_policy(b):return failed('SECTION_POLICY_CHANGED','verify')
                elif a is not None and (b is None or any(b.get(k)!=v for k,v in a.attrib.items())):return failed('SECTION_POLICY_CHANGED','verify')
        if mode=='edit' and result.get('edit_insertion')!='PASS':
            return failed('EDIT_NOT_VERIFIED','verify')
        issues=roundtrip_issues(source,staged,expected_toc)
        if issues:
            return blocked('WORD_LAYOUT_CHANGED','verify',issues=issues,worker=result)
        cli.publish(staged,out)
        result.update(output=str(out),source_preserved=True,toc_state='WORD_UPDATED' if result['toc_count'] else 'NOT_REQUESTED')
    result.update(desktop_word='PASS',visual_review='NOT_RUN',edit_insertion=result.get('edit_insertion','NOT_RUN'))
    return result


def page_policy(node):
    # Word omits decimal and may remove an otherwise empty pgNumType.
    attrs=dict(node.attrib) if node is not None else {}
    attrs.setdefault(sx.q('fmt'),'decimal')
    return attrs


def roundtrip_issues(source, staged, expected_toc):
    """Word may preserve paragraph numIds but reset lower list levels to none."""
    from docx import Document

    def headings(path):
        ref=sx.Reference(path)
        for para in ref.ps:
            if not re.fullmatch('awlearnedunnumberedheading[1-4]',ref.sid(para),re.I):
                continue
            nid,lev,ab=ref.num_info(para)
            level=next((n for n in ab.findall(sx.q('lvl'))
                        if n.get(sx.q('ilvl'))==str(lev)),None) if ab is not None else None
            yield (ref.sid(para).lower(),lev,sx.val(level,'numFmt'),sx.val(level,'lvlText'))

    def rows(path):
        for p in Document(path).paragraphs:
            name=p.style.name.lower()
            if re.fullmatch('toc [1-4]',name) and p.text.strip():
                parts=p.text.rsplit('\t',1)
                page=parts.pop() if len(parts)==2 and re.fullmatch(
                    r'(?:[0-9]+|[ivxlcdm]+)',parts[-1].strip(),re.I) else None
                yield (name,re.sub(r'\s','',''.join(parts)),page)

    issues=[]
    if list(headings(source))!=list(headings(staged)):
        issues.append('HEADING_NUMBERING_CHANGED')
    if expected_toc:
        old,new=list(rows(source)),list(rows(staged))
        if not new or any(not page for _,_,page in new):
            issues.append('TOC_PAGE_MISSING')
        if [r[:2] for r in old]!=[r[:2] for r in new]:
            issues.append('TOC_LABEL_CHANGED')
    return issues


def _desktop_host(mode, staged, folder, timeout):
    # Only the isolated stdlib worker needs the user's Temp. Keep the
    # installed CLI, input gate, audits and publication in the managed runtime.
    if sys.prefix == sys.base_prefix or sys.platform != 'win32':
        return _invoke(mode,staged,folder,timeout)
    exe=Path(sys.base_prefix)/'python.exe'
    if not exe.is_file():
        return blocked('BASE_PYTHON_MISSING','host')
    try:
        proc=subprocess.run([str(exe),'-I','-S',str(Path(__file__).resolve()),
                             mode,str(folder),str(timeout)],capture_output=True,
                             stdin=subprocess.DEVNULL,timeout=timeout+30)
        if proc.returncode:raise ValueError(proc.stderr[-800:].decode('utf8','replace'))
        data=json.loads(proc.stdout)
        if not isinstance(data,dict) or data.get('status') not in ('PASS','BLOCKED'):
            raise ValueError('Invalid worker response')
        return dict(data,host_python='base')
    except (OSError,ValueError,subprocess.SubprocessError) as exc:
        return blocked('BASE_WORKER_FAILED','host',message=str(exc))


if __name__=='__main__':
    mode,root,seconds=sys.argv[1:]
    if mode not in ('probe','finalize','edit') or not sys.flags.isolated or not sys.flags.no_site:
        raise SystemExit(2)
    folder=Path(root)
    print(json.dumps(_invoke(mode,folder/'roundtrip.docx',folder,int(seconds))))
