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
from tempfile import TemporaryDirectory

from . import style_extraction as sx

# Keep the script in the package to support offline installs. No execution-policy
# override; a policy block is reported to the caller.
SCRIPT = r'''
param([string]$Mode,[string]$Docx)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$phase = 'idle-check'
$app = $null; $doc = $null; $security = $null; $result = $null; $owned = $false
try {
    if (Get-Process -Name WINWORD -ErrorAction SilentlyContinue) {
        throw 'Word is already running. Close it yourself before this opt-in automation.'
    }
    $phase = 'activate'
    $app = New-Object -ComObject Word.Application
    if ($app.Documents.Count -ne 0) { throw 'Unexpected open document; refusing to automate.' }
    $owned = $true
    $phase = 'configure-instance'
    $security = $app.AutomationSecurity
    $app.AutomationSecurity = 3
    $app.DisplayAlerts = 0
    $version = [string]$app.Version
    if ($Mode -eq 'probe') {
        $phase = 'new-document'
        $doc = $app.Documents.Add()
        $doc.Content.Text = 'PaperFit Word desktop probe'
        $phase = 'save'
        $doc.SaveAs2($Docx, 12)
        $doc.Close(0); $doc = $null
        $phase = 'reopen'
        $doc = $app.Documents.Open($Docx, $false, $true, $false)
        if (!$doc.Content.Text.Contains('PaperFit Word desktop probe')) { throw 'Probe text roundtrip mismatch' }
        $pageCount = $doc.ComputeStatistics(2)
        $tocCount = 0
    } else {
        $phase = 'open'
        $doc = $app.Documents.Open($Docx, $false, $false, $false)
        $phase = 'fields'
        foreach ($story in $doc.StoryRanges) {
            $range = $story
            $iterations = 0
            while ($null -ne $range) {
                if (++$iterations -gt 1000) { throw 'Story range bound exceeded' }
                $failed = $range.Fields.Update()
                if ($failed -ne 0) { throw "Fields.Update returned $failed" }
                $range = $range.NextStoryRange
            }
        }
        $phase = 'toc'
        $doc.Repaginate()
        foreach ($toc in $doc.TablesOfContents) { $toc.Update() }
        $doc.Repaginate()
        foreach ($toc in $doc.TablesOfContents) { $toc.UpdatePageNumbers() }
        $tocCount = $doc.TablesOfContents.Count
        $pageCount = $doc.ComputeStatistics(2)
        $phase = 'save'
        $doc.Save()
        $doc.Close(0); $doc = $null
        $phase = 'reopen'
        $doc = $app.Documents.Open($Docx, $false, $true, $false)
        if ($doc.TablesOfContents.Count -ne $tocCount) { throw 'TOC count changed after reopen' }
        foreach ($toc in $doc.TablesOfContents) {
            if ($toc.Range.Text -notmatch "(?m)`t(?:[0-9]+|[IVXLCDMivxlcdm]+)\s*(?:\r|$)") {
                throw 'No numeric/Roman TOC page cache after reopen'
            }
        }
    }
    $result = @{status='PASS';phase='reopen';word_version=$version;pages=$pageCount;toc_count=$tocCount;save_reopen='PASS'}
} catch {
    $result = @{status='BLOCKED';phase=$phase;code='WORD_COM_FAILED';hresult=('0x{0:X8}' -f $_.Exception.HResult);message=$_.Exception.Message}
} finally {
    try {
        if ($null -ne $doc) { $doc.Close(0) }
        if ($null -ne $app -and $owned) {
            if ($null -ne $security) { $app.AutomationSecurity = $security }
            if ($app.Documents.Count -eq 0) { $app.Quit(0) }
            else { throw 'Other documents are open; Word was left running' }
        }
    } catch {
        $result = @{status='BLOCKED';phase='cleanup';code='WORD_CLEANUP_FAILED';message=$_.Exception.Message}
    }
}
$result.host_context = @{session_id=[System.Diagnostics.Process]::GetCurrentProcess().SessionId;user_interactive=[Environment]::UserInteractive;worker_64bit=[Environment]::Is64BitProcess;apartment=[System.Threading.Thread]::CurrentThread.GetApartmentState().ToString()}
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


def _invoke(mode, docx, folder, timeout):
    exe=shutil.which('powershell.exe')
    if not exe:return blocked('POWERSHELL_MISSING','host')
    script=folder/'word-probe.ps1'
    script.write_text(SCRIPT,encoding='utf-8-sig')
    try:
        run=subprocess.run([exe,'-NoLogo','-NoProfile','-NonInteractive','-STA','-File',str(script),'-Mode',mode,'-Docx',str(docx)],
                           capture_output=True,encoding='utf-8',errors='replace',timeout=timeout)
    except subprocess.TimeoutExpired:
        return blocked('WORD_TIMEOUT','worker',message='Word worker timed out; no Word process was killed. Check whether Word remains open.')
    try:
        result=json.loads(run.stdout.strip().splitlines()[-1])
        if not isinstance(result,dict) or result.get('status') not in ('PASS','BLOCKED'):raise ValueError()
    except (ValueError,IndexError):
        return blocked('WORD_WORKER_FAILED','worker',returncode=run.returncode,message=(run.stderr or run.stdout)[-2000:])
    if run.returncode and result['status']=='PASS':return blocked('WORD_WORKER_FAILED','worker',returncode=run.returncode)
    return result


def run(mode, *, source=None, out=None, workspace=None, confirm_idle=False, timeout=120):
    if not confirm_idle:return blocked('CONFIRM_IDLE_REQUIRED','consent')
    if os.name!='nt':return blocked('WINDOWS_REQUIRED','host')
    from . import cli, crossref_gate, visual_preflight
    source=Path(source).resolve() if source else None
    out=cli.output_path(out) if out else None
    if mode=='finalize':
        before=gate(source); digest=hashlib.sha256(source.read_bytes()).hexdigest()
        if visual_preflight.check_document(source)['issues']:return blocked('LAYOUT_RISK','preflight')
    root=out.parent if out else Path(workspace).resolve()
    root.mkdir(parents=True,exist_ok=True)
    with TemporaryDirectory(prefix='pf-word-',dir=root,ignore_cleanup_errors=True) as tmp:
        folder=Path(tmp);staged=folder/'roundtrip.docx'
        if source:shutil.copyfile(source,staged)
        result=_invoke(mode,staged,folder,timeout)
        if result.get('status')!='PASS':return result
        if not staged.is_file():return blocked('WORD_OUTPUT_MISSING','verify')
        after=sx.package(staged)
        if not isinstance(result.get('pages'),int) or result['pages']<1 or result.get('save_reopen')!='PASS':return blocked('WORD_RESULT_INCOMPLETE','verify')
        if source:
            if hashlib.sha256(source.read_bytes()).hexdigest()!=digest:return blocked('SOURCE_CHANGED','verify')
            if visual_preflight.check_document(staged)['issues']:return blocked('LAYOUT_RISK','verify')
            if crossref_gate.audit(staged)['status']!='PASS':return blocked('CROSSREF_CHANGED','verify')
            def media(p):return sorted(hashlib.sha256(v).hexdigest() for k,v in p.items() if k.startswith('word/media/'))
            if media(before)!=media(after):return blocked('MEDIA_CHANGED','verify')
            if len(sx.Reference(source).section_blocks())!=len(sx.Reference(staged).section_blocks()):return blocked('SECTIONS_CHANGED','verify')
            if text_signature(before)!=text_signature(after):return blocked('CONTENT_CHANGED','verify')
            expected_toc=sum(1 for n in sx.xml(before['word/document.xml']).iter(sx.q('instrText')) if (n.text or '').lstrip().startswith('TOC '))
            if result.get('toc_count')!=expected_toc:return blocked('TOC_COUNT_CHANGED','verify')
            old_secs=list(sx.xml(before['word/document.xml']).iter(sx.q('sectPr')));new_secs=list(sx.xml(after['word/document.xml']).iter(sx.q('sectPr')))
            for old,new in zip(old_secs,new_secs):
                for tag in ('pgSz','pgMar','pgNumType','type'):
                    a,b=sx.child(old,tag),sx.child(new,tag)
                    if a is not None and (b is None or any(b.get(k)!=v for k,v in a.attrib.items())):return blocked('SECTION_POLICY_CHANGED','verify')
            cli.publish(staged,out)
            result.update(output=str(out),source_preserved=True,toc_state='WORD_UPDATED' if result['toc_count'] else 'NOT_REQUESTED')
        result.update(desktop_word='PASS',visual_review='NOT_RUN',edit_insertion='NOT_RUN')
        return result
