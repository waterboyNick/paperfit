# Run in a normal user session. No changes to PATH, registry or execution policy.
[CmdletBinding()]
param([Parameter(Mandatory=$true)][string]$Workspace, [string]$Wheelhouse, [switch]$Upgrade)
$ErrorActionPreference = 'Stop'
$workspacePath = (Resolve-Path -LiteralPath $Workspace).ProviderPath
if (-not (Test-Path -LiteralPath $workspacePath -PathType Container)) { throw 'Choose an existing project root.' }
$entry = Join-Path $PSScriptRoot 'scripts\agent_setup.py'
$cliArgs = @('-I','-X','utf8',$entry,'--workspace',$workspacePath)
if ($Wheelhouse) { $cliArgs += @('--wheelhouse',(Resolve-Path -LiteralPath $Wheelhouse).ProviderPath) }
if ($Upgrade) { $cliArgs += '--upgrade' }
$root = Join-Path $env:LOCALAPPDATA 'PaperFit'
$managed = Join-Path $root 'python'
$python = $null
$candidates = @()
if (Test-Path -LiteralPath $managed) {
    $candidates += @(Get-ChildItem -LiteralPath $managed -Directory | ForEach-Object { Join-Path $_.FullName 'python.exe' })
}
foreach ($v in @('312','313','311','314','310')) {
    $candidates += Join-Path $env:LOCALAPPDATA "Programs\Python\Python$v\python.exe"
    $candidates += Join-Path $env:ProgramFiles "Python$v\python.exe"
}
foreach ($exe in $candidates) {
    if (-not (Test-Path -LiteralPath $exe -PathType Leaf)) { continue }
    & $exe -I -c 'import sys,venv,ensurepip;sys.exit(0 if sys.maxsize>2**32 and (3,10)<=sys.version_info[:2]<=(3,14) and sys.prefix==sys.base_prefix else 1)'
    if ($LASTEXITCODE -eq 0) { $python=$exe; break }
}
if (-not $python) {
    if ($Wheelhouse) { throw 'Offline mode requires an installed Python.' }
    if ($env:PROCESSOR_ARCHITECTURE -ne 'AMD64') { throw 'Automatic Python provisioning requires Windows x64.' }
    $stage=Join-Path $root ([guid]::NewGuid().ToString('N'))
    $null=New-Item -ItemType Directory -Path $stage -Force
    try {
        $zip=Join-Path $stage 'uv.zip'
        $uri='https://files.pythonhosted.org/packages/26/a1/b803c73a9ad6e224bb63f13d3bc8a41372e9f071732fd5084505a9eac425/uv-0.13.17-py3-none-win_amd64.whl'
        Invoke-WebRequest -Uri $uri -OutFile $zip -UseBasicParsing -TimeoutSec 120
        if ((Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash -ne 'fca08cd01f184648b77bd260809d6d536ec3ebf4d38e143618000630366b1b16') { throw 'uv archive digest mismatch' }
        Expand-Archive -LiteralPath $zip -DestinationPath $stage
        $uv=Join-Path $stage 'uv-0.13.17.data\scripts\uv.exe'
        & $uv --no-config --no-progress python install 3.12 --install-dir $managed --no-bin --no-registry
        if ($LASTEXITCODE -ne 0) { throw 'Private Python setup failed' }
        $python = Get-ChildItem -LiteralPath $managed -Directory -Filter 'cpython-3.12.*' |
            ForEach-Object { Join-Path $_.FullName 'python.exe' } |
            Where-Object { Test-Path -LiteralPath $_ -PathType Leaf } | Select-Object -First 1
        if (-not $python) { throw 'Private Python unavailable' }
    } finally {
        Remove-Item -LiteralPath $stage -Recurse -Force
    }
}
& $python @cliArgs
if ($LASTEXITCODE -ne 0) { throw 'PaperFit setup did not complete. See the JSON above.' }
