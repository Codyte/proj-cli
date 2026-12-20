param(
    [string]$OutDir = '',
    [string]$Version = '0.1.0',
    [string]$EmbeddedPythonDir = '',
    [switch]$DownloadEmbeddedPython,
    [string]$PythonVersion = '3.12.10'
)

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$repoRoot = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($OutDir)) {
    $OutDir = Join-Path $repoRoot 'dist'
}
$stageDir = Join-Path $OutDir 'stage'
if (Test-Path -LiteralPath $stageDir) { Remove-Item -LiteralPath $stageDir -Recurse -Force }
New-Item -ItemType Directory -Path $stageDir -Force | Out-Null

Copy-Item -LiteralPath (Join-Path $repoRoot 'proj.py') -Destination $stageDir -Force
Copy-Item -LiteralPath (Join-Path $repoRoot 'SKILL.md') -Destination $stageDir -Force
Copy-Item -LiteralPath (Join-Path $repoRoot 'pyproject.toml') -Destination $stageDir -Force
Copy-Item -LiteralPath (Join-Path $repoRoot 'src') -Destination (Join-Path $stageDir 'src') -Recurse -Force

Get-ChildItem -Path (Join-Path $stageDir 'src') -Directory -Recurse -Filter '__pycache__' | Remove-Item -Recurse -Force

$pyDest = Join-Path $stageDir 'python'
if ($DownloadEmbeddedPython) {
    $cacheDir = Join-Path $env:TEMP 'proj-cli-embed-cache'
    New-Item -ItemType Directory -Path $cacheDir -Force | Out-Null
    $embedZip = Join-Path $cacheDir "python-$PythonVersion-embed-amd64.zip"
    if (-not (Test-Path -LiteralPath $embedZip)) {
        $url = "https://www.python.org/ftp/python/$PythonVersion/python-$PythonVersion-embed-amd64.zip"
        Write-Host "[Proj] Downloading $url..."
        Invoke-WebRequest -Uri $url -OutFile $embedZip -UseBasicParsing
    }
    New-Item -ItemType Directory -Path $pyDest -Force | Out-Null
    Expand-Archive -Path $embedZip -DestinationPath $pyDest -Force

    $sitePkg = Join-Path $pyDest 'Lib\site-packages'
    New-Item -ItemType Directory -Path $sitePkg -Force | Out-Null

    $pyMajMin = ($PythonVersion -split '\.')[0..1] -join '.'
    Write-Host "[Proj] Installing pymupdf wheel into embedded Python ($pyMajMin win_amd64)..."
    & python -m pip install --no-deps --only-binary=:all: --python-version $pyMajMin --platform win_amd64 --target $sitePkg 'pymupdf>=1.24.0'
    if ($LASTEXITCODE -ne 0) { throw "pip install pymupdf failed with exit $LASTEXITCODE" }

    # Configure ._pth so embedded python finds stdlib zip, Lib\site-packages, and ..\src
    $pthFiles = Get-ChildItem -Path $pyDest -Filter 'python*._pth'
    foreach ($pf in $pthFiles) {
        $lines = Get-Content -LiteralPath $pf.FullName
        $outLines = @()
        foreach ($l in $lines) {
            if ($l -match '^\s*#\s*import site') { $outLines += 'import site' }
            else { $outLines += $l }
        }
        if ($outLines -notcontains 'Lib\site-packages') { $outLines += 'Lib\site-packages' }
        if ($outLines -notcontains '..\src') { $outLines += '..\src' }
        Set-Content -Path $pf.FullName -Value ($outLines -join "`r`n") -Encoding Ascii
    }
} elseif (-not [string]::IsNullOrWhiteSpace($EmbeddedPythonDir) -and (Test-Path -LiteralPath $EmbeddedPythonDir)) {
    Copy-Item -LiteralPath $EmbeddedPythonDir -Destination $pyDest -Recurse -Force
}

$shim = @'
@echo off
setlocal
set "HERE=%~dp0"
set "PYTHONUTF8=1"
set "PYTHONIOENCODING=utf-8"
if exist "%HERE%python\python.exe" goto :use_embed
python -X utf8 "%HERE%proj.py" %*
exit /b %ERRORLEVEL%

:use_embed
"%HERE%python\python.exe" -I -X utf8 "%HERE%proj.py" %*
exit /b %ERRORLEVEL%
'@
Set-Content -Path (Join-Path $stageDir 'proj.cmd') -Value $shim -Encoding Ascii

$zipPath = Join-Path $OutDir "proj-cli-$Version-win-x64.zip"
if (Test-Path -LiteralPath $zipPath) { Remove-Item -LiteralPath $zipPath -Force }
Compress-Archive -Path (Join-Path $stageDir '*') -DestinationPath $zipPath -CompressionLevel Optimal

$sha = (Get-FileHash -Path $zipPath -Algorithm SHA256).Hash.ToLowerInvariant()
$sizeBytes = (Get-Item -LiteralPath $zipPath).Length

$latest = [ordered]@{
    product = 'proj-cli'
    version = $Version
    sha256  = $sha
    size    = $sizeBytes
    url     = 'https://startautomation.com.br/proj-cli/pacote.zip'
} | ConvertTo-Json -Depth 4
Set-Content -Path (Join-Path $OutDir 'latest.json') -Value $latest -Encoding utf8NoBOM

Write-Output "Packed $zipPath ($sizeBytes bytes, sha256=$sha)"
