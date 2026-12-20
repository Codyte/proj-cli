param(
    [string]$OutDir = '',
    [string]$Version = '0.1.0',
    [string]$EmbeddedPythonDir = ''
)

$ErrorActionPreference = 'Stop'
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

if (-not [string]::IsNullOrWhiteSpace($EmbeddedPythonDir) -and (Test-Path -LiteralPath $EmbeddedPythonDir)) {
    Copy-Item -LiteralPath $EmbeddedPythonDir -Destination (Join-Path $stageDir 'python') -Recurse -Force
}

$shim = @'
@echo off
setlocal
set "HERE=%~dp0"
if exist "%HERE%python\python.exe" (
  "%HERE%python\python.exe" "%HERE%proj.py" %*
  exit /b %ERRORLEVEL%
)
python "%HERE%proj.py" %*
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
