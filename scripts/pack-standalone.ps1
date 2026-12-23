param(
    [string]$OutDir = '',
    [string]$Version = '',
    [string]$EmbeddedPythonDir = '',
    [switch]$DownloadEmbeddedPython,
    [string]$PythonVersion = '3.12.10',
    [switch]$SmokeTest
)

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$repoRoot = Split-Path -Parent $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($Version)) {
    $pyprojectPath = Join-Path $repoRoot 'pyproject.toml'
    $m = [regex]::Match((Get-Content -LiteralPath $pyprojectPath -Raw), '(?m)^\s*version\s*=\s*"([^"]+)"')
    if (-not $m.Success) {
        throw "Could not read version from $pyprojectPath; pass -Version explicitly."
    }
    $Version = $m.Groups[1].Value.Trim()
}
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

# Optional Authenticode signing hook (reuses ../cli/scripts/release/signing.ps1 when present; standalone-CI safe).
# Signs first-party .exe/.dll/.ps1 only — NEVER embedded Python/pymupdf wheels, .lic, or third-party binaries.
function Invoke-ProjSigningHook {
    param([Parameter(Mandatory)][string]$StageDir)

    $cliSigningPath = Join-Path (Split-Path -Parent $repoRoot) 'cli\scripts\release\signing.ps1'
    $hasCliSigning = Test-Path -LiteralPath $cliSigningPath -PathType Leaf
    if ($hasCliSigning) {
        if (-not (Get-Command Invoke-External -ErrorAction SilentlyContinue)) {
            function Invoke-External {
                param(
                    [Parameter(Mandatory)][string]$FilePath,
                    [string[]]$Arguments = @(),
                    [switch]$CaptureOutput,
                    [switch]$AllowNonZero
                )
                $out = & $FilePath @Arguments 2>&1
                $ec = $LASTEXITCODE
                if (-not $AllowNonZero -and $ec -ne 0) {
                    throw "External command failed ($ec): $FilePath"
                }
                return [pscustomobject]@{ ExitCode = $ec; Output = @($out) }
            }
        }
        . $cliSigningPath
        $sCfg = Resolve-SigningConfig
    } else {
        $provider = ([string]$env:START_SIGN_PROVIDER).Trim().ToLowerInvariant()
        $enabledFlag = [string]$env:START_SIGN_ENABLED
        $enabled = $false
        if ($enabledFlag -match '^(1|true|yes)$') { $enabled = $true }
        elseif ($enabledFlag -match '^(0|false|no)$') { $enabled = $false }
        elseif ($provider) { $enabled = $true }

        $tsUrl = if ($env:START_SIGN_TIMESTAMP_URL) { [string]$env:START_SIGN_TIMESTAMP_URL } else { 'http://ts.ssl.com' }
        $sCfg = [pscustomobject]@{
            Enabled         = $enabled
            Provider        = $provider
            TimestampUrl    = $tsUrl
            ToolPath        = ([string]$env:START_SIGN_TOOL_PATH).Trim()
            CertPath        = ([string]$env:START_SIGN_CERT_PATH).Trim()
            CertPassword    = [string]$env:START_SIGN_CERT_PASSWORD
            CertThumbprint  = ([string]$env:START_SIGN_CERT_THUMBPRINT).Trim()
            EsignerCredId   = ([string]$env:ESIGNER_CREDENTIAL_ID).Trim()
            EsignerUser     = ([string]$env:ESIGNER_USERNAME).Trim()
            EsignerPass     = [string]$env:ESIGNER_PASSWORD
            EsignerTotp     = ([string]$env:ESIGNER_TOTP_SECRET).Trim()
            ExcludePrefixes = @('Newtonsoft.', 'Opc.Ua.', 'BouncyCastle.', 'System.', 'Microsoft.', 'SQLite', 'e_sqlite3', 'Google.', 'Grpc.', 'Antlr', 'Serilog.', 'NLog.')
        }
    }

    if (-not $sCfg.Enabled -or [string]::IsNullOrWhiteSpace($sCfg.Provider)) {
        Write-Host '  [INFO] signing: skipped (not configured)' -ForegroundColor Gray
        return
    }
    if ($sCfg.Provider -notin @('esigner', 'signtool')) {
        throw "signing failed: unsupported START_SIGN_PROVIDER '$($sCfg.Provider)' (expected: esigner, signtool)"
    }

    $pyDirPrefix = (Join-Path $StageDir 'python').TrimEnd('\', '/') + [IO.Path]::DirectorySeparatorChar
    $targets = @(
        Get-ChildItem -LiteralPath $StageDir -Recurse -File -ErrorAction SilentlyContinue |
        Sort-Object FullName |
        Where-Object {
            $ext = $_.Extension.ToLowerInvariant()
            if ($ext -notin @('.exe', '.dll', '.ps1')) { return $false }
            if ($_.FullName.StartsWith($pyDirPrefix, [StringComparison]::OrdinalIgnoreCase)) { return $false }
            if ($_.Name -like '*.lic' -or $_.Name -like '*private*.xml') { return $false }
            if ($ext -in @('.exe', '.dll')) {
                foreach ($pref in $sCfg.ExcludePrefixes) {
                    if ($_.Name.StartsWith($pref, [StringComparison]::OrdinalIgnoreCase)) { return $false }
                }
            }
            return $true
        }
    )

    if ($targets.Count -eq 0) {
        Write-Host '  [INFO] signing: skipped (no signable first-party artifacts found)' -ForegroundColor Gray
        return
    }

    if ($hasCliSigning) {
        $signStage = Join-Path ([IO.Path]::GetTempPath()) ('proj-sign-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
        New-Item -ItemType Directory -Path $signStage -Force | Out-Null
        try {
            $relMap = @()
            foreach ($f in $targets) {
                $rel = $f.FullName.Substring($StageDir.Length).TrimStart('\', '/')
                $dest = Join-Path $signStage $rel
                New-Item -ItemType Directory -Path (Split-Path -Parent $dest) -Force | Out-Null
                Copy-Item -LiteralPath $f.FullName -Destination $dest -Force
                $relMap += [pscustomobject]@{ Src = $f.FullName; Staged = $dest }
            }
            $res = Sign-CommercialArtifacts -TargetDir $signStage
            if ($res.status -eq 'signed') {
                foreach ($m in $relMap) {
                    Copy-Item -LiteralPath $m.Staged -Destination $m.Src -Force
                }
            }
        } finally {
            Remove-Item -LiteralPath $signStage -Recurse -Force -ErrorAction SilentlyContinue
        }
        return
    }

    foreach ($f in $targets) {
        $file = $f.FullName
        if ($sCfg.Provider -eq 'esigner') {
            $tool = if ($sCfg.ToolPath) { $sCfg.ToolPath } else { 'CodeSignTool.bat' }
            if (-not $sCfg.EsignerUser -or -not $sCfg.EsignerPass -or -not $sCfg.EsignerCredId) {
                throw 'signing failed: eSigner requires ESIGNER_USERNAME, ESIGNER_PASSWORD, and ESIGNER_CREDENTIAL_ID'
            }
            $outDir = Split-Path -Parent $file
            $argsList = @(
                'sign',
                '-credential_id=' + $sCfg.EsignerCredId,
                '-username=' + $sCfg.EsignerUser,
                '-password=' + $sCfg.EsignerPass,
                '-input_file_path=' + $file,
                '-output_dir_path=' + $outDir,
                '-override'
            )
            if ($sCfg.EsignerTotp) { $argsList += ('-totp_secret=' + $sCfg.EsignerTotp) }
            $out = & $tool @argsList 2>&1
            if ($LASTEXITCODE -ne 0) {
                throw "signing failed (eSigner exit $LASTEXITCODE) for '$file': $($out -join ' ')"
            }
        } elseif ($sCfg.Provider -eq 'signtool') {
            $tool = if ($sCfg.ToolPath) { $sCfg.ToolPath } else { 'signtool.exe' }
            $argsList = @('sign', '/fd', 'SHA256', '/tr', $sCfg.TimestampUrl, '/td', 'SHA256')
            if ($sCfg.CertThumbprint) { $argsList += @('/sha1', $sCfg.CertThumbprint) }
            elseif ($sCfg.CertPath) {
                $argsList += @('/f', $sCfg.CertPath)
                if ($sCfg.CertPassword) { $argsList += @('/p', $sCfg.CertPassword) }
            } else {
                $argsList += '/a'
            }
            $argsList += $file
            $out = & $tool @argsList 2>&1
            if ($LASTEXITCODE -ne 0) {
                throw "signing failed (signtool exit $LASTEXITCODE) for '$file': $($out -join ' ')"
            }
        }

        $sigStatus = [string](Get-AuthenticodeSignature -LiteralPath $file).Status
        if ($sigStatus -ne 'Valid') {
            throw "signing failed: Authenticode signature status is '$sigStatus' (expected 'Valid') for '$file'"
        }
    }
    Write-Host "  [OK] signing: signed and verified $($targets.Count) artifact(s) via $($sCfg.Provider)" -ForegroundColor Green
}

Invoke-ProjSigningHook -StageDir $stageDir

$zipPath = Join-Path $OutDir "proj-cli-$Version-win-x64.zip"
if (Test-Path -LiteralPath $zipPath) { Remove-Item -LiteralPath $zipPath -Force }
Compress-Archive -Path (Join-Path $stageDir '*') -DestinationPath $zipPath -CompressionLevel Optimal

$sha = (Get-FileHash -Path $zipPath -Algorithm SHA256).Hash.ToLowerInvariant()
$sizeBytes = (Get-Item -LiteralPath $zipPath).Length
$zipName = Split-Path -Leaf $zipPath
$shaFilePath = "$zipPath.sha256"
Set-Content -Path $shaFilePath -Value "$sha  $zipName" -Encoding Ascii

$latest = [ordered]@{
    product = 'proj-cli'
    version = $Version
    sha256  = $sha
    size    = $sizeBytes
    url     = 'https://startautomation.com.br/proj-cli/pacote.zip'
} | ConvertTo-Json -Depth 4
Set-Content -Path (Join-Path $OutDir 'latest.json') -Value $latest -Encoding utf8NoBOM

if ($SmokeTest) {
    $smokeDir = Join-Path ([IO.Path]::GetTempPath()) ('proj-smoke-' + [guid]::NewGuid().ToString('N'))
    try {
        Expand-Archive -LiteralPath $zipPath -DestinationPath $smokeDir -Force
        $pyExe = Join-Path $smokeDir 'python\python.exe'
        if (-not (Test-Path -LiteralPath $pyExe -PathType Leaf)) { $pyExe = 'python' }
        $projPy = Join-Path $smokeDir 'proj.py'
        $verOut = (& $pyExe $projPy --version 2>&1) -join "`n"
        if ($LASTEXITCODE -ne 0 -or $verOut -notmatch [regex]::Escape($Version)) {
            throw "SmokeTest failed: --version returned exit=$LASTEXITCODE '$verOut' (expected $Version)"
        }
        $csvPath = Join-Path $smokeDir 'smoke-io.csv'
        Set-Content -Path $csvPath -Value "Tag,Address,Direction,Description`nPT-101,%IW64,AI,Smoke test pressure" -Encoding utf8NoBOM
        $ioOut = (& $pyExe $projPy io-manifest $csvPath 2>&1) -join "`n"
        if ($LASTEXITCODE -ne 0) {
            throw "SmokeTest failed: io-manifest returned exit=$LASTEXITCODE '$ioOut'"
        }
        $ioJson = $ioOut | ConvertFrom-Json -Depth 10
        $ioData = if ($ioJson.PSObject.Properties['data'] -and $null -ne $ioJson.data) { $ioJson.data } else { $ioJson }
        if (-not $ioJson.ok -or $ioData.schema -ne 'io-manifest/v1' -or [int]$ioData.signalCount -lt 1) {
            throw "SmokeTest failed: unexpected io-manifest payload (ok=$($ioJson.ok), schema='$($ioData.schema)', signals=$($ioData.signalCount))"
        }
        Write-Host "  [OK] SmokeTest PASS (--version=$Version, io-manifest=io-manifest/v1, signals=$($ioData.signalCount))" -ForegroundColor Green
    } finally {
        if (Test-Path -LiteralPath $smokeDir) { Remove-Item -LiteralPath $smokeDir -Recurse -Force -ErrorAction SilentlyContinue }
    }
}

Write-Output "Packed $zipPath ($sizeBytes bytes, sha256=$sha, shaFile=$shaFilePath)"
