# Builds, tests, signs and packages the Team Task desktop app.
#
#   powershell -NoProfile -ExecutionPolicy Bypass -File desktop\build.ps1 [-Version 1.0.1] [-Unsigned]
#
# Output (build artefacts, not committed; see vps-app/web/static/install/.gitignore):
#   vps-app/web/static/install/TeamTask.zip          the app (exe + WebView2 managed DLLs + WebView2Loader.dll)
#   vps-app/web/static/install/TeamTask.zip.sha256   "<sha256 hex>  TeamTask.zip"
#   vps-app/web/static/install/version.json          {"version","sha256","size","url"}
#
# Signing uses the file-transfer app's code-signing certificate (same publisher, same cert the setup trusts).
# The pfx and its password file are read from $env:TEAMTASK_SIGN_PFX / $env:TEAMTASK_SIGN_PASSWORD_FILE, or by
# default from D:\projects\LW_ FILE Transfer\.secrets. The password is never printed.
# -Unsigned builds a package for local trials only (it cannot self-update installed copies; do not distribute it).
param(
    [string]$Version,
    [switch]$Unsigned
)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2

$Desktop = $PSScriptRoot
$Repo = Split-Path $Desktop -Parent
$AppProj = Join-Path $Desktop 'TeamTask\TeamTask.csproj'
$TestProj = Join-Path $Desktop 'TeamTask.Tests\TeamTask.Tests.csproj'
$AppBin = Join-Path $Desktop 'TeamTask\bin\Release\net48'
$TestExe = Join-Path $Desktop 'TeamTask.Tests\bin\Release\net48\TeamTask.Tests.exe'
$InstallDir = Join-Path $Repo 'vps-app\web\static\install'
$Secrets = 'D:\projects\LW_ FILE Transfer\.secrets'
$Pfx = if ($env:TEAMTASK_SIGN_PFX) { $env:TEAMTASK_SIGN_PFX } else { Join-Path $Secrets 'lwft-codesign.pfx' }
$PwFile = if ($env:TEAMTASK_SIGN_PASSWORD_FILE) { $env:TEAMTASK_SIGN_PASSWORD_FILE } else { Join-Path $Secrets 'lwft-codesign.pfx-password.txt' }
$ExpectedThumbprint = '145BD5EC749A85E0FAB995866FD1D80A5E619A6F'
$TimestampUrl = if ($env:TEAMTASK_TIMESTAMP_URL) { $env:TEAMTASK_TIMESTAMP_URL } else { 'http://timestamp.digicert.com' }
# Files that go into the zip (everything else in bin, e.g. the WPF DLL, is not needed).
$PackageFiles = @(
    'TeamTask.exe',
    'TeamTask.exe.config',
    'Microsoft.Web.WebView2.Core.dll',
    'Microsoft.Web.WebView2.WinForms.dll',
    'WebView2Loader.dll'
)

function Step([string]$Text) { Write-Host ''; Write-Host "== $Text" -ForegroundColor Cyan }

function Invoke-Checked([string]$File, [string[]]$Arguments) {
    & $File @Arguments
    if ($LASTEXITCODE -ne 0) { throw "$File failed (exit $LASTEXITCODE)" }
}

# 1. Clean build of the app and the tests.
Step 'Build (Release)'
foreach ($d in @((Join-Path $Desktop 'TeamTask\bin\Release'), (Join-Path $Desktop 'TeamTask.Tests\bin\Release'))) {
    if (Test-Path -LiteralPath $d) { Remove-Item -LiteralPath $d -Recurse -Force }
}
$buildArgs = @('build', $TestProj, '-c', 'Release', '-nologo', '-v', 'minimal')
if ($Version) { $buildArgs += "-p:Version=$Version" }
Invoke-Checked 'dotnet' $buildArgs

# The self-update refuses a TeamTask.exe.config whose SHA-256 differs from the one embedded in the exe
# (TeamTask.csproj target EmbedConfigHash); make sure the copied config is that very file.
$buildInfo = Get-Content -LiteralPath (Join-Path $Desktop 'TeamTask\obj\Release\net48\BuildInfo.g.cs') -Raw
$configHash = (Get-FileHash -LiteralPath (Join-Path $AppBin 'TeamTask.exe.config') -Algorithm SHA256).Hash.ToLowerInvariant()
if ($buildInfo -notmatch ('"' + $configHash + '"')) { throw 'TeamTask.exe.config does not match the hash embedded in TeamTask.exe.' }

# 2. Tests (before signing).
Step 'Tests'
Invoke-Checked $TestExe @()

# 3. Sign.
$exe = Join-Path $AppBin 'TeamTask.exe'
if ($Unsigned) {
    Step 'Signing skipped (-Unsigned): this package is for local trials only'
} else {
    Step 'Sign'
    if (-not (Test-Path -LiteralPath $Pfx)) { throw "Signing certificate not found: $Pfx" }
    if (-not (Test-Path -LiteralPath $PwFile)) { throw "Password file not found: $PwFile" }
    $secure = ConvertTo-SecureString -String ((Get-Content -LiteralPath $PwFile -Raw).Trim()) -AsPlainText -Force
    $cert = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2($Pfx, $secure, [System.Security.Cryptography.X509Certificates.X509KeyStorageFlags]::UserKeySet)
    $secure.Dispose()
    if ($cert.Thumbprint -ne $ExpectedThumbprint) { throw "Unexpected certificate thumbprint $($cert.Thumbprint)" }
    if (-not $cert.HasPrivateKey) { throw 'The pfx has no private key.' }

    # Our own binaries only (TeamTask.exe; the WebView2 DLLs are already signed by Microsoft).
    foreach ($file in @($exe)) {
        $stamped = $true
        try {
            $null = Set-AuthenticodeSignature -LiteralPath $file -Certificate $cert -HashAlgorithm SHA256 -TimestampServer $TimestampUrl -ErrorAction Stop
        } catch {
            $stamped = $false
        }
        $sig = Get-AuthenticodeSignature -LiteralPath $file
        if ($stamped -and (-not $sig.SignerCertificate -or -not $sig.TimeStamperCertificate)) { $stamped = $false }
        if (-not $stamped) {
            Write-Warning "Timestamp server $TimestampUrl was not usable; signing WITHOUT a timestamp (the signature stops being valid when the certificate expires on 2031-10-28)."
            $null = Set-AuthenticodeSignature -LiteralPath $file -Certificate $cert -HashAlgorithm SHA256 -ErrorAction Stop
            $sig = Get-AuthenticodeSignature -LiteralPath $file
        }
        if (-not $sig.SignerCertificate -or $sig.SignerCertificate.Thumbprint -ne $ExpectedThumbprint) { throw "$file is not signed with the expected certificate." }
        $ts = if ($sig.TimeStamperCertificate) { 'timestamped' } else { 'NO timestamp' }
        Write-Host ("  {0}: {1}, signer {2}, {3}" -f (Split-Path $file -Leaf), $sig.Status, $sig.SignerCertificate.Thumbprint, $ts)
        if ($sig.Status -ne 'Valid') {
            Write-Warning "Status is $($sig.Status) on this PC (is the certificate in CurrentUser\Root? Run TeamTask-Setup.cmd once)."
        }
    }
    $cert.Reset()

    # Signature checks of the update logic against the real signed exe.
    Step 'Tests (signed exe)'
    $env:TEAMTASK_SIGNED_EXE = $exe
    try { Invoke-Checked $TestExe @() } finally { Remove-Item Env:\TEAMTASK_SIGNED_EXE -ErrorAction SilentlyContinue }
}

# 4. Package.
Step 'Package'
$stage = Join-Path $Desktop 'TeamTask\obj\package'
if (Test-Path -LiteralPath $stage) { Remove-Item -LiteralPath $stage -Recurse -Force }
New-Item -ItemType Directory -Path $stage | Out-Null
foreach ($f in $PackageFiles) { Copy-Item -LiteralPath (Join-Path $AppBin $f) -Destination $stage }
New-Item -ItemType Directory -Force -Path $InstallDir | Out-Null
$zip = Join-Path $InstallDir 'TeamTask.zip'
if (Test-Path -LiteralPath $zip) { Remove-Item -LiteralPath $zip -Force }
Add-Type -AssemblyName System.IO.Compression.FileSystem
[System.IO.Compression.ZipFile]::CreateFromDirectory($stage, $zip, [System.IO.Compression.CompressionLevel]::Optimal, $false)

$hash = (Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash.ToLowerInvariant()
$size = (Get-Item -LiteralPath $zip).Length
$exeVersion = (Get-Item -LiteralPath $exe).VersionInfo.ProductVersion -replace '\+.*$', ''
$utf8 = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllText((Join-Path $InstallDir 'TeamTask.zip.sha256'), "$hash  TeamTask.zip`n", $utf8)
$json = '{{"version":"{0}","sha256":"{1}","size":{2},"url":"/install/TeamTask.zip","signed":{3}}}' -f $exeVersion, $hash, $size, ($(if ($Unsigned) { 'false' } else { 'true' }))
[System.IO.File]::WriteAllText((Join-Path $InstallDir 'version.json'), $json + "`n", $utf8)

Step 'Done'
Write-Host ("  version  {0}" -f $exeVersion)
Write-Host ("  exe      {0:N0} bytes" -f (Get-Item -LiteralPath $exe).Length)
Write-Host ("  zip      {0:N0} bytes  {1}" -f $size, $zip)
Write-Host ("  sha256   {0}" -f $hash)
