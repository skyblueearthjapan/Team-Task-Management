<# : TeamTask-Setup.cmd - setup for the Team Task desktop app (desktop/README.md).
@echo off
rem The batch part stays ASCII only (cmd.exe reads it in the console code page).
rem Everything after the comment block is PowerShell, read back from this file as UTF-8.
rem The certificate is the same one as LWFT-Setup.cmd (LINEWORKS File Transfer); do not edit the block by hand.
setlocal
set "TT_SETUP_SELF=%~f0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "& ([ScriptBlock]::Create([IO.File]::ReadAllText($env:TT_SETUP_SELF, [Text.Encoding]::UTF8)))"
echo.
pause
exit /b
#>

# ---- PowerShell part (Windows PowerShell 5.1). No administrator rights are used.
$ErrorActionPreference = 'Stop'

$Thumbprint = '145BD5EC749A85E0FAB995866FD1D80A5E619A6F'
# TEAMTASK_SETUP_BASE is only for trying the setup against a test server.
$Base = if ($env:TEAMTASK_SETUP_BASE) { $env:TEAMTASK_SETUP_BASE } else { 'https://task.lineworks-local.net/install' }
$InstallRoot = Join-Path $env:LOCALAPPDATA 'Programs\TeamTask'
$AppDir = Join-Path $InstallRoot 'app'
$ShortcutName = 'タスク管理.lnk'
# Public code-signing certificate (.cer, public key only) = /install/LWFT-CodeSigning.cer.
$CertBase64 = @'
# lwft:cert-begin
MIIEnDCCAwSgAwIBAgIQYktS44YhuKVEa6SmWg4mYzANBgkqhkiG9w0BAQsFADBmMQswCQYDVQQG
EwJKUDEqMCgGA1UECgwh5qCq5byP5Lya56S+44Op44Kk44Oz44Ov44O844Kv44K5MSswKQYDVQQD
DCJMSU5FV09SS1MgRmlsZSBUcmFuc2ZlciAoSW50ZXJuYWwpMB4XDTI2MTAyNzE5NDgzN1oXDTMx
MTAyNzE5NTgzNVowZjELMAkGA1UEBhMCSlAxKjAoBgNVBAoMIeagquW8j+S8muekvuODqeOCpOOD
s+ODr+ODvOOCr+OCuTErMCkGA1UEAwwiTElORVdPUktTIEZpbGUgVHJhbnNmZXIgKEludGVybmFs
KTCCAaIwDQYJKoZIhvcNAQEBBQADggGPADCCAYoCggGBAJm0sh7GEvzHPaz7Yc0tAM8HW0XXTdwO
qHd89xkgcUtsyDU3mUzgBvXAG3XyHtLKetxM1EAzy0vICPuibLoWVWKA/R+jsfXnP+iphacX14Dq
aU8ntwue4WYAvMeB+8zyfGg4Lg3h6sByrDkQ2KM7LRu0Lz7tkQsi5nfc/RTHBeZjgZ0IUVsnHLdq
70gSNPkQ/o5WZL4RtcCMdLTogbWUHd7RWw8II7kMskPHJdSkT3uAS7m62YQxfRhuuT3k9sgMGrVV
K6MB54AuITVQtdMlpLPCARmG0STIZWb5DolzcBPeQK7GQImlhKYdpdT7owqYLpdzf9ixWtYPAmQt
J6b2i4s9ZKMa9nC2Dj87zkIXjdZtv3kCzhJQb2JVe0MTYYGcx0F8OjG9O1kBzUV8cMUhv97NVcpe
2Fw47drSWklg1Gjh8VWcwzXZsjfne1Tnda8kKJY4+1a8jDrtIpLNqj/Sj+IX+UN2Ogxq6IkqzAGr
a4Jr4PYOt+n94ResCn7SEELMvQIDAQABo0YwRDAOBgNVHQ8BAf8EBAMCB4AwEwYDVR0lBAwwCgYI
KwYBBQUHAwMwHQYDVR0OBBYEFBn1ULt0FJ4W8n/fF9hfExmBBfGYMA0GCSqGSIb3DQEBCwUAA4IB
gQBLbLn5FhoYZq7TcyHMdctZZv3+hJKu4trdaE0GFzKrjjdBqVdU8YrSoJ4dScuKRHa8DaiTuGne
xXtnlooGHn4JXDd4crC88dnrWV9SUwWcip/y/Fz++0Q475WyR7wdw0txQsmMaLcGoEApEHk41TFh
7IiKno9EzHfZPF5W7R2FiDcgpJg7gaSj7uwxye8GHtwHEzOuuGqxc2JmIeQ2I8eCXARHcEVCBe6j
td6ic7c2URluysSlYgT7WSG1oVF77aolq81seOlGkiuMnJuVjNyufG3XTpF3Tfrsxy88QAWpR7UJ
aRAbhnovOLJBpLfntASkL7WoLOQ6QA7SyYrabvwwMABHgbrCILyQj8Y0lBoCd/Iaf24NHtpnoo/K
dmE+118GHsOqqo917wHpf0QKVav/8ISGIZlzZEVrE6cKmK9gYZIXYUxGC73qKovRgBNFgbv1VlFu
lPVLnjRYsLm5u4HEAiDen561InSOMaFFbo+9erOj4cyCe6WO1aKG5e88xnM=
# lwft:cert-end
'@

function Say([string]$Text, [string]$Color = 'Gray') { Write-Host $Text -ForegroundColor $Color }

function Stop-Setup([string]$Text) {
    Write-Host ''
    Say $Text 'Red'
    Say '画面の写真を撮って、管理者にご連絡ください。' 'Red'
    Write-Host ''
    Say 'この画面は閉じてかまいません。'
}

function Test-Installed([string]$StoreName) {
    Test-Path -LiteralPath "Cert:\CurrentUser\$StoreName\$Thumbprint"
}

function Add-ToStore([string]$StoreName, $Cert) {
    $store = New-Object System.Security.Cryptography.X509Certificates.X509Store($StoreName, 'CurrentUser')
    $store.Open('ReadWrite')
    try { $store.Add($Cert) } finally { $store.Close() }
}

function Show-RootNotice {
    $spaced = ($Thumbprint -split '(.{8})' | Where-Object { $_ }) -join ' '
    $bar = '=' * 64
    Write-Host ''
    Write-Host $bar -ForegroundColor Yellow
    Write-Host ''
    Write-Host '   このあと Windows の「セキュリティ警告」の画面が出ます。' -ForegroundColor Yellow
    Write-Host ''
    Write-Host '   拇印が次の番号なら［はい］を押してください。' -ForegroundColor Yellow
    Write-Host ''
    Write-Host "     $spaced     " -ForegroundColor Black -BackgroundColor Yellow
    Write-Host ''
    Write-Host '   番号が違うときは［いいえ］を押して、管理者にご連絡ください。' -ForegroundColor Yellow
    Write-Host ''
    Write-Host $bar -ForegroundColor Yellow
    Write-Host ''
}

function New-Shortcut([string]$Path, [string]$Arguments) {
    $shell = New-Object -ComObject WScript.Shell
    $lnk = $shell.CreateShortcut($Path)
    $lnk.TargetPath = Join-Path $AppDir 'TeamTask.exe'
    $lnk.Arguments = $Arguments
    $lnk.WorkingDirectory = $AppDir
    $lnk.IconLocation = (Join-Path $AppDir 'TeamTask.exe') + ',0'
    $lnk.Description = 'タスク管理'
    $lnk.Save()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($shell)
}

Write-Host ''
Say 'タスク管理 かんたんセットアップ' 'Cyan'
Say '発行元の証明書を入れてから、アプリを入れます。'
Write-Host ''

# 1. The certificate inside this file must be the expected one.
try {
    $raw = [Convert]::FromBase64String(($CertBase64 -split "`r?`n" | Where-Object { $_ -notmatch '^#' }) -join '')
    $cert = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2(, $raw)
} catch {
    Stop-Setup 'このセットアップのファイルが壊れています。'
    return
}
if ($cert.Thumbprint -ne $Thumbprint -or $cert.HasPrivateKey) {
    Stop-Setup 'このセットアップの証明書が正しくありません。ここで止めます。'
    return
}

# 2. This app needs the certificate in Trusted Root only. An earlier version of this setup also put it in Trusted
#    Publishers; take that out again (this thumbprint only) unless the file-transfer app (ClickOnce), which needs
#    it, is installed.
function Test-FileTransferInstalled {
    $key = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall'
    if (-not (Test-Path -LiteralPath $key)) { return $false }
    foreach ($k in Get-ChildItem -LiteralPath $key -ErrorAction SilentlyContinue) {
        $u = (Get-ItemProperty -LiteralPath $k.PSPath -ErrorAction SilentlyContinue).UninstallString
        if ($u -and $u -like '*Lwft.Desktop.application*') { return $true }
    }
    return $false
}
if (Test-Installed 'TrustedPublisher') {
    if (Test-FileTransferInstalled) {
        Say '・信頼された発行元：ファイル便のアプリが使うため、そのままにします。'
    } else {
        try {
            $store = New-Object System.Security.Cryptography.X509Certificates.X509Store('TrustedPublisher', 'CurrentUser')
            $store.Open('ReadWrite')
            try {
                foreach ($c in @($store.Certificates.Find('FindByThumbprint', $Thumbprint, $false))) {
                    if ($c.Thumbprint -eq $Thumbprint) { $store.Remove($c) }
                }
            } finally { $store.Close() }
            Say '・信頼された発行元：前のセットアップが入れた証明書を外しました（このアプリには要りません）。'
        } catch {
            Say '・信頼された発行元：前のセットアップが入れた証明書を外せませんでした（このまま続けます）。' 'Yellow'
        }
    }
}

# 3. Trusted Root (Windows asks the person; only [Yes] continues).
if (Test-Installed 'Root') {
    Say '・信頼されたルート証明機関：既に入っています。'
} else {
    Show-RootNotice
    try { Add-ToStore 'Root' $cert } catch { }
    if (-not (Test-Installed 'Root')) {
        Write-Host ''
        Say '［いいえ］が押されたため、ここで止めました。' 'Red'
        Say '拇印が上の番号と同じだったときは、このファイルをもう一度開いて［はい］を押してください。' 'Red'
        Say '番号が違ったときは、画面の写真を撮って管理者にご連絡ください。' 'Red'
        Write-Host ''
        Say 'この画面は閉じてかまいません。'
        return
    }
    Say '・信頼されたルート証明機関：入れました。'
}

# 4. Download the app and check it (SHA-256 from the server, then the signature).
Write-Host ''
Say 'アプリを取ってきています…'
$work = Join-Path $env:TEMP ('TeamTask-Setup-' + [Guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $work | Out-Null
try {
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $zip = Join-Path $work 'TeamTask.zip'
    $ProgressPreference = 'SilentlyContinue'
    Invoke-WebRequest -UseBasicParsing -Uri "$Base/TeamTask.zip" -OutFile $zip
    # Saved to a file: the server may send it as binary, and then .Content would be bytes.
    $shaFile = Join-Path $work 'TeamTask.zip.sha256'
    Invoke-WebRequest -UseBasicParsing -Uri "$Base/TeamTask.zip.sha256" -OutFile $shaFile
    $expected = (([IO.File]::ReadAllText($shaFile)).Trim() -split '\s+')[0].ToLowerInvariant()
} catch {
    Stop-Setup "アプリを取ってこられませんでした。ネットワークを確かめて、もう一度このファイルを開いてください。（$($_.Exception.Message)）"
    return
}
$actual = (Get-FileHash -LiteralPath $zip -Algorithm SHA256).Hash.ToLowerInvariant()
if ($actual -ne $expected) {
    Stop-Setup 'ダウンロードしたアプリが壊れています（SHA-256 が合いません）。もう一度このファイルを開いてください。'
    return
}

$stage = Join-Path $work 'app'
try {
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    [System.IO.Compression.ZipFile]::ExtractToDirectory($zip, $stage)
} catch {
    Stop-Setup 'アプリを展開できませんでした。'
    return
}
# Every file is checked: exactly these names and nothing else; TeamTask.exe signed with the certificate in this file;
# the WebView2 files signed by Microsoft; TeamTask.exe.config the one built with this exe (its SHA-256 is inside the
# signed exe, read from a copy of the bytes so the file is not locked).
$PackageFiles = @('TeamTask.exe', 'TeamTask.exe.config', 'Microsoft.Web.WebView2.Core.dll', 'Microsoft.Web.WebView2.WinForms.dll', 'WebView2Loader.dll')
$MicrosoftFiles = @('Microsoft.Web.WebView2.Core.dll', 'Microsoft.Web.WebView2.WinForms.dll', 'WebView2Loader.dll')
function Test-Package {
    $items = @(Get-ChildItem -LiteralPath $stage -Recurse -Force)
    if ($items.Count -ne $PackageFiles.Count) { return 'ファイルの数が違います' }
    foreach ($i in $items) {
        if ($i.PSIsContainer -or $PackageFiles -notcontains $i.Name) { return "知らないファイルがあります（$($i.Name)）" }
    }
    foreach ($name in $PackageFiles) {
        if (-not (Test-Path -LiteralPath (Join-Path $stage $name) -PathType Leaf)) { return "$name がありません" }
    }
    $exe = Join-Path $stage 'TeamTask.exe'
    $sig = Get-AuthenticodeSignature -LiteralPath $exe
    if ($sig.Status -ne 'Valid' -or -not $sig.SignerCertificate -or $sig.SignerCertificate.Thumbprint -ne $cert.Thumbprint) { return 'TeamTask.exe の署名が正しくありません' }
    foreach ($name in $MicrosoftFiles) {
        $s = Get-AuthenticodeSignature -LiteralPath (Join-Path $stage $name)
        $rdns = if ($s.SignerCertificate) { @($s.SignerCertificate.SubjectName.Format($true) -split "`r?`n" | ForEach-Object { $_.Trim() }) } else { @() }
        if ($s.Status -ne 'Valid' -or $rdns -cnotcontains 'O=Microsoft Corporation') { return "$name の署名が正しくありません" }
    }
    try {
        $asm = [Reflection.Assembly]::ReflectionOnlyLoad([IO.File]::ReadAllBytes($exe))
        $want = [string]$asm.GetType('TeamTask.BuildInfo', $true).GetField('ConfigSha256').GetRawConstantValue()
    } catch {
        return 'TeamTask.exe から設定ファイルの印を読めませんでした'
    }
    $have = (Get-FileHash -LiteralPath (Join-Path $stage 'TeamTask.exe.config') -Algorithm SHA256).Hash
    if (-not $want -or $have -ne $want) { return 'TeamTask.exe.config が作ったときのものと違います' }
    return $null
}
$problem = Test-Package
if ($problem) {
    Stop-Setup "アプリのファイルが正しくありません（$problem）。ここで止めます。"
    Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
    return
}
Say '・アプリ：ダウンロードして確かめました。'

# 5. Put it in place (stop a running copy first; it is started again at the end).
Get-Process -Name 'TeamTask' -ErrorAction SilentlyContinue | Where-Object { $_.Path -like "$InstallRoot\*" } | ForEach-Object {
    try { $_.CloseMainWindow() | Out-Null; $_.Kill(); $_.WaitForExit(10000) | Out-Null } catch { }
}
try {
    New-Item -ItemType Directory -Force -Path $InstallRoot | Out-Null
    $old = Join-Path $InstallRoot 'app-old'
    if (Test-Path -LiteralPath $old) { Remove-Item -LiteralPath $old -Recurse -Force }
    if (Test-Path -LiteralPath $AppDir) { Move-Item -LiteralPath $AppDir -Destination $old }
    Move-Item -LiteralPath $stage -Destination $AppDir
    if (Test-Path -LiteralPath $old) { Remove-Item -LiteralPath $old -Recurse -Force -ErrorAction SilentlyContinue }
} catch {
    Stop-Setup "アプリを入れられませんでした。（$($_.Exception.Message)）"
    return
} finally {
    Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue
}
Say "・アプリ：$AppDir に入れました。"

# 6. Shortcuts: Start menu, desktop, and Startup (starts in the notification area).
try {
    New-Shortcut (Join-Path ([Environment]::GetFolderPath('Programs')) $ShortcutName) ''
    New-Shortcut (Join-Path ([Environment]::GetFolderPath('Desktop')) $ShortcutName) ''
    New-Shortcut (Join-Path ([Environment]::GetFolderPath('Startup')) $ShortcutName) '--minimized'
    Say '・ショートカット：スタートメニュー、デスクトップ、スタートアップに作りました。'
} catch {
    Say "・ショートカットを作れませんでした（アプリは $AppDir\TeamTask.exe から開けます）。" 'Yellow'
}

# 7. Start the app.
Start-Process -FilePath (Join-Path $AppDir 'TeamTask.exe')
Write-Host ''
Say 'セットアップが終わりました。アプリが開いたら、管理者から届いた登録コードを入れてください。' 'Green'
Write-Host ''
Say 'この画面は閉じてかまいません。'
