$ErrorActionPreference = "Stop"
$expectedHash = "e3582053d55ecbf104fa19aee95fd6f7c2d04aead42173aa0cde97ab4ae35e7e"
$installDir = Join-Path $env:USERPROFILE "wp"
$repoUrl = "https://github.com/sharmacomputer/wp.git"

Write-Host "====================================================" -ForegroundColor Cyan
Write-Host "  WHATSAPP AUTO-PRINTER - INSTALLER" -ForegroundColor Cyan
Write-Host "====================================================" -ForegroundColor Cyan

function Get-Sha256($text) {
    $sha = [System.Security.Cryptography.SHA256]::Create()
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($text)
    $hash = $sha.ComputeHash($bytes)
    return ([System.BitConverter]::ToString($hash) -replace '-', '').ToLower()
}

$verified = $false
for ($i = 1; $i -le 3; $i++) {
    $sec = Read-Host "Enter Install Password (Attempt $i/3)" -AsSecureString
    $ptr = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($sec)
    try { $plain = [System.Runtime.InteropServices.Marshal]::PtrToStringAuto($ptr) }
    finally { [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($ptr) }

    if ((Get-Sha256 $plain.Trim()) -eq $expectedHash) {
        Write-Host "[OK] Password verified!`n" -ForegroundColor Green
        $verified = $true
        break
    }
    Write-Host "[ERROR] Wrong password." -ForegroundColor Red
}
if (-not $verified) {
    Write-Host "[LOCKED] Installation cancelled." -ForegroundColor Red
    exit 1
}

function Ensure-Cmd($cmd, $wingetId, $label) {
    $found = Get-Command $cmd -ErrorAction SilentlyContinue
    if (-not $found -or $found.Source -like "*WindowsApps*") {
        Write-Host "[INSTALL] Installing $label via winget..." -ForegroundColor Yellow
        winget install --id $wingetId -e --accept-package-agreements --accept-source-agreements
        $env:Path = [System.Environment]::GetEnvironmentVariable("Path","Machine") + ";" + [System.Environment]::GetEnvironmentVariable("Path","User")
    } else {
        Write-Host "[OK] $label is already installed." -ForegroundColor Green
    }
}

Ensure-Cmd "git" "Git.Git" "Git"
Ensure-Cmd "node" "OpenJS.NodeJS.LTS" "Node.js LTS"
Ensure-Cmd "python" "Python.Python.3.12" "Python 3.12"

Write-Host "`n[1/5] Installing Python Pillow (for smart crop)..." -ForegroundColor Cyan
python -m pip install --quiet pillow

Write-Host "[2/5] Downloading from GitHub to $installDir..." -ForegroundColor Cyan
if (Test-Path (Join-Path $installDir ".git")) {
    git -C $installDir pull
} else {
    git clone $repoUrl $installDir
}

Write-Host "[3/5] Installing Node.js dependencies (npm install)..." -ForegroundColor Cyan
Push-Location $installDir
cmd /c "npm install --no-audit --no-fund"
Pop-Location

Write-Host "[4/5] Configuring config.json..." -ForegroundColor Cyan
$cfgPath = Join-Path $installDir "config.json"
if (-not (Test-Path $cfgPath)) {
    Copy-Item (Join-Path $installDir "config.example.json") $cfgPath
    $secHub = Read-Host "Set Hub/QR Password (hidden, Enter = 1234)" -AsSecureString
    $ptrHub = [System.Runtime.InteropServices.Marshal]::SecureStringToBSTR($secHub)
    try { $hubPass = [System.Runtime.InteropServices.Marshal]::PtrToStringAuto($ptrHub).Trim() }
    finally { [System.Runtime.InteropServices.Marshal]::ZeroFreeBSTR($ptrHub) }
    if ([string]::IsNullOrWhiteSpace($hubPass)) { $hubPass = "1234" }
    $cfg = Get-Content $cfgPath -Raw | ConvertFrom-Json
    $cfg.setupPassword = $hubPass
    $cfg | ConvertTo-Json -Depth 5 | Set-Content $cfgPath -Encoding UTF8
}

Write-Host "[5/5] Setting up CMD command 'waprint' & Boot Auto-Start..." -ForegroundColor Cyan
$userPath = [System.Environment]::GetEnvironmentVariable("Path", "User")
if ($userPath -notlike "*$installDir*") {
    [System.Environment]::SetEnvironmentVariable("Path", "$userPath;$installDir", "User")
    $env:Path += ";$installDir"
}

$vbsContent = @"
Set WshShell = CreateObject("WScript.Shell")
WshShell.CurrentDirectory = "$installDir"
WshShell.Run "cmd.exe /c start-service.bat --background", 0, False
"@
$vbsLocal = Join-Path $installDir "start-background.vbs"
Set-Content -Path $vbsLocal -Value $vbsContent -Encoding ASCII
$startupVbs = Join-Path $env:APPDATA "Microsoft\Windows\Start Menu\Programs\Startup\WhatsAppAutoPrinter.vbs"
Copy-Item $vbsLocal $startupVbs -Force

$makeShortcut = (Read-Host "Create Desktop shortcut? (Y/N, default N)").Trim().ToUpper()
if ($makeShortcut -eq "Y") {
    $ws = New-Object -ComObject WScript.Shell
    $lnk = $ws.CreateShortcut((Join-Path ([Environment]::GetFolderPath("Desktop")) "WhatsApp Auto Printer.lnk"))
    $lnk.TargetPath = Join-Path $installDir "start-service.bat"
    $lnk.WorkingDirectory = $installDir
    $lnk.IconLocation = "$env:SystemRoot\System32\shell32.dll,16"
    $lnk.Save()
    Write-Host "[OK] Desktop shortcut created." -ForegroundColor Green
} else {
    Write-Host "[OK] No Desktop shortcut created. Use 'waprint' in CMD anytime!" -ForegroundColor Green
}

Write-Host "`n====================================================" -ForegroundColor Green
Write-Host " [SUCCESS] Installed! CMD Commands:" -ForegroundColor Green
Write-Host "   waprint      -> Open Hub (Menu / QR / Settings)" -ForegroundColor White
Write-Host "   waprint bg   -> Start silently in background" -ForegroundColor White
Write-Host "   waprint log  -> View recent print logs" -ForegroundColor White
Write-Host "   waprint stop -> Stop background service" -ForegroundColor White
Write-Host "====================================================" -ForegroundColor Green
cmd /c "cd /d $installDir && start-service.bat"
