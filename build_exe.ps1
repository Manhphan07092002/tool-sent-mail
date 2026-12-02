param(
    [switch]$UpdateDeps,
    [switch]$Clean
)

$ErrorActionPreference = "Stop"
Set-Location -Path $PSScriptRoot

function Invoke-NativeStep {
    param(
        [Parameter(Mandatory = $true)][scriptblock]$Command,
        [Parameter(Mandatory = $true)][string]$ErrorMessage
    )
    & $Command
    if ($LASTEXITCODE -ne 0) {
        throw "$ErrorMessage (exit code $LASTEXITCODE)"
    }
}

$venvDir = Join-Path $PSScriptRoot ".venv"
$venvPy = Join-Path $venvDir "Scripts\python.exe"
$venvPyInstaller = Join-Path $venvDir "Scripts\pyinstaller.exe"

$needInstall = $UpdateDeps -or (-not (Test-Path $venvPyInstaller))
if (-not (Test-Path $venvPy)) {
    Write-Host "==> Creating clean virtual environment (.venv)..." -ForegroundColor Cyan
    Invoke-NativeStep { python -m venv $venvDir } "Failed to create .venv"
    $needInstall = $true
}

if ($needInstall) {
    Write-Host "==> Installing project dependencies + PyInstaller..." -ForegroundColor Cyan
    Invoke-NativeStep { & $venvPy -m pip install --upgrade pip } "Failed to upgrade pip"
    Invoke-NativeStep { & $venvPy -m pip install -r requirements.txt pyinstaller==6.22.3 } "Failed to install dependencies"
}

if (-not (Test-Path (Join-Path $PSScriptRoot "assets\app_icon.ico"))) {
    Invoke-NativeStep {
        & $venvPy -c "from PIL import Image; img = Image.open('assets/favicon.png').convert('RGBA'); img.save('assets/app_icon.ico', format='ICO', sizes=[(16,16),(32,32),(48,48),(64,64),(128,128),(256,256)])"
    } "Failed to generate app_icon.ico"
}

$outDir = Join-Path $PSScriptRoot "dist\PayslipAutomation"
if (Test-Path $outDir) {
    for ($attempt = 1; $attempt -le 5; $attempt++) {
        Remove-Item -Recurse -Force $outDir -ErrorAction SilentlyContinue
        if (-not (Test-Path $outDir)) { break }
        Start-Sleep -Milliseconds 500
    }
    if (Test-Path $outDir) {
        throw "Cannot clean $outDir — close PayslipAutomation.exe or Explorer windows inside dist and retry"
    }
}

Write-Host "==> Building clean portable EXE folder (--onedir)..." -ForegroundColor Cyan
$pyiArgs = @("--noconfirm")
if ($Clean) { $pyiArgs += "--clean" }
$pyiArgs += "PayslipAutomation.spec"
Invoke-NativeStep { & $venvPyInstaller @pyiArgs } "PyInstaller build failed"
New-Item -ItemType Directory -Force -Path (Join-Path $outDir "payslips") | Out-Null
Copy-Item -Force (Join-Path $PSScriptRoot ".env.example") (Join-Path $outDir ".env.example")

$isccCandidates = @(
    "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe",
    "C:\Program Files (x86)\Inno Setup 6\ISCC.exe",
    "C:\Program Files\Inno Setup 6\ISCC.exe"
)
$iscc = $isccCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1
if ($iscc) {
    Write-Host "==> Compiling Windows Setup Installer (PayslipAutomation_Setup.exe)..." -ForegroundColor Cyan
    for ($attempt = 1; $attempt -le 3; $attempt++) {
        & $iscc (Join-Path $PSScriptRoot "installer.iss")
        if ($LASTEXITCODE -eq 0) { break }
        if ($attempt -eq 3) {
            throw "Inno Setup compilation failed (close PayslipAutomation_Setup.exe if open) (exit code $LASTEXITCODE)"
        }
        Start-Sleep -Seconds 2
    }
    Write-Host "`n==> Setup Installer ready: $(Join-Path $PSScriptRoot 'dist\PayslipAutomation_Setup.exe')" -ForegroundColor Green
} else {
    Write-Warning "Inno Setup 6 (ISCC.exe) not found; portable folder generated at $outDir"
}
