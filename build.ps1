# Build script: 4fencingPackingList (FisherVC)
# Run: powershell -ExecutionPolicy Bypass -File .\build.ps1

$ErrorActionPreference = "Stop"
$ProjectRoot = $PSScriptRoot
Set-Location $ProjectRoot

Write-Host "=== 4fencingPackingList build v1.0.0 - FisherVC ===" -ForegroundColor Cyan

if (-not (Test-Path ".venv")) {
    Write-Host "Creating .venv ..."
    python -m venv .venv
}
$Python = Join-Path $ProjectRoot ".venv\Scripts\python.exe"
$Pip = Join-Path $ProjectRoot ".venv\Scripts\pip.exe"

Write-Host "Installing dependencies ..."
& $Pip install --upgrade pip -q
& $Pip install -r requirements.txt -q
& $Pip install pyinstaller -q

Write-Host "Running PyInstaller ..."
& $Python -m PyInstaller build.spec --noconfirm --clean
if ($LASTEXITCODE -ne 0) {
    throw "PyInstaller failed."
}

$ExePath = Join-Path $ProjectRoot "dist\4fencingPackingList\4fencingPackingList.exe"
if (-not (Test-Path $ExePath)) {
    throw "EXE not found: $ExePath"
}

Write-Host "EXE built: $ExePath" -ForegroundColor Green

$IsccCandidates = @(
    "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe",
    "$env:ProgramFiles\Inno Setup 6\ISCC.exe"
)
$Iscc = $IsccCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1

if ($Iscc) {
    Write-Host "Running Inno Setup ..."
    & $Iscc (Join-Path $ProjectRoot "installer.iss")
    if ($LASTEXITCODE -eq 0) {
        $Setup = Get-ChildItem (Join-Path $ProjectRoot "dist\installer") -Filter "*.exe" |
            Sort-Object LastWriteTime -Descending |
            Select-Object -First 1
        if ($Setup) {
            Write-Host "Installer: $($Setup.FullName)" -ForegroundColor Green
        }
    } else {
        Write-Warning "Inno Setup failed. Portable EXE is in dist\4fencingPackingList\"
    }
} else {
    Write-Host ""
    Write-Host "Inno Setup not found - installer skipped." -ForegroundColor Yellow
    Write-Host "Download: https://jrsoftware.org/isinfo.php" -ForegroundColor Yellow
    Write-Host "Then run: ISCC.exe installer.iss" -ForegroundColor Yellow
}

Write-Host ""
Write-Host "Done." -ForegroundColor Cyan
