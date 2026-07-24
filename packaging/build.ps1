param(
    [switch]$Clean
)

$ErrorActionPreference = "Stop"
$ProjectRoot = Split-Path -Parent $PSScriptRoot
$VenvPath = Join-Path $ProjectRoot ".venv"
$PythonExe = Join-Path $VenvPath "Scripts\python.exe"

Set-Location $ProjectRoot

if ($Clean) {
    $buildDir = Join-Path $ProjectRoot "build"
    $distDir = Join-Path $ProjectRoot "dist"
    if (Test-Path -LiteralPath $buildDir) {
        Remove-Item -LiteralPath $buildDir -Recurse -Force
    }
    if (Test-Path -LiteralPath $distDir) {
        Remove-Item -LiteralPath $distDir -Recurse -Force
    }
}

if (-not (Test-Path -LiteralPath $PythonExe)) {
    $VenvCreated = $false
    try {
        py -3.11 -m venv $VenvPath
        $VenvCreated = $true
    } catch {
        Write-Host "Python 3.11 launcher was not available; falling back to current python."
    }
    if (-not $VenvCreated) {
        python -m venv $VenvPath
    }
}

& $PythonExe -m pip install --upgrade pip
& $PythonExe -m pip install -e . pyinstaller
& $PythonExe -m PyInstaller packaging\sn-automail-gui.spec --clean --noconfirm

Write-Host "Built: $ProjectRoot\dist\SN AutoMail.exe"
