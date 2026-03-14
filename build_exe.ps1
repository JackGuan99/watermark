param(
    [string]$EnvName = "ppt_mask_env",
    [string]$AppName = "PPTWatermarkApp_v2.1"
)

$ErrorActionPreference = "Stop"

# Resolve target conda env prefix.
$prefixOutput = conda run -n $EnvName python -c "import sys; print(sys.prefix)"
$envPrefix = (($prefixOutput | Where-Object { $_ -and $_.Trim() -ne "" } | Select-Object -Last 1).Trim())
if (-not $envPrefix) {
    throw "Failed to resolve conda env prefix for: $EnvName"
}
if (-not (Test-Path $envPrefix)) {
    throw "Conda env prefix not found: $envPrefix"
}

$envPython = Join-Path $envPrefix "python.exe"
$envPyInstaller = Join-Path $envPrefix "Scripts\pyinstaller.exe"
if (-not (Test-Path $envPython)) {
    throw "python.exe not found: $envPython"
}

# Resolve base conda installation and expose Tcl/Tk paths for Tk runtime checks.
$condaExe = (Get-Command conda).Source
$condaRoot = Split-Path (Split-Path $condaExe -Parent) -Parent
$tclPath = Join-Path $condaRoot "Library\lib\tcl8.6"
$tkPath = Join-Path $condaRoot "Library\lib\tk8.6"
if ((Test-Path $tclPath) -and (Test-Path $tkPath)) {
    $env:TCL_LIBRARY = $tclPath
    $env:TK_LIBRARY = $tkPath
    Write-Host "Using Tcl: $tclPath"
    Write-Host "Using Tk:  $tkPath"
}

Write-Host "Checking build dependencies in conda env: $EnvName"
& $envPython -c "import PyInstaller" *> $null
if ($LASTEXITCODE -ne 0) {
    Write-Host "Installing build dependencies"
    & $envPython -m pip install -r requirements-build.txt
} else {
    Write-Host "PyInstaller found, skip install"
}

Write-Host "Building EXE with PyInstaller"
& $envPyInstaller --noconfirm --clean --onefile --windowed --name $AppName ppt_watermark_gui.py

$exePath = Join-Path (Get-Location) "dist\$AppName.exe"
if (-not (Test-Path $exePath)) {
    throw "Build failed: EXE not found at $exePath"
}

Write-Host "Build done: $exePath"

