# Build a portable autoemed folder on the Windows embeddable Python (no install, no compiler).
# Output: dist\autoemed-<VERSION>-embed\ and dist\autoemed-<VERSION>-embed.zip
# Run on Windows from the repo root: .\build_embed.ps1
#
# The embeddable package has no Tcl/Tk, so Tkinter comes from a full Python of the same minor
# version (-TkPython, default: `uv python find`). The Nuitka build (build_app.ps1) is unchanged.

param(
    [string]$PythonVersion = "3.10.11",   # last 3.10 release with an embeddable zip
    [string]$TkPython = ""                # python.exe of a full 3.10 install that has Tkinter
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"  # Invoke-WebRequest is very slow with the progress bar

$Root = $PSScriptRoot
$Minor = ($PythonVersion -split "\.")[0..1] -join "."      # 3.10
$Tag = $Minor -replace "\.", ""                            # 310
$Version = (Select-String -Path "$Root\main.py" -Pattern '^VERSION = "(.+)"').Matches[0].Groups[1].Value
$Name = "autoemed-$Version-embed"
$Out = Join-Path $Root "dist\$Name"
$Py = Join-Path $Out "python"
$Cache = Join-Path $Root "build\embed-cache"

function Step($msg) { Write-Host "==> $msg" }
function Check-Exit($what) { if ($LASTEXITCODE -ne 0) { throw "$what failed (exit code $LASTEXITCODE)" } }

# 1. Embeddable Python
Step "Embeddable Python $PythonVersion"
New-Item -ItemType Directory -Force -Path $Cache | Out-Null
$Zip = Join-Path $Cache "python-$PythonVersion-embed-amd64.zip"
if (-not (Test-Path $Zip)) {
    # download to .part first, so a broken download never stays in the cache
    Invoke-WebRequest "https://www.python.org/ftp/python/$PythonVersion/python-$PythonVersion-embed-amd64.zip" -OutFile "$Zip.part"
    Move-Item -Force "$Zip.part" $Zip
}
if (Test-Path $Out) { Remove-Item -Recurse -Force $Out }
Expand-Archive $Zip -DestinationPath $Py

# 2. Tkinter from a full Python of the same minor version
Step "Tkinter"
if (-not $TkPython) {
    $Found = uv python find $Minor
    Check-Exit "uv python find $Minor"
    $TkPython = "$Found".Trim()
}
$TkInfo = & $TkPython -c "import sys, struct; print(sys.base_prefix); print('%d.%d' % sys.version_info[:2]); print(struct.calcsize('P') * 8)"
Check-Exit "$TkPython"
$TkPrefix, $TkMinor, $TkBits = $TkInfo
if ($TkMinor -ne $Minor -or $TkBits -ne "64") {
    throw "-TkPython must be a 64-bit Python $Minor, got $TkMinor ($TkBits-bit): $TkPython"
}
$TkFiles = @("DLLs\_tkinter.pyd", "DLLs\tcl86t.dll", "DLLs\tk86t.dll", "Lib\tkinter", "tcl")
foreach ($f in $TkFiles) {
    if (-not (Test-Path (Join-Path $TkPrefix $f))) { throw "$TkPrefix has no $f; pass -TkPython <python.exe of a full $Minor install with Tkinter>" }
}
Copy-Item "$TkPrefix\DLLs\_tkinter.pyd", "$TkPrefix\DLLs\tcl86t.dll", "$TkPrefix\DLLs\tk86t.dll" $Py
New-Item -ItemType Directory -Force -Path "$Py\Lib" | Out-Null
Copy-Item -Recurse "$TkPrefix\Lib\tkinter" "$Py\Lib\tkinter"
Copy-Item -Recurse "$TkPrefix\tcl" "$Py\tcl"   # tkinter\_fix.py finds it at sys.base_prefix\tcl

# 3. Runtime packages (no nuitka, no dev tools), as Windows wheels from uv.lock
Step "Packages"
$Req = Join-Path $Cache "requirements.txt"
uv export --project $Root --frozen --no-dev --no-hashes --no-emit-project --no-emit-package nuitka -o $Req | Out-Null
Check-Exit "uv export"
uv pip install --target "$Py\Lib\site-packages" --python-platform x86_64-pc-windows-msvc --python-version $Minor -r $Req
Check-Exit "uv pip install"
# selenium ships Selenium Manager for every OS; keep only the Windows one
Remove-Item -Recurse -Force "$Py\Lib\site-packages\selenium\webdriver\common\linux", "$Py\Lib\site-packages\selenium\webdriver\common\macos" -ErrorAction SilentlyContinue

# 4. Import paths: the ._pth file replaces sys.path in the embeddable Python
Step "python$Tag._pth"
Set-Content -Encoding ascii -Path "$Py\python$Tag._pth" -Value @(
    "python$Tag.zip", ".", "Lib", "Lib\site-packages", "..\app", "import site"
)

# 5. App and launcher; log.txt and run_logs\ go next to the launcher, so the folder must be writable
Step "App"
New-Item -ItemType Directory -Force -Path "$Out\app" | Out-Null
Copy-Item "$Root\main.py" "$Out\app"
if (Test-Path "$Root\icon.ico") { Copy-Item "$Root\icon.ico" "$Out\app" }
Set-Content -Encoding ascii -Path "$Out\autoemed.bat" -Value @(
    "@echo off",
    "cd /d `"%~dp0`"",
    "start `"`" `"%~dp0python\pythonw.exe`" `"%~dp0app\main.py`""   # GUI only; run the Smoke Test with uv
)

# 6. Check that every import works in the built folder: opens a hidden Tk window (needs a desktop session), no browser
Step "Import check"
Get-ChildItem -Path $Out -Recurse -Directory -Filter "__pycache__" | Remove-Item -Recurse -Force
$Tmp = Join-Path ([System.IO.Path]::GetTempPath()) "autoemed-embed-check"
New-Item -ItemType Directory -Force -Path $Tmp | Out-Null
Push-Location $Tmp   # importing main writes log.txt in the working directory
try {
    & "$Py\python.exe" -c "import tkinter, main; r = tkinter.Tk(); r.withdraw(); print('Tcl/Tk', r.eval('info patchlevel'), '| autoemed', main.VERSION); r.destroy()"
    Check-Exit "Import check"
} finally {
    Pop-Location
    Remove-Item -Recurse -Force $Tmp
}
Get-ChildItem -Path $Out -Recurse -Directory -Filter "__pycache__" | Remove-Item -Recurse -Force

# 7. Zip
Step "Zip"
$OutZip = Join-Path $Root "dist\$Name.zip"
if (Test-Path $OutZip) { Remove-Item -Force $OutZip }
Compress-Archive -Path $Out -DestinationPath $OutZip
$MB = { param($p) "{0:N1} MB" -f ((Get-ChildItem $p -Recurse -File | Measure-Object Length -Sum).Sum / 1MB) }
Write-Host "Build complete: $Out ($(& $MB $Out)), $OutZip ($("{0:N1} MB" -f ((Get-Item $OutZip).Length / 1MB)))"
Write-Host "Run: autoemed.bat (Chrome must be installed)"
