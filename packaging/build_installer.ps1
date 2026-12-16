$ErrorActionPreference = "Stop"

$RootDir = Split-Path -Parent $PSScriptRoot
Set-Location $RootDir

Write-Host "[1/5] Generating multi-resolution assets\mahatitle.ico..."
python -c @"
from PIL import Image, ImageDraw
src = 'assets/jm_advocate_logo.png'
im = Image.open(src).convert('RGBA')
sizes = [(16,16),(24,24),(32,32),(48,48),(64,64),(128,128),(256,256)]
canvas = Image.new('RGBA', (256, 256), (11, 27, 52, 255))
im.thumbnail((208, 208), Image.Resampling.LANCZOS)
mask = Image.new('L', (256, 256), 0)
ImageDraw.Draw(mask).rounded_rectangle((0, 0, 255, 255), radius=48, fill=255)
bg = Image.new('RGBA', (256, 256), (0, 0, 0, 0))
bg.paste(canvas, (0, 0), mask)
bg.paste(im, ((256 - im.width) // 2, (256 - im.height) // 2), im)
bg.save('assets/mahatitle.ico', format='ICO', sizes=sizes)
"@
if ($LASTEXITCODE -ne 0) { throw "Icon generation failed." }

Write-Host "[2/5] Cleaning previous build/dist staging..."
Remove-Item -Recurse -Force (Join-Path $RootDir "build\MahaTitleAI") -ErrorAction SilentlyContinue
Remove-Item -Recurse -Force (Join-Path $RootDir "dist\MahaTitleAI") -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force (Join-Path $RootDir "dist_installer") | Out-Null

Write-Host "[3/5] Building PyInstaller bundle (dist\MahaTitleAI\MahaTitleAI.exe)..."
pyinstaller --noconfirm --clean (Join-Path $RootDir "packaging\MahaTitleAI.spec")
if ($LASTEXITCODE -ne 0) { throw "PyInstaller build failed." }

$BuiltExe = Join-Path $RootDir "dist\MahaTitleAI\MahaTitleAI.exe"
if (-not (Test-Path $BuiltExe)) { throw "Missing built EXE: $BuiltExe" }

Write-Host "[4/5] Verifying frozen EXE (--self-test against clean temp client data dir)..."
$TempDataDir = Join-Path ([System.IO.Path]::GetTempPath()) ("mahatitle_frozen_check_" + [Guid]::NewGuid().ToString("N").Substring(0, 8))
New-Item -ItemType Directory -Force $TempDataDir | Out-Null
try {
    $env:MAHATITLE_DATA_DIR = $TempDataDir
    $p = Start-Process -FilePath $BuiltExe -ArgumentList "--self-test", "--data-dir", $TempDataDir -Wait -PassThru -NoNewWindow
    $LogFile = Join-Path $TempDataDir "output\workbench_desktop.log"
    if (Test-Path $LogFile) {
        Write-Host "--- Frozen EXE log ---"
        Get-Content $LogFile
    }
    if ($p.ExitCode -ne 0) { throw "Frozen EXE --self-test exited with $($p.ExitCode)" }
    $DemoDocx = Join-Path $TempDataDir "output\Title_Investigation_Report_Demo_Case.docx"
    if (-not (Test-Path $DemoDocx)) { throw "Startup DOCX was not generated in $TempDataDir\output\" }
}
finally {
    Remove-Item Env:MAHATITLE_DATA_DIR -ErrorAction SilentlyContinue
    Remove-Item -Recurse -Force $TempDataDir -ErrorAction SilentlyContinue
}

Write-Host "[5/5] Compiling Inno Setup installer..."
$IsccCandidates = @(
    "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe",
    "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe",
    "$env:ProgramFiles\Inno Setup 6\ISCC.exe"
)
$IsccExe = $IsccCandidates | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $IsccExe) {
    $cmdIscc = Get-Command iscc -ErrorAction SilentlyContinue
    if ($cmdIscc) { $IsccExe = $cmdIscc.Source }
}
if (-not $IsccExe) { throw "Inno Setup 6 ISCC.exe not found." }

& $IsccExe (Join-Path $RootDir "packaging\MahaTitleAI_Setup.iss")
if ($LASTEXITCODE -ne 0) { throw "ISCC.exe compilation failed." }

Write-Host "Build Complete! Output in $RootDir\dist_installer\"
Get-ChildItem (Join-Path $RootDir "dist_installer\*.exe") | Select-Object Name, @{N="SizeMB";E={[math]::Round($_.Length/1MB,1)}}, LastWriteTime
