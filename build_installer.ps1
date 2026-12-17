$ErrorActionPreference = "Stop"

$projectRoot = $PSScriptRoot
Set-Location $projectRoot

$venvPython = Join-Path $projectRoot ".venv-build\Scripts\python.exe"
if (-not (Test-Path $venvPython)) {
    py -3 -m venv .venv-build 2>&1
    if ($LASTEXITCODE -ne 0) {
        throw "Build environment creation failed."
    }
}

& $venvPython -m pip install --upgrade pip 2>&1
& $venvPython -m pip install -r requirements.txt -r requirements-build.txt 2>&1
& $venvPython -c "from PIL import Image, ImageDraw, ImageFont; from pathlib import Path; p=Path('assets'); p.mkdir(exist_ok=True); s=256; image=Image.new('RGBA',(s,s),(0,0,0,0)); d=ImageDraw.Draw(image); d.rounded_rectangle((8,8,248,248),radius=52,fill='#111827',outline='#7C9CF5',width=10); font=ImageFont.truetype('segoeui.ttf',104); box=d.textbbox((0,0),'FN',font=font); d.text(((s-(box[2]-box[0]))/2,(s-(box[3]-box[1]))/2-box[1]),'FN',font=font,fill='#F8FAFC'); image.save(p/'app.ico',format='ICO',sizes=[(16,16),(24,24),(32,32),(48,48),(64,64),(128,128),(256,256)])" 2>&1
if (Test-Path (Join-Path $projectRoot "fieldnote.db")) {
    & $venvPython create_clean_database.py 2>&1
    if ($LASTEXITCODE -ne 0) {
        throw "Clean database creation failed."
    }
}
if (-not (Test-Path (Join-Path $projectRoot "fieldnote-template.db"))) {
    throw "Clean database template is missing."
}
$buildPath = Join-Path $env:TEMP ("SablinFieldNote-build-" + $PID)
$distPath = Join-Path $env:TEMP ("SablinFieldNote-dist-" + $PID)
foreach ($path in @($buildPath, $distPath)) {
    if (Test-Path $path) {
        Remove-Item -LiteralPath $path -Recurse -Force
    }
}
& $venvPython -m PyInstaller --clean --noconfirm --workpath $buildPath --distpath $distPath SablinsFieldNote.spec 2>&1
if ($LASTEXITCODE -ne 0) {
    throw "PyInstaller build failed."
}
Remove-Item -LiteralPath $buildPath -Recurse -Force

$installerDir = Join-Path $projectRoot "installer"
New-Item -ItemType Directory -Force -Path $installerDir | Out-Null
$portableArchive = Join-Path $installerDir "Sablin's FieldNote-Portable.zip"
if (Test-Path $portableArchive) {
    Remove-Item -LiteralPath $portableArchive
}
& tar.exe -a -c -f $portableArchive -C $distPath "Sablin's FieldNote" 2>&1
if ($LASTEXITCODE -ne 0) {
    throw "Portable archive creation failed."
}

$iscc = Get-Command iscc.exe -ErrorAction SilentlyContinue
if ($iscc) {
    $isccPath = $iscc.Source
}
if (-not $iscc) {
    $isccFile = Get-ChildItem -Path @(
        "${env:ProgramFiles}\Inno Setup 7",
        "${env:ProgramFiles(x86)}\Inno Setup 7",
        "${env:ProgramFiles}\Inno Setup 6",
        "${env:ProgramFiles(x86)}\Inno Setup 6"
    ) -Filter ISCC.exe -File -ErrorAction SilentlyContinue |
        Select-Object -First 1
    if ($isccFile) {
        $isccPath = $isccFile.FullName
    }
}
if (-not $isccPath) {
    Write-Warning "Inno Setup Compiler (iscc.exe) was not found. Portable package was created."
    Write-Host "Done: installer\Sablin's FieldNote-Portable.zip"
    exit 0
}

& $isccPath "/DDistDir=$distPath" SablinsFieldNote.iss 2>&1
if ($LASTEXITCODE -ne 0) {
    throw "Installer creation failed."
}

Write-Host "Done: installer\SablinsFieldNote-Setup-1.0.2.exe"
