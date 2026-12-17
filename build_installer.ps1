$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8

$projectRoot = $PSScriptRoot
Set-Location $projectRoot

function Invoke-NativeWithTimeout {
    param(
        [Parameter(Mandatory = $true)][string]$FilePath,
        [Parameter(Mandatory = $true)][string[]]$ArgumentList,
        [Parameter(Mandatory = $true)][string]$StageName,
        [int]$TimeoutSeconds = 1200,
        [string]$LogPrefix = "build"
    )

    $logDir = Join-Path $env:TEMP "SablinFieldNote-build-logs"
    New-Item -ItemType Directory -Force -Path $logDir | Out-Null
    $stdoutPath = Join-Path $logDir ($LogPrefix + "-stdout.log")
    $stderrPath = Join-Path $logDir ($LogPrefix + "-stderr.log")

    Write-Host ("[{0}] {1}" -f (Get-Date -Format "HH:mm:ss"), $StageName)
    $process = Start-Process `
        -FilePath $FilePath `
        -ArgumentList $ArgumentList `
        -PassThru `
        -NoNewWindow `
        -RedirectStandardOutput $stdoutPath `
        -RedirectStandardError $stderrPath

    if (-not $process.WaitForExit($TimeoutSeconds * 1000)) {
        Stop-Process -Id $process.Id -Force
        throw ("{0}: превышено время ожидания ({1} мин). Логи: {2}" -f
            $StageName,
            [math]::Ceiling($TimeoutSeconds / 60),
            $logDir)
    }

    if (Test-Path $stdoutPath) {
        Get-Content $stdoutPath -Tail 20 -ErrorAction SilentlyContinue
    }
    $exitCode = $process.ExitCode
    if ($null -eq $exitCode) {
        $exitCode = 0
    }
    if ($exitCode -ne 0) {
        if (Test-Path $stderrPath) {
            Get-Content $stderrPath -Tail 20 -ErrorAction SilentlyContinue
        }
        throw ("{0}: завершился с кодом {1}. Логи: {2}" -f
            $StageName, $exitCode, $logDir)
    }
}

$venvPython = Join-Path $projectRoot ".venv-build\Scripts\python.exe"
if (-not (Test-Path $venvPython)) {
    Invoke-NativeWithTimeout `
        -FilePath "py" `
        -ArgumentList @("-3", "-m", "venv", ".venv-build") `
        -StageName "Создание сборочного окружения" `
        -TimeoutSeconds 300 `
        -LogPrefix "venv"
}

Invoke-NativeWithTimeout `
    -FilePath $venvPython `
    -ArgumentList @("-m", "pip", "install", "-r", "requirements.txt", "-r", "requirements-build.txt") `
    -StageName "Установка зависимостей сборки" `
    -TimeoutSeconds 600 `
    -LogPrefix "pip"
Invoke-NativeWithTimeout `
    -FilePath $venvPython `
    -ArgumentList @(
        "-c",
        "from PIL import Image, ImageDraw, ImageFont; from pathlib import Path; p=Path('assets'); p.mkdir(exist_ok=True); s=256; image=Image.new('RGBA',(s,s),(0,0,0,0)); d=ImageDraw.Draw(image); d.rounded_rectangle((8,8,248,248),radius=52,fill='#111827',outline='#7C9CF5',width=10); font=ImageFont.truetype('segoeui.ttf',104); box=d.textbbox((0,0),'FN',font=font); d.text(((s-(box[2]-box[0]))/2,(s-(box[3]-box[1]))/2-box[1]),'FN',font=font,fill='#F8FAFC'); image.save(p/'app.ico',format='ICO',sizes=[(16,16),(24,24),(32,32),(48,48),(64,64),(128,128),(256,256)])"
    ) `
    -StageName "Подготовка значка" `
    -TimeoutSeconds 120 `
    -LogPrefix "icon"
if (Test-Path (Join-Path $projectRoot "fieldnote.db")) {
    Invoke-NativeWithTimeout `
        -FilePath $venvPython `
        -ArgumentList @("create_clean_database.py") `
        -StageName "Создание шаблона базы данных" `
        -TimeoutSeconds 300 `
        -LogPrefix "database"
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
Invoke-NativeWithTimeout `
    -FilePath $venvPython `
    -ArgumentList @(
        "-m", "PyInstaller",
        "--clean", "--noconfirm",
        "--workpath", $buildPath,
        "--distpath", $distPath,
        "SablinsFieldNote.spec"
    ) `
    -StageName "Сборка приложения PyInstaller" `
    -TimeoutSeconds 1800 `
    -LogPrefix "pyinstaller"
Remove-Item -LiteralPath $buildPath -Recurse -Force

$installerDir = Join-Path $projectRoot "installer"
New-Item -ItemType Directory -Force -Path $installerDir | Out-Null
$portableArchive = Join-Path $installerDir "Sablin's FieldNote-Portable.zip"
if (Test-Path $portableArchive) {
    Remove-Item -LiteralPath $portableArchive
}
Write-Host ("[{0}] Создание переносимого архива" -f (Get-Date -Format "HH:mm:ss"))
Add-Type -AssemblyName System.IO.Compression.FileSystem
Add-Type -AssemblyName System.IO.Compression
$sourceFolder = Join-Path $distPath "Sablin's FieldNote"
$zipArchive = [System.IO.Compression.ZipFile]::Open(
    $portableArchive,
    [System.IO.Compression.ZipArchiveMode]::Create
)
try {
    $directories = [System.Collections.Stack]::new()
    $directories.Push([PSCustomObject]@{
        SourcePath = $sourceFolder
        RelativePath = ""
    })
    while ($directories.Count -gt 0) {
        $directory = $directories.Pop()
        foreach ($file in Get-ChildItem -LiteralPath $directory.SourcePath -File) {
            $relativePath = if ($directory.RelativePath) {
                $directory.RelativePath + "/" + $file.Name
            } else {
                $file.Name
            }
            $entryName = "Sablin's Field Note/" + $relativePath
        [System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile(
            $zipArchive,
            $file.FullName,
            $entryName,
            [System.IO.Compression.CompressionLevel]::Optimal
        ) | Out-Null
        }
        foreach ($childDirectory in Get-ChildItem -LiteralPath $directory.SourcePath -Directory) {
            $childRelativePath = if ($directory.RelativePath) {
                $directory.RelativePath + "/" + $childDirectory.Name
            } else {
                $childDirectory.Name
            }
            $directories.Push([PSCustomObject]@{
                SourcePath = $childDirectory.FullName
                RelativePath = $childRelativePath
            })
        }
    }
}
finally {
    $zipArchive.Dispose()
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

Invoke-NativeWithTimeout `
    -FilePath $isccPath `
    -ArgumentList @("/DDistDir=$distPath", "SablinsFieldNote.iss") `
    -StageName "Создание INNO Setup установщика" `
    -TimeoutSeconds 900 `
    -LogPrefix "inno"

Write-Host "Done: installer\SablinsFieldNote-Setup-1.0.2.exe"
