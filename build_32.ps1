$ErrorActionPreference = "Stop"
$Path = $PSScriptRoot
$Installer = "$Path\python-3.8.10.exe"
$InstallDir = "$Path\Python38_32"

Write-Host "== Starting Automated 32-bit Builder =="
Write-Host "Working Directory: $Path"

if (-not (Test-Path $Installer)) {
    Write-Host "1. Downloading Python 3.8.10 (32-bit) installer..."
    Invoke-WebRequest -Uri "https://www.python.org/ftp/python/3.8.10/python-3.8.10.exe" -OutFile $Installer
} else {
    Write-Host "1. Installer already exists."
}

if (-not (Test-Path "$InstallDir\python.exe")) {
    Write-Host "2. Installing Python silently to isolated folder: $InstallDir"
    $InstallArgs = "/quiet InstallAllUsers=0 TargetDir=`"$InstallDir`" PrependPath=0 Include_test=0"
    $Proc = Start-Process -FilePath $Installer -ArgumentList $InstallArgs -PassThru -Wait
    if ($Proc.ExitCode -ne 0) {
        Write-Host "Warning: Installer exited with code $($Proc.ExitCode)."
    }
} else {
    Write-Host "2. Python already installed at $InstallDir"
}

$PyExe = "$InstallDir\python.exe"
if (-not (Test-Path $PyExe)) {
    Write-Host "Error: python.exe not found at $PyExe"
    exit 1
}

Write-Host "3. Verifying Python architecture..."
& $PyExe -c "import struct, sys; print('Python Version: ' + sys.version.split(' ')[0]); print('Is 32-bit: ', struct.calcsize('P') * 8 == 32)"

Write-Host "4. Installing dependencies (this may take a minute)..."
& $PyExe -m pip install --quiet --upgrade pip
& $PyExe -m pip install --quiet customtkinter openpyxl selenium hijridate pyinstaller pillow

Write-Host "5. Clearing old build artifacts..."
if (Test-Path "$Path\build") { Remove-Item -Recurse -Force "$Path\build" }
if (Test-Path "$Path\dist") { Remove-Item -Recurse -Force "$Path\dist" }

Write-Host "6. Compiling the 32-bit Executable..."
Set-Location -Path $Path
# Run the existing build python script
& $PyExe build.py

Write-Host "== Finished Successfully! =="
