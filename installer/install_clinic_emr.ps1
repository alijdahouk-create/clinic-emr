# Installs (or updates) Clinic EMR for the current Windows user - no admin rights needed.
#   1. Python 3.12 (per user) if it is missing, and the packages in requirements.txt
#   2. the program: ClinicEMR.zip next to the installer if there is one, else the latest version from GitHub
#   3. into %USERPROFILE%\ClinicEMR-app (data and settings stay in %USERPROFILE%\ClinicEMRData - never touched here)
#   4. desktop shortcut + start-at-logon service, then opens Clinic EMR (its setup wizard opens by itself)
# Run again any time to update: data, settings and logins are kept.
# A second clinic on the same PC:  install_clinic_emr.ps1 -Clinic "Name"  (its own program folder, data folder,
# port and shortcuts "Clinic EMR - Name"; the first installation is not touched). Run it again the same way to update.
param([switch]$NoStart, [switch]$NoShortcuts, [string]$AppDir = "", [string]$Clinic = "")
$ErrorActionPreference = "Stop"
$ProgressPreference = "SilentlyContinue"

# where the program comes from when there is no ClinicEMR.zip next to this installer (set when the repo is made)
$RepoZip = "https://github.com/alijdahouk-create/clinic-emr/raw/main/ClinicEMR.zip"
$PyVersion = "3.12.7"

$Here = Split-Path -Parent $MyInvocation.MyCommand.Path
$Slug = ($Clinic -replace '[^A-Za-z0-9]+', '-').Trim('-')
if ($Clinic -and -not $Slug) { throw "Use letters or numbers in the clinic name (-Clinic)." }
$App = if ($AppDir) { $AppDir } elseif ($Slug) { Join-Path $env:USERPROFILE "ClinicEMR-app-$Slug" } else { Join-Path $env:USERPROFILE "ClinicEMR-app" }
$Label = if ($Clinic) { "Clinic EMR - $Clinic" } else { "Clinic EMR" }
$Work = Join-Path $env:TEMP "ClinicEMR-install"
function Step($t) { Write-Host ""; Write-Host "== $t" -ForegroundColor Cyan }

# ---- 1. Python
Step "Python"
$Py = Join-Path $env:LOCALAPPDATA "Programs\Python\Python312\python.exe"
if (-not (Test-Path $Py)) {
    Write-Host "Python $PyVersion is not installed - downloading it (about 25 MB)..."
    $exe = Join-Path $env:TEMP "python-$PyVersion-amd64.exe"
    Invoke-WebRequest "https://www.python.org/ftp/python/$PyVersion/python-$PyVersion-amd64.exe" -OutFile $exe
    Write-Host "Installing for this user only..."
    Start-Process $exe -ArgumentList "/quiet InstallAllUsers=0 PrependPath=1 Include_test=0 Include_launcher=0" -Wait
    if (-not (Test-Path $Py)) { throw "Python did not install. Run the installer again, or install Python 3.12 from python.org." }
}
Write-Host "Python: $Py"
$Pyw = Join-Path (Split-Path $Py) "pythonw.exe"

# ---- 2. the program
Step "Getting Clinic EMR"
if (Test-Path $Work) { Remove-Item $Work -Recurse -Force }
New-Item -ItemType Directory $Work | Out-Null
$zip = Join-Path $Here "ClinicEMR.zip"
if (Test-Path $zip) { Write-Host "Using $zip" }
else {
    if (-not $RepoZip) { throw "No ClinicEMR.zip next to the installer and no GitHub address set in it." }
    $zip = Join-Path $Work "ClinicEMR.zip"
    Write-Host "Downloading the latest version..."
    Invoke-WebRequest $RepoZip -OutFile $zip
}
Expand-Archive $zip -DestinationPath (Join-Path $Work "src") -Force
$src = Get-ChildItem (Join-Path $Work "src") -Recurse -Filter "clinic_emr.py" | Select-Object -First 1
if (-not $src) { throw "The download does not contain Clinic EMR (clinic_emr.py not found)." }
$srcDir = $src.DirectoryName

# ---- 3. packages (from the new version's list), then the author's signature is checked BEFORE anything is installed
Step "Packages"
& $Py -m pip install --user --quiet --disable-pip-version-check --no-warn-script-location --upgrade pip
& $Py -m pip install --user --quiet --disable-pip-version-check --no-warn-script-location -r (Join-Path $srcDir "requirements.txt")
if ($LASTEXITCODE -ne 0) { throw "Installing the packages failed - check the internet connection and run the installer again." }

Step "Checking the author's digital signature"
$check = & $Py (Join-Path $srcDir "release_check.py") $srcDir 2>&1 | Out-String
if ($LASTEXITCODE -ne 0) {
    Write-Host $check -ForegroundColor Red
    throw "This package is not a genuine, unchanged Clinic EMR release - it was NOT installed."
}
Write-Host $check.Trim() -ForegroundColor Green

# stop a running Clinic EMR so its files can be replaced
Get-CimInstance Win32_Process -Filter "Name like 'python%'" | Where-Object { $_.CommandLine -match [regex]::Escape($App) } | ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
New-Item -ItemType Directory $App -Force | Out-Null
robocopy $srcDir $App /E /NFL /NDL /NJH /NJS /NP /XD __pycache__ | Out-Null
Write-Host "Installed in $App"

# a second clinic: its own data folder and port, kept in instance.json (an update keeps the same ones)
if ($Clinic) {
    $instFile = Join-Path $App "instance.json"
    if (Test-Path $instFile) { $inst = Get-Content $instFile -Raw | ConvertFrom-Json }
    else {
        $used = @(8790, 8791) + @(Get-ChildItem $env:USERPROFILE -Directory -Filter "ClinicEMR-app*" | ForEach-Object {
            $f = Join-Path $_.FullName "instance.json"; if (Test-Path $f) { (Get-Content $f -Raw | ConvertFrom-Json).port } })
        $port = 8792; while ($used -contains $port) { $port++ }
        $inst = [pscustomobject]@{ name = $Clinic; data_dir = (Join-Path $env:USERPROFILE "ClinicEMRData-$Slug"); port = $port }
        [IO.File]::WriteAllText($instFile, ($inst | ConvertTo-Json), (New-Object Text.UTF8Encoding $false))
    }
    Write-Host "Clinic: $($inst.name) - data in $($inst.data_dir), port $($inst.port)"
}

# ---- 4. shortcuts
if (-not $NoShortcuts) {
Step "Shortcuts"
$sh = New-Object -ComObject WScript.Shell
$icon = Join-Path $App "logo.ico"
$lnk = $sh.CreateShortcut((Join-Path ([Environment]::GetFolderPath("Desktop")) "$Label.lnk"))
$lnk.TargetPath = $Pyw; $lnk.Arguments = "`"$App\clinic_emr_window.py`""; $lnk.WorkingDirectory = $App
if (Test-Path $icon) { $lnk.IconLocation = $icon }
$lnk.Description = $Label; $lnk.Save()
$svc = $sh.CreateShortcut((Join-Path ([Environment]::GetFolderPath("Startup")) "$Label service.lnk"))
$svc.TargetPath = $Pyw; $svc.Arguments = "`"$App\clinic_emr.py`" --service"; $svc.WorkingDirectory = $App; $svc.Save()
Write-Host "Desktop shortcut and start-at-logon service created."
}

Remove-Item $Work -Recurse -Force -ErrorAction SilentlyContinue
if ($NoStart) { Step "Done (not started)"; exit 0 }

# ---- 5. start
Step "Starting Clinic EMR"
Start-Process $Pyw -ArgumentList "`"$App\clinic_emr.py`" --service" -WorkingDirectory $App
Start-Sleep 3
Start-Process $Pyw -ArgumentList "`"$App\clinic_emr_window.py`"" -WorkingDirectory $App
Write-Host "Clinic EMR is opening - the setup wizard guides you through the rest." -ForegroundColor Green
