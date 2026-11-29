# Removes Clinic EMR for the current Windows user: stops it, deletes the shortcuts and the program folder, and -
# if you say so - its data (settings, patient database, logins, Al Borg activation). Python itself is left installed.
#   uninstall_clinic_emr.ps1                    the clinic installed with 'Install Clinic EMR.bat'
#   uninstall_clinic_emr.ps1 -Clinic "Name"     a second clinic installed with 'Install another clinic.bat'
#   -DeleteData / -KeepData                     answer the data question without being asked
param([string]$Clinic = "", [switch]$DeleteData, [switch]$KeepData)
$ErrorActionPreference = "Stop"

$Slug = ($Clinic -replace '[^A-Za-z0-9]+', '-').Trim('-')
if ($Clinic -and -not $Slug) { throw "Use letters or numbers in the clinic name (-Clinic)." }
$App = if ($Slug) { Join-Path $env:USERPROFILE "ClinicEMR-app-$Slug" } else { Join-Path $env:USERPROFILE "ClinicEMR-app" }
$Label = if ($Clinic) { "Clinic EMR - $Clinic" } else { "Clinic EMR" }
$Data = if ($Slug) { Join-Path $env:USERPROFILE "ClinicEMRData-$Slug" } else { Join-Path $env:USERPROFILE "ClinicEMRData" }
$inst = Join-Path $App "instance.json"
if (Test-Path $inst) { $d = (Get-Content $inst -Raw | ConvertFrom-Json).data_dir; if ($d) { $Data = $d } }

# only a copy made by the installer is removed: no program folder = nothing installed here (a developer copy that
# runs from somewhere else keeps its data folder - it is never deleted from here)
if (-not (Test-Path (Join-Path $App "clinic_emr.py"))) {
    Write-Host "$Label is not installed for this user ($App not found) - nothing was removed." -ForegroundColor Yellow
    exit 1
}

Write-Host "== Stopping $Label" -ForegroundColor Cyan
Get-CimInstance Win32_Process -Filter "Name like 'python%'" | Where-Object { $_.CommandLine -match [regex]::Escape($App) } |
    ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
Start-Sleep 2

Write-Host "== Removing the shortcuts" -ForegroundColor Cyan
foreach ($l in (Join-Path ([Environment]::GetFolderPath("Desktop")) "$Label.lnk"),
               (Join-Path ([Environment]::GetFolderPath("Startup")) "$Label service.lnk")) {
    if (Test-Path $l) { Remove-Item $l -Force; Write-Host "Removed $l" }
}

Write-Host "== Removing the program" -ForegroundColor Cyan
Remove-Item $App -Recurse -Force
Write-Host "Removed $App"

if (Test-Path $Data) {
    $del = $DeleteData
    if (-not $DeleteData -and -not $KeepData) {
        Write-Host ""
        Write-Host "Also delete this clinic's data? $Data" -ForegroundColor Yellow
        Write-Host "  (settings, patient database, saved logins, Al Borg activation - cannot be undone)"
        $del = (Read-Host "Type YES to delete it, or press Enter to keep it for a reinstall") -ceq "YES"
    }
    if ($del) {
        for ($k = 0; $k -lt 5 -and (Test-Path $Data); $k++) {
            try { Remove-Item $Data -Recurse -Force -ErrorAction Stop } catch { Start-Sleep 2 }
        }
        if (Test-Path $Data) { Write-Host "Could not delete all of $Data - close Clinic EMR and delete it by hand." -ForegroundColor Red }
        else { Write-Host "Removed $Data" }
    } else { Write-Host "Kept $Data - a reinstall picks up the same settings and patients." }
}

Write-Host ""
Write-Host "$Label is removed. To install again, run 'Install Clinic EMR.bat'$(if ($Clinic) { " / 'Install another clinic.bat'" })." -ForegroundColor Green
