@echo off
rem Installs or updates Clinic EMR for this Windows user (no admin rights needed). Double-click it.
rem Put ClinicEMR.zip next to it to install from a shared folder instead of downloading from GitHub.
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0install_clinic_emr.ps1" %*
echo.
if errorlevel 1 (echo Installation did not finish - see the message above.) else (echo Done.)
pause
