@echo off
rem Removes Clinic EMR from this Windows user (program, shortcuts and - if you type YES - its data).
rem Then run "Install Clinic EMR.bat" to install it again from the beginning.
echo Press Enter to remove Clinic EMR, or type the name of the OTHER clinic
echo (one added with "Install another clinic.bat") to remove that one.
set "CLINIC="
set /p CLINIC=Clinic: 
if "%CLINIC%"=="" (powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0uninstall_clinic_emr.ps1") else (powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0uninstall_clinic_emr.ps1" -Clinic "%CLINIC%")
echo.
pause
