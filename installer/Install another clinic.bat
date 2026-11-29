@echo off
rem Installs Clinic EMR for ANOTHER clinic on this PC, next to the first one (own data, settings, logins and shortcut).
rem Run it again with the same clinic name to update that clinic.
set /p CLINIC=Name of the other clinic (e.g. Al Noor): 
if "%CLINIC%"=="" (echo No name given. & pause & exit /b 1)
powershell -NoProfile -ExecutionPolicy Bypass -File "%~dp0install_clinic_emr.ps1" -Clinic "%CLINIC%"
echo.
if errorlevel 1 (echo Installation did not finish - see the message above.) else (echo Done.)
pause
