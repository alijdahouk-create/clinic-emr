@echo off
rem Builds "Clinic EMR.exe" in this folder. Run again after changing clinic_emr_window.py.
rem The .exe must stay in this clinic-emr folder (it starts clinic_emr.py from here).
cd /d "%~dp0"
set PY=
if exist "%LocalAppData%\Programs\Python\Python312\python.exe" set PY="%LocalAppData%\Programs\Python\Python312\python.exe"
if not defined PY set PY=python
%PY% -m PyInstaller --version >nul 2>&1 || %PY% -m pip install --user --quiet pyinstaller
%PY% -m pip install --user --quiet pywebview
set ICON=
if exist "%~dp0..\dialysis-emr\logo.ico" set ICON=--icon "%~dp0..\dialysis-emr\logo.ico"
%PY% -m PyInstaller --noconfirm --onefile --windowed --name "Clinic EMR" %ICON% ^
  --distpath "%~dp0." --workpath "%TEMP%\clinic_emr_build" --specpath "%TEMP%\clinic_emr_build" ^
  "%~dp0clinic_emr_window.py"
echo.
if exist "%~dp0Clinic EMR.exe" (echo Done: "%~dp0Clinic EMR.exe") else (echo Build failed - see above.)
if not "%1"=="nopause" pause
