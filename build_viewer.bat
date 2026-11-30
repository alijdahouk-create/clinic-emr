@echo off
rem Builds "Clinic EMR Viewer.exe" (view-only Clinic EMR for the other TMs; Python and everything packed inside)
rem and puts it in the shared viewer folder next to the published data. Run again after changing the EMR code.
cd /d "%~dp0"
set PY=
if exist "%LocalAppData%\Programs\Python\Python312\python.exe" set PY="%LocalAppData%\Programs\Python\Python312\python.exe"
if not defined PY set PY=python
%PY% -m PyInstaller --version >nul 2>&1 || %PY% -m pip install --user --quiet pyinstaller
set ICON=
if exist "%~dp0..\dialysis-emr\logo.ico" set ICON=--icon "%~dp0..\dialysis-emr\logo.ico"
%PY% -m PyInstaller --noconfirm --onefile --windowed --name "Clinic EMR Viewer" %ICON% ^
  --add-data "%~dp0emr.html;." --paths "%~dp0." ^
  --hidden-import clinic_emr --hidden-import emr_core --hidden-import wecare --hidden-import alborg ^
  --hidden-import review --hidden-import meds --hidden-import rx_excel --hidden-import publish --hidden-import updater --hidden-import control --hidden-import checkin --hidden-import sealbox ^
  --exclude-module torch --exclude-module torchvision --exclude-module torchaudio --exclude-module tensorflow ^
  --exclude-module tensorboard --exclude-module scipy --exclude-module pandas --exclude-module matplotlib ^
  --exclude-module sklearn --exclude-module transformers --exclude-module cv2 --exclude-module numpy ^
  --exclude-module IPython --exclude-module notebook --exclude-module pytest ^
  --distpath "%TEMP%\clinic_emr_viewer_dist" --workpath "%TEMP%\clinic_emr_viewer_build" --specpath "%TEMP%\clinic_emr_viewer_build" ^
  "%~dp0viewer.py"
rem the shared viewer folder = 'publish_dir' in Clinic EMR's settings (set per clinic)
for /f "delims=" %%S in ('call %PY% -c "import emr_core as E; print(E.load_settings().get('publish_dir') or '')"') do set "SHARE=%%S"
if not defined SHARE (echo Set publish_dir in the settings first. & goto :eof)
if exist "%TEMP%\clinic_emr_viewer_dist\Clinic EMR Viewer.exe" (
  if not exist "%SHARE%" mkdir "%SHARE%"
  copy /y "%TEMP%\clinic_emr_viewer_dist\Clinic EMR Viewer.exe" "%SHARE%\Clinic EMR Viewer.exe" >nul
  if exist "%~dp0..\dialysis-emr\logo.ico" copy /y "%~dp0..\dialysis-emr\logo.ico" "%SHARE%\logo.ico" >nul
  echo Done: "%SHARE%\Clinic EMR Viewer.exe"
) else (echo Build failed - see above.)
if not "%1"=="nopause" pause
