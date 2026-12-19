@echo off
setlocal EnableExtensions
if "%~1"=="" (
  echo Drag and drop a .pptx file onto this script to sync cross-slide replicas into a new folder.
  pause
  exit /b 1
)
set "IN_FILE=%~f1"
set "IN_DIR=%~dp1"
set "IN_STEM=%~n1"
set "SCRIPT_DIR=%~dp0"
set "REPO_DIR=%SCRIPT_DIR%.."
for /f %%I in ('powershell -NoProfile -Command "Get-Date -Format yyyyMMdd_HHmmss"') do set "TS=%%I"
set "OUT_DIR=%IN_DIR%%IN_STEM%_synced_%TS%"
pushd "%REPO_DIR%" >nul
python -m scripts.qa_runner "%IN_FILE%" --auto-fix --out-dir "%OUT_DIR%"
set "RC=%ERRORLEVEL%"
popd >nul
echo.
echo Output folder: "%OUT_DIR%"
echo Original file was NOT modified.
pause
exit /b %RC%
