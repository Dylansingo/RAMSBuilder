@echo off
setlocal EnableDelayedExpansion
cd /d "%~dp0"

title RAMS Document Builder - build installer (IT only)
echo.
echo  This builds the Windows installer for IT to distribute.
echo  Normal users only run the Setup.exe from the "build" folder - not this script.
echo.

where npm >nul 2>&1
if errorlevel 1 (
  echo Node.js/npm not found. Install LTS from https://nodejs.org/ then run this again.
  pause
  exit /b 1
)

if not exist "templates.json" (
  echo ERROR: templates.json not found in this folder.
  pause
  exit /b 1
)

set COUNT=0
for %%A in (*.docx) do set /a COUNT+=1
if !COUNT! EQU 0 (
  echo.
  echo ERROR: No .docx template files in this folder.
  echo.
  echo The installer only bundles Word files that are HERE, next to templates.json and
  echo this script — not in subfolders. Copy every file named in templates.json
  echo ^(Method Statement + all Risk Assessments^) into this folder, then run again.
  echo.
  pause
  exit /b 1
)
echo Found !COUNT! .docx template file^(s^) in project folder — OK.
echo.

if not exist "node_modules\" (
  echo Installing dependencies...
  call npm install
  if errorlevel 1 (
    echo npm install failed.
    pause
    exit /b 1
  )
)

echo Building Windows installer and portable app...
call npm run electron:build
if errorlevel 1 (
  echo Build failed.
  pause
  exit /b 1
)

echo.
set BT=0
if exist "build\win-unpacked\resources\templates\" (
  for %%A in ("build\win-unpacked\resources\templates\*.docx") do set /a BT+=1
)
if !BT! EQU 0 (
  echo.
  echo ERROR: Build finished but NO .docx was packaged under:
  echo   build\win-unpacked\resources\templates\
  echo Keep all template Word files in the project root and rebuild.
  echo.
  pause
  exit /b 1
)
echo Packaged !BT! Word template file^(s^) inside the app — OK.
echo.
echo Done. Distributable files are in the "build" folder:
echo   - RAMS Document Builder Setup *.exe   ^(installer - use for most users^)
echo   - RAMS Document Builder *.exe         ^(portable - no install^)
echo.
pause
