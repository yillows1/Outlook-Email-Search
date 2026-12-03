@echo off
setlocal
cd /d "%~dp0"

set "EXE_NAME=EmailSearch"
set "DIST_DIR=dist\ShippingEmailSearch"
set "WORK_DIR=build\pyinstaller\ShippingEmailSearch"
set "SPEC_DIR=build\pyinstaller\spec"

if not exist "config.ini" (
    echo config.ini is missing. Restore it before building.
    exit /b 1
)

python -m PyInstaller --version >nul 2>&1
if errorlevel 1 (
    echo PyInstaller not found. Installing...
    python -m pip install pyinstaller
    if errorlevel 1 exit /b 1
)

if not exist "%DIST_DIR%" mkdir "%DIST_DIR%"
if not exist "%WORK_DIR%" mkdir "%WORK_DIR%"
if not exist "%SPEC_DIR%" mkdir "%SPEC_DIR%"
if not exist "%WORK_DIR%\EmailSearch" mkdir "%WORK_DIR%\EmailSearch"
if not exist "%WORK_DIR%\Settings" mkdir "%WORK_DIR%\Settings"

echo Building the Shipping Email Search app...
python -m PyInstaller ^
    --noconfirm ^
    --noconsole ^
    --onefile ^
    --name "%EXE_NAME%" ^
    --add-data "%~dp0config.ini;." ^
    --distpath "%DIST_DIR%" ^
    --workpath "%WORK_DIR%\EmailSearch" ^
    --specpath "%SPEC_DIR%" ^
    --hidden-import=win32com.client ^
    --hidden-import=pythoncom ^
    --hidden-import=win32timezone ^
    --hidden-import=pywintypes ^
    --hidden-import=pypdf ^
    --hidden-import=PySide6.QtCore ^
    --hidden-import=PySide6.QtWidgets ^
    --hidden-import=PySide6.QtGui ^
    EmailSearch.py
if errorlevel 1 (
    echo EmailSearch build failed.
    exit /b 1
)

echo Building the optional Settings utility...
python -m PyInstaller ^
    --noconfirm ^
    --noconsole ^
    --onefile ^
    --name "Settings" ^
    --add-data "%~dp0config.ini;." ^
    --distpath "%DIST_DIR%" ^
    --workpath "%WORK_DIR%\Settings" ^
    --specpath "%SPEC_DIR%" ^
    --hidden-import=win32com.client ^
    --hidden-import=pythoncom ^
    --hidden-import=win32timezone ^
    --hidden-import=pywintypes ^
    --hidden-import=PySide6.QtCore ^
    --hidden-import=PySide6.QtWidgets ^
    --hidden-import=PySide6.QtGui ^
    EmailSearchLauncher.py
if errorlevel 1 (
    echo Settings build failed.
    exit /b 1
)

copy /y "config.ini" "%DIST_DIR%\config.ini" >nul
powershell -NoProfile -Command "$p = '%DIST_DIR%\config.ini'; $c = [IO.File]::ReadAllText($p); $c = [regex]::Replace($c, '(?m)^first_run_complete\s*=\s*(true|false)\s*$', 'first_run_complete = false'); [IO.File]::WriteAllText($p, $c, [Text.Encoding]::ASCII)"
if errorlevel 1 (
    echo Could not write the packaged config.ini
    exit /b 1
)

echo Created: %DIST_DIR%\%EXE_NAME%.exe
echo Optional settings app: %DIST_DIR%\Settings.exe
echo Database: beside EmailSearch.exe
echo Settings and logs: %LOCALAPPDATA%\ShippingEmailSearch
exit /b 0