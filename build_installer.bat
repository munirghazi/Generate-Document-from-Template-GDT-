@echo off
REM ------------------------------------------------------------
REM  Build a Windows installer (setup.exe) for GDT.
REM  Output: share\GDT_Setup_<version>.exe
REM
REM  Requires:
REM    - Python 3.10+ on PATH
REM    - Inno Setup 6 (install via:  winget install JRSoftware.InnoSetup)
REM ------------------------------------------------------------
setlocal
cd /d "%~dp0"

set "VENV_DIR=.venv"
set "PYTHON_EXE=%VENV_DIR%\Scripts\python.exe"
set "PYINSTALLER=%VENV_DIR%\Scripts\pyinstaller.exe"

REM Locate ISCC.exe (Inno Setup compiler)
set "ISCC=%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe"
if not exist "%ISCC%" set "ISCC=C:\Program Files (x86)\Inno Setup 6\ISCC.exe"
if not exist "%ISCC%" set "ISCC=C:\Program Files\Inno Setup 6\ISCC.exe"
if not exist "%ISCC%" (
    echo Inno Setup 6 is not installed.
    echo Install it with:   winget install JRSoftware.InnoSetup
    pause
    exit /b 1
)

REM Create venv + install dependencies on first run
if not exist "%PYTHON_EXE%" (
    echo Creating virtual environment...
    where py >nul 2>nul
    if %ERRORLEVEL%==0 (
        py -3 -m venv "%VENV_DIR%"
    ) else (
        python -m venv "%VENV_DIR%"
    )
    if errorlevel 1 (
        echo Failed to create virtual environment.
        echo Make sure Python 3.10+ is installed and on PATH.
        pause
        exit /b 1
    )
)

echo Installing build dependencies...
"%PYTHON_EXE%" -m pip install --upgrade pip >nul
"%PYTHON_EXE%" -m pip install -r requirements.txt pyinstaller
if errorlevel 1 (
    echo Failed to install build dependencies.
    pause
    exit /b 1
)

echo Cleaning previous build artifacts...
if exist "build"    rmdir /s /q "build"
if exist "dist"     rmdir /s /q "dist"
if exist "GDT.spec" del   /q   "GDT.spec"

echo Bundling app with PyInstaller (this can take 1-2 minutes)...
"%PYINSTALLER%" ^
    --noconfirm ^
    --clean ^
    --onedir ^
    --windowed ^
    --name "GDT" ^
    --hidden-import "win32com.client" ^
    --hidden-import "win32com.gen_py" ^
    --hidden-import "pythoncom" ^
    --hidden-import "pywintypes" ^
    --collect-submodules "win32com" ^
    --add-data "merger.py;." ^
    gdt.py
if errorlevel 1 (
    echo PyInstaller build failed.
    pause
    exit /b 1
)

echo Compiling installer with Inno Setup...
if not exist "share" mkdir "share"
"%ISCC%" "installer\GDT.iss"
if errorlevel 1 (
    echo Inno Setup compile failed.
    pause
    exit /b 1
)

echo.
echo ------------------------------------------------------------
echo  Installer build complete.
echo  Look for the setup file in:  %CD%\share\
echo ------------------------------------------------------------
echo.
dir /b "share\GDT_Setup_*.exe"
echo.
pause
endlocal
