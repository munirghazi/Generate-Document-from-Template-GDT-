@echo off
REM ------------------------------------------------------------
REM  Build a standalone GDT.exe using PyInstaller.
REM  Output: dist\GDT.exe  (single file, no Python needed at runtime)
REM
REM  NOTE: Microsoft Word must still be installed on whatever
REM  machine runs the .exe (the tool drives Word via COM).
REM ------------------------------------------------------------
setlocal
cd /d "%~dp0"

set "VENV_DIR=.venv"
set "PYTHON_EXE=%VENV_DIR%\Scripts\python.exe"
set "PYINSTALLER=%VENV_DIR%\Scripts\pyinstaller.exe"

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
"%PYTHON_EXE%" -m pip install --upgrade pip
"%PYTHON_EXE%" -m pip install -r requirements.txt pyinstaller
if errorlevel 1 (
    echo Failed to install build dependencies.
    pause
    exit /b 1
)

echo Cleaning previous build...
if exist "build"     rmdir /s /q "build"
if exist "dist"      rmdir /s /q "dist"
if exist "GDT.spec"  del   /q   "GDT.spec"

echo Building executable (this can take 1-2 minutes)...
"%PYINSTALLER%" ^
    --noconfirm ^
    --clean ^
    --onefile ^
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
    echo.
    echo Build failed.
    pause
    exit /b 1
)

echo.
echo ------------------------------------------------------------
echo  Build complete.
echo  Executable: %CD%\dist\GDT.exe
echo  You can copy GDT.exe anywhere - it's a single self-contained
echo  file. Microsoft Word must be installed on the target PC.
echo ------------------------------------------------------------
echo.
pause
endlocal
