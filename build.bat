@echo off
REM ---------------------------------------------------------------------
REM  Papyra - build script
REM
REM    build.bat            build the app into dist\Papyra
REM    build.bat installer  also compile the Setup .exe (needs Inno Setup)
REM ---------------------------------------------------------------------
setlocal
cd /d "%~dp0"

echo.
echo === Papyra build =====================================================
echo.

REM --- pick a python ----------------------------------------------------
set "PY="
where py >nul 2>&1 && set "PY=py -3"
if not defined PY (
    where python >nul 2>&1 && set "PY=python"
)
if not defined PY (
    echo ERROR: Python 3.10+ was not found on PATH.
    echo        Install it from https://www.python.org/downloads/windows/
    exit /b 1
)

echo [1/4] Installing build dependencies...
%PY% -m pip install --disable-pip-version-check -q -r requirements-build.txt
if errorlevel 1 (
    echo ERROR: dependency installation failed.
    exit /b 1
)

echo [2/4] Generating the application icon...
%PY% build_tools\make_icon.py
if errorlevel 1 (
    echo ERROR: icon generation failed.
    exit /b 1
)

echo [3/4] Running the self-test...
%PY% tests\smoke_test.py
if errorlevel 1 (
    echo ERROR: self-test failed - build stopped.
    exit /b 1
)

echo [4/4] Freezing with PyInstaller...
%PY% -m PyInstaller --noconfirm --clean Papyra.spec
if errorlevel 1 (
    echo ERROR: PyInstaller failed.
    exit /b 1
)

echo.
echo Built: %CD%\dist\Papyra\Papyra.exe
echo.
echo Optional: sign the app so Windows stops warning about an unknown publisher:
echo    powershell -ExecutionPolicy Bypass -File build_tools\sign_local.ps1
echo.

if /i "%~1"=="installer" goto :installer
echo Run "build.bat installer" to also produce the Setup .exe.
goto :eof

:installer
set "ISCC="
if exist "%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
if exist "%ProgramFiles%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles%\Inno Setup 6\ISCC.exe"
if not defined ISCC (
    echo Inno Setup 6 was not found.
    echo Install it from https://jrsoftware.org/isdl.php and run this again,
    echo or use install-portable.bat to install without an installer.
    exit /b 1
)
echo Compiling the installer...
"%ISCC%" installer\Papyra.iss
if errorlevel 1 (
    echo ERROR: installer compilation failed.
    exit /b 1
)
echo.
echo Installer written to: %CD%\installer\Output\
