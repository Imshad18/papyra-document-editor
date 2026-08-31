@echo off
REM ---------------------------------------------------------------------
REM  Papyra - install to run from source, hosted by Python.
REM
REM  Use this when Windows "Smart App Control" blocks the built Papyra.exe.
REM  Smart App Control only trusts executables signed by a publisher it
REM  already knows, so a self-signed certificate cannot satisfy it - but it
REM  does trust python.exe, which is signed by the Python Software
REM  Foundation.  Running Papyra through Python therefore works with Smart
REM  App Control left switched on.
REM
REM  Installs to %LOCALAPPDATA%\Papyra, adds Start-menu and desktop
REM  shortcuts and registers the "Open with" file types.  No admin rights.
REM
REM  Uninstall with:  install-source.bat /uninstall
REM ---------------------------------------------------------------------
setlocal
cd /d "%~dp0"
set "TARGET=%LOCALAPPDATA%\Papyra"
REM  fixed Windows shell folder path - not a branding reference
set "STARTMENU=%APPDATA%\Microsoft\Windows\Start Menu\Programs"

REM ---- locate a Python interpreter -----------------------------------
set "PY="
py -3 -c "import sys" >nul 2>&1 && set "PY=py -3"
if not defined PY (
    python -c "import sys" >nul 2>&1 && set "PY=python"
)
if not defined PY (
    echo ERROR: Python 3.10+ was not found on PATH.
    echo        Install it from https://www.python.org/downloads/ and retry.
    goto :fail
)

if /i "%~1"=="/uninstall" goto :uninstall

REM ---- remove any previous install, frozen or source ------------------
if exist "%TARGET%\Papyra.exe" "%TARGET%\Papyra.exe" --unregister >nul 2>&1
if exist "%TARGET%\run_papyra.py" %PY% "%TARGET%\run_papyra.py" --unregister >nul 2>&1

echo Installing dependencies...
%PY% -m pip install --quiet --disable-pip-version-check -r requirements.txt
if errorlevel 1 (
    echo ERROR: pip could not install the dependencies.
    goto :fail
)

echo Generating the application icon...
%PY% build_tools\make_icon.py

echo Installing Papyra to "%TARGET%" ...
if exist "%TARGET%" rmdir /s /q "%TARGET%"
mkdir "%TARGET%" 2>nul
xcopy /e /i /q /y "papyra"  "%TARGET%\papyra\" >nul
xcopy /e /i /q /y "assets"  "%TARGET%\assets\" >nul
copy /y "run_papyra.py"  "%TARGET%\" >nul
copy /y "requirements.txt" "%TARGET%\" >nul
if not exist "%TARGET%\run_papyra.py" (
    echo ERROR: copy failed.
    goto :fail
)

REM ---- resolve pythonw.exe, so no console window appears ---------------
for /f "usebackq delims=" %%i in (`%PY% -c "import os,sys;d=os.path.dirname(sys.executable);w=os.path.join(d,'pythonw.exe');print(w if os.path.exists(w) else sys.executable)"`) do set "PYW=%%i"
echo Launching with: %PYW%

echo Creating shortcuts...
powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "$s=New-Object -ComObject WScript.Shell;" ^
  "foreach($p in @('%STARTMENU%\Papyra.lnk',([Environment]::GetFolderPath('Desktop')+'\Papyra.lnk'))){" ^
  "$l=$s.CreateShortcut($p);$l.TargetPath='%PYW%';" ^
  "$l.Arguments='\"%TARGET%\run_papyra.py\"';$l.WorkingDirectory='%TARGET%';" ^
  "$l.IconLocation='%TARGET%\assets\papyra.ico,0';" ^
  "$l.Description='Papyra document and spreadsheet editor';$l.Save()}"

echo Registering file types...
"%PYW%" "%TARGET%\run_papyra.py" --register

echo.
echo Papyra installed.
echo   - Start menu:  Papyra
echo   - Right-click any .docx/.xlsx file, then "Open with" - "Papyra Editor"
echo.
call :pause_if_clicked
goto :eof

:fail
echo.
call :pause_if_clicked
exit /b 1

:pause_if_clicked
REM  keep the window open when the file was double-clicked in Explorer
echo %cmdcmdline% | find /i "%~nx0" >nul && pause
goto :eof

:uninstall
echo Removing file type registration...
if exist "%TARGET%\run_papyra.py" %PY% "%TARGET%\run_papyra.py" --unregister
echo Deleting shortcuts...
del "%STARTMENU%\Papyra.lnk" 2>nul
powershell -NoProfile -Command "Remove-Item ([Environment]::GetFolderPath('Desktop')+'\Papyra.lnk') -ErrorAction SilentlyContinue"
echo Deleting "%TARGET%" ...
rmdir /s /q "%TARGET%" 2>nul
echo Papyra removed.
