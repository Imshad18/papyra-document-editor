@echo off
REM ---------------------------------------------------------------------
REM  Papyra - install without Inno Setup.
REM
REM  Copies the built app to %LOCALAPPDATA%\Papyra, adds Start-menu and
REM  desktop shortcuts and registers the "Open with" file types.
REM  No administrator rights are needed.
REM
REM  Uninstall with:  install-portable.bat /uninstall
REM ---------------------------------------------------------------------
setlocal
cd /d "%~dp0"
set "TARGET=%LOCALAPPDATA%\Papyra"
REM  fixed Windows shell folder path - not a branding reference
set "STARTMENU=%APPDATA%\Microsoft\Windows\Start Menu\Programs"

if /i "%~1"=="/uninstall" goto :uninstall

if not exist "dist\Papyra\Papyra.exe" (
    echo ERROR: dist\Papyra\Papyra.exe not found.
    echo        Run build.bat first.
    exit /b 1
)

echo Installing Papyra to "%TARGET%" ...
if exist "%TARGET%" rmdir /s /q "%TARGET%"
mkdir "%TARGET%" 2>nul
xcopy /e /i /q /y "dist\Papyra\*" "%TARGET%\" >nul
if errorlevel 1 (
    echo ERROR: copy failed.
    exit /b 1
)

echo Creating shortcuts...
powershell -NoProfile -ExecutionPolicy Bypass -Command ^
  "$s=New-Object -ComObject WScript.Shell;" ^
  "$l=$s.CreateShortcut('%STARTMENU%\Papyra.lnk');" ^
  "$l.TargetPath='%TARGET%\Papyra.exe';$l.WorkingDirectory='%TARGET%';" ^
  "$l.IconLocation='%TARGET%\Papyra.exe,0';$l.Description='Papyra document and spreadsheet editor';$l.Save();" ^
  "$d=$s.CreateShortcut([Environment]::GetFolderPath('Desktop')+'\Papyra.lnk');" ^
  "$d.TargetPath='%TARGET%\Papyra.exe';$d.WorkingDirectory='%TARGET%';" ^
  "$d.IconLocation='%TARGET%\Papyra.exe,0';$d.Save()"

echo Registering file types...
"%TARGET%\Papyra.exe" --register

echo.
echo Papyra installed.
echo   - Start menu:  Papyra
echo   - Right-click any .docx/.xlsx file, then "Open with" - "Papyra Editor"
echo.
goto :eof

:uninstall
echo Removing file type registration...
if exist "%TARGET%\Papyra.exe" "%TARGET%\Papyra.exe" --unregister
echo Deleting shortcuts...
del "%STARTMENU%\Papyra.lnk" 2>nul
powershell -NoProfile -Command "Remove-Item ([Environment]::GetFolderPath('Desktop')+'\Papyra.lnk') -ErrorAction SilentlyContinue"
echo Deleting "%TARGET%" ...
rmdir /s /q "%TARGET%" 2>nul
echo Papyra removed.
