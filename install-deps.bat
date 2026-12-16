@echo off
rem Installs the Python packages Papyra needs, for the current user only.
setlocal
set "PY="
for /f "delims=" %%P in ('where python.exe 2^>nul') do if not defined PY set "PY=%%P"
if not defined PY set "PY=%LOCALAPPDATA%\Python\pythoncore-3.14-64\python.exe"
if not exist "%PY%" (
  echo Python was not found. Install it from https://www.python.org/downloads/
  pause & exit /b 1
)
echo Using %PY%
"%PY%" -m pip install --user --upgrade -r "%~dp0requirements.txt"
echo.
echo Done. Start Papyra with Papyra.bat
pause
