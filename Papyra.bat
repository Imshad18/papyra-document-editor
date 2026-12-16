@echo off
rem ---------------------------------------------------------------------
rem  Papyra launcher - runs the app from source with the Python already
rem  installed on this machine.
rem
rem  Use this when Windows Smart App Control / Device Guard refuses to run
rem  the packaged Papyra.exe: python.exe is signed by Python, so the block
rem  does not apply.  Pass a file to open it:  Papyra.bat "C:\doc.docx"
rem ---------------------------------------------------------------------
setlocal
set "HERE=%~dp0"

rem prefer a windowed interpreter so no console window stays open
set "PY="
for %%P in (
  "%LOCALAPPDATA%\Python\pythoncore-3.14-64\pythonw.exe"
  "%LOCALAPPDATA%\Programs\Python\Python314\pythonw.exe"
  "%LOCALAPPDATA%\Programs\Python\Python313\pythonw.exe"
  "%LOCALAPPDATA%\Programs\Python\Python312\pythonw.exe"
) do if exist %%P if not defined PY set "PY=%%~P"

if not defined PY (
  for /f "delims=" %%P in ('where pythonw.exe 2^>nul') do if not defined PY set "PY=%%P"
)
if not defined PY (
  for /f "delims=" %%P in ('where python.exe 2^>nul') do if not defined PY set "PY=%%P"
)

if not defined PY (
  echo Python was not found on this PC.
  echo Install it from https://www.python.org/downloads/ then run this file again.
  pause
  exit /b 1
)

start "" "%PY%" "%HERE%run_papyra.py" %*
endlocal
