@echo off
chcp 65001 >nul 2>&1
title NCRE MS Office - Auto Answer (GUI)
cd /d "%~dp0"
set "SCRIPT=%~dp0ncre_ms_answer.py"
set "PYEXE="
set "PYARGS="
set "PYWEXE="

rem Portable Python: choose 64-bit or 32-bit build by OS architecture.
set "PYDIR=_python38"
if /i "%PROCESSOR_ARCHITECTURE%"=="AMD64" goto :arch_ok
if exist "%~dp0_python38_x86\python.exe" set "PYDIR=_python38_x86"
:arch_ok
if exist "%~dp0%PYDIR%\python.exe" goto :py_found
if exist "%~dp0_python38\python.exe" (
  set "PYDIR=_python38"
  goto :py_found
)
if exist "%~dp0_python38_x86\python.exe" (
  set "PYDIR=_python38_x86"
  goto :py_found
)
goto :py_system

:py_found
set "PYEXE=%~dp0%PYDIR%\python.exe"
if exist "%~dp0%PYDIR%\pythonw.exe" set "PYWEXE=%~dp0%PYDIR%\pythonw.exe"
goto :py_ready

:py_system
py -3.8 -c "import sys" >nul 2>&1
if not errorlevel 1 (
  set "PYEXE=py"
  set "PYARGS=-3.8"
  goto :py_ready
)
python -c "import sys" >nul 2>&1
if not errorlevel 1 (
  set "PYEXE=python"
  goto :py_ready
)
for %%P in ("%LOCALAPPDATA%\Programs\Python\Python38\python.exe" "C:\Python38\python.exe" "C:\Python37\python.exe" "C:\Program Files\Python38\python.exe") do if exist %%P set "PYEXE=%%~P"
if defined PYEXE goto :py_ready
goto :py_none

:py_none
echo.
echo [ERROR] Python 3.7+ not found and no portable Python folder here.
echo.
echo Keep "_python38" and "_python38_x86" next to this bat file,
echo or install Python 3.8.10 - last version supporting Windows 7.
echo.
pause
exit /b 1

:py_ready
rem Verify the interpreter actually starts before opening the GUI.
"%PYEXE%" %PYARGS% -c "import sys" >nul 2>&1
if errorlevel 1 (
  echo.
  echo [ERROR] Python cannot start on this machine.
  echo.
  echo UCRT DLLs are bundled next to python.exe. If it still fails,
  echo install Windows 7 SP1 + KB2533623 or VC++ 2015-2019 Redistributable.
  echo.
  pause
  exit /b 6
)
rem Launch the tkinter panel without a lingering console window when possible.
if defined PYWEXE (
  start "" "%PYWEXE%" "%SCRIPT%" --gui
  exit /b 0
)
start "" "%PYEXE%" %PYARGS% "%SCRIPT%" --gui
exit /b 0
