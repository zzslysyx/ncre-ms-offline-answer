@echo off
title NCRE MS Office - Preview Only
cd /d "%~dp0"
set "SCRIPT=%~dp0ncre_ms_answer.py"
set "PYEXE="
set "PYARGS="
set "PYWEXE="
set "PYWARGS="

rem Pure ASCII + CRLF on purpose: Win7 raster-font console cannot print
rem UTF-8, and a forced UTF-8 code page breaks a non-ASCII %~dp0.

rem --- Candidate chain: verify each interpreter, fall through on failure ---
if /i "%PROCESSOR_ARCHITECTURE%"=="AMD64" goto :c_p64
if not exist "%~dp0_python38_x86\python.exe" goto :c_p64
call :try "%~dp0_python38_x86\python.exe" "" "%~dp0_python38_x86\pythonw.exe"
if not errorlevel 1 goto :launch
:c_p64
if not exist "%~dp0_python38\python.exe" goto :c_p32
call :try "%~dp0_python38\python.exe" "" "%~dp0_python38\pythonw.exe"
if not errorlevel 1 goto :launch
:c_p32
if not exist "%~dp0_python38_x86\python.exe" goto :c_sys
call :try "%~dp0_python38_x86\python.exe" "" "%~dp0_python38_x86\pythonw.exe"
if not errorlevel 1 goto :launch
:c_sys
call :try "py" "-3.8" ""
if not errorlevel 1 goto :launch
call :try "python" "" ""
if not errorlevel 1 goto :launch
call :try "%LOCALAPPDATA%\Programs\Python\Python38\python.exe" "" ""
if not errorlevel 1 goto :launch
call :try "C:/Python38/python.exe" "" ""
if not errorlevel 1 goto :launch
call :try "C:/Python37/python.exe" "" ""
if not errorlevel 1 goto :launch
call :try "C:/Program Files/Python38/python.exe" "" ""
if not errorlevel 1 goto :launch
goto :py_none

:try
set "PYEXE=%~1"
set "PYARGS=%~2"
set "PYWEXE="
set "PYWARGS="
if not "%~3"=="" if exist "%~3" set "PYWEXE=%~3"
if /i "%~1"=="py" (
  pyw -3.8 -c "import sys" >nul 2>&1
  if not errorlevel 1 (
    set "PYWEXE=pyw"
    set "PYWARGS=-3.8"
  )
)
"%PYEXE%" %PYARGS% -c "import sys" >nul 2>&1
if errorlevel 1 exit /b 1
"%PYEXE%" %PYARGS% -c "import os,sys;sys.exit(0 if any(ord(c)>127 for c in os.getcwd()) else 1)" >nul 2>&1
if not errorlevel 1 (
  echo.
  echo [WARN] This folder path contains non-ASCII characters.
  echo        If the launch fails, rename the folder to plain ASCII, e.g. NCRE.
  echo.
)
exit /b 0

:py_none
echo.
echo [ERROR] No working Python 3.7+ interpreter found.
echo.
echo Tried portable _python38 / _python38_x86, py -3.8, python,
echo and common Python 3.8 install folders.
echo.
echo --- Real error from the portable interpreter ^(if present^) ---
if exist "%~dp0_python38\python.exe" "%~dp0_python38\python.exe" -c "import sys"
if exist "%~dp0_python38_x86\python.exe" "%~dp0_python38_x86\python.exe" -c "import sys"
echo.
echo Fixes:
echo  1^) Rename this folder to plain ASCII ^(e.g. NCRE^) and retry.
echo  2^) Install Windows 7 SP1 + KB2533623 + VC++ 2015-2019 Redist.
echo  3^) Install Python 3.8.10 ^(last version supporting Windows 7^).
echo  4^) Run manually: py -3.8 ncre_ms_answer.py --dry-run
echo.
pause
exit /b 6

:launch
echo.
echo ============================================================
echo   PREVIEW ONLY - no file will be written
echo ------------------------------------------------------------
echo   Script : %SCRIPT%
echo   Python : %PYEXE% %PYARGS%
echo   Arch   : %PROCESSOR_ARCHITECTURE%
echo ============================================================
echo.
"%PYEXE%" %PYARGS% "%SCRIPT%" --dry-run %*
set "RC=%ERRORLEVEL%"
echo.
echo ============================================================
echo   Preview finished. Exit code: %RC%
echo   0=OK  1=partial  2=path/arg  3=exam  4=abort  5=backup  6=python
echo ============================================================
echo.
pause
exit /b %RC%
