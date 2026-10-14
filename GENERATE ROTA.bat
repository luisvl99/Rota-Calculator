@echo off
setlocal enabledelayedexpansion
chcp 65001 >nul 2>&1
title On-call rota generator
cd /d "%~dp0"

echo.
echo  ============================================================
echo    ON-CALL ROTA GENERATOR
echo  ============================================================
echo.
echo  The settings are changed in the file "Options.txt".
echo  Open it with Notepad, save, and run this again.
echo.

if not exist "rota.py" goto :no_program
if not exist "Options.txt" if not exist "Opciones.txt" goto :no_options

rem ------------------------------------------------------------------
rem  1) Find Python
rem ------------------------------------------------------------------
call :find_python
if defined PY goto :have_python

echo  ------------------------------------------------------------
echo   I cannot find Python on this computer.
echo.
echo   Python is the engine that does the calculations. It is
echo   installed ONCE and you do not need to be an administrator:
echo   it installs just for your user. It takes about 100 MB and a
echo   couple of minutes.
echo  ------------------------------------------------------------
echo.
choice /c YN /n /m "  Shall I install it now?  (Y = yes / N = no)  "
if errorlevel 2 goto :no_python

echo.
echo  Installing Python... (this may take a couple of minutes)
echo.
winget --version >nul 2>&1
if errorlevel 1 goto :install_by_download

winget install -e --id Python.Python.3.12 --scope user --silent --accept-source-agreements --accept-package-agreements
call :find_python
if defined PY goto :installed

:install_by_download
echo.
echo  Trying the official installer from python.org...
set "TMPEXE=%TEMP%\install-python.exe"
powershell -NoProfile -ExecutionPolicy Bypass -Command "try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12; Invoke-WebRequest -UseBasicParsing -Uri 'https://www.python.org/ftp/python/3.12.10/python-3.12.10-amd64.exe' -OutFile ('{0}\install-python.exe' -f $env:TEMP) } catch { exit 1 }"
if not exist "%TMPEXE%" goto :install_failed
echo  Downloaded. Installing...
"%TMPEXE%" /quiet InstallAllUsers=0 PrependPath=1 Include_pip=1 Include_test=0
call :find_python
if not defined PY goto :install_failed

:installed
echo.
echo  Python installed successfully.
echo.

:have_python

rem ------------------------------------------------------------------
rem  2) Check the openpyxl add-on (to read and write Excel files)
rem ------------------------------------------------------------------
%PY% -c "import openpyxl" >nul 2>&1
if not errorlevel 1 goto :have_openpyxl

echo  Installing the add-on that handles Excel files...
%PY% -m pip install --quiet --upgrade pip >nul 2>&1
%PY% -m pip install --quiet openpyxl
%PY% -c "import openpyxl" >nul 2>&1
if errorlevel 1 goto :openpyxl_failed
echo  Done.
echo.

:have_openpyxl

rem ------------------------------------------------------------------
rem  3) Work out the rota
rem ------------------------------------------------------------------
%PY% "rota.py"
set "RES=%errorlevel%"

echo.
echo  ============================================================
if "%RES%"=="0" (
  echo   FINISHED. Look in this folder: you have the new workbook
  echo   and the file "Report ....txt" with the summary.
) else (
  echo   COULD NOT FINISH.
  echo   Read the reason a few lines above: it is almost always that
  echo   the workbook was open, that the month name does not match
  echo   the tab, or that something in Options.txt is misspelled.
)
echo  ============================================================
echo.
pause
exit /b %RES%


rem ==================================================================
rem  Subroutines and error messages
rem ==================================================================

:find_python
set "PY="
for /f "delims=" %%v in ('py -3 -c "print(42)" 2^>nul') do if "%%v"=="42" set "PY=py -3"
if defined PY exit /b
for /f "delims=" %%v in ('python -c "print(42)" 2^>nul') do if "%%v"=="42" set "PY=python"
if defined PY exit /b
for /f "delims=" %%v in ('python3 -c "print(42)" 2^>nul') do if "%%v"=="42" set "PY=python3"
if defined PY exit /b
for /d %%d in ("%LOCALAPPDATA%\Programs\Python\Python3*") do if exist "%%d\python.exe" set PY="%%d\python.exe"
exit /b

:no_python
echo.
echo  All right, nothing will be installed.
echo  Without Python the program cannot run. Whenever you want,
echo  run this file again and answer Y.
echo.
pause
exit /b 1

:install_failed
echo.
echo  ------------------------------------------------------------
echo   I could not install Python automatically.
echo.
echo   That usually happens when the computer has no internet or
echo   when the organisation blocks installations. Ask IT for it:
echo.
echo     "I need Python 3 installed, with the box
echo      'Add Python to PATH' ticked."
echo.
echo   Installing it by hand from python.org works too.
echo  ------------------------------------------------------------
echo.
pause
exit /b 1

:openpyxl_failed
echo.
echo  ------------------------------------------------------------
echo   Python is installed but I could not add the "openpyxl"
echo   add-on, which is the one that opens Excel files.
echo.
echo   Try running this in a command window:
echo       python -m pip install openpyxl
echo.
echo   If that does not work, it is almost certainly the antivirus
echo   or the company firewall blocking the download. Ask IT.
echo  ------------------------------------------------------------
echo.
pause
exit /b 1

:no_program
echo.
echo   I cannot find the file "rota.py" in this folder.
echo   This .bat has to be in the SAME folder as rota.py,
echo   Options.txt and the workbook.
echo.
pause
exit /b 1

:no_options
echo.
echo   I cannot find the file "Options.txt" in this folder.
echo   That is where the month and the rest of the settings are set.
echo.
pause
exit /b 1
