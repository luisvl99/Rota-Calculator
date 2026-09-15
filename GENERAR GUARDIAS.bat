@echo off
setlocal enabledelayedexpansion
chcp 65001 >nul 2>&1
title Generador de guardias
cd /d "%~dp0"

echo.
echo  ============================================================
echo    GENERADOR DE GUARDIAS
echo  ============================================================
echo.
echo  Las opciones se cambian en el fichero "Opciones.txt".
echo  Ábrelo con el Bloc de notas, guarda, y vuelve a ejecutar esto.
echo.

if not exist "guardias.py" goto :falta_programa
if not exist "Opciones.txt" goto :falta_opciones

rem ------------------------------------------------------------------
rem  1) Buscar Python
rem ------------------------------------------------------------------
call :buscar_python
if defined PY goto :tiene_python

echo  ------------------------------------------------------------
echo   No encuentro Python en este ordenador.
echo.
echo   Python es el motor que hace los calculos. Se instala UNA sola
echo   vez y no hace falta ser administrador: se instala solo para
echo   tu usuario. Ocupa unos 100 MB y tarda un par de minutos.
echo  ------------------------------------------------------------
echo.
choice /c SN /n /m "  ¿Quieres que lo instale ahora?  (S = si / N = no)  "
if errorlevel 2 goto :sin_python

echo.
echo  Instalando Python... (esto puede tardar un par de minutos)
echo.
winget --version >nul 2>&1
if errorlevel 1 goto :instalar_descargando

winget install -e --id Python.Python.3.12 --scope user --silent --accept-source-agreements --accept-package-agreements
call :buscar_python
if defined PY goto :instalado

:instalar_descargando
echo.
echo  Probando con el instalador oficial de python.org...
set "TMPEXE=%TEMP%\instalar-python.exe"
powershell -NoProfile -ExecutionPolicy Bypass -Command "try { [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12; Invoke-WebRequest -UseBasicParsing -Uri 'https://www.python.org/ftp/python/3.12.10/python-3.12.10-amd64.exe' -OutFile ('{0}\instalar-python.exe' -f $env:TEMP) } catch { exit 1 }"
if not exist "%TMPEXE%" goto :fallo_instalacion
echo  Descargado. Instalando...
"%TMPEXE%" /quiet InstallAllUsers=0 PrependPath=1 Include_pip=1 Include_test=0
call :buscar_python
if not defined PY goto :fallo_instalacion

:instalado
echo.
echo  Python instalado correctamente.
echo.

:tiene_python

rem ------------------------------------------------------------------
rem  2) Comprobar el complemento openpyxl (para leer y escribir Excel)
rem ------------------------------------------------------------------
%PY% -c "import openpyxl" >nul 2>&1
if not errorlevel 1 goto :tiene_openpyxl

echo  Instalando el complemento para manejar ficheros Excel...
%PY% -m pip install --quiet --upgrade pip >nul 2>&1
%PY% -m pip install --quiet openpyxl
%PY% -c "import openpyxl" >nul 2>&1
if errorlevel 1 goto :fallo_openpyxl
echo  Listo.
echo.

:tiene_openpyxl

rem ------------------------------------------------------------------
rem  3) Calcular las guardias
rem ------------------------------------------------------------------
%PY% "guardias.py"
set "RES=%errorlevel%"

echo.
echo  ============================================================
if "%RES%"=="0" (
  echo   TERMINADO. Revisa la carpeta: tienes el Excel nuevo y el
  echo   fichero "Informe ....txt" con el resumen del reparto.
) else (
  echo   NO SE PUDO TERMINAR.
  echo   Lee el motivo unas lineas más arriba: casi siempre es que el
  echo   Excel estaba abierto, que el nombre del mes no coincide con
  echo   la pestaña, o que algo de Opciones.txt esta mal escrito.
)
echo  ============================================================
echo.
pause
exit /b %RES%


rem ==================================================================
rem  Subrutinas y mensajes de error
rem ==================================================================

:buscar_python
set "PY="
for /f "delims=" %%v in ('py -3 -c "print(42)" 2^>nul') do if "%%v"=="42" set "PY=py -3"
if defined PY exit /b
for /f "delims=" %%v in ('python -c "print(42)" 2^>nul') do if "%%v"=="42" set "PY=python"
if defined PY exit /b
for /f "delims=" %%v in ('python3 -c "print(42)" 2^>nul') do if "%%v"=="42" set "PY=python3"
if defined PY exit /b
for /d %%d in ("%LOCALAPPDATA%\Programs\Python\Python3*") do if exist "%%d\python.exe" set PY="%%d\python.exe"
exit /b

:sin_python
echo.
echo  De acuerdo, no se instala nada.
echo  Sin Python el programa no puede funcionar. Cuando quieras,
echo  vuelve a ejecutar este fichero y responde S.
echo.
pause
exit /b 1

:fallo_instalacion
echo.
echo  ------------------------------------------------------------
echo   No conseguí instalar Python automáticamente.
echo.
echo   Suele pasar cuando el ordenador no tiene internet o cuando la
echo   empresa bloquea las instalaciones. Pídeselo a informatica:
echo.
echo     "Necesito Python 3 instalado, con la casilla
echo      'Add Python to PATH' marcada."
echo.
echo   Tambien vale con instalarlo a mano desde python.org
echo  ------------------------------------------------------------
echo.
pause
exit /b 1

:fallo_openpyxl
echo.
echo  ------------------------------------------------------------
echo   Python está instalado pero no pude añadir el complemento
echo   "openpyxl", que es el que abre los ficheros Excel.
echo.
echo   Prueba a ejecutar esto en una ventana de comandos:
echo       python -m pip install openpyxl
echo.
echo   Si no funciona, casi seguro que el antivirus o el cortafuegos
echo   de la empresa esta bloqueando la descarga. Pídeselo a
echo   informática.
echo  ------------------------------------------------------------
echo.
pause
exit /b 1

:falta_programa
echo.
echo   No encuentro el fichero "guardias.py" en esta carpeta.
echo   Este .bat tiene que estar en la MISMA carpeta que guardias.py,
echo   Opciones.txt y el Excel.
echo.
pause
exit /b 1

:falta_opciones
echo.
echo   No encuentro el fichero "Opciones.txt" en esta carpeta.
echo   Es donde se eligen el mes y el resto de ajustes.
echo.
pause
exit /b 1
