@echo off
cd /d "%~dp0"
title Gestor de Insumos - Servidor

REM ------------------------------------------------------------------
REM  Busca un Python que funcione, en este orden:
REM   1) Anaconda (activando el entorno base, para que pip y SSL anden)
REM   2) El Python 3.14 de python.org que se usaba antes
REM   3) El lanzador "py" de Windows
REM   4) "python" del PATH
REM ------------------------------------------------------------------

set "CONDA_ACT="
if exist "%USERPROFILE%\anaconda3\Scripts\activate.bat" set "CONDA_ACT=%USERPROFILE%\anaconda3\Scripts\activate.bat"
if not defined CONDA_ACT if exist "C:\ProgramData\anaconda3\Scripts\activate.bat" set "CONDA_ACT=C:\ProgramData\anaconda3\Scripts\activate.bat"

if defined CONDA_ACT (
    echo Usando Python de Anaconda...
    call "%CONDA_ACT%"
    python servidor_documentos.py %*
    goto fin
)

if exist "%LOCALAPPDATA%\Programs\Python\Python314\python.exe" (
    echo Usando Python 3.14 de python.org...
    "%LOCALAPPDATA%\Programs\Python\Python314\python.exe" servidor_documentos.py %*
    goto fin
)

where py >nul 2>nul
if %errorlevel%==0 (
    echo Usando el lanzador py...
    py servidor_documentos.py %*
    goto fin
)

where python >nul 2>nul
if %errorlevel%==0 (
    echo Usando python del PATH...
    python servidor_documentos.py %*
    goto fin
)

echo.
echo No se encontro ningun Python instalado.
echo Instala Anaconda o Python desde https://python.org y volve a probar.

:fin
echo.
pause
