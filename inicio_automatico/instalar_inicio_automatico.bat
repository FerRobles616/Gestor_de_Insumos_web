@echo off
setlocal EnableExtensions
title Gestor de Insumos - Instalar inicio automatico

REM ===================================================================
REM  Crea una tarea programada de Windows que inicia el servidor del
REM  Gestor de Insumos en segundo plano (sin ventana) cada vez que se
REM  prende el equipo, aunque nadie inicie sesion.
REM  Tambien abre el puerto 8090 en el Firewall de Windows.
REM  Hay que ejecutarlo UNA sola vez (pide permisos de administrador).
REM ===================================================================

REM --- Pedir permisos de administrador si no los tiene ---
net session >nul 2>&1
if errorlevel 1 (
    echo Pidiendo permisos de administrador...
    powershell -NoProfile -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
    exit /b
)

cd /d "%~dp0.."
set "PROY=%CD%"
set "TAREA=Gestor de Insumos"
set "LANZ=%PROY%\inicio_automatico\servidor_en_segundo_plano.bat"

echo.
echo  Carpeta del programa: %PROY%
echo.

if not exist "%PROY%\servidor_documentos.py" (
    echo  ERROR: no encuentro servidor_documentos.py en %PROY%
    echo  Esta carpeta "inicio_automatico" tiene que estar dentro de la carpeta del programa.
    goto fin
)

REM --- Buscar Python (mismo orden que iniciar_servidor.bat) ---
set "PY="
set "ACT="
if exist "%USERPROFILE%\anaconda3\python.exe" (
    set "PY=%USERPROFILE%\anaconda3\python.exe"
    set "ACT=%USERPROFILE%\anaconda3\Scripts\activate.bat"
)
REM (si se pidieron permisos con otro usuario, buscar tambien en el perfil
REM  de la carpeta del programa: C:\Users\<usuario>\...)
for /f "tokens=1-3 delims=\" %%a in ("%PROY%") do set "PERFIL=%%a\%%b\%%c"
if not defined PY if exist "%PERFIL%\anaconda3\python.exe" (
    set "PY=%PERFIL%\anaconda3\python.exe"
    set "ACT=%PERFIL%\anaconda3\Scripts\activate.bat"
)
if not defined PY if exist "C:\ProgramData\anaconda3\python.exe" (
    set "PY=C:\ProgramData\anaconda3\python.exe"
    set "ACT=C:\ProgramData\anaconda3\Scripts\activate.bat"
)
if not defined PY if exist "%LOCALAPPDATA%\Programs\Python\Python314\python.exe" set "PY=%LOCALAPPDATA%\Programs\Python\Python314\python.exe"
if not defined PY for /f "delims=" %%i in ('where python 2^>nul ^| findstr /v /i "WindowsApps"') do if not defined PY set "PY=%%i"

if not defined PY (
    echo  ERROR: no encontre Python instalado.
    goto fin
)
echo  Python: %PY%

REM --- Comprobar que Python tenga lo necesario ---
if defined ACT call "%ACT%" >nul 2>&1
"%PY%" -c "import docx, openpyxl, sqlite3" >nul 2>&1
if errorlevel 1 (
    echo.
    echo  ERROR: a ese Python le faltan librerias. Abri primero una vez
    echo  iniciar_servidor.bat (las instala solo^) y despues volve a ejecutar esto.
    goto fin
)
echo  Librerias: OK

REM --- Escribir el lanzador con las rutas fijas ---
> "%LANZ%" echo @echo off
>>"%LANZ%" echo REM Generado por instalar_inicio_automatico.bat - lo usa la tarea programada.
>>"%LANZ%" echo REM Inicia el servidor sin ventana y guarda lo que muestra en datos\servidor.log
>>"%LANZ%" echo cd /d "%PROY%"
>>"%LANZ%" echo set PYTHONIOENCODING=utf-8
if defined ACT >>"%LANZ%" echo call "%ACT%" ^>nul 2^>^&1
>>"%LANZ%" echo if not exist "datos" mkdir "datos"
>>"%LANZ%" echo for %%%%A in ("datos\servidor.log") do if %%%%~zA GTR 5000000 move /y "datos\servidor.log" "datos\servidor_anterior.log" ^>nul
>>"%LANZ%" echo echo. ^>^> "datos\servidor.log"
>>"%LANZ%" echo echo ===== Inicio %%date%% %%time%% ===== ^>^> "datos\servidor.log"
>>"%LANZ%" echo "%PY%" -u servidor_documentos.py ^>^> "datos\servidor.log" 2^>^&1
echo  Lanzador: %LANZ%

REM --- Cerrar el servidor si ya esta abierto (ventana negra u otro) ---
for /f "tokens=5" %%p in ('netstat -ano ^| findstr /r /c:":8090 .*LISTENING"') do (
    echo  Cerrando el servidor que estaba abierto ^(proceso %%p^)...
    taskkill /PID %%p /F >nul 2>&1
)

REM --- Crear la tarea programada: al iniciar el equipo, como SYSTEM ---
schtasks /Delete /TN "%TAREA%" /F >nul 2>&1
schtasks /Create /TN "%TAREA%" /TR "\"%LANZ%\"" /SC ONSTART /DELAY 0000:30 /RU SYSTEM /RL HIGHEST /F >nul
if errorlevel 1 (
    echo  ERROR: no se pudo crear la tarea programada.
    goto fin
)
echo  Tarea programada "%TAREA%": creada (arranca 30 segundos despues de prender el equipo)

REM --- Firewall: permitir que las otras PCs entren al puerto 8090 ---
netsh advfirewall firewall delete rule name="%TAREA%" >nul 2>&1
netsh advfirewall firewall add rule name="%TAREA%" dir=in action=allow protocol=TCP localport=8090 profile=any >nul
echo  Firewall: puerto 8090 abierto para la red

REM --- Iniciarlo ahora mismo, sin reiniciar ---
schtasks /Run /TN "%TAREA%" >nul
echo.
echo  Iniciando el servidor...
timeout /t 8 /nobreak >nul
netstat -ano | findstr /r /c:":8090 .*LISTENING" >nul
if errorlevel 1 (
    echo.
    echo  ATENCION: el servidor no respondio todavia. Ultimas lineas del registro:
    echo  ----------------------------------------------------------------
    powershell -NoProfile -Command "if (Test-Path 'datos\servidor.log') { Get-Content 'datos\servidor.log' -Tail 15 }"
    echo  ----------------------------------------------------------------
    echo  Si no ves un error claro, espera unos segundos y abri el panel igual.
) else (
    echo.
    echo  ================================================================
    echo   LISTO. El servidor esta corriendo en segundo plano.
    echo   Panel en esta PC : http://localhost:8090
    echo   Desde la red     : http://%COMPUTERNAME%:8090
    echo   Se va a iniciar solo cada vez que prendas el equipo.
    echo  ================================================================
)

:fin
echo.
pause
