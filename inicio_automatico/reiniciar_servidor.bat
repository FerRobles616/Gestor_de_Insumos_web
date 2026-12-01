@echo off
setlocal EnableExtensions
title Gestor de Insumos - Reiniciar servidor
REM Detiene y vuelve a iniciar el servidor en segundo plano.
REM Usalo despues de actualizar el programa (o si algo se trabo).

net session >nul 2>&1
if errorlevel 1 (
    powershell -NoProfile -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
    exit /b
)
cd /d "%~dp0.."

schtasks /Query /TN "Gestor de Insumos" >nul 2>&1
if errorlevel 1 (
    echo  El inicio automatico no esta instalado. Ejecuta primero instalar_inicio_automatico.bat
    goto fin
)

echo  Deteniendo el servidor...
schtasks /End /TN "Gestor de Insumos" >nul 2>&1
for /f "tokens=5" %%p in ('netstat -ano ^| findstr /r /c:":8090 .*LISTENING"') do taskkill /PID %%p /F >nul 2>&1
timeout /t 2 /nobreak >nul

echo  Iniciando el servidor...
schtasks /Run /TN "Gestor de Insumos" >nul
timeout /t 8 /nobreak >nul
netstat -ano | findstr /r /c:":8090 .*LISTENING" >nul
if errorlevel 1 (
    echo  ATENCION: el servidor no respondio. Ultimas lineas del registro:
    powershell -NoProfile -Command "if (Test-Path 'datos\servidor.log') { Get-Content 'datos\servidor.log' -Tail 15 }"
) else (
    echo  LISTO. Servidor corriendo: http://localhost:8090
)

:fin
echo.
pause
