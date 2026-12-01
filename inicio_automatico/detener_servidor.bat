@echo off
setlocal EnableExtensions
title Gestor de Insumos - Detener servidor
REM Detiene el servidor que corre en segundo plano (hasta el proximo
REM reinicio del equipo, o hasta usar reiniciar_servidor.bat).

net session >nul 2>&1
if errorlevel 1 (
    powershell -NoProfile -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
    exit /b
)

schtasks /End /TN "Gestor de Insumos" >nul 2>&1
set "HABIA="
for /f "tokens=5" %%p in ('netstat -ano ^| findstr /r /c:":8090 .*LISTENING"') do (
    taskkill /PID %%p /F >nul 2>&1
    set "HABIA=1"
)
if defined HABIA (echo  Servidor detenido.) else (echo  No habia ningun servidor corriendo.)
echo.
pause
