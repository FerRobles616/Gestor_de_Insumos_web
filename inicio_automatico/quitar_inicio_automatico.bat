@echo off
setlocal EnableExtensions
title Gestor de Insumos - Quitar inicio automatico
REM Deshace lo que hizo instalar_inicio_automatico.bat: detiene el
REM servidor, borra la tarea programada y la regla del firewall.
REM (No toca los datos.)

net session >nul 2>&1
if errorlevel 1 (
    powershell -NoProfile -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
    exit /b
)

schtasks /End /TN "Gestor de Insumos" >nul 2>&1
for /f "tokens=5" %%p in ('netstat -ano ^| findstr /r /c:":8090 .*LISTENING"') do taskkill /PID %%p /F >nul 2>&1
schtasks /Delete /TN "Gestor de Insumos" /F >nul 2>&1
netsh advfirewall firewall delete rule name="Gestor de Insumos" >nul 2>&1
echo  Inicio automatico quitado. Para usar el programa, abri iniciar_servidor.bat como antes.
echo.
pause
