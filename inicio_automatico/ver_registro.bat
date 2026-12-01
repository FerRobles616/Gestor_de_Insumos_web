@echo off
REM Abre el registro del servidor en segundo plano (lo que antes se veia
REM en la ventana negra): pedidos, errores, etc.
cd /d "%~dp0.."
if exist "datos\servidor.log" (start "" notepad "datos\servidor.log") else (echo Todavia no hay registro. & pause)
