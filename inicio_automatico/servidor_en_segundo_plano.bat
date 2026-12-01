@echo off
REM Generado por instalar_inicio_automatico.bat - lo usa la tarea programada.
REM Inicia el servidor sin ventana y guarda lo que muestra en datos\servidor.log
cd /d "C:\Users\usuario\Music\Gestor_de_Insumos_web"
set PYTHONIOENCODING=utf-8
call "C:\Users\usuario\anaconda3\Scripts\activate.bat" >nul 2>&1
if not exist "datos" mkdir "datos"
for %%A in ("datos\servidor.log") do if %%~zA GTR 5000000 move /y "datos\servidor.log" "datos\servidor_anterior.log" >nul
echo. >> "datos\servidor.log"
echo ===== Inicio %date% %time% ===== >> "datos\servidor.log"
"C:\Users\usuario\anaconda3\python.exe" -u servidor_documentos.py >> "datos\servidor.log" 2>&1
