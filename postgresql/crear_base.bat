@echo off
chcp 65001 >nul
REM Crea la base "gestor_insumos" en PostgreSQL con el esquema y los datos actuales.
REM Pide la contraseña del usuario postgres.
setlocal
set "PSQL=C:\Program Files\PostgreSQL\18\bin\psql.exe"
set "PGCLIENTENCODING=UTF8"
cd /d "%~dp0"

python exportar_datos.py || goto :error
"%PSQL%" -U postgres -h localhost -d postgres -tc "SELECT 1 FROM pg_database WHERE datname='gestor_insumos'" | find "1" >nul || ^
"%PSQL%" -U postgres -h localhost -d postgres -c "CREATE DATABASE gestor_insumos ENCODING 'UTF8' TEMPLATE template0" || goto :error
"%PSQL%" -U postgres -h localhost -d gestor_insumos -v ON_ERROR_STOP=1 -f 01_esquema.sql || goto :error
"%PSQL%" -U postgres -h localhost -d gestor_insumos -v ON_ERROR_STOP=1 -f 02_datos.sql || goto :error
echo.
echo Listo: base gestor_insumos creada (esquema "insumos").
pause
exit /b 0
:error
echo.
echo Hubo un error. Revisa los mensajes de arriba.
pause
exit /b 1
