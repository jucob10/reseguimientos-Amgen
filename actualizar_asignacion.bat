@echo off
cd /d "%~dp0"
echo Actualizando la base de asignacion de la pagina...
python scripts\actualizar_asignacion.py %*
echo.
pause
