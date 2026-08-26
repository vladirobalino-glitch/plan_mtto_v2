@echo off
title Dashboard Mantenimiento
cd /d "%~dp0"

where pythonw >nul 2>nul
if %errorlevel%==0 (
    start "" pythonw app_gui.py
    goto :eof
)

where python >nul 2>nul
if %errorlevel%==0 (
    python app_gui.py
    goto :eof
)

echo.
echo No se encontro Python instalado en este equipo.
echo Pide a IT que instale Python (no requiere nada mas, esta app no usa
echo librerias externas: no necesita pip ni conexion a internet).
echo.
pause
