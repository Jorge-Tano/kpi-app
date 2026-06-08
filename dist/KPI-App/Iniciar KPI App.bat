@echo off
echo Iniciando KPI App...
echo Accede en: http://localhost:5000
echo Red local:  http://%COMPUTERNAME%:5000
echo.
echo Para cerrar presiona Ctrl+C
start http://localhost:5000
"KPI-App.exe"
pause
