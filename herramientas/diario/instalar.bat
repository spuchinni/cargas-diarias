@echo off
rem Programa las tareas con tu usuario (sin administrador): lunes a viernes a las 23:00 y sabados a las 16:15.
cd /d "%~dp0"
if not exist "%~dp0CargasDiarias.xlsm" (
  echo Falta CargasDiarias.xlsm en esta carpeta: crearlo importando CargasDiarias.bas ^(ver LEEME.md^).
  pause & exit /b 1
)
if not exist config.ini (copy config.ejemplo.ini config.ini >nul & echo Se creo config.ini: completar la clave del robot y guardar. & notepad config.ini)
schtasks /Create /F /TN "Gestion de Cargas - Excel diario" /TR "wscript.exe \"%~dp0ejecutar.vbs\"" /SC WEEKLY /D MON,TUE,WED,THU,FRI /ST 23:00
schtasks /Create /F /TN "Gestion de Cargas - Excel diario (sabado)" /TR "wscript.exe \"%~dp0ejecutar.vbs\"" /SC WEEKLY /D SAT /ST 16:15
echo.
echo Listo. Para probar ahora: doble clic en ejecutar.vbs y mirar excel-diario.log
pause
