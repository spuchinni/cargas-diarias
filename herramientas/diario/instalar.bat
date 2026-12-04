@echo off
rem Programa las tareas con tu usuario (sin administrador): Excel diario lunes a viernes 23:00 y sabados 16:15;
rem HR manuales (antes de la planilla de HR del sistema) lunes a viernes 21:45 y sabados 15:45.
cd /d "%~dp0"
if not exist "%~dp0CargasDiarias.xlsm" (
  echo Falta CargasDiarias.xlsm en esta carpeta: crearlo importando CargasDiarias.bas ^(ver LEEME.md^).
  pause & exit /b 1
)
if not exist config.ini (copy config.ejemplo.ini config.ini >nul & echo Se creo config.ini: completar la clave del robot y guardar. & notepad config.ini)
schtasks /Create /F /TN "Gestion de Cargas - Excel diario" /TR "wscript.exe \"%~dp0ejecutar.vbs\"" /SC WEEKLY /D MON,TUE,WED,THU,FRI /ST 23:00
schtasks /Create /F /TN "Gestion de Cargas - Excel diario (sabado)" /TR "wscript.exe \"%~dp0ejecutar.vbs\"" /SC WEEKLY /D SAT /ST 16:15
schtasks /Create /F /TN "Gestion de Cargas - HR manuales" /TR "wscript.exe \"%~dp0ejecutar.vbs\" hrmanuales" /SC WEEKLY /D MON,TUE,WED,THU,FRI /ST 21:45
schtasks /Create /F /TN "Gestion de Cargas - HR manuales (sabado)" /TR "wscript.exe \"%~dp0ejecutar.vbs\" hrmanuales" /SC WEEKLY /D SAT /ST 15:45
echo.
echo Listo. Para probar ahora: doble clic en ejecutar.vbs y mirar excel-diario.log
pause
