@echo off
rem No necesita permisos de administrador: deja el config y programa la tarea con tu usuario
rem (lunes a viernes a las 22:00).
cd /d "%~dp0"
if not exist "%~dp0node\node.exe" (
  where node >nul 2>nul || (
    echo Falta Node portable: bajar el ZIP "Windows Binary (.zip)" de https://nodejs.org/en/download,
    echo descomprimirlo y dejar la carpeta con el nombre "node" aca adentro ^(que quede node\node.exe^).
    pause & exit /b 1
  )
)
if not exist config.json (copy config.ejemplo.json config.json >nul & echo Se creo config.json: completar la clave del robot y guardar. & notepad config.json)
schtasks /Create /F /TN "Gestion de Cargas - Excel diario" /TR "\"%~dp0ejecutar.bat\"" /SC WEEKLY /D MON,TUE,WED,THU,FRI /ST 22:00
echo.
echo Listo. Para probar ahora: doble clic en ejecutar.bat y mirar excel-diario.log
pause
