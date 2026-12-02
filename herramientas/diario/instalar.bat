@echo off
rem Instala lo necesario y programa la tarea: lunes a viernes a las 22:00.
cd /d "%~dp0"
where node >nul 2>nul || (echo Falta Node.js: instalarlo desde https://nodejs.org ^(version LTS^) y volver a ejecutar esto. & pause & exit /b 1)
call npm install --omit=dev || (echo No se pudo instalar. & pause & exit /b 1)
if not exist config.json (copy config.ejemplo.json config.json >nul & echo Se creo config.json: completar usuario y clave del robot. & notepad config.json)
schtasks /Create /F /TN "Gestion de Cargas - Excel diario" /TR "\"%~dp0ejecutar.bat\"" /SC WEEKLY /D MON,TUE,WED,THU,FRI /ST 22:00
echo.
echo Listo. Para probar ahora: doble clic en ejecutar.bat y mirar excel-diario.log
pause
