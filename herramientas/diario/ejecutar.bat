@echo off
rem Genera CARGAS DIARIAS.xlsx ahora (lo mismo que hace la tarea programada a las 22 hs).
rem Usa el Node portable de la subcarpeta "node" (sin instalar nada); si no esta, el Node instalado.
cd /d "%~dp0"
set NODE=node
if exist "%~dp0node\node.exe" set NODE="%~dp0node\node.exe"
%NODE% excel-diario.cjs >> excel-diario.log 2>&1
