@echo off
rem Genera CARGAS DIARIAS.xlsx ahora (lo mismo que hace la tarea programada a las 22 hs).
cd /d "%~dp0"
node excel-diario.mjs >> excel-diario.log 2>&1
