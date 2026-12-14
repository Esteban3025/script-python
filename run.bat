@echo off
setlocal
set "PYTHON=C:\Program Files\Python313\python.exe"
set "SCRIPT=%~dp0main.py"
set "LOG=%~dp0run.log"

echo Actualizando clientes.json y Supabase...
echo.

rem Los errores van a run.log porque, si el bat corre oculto, nadie ve la consola.
rem No usar pause ni timeout: en ejecucion oculta quedarian colgados.
"%PYTHON%" -u "%SCRIPT%" 2> "%LOG%"
set "RESULT=%errorlevel%"

echo.
if %RESULT% neq 0 (
    echo ERROR. Revisar %LOG%
) else (
    echo Proceso finalizado correctamente.
)

ping -n 3 127.0.0.1 >nul
exit /b %RESULT%
