@echo off
rem Doble clic: actualiza Snowflake (macros habilitados), genera Master + Cliente Final
rem de todos los CEDIS y publica a la carpeta configurada en config\config.json.
rem Deja el log en logs\cemex_matriz.log.
setlocal
cd /d "%~dp0"
call scripts\ejecutar_matriz.bat generar --log-archivo logs\cemex_matriz.log %*
set "CODIGO=%ERRORLEVEL%"
if not "%CODIGO%"=="0" (
  echo.
  echo *** Termino con errores ^(codigo %CODIGO%^). Revise logs\cemex_matriz.log ***
) else (
  echo.
  echo Proceso terminado correctamente.
)
if "%CEMEX_SIN_PAUSA%"=="" pause
exit /b %CODIGO%
