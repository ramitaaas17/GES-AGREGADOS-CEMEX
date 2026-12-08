@echo off
rem Ejecuta la CLI desde la raiz del proyecto sin instalar el paquete.
rem Ejemplos:
rem   scripts\ejecutar_matriz.bat generar --cedis D836 D838
rem   scripts\ejecutar_matriz.bat generar --sync --sync-estricto --json
setlocal
set "RAIZ=%~dp0.."
set "PYTHONPATH=%RAIZ%\src"
set "PYTHONIOENCODING=utf-8"
if exist "%RAIZ%\.venv\Scripts\python.exe" (set "PY=%RAIZ%\.venv\Scripts\python.exe") else (set "PY=python")
"%PY%" -m cemex_matriz %*
exit /b %ERRORLEVEL%
