<#
  Ejecuta la CLI desde la raíz del proyecto sin instalar el paquete.
  Ejemplos:
    .\scripts\ejecutar_matriz.ps1 generar --cedis D836 D838
    .\scripts\ejecutar_matriz.ps1 generar --sync --sync-estricto --json
#>
$ErrorActionPreference = 'Stop'
$raiz = Split-Path -Parent $PSScriptRoot
$env:PYTHONPATH = Join-Path $raiz 'src'
$env:PYTHONIOENCODING = 'utf-8'
$py = if (Test-Path (Join-Path $raiz '.venv\Scripts\python.exe')) { Join-Path $raiz '.venv\Scripts\python.exe' } else { 'python' }
& $py -m cemex_matriz @args
exit $LASTEXITCODE
