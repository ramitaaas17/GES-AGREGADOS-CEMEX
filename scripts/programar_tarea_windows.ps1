<#
  Registra una tarea programada de Windows que genera las matrices a diario.
  La tarea sincroniza Snowflake (macros habilitados), genera y publica. Requiere Excel
  instalado y la sesión del usuario iniciada (Excel COM no funciona como servicio).
  Use -SinSnowflake para omitir la sincronización.

  Ejemplo:  powershell -ExecutionPolicy Bypass -File .\scripts\programar_tarea_windows.ps1 -Hora 06:30
  Eliminar: Unregister-ScheduledTask -TaskName 'CEMEX Matriz Precios' -Confirm:$false
#>
param(
    [string]$Hora = '06:30',
    [string]$NombreTarea = 'CEMEX Matriz Precios',
    [switch]$SinSnowflake
)
$ErrorActionPreference = 'Stop'
$raiz = Split-Path -Parent $PSScriptRoot
$script = Join-Path $raiz 'scripts\ejecutar_matriz.ps1'
$args_cli = 'generar --json --log-archivo "{0}"' -f (Join-Path $raiz 'logs\cemex_matriz.log')
if ($SinSnowflake) { $args_cli += ' --sin-sync' }

$accion = New-ScheduledTaskAction -Execute 'powershell.exe' `
    -Argument ('-NoProfile -ExecutionPolicy Bypass -File "{0}" {1}' -f $script, $args_cli) `
    -WorkingDirectory $raiz
$disparador = New-ScheduledTaskTrigger -Daily -At $Hora
$config = New-ScheduledTaskSettingsSet -StartWhenAvailable -ExecutionTimeLimit (New-TimeSpan -Hours 2) `
    -MultipleInstances IgnoreNew
# Se ejecuta con la cuenta actual y privilegios normales (no elevados).
$principal = New-ScheduledTaskPrincipal -UserId $env:USERNAME -LogonType Interactive -RunLevel Limited
Register-ScheduledTask -TaskName $NombreTarea -Action $accion -Trigger $disparador `
    -Settings $config -Principal $principal -Force | Out-Null
Write-Host "Tarea '$NombreTarea' registrada a las $Hora."
