<#
  Vigilante del servidor HTTP de Conteos Ciclicos.
  Corre cada 5 min via tarea programada silenciosa.
  Si el puerto 8787 no esta escuchando, levanta SERVIDOR_CORREO.ps1 en background.
#>
$ErrorActionPreference = 'SilentlyContinue'
$DIR = Split-Path -Parent $MyInvocation.MyCommand.Path
$srv = Join-Path $DIR 'SERVIDOR_CORREO.ps1'

$c = Get-NetTCPConnection -State Listen -LocalPort 8787 -ErrorAction SilentlyContinue
if ($c) { exit 0 }

if (-not (Test-Path $srv)) { exit 1 }

$arg = '-WindowStyle Hidden -NoProfile -ExecutionPolicy Bypass -File "' + $srv + '"'
Start-Process -FilePath 'powershell.exe' -ArgumentList $arg -WindowStyle Hidden
exit 0
