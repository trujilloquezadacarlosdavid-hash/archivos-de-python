<#
  Loop de extraccion cada 5 min para auto-refresh del dashboard
  Se ejecuta en background desde ACTUALIZAR_CONTEOS.bat
#>
$DIR = Split-Path -Parent $MyInvocation.MyCommand.Path
$script = Join-Path $DIR 'EXTRAER_CONTEOS.ps1'

while ($true) {
    try {
        & $script 2>&1 | Out-Null
        $ts = (Get-Date).ToString('HH:mm:ss')
        [Console]::Title = "Conteos Loop - Ultima: $ts"
    } catch {}
    Start-Sleep -Seconds 300
}
