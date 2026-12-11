# =====================================================================
#  VIGILAR_CORREO_PLANNER.ps1  -  Me Llega S.A.
#  Corre cada hora via Task Scheduler. Revisa si llego el
#  "Estatus de Picking" de Planner. Si lo encuentra y NO se ha
#  procesado hoy, lo procesa UNA VEZ, abre el dashboard, notifica
#  y no vuelve a hacer nada hasta manana.
#  Rapido: entra, revisa, si no hay nada sale en segundos.
#  Requiere Outlook abierto.
# =====================================================================
param(
  [string]$NotificarA = "trujillo.c@ariumcorp.com"
)

$ErrorActionPreference = 'SilentlyContinue'
$base     = $PSScriptRoot
$marcador = Join-Path $base "_picking_procesado.txt"
$hoy      = (Get-Date).Date

# Si ya procesamos hoy, salir de inmediato (0 segundos de costo)
if (Test-Path $marcador) {
  $contenido = ([System.IO.File]::ReadAllText($marcador)).Trim()
  if ($contenido -eq $hoy.ToString('yyyy-MM-dd')) { exit 0 }
}

# Conectar a Outlook (si no esta abierto, salir y reintentar en 1 hora)
$ol = $null
try {
  $ol = [System.Runtime.InteropServices.Marshal]::GetActiveObject('Outlook.Application')
} catch { exit 0 }

$ns    = $ol.GetNamespace('MAPI')
$inbox = $ns.GetDefaultFolder(6)
$items = $inbox.Items
$items.Sort('[ReceivedTime]', $true)

# Buscar el adjunto "Estatus de Picking" llegado HOY
$encontrado = $false
foreach ($i in $items) {
  try {
    $rt = $i.ReceivedTime
    if ($null -eq $rt -or $rt.Date -gt $hoy) { continue }
    if ($rt.Date -lt $hoy) { break }
    foreach ($att in $i.Attachments) {
      if ("$($att.FileName)" -match '(?i)estatus.*picking.*\.(xlsx|xlsm)$') {
        $encontrado = $true; break
      }
    }
    if ($encontrado) { break }
  } catch {}
}

# Si no llego, salir. La tarea vuelve a intentar en 1 hora.
if (-not $encontrado) { exit 0 }

# === ENCONTRADO === Procesar todo
try {
  $ps1 = Join-Path $base "BUSCAR_CORREOS_PEDIDOS.ps1"
  & powershell -NoProfile -ExecutionPolicy Bypass -File $ps1 -Dias 3
} catch { exit 1 }

# Marcar como procesado hoy (SOLO si realmente proceso)
[System.IO.File]::WriteAllText($marcador, $hoy.ToString('yyyy-MM-dd'), [System.Text.Encoding]::UTF8)

# Abrir el dashboard para revision
try {
  $html = Join-Path $base "Dashboard Asignacion Picking.html"
  if (Test-Path $html) { Start-Process $html }
} catch {}

# Globo de notificacion
try {
  Add-Type -AssemblyName System.Windows.Forms
  $icon = New-Object System.Windows.Forms.NotifyIcon
  $icon.Icon    = [System.Drawing.SystemIcons]::Information
  $icon.Visible = $true
  $icon.BalloonTipTitle = "Dashboard Picking listo"
  $icon.BalloonTipText  = "El Estatus de Picking de hoy ya fue procesado. Revisa el dashboard y confirma."
  $icon.ShowBalloonTip(12000)
  Start-Sleep 13
  $icon.Dispose()
} catch {}

# Correo de aviso REACTIVADO y MEJORADO el 11-dic-2026 (formato Arium, Outlook-safe:
# tablas de ancho fijo, colores solidos, sin gradientes/bordes redondeados).
$fechaStr = $hoy.ToString('dd/MM/yyyy')
try {
  $mail = $ol.CreateItem(0)
  $mail.To      = $NotificarA
  $mail.Subject = "Dashboard de Picking listo - $fechaStr"
  $mail.HTMLBody = @"
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" border="0" style="background:#f3f5fa;font-family:'Segoe UI',Arial,sans-serif">
<tr><td align="center" style="padding:16px">
<table role="presentation" width="600" cellpadding="0" cellspacing="0" border="0" style="width:600px;background:#ffffff;border:1px solid #d7dceb">
<tr><td style="background:#0d2a6b;padding:16px 20px">
<div style="color:#ffffff;font-size:18px;font-weight:700">DASHBOARD DE PICKING <span style="color:#f5b400">&mdash; Bodega 1110</span></div>
<div style="color:#b9c6e6;font-size:12px;margin-top:4px">Asignacion y programacion del dia &middot; $fechaStr</div>
</td></tr>
<tr><td style="background:#f5b400;height:4px;line-height:4px;font-size:0">&nbsp;</td></tr>
<tr><td style="padding:20px;font-size:14px;color:#2a3550">
<p style="margin:0 0 14px">Hola Carlos,</p>
<p style="margin:0 0 14px">El <strong>Estatus de Picking del $fechaStr</strong> ya llego y fue <strong style="color:#1e8449">procesado automaticamente</strong>.</p>
<p style="margin:0 0 14px">El tablero ya se actualizo y se abrio en tu pantalla. Abrelo para revisar la asignacion contra el plan de Miguel y <strong>confirmar la programacion del dia</strong>.</p>
<table role="presentation" cellpadding="0" cellspacing="0" border="0" style="margin:6px 0 2px">
<tr><td style="background:#0d2a6b;padding:10px 18px"><span style="color:#f5b400;font-weight:700;font-size:13px">&#9656; Dashboard Asignacion Picking.html</span></td></tr>
</table>
</td></tr>
<tr><td style="padding:0 20px 20px">
<div style="border-top:1px solid #eeeeee;padding-top:10px;color:#8fa0c8;font-size:10px">Generado automaticamente &middot; Agente Picking / Me Llega S.A.</div>
</td></tr>
</table>
</td></tr>
</table>
"@
  $mail.Send()
} catch {}
