<#
  Genera borrador Outlook con STATUS de conteos ciclicos:
  - Pendientes de cuadrar (Abierta)
  - Resueltas (ya corregidas)
  Fuente: seguimiento (30 dias) del conteo_data.js
#>
$ErrorActionPreference = 'Stop'
$DIR = Split-Path -Parent $MyInvocation.MyCommand.Path
$jsFile = Join-Path $DIR 'conteo_data.js'

if (-not (Test-Path $jsFile)) {
    Write-Host "ERROR: No existe conteo_data.js"
    exit 1
}

$raw = [System.IO.File]::ReadAllText($jsFile, [System.Text.Encoding]::UTF8)
$raw = $raw -replace '^window\.CONTEO_DATA\s*=\s*', ''
$raw = $raw -replace ';\s*$', ''
$data = $raw | ConvertFrom-Json

$fecha = $data.generado
$seguimiento = $data.seguimiento

if (-not $seguimiento -or $seguimiento.Count -eq 0) {
    Write-Host "No hay datos de seguimiento. Nada que enviar."
    exit 2
}

function FmtNum($n) { if ($null -eq $n) { return '-' }; return '{0:N0}' -f [double]$n }
$fechaCorta = (Get-Date).ToString('dd/MM/yyyy')

# Separar por status
$abiertas = @($seguimiento | Where-Object { $_.Status -eq 'Abierta' } | Sort-Object { [int]$_.Dias } -Descending)
$resueltas = @($seguimiento | Where-Object { $_.Status -eq 'Resuelto' } | Sort-Object { [int]$_.Dias } -Descending)
$criticas = @($abiertas | Where-Object { [int]$_.Dias -gt 3 })

$totalAbiertas = $abiertas.Count
$totalResueltas = $resueltas.Count
$totalCriticas = $criticas.Count
$promDias = if ($totalAbiertas -gt 0) {
    [math]::Round((($abiertas | Measure-Object -Property { [int]$_.Dias } -Sum).Sum / $totalAbiertas), 1)
} else { 0 }

# --- Fila abierta ---
function RowAbierta($s) {
    $dias = [int]$s.Dias
    $dif = [long]$s.Dif_Final
    $difReal = [long]$s.Dif_Real
    $tipo = if ($dif -gt 0) { 'SOBRANTE' } else { 'FALTANTE' }
    $colorDif = if ($dif -lt 0) { 'color:#d64541;font-weight:700' } else { 'color:#e67e22;font-weight:700' }
    $diasColor = if ($dias -gt 7) { 'background:#fdecea;color:#d64541' } elseif ($dias -gt 3) { 'background:#fff3e0;color:#e67e22' } else { 'background:#fef5e7;color:#b7700a' }
    $bgTipo = if ($tipo -eq 'FALTANTE') { 'background:#fdecea;color:#d64541' } else { 'background:#fff3e0;color:#e67e22' }
    return @"
<tr>
  <td style="padding:6px 10px;border:1px solid #d1d5db;text-align:center"><span style="padding:3px 10px;border-radius:10px;font-size:11px;font-weight:700;$diasColor">$($dias)d</span></td>
  <td style="padding:6px 10px;border:1px solid #d1d5db;font-size:12px">$($s.Fecha)</td>
  <td style="padding:6px 10px;border:1px solid #d1d5db">$($s.Pasillo)</td>
  <td style="padding:6px 10px;border:1px solid #d1d5db;font-weight:600">$($s.Location_id)</td>
  <td style="padding:6px 10px;border:1px solid #d1d5db;font-size:12px">$($s.ItemCode)</td>
  <td style="padding:6px 10px;border:1px solid #d1d5db;font-size:12px">$($s.ItemName)</td>
  <td style="padding:6px 10px;border:1px solid #d1d5db">$($s.Casa)</td>
  <td style="padding:6px 10px;border:1px solid #d1d5db">$($s.Usuario)</td>
  <td style="padding:6px 10px;border:1px solid #d1d5db;text-align:right;$colorDif">$(FmtNum $dif)</td>
  <td style="padding:6px 10px;border:1px solid #d1d5db;text-align:right;font-weight:700;color:#d64541">$(FmtNum $difReal)</td>
  <td style="padding:6px 10px;border:1px solid #d1d5db;text-align:center"><span style="padding:3px 10px;border-radius:10px;font-size:11px;font-weight:700;$bgTipo">$tipo</span></td>
</tr>
"@
}

# --- Fila resuelta ---
function RowResuelta($s) {
    $dias = [int]$s.Dias
    $dif = [long]$s.Dif_Final
    $tipo = if ($dif -gt 0) { 'SOBRANTE' } else { 'FALTANTE' }
    return @"
<tr>
  <td style="padding:6px 10px;border:1px solid #d1d5db;text-align:center;color:#6b7280;font-size:11px">$($dias)d</td>
  <td style="padding:6px 10px;border:1px solid #d1d5db;font-size:12px;color:#6b7280">$($s.Fecha)</td>
  <td style="padding:6px 10px;border:1px solid #d1d5db">$($s.Pasillo)</td>
  <td style="padding:6px 10px;border:1px solid #d1d5db;font-weight:600">$($s.Location_id)</td>
  <td style="padding:6px 10px;border:1px solid #d1d5db;font-size:12px">$($s.ItemCode)</td>
  <td style="padding:6px 10px;border:1px solid #d1d5db;font-size:12px">$($s.ItemName)</td>
  <td style="padding:6px 10px;border:1px solid #d1d5db">$($s.Casa)</td>
  <td style="padding:6px 10px;border:1px solid #d1d5db;text-align:right;color:#6b7280;font-size:12px">$(FmtNum $dif) $tipo</td>
  <td style="padding:6px 10px;border:1px solid #d1d5db;text-align:center"><span style="padding:3px 10px;border-radius:10px;font-size:11px;font-weight:700;background:#eafaf1;color:#1e8449">CUADRADA</span></td>
</tr>
"@
}

$filasAbiertas = ''
foreach ($s in $abiertas) { $filasAbiertas += (RowAbierta $s) }

$filasResueltas = ''
foreach ($s in ($resueltas | Select-Object -First 20)) { $filasResueltas += (RowResuelta $s) }

# --- Seccion Abiertas ---
$secAbiertas = ''
if ($totalAbiertas -gt 0) {
    $secAbiertas = @"
  <div style="margin-top:20px">
    <div style="padding:12px 16px;background:#fdecea;border-left:4px solid #d64541;border-radius:6px 6px 0 0">
      <span style="font-size:15px;font-weight:700;color:#d64541">Pendientes de cuadrar ($totalAbiertas)</span>
      <span style="font-size:12px;color:#6b7280;margin-left:12px">Diferencias abiertas segun inventario actual</span>
    </div>
    <table style="width:100%;border-collapse:collapse;font-size:13px;border:1px solid #d1d5db">
      <thead><tr style="background:#0d2a6b;color:white">
        <th style="padding:8px 10px;border:1px solid #0d2a6b;text-align:center;font-size:11px;text-transform:uppercase">Dias</th>
        <th style="padding:8px 10px;border:1px solid #0d2a6b;text-align:left;font-size:11px;text-transform:uppercase">Fecha</th>
        <th style="padding:8px 10px;border:1px solid #0d2a6b;text-align:left;font-size:11px;text-transform:uppercase">Pasillo</th>
        <th style="padding:8px 10px;border:1px solid #0d2a6b;text-align:left;font-size:11px;text-transform:uppercase">Ubicacion</th>
        <th style="padding:8px 10px;border:1px solid #0d2a6b;text-align:left;font-size:11px;text-transform:uppercase">Articulo</th>
        <th style="padding:8px 10px;border:1px solid #0d2a6b;text-align:left;font-size:11px;text-transform:uppercase">Descripcion</th>
        <th style="padding:8px 10px;border:1px solid #0d2a6b;text-align:left;font-size:11px;text-transform:uppercase">Casa</th>
        <th style="padding:8px 10px;border:1px solid #0d2a6b;text-align:left;font-size:11px;text-transform:uppercase">Usuario</th>
        <th style="padding:8px 10px;border:1px solid #0d2a6b;text-align:right;font-size:11px;text-transform:uppercase">Dif Orig</th>
        <th style="padding:8px 10px;border:1px solid #0d2a6b;text-align:right;font-size:11px;text-transform:uppercase">Dif Hoy</th>
        <th style="padding:8px 10px;border:1px solid #0d2a6b;text-align:center;font-size:11px;text-transform:uppercase">Tipo</th>
      </tr></thead>
      <tbody>$filasAbiertas</tbody>
    </table>
  </div>
"@
}

# --- Seccion Resueltas ---
$secResueltas = ''
if ($totalResueltas -gt 0) {
    $tituloRes = if ($totalResueltas -gt 20) { "Cuadradas recientemente (top 20 de $totalResueltas)" } else { "Cuadradas recientemente ($totalResueltas)" }
    $secResueltas = @"
  <div style="margin-top:24px">
    <div style="padding:12px 16px;background:#eafaf1;border-left:4px solid #1e8449;border-radius:6px 6px 0 0">
      <span style="font-size:15px;font-weight:700;color:#1e8449">$tituloRes</span>
      <span style="font-size:12px;color:#6b7280;margin-left:12px">Diferencias que ya cuadran segun inventario actual</span>
    </div>
    <table style="width:100%;border-collapse:collapse;font-size:13px;border:1px solid #d1d5db">
      <thead><tr style="background:#1e8449;color:white">
        <th style="padding:8px 10px;border:1px solid #1e8449;text-align:center;font-size:11px;text-transform:uppercase">Dias</th>
        <th style="padding:8px 10px;border:1px solid #1e8449;text-align:left;font-size:11px;text-transform:uppercase">Fecha</th>
        <th style="padding:8px 10px;border:1px solid #1e8449;text-align:left;font-size:11px;text-transform:uppercase">Pasillo</th>
        <th style="padding:8px 10px;border:1px solid #1e8449;text-align:left;font-size:11px;text-transform:uppercase">Ubicacion</th>
        <th style="padding:8px 10px;border:1px solid #1e8449;text-align:left;font-size:11px;text-transform:uppercase">Articulo</th>
        <th style="padding:8px 10px;border:1px solid #1e8449;text-align:left;font-size:11px;text-transform:uppercase">Descripcion</th>
        <th style="padding:8px 10px;border:1px solid #1e8449;text-align:left;font-size:11px;text-transform:uppercase">Casa</th>
        <th style="padding:8px 10px;border:1px solid #1e8449;text-align:right;font-size:11px;text-transform:uppercase">Dif Orig</th>
        <th style="padding:8px 10px;border:1px solid #1e8449;text-align:center;font-size:11px;text-transform:uppercase">Status</th>
      </tr></thead>
      <tbody>$filasResueltas</tbody>
    </table>
  </div>
"@
}

$html = @"
<div style="font-family:Calibri,Arial,sans-serif;max-width:1150px;margin:0 auto">
  <table style="width:100%;border:none;margin-bottom:20px">
    <tr>
      <td style="border:none;padding:0">
        <div style="display:inline-block;width:6px;height:32px;background:#f5b400;border-radius:3px;vertical-align:middle;margin-right:10px"></div>
        <span style="font-size:20px;font-weight:700;color:#0d2a6b;vertical-align:middle">Conteos Ciclicos - Status de Seguimiento</span>
        <br><span style="font-size:13px;color:#6b7280">$fechaCorta &nbsp;|&nbsp; Ultimos 30 dias &nbsp;|&nbsp; Generado: $fecha</span>
      </td>
    </tr>
  </table>

  <table style="border:none;margin-bottom:20px;width:100%">
    <tr>
      <td style="border:none;padding:10px 16px;background:#d64541;color:white;border-radius:6px;text-align:center;width:25%">
        <div style="font-size:24px;font-weight:700">$totalAbiertas</div>
        <div style="font-size:11px;text-transform:uppercase;letter-spacing:1px;opacity:0.9">Pendientes</div>
      </td>
      <td style="border:none;width:8px"></td>
      <td style="border:none;padding:10px 16px;background:#1e8449;color:white;border-radius:6px;text-align:center;width:25%">
        <div style="font-size:24px;font-weight:700">$totalResueltas</div>
        <div style="font-size:11px;text-transform:uppercase;letter-spacing:1px;opacity:0.9">Cuadradas</div>
      </td>
      <td style="border:none;width:8px"></td>
      <td style="border:none;padding:10px 16px;background:#e67e22;color:white;border-radius:6px;text-align:center;width:25%">
        <div style="font-size:24px;font-weight:700">$totalCriticas</div>
        <div style="font-size:11px;text-transform:uppercase;letter-spacing:1px;opacity:0.9">Criticas (&gt;3d)</div>
      </td>
      <td style="border:none;width:8px"></td>
      <td style="border:none;padding:10px 16px;background:#0d2a6b;color:white;border-radius:6px;text-align:center;width:25%">
        <div style="font-size:24px;font-weight:700">$promDias</div>
        <div style="font-size:11px;text-transform:uppercase;letter-spacing:1px;opacity:0.9">Prom. dias</div>
      </td>
    </tr>
  </table>

$secAbiertas
$secResueltas

  <p style="font-size:11px;color:#9ca3af;margin-top:20px;text-align:center">
    Generado automaticamente desde Conteos Ciclicos Korber &bull; $fechaCorta
  </p>
</div>
"@

$subject = "Status Conteos Ciclicos $fechaCorta - $totalAbiertas pendiente(s) / $totalResueltas cuadrada(s)"

try {
    $outlook = New-Object -ComObject Outlook.Application
    $mail = $outlook.CreateItem(0)
    $mail.Subject = $subject
    $mail.HTMLBody = $html
    $mail.Display()
    Write-Host "Borrador creado: $subject"
} catch {
    Write-Host "Error al crear borrador: $_"
    exit 1
}
