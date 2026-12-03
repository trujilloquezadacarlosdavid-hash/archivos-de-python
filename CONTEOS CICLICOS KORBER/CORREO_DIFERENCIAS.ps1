<#
  Genera borrador Outlook con diferencias de conteos ciclicos del dia
  Lee conteo_data.js y cruza hoy + cruce para armar tabla HTML
#>
$ErrorActionPreference = 'Stop'
$DIR = Split-Path -Parent $MyInvocation.MyCommand.Path
$jsFile = Join-Path $DIR 'conteo_data.js'

if (-not (Test-Path $jsFile)) {
    Write-Host "ERROR: No existe conteo_data.js. Ejecuta ACTUALIZAR_CONTEOS.bat primero."
    exit 1
}

$raw = [System.IO.File]::ReadAllText($jsFile, [System.Text.Encoding]::UTF8)
$raw = $raw -replace '^window\.CONTEO_DATA\s*=\s*', ''
$raw = $raw -replace ';\s*$', ''
$data = $raw | ConvertFrom-Json

$fecha = $data.generado
$hoy = $data.hoy
$cruce = $data.cruce

if (-not $hoy -or $hoy.Count -eq 0) {
    Write-Host "No hay conteos de hoy. Nada que enviar."
    exit 0
}

$cruceMap = @{}
foreach ($c in $cruce) {
    $key = "$($c.Conteo)|$($c.Location_id)|$($c.ItemCode)"
    $cruceMap[$key] = $c
}

$hoy = $hoy | Where-Object { $_.Bodega -like '1110*' }
$totalUbic = @($hoy).Count
$totalHits = @($hoy | Where-Object { [int]$_.Dif_Final -eq 0 }).Count
$totalMisses = @($hoy | Where-Object { [int]$_.Dif_Final -ne 0 }).Count
$pctHit = if ($totalUbic -gt 0) { [math]::Round(($totalHits / $totalUbic) * 100, 1) } else { 0 }

$diferencias = @()
foreach ($r in $hoy) {
    $key = "$($r.Conteo)|$($r.Location_id)|$($r.ItemCode)"
    $c = $cruceMap[$key]
    $difFinal = [int]$r.Dif_Final
    $conteoFinal = [long]$r.Conteo_Final
    $conteoB = [long]$r.Conteo_B
    $invActual = if ($c) { [long]$c.Inv_Actual } else { $null }
    $picking = if ($c) { [long]$c.Picking_Proceso } else { 0 }
    $difReal = if ($c) { [long]$c.Dif_Real } else { $difFinal }

    if ($difFinal -ne 0) {
        $tipo = if ($difFinal -gt 0) { 'SOBRANTE' } else { 'FALTANTE' }
        $fuente = if ($conteoB -ne 0) { 'Reconteo' } else { '1er Conteo' }

        $diferencias += [PSCustomObject]@{
            Conteo       = $r.Conteo
            Pasillo      = $r.Pasillo
            Ubicacion    = $r.Location_id
            Articulo     = $r.ItemCode
            Descripcion  = $r.ItemName
            Casa         = $r.Casa
            Usuario      = $r.Usuario
            SistConteo   = [long]$r.Cant_Sistema
            ConteoFinal  = $conteoFinal
            Diferencia   = $difFinal
            Tipo         = $tipo
            Fuente       = $fuente
        }
    }
}

$faltantes = ($diferencias | Where-Object { $_.Diferencia -lt 0 }).Count
$sobrantes = ($diferencias | Where-Object { $_.Diferencia -gt 0 }).Count
$fechaCorta = (Get-Date).ToString('dd/MM/yyyy')

function FmtNum($n) { if ($null -eq $n) { return '-' }; return '{0:N0}' -f [double]$n }

# --- Detectar cruces sobrante/faltante del mismo SKU ---
$skuGroup = $diferencias | Group-Object Articulo
$cruces = @()
foreach ($g in $skuGroup) {
    $sob = $g.Group | Where-Object { $_.Diferencia -gt 0 }
    $fal = $g.Group | Where-Object { $_.Diferencia -lt 0 }
    if ($sob -and $fal) {
        $totalSob = ($sob | Measure-Object -Property Diferencia -Sum).Sum
        $totalFal = ($fal | Measure-Object -Property Diferencia -Sum).Sum
        $neto = $totalSob + $totalFal
        if ($neto -eq 0) {
            $comentario = "Se resuelve completamente con movimiento interno"
        } elseif ($neto -gt 0) {
            $comentario = "Mover $(FmtNum ([math]::Abs($totalFal))) und. Quedan $(FmtNum $neto) und. sobrantes por ajustar"
        } else {
            $comentario = "Mover $(FmtNum $totalSob) und. Quedan $(FmtNum ([math]::Abs($neto))) und. faltantes por ajustar"
        }
        $cruces += [PSCustomObject]@{
            Articulo    = $g.Name
            Descripcion = ($g.Group | Select-Object -First 1).Descripcion
            Sobrantes   = ($sob | ForEach-Object { "$($_.Ubicacion) (+$(FmtNum $_.Diferencia))" }) -join ', '
            Faltantes   = ($fal | ForEach-Object { "$($_.Ubicacion) ($(FmtNum $_.Diferencia))" }) -join ', '
            Comentario  = $comentario
        }
    }
}

# --- Diferencias abiertas >3 dias desde seguimiento ---
$seguimiento = $data.seguimiento
$antiguas = @()
if ($seguimiento) {
    foreach ($s in $seguimiento) {
        $dias = [int]$s.Dias
        $st = $s.Status
        if ($st -eq 'Abierta' -and $dias -gt 3) {
            $antiguas += [PSCustomObject]@{
                Fecha       = $s.Fecha
                Dias        = $dias
                Ubicacion   = $s.Location_id
                Articulo    = $s.ItemCode
                Descripcion = $s.ItemName
                Dif         = [long]$s.Dif_Final
            }
        }
    }
    $antiguas = $antiguas | Sort-Object Dias -Descending | Select-Object -First 15
}

$filas = ''
foreach ($d in $diferencias) {
    $colorDif = if ($d.Diferencia -lt 0) { 'color:#d64541;font-weight:700' } else { 'color:#e67e22;font-weight:700' }
    $bgTipo = if ($d.Tipo -eq 'FALTANTE') { 'background:#fdecea;color:#d64541' } else { 'background:#fff3e0;color:#e67e22' }
    $bgFuente = if ($d.Fuente -eq 'Reconteo') { 'background:#eaf2fd;color:#0d2a6b' } else { 'background:#f3f4f6;color:#6b7280' }

    $filas += @"
<tr>
  <td style="padding:8px 12px;border:1px solid #d1d5db;text-align:center">$($d.Conteo)</td>
  <td style="padding:8px 12px;border:1px solid #d1d5db">$($d.Pasillo)</td>
  <td style="padding:8px 12px;border:1px solid #d1d5db;font-weight:600">$($d.Ubicacion)</td>
  <td style="padding:8px 12px;border:1px solid #d1d5db;font-size:12px">$($d.Articulo)</td>
  <td style="padding:8px 12px;border:1px solid #d1d5db;font-size:12px">$($d.Descripcion)</td>
  <td style="padding:8px 12px;border:1px solid #d1d5db">$($d.Casa)</td>
  <td style="padding:8px 12px;border:1px solid #d1d5db">$($d.Usuario)</td>
  <td style="padding:8px 12px;border:1px solid #d1d5db;text-align:right">$(FmtNum $d.SistConteo)</td>
  <td style="padding:8px 12px;border:1px solid #d1d5db;text-align:right">$(FmtNum $d.ConteoFinal)</td>
  <td style="padding:8px 12px;border:1px solid #d1d5db;text-align:right;$colorDif">$(FmtNum $d.Diferencia)</td>
  <td style="padding:8px 12px;border:1px solid #d1d5db;text-align:center"><span style="padding:4px 12px;border-radius:12px;font-size:12px;font-weight:700;$bgTipo">$($d.Tipo)</span></td>
  <td style="padding:8px 12px;border:1px solid #d1d5db;text-align:center"><span style="padding:3px 10px;border-radius:10px;font-size:11px;font-weight:600;$bgFuente">$($d.Fuente)</span></td>
</tr>
"@
}

$html = @"
<div style="font-family:Calibri,Arial,sans-serif;max-width:1100px;margin:0 auto">
  <table style="width:100%;border:none;margin-bottom:20px">
    <tr>
      <td style="border:none;padding:0">
        <div style="display:inline-block;width:6px;height:32px;background:#f5b400;border-radius:3px;vertical-align:middle;margin-right:10px"></div>
        <span style="font-size:20px;font-weight:700;color:#0d2a6b;vertical-align:middle">Conteos Ciclicos - Diferencias Detectadas</span>
        <br><span style="font-size:13px;color:#6b7280">$fechaCorta &nbsp;|&nbsp; Generado: $fecha &nbsp;|&nbsp; Fuente: Korber One</span>
      </td>
    </tr>
  </table>

  <table style="border:none;margin-bottom:20px;width:100%">
    <tr>
      <td style="border:none;padding:8px 16px;background:#0d2a6b;color:white;border-radius:6px;text-align:center;width:25%">
        <div style="font-size:22px;font-weight:700">$totalUbic</div>
        <div style="font-size:11px;text-transform:uppercase;letter-spacing:1px;opacity:0.85">Ubicaciones</div>
      </td>
      <td style="border:none;width:8px"></td>
      <td style="border:none;padding:8px 16px;background:#1e8449;color:white;border-radius:6px;text-align:center;width:25%">
        <div style="font-size:22px;font-weight:700">$pctHit%</div>
        <div style="font-size:11px;text-transform:uppercase;letter-spacing:1px;opacity:0.85">Exactitud</div>
      </td>
      <td style="border:none;width:8px"></td>
      <td style="border:none;padding:8px 16px;background:#d64541;color:white;border-radius:6px;text-align:center;width:25%">
        <div style="font-size:22px;font-weight:700">$faltantes</div>
        <div style="font-size:11px;text-transform:uppercase;letter-spacing:1px;opacity:0.85">Faltantes</div>
      </td>
      <td style="border:none;width:8px"></td>
      <td style="border:none;padding:8px 16px;background:#e67e22;color:white;border-radius:6px;text-align:center;width:25%">
        <div style="font-size:22px;font-weight:700">$sobrantes</div>
        <div style="font-size:11px;text-transform:uppercase;letter-spacing:1px;opacity:0.85">Sobrantes</div>
      </td>
    </tr>
  </table>

  <table style="width:100%;border-collapse:collapse;font-size:13px;border:1px solid #d1d5db">
    <thead>
      <tr style="background:#0d2a6b;color:white">
        <th style="padding:10px 12px;border:1px solid #0d2a6b;text-align:center;font-size:11px;text-transform:uppercase;letter-spacing:0.5px">Conteo</th>
        <th style="padding:10px 12px;border:1px solid #0d2a6b;text-align:left;font-size:11px;text-transform:uppercase;letter-spacing:0.5px">Pasillo</th>
        <th style="padding:10px 12px;border:1px solid #0d2a6b;text-align:left;font-size:11px;text-transform:uppercase;letter-spacing:0.5px">Ubicacion</th>
        <th style="padding:10px 12px;border:1px solid #0d2a6b;text-align:left;font-size:11px;text-transform:uppercase;letter-spacing:0.5px">Articulo</th>
        <th style="padding:10px 12px;border:1px solid #0d2a6b;text-align:left;font-size:11px;text-transform:uppercase;letter-spacing:0.5px">Descripcion</th>
        <th style="padding:10px 12px;border:1px solid #0d2a6b;text-align:left;font-size:11px;text-transform:uppercase;letter-spacing:0.5px">Casa</th>
        <th style="padding:10px 12px;border:1px solid #0d2a6b;text-align:left;font-size:11px;text-transform:uppercase;letter-spacing:0.5px">Usuario</th>
        <th style="padding:10px 12px;border:1px solid #0d2a6b;text-align:right;font-size:11px;text-transform:uppercase;letter-spacing:0.5px">Sistema</th>
        <th style="padding:10px 12px;border:1px solid #0d2a6b;text-align:right;font-size:11px;text-transform:uppercase;letter-spacing:0.5px">Conteo Final</th>
        <th style="padding:10px 12px;border:1px solid #0d2a6b;text-align:right;font-size:11px;text-transform:uppercase;letter-spacing:0.5px">Diferencia</th>
        <th style="padding:10px 12px;border:1px solid #0d2a6b;text-align:center;font-size:11px;text-transform:uppercase;letter-spacing:0.5px">Tipo</th>
        <th style="padding:10px 12px;border:1px solid #0d2a6b;text-align:center;font-size:11px;text-transform:uppercase;letter-spacing:0.5px">Fuente</th>
      </tr>
    </thead>
    <tbody>
$filas
    </tbody>
  </table>

SECCION_CRUCES
SECCION_ANTIGUAS
  <p style="font-size:11px;color:#9ca3af;margin-top:16px;text-align:center">
    Generado automaticamente desde Conteos Ciclicos Korber &bull; $fechaCorta
  </p>
</div>
"@

# --- Build cruces section ---
$secCruces = ''
if ($cruces.Count -gt 0) {
    $filasCruce = ''
    foreach ($c in $cruces) {
        $bgComentario = if ($c.Comentario -like '*completamente*') { 'background:#eafaf1;color:#1e8449' } else { 'background:#fef5e7;color:#b7700a' }
        $filasCruce += @"
<tr>
  <td style="padding:8px 12px;border:1px solid #d1d5db;font-size:12px;font-weight:600">$($c.Articulo)</td>
  <td style="padding:8px 12px;border:1px solid #d1d5db;font-size:12px">$($c.Descripcion)</td>
  <td style="padding:8px 12px;border:1px solid #d1d5db;font-size:12px;color:#e67e22;font-weight:600">$($c.Sobrantes)</td>
  <td style="padding:8px 12px;border:1px solid #d1d5db;font-size:12px;color:#d64541;font-weight:600">$($c.Faltantes)</td>
  <td style="padding:8px 12px;border:1px solid #d1d5db;font-size:11px;font-weight:600;$bgComentario">$($c.Comentario)</td>
</tr>
"@
    }
    $secCruces = @"
  <div style="margin-top:24px;padding:16px;background:#fff3e0;border-left:4px solid #e67e22;border-radius:6px">
    <span style="font-size:15px;font-weight:700;color:#e67e22">Accion Requerida: Mismo SKU con sobrante y faltante</span>
    <p style="font-size:12px;color:#6b7280;margin:6px 0 12px">Estos articulos tienen sobrante en una ubicacion y faltante en otra. Resolver con movimiento interno.</p>
    <table style="width:100%;border-collapse:collapse;font-size:13px;border:1px solid #d1d5db">
      <thead><tr style="background:#e67e22;color:white">
        <th style="padding:8px 12px;border:1px solid #e67e22;text-align:left;font-size:11px;text-transform:uppercase">Articulo</th>
        <th style="padding:8px 12px;border:1px solid #e67e22;text-align:left;font-size:11px;text-transform:uppercase">Descripcion</th>
        <th style="padding:8px 12px;border:1px solid #e67e22;text-align:left;font-size:11px;text-transform:uppercase">Sobrante en</th>
        <th style="padding:8px 12px;border:1px solid #e67e22;text-align:left;font-size:11px;text-transform:uppercase">Faltante en</th>
        <th style="padding:8px 12px;border:1px solid #e67e22;text-align:left;font-size:11px;text-transform:uppercase">Comentario</th>
      </tr></thead>
      <tbody>$filasCruce</tbody>
    </table>
  </div>
"@
}
$html = $html -replace 'SECCION_CRUCES', $secCruces

# --- Build antiguas section ---
$secAntiguas = ''
if ($antiguas.Count -gt 0) {
    $filasAnt = ''
    foreach ($a in $antiguas) {
        $diasColor = if ($a.Dias -gt 7) { 'background:#fdecea;color:#d64541' } else { 'background:#fff3e0;color:#e67e22' }
        $tipoAnt = if ($a.Dif -gt 0) { 'SOBRANTE' } else { 'FALTANTE' }
        $filasAnt += @"
<tr>
  <td style="padding:6px 10px;border:1px solid #d1d5db;text-align:center"><span style="padding:2px 8px;border-radius:10px;font-size:11px;font-weight:700;$diasColor">$($a.Dias)d</span></td>
  <td style="padding:6px 10px;border:1px solid #d1d5db">$($a.Fecha)</td>
  <td style="padding:6px 10px;border:1px solid #d1d5db;font-weight:600">$($a.Ubicacion)</td>
  <td style="padding:6px 10px;border:1px solid #d1d5db;font-size:12px">$($a.Articulo)</td>
  <td style="padding:6px 10px;border:1px solid #d1d5db;font-size:12px">$($a.Descripcion)</td>
  <td style="padding:6px 10px;border:1px solid #d1d5db;text-align:right;font-weight:700">$(FmtNum $a.Dif)</td>
  <td style="padding:6px 10px;border:1px solid #d1d5db;text-align:center;font-weight:600">$tipoAnt</td>
</tr>
"@
    }
    $secAntiguas = @"
  <div style="margin-top:24px;padding:16px;background:#fdecea;border-left:4px solid #d64541;border-radius:6px">
    <span style="font-size:15px;font-weight:700;color:#d64541">Alerta: Diferencias sin resolver (mas de 3 dias)</span>
    <p style="font-size:12px;color:#6b7280;margin:6px 0 12px">Top 15 diferencias abiertas mas antiguas que requieren seguimiento.</p>
    <table style="width:100%;border-collapse:collapse;font-size:13px;border:1px solid #d1d5db">
      <thead><tr style="background:#d64541;color:white">
        <th style="padding:8px 10px;border:1px solid #d64541;text-align:center;font-size:11px;text-transform:uppercase">Dias</th>
        <th style="padding:8px 10px;border:1px solid #d64541;text-align:left;font-size:11px;text-transform:uppercase">Fecha</th>
        <th style="padding:8px 10px;border:1px solid #d64541;text-align:left;font-size:11px;text-transform:uppercase">Ubicacion</th>
        <th style="padding:8px 10px;border:1px solid #d64541;text-align:left;font-size:11px;text-transform:uppercase">Articulo</th>
        <th style="padding:8px 10px;border:1px solid #d64541;text-align:left;font-size:11px;text-transform:uppercase">Descripcion</th>
        <th style="padding:8px 10px;border:1px solid #d64541;text-align:right;font-size:11px;text-transform:uppercase">Diferencia</th>
        <th style="padding:8px 10px;border:1px solid #d64541;text-align:center;font-size:11px;text-transform:uppercase">Tipo</th>
      </tr></thead>
      <tbody>$filasAnt</tbody>
    </table>
  </div>
"@
}
$html = $html -replace 'SECCION_ANTIGUAS', $secAntiguas

if ($diferencias.Count -eq 0) {
    $html = @"
<div style="font-family:Calibri,Arial,sans-serif;max-width:800px;margin:0 auto;text-align:center;padding:40px">
  <div style="display:inline-block;width:6px;height:32px;background:#f5b400;border-radius:3px;vertical-align:middle;margin-right:10px"></div>
  <span style="font-size:20px;font-weight:700;color:#0d2a6b;vertical-align:middle">Conteos Ciclicos - Sin Diferencias</span>
  <p style="font-size:14px;color:#6b7280;margin-top:16px">Todas las $totalUbic ubicaciones contadas el dia $fechaCorta cuadraron correctamente.</p>
  <p style="font-size:13px;color:#1e8449;font-weight:600">Exactitud: $pctHit%</p>
</div>
"@
}

$conteos = ($diferencias | Select-Object -ExpandProperty Conteo -Unique) -join ', '
$totalDifs = $diferencias.Count
$subject = "Conteos Ciclicos $fechaCorta - $totalDifs diferencia(s) detectada(s)"
if ($diferencias.Count -eq 0) {
    $subject = "Conteos Ciclicos $fechaCorta - Sin diferencias"
}

try {
    $outlook = New-Object -ComObject Outlook.Application
    $mail = $outlook.CreateItem(0)
    $mail.Subject = $subject
    $mail.HTMLBody = $html
    $mail.Display()
    Write-Host "Borrador creado en Outlook: $subject"
} catch {
    Write-Host "Error al crear borrador: $_"
    $tmpHtml = Join-Path $env:TEMP "conteos_correo_$(Get-Date -Format 'yyyyMMdd_HHmmss').html"
    [System.IO.File]::WriteAllText($tmpHtml, "<html><body>$html</body></html>", [System.Text.Encoding]::UTF8)
    Start-Process $tmpHtml
    Write-Host "Outlook no disponible. Se abrio el HTML en: $tmpHtml"
}
