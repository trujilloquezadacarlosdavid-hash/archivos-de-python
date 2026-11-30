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

$totalUbic = $hoy.Count
$totalHits = ($hoy | Where-Object { $_.Hit_Miss -eq 'Hit' }).Count
$totalMisses = ($hoy | Where-Object { $_.Hit_Miss -eq 'Miss' }).Count
$pctHit = if ($totalUbic -gt 0) { [math]::Round(($totalHits / $totalUbic) * 100, 1) } else { 0 }

$diferencias = @()
foreach ($r in $hoy) {
    $key = "$($r.Conteo)|$($r.Location_id)|$($r.ItemCode)"
    $c = $cruceMap[$key]
    $difOrig = [int]$r.Diferencia
    $invActual = if ($c) { [long]$c.Inv_Actual } else { $null }
    $picking = if ($c) { [long]$c.Picking_Proceso } else { 0 }
    $difReal = if ($c) { [long]$c.Dif_Real } else { $difOrig }

    if ($difOrig -ne 0 -or $difReal -ne 0) {
        $veredicto = 'Diferencia'
        if ($difOrig -eq 0 -and $difReal -eq 0) { $veredicto = 'OK' }
        elseif ($difOrig -ne 0 -and $difReal -eq 0) { $veredicto = 'Resuelto' }
        elseif ($difReal -ne 0 -and $picking -gt 0) { $veredicto = 'Picking?' }

        $diferencias += [PSCustomObject]@{
            Conteo      = $r.Conteo
            Pasillo     = $r.Pasillo
            Ubicacion   = $r.Location_id
            Articulo    = $r.ItemCode
            Descripcion = $r.ItemName
            Casa        = $r.Casa
            Usuario     = $r.Usuario
            SistConteo  = [long]$r.Cant_Sistema
            ConteoA     = [long]$r.Conteo_A
            InvActual   = $invActual
            Picking     = $picking
            DifOriginal = $difOrig
            DifReal     = $difReal
            Veredicto   = $veredicto
        }
    }
}

$missesReales = ($diferencias | Where-Object { $_.DifReal -ne 0 }).Count
$resueltos = ($diferencias | Where-Object { $_.DifReal -eq 0 }).Count
$fechaCorta = (Get-Date).ToString('dd/MM/yyyy')

function FmtNum($n) { if ($null -eq $n) { return '-' }; return '{0:N0}' -f [double]$n }

$filas = ''
foreach ($d in $diferencias) {
    $colorDifOrig = if ($d.DifOriginal -ne 0) { 'color:#d64541;font-weight:600' } else { 'color:#1e8449' }
    $colorDifReal = if ($d.DifReal -ne 0) { 'color:#d64541;font-weight:700' } else { 'color:#1e8449;font-weight:600' }
    $bgVeredicto = switch ($d.Veredicto) {
        'Diferencia' { 'background:#fdecea;color:#d64541' }
        'Picking?'   { 'background:#fff3e0;color:#e67e22' }
        'Resuelto'   { 'background:#e8f5e9;color:#1e8449' }
        default      { '' }
    }

    $filas += @"
<tr>
  <td style="padding:8px 10px;border:1px solid #d1d5db;text-align:center">$($d.Conteo)</td>
  <td style="padding:8px 10px;border:1px solid #d1d5db">$($d.Pasillo)</td>
  <td style="padding:8px 10px;border:1px solid #d1d5db">$($d.Ubicacion)</td>
  <td style="padding:8px 10px;border:1px solid #d1d5db;font-size:12px">$($d.Articulo)</td>
  <td style="padding:8px 10px;border:1px solid #d1d5db;font-size:12px">$($d.Descripcion)</td>
  <td style="padding:8px 10px;border:1px solid #d1d5db">$($d.Casa)</td>
  <td style="padding:8px 10px;border:1px solid #d1d5db">$($d.Usuario)</td>
  <td style="padding:8px 10px;border:1px solid #d1d5db;text-align:right">$(FmtNum $d.SistConteo)</td>
  <td style="padding:8px 10px;border:1px solid #d1d5db;text-align:right">$(FmtNum $d.ConteoA)</td>
  <td style="padding:8px 10px;border:1px solid #d1d5db;text-align:right;font-weight:600">$(FmtNum $d.InvActual)</td>
  <td style="padding:8px 10px;border:1px solid #d1d5db;text-align:right;color:#e67e22">$(if($d.Picking){FmtNum $d.Picking}else{'-'})</td>
  <td style="padding:8px 10px;border:1px solid #d1d5db;text-align:right;$colorDifOrig">$(FmtNum $d.DifOriginal)</td>
  <td style="padding:8px 10px;border:1px solid #d1d5db;text-align:right;$colorDifReal">$(FmtNum $d.DifReal)</td>
  <td style="padding:8px 10px;border:1px solid #d1d5db;text-align:center"><span style="padding:3px 10px;border-radius:12px;font-size:12px;font-weight:600;$bgVeredicto">$($d.Veredicto)</span></td>
</tr>
"@
}

$html = @"
<div style="font-family:Calibri,Arial,sans-serif;max-width:1100px;margin:0 auto">
  <table style="width:100%;border:none;margin-bottom:20px">
    <tr>
      <td style="border:none;padding:0">
        <div style="display:inline-block;width:6px;height:32px;background:#f5b400;border-radius:3px;vertical-align:middle;margin-right:10px"></div>
        <span style="font-size:20px;font-weight:700;color:#0d2a6b;vertical-align:middle">Conteos Ciclicos — Diferencias Detectadas</span>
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
        <div style="font-size:22px;font-weight:700">$missesReales</div>
        <div style="font-size:11px;text-transform:uppercase;letter-spacing:1px;opacity:0.85">Diferencias Reales</div>
      </td>
      <td style="border:none;width:8px"></td>
      <td style="border:none;padding:8px 16px;background:#1e8449;color:white;border-radius:6px;text-align:center;width:25%">
        <div style="font-size:22px;font-weight:700">$resueltos</div>
        <div style="font-size:11px;text-transform:uppercase;letter-spacing:1px;opacity:0.85">Resueltos</div>
      </td>
    </tr>
  </table>

  <table style="width:100%;border-collapse:collapse;font-size:13px;border:1px solid #d1d5db">
    <thead>
      <tr style="background:#0d2a6b;color:white">
        <th style="padding:10px;border:1px solid #0d2a6b;text-align:center;font-size:11px;text-transform:uppercase;letter-spacing:0.5px">Conteo</th>
        <th style="padding:10px;border:1px solid #0d2a6b;text-align:left;font-size:11px;text-transform:uppercase;letter-spacing:0.5px">Pasillo</th>
        <th style="padding:10px;border:1px solid #0d2a6b;text-align:left;font-size:11px;text-transform:uppercase;letter-spacing:0.5px">Ubicacion</th>
        <th style="padding:10px;border:1px solid #0d2a6b;text-align:left;font-size:11px;text-transform:uppercase;letter-spacing:0.5px">Articulo</th>
        <th style="padding:10px;border:1px solid #0d2a6b;text-align:left;font-size:11px;text-transform:uppercase;letter-spacing:0.5px">Descripcion</th>
        <th style="padding:10px;border:1px solid #0d2a6b;text-align:left;font-size:11px;text-transform:uppercase;letter-spacing:0.5px">Casa</th>
        <th style="padding:10px;border:1px solid #0d2a6b;text-align:left;font-size:11px;text-transform:uppercase;letter-spacing:0.5px">Usuario</th>
        <th style="padding:10px;border:1px solid #0d2a6b;text-align:right;font-size:11px;text-transform:uppercase;letter-spacing:0.5px">Sist.</th>
        <th style="padding:10px;border:1px solid #0d2a6b;text-align:right;font-size:11px;text-transform:uppercase;letter-spacing:0.5px">Conteo</th>
        <th style="padding:10px;border:1px solid #0d2a6b;text-align:right;font-size:11px;text-transform:uppercase;letter-spacing:0.5px">Inv. Actual</th>
        <th style="padding:10px;border:1px solid #0d2a6b;text-align:right;font-size:11px;text-transform:uppercase;letter-spacing:0.5px">Picking</th>
        <th style="padding:10px;border:1px solid #0d2a6b;text-align:right;font-size:11px;text-transform:uppercase;letter-spacing:0.5px">Dif Orig</th>
        <th style="padding:10px;border:1px solid #0d2a6b;text-align:right;font-size:11px;text-transform:uppercase;letter-spacing:0.5px">Dif Real</th>
        <th style="padding:10px;border:1px solid #0d2a6b;text-align:center;font-size:11px;text-transform:uppercase;letter-spacing:0.5px">Veredicto</th>
      </tr>
    </thead>
    <tbody>
$filas
    </tbody>
  </table>

  <p style="font-size:11px;color:#9ca3af;margin-top:16px;text-align:center">
    Generado automaticamente desde Conteos Ciclicos Korber &bull; $fechaCorta
  </p>
</div>
"@

if ($diferencias.Count -eq 0) {
    $html = @"
<div style="font-family:Calibri,Arial,sans-serif;max-width:800px;margin:0 auto;text-align:center;padding:40px">
  <div style="display:inline-block;width:6px;height:32px;background:#f5b400;border-radius:3px;vertical-align:middle;margin-right:10px"></div>
  <span style="font-size:20px;font-weight:700;color:#0d2a6b;vertical-align:middle">Conteos Ciclicos — Sin Diferencias</span>
  <p style="font-size:14px;color:#6b7280;margin-top:16px">Todas las $totalUbic ubicaciones contadas el dia $fechaCorta cuadraron correctamente.</p>
  <p style="font-size:13px;color:#1e8449;font-weight:600">Exactitud: $pctHit%</p>
</div>
"@
}

$conteos = ($diferencias | Select-Object -ExpandProperty Conteo -Unique) -join ', '
$subject = "Conteos Ciclicos $fechaCorta - $missesReales diferencia(s) detectada(s)"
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
