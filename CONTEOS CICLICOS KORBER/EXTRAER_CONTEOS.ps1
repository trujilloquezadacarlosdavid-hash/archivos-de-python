<#
  CONTEOS CICLICOS KORBER - Extractor SQL -> conteo_data.js
  Fuente: LOGISTICA.V_KR_CONTEO_CICLOS_INVENTARIO (172.16.5.43/IN_E)
#>
$ErrorActionPreference = 'Stop'
$DIR = Split-Path -Parent $MyInvocation.MyCommand.Path

$connStr = 'Server=172.16.5.43;Database=IN_E;Integrated Security=True;Connection Timeout=15'
$conn = New-Object System.Data.SqlClient.SqlConnection($connStr)
$conn.Open()
Write-Host "SQL conectado"

# --- Resumen por conteo (ultimos 30 dias) ---
$cmd = $conn.CreateCommand()
$cmd.CommandTimeout = 60
$cmd.CommandText = @'
SELECT
  CONVERT(VARCHAR(10), Fecha, 120) as Fecha,
  Conteo,
  Bodega,
  COUNT(DISTINCT Pasillo) as Pasillos,
  COUNT(*) as Ubicaciones,
  Usuario,
  SUM(CASE WHEN Hit_Miss='Hit' THEN 1 ELSE 0 END) as Hits,
  SUM(CASE WHEN Hit_Miss='Miss' THEN 1 ELSE 0 END) as Misses,
  CAST(ROUND(100.0 * SUM(CASE WHEN Hit_Miss='Hit' THEN 1 ELSE 0 END) / NULLIF(COUNT(*),0), 1) AS DECIMAL(5,1)) as PctHit,
  CAST(SUM(ISNULL(Diferencia,0)) AS BIGINT) as Dif_Total,
  MIN(Hora) as Hora_Ini,
  MAX(Hora) as Hora_Fin
FROM LOGISTICA.V_KR_CONTEO_CICLOS_INVENTARIO
WHERE Fecha >= DATEADD(DAY, -30, GETDATE())
GROUP BY CONVERT(VARCHAR(10), Fecha, 120), Conteo, Bodega, Usuario
ORDER BY Fecha DESC, Conteo DESC
'@
$da = New-Object System.Data.SqlClient.SqlDataAdapter($cmd)
$dtResumen = New-Object System.Data.DataTable
[void]$da.Fill($dtResumen)
Write-Host "  Resumen: $($dtResumen.Rows.Count) filas"

# --- Detalle de Misses (ultimos 30 dias) ---
$cmd2 = $conn.CreateCommand()
$cmd2.CommandTimeout = 60
$cmd2.CommandText = @'
SELECT
  CONVERT(VARCHAR(10), Fecha, 120) as Fecha,
  Conteo, Bodega, Pasillo, Location_id,
  ItemCode, ItemName, Casa, Usuario,
  CAST(Cant_Sistema AS BIGINT) as Cant_Sistema,
  CAST(Conteo_A AS BIGINT) as Conteo_A,
  CAST(ISNULL(Conteo_B,0) AS BIGINT) as Conteo_B,
  CAST(CASE WHEN ISNULL(Conteo_B,0) <> 0 THEN Conteo_B ELSE Conteo_A END AS BIGINT) as Conteo_Final,
  CAST(Diferencia AS BIGINT) as Diferencia,
  CAST(CASE WHEN ISNULL(Conteo_B,0) <> 0 THEN Conteo_B ELSE Conteo_A END - Cant_Sistema AS BIGINT) as Dif_Final,
  Hora, Hit_Miss
FROM LOGISTICA.V_KR_CONTEO_CICLOS_INVENTARIO
WHERE Fecha >= DATEADD(DAY, -30, GETDATE()) AND Hit_Miss = 'Miss'
ORDER BY Fecha DESC, Conteo DESC, ABS(CASE WHEN ISNULL(Conteo_B,0) <> 0 THEN Conteo_B ELSE Conteo_A END - Cant_Sistema) DESC
'@
$da2 = New-Object System.Data.SqlClient.SqlDataAdapter($cmd2)
$dtMisses = New-Object System.Data.DataTable
[void]$da2.Fill($dtMisses)
Write-Host "  Misses: $($dtMisses.Rows.Count) filas"

# --- Detalle completo de HOY ---
$cmd3 = $conn.CreateCommand()
$cmd3.CommandTimeout = 60
$cmd3.CommandText = @'
SELECT
  CONVERT(VARCHAR(10), Fecha, 120) as Fecha,
  Conteo, Bodega, Pasillo, Location_id,
  ItemCode, ItemName, Casa, Usuario,
  CAST(Cant_Sistema AS BIGINT) as Cant_Sistema,
  CAST(Conteo_A AS BIGINT) as Conteo_A,
  CAST(ISNULL(Conteo_B,0) AS BIGINT) as Conteo_B,
  CAST(CASE WHEN ISNULL(Conteo_B,0) <> 0 THEN Conteo_B ELSE Conteo_A END AS BIGINT) as Conteo_Final,
  CAST(Diferencia AS BIGINT) as Diferencia,
  CAST(CASE WHEN ISNULL(Conteo_B,0) <> 0 THEN Conteo_B ELSE Conteo_A END - Cant_Sistema AS BIGINT) as Dif_Final,
  Hora, Hit_Miss
FROM LOGISTICA.V_KR_CONTEO_CICLOS_INVENTARIO
WHERE Fecha = CAST(GETDATE() AS DATE)
ORDER BY Conteo, Pasillo, Location_id
'@
$da3 = New-Object System.Data.SqlClient.SqlDataAdapter($cmd3)
$dtHoy = New-Object System.Data.DataTable
[void]$da3.Fill($dtHoy)
Write-Host "  Hoy: $($dtHoy.Rows.Count) filas"

# --- Inventario ACTUAL para cruzar con conteos de hoy ---
$cmd4 = $conn.CreateCommand()
$cmd4.CommandTimeout = 60
$cmd4.CommandText = @'
SELECT
  c.Conteo, c.Location_id, c.ItemCode,
  CAST(c.Cant_Sistema AS BIGINT) as Cant_Sistema,
  CAST(c.Conteo_A AS BIGINT) as Conteo_A,
  CAST(ISNULL(c.Conteo_B,0) AS BIGINT) as Conteo_B,
  CAST(CASE WHEN ISNULL(c.Conteo_B,0) <> 0 THEN c.Conteo_B ELSE c.Conteo_A END AS BIGINT) as Conteo_Final,
  CAST(c.Diferencia AS BIGINT) as Dif_Original,
  CAST(CASE WHEN ISNULL(c.Conteo_B,0) <> 0 THEN c.Conteo_B ELSE c.Conteo_A END - c.Cant_Sistema AS BIGINT) as Dif_Final,
  CAST(ISNULL(inv.Qty_Actual, 0) AS BIGINT) as Inv_Actual,
  CAST(ISNULL(inv.Asignado, 0) AS BIGINT) as Picking_Proceso,
  CAST(CASE WHEN ISNULL(c.Conteo_B,0) <> 0 THEN c.Conteo_B ELSE c.Conteo_A END - ISNULL(inv.Qty_Actual, 0) AS BIGINT) as Dif_Real
FROM LOGISTICA.V_KR_CONTEO_CICLOS_INVENTARIO c
LEFT JOIN (
  SELECT Warehouse, Location, ItemCode,
    SUM(Qty) as Qty_Actual,
    SUM(AssignedQty) + SUM(PickedQty) as Asignado
  FROM LOGISTICA.HJ_Inventory
  GROUP BY Warehouse, Location, ItemCode
) inv ON c.Location_id = inv.Location AND c.ItemCode = inv.ItemCode
  AND c.Bodega = inv.Warehouse
WHERE c.Fecha = CAST(GETDATE() AS DATE)
ORDER BY c.Conteo, c.Location_id
'@
$da4 = New-Object System.Data.SqlClient.SqlDataAdapter($cmd4)
$dtCruce = New-Object System.Data.DataTable
[void]$da4.Fill($dtCruce)
Write-Host "  Cruce inv actual: $($dtCruce.Rows.Count) filas"

# --- Seguimiento: Misses 30d vs inventario actual (resuelto/abierta + dias) ---
$cmd5 = $conn.CreateCommand()
$cmd5.CommandTimeout = 60
$cmd5.CommandText = @'
SELECT
  CONVERT(VARCHAR(10), c.Fecha, 120) as Fecha,
  c.Conteo, c.Bodega, c.Pasillo, c.Location_id,
  c.ItemCode, c.ItemName, c.Casa, c.Usuario,
  CAST(c.Cant_Sistema AS BIGINT) as Cant_Sistema,
  CAST(c.Conteo_A AS BIGINT) as Conteo_A,
  CAST(ISNULL(c.Conteo_B,0) AS BIGINT) as Conteo_B,
  CAST(CASE WHEN ISNULL(c.Conteo_B,0) <> 0 THEN c.Conteo_B ELSE c.Conteo_A END AS BIGINT) as Conteo_Final,
  CAST(c.Diferencia AS BIGINT) as Dif_Original,
  CAST(CASE WHEN ISNULL(c.Conteo_B,0) <> 0 THEN c.Conteo_B ELSE c.Conteo_A END - c.Cant_Sistema AS BIGINT) as Dif_Final,
  CAST(ISNULL(inv.Qty_Actual, 0) AS BIGINT) as Inv_Actual,
  CAST(CASE WHEN ISNULL(c.Conteo_B,0) <> 0 THEN c.Conteo_B ELSE c.Conteo_A END - ISNULL(inv.Qty_Actual, 0) AS BIGINT) as Dif_Real,
  DATEDIFF(DAY, c.Fecha, GETDATE()) as Dias,
  CASE
    WHEN CASE WHEN ISNULL(c.Conteo_B,0) <> 0 THEN c.Conteo_B ELSE c.Conteo_A END - ISNULL(inv.Qty_Actual, 0) = 0 THEN 'Resuelto'
    ELSE 'Abierta'
  END as Status
FROM LOGISTICA.V_KR_CONTEO_CICLOS_INVENTARIO c
LEFT JOIN (
  SELECT Warehouse, Location, ItemCode,
    SUM(Qty) as Qty_Actual,
    SUM(AssignedQty) + SUM(PickedQty) as Asignado
  FROM LOGISTICA.HJ_Inventory
  GROUP BY Warehouse, Location, ItemCode
) inv ON c.Location_id = inv.Location AND c.ItemCode = inv.ItemCode
  AND c.Bodega = inv.Warehouse
WHERE c.Fecha >= DATEADD(DAY, -30, GETDATE())
  AND c.Hit_Miss = 'Miss'
  AND c.Bodega LIKE '1110%'
ORDER BY
  CASE WHEN CASE WHEN ISNULL(c.Conteo_B,0) <> 0 THEN c.Conteo_B ELSE c.Conteo_A END - ISNULL(inv.Qty_Actual, 0) = 0 THEN 1 ELSE 0 END,
  DATEDIFF(DAY, c.Fecha, GETDATE()) DESC, c.Conteo, c.Location_id
'@
$da5 = New-Object System.Data.SqlClient.SqlDataAdapter($cmd5)
$dtSeguimiento = New-Object System.Data.DataTable
[void]$da5.Fill($dtSeguimiento)
Write-Host "  Seguimiento: $($dtSeguimiento.Rows.Count) filas"

$conn.Close()

# --- Convertir a JSON ---
function ConvertTable($dt) {
    $rows = @()
    foreach ($r in $dt.Rows) {
        $obj = @{}
        foreach ($c in $dt.Columns) {
            $v = $r[$c.ColumnName]
            if ($v -is [System.DBNull]) { $obj[$c.ColumnName] = $null }
            else { $obj[$c.ColumnName] = $v }
        }
        $rows += $obj
    }
    return $rows
}

$data = [ordered]@{
    generado = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
    resumen  = @(ConvertTable $dtResumen)
    misses   = @(ConvertTable $dtMisses)
    hoy      = @(ConvertTable $dtHoy)
    cruce        = @(ConvertTable $dtCruce)
    seguimiento  = @(ConvertTable $dtSeguimiento)
}

# ConvertTo-Json: collapses single-element and empty arrays to object.
# Force arrays with AsArray=$true via manual JSON build for the problematic fields.
function ToJsonArray($arr) {
    if ($arr.Count -eq 0) { return '[]' }
    $items = foreach ($o in $arr) { ($o | ConvertTo-Json -Depth 5 -Compress) }
    return '[' + ($items -join ',') + ']'
}

$jsonParts = @()
$jsonParts += '"generado":' + ($data.generado | ConvertTo-Json -Compress)
foreach ($k in 'resumen','misses','hoy','cruce','seguimiento') {
    $jsonParts += '"' + $k + '":' + (ToJsonArray $data[$k])
}
$json = '{' + ($jsonParts -join ',') + '}'
$outFile = Join-Path $DIR 'conteo_data.js'
[System.IO.File]::WriteAllText($outFile, "window.CONTEO_DATA = $json;`n", [System.Text.Encoding]::UTF8)

$sizeKB = [math]::Round((Get-Item $outFile).Length / 1024, 1)
Write-Host "OK -> conteo_data.js ($sizeKB KB)"
Write-Host "     Resumen: $($dtResumen.Rows.Count)  Misses: $($dtMisses.Rows.Count)  Hoy: $($dtHoy.Rows.Count)"
