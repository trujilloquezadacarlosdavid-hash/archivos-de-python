<#
  Mini servidor HTTP en localhost:8787
  Escucha peticiones del dashboard para generar correo de diferencias
  Se lanza desde ACTUALIZAR_CONTEOS.bat en background
#>
$ErrorActionPreference = 'SilentlyContinue'
$DIR = Split-Path -Parent $MyInvocation.MyCommand.Path
$correoScript = Join-Path $DIR 'CORREO_DIFERENCIAS.ps1'
$extractorScript = Join-Path $DIR 'EXTRAER_CONTEOS.ps1'
$port = 8787

try {
    $listener = [System.Net.HttpListener]::new()
    $listener.Prefixes.Add("http://localhost:$port/")
    $listener.Start()
} catch {
    exit 1
}

while ($listener.IsListening) {
    try {
        $context = $listener.GetContext()
        $path = $context.Request.Url.AbsolutePath
        $resp = $context.Response
        $resp.Headers.Add('Access-Control-Allow-Origin', '*')
        $resp.Headers.Add('Access-Control-Allow-Methods', 'GET, OPTIONS')
        $resp.ContentType = 'application/json'

        if ($context.Request.HttpMethod -eq 'OPTIONS') {
            $resp.StatusCode = 204
            $resp.OutputStream.Close()
            continue
        }

        if ($path -eq '/correo') {
            try {
                & $correoScript 2>&1 | Out-Null
                $body = '{"ok":true}'
                $resp.StatusCode = 200
            } catch {
                $body = '{"ok":false,"error":"' + $_.Exception.Message + '"}'
                $resp.StatusCode = 500
            }
        } elseif ($path -eq '/actualizar') {
            try {
                & $extractorScript 2>&1 | Out-Null
                $body = '{"ok":true}'
                $resp.StatusCode = 200
            } catch {
                $body = '{"ok":false,"error":"' + $_.Exception.Message + '"}'
                $resp.StatusCode = 500
            }
        } else {
            $body = '{"ok":true}'
            $resp.StatusCode = 200
        }

        $buf = [System.Text.Encoding]::UTF8.GetBytes($body)
        $resp.ContentLength64 = $buf.Length
        $resp.OutputStream.Write($buf, 0, $buf.Length)
        $resp.OutputStream.Close()
    } catch {
        Start-Sleep -Milliseconds 500
    }
}
