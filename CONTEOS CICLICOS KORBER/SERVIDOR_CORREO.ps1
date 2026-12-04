<#
  Mini servidor HTTP en localhost:8787
  Escucha peticiones del dashboard para generar correo de diferencias
  Se lanza desde ACTUALIZAR_CONTEOS.bat en background
#>
$ErrorActionPreference = 'SilentlyContinue'
$DIR = Split-Path -Parent $MyInvocation.MyCommand.Path
$correoScript = Join-Path $DIR 'CORREO_DIFERENCIAS.ps1'
$extractorScript = Join-Path $DIR 'EXTRAER_CONTEOS.ps1'
$statusScript = Join-Path $DIR 'STATUS_CONTEOS.ps1'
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

        $resp.Headers.Add('Cache-Control', 'no-cache, no-store, must-revalidate')
        $resp.Headers.Add('Pragma', 'no-cache')
        $resp.Headers.Add('Expires', '0')

        $served = $false
        if ($path -eq '/correo') {
            try {
                $global:LASTEXITCODE = 0
                & $correoScript 2>&1 | Out-Null
                $code = $LASTEXITCODE
                if ($code -eq 2) {
                    $body = '{"ok":false,"reason":"no_data","mensaje":"No hay conteos cerrados hoy"}'
                    $resp.StatusCode = 200
                } else {
                    $body = '{"ok":true}'
                    $resp.StatusCode = 200
                }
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
        } elseif ($path -eq '/status') {
            try {
                $global:LASTEXITCODE = 0
                & $statusScript 2>&1 | Out-Null
                $code = $LASTEXITCODE
                if ($code -eq 2) {
                    $body = '{"ok":false,"reason":"no_data","mensaje":"No hay datos de seguimiento"}'
                    $resp.StatusCode = 200
                } else {
                    $body = '{"ok":true}'
                    $resp.StatusCode = 200
                }
            } catch {
                $body = '{"ok":false,"error":"' + $_.Exception.Message + '"}'
                $resp.StatusCode = 500
            }
        } elseif ($path -eq '/' -or $path -eq '/dashboard') {
            $f = Join-Path $DIR 'CONTEOS_CICLICOS.html'
            if (Test-Path $f) {
                $bytes = [System.IO.File]::ReadAllBytes($f)
                $resp.ContentType = 'text/html; charset=utf-8'
                $resp.ContentLength64 = $bytes.Length
                $resp.OutputStream.Write($bytes, 0, $bytes.Length)
                $resp.OutputStream.Close()
                $served = $true
            } else {
                $body = '{"ok":false,"error":"html not found"}'
                $resp.StatusCode = 404
            }
        } elseif ($path -eq '/conteo_data.js') {
            $f = Join-Path $DIR 'conteo_data.js'
            if (Test-Path $f) {
                $bytes = [System.IO.File]::ReadAllBytes($f)
                $resp.ContentType = 'application/javascript; charset=utf-8'
                $resp.ContentLength64 = $bytes.Length
                $resp.OutputStream.Write($bytes, 0, $bytes.Length)
                $resp.OutputStream.Close()
                $served = $true
            } else {
                $body = '{"ok":false,"error":"data not found"}'
                $resp.StatusCode = 404
            }
        } else {
            $body = '{"ok":true}'
            $resp.StatusCode = 200
        }

        if (-not $served) {
            $buf = [System.Text.Encoding]::UTF8.GetBytes($body)
            $resp.ContentLength64 = $buf.Length
            $resp.OutputStream.Write($buf, 0, $buf.Length)
            $resp.OutputStream.Close()
        }
    } catch {
        Start-Sleep -Milliseconds 500
    }
}
