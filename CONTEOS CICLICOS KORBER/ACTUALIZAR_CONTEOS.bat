@echo off
title Conteos Ciclicos Korber - Actualizando
cd /d "%~dp0"
echo.
echo ============================================================
echo   CONTEOS CICLICOS KORBER
echo   Extrayendo desde 172.16.5.43/IN_E ...
echo ============================================================
echo.
powershell -NoProfile -ExecutionPolicy Bypass -File "EXTRAER_CONTEOS.ps1"
if errorlevel 1 (
  echo.
  echo *** ERROR al extraer datos ***
  pause
  exit /b 1
)
echo.
echo Reiniciando servidor HTTP ...
powershell -NoProfile -Command "Get-NetTCPConnection -State Listen -LocalPort 8787 -ErrorAction SilentlyContinue | ForEach-Object { Stop-Process -Id $_.OwningProcess -Force -ErrorAction SilentlyContinue }" >nul 2>&1
timeout /t 1 >nul
echo Iniciando loop de actualizacion cada 5 minutos ...
start /min "" powershell -WindowStyle Hidden -NoProfile -ExecutionPolicy Bypass -File "LOOP_EXTRACTOR.ps1"
echo Iniciando servidor HTTP (dashboard + correo + actualizar) ...
start /min "" powershell -WindowStyle Hidden -NoProfile -ExecutionPolicy Bypass -File "SERVIDOR_CORREO.ps1"
timeout /t 2 >nul
echo Abriendo dashboard via HTTP (sin cache) ...
start "" "http://localhost:8787/"
timeout /t 2 >nul
