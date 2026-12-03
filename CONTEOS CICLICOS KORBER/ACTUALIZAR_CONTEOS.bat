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
echo Abriendo dashboard ...
start "" "CONTEOS_CICLICOS.html"
echo Iniciando loop de actualizacion cada 5 minutos ...
start /min "" powershell -WindowStyle Hidden -NoProfile -ExecutionPolicy Bypass -File "LOOP_EXTRACTOR.ps1"
echo Iniciando servidor para boton de correo ...
start /min "" powershell -WindowStyle Hidden -NoProfile -ExecutionPolicy Bypass -File "SERVIDOR_CORREO.ps1"
timeout /t 2 >nul
