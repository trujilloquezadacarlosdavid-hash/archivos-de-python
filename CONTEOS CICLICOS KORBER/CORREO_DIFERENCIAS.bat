@echo off
cd /d "%~dp0"
powershell -WindowStyle Hidden -NoProfile -ExecutionPolicy Bypass -File "CORREO_DIFERENCIAS.ps1"
