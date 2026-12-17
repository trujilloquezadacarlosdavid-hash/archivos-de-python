@echo off
rem Crea tarea programada para mantener vivo el servidor HTTP 8787
rem de Conteos Ciclicos Korber (cada 5 min, lun-sab 3AM-1PM)

set "VBS=C:\Users\trujillo.c\OneDrive - Me Llega, S.A\Escritorio\ARCHIVOS DE PHYTON\CONTEOS CICLICOS KORBER\VIGILANTE_SERVIDOR.vbs"

echo.
echo === Instalando: Vigilante Servidor Conteos Korber ===
schtasks /Create /TN "Vigilante Servidor Conteos Korber" /TR "wscript.exe \"%VBS%\"" /SC MINUTE /MO 5 /ST 03:00 /ED 31/12/2027 /F

echo.
echo === Verificando ===
schtasks /Query /TN "Vigilante Servidor Conteos Korber" /FO LIST | findstr /C:"Nombre de tarea" /C:"Siguiente" /C:"Estado"

echo.
echo Listo. El servidor se levantara solo cada 5 min si esta caido.
pause
