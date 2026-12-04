' Envoltorio silencioso para el vigilante del servidor HTTP de Conteos Ciclicos
Set WshShell = CreateObject("WScript.Shell")
Set Fso = CreateObject("Scripting.FileSystemObject")
dir = Fso.GetParentFolderName(WScript.ScriptFullName)
ps1 = dir & "\VIGILANTE_SERVIDOR.ps1"
WshShell.Run "powershell.exe -WindowStyle Hidden -NoProfile -ExecutionPolicy Bypass -File """ & ps1 & """", 0, False
