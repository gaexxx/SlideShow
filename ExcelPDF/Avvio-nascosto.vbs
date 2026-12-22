' Avvia Sorveglia-Excel.ps1 senza far comparire finestre (usato dall'Utilita' di pianificazione)
Set fso = CreateObject("Scripting.FileSystemObject")
cartella = fso.GetParentFolderName(WScript.ScriptFullName)
cmd = "powershell.exe -NoProfile -ExecutionPolicy Bypass -File """ & cartella & "\Sorveglia-Excel.ps1"""
CreateObject("WScript.Shell").Run cmd, 0, True
