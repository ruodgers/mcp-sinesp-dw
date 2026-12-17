Set WshShell = CreateObject("WScript.Shell")
Set FSO = CreateObject("Scripting.FileSystemObject")
strPath = WScript.ScriptFullName
strFolder = FSO.GetParentFolderName(strPath)

' Define o diretorio de trabalho e inicia o painel sem exibir a janela preta do prompt
WshShell.CurrentDirectory = strFolder
WshShell.Run "cmd.exe /c """ & strFolder & "\iniciar_painel.bat""", 0, False
