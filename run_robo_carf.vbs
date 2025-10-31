Option Explicit

' Configurações
Const PYTHON_PATH = "python" ' Use o caminho completo se necessário, ex: "C:\Python39\python.exe"
Const SCRIPT_PATH = "robo_carf.py"

' Função para executar o script Python
Sub RunPythonScript()
    Dim shell, fso, currentDir
    
    ' Cria objetos necessários
    Set shell = CreateObject("WScript.Shell")
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    ' Obtém o diretório atual do script VBS
    currentDir = fso.GetParentFolderName(WScript.ScriptFullName)
    
    ' Muda para o diretório do script
    shell.CurrentDirectory = currentDir
    
    ' Executa o script Python em modo silencioso
    shell.Run PYTHON_PATH & " " & SCRIPT_PATH, 0, False
End Sub

' Executa o script uma única vez
RunPythonScript 