Set fso = CreateObject("Scripting.FileSystemObject")
Set sh = CreateObject("WScript.Shell")
dir = fso.GetParentFolderName(WScript.ScriptFullName)
sh.CurrentDirectory = dir

venvPyw = dir & "\.venv\Scripts\pythonw.exe"
envPyw = sh.ExpandEnvironmentStrings("%WEBMATH2WORD_PYTHONW%")

If fso.FileExists(venvPyw) Then
    py = """" & venvPyw & """"
ElseIf envPyw <> "%WEBMATH2WORD_PYTHONW%" And fso.FileExists(envPyw) Then
    py = """" & envPyw & """"
Else
    py = "pythonw.exe"
End If

sh.Run py & " """ & dir & "\app.py""", 0, False
