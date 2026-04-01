Set objShell = CreateObject("WScript.Shell")
ScriptDir = Left(WScript.ScriptFullName, InStrRev(WScript.ScriptFullName, "\"))
objShell.Run """C:\Users\panka\AppData\Local\Programs\Python\Python313\pythonw.exe"" """ & ScriptDir & "python\gui_report_card.py""", 0, False
