Attribute VB_Name = "AutoOpen"
Sub AutoOpen()
    LPPrintDoc
    If (Application.Documents.Count > 1) Then
        ThisDocument.ActiveWindow.Close SaveChanges:=wdDoNotSaveChanges
    Else
        Application.Quit SaveChanges:=wdDoNotSaveChanges
    End If
End Sub

Sub AutoClose()
    ActiveDocument.Saved = True
End Sub

