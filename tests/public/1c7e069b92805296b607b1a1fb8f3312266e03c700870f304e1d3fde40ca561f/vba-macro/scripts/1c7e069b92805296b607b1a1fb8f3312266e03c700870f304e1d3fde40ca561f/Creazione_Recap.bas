Attribute VB_Name = "Creazione_Recap"
Sub Crea_Recap_e_Vai_al_Gdrive_Girard()
    Dim Url As String
    Copia_Valori_nel_Template_Recap
    Url = Range("Url_Recap_Girard")
    ApriBrowserENaviga (Url)
End Sub
Sub Crea_Recap_e_Vai_al_Gdrive_Nageire()
    Dim Url As String
    Copia_Valori_nel_Template_Recap
    Url = Range("Url_Recap_Nageire")
    ApriBrowserENaviga (Url)
End Sub
Sub Copia_Valori_nel_Template_Recap()
    Selection.Copy
    Workbooks.Add Template:="Recap"
    Range("A2").Select
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Application.CutCopyMode = False
    Selection.Copy
End Sub
Sub ApriBrowserENaviga(ByRef Link_da_Raggiungere As String)
    ' a questa sub bisogna passare il link da raggiungere
    
    ' Apri il browser di default e naviga al link
    On Error Resume Next
    Shell "explorer.exe """ & Link_da_Raggiungere & """", vbNormalFocus
    
    ' Gestisci eventuali errori
    If Err.Number <> 0 Then
        MsgBox "Si è verificato un errore durante l'apertura del browser. Assicurati che Internet Explorer sia installato e riprova.", vbExclamation
    End If
    
    On Error GoTo 0
End Sub

