Attribute VB_Name = "PNC_e_Agg_formule"
Public myDescrizione_Terza_Riga As String
Public myData_Terza_Riga As Date
Public myIncasso_Terza_Riga
Public myZonadaCopiare
Public myNomeFoglioPnc As String
Public myerror

Sub Copia_da_PNC()

    Dim myArea As Range
    Dim myZonadaCopiare As Range
    
    myData_Terza_Riga = Range("A3")
    myDescrizione_Terza_Riga = Range("B3")
    myIncasso_Terza_Riga = Range("F3")
    
    Range("A1").Select
    Set myArea = Selection.CurrentRegion
    Set myZonadaCopiare = myArea.Offset(2, 0).Resize(, 10)
    myZonadaCopiare.Copy

End Sub

Sub Attiva_PNC_T()
Attribute Attiva_PNC_T.VB_Description = "Macro registrata il 25/11/2006 da Paolo"
Attribute Attiva_PNC_T.VB_ProcData.VB_Invoke_Func = " \n14"

    Dim myNomeFoglioPncT As String
    myNomeFoglioPnc = Application.ActiveWorkbook.Name
    myNomeFoglioPncT = Application.WorksheetFunction.Replace(myNomeFoglioPnc, 8, 1, "T.")
    Windows(myNomeFoglioPncT).Activate
End Sub

Sub Trova_dove_Incollare()

Application.Range("A1").Select
On Error Resume Next
Cells.Find(What:=myData_Terza_Riga, After:=ActiveCell, LookIn:=xlFormulas, _
        LookAt:=xlPart, SearchOrder:=xlByColumns, SearchDirection:=xlNext, _
        MatchCase:=False).Activate
If Err.Number <> 0 Then
   MsgBox "Data non trovata"
   Exit Sub
End If
   
If ActiveCell.Range("B1").Value <> myDescrizione_Terza_Riga Then
    MsgBox ("corrispondenza NON trovata")
    myerrore = "vero"
    Exit Sub
    Else
    If ActiveCell.Range("F1").Value <> myIncasso_Terza_Riga Then
        MsgBox ("corrispondenza NON trovata")
        myerrore = "vero"
        Exit Sub
    End If
    ActiveCell.PasteSpecial
    Application.CutCopyMode = False
    MsgBox ("OK")
End If
End Sub

Sub Aggiungi_le_Formule()
Selection.Columns(Selection.Columns.Count).Offset(, 1).Select

Selection.FormulaR1C1 = _
        "=IF(Data<>"""",Incassi__incluso_POS-Pos-Versamenti1-Versamenti2+Incassi_già_scontr._o_fatt.*(Flag_Fatt<>""B"")-Varie-Incassi_ricevuti_a_Bo+R[-1]C,"""")"
    
End Sub

Sub Chiudi_PNC_Iniziale()
Windows(myNomeFoglioPnc).Close SaveChanges:=False
End Sub

Sub Appende_PNC_a_PNCT()
Attribute Appende_PNC_a_PNCT.VB_ProcData.VB_Invoke_Func = "X\n14"
Copia_da_PNC
Attiva_PNC_T
Trova_dove_Incollare
If myerrore = "vero" Then
    Exit Sub
End If
Aggiungi_le_Formule
'Chiudi_PNC_Iniziale
End Sub
