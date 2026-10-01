Attribute VB_Name = "Macro_su_CC_compilaz_ord"
Sub Attiva_form_Compilazione_ordine_Pareti()

Dim Lettera_Col_Descrizione As String
'prima di attivare il forme verifico che sono nell'area giusta e c'è abbastanza spazio
Lettera_Col_Descrizione = Range("[Macro.xls]Macro1!Col_M_Conf_T")

If Intersect(Range(LetteraColonna(Range("Area_Codici").Column) & Selection.Row), Range("Area_Codici")) Is Nothing Then
    MsgBox ("Non si può scrivere in questa riga")
    Exit Sub
Else
    ' Controlla se la nona riga sotto la cella selezionata è all'interno di Area_Codici e se sono tutte vuote
    If Intersect(Range(LetteraColonna(Range("Area_Codici").Column) & (Selection.Row + 8)), Range("Area_Codici")) Is Nothing Then
        MsgBox ("Per inserire questa dicitura sono necessarie 9 righe consecutive vuote")
        Exit Sub
    ElseIf (Range(Lettera_Col_Descrizione & Selection.Row) <> "" Or Range(Lettera_Col_Descrizione & Selection.Row + 1) <> "" Or Range(Lettera_Col_Descrizione & Selection.Row + 2) <> "" _
        Or Range(Lettera_Col_Descrizione & Selection.Row + 3) <> "" Or Range(Lettera_Col_Descrizione & Selection.Row + 4) <> "" Or Range(Lettera_Col_Descrizione & Selection.Row + 5) <> "" _
        Or Range(Lettera_Col_Descrizione & Selection.Row + 6) <> "" Or Range(Lettera_Col_Descrizione & Selection.Row + 7) <> "" Or Range(Lettera_Col_Descrizione & Selection.Row + 8) <> "") Then
        MsgBox ("Per inserire questa dicitura sono necessarie 9 righe consecutive vuote")
        Exit Sub
    End If
End If
    Form_Pareti_Scorrevoli.Show

End Sub

Sub Attiva_form_Compilazione_Letti_Soppalco()

Dim Lettera_Col_Descrizione As String
'prima di attivare il forme verifico che sono nell'area giusta e c'è abbastanza spazio
Lettera_Col_Descrizione = Range("[Macro.xls]Macro1!Col_M_Conf_T")

If Intersect(Range(LetteraColonna(Range("Area_Codici").Column) & Selection.Row), Range("Area_Codici")) Is Nothing Then
    MsgBox ("Non si può scrivere in questa riga")
    Exit Sub
Else
    ' Controlla se la quinta riga sotto la cella selezionata è all'interno di Area_Codici e se sono tutte vuote
    If Intersect(Range(LetteraColonna(Range("Area_Codici").Column) & (Selection.Row + 4)), Range("Area_Codici")) Is Nothing Then
        MsgBox ("Per inserire questa dicitura sono necessarie 5 righe consecutive vuote")
        Exit Sub
    ElseIf (Range(Lettera_Col_Descrizione & Selection.Row) <> "" Or Range(Lettera_Col_Descrizione & Selection.Row + 1) <> "" Or Range(Lettera_Col_Descrizione & Selection.Row + 2) <> "" _
        Or Range(Lettera_Col_Descrizione & Selection.Row + 3) <> "" Or Range(Lettera_Col_Descrizione & Selection.Row + 4) <> "") Then
        MsgBox ("Per inserire questa dicitura sono necessarie 5 righe consecutive vuote")
        Exit Sub
    End If
End If
    Form_Rising_Yen_CSA.Show

End Sub
