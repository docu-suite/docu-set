Attribute VB_Name = "Form_Rising_Yen_CSA"
Attribute VB_Base = "0{86A137CB-68D9-4673-9432-D5A7D9530B92}{9603901D-A6E7-4F87-98ED-86F0D37656D5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub Box_Larghezza_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsNumeric(Box_Larghezza) = False And Box_Larghezza <> "" Then
    MsgBox ("Larghezza: Immettere solo valori numerici senza spazi, virgole o altri caratteri")
    Box_Larghezza = ""
    Box_Larghezza.SetFocus
End If
End Sub
Private Sub Box_Lunghezza_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsNumeric(Box_Lunghezza) = False And Box_Lunghezza <> "" Then
    MsgBox ("Lunghezza: Immettere solo valori numerici senza spazi, virgole o altri caratteri")
    Box_Lunghezza = ""
    Box_Lunghezza.SetFocus
End If
End Sub
Private Sub Box_H_Abbassato_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsNumeric(Box_H_Abbassato) = False And Box_H_Abbassato <> "" Then
    MsgBox ("H Abbassato: Immettere solo valori numerici senza spazi, virgole o altri caratteri")
    Box_H_Abbassato = ""
    Box_H_Abbassato.SetFocus
End If
End Sub
Private Sub Box_H_Alzato_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsNumeric(Box_H_Alzato) = False And Box_H_Alzato <> "" Then
    MsgBox ("H Alzato: Immettere solo valori numerici senza spazi, virgole o altri caratteri")
    Box_H_Alzato = ""
    Box_H_Alzato.SetFocus
End If
End Sub
Private Sub Box_H_Sotto_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsNumeric(Box_H_Sotto) = False And Box_H_Sotto <> "" Then
    MsgBox ("H Sotto: Immettere solo valori numerici senza spazi, virgole o altri caratteri")
    Box_H_Sotto = ""
    Box_H_Sotto.SetFocus
End If
End Sub
Private Sub Box_H_Piano_Tatami_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsNumeric(Box_H_Piano_Tatami) = False And Box_H_Piano_Tatami <> "" Then
    MsgBox ("H Piano Tatami: Immettere solo valori numerici senza spazi, virgole o altri caratteri")
    Box_H_Piano_Tatami = ""
    Box_H_Piano_Tatami.SetFocus
End If
End Sub
Private Sub Box_H_Soffitto_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsNumeric(Box_H_Soffitto) = False And Box_H_Soffitto <> "" Then
    MsgBox ("H Soffitto: Immettere solo valori numerici senza spazi, virgole o altri caratteri")
    Box_H_Soffitto = ""
    Box_H_Soffitto.SetFocus
End If
End Sub
Private Sub Box_n_Muri_Appoggio_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsNumeric(Box_n_Muri_Appoggio) = False And Box_n_Muri_Appoggio <> "" Then
    MsgBox ("n° muri Appoggio: Immettere solo valori numerici senza spazi, virgole o altri caratteri")
    Box_n_Muri_Appoggio = ""
    Box_n_Muri_Appoggio.SetFocus
End If
End Sub
Private Sub Box_n_Lati_Parapetto_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsNumeric(Box_n_Lati_Parapetto) = False And Box_n_Lati_Parapetto <> "" Then
    MsgBox ("n° Lati con Parapetto: Immettere solo valori numerici senza spazi, virgole o altri caratteri")
    Box_n_Lati_Parapetto = ""
    Box_n_Lati_Parapetto.SetFocus
End If
End Sub
Private Sub Box_Altezza_Parapetto_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsNumeric(Box_Altezza_Parapetto) = False And Box_Altezza_Parapetto <> "" Then
    MsgBox ("Altezza Parapetto: Immettere solo valori numerici senza spazi, virgole o altri caratteri")
    Box_Altezza_Parapetto = ""
    Box_Altezza_Parapetto.SetFocus
End If
End Sub
Private Sub Box_n_Orizzontali_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsNumeric(Box_n_Orizzontali) = False And Box_n_Orizzontali <> "" Then
    MsgBox ("N° Elementi orizzontali: Immettere solo valori numerici senza spazi, virgole o altri caratteri")
    Box_n_Orizzontali = ""
    Box_n_Orizzontali.SetFocus
End If
End Sub
Private Sub Option_Rising_Click()
' se viene cliccato il letto Rising

Box_H_Abbassato.Enabled = True
Box_H_Abbassato.BackStyle = fmBackStyleOpaque
Box_H_Alzato.Enabled = True
Box_H_Alzato.BackStyle = fmBackStyleOpaque

Box_H_Sotto.Enabled = False
Box_H_Sotto = ""
Box_H_Sotto.BackStyle = fmBackStyleTransparent

Box_H_Piano_Tatami.Enabled = False
Box_H_Piano_Tatami = ""
Box_H_Piano_Tatami.BackStyle = fmBackStyleTransparent

End Sub
Private Sub Option_Yen_Click()
' se viene cliccato il letto Yen

Box_H_Sotto.Enabled = True
Box_H_Sotto.BackStyle = fmBackStyleOpaque
Box_H_Piano_Tatami.Enabled = True
Box_H_Piano_Tatami.BackStyle = fmBackStyleOpaque

Box_H_Abbassato.Enabled = False
Box_H_Abbassato = ""
Box_H_Abbassato.BackStyle = fmBackStyleTransparent

Box_H_Alzato.Enabled = False
Box_H_Alzato = ""
Box_H_Alzato.BackStyle = fmBackStyleTransparent

End Sub
Private Sub Option_Yen_E_Click()
' se viene cliccato il letto Yen_E

Box_H_Sotto.Enabled = True
Box_H_Sotto.BackStyle = fmBackStyleOpaque
Box_H_Piano_Tatami.Enabled = True
Box_H_Piano_Tatami.BackStyle = fmBackStyleOpaque

Box_H_Abbassato.Enabled = False
Box_H_Abbassato = ""
Box_H_Abbassato.BackStyle = fmBackStyleTransparent

Box_H_Alzato.Enabled = False
Box_H_Alzato = ""
Box_H_Alzato.BackStyle = fmBackStyleTransparent

End Sub
Private Sub Option_CSA_Click()
' se viene cliccato il letto Casa sull'Albero CSA

Box_H_Sotto.Enabled = True
Box_H_Sotto.BackStyle = fmBackStyleOpaque
Box_H_Piano_Tatami.Enabled = True
Box_H_Piano_Tatami.BackStyle = fmBackStyleOpaque

Box_H_Abbassato.Enabled = False
Box_H_Abbassato = ""
Box_H_Abbassato.BackStyle = fmBackStyleTransparent

Box_H_Alzato.Enabled = False
Box_H_Alzato = ""
Box_H_Alzato.BackStyle = fmBackStyleTransparent

End Sub
Private Sub CommandButton_Annulla_Click()
Unload Me
End Sub
Private Sub UserForm_Initialize()
Option_Rising = True
End Sub
Private Sub CommandButton_OK_Click()
If Box_Larghezza = "" Then
    MsgBox ("La Larghezza è obbligatoria")
    Me.Box_Larghezza.SetFocus
    Exit Sub
ElseIf Box_Lunghezza = "" Then
    MsgBox ("La Lunghezza è obbligatoria")
    Me.Box_Lunghezza.SetFocus
    Exit Sub
ElseIf Box_H_Abbassato = "" And Option_Rising = True Then
    MsgBox ("H sotto quando tutto abbassato è obbligatoria")
    Me.Box_H_Abbassato.SetFocus
    Exit Sub
ElseIf Box_H_Alzato = "" And Option_Rising = True Then
    MsgBox ("H sotto quando tutto alzato è obbligatoria")
    Me.Box_H_Alzato.SetFocus
    Exit Sub
ElseIf Box_H_Sotto = "" And (Option_Yen = True Or Option_Yen_E = True Or Option_CSA = True) = True Then
    MsgBox ("H sotto è obbligatoria")
    Me.Box_H_Sotto.SetFocus
    Exit Sub
ElseIf Box_H_Piano_Tatami = "" And (Option_Yen = True Or Option_Yen_E = True Or Option_CSA = True) Then
    MsgBox ("H Piano Tatami è obbligatoria")
    Me.Box_H_Piano_Tatami.SetFocus
    Exit Sub
ElseIf Box_H_Soffitto = "" Then
    MsgBox ("H soffitto è obbligatoria")
    Me.Box_H_Soffitto.SetFocus
    Exit Sub
ElseIf Box_Altezza_Parapetto = "" And Box_n_Orizzontali <> "" Then
    MsgBox ("Avendo specificato il n° di orizzontali allora è obbligatoria l'altezza parapetto")
    Me.Box_Altezza_Parapetto.SetFocus
    Exit Sub
ElseIf Box_n_Orizzontali = "" And Box_Altezza_Parapetto <> "" Then
    MsgBox ("Avendo specificato l'altezza parapetto allora il n° di orizzontali è obbligatorio")
    Me.Box_n_Orizzontali.SetFocus
    Exit Sub
Else

    Dim Descrizione1 As String
    Dim TipoLetto As String
    If Option_Rising = True Then TipoLetto = "Rising"
    If Option_Yen = True Then TipoLetto = "Yen"
    If Option_Yen_E = True Then TipoLetto = "Yen-E"
    If Option_CSA = True Then TipoLetto = "Casa sull'Albero"
    Descrizione1 = "Letto a soppalco " & TipoLetto & " " & Box_Larghezza & " x " & Box_Lunghezza & "cm (est.)"

    Dim Descrizione2 As String
    If (Box_Colorazione <> "") Then Frase_Colorazione = ", Colorato " & Box_Colorazione Else Frase_Colorazione = ""
    Descrizione2 = "con rete a doghe e tatami" & Frase_Colorazione

    Dim Descrizione3 As String
    If Option_Rising = True Then
        Descrizione3 = "H sotto quando tutto abbassato:" & Box_H_Abbassato & " cm / H sotto quando tutto alzato:" & Box_H_Alzato & " cm"
    ElseIf (Option_Yen = True Or Option_Yen_E = True Or Option_CSA = True) Then
        Descrizione3 = "H sotto:" & Box_H_Sotto & " cm / H piano Tatami:" & Box_H_Piano_Tatami & " cm"
    End If
    
    Dim Descrizione4 As String
    If Box_n_Muri_Appoggio <> "" Then Descrizione4 = "Appoggio a n° " & Box_n_Muri_Appoggio & " muri "
    Descrizione4 = Descrizione4 & "H soffitto " & Box_H_Soffitto & "cm circa"
    
    Dim Descrizione5 As String
    If Box_Altezza_Parapetto <> "" Then Descrizione5 = "Parapetto H " & Box_Altezza_Parapetto
    If Box_n_Orizzontali <> "" Then Descrizione5 = Descrizione5 & " con " & Box_n_Orizzontali & " elementi orizzontali "
    If Box_n_Lati_Parapetto <> "" Then
        If Descrizione5 <> "" Then
            Descrizione5 = Descrizione5 & "su " & Box_n_Lati_Parapetto & " lati"
        Else
            Descrizione5 = "Parapetto su " & Box_n_Lati_Parapetto & " lati"
        End If
    End If
End If

' ora inizio a compilare la CC
Range("B" & Selection.Row).FormulaR1C1 = ""
Range("C" & Selection.Row).FormulaR1C1 = 1
Range("D" & Selection.Row).FormulaR1C1 = Descrizione1
Range("B" & Selection.Row + 1).Select
Range("B" & Selection.Row).FormulaR1C1 = ""
Range("C" & Selection.Row).FormulaR1C1 = ""
Range("D" & Selection.Row).FormulaR1C1 = Descrizione2
Range("B" & Selection.Row + 1).Select
Range("B" & Selection.Row).FormulaR1C1 = ""
Range("C" & Selection.Row).FormulaR1C1 = ""
Range("D" & Selection.Row).FormulaR1C1 = Descrizione3
Range("B" & Selection.Row + 1).Select
Range("B" & Selection.Row).FormulaR1C1 = ""
Range("C" & Selection.Row).FormulaR1C1 = ""
Range("D" & Selection.Row).FormulaR1C1 = Descrizione4
Range("B" & Selection.Row + 1).Select
Range("B" & Selection.Row).FormulaR1C1 = ""
Range("C" & Selection.Row).FormulaR1C1 = ""
Range("D" & Selection.Row).FormulaR1C1 = Descrizione5
Range("B" & Selection.Row + 1).Select
Unload Me

End Sub

