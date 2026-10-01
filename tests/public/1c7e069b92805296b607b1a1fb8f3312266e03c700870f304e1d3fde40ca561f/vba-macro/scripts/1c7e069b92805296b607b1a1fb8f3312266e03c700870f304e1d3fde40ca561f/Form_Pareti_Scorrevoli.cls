Attribute VB_Name = "Form_Pareti_Scorrevoli"
Attribute VB_Base = "0{B47C6009-01FA-41FB-9F0A-BAC6BA83C354}{7ED67586-5A78-47FA-BA8B-4AA49DE05F94}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
' NOTA DI PAOLO SU COME CREARE E GESTIRE USERFORM
' dopo aver creato il form cliccare con il destro e visualizzare il codice
' per ogni elemento del form si possono fare delle Private Sub che ne controllano il contenuto
' bisogna poi creare un Private Sub UserForm_Initialize()  in cui si settano tutti i valori iniziali del form
' la gestione del pulsante OK è la più importante, qui dentro si possono mettere tutte le cose che devono essere fatte dopo aver premuto OK
' come ultimo comando della sub che controlla il pulsante OK ed anche del pulsante ANNULLA va messo Unload Me
' per eseguire il form si deve creare in un modulo VB una sub specifica che può anch'essa fare dei controlli e poi alla fine lancia il form con il comando Form_xxxxx.Show

Private Sub Box_Altezza_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsNumeric(Box_Altezza) = False And Box_Altezza <> "" Then
    MsgBox ("Altezza: Immettere solo valori numerici senza spazi, virgole o altri caratteri")
    Box_Altezza = ""
    Box_Altezza.SetFocus
End If
End Sub
Private Sub Box_Desinenza_Change()
    ' Controllare se il testo mentre lo si digita che non contenga caratteri di punteggiatura e spazi,
    Dim punteggiatura As String
    punteggiatura = " !""#$%&'()*+,./:;<=>?@[]^{|}~`"  ' accetto - e _
    Dim carattere As String
    Dim i As Integer
    For i = 1 To Len(Box_Desinenza)
        carattere = Mid(Box_Desinenza, i, 1)
        If InStr(punteggiatura, carattere) > 0 Then
            MsgBox ("Desinenza: Non usare alcuna punteggiatura nel testo")
            Box_Desinenza = Mid(Box_Desinenza, 1, Len(Box_Desinenza) - 1) 'emimino l'ultimo carattere immesso
            Exit For
        End If
    Next i
End Sub
Private Sub Box_Larghezza_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsNumeric(Box_Larghezza) = False And Box_Larghezza <> "" Then
    MsgBox ("Larghezza: Immettere solo valori numerici senza spazi, virgole o altri caratteri")
    Box_Larghezza = ""
    Box_Larghezza.SetFocus
End If
End Sub
Private Sub Box_N_Ante_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsNumeric(Box_N_Ante) = False And Box_N_Ante <> "" Then
    MsgBox ("n° Ante: Immettere solo valori numerici senza spazi, virgole o altri caratteri")
    Box_N_Ante = ""
    Box_N_Ante.SetFocus
End If
End Sub
Private Sub TextBox1_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
    ' Controllare se il testo contiene caratteri di punteggiatura
    Dim punteggiatura As String
    punteggiatura = "!""#$%&'()*+,./:;<=>?@[]^{|}~`"  ' accetto - e _
    Dim carattere As String
    Dim i As Integer
    For i = 1 To Len(TextBox1)
        carattere = Mid(TextBox1, i, 1)
        If InStr(punteggiatura, carattere) > 0 Then
            MsgBox ("Desinenza: Non usare alcuna punteggiatura nel testo")
            Exit Sub
        End If
    Next i
End Sub
Private Sub CheckBox_Esiste_Fianco_Click()
' se viene cliccato abilito il Text Box TextBox_Fianco_H
If CheckBox_Esiste_Fianco = True Then
    TextBox_Fianco_H.Enabled = True
    TextBox_Fianco_H.BackStyle = fmBackStyleOpaque
    TextBox_Fianco_Prof.Enabled = True
    TextBox_Fianco_Prof.BackStyle = fmBackStyleOpaque
    OptionFiancoFg19.Enabled = True
    OptionFiancoFg26.Enabled = True
    OptionFiancoListex.Enabled = True
Else
    TextBox_Fianco_H.Enabled = False
    TextBox_Fianco_H = ""
    TextBox_Fianco_H.BackStyle = fmBackStyleTransparent
    TextBox_Fianco_Prof.Enabled = False
    TextBox_Fianco_Prof = ""
    TextBox_Fianco_Prof.BackStyle = fmBackStyleTransparent
    OptionFiancoFg19 = False
    OptionFiancoFg26 = False
    OptionFiancoListex = False
    OptionFiancoFg19.Enabled = False
    OptionFiancoFg26.Enabled = False
    OptionFiancoListex.Enabled = False
End If
End Sub
Private Sub CheckBox_Esiste_TOP_Click()
' se viene cliccato abilito il Text Box TextBox_Top_Largh
If CheckBox_Esiste_TOP = True Then
    TextBox_Top_Largh.Enabled = True
    TextBox_Top_Largh.BackStyle = fmBackStyleOpaque
    TextBox_Top_Prof.Enabled = True
    TextBox_Top_Prof.BackStyle = fmBackStyleOpaque
    OptionTopFg19.Enabled = True
    OptionTopFg26.Enabled = True
    OptionTopListex.Enabled = True
Else
    TextBox_Top_Largh.Enabled = False
    TextBox_Top_Largh = ""
    TextBox_Top_Largh.BackStyle = fmBackStyleTransparent
    TextBox_Top_Prof.Enabled = False
    TextBox_Top_Prof = ""
    TextBox_Top_Prof.BackStyle = fmBackStyleTransparent
    OptionTopFg19 = False
    OptionTopFg26 = False
    OptionTopListex = False
    OptionTopFg19.Enabled = False
    OptionTopFg26.Enabled = False
    OptionTopListex.Enabled = False
End If
End Sub
Private Sub CommandButton_Annulla_Click()
Unload Me
End Sub
Private Sub OptionButton_altra_foderatura_Click()
' se viene cliccato abilito il textbox Box_Altra_Foderatura
Box_Altra_Foderatura.Enabled = True
Box_Altra_Foderatura.BackStyle = fmBackStyleOpaque

CheckBox_Tessuto_Retro = False
CheckBox_Tessuto_Retro.Enabled = False
CheckBox_Tessuto_Retro.BackStyle = fmBackStyleTransparent

Box_Tipo_Carta.Enabled = False
Box_Tipo_Carta = ""
Box_Tipo_Carta.BackStyle = fmBackStyleTransparent

End Sub
Private Sub OptionButton_Nessuna_Foderatura_Click()
' se viene cliccato disabilito tutti gli altri checkbox e textbox
CheckBox_Tessuto_Retro = False
CheckBox_Tessuto_Retro.Enabled = False
CheckBox_Tessuto_Retro.BackStyle = fmBackStyleTransparent

Box_Tipo_Carta.Enabled = False
Box_Tipo_Carta = ""
Box_Tipo_Carta.BackStyle = fmBackStyleTransparent

Box_Altra_Foderatura.Enabled = False
Box_Altra_Foderatura = ""
Box_Altra_Foderatura.BackStyle = fmBackStyleTransparent

End Sub
Private Sub OptionButton_Tessuto_Click()
' se viene cliccato disabilito il checkbox Tessuto retro anta Box_Tipo_Carta e ne cancello il contenuto Box_Tipo_Carta.Enabled = True
CheckBox_Tessuto_Retro = False
CheckBox_Tessuto_Retro.Enabled = False
CheckBox_Tessuto_Retro.BackStyle = fmBackStyleTransparent

Box_Tipo_Carta.Enabled = False
Box_Tipo_Carta = ""
Box_Tipo_Carta.BackStyle = fmBackStyleTransparent

Box_Altra_Foderatura.Enabled = False
Box_Altra_Foderatura = ""
Box_Altra_Foderatura.BackStyle = fmBackStyleTransparent
End Sub
Private Sub OptionButtonPVC_Carta1Lato_Click()
' se viene cliccato abilito il checkbox Tessuto retro anta ed anche il Box_Tipo_Carta
CheckBox_Tessuto_Retro.Enabled = True
CheckBox_Tessuto_Retro.BackStyle = fmBackStyleOpaque

Box_Tipo_Carta.Enabled = True
Box_Tipo_Carta.BackStyle = fmBackStyleOpaque

Box_Altra_Foderatura.Enabled = False
Box_Altra_Foderatura = ""
Box_Altra_Foderatura.BackStyle = fmBackStyleTransparent
End Sub
Private Sub OptionButtonPVC_Carta2Lati_Click()
' se viene cliccato abilito il checkbox Tessuto retro anta ed anche il Box_Tipo_Carta
CheckBox_Tessuto_Retro.Enabled = True
CheckBox_Tessuto_Retro.BackStyle = fmBackStyleOpaque

Box_Tipo_Carta.Enabled = True
Box_Tipo_Carta.BackStyle = fmBackStyleOpaque

Box_Altra_Foderatura.Enabled = False
Box_Altra_Foderatura = ""
Box_Altra_Foderatura.BackStyle = fmBackStyleTransparent
End Sub
Private Sub TextBox_Fianco_H_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsNumeric(TextBox_Fianco_H) = False And TextBox_Fianco_H <> "" Then
    MsgBox ("Altezza Fianco : Immettere solo valori numerici senza spazi, virgole o altri caratteri")
    TextBox_Fianco_H = ""
    TextBox_Fianco_H.SetFocus
End If
End Sub
Private Sub TextBox_Fianco_Prof_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsNumeric(TextBox_Fianco_Prof) = False And TextBox_Fianco_Prof <> "" Then
    MsgBox ("Profondità Fianco : Immettere solo valori numerici senza spazi, virgole o altri caratteri")
    TextBox_Fianco_Prof = ""
    TextBox_Fianco_Prof.SetFocus
End If
End Sub

Private Sub TextBox_Top_Largh_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsNumeric(TextBox_Top_Largh) = False And TextBox_Top_Largh <> "" Then
    MsgBox ("Larghezza Top : Immettere solo valori numerici senza spazi, virgole o altri caratteri")
    TextBox_Top_Largh = ""
    TextBox_Top_Largh.SetFocus
End If
End Sub
Private Sub TextBox_Top_Prof_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsNumeric(TextBox_Top_Prof) = False And TextBox_Top_Prof <> "" Then
    MsgBox ("Profondità Top : Immettere solo valori numerici senza spazi, virgole o altri caratteri")
    TextBox_Top_Prof = ""
    TextBox_Top_Prof.SetFocus
End If
End Sub

Private Sub UserForm_Initialize()
Dim Lista_Tipo_Ante As Variant
Lista_Tipo_Ante = Array("19mm", "26mm", "26-Bmm", "32mm", "19mm Listex", "19mm Listex Nob. Bianco", "26mm Tamburato", "38mm Effetto Vertical 1 lato", "38mm Effetto Vertical 2 lati")
    Dim i As Integer
    For i = LBound(Lista_Tipo_Ante) To UBound(Lista_Tipo_Ante)
        Me.ComboBox_Tipo_Ante.AddItem Lista_Tipo_Ante(i)
    Next i
Me.ComboBox_Tipo_Ante.Font.Size = 8
CheckBox_Tessuto_Retro.Enabled = False
CheckBox_Tessuto_Retro.BackStyle = fmBackStyleTransparent

TextBox_Top_Largh.Enabled = False
TextBox_Top_Largh.BackStyle = fmBackStyleTransparent
TextBox_Top_Prof.Enabled = False
TextBox_Top_Prof.BackStyle = fmBackStyleTransparent
OptionTopFg19.Enabled = False
OptionTopFg26.Enabled = False
OptionTopListex.Enabled = False

TextBox_Fianco_H.Enabled = False
TextBox_Fianco_H.BackStyle = fmBackStyleTransparent
TextBox_Fianco_Prof.Enabled = False
TextBox_Fianco_Prof.BackStyle = fmBackStyleTransparent
OptionFiancoFg19.Enabled = False
OptionFiancoFg26.Enabled = False
OptionFiancoListex.Enabled = False

Box_Tipo_Carta.Enabled = False
Box_Tipo_Carta.BackStyle = fmBackStyleTransparent

Box_Altra_Foderatura.Enabled = False
Box_Altra_Foderatura.BackStyle = fmBackStyleTransparent

OptionButton_Nessuna_Foderatura = True
End Sub

Private Sub CommandButton_OK_Click()
If Box_Desinenza = "" Then
    MsgBox ("La Desinenza è obbligatoria")
    Me.Box_Desinenza.SetFocus
    Exit Sub
ElseIf Box_N_Ante = "" Then
    MsgBox ("il numero ante è obbligatorio")
    Me.Box_N_Ante.SetFocus
    Exit Sub
ElseIf Box_Altezza = "" Then
    MsgBox ("l'altezza è obbligatoria")
    Me.Box_Altezza.SetFocus
    Exit Sub
ElseIf Box_Larghezza = "" Then
    MsgBox ("la larghezza è obbligatoria")
    Me.Box_Larghezza.SetFocus
    Exit Sub
Else
    Dim Codice1 As String
    Dim Descrizione1 As String
    Box_Desinenza = UCase(Box_Desinenza)
    Codice1 = "PAR" & Box_Desinenza
    If (Box_Colorazione <> "") Then Frase_Colorazione = Box_Colorazione Else Frase_Colorazione = "Grezza"
    Descrizione1 = "Parete " & Box_N_Ante & " ante " & ComboBox_Tipo_Ante & ", L " & Box_Larghezza & "cm x H " & Box_Altezza & "cm " & Frase_Colorazione
    
    ' se c'è una colorazione creo il codice colorazione parete
    Dim Codice2 As String
    Dim Descrizione2 As String
    If (Box_Colorazione <> "") Then
        Codice2 = "PARTR" & Box_Desinenza
        Descrizione2 = "RIF. " & Codice1 & " Colorazione " & Box_Colorazione
    Else
        Codice2 = ""
    End If
    
    ' se c'è una foderatura creo il codice
    ' Esempio PARFODTIZIO  Rif. PARTIZIO FODERATURA ECRU' X n° ANTE GREZZE / COLORATE oppure
    ' oppure PARFODTIZIO   Rif. PARTIZIO FODERATURA X n° ANTE GREZZE / COLORATE PVC+PULXXXXX 1 LATO (o 2 LATI) + TESSUTO ECRU' RETROANTA (o no tessuto)  RIF. BASE (o nessun rif.)

    Dim Codice3 As String
    Dim Descrizione3 As String
    If (OptionButton_Nessuna_Foderatura = False) Then
        Codice3 = "PARFOD" & Box_Desinenza
        If (Box_Colorazione <> "") Then
            Frase_Colorazione = Box_Colorazione
        Else
            Frase_Colorazione = "Grezze"
        End If
        If (OptionButton_altra_foderatura = True And Box_Altra_Foderatura <> "") Then Frase_Foderatura = Box_Altra_Foderatura
        If (OptionButton_Tessuto = True) Then Frase_Foderatura = "Tessuto ecrù"
        If (OptionButtonPVC_Carta1Lato = True) Then Frase_Foderatura = "PVC+PUL" & Box_Tipo_Carta & " 1 LATO"
        If (OptionButtonPVC_Carta2Lati = True) Then Frase_Foderatura = "PVC+PUL" & Box_Tipo_Carta & " 2 LATI"
        If (CheckBox_Tessuto_Retro = True) Then Frase_Foderatura = Frase_Foderatura & "+ Tessuto retroanta"
        Descrizione3 = "RIF. " & Codice1 & " Foderatura " & Box_N_Ante & " ante " & Frase_Colorazione & " " & Frase_Foderatura
    Else
        Codice3 = ""
    End If
    
    ' creo il codice della binaristica
    Dim Codice4 As String
    Dim Descrizione4 As String
    Codice4 = "BIN" & Box_Desinenza
    If OptionButton_Alluminio = True Then 'BINARISTICA COD. PARTIZIO
        Descrizione4 = "Binaristica Allum. Cod. " & Codice1
    Else
        Descrizione4 = "Binaristica Legno. Cod. " & Codice1
    End If
    
    ' creo il codice trattamento della binaristica
    Dim Codice5 As String
    Dim Descrizione5 As String
    If (Box_Colorazione <> "") Then
        Codice5 = "BINTR" & Box_Desinenza
        Descrizione5 = "RIF. " & Codice4 & " Colorazione " & Box_Colorazione
    Else
        Codice5 = ""
    End If
    
    
    ' creo il codice del TOP
    Dim Codice6 As String
    Dim Descrizione6 As String
    Dim TipoTop As String
    If CheckBox_Esiste_TOP = True Then
        If OptionTopFg19 = True Then
            TipoTop = "Fg 19mm"
        ElseIf OptionTopFg26 = True Then
            TipoTop = "Fg 26mm"
        ElseIf OptionTopListex = True Then
            TipoTop = "Listex"
        Else
            TipoTop = ""
        End If
        Codice6 = "TOP" & Box_Desinenza
        Descrizione6 = "TOP " & TipoTop & " L:" & TextBox_Top_Largh & ", P:" & TextBox_Top_Prof
    Else
        Codice6 = ""
    End If
    
    ' creo il codice trattamento del TOP
    Dim Codice7 As String
    Dim Descrizione7 As String
    If (Box_Colorazione <> "" And CheckBox_Esiste_TOP = True) Then
        Codice7 = "TOPTR" & Box_Desinenza
        Descrizione7 = "RIF. " & Codice6 & " Colorazione " & Box_Colorazione
    Else
        Codice7 = ""
    End If
    
    ' creo il codice del FIANCO
    Dim Codice8 As String
    Dim Descrizione8 As String
    Dim TipoFianco As String
    If CheckBox_Esiste_Fianco = True Then
        If OptionFiancoFg19 = True Then
            TipoFianco = "Fg 19mm"
        ElseIf OptionFiancoFg26 = True Then
            TipoFianco = "Fg 26mm"
        ElseIf OptionFiancoListex = True Then
            TipoFianco = "Listex"
        Else
            TipoFianco = ""
        End If
        Codice8 = "FIA" & Box_Desinenza
        Descrizione8 = "FIANCO " & option_top_Fg & " L:" & TextBox_Fianco_H & ", P:" & TextBox_Fianco_Prof
    Else
        Codice8 = ""
    End If

    ' creo il codice trattamento del FIANCO
    Dim Codice9 As String
    Dim Descrizione9 As String
    If (Box_Colorazione <> "" And CheckBox_Esiste_Fianco = True) Then
        Codice9 = "FIATR" & Box_Desinenza
        Descrizione9 = "RIF. " & Codice8 & " Colorazione " & Box_Colorazione
    Else
        Codice9 = ""
    End If

End If

' ora inizio a compilare la CC
Range("B" & Selection.Row).FormulaR1C1 = Codice1
Range("C" & Selection.Row).FormulaR1C1 = 1
Range("D" & Selection.Row).FormulaR1C1 = Descrizione1
Range("B" & Selection.Row + 1).Select

If Codice2 <> "" Then
Range("B" & Selection.Row).FormulaR1C1 = Codice2
Range("C" & Selection.Row).FormulaR1C1 = 1
Range("D" & Selection.Row).FormulaR1C1 = Descrizione2
Range("B" & Selection.Row + 1).Select
End If

If Codice3 <> "" Then
Range("B" & Selection.Row).FormulaR1C1 = Codice3
Range("C" & Selection.Row).FormulaR1C1 = 1
Range("D" & Selection.Row).FormulaR1C1 = Descrizione3
Range("B" & Selection.Row + 1).Select
End If

If Codice4 <> "" Then
Range("B" & Selection.Row).FormulaR1C1 = Codice4
Range("C" & Selection.Row).FormulaR1C1 = 1
Range("D" & Selection.Row).FormulaR1C1 = Descrizione4
Range("B" & Selection.Row + 1).Select
End If

If Codice5 <> "" Then
Range("B" & Selection.Row).FormulaR1C1 = Codice5
Range("C" & Selection.Row).FormulaR1C1 = 1
Range("D" & Selection.Row).FormulaR1C1 = Descrizione5
Range("B" & Selection.Row + 1).Select
End If

If Codice6 <> "" Then
Range("B" & Selection.Row).FormulaR1C1 = Codice6
Range("C" & Selection.Row).FormulaR1C1 = 1
Range("D" & Selection.Row).FormulaR1C1 = Descrizione6
Range("B" & Selection.Row + 1).Select
End If

If Codice7 <> "" Then
Range("B" & Selection.Row).FormulaR1C1 = Codice7
Range("C" & Selection.Row).FormulaR1C1 = 1
Range("D" & Selection.Row).FormulaR1C1 = Descrizione7
Range("B" & Selection.Row + 1).Select
End If

If Codice8 <> "" Then
Range("B" & Selection.Row).FormulaR1C1 = Codice8
Range("C" & Selection.Row).FormulaR1C1 = 1
Range("D" & Selection.Row).FormulaR1C1 = Descrizione8
Range("B" & Selection.Row + 1).Select
End If

If Codice9 <> "" Then
Range("B" & Selection.Row).FormulaR1C1 = Codice9
Range("C" & Selection.Row).FormulaR1C1 = 1
Range("D" & Selection.Row).FormulaR1C1 = Descrizione9
Range("B" & Selection.Row + 1).Select
End If

Unload Me

End Sub






