Attribute VB_Name = "formPreventivi_Premio"
Attribute VB_Base = "0{CA98DA28-7CCB-49B2-9CB4-8A49D04E3CED}{6C2132CA-0BC4-4BCB-9C3C-902C76A221D9}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Public FlagError As Boolean

Private Sub CommandButton_Annulla_Click()
Unload Me
Application.Run Range("Macro.xls!Proteggi_foglio")
End Sub

Private Sub CommandButton_OK_Click()
If Text_DataPrimoContatto = "" Or IsDate(Text_DataPrimoContatto) = False Then
    MsgBox ("La data del preventivo è assente o scritta in maniera errata")
    Text_DataPrimoContatto.SetFocus
ElseIf ComboBox_Venditore_Preventivo = "" Then
    MsgBox ("Manca il nome del venditore")
    ComboBox_Venditore_Preventivo.SetFocus
ElseIf ComboBox_Filiale = "" Then
    MsgBox ("Manca la Filiale")
    ComboBox_Filiale.SetFocus
ElseIf Text_Descrizione_Sommaria = "" Then
    MsgBox ("Manca la Descrizione del preventivo")
    Text_Descrizione_Sommaria.SetFocus
ElseIf Text_Cognome = "" Then
    MsgBox ("Manca il Cognome")
    Text_Cognome.SetFocus
ElseIf Text_ImportoPrev = "" Then
    MsgBox ("Manca l'importo del preventivo")
    Text_ImportoPrev.SetFocus
ElseIf (ComboBox_Num_Ordine_02 <> "" Or Text_Num_Ordine_03 <> "" Or Text_Num_Ordine_04 <> "") And (Len(ComboBox_Num_Ordine_02) <> 2 Or Len(Text_Num_Ordine_03) <> 6 Or Len(Text_Num_Ordine_04) <> 4) Then
    MsgBox ("il numero di Conferma ordine è compilato in modo errato")
    Text_Num_Ordine_03.SetFocus
Else
'se la cella del foglio di lavoro con numero preventivo è vuota ed è pure vuota
'la casella numero preventivo nel form allora vuol dire che ho attivato il form su una riga vuota
'e pertanto non proseguo in quanto voglio gestire tramite macro le righe vuote in modo che
'siano sempre sequenziali e non venga usata una riga vuota isolata
    If Cells(ActiveCell.Row, Range("Col_n_prev").Column).Value = "" And Text_Num_Preventivo.Value = "" Then
    Unload Me
    ElseIf Cells(ActiveCell.Row, Range("Col_n_prev").Column).Value = "" And Text_Num_Preventivo.Value <> "" Then
'se la cella del foglio di lavoro con numero preventivo è vuota mentre
'la casella numero preventivo nel form non è vuota allora vuol dire che sto' creando un nuovo record
'e pertanto proseguo confermando tutti i valori
    Application.Run Range("Macro.xls!Sproteggi_foglio")
    Fissa_i_Valori_nelle_celle_modificabili
    Fissa_i_valori_nelle_celle_NON_modificabili
    If Text_Num_Ordine <> "" Then
            Inserisci_Formule_Sconti_e_Percentuali
    End If
    Application.Run Range("Macro.xls!Proteggi_foglio")
    ElseIf Cells(ActiveCell.Row, Range("Col_n_prev").Column).Value <> "" And Text_Num_Preventivo.Value <> "" Then
'se la cella del foglio di lavoro con numero preventivo non è vuota ed anche
'la casella numero preventivo nel form non è vuota allora vuol dire che sto' modificando
'un record già esistente e quindi proseguo confermando solo i recor modificabili
    Application.Run Range("Macro.xls!Sproteggi_Foglio")
    Fissa_i_Valori_nelle_celle_modificabili
    If Text_Num_Ordine <> "" Then
            Inserisci_Formule_Sconti_e_Percentuali
    End If
    Application.Run Range("Macro.xls!Proteggi_Foglio")
    End If
    Unload Me
End If
End Sub

Private Sub Text_DataPrimoContatto_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsDate(Text_DataPrimoContatto) = False And Text_DataPrimoContatto <> "" Then
    MsgBox ("Immettere solo valori in formato data: gg/mm/aaaa")
    Text_DataPrimoContatto = ""
ElseIf IsDate(Text_DataPrimoContatto) = True And Int(DateSerial(Year(Text_DataPrimoContatto), Month(Text_DataPrimoContatto), Day(Text_DataPrimoContatto))) < Int(Now() - 2) Then
    MsgBox ("La data del preventivo non può essere antecedente più di un giorno dalla data attuale")
    Text_DataPrimoContatto = ""
End If
End Sub
Private Sub Text_Data_Ordine_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsDate(Text_Data_Ordine) = False And Text_Data_Ordine <> "" Then
    MsgBox ("Immettere solo valori in formato data: gg/mm/aaaa")
    Text_Data_Ordine = ""
ElseIf IsDate(Text_Data_Ordine) = True And Int(DateSerial(Year(Text_Data_Ordine), Month(Text_Data_Ordine), Day(Text_Data_Ordine))) > Int(Now()) Then
    MsgBox ("La data dell'ordine non può essere successiva alla data attuale")
    Text_Data_Ordine = ""
End If
End Sub
Private Sub Text_ImportoPrev_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsNumeric(Text_ImportoPrev) = False And Text_ImportoPrev <> "" Then
    MsgBox ("Importo Preventivo: Immettere solo valori numerici")
    Text_ImportoPrev = ""
End If
End Sub

Private Sub Text_Importo_Ordine_PrezzoPieno_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsNumeric(Text_Importo_Ordine_PrezzoPieno) = False And Text_Importo_Ordine_PrezzoPieno <> "" Then
    MsgBox ("Importo Ordine prezzo Pieno: Immettere solo valori numerici")
    Text_Importo_Ordine_PrezzoPieno = ""
End If
End Sub

Private Sub Text_Importo_Ordine_PrezzoApplicato_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsNumeric(Text_Importo_Ordine_PrezzoApplicato) = False And Text_Importo_Ordine_PrezzoApplicato <> "" Then
    MsgBox ("Importo Ordine prezzo Applicato: Immettere solo valori numerici")
    Text_Importo_Ordine_PrezzoApplicato = ""
End If
End Sub

Private Sub Text_Cellulare1_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsNumeric(Text_Cellulare1) = False And Text_Cellulare1 <> "" Then
    MsgBox ("numero di cellulare: Immettere solo valori numerici senza spazi, virgole o altri caratteri")
    Text_Cellulare1 = ""
ElseIf Left(Text_Cellulare1, 1) = 0 Then
    MsgBox ("Non mettere numeri di telefono fissi")
    Text_Cellulare1 = ""
End If
End Sub

Private Sub Text_Cellulare2_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsNumeric(Text_Cellulare2) = False And Text_Cellulare2 <> "" Then
    MsgBox ("2° numero di cellulare: Immettere solo valori numerici senza spazi, virgole o altri caratteri")
    Text_Cellulare2 = ""
ElseIf Left(Text_Cellulare2, 1) = 0 Then
    MsgBox ("Non mettere numeri di telefono fissi")
    Text_Cellulare2 = ""
End If
End Sub

Private Sub Text_Num_Ordine_03_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsNumeric(Text_Num_Ordine_03) = False And Text_Num_Ordine_03 <> "" Then
    MsgBox ("Immettere solo valori numerici")
    Text_Num_Ordine_03 = ""
ElseIf Len(Text_Num_Ordine_03) <> 6 Then
    MsgBox ("Questo Campo deve avere almento 6 cifre")
End If
End Sub

Private Sub Text_Num_Ordine_04_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsNumeric(Text_Num_Ordine_04) = False And Text_Num_Ordine_04 <> "" Then
    MsgBox ("Immettere solo valori numerici")
    Text_Num_Ordine_04 = ""
ElseIf Len(Text_Num_Ordine_04) <> 4 Then
    MsgBox ("Questo Campo deve avere almento 4 cifre")
End If
End Sub
Private Sub UserForm_Initialize()
Text_Descrizione_Sommaria = Cells(ActiveCell.Row, Range("Col_Descrizione_Sommaria").Column).Value
Text_Cognome = Cells(ActiveCell.Row, Range("Col_Cognome").Column).Value
Text_Nome = Cells(ActiveCell.Row, Range("Col_Nome").Column).Value
Text_Cellulare1 = Cells(ActiveCell.Row, Range("Col_Cel1").Column).Value
Text_Cellulare2 = Cells(ActiveCell.Row, Range("Col_Cel2").Column).Value
Text_Email = Cells(ActiveCell.Row, Range("Col_e_mail").Column).Value
Text_ImportoPrev = Cells(ActiveCell.Row, Range("Col_Importo_preventivo").Column).Value
Text_DataPrimoContatto = Cells(ActiveCell.Row, Range("Col_Data_primo_contatto").Column).Value
ComboBox_Venditore_Preventivo = Cells(ActiveCell.Row, Range("Col_Venditore_di_riferimento").Column).Value
ComboBox_Venditore_Preventivo.RowSource = "Elenco_Venditori"
Text_RichiestaEliminaz = Cells(ActiveCell.Row, Range("Col_Richiesta_eliminazione").Column).Value
Text_Num_Ordine = Cells(ActiveCell.Row, Range("Col_n_ordine").Column).Value
Text_Num_Ordine_01 = "CC"
ComboBox_Num_Ordine_02 = Mid(Cells(ActiveCell.Row, Range("Col_n_ordine").Column).Value, 3, 2)
ComboBox_Num_Ordine_02.RowSource = "Elenco_CC"
Text_Num_Ordine_03 = Mid(Cells(ActiveCell.Row, Range("Col_n_ordine").Column).Value, 6, 6)
Text_Num_Ordine_04 = Mid(Cells(ActiveCell.Row, Range("Col_n_ordine").Column).Value, 13, 4)
Text_Data_Ordine = Cells(ActiveCell.Row, Range("Col_Data_ordine").Column).Value
ComboBox_Venditore_Ordine = Cells(ActiveCell.Row, Range("Col_ordine_venditore").Column).Value
ComboBox_Venditore_Ordine.RowSource = "Elenco_Venditori"
Text_Importo_Ordine_PrezzoPieno = Cells(ActiveCell.Row, Range("Col_importo_ordine_prezzo_pieno").Column).Value
Text_Importo_Ordine_PrezzoApplicato = Cells(ActiveCell.Row, Range("Col_importo_ordine_prezzo_applicato").Column).Value
Text_Num_Preventivo = Cells(ActiveCell.Row, Range("Col_n_prev").Column).Value
ComboBox_Filiale = Cells(ActiveCell.Row, Range("Col_Filiale").Column).Value
ComboBox_Filiale.RowSource = "Elenco_sedi"
' rendo le seguenti celle Enabled in base al fatto se il numero di preventivo è stato definito
Text_Descrizione_Sommaria.Enabled = Text_Num_Preventivo.Value = ""
Text_Cognome.Enabled = Text_Num_Preventivo.Value = ""
Text_Nome.Enabled = Text_Num_Preventivo.Value = ""
Text_ImportoPrev.Enabled = Text_Num_Preventivo.Value = ""
Text_DataPrimoContatto.Enabled = Text_Num_Preventivo.Value = ""
ComboBox_Venditore_Preventivo.Enabled = Text_Num_Preventivo.Value = ""
ComboBox_Filiale.Enabled = Text_Num_Preventivo.Value = ""
' rendo le seguenti celle Enabled in base al fatto se il numero di ordine è stato definito)
ComboBox_Num_Ordine_02.Enabled = Text_Num_Ordine = ""
Text_Num_Ordine_03.Enabled = Text_Num_Ordine = ""
Text_Num_Ordine_04.Enabled = Text_Num_Ordine = ""
Text_Data_Ordine.Enabled = Text_Num_Ordine = ""
ComboBox_Venditore_Ordine.Enabled = Text_Num_Ordine = ""
Text_Importo_Ordine_PrezzoPieno.Enabled = Text_Num_Ordine = ""
Text_Importo_Ordine_PrezzoApplicato.Enabled = Text_Num_Ordine = ""

' le seguenti celle sono invece sempre Enabled o non Enabled in modo fisso
Text_Cellulare1.Enabled = True
Text_Cellulare2.Enabled = True
Text_Email.Enabled = True
Text_RichiestaEliminaz.Enabled = True
Text_Num_Preventivo.Enabled = False

End Sub

Sub Fissa_i_Valori_nelle_celle_modificabili()
'sono le celle che si possono modificare ogni volta che uno vuole
Cells(ActiveCell.Row, Range("Col_Richiesta_eliminazione").Column).FormulaR1C1 = Text_RichiestaEliminaz
If (ComboBox_Num_Ordine_02.Value <> "" And Text_Num_Ordine_03.Value <> "" And Text_Num_Ordine_04.Value <> "") Then
    Cells(ActiveCell.Row, Range("Col_n_ordine").Column).FormulaR1C1 = UCase(Text_Num_Ordine_01 & ComboBox_Num_Ordine_02.Value & "." & Text_Num_Ordine_03.Value & "." & Text_Num_Ordine_04.Value)
    Else
    Cells(ActiveCell.Row, Range("Col_n_ordine").Column).FormulaR1C1 = ""
    End If
If Text_Data_Ordine <> "" Then
    Cells(ActiveCell.Row, Range("Col_Data_ordine").Column).FormulaR1C1 = DateSerial(Year(Text_Data_Ordine), Month(Text_Data_Ordine), Day(Text_Data_Ordine))
    Else
    Cells(ActiveCell.Row, Range("Col_Data_ordine").Column).FormulaR1C1 = Text_Data_Ordine
End If
Cells(ActiveCell.Row, Range("Col_ordine_venditore").Column).FormulaR1C1 = ComboBox_Venditore_Ordine.Value
Cells(ActiveCell.Row, Range("Col_importo_ordine_prezzo_pieno").Column).FormulaR1C1 = Text_Importo_Ordine_PrezzoPieno.Value
Cells(ActiveCell.Row, Range("Col_importo_ordine_prezzo_applicato").Column).FormulaR1C1 = Text_Importo_Ordine_PrezzoApplicato.Value
Cells(ActiveCell.Row, Range("Col_Cel1").Column).FormulaR1C1 = Text_Cellulare1.Value
Cells(ActiveCell.Row, Range("Col_Cel2").Column).FormulaR1C1 = Text_Cellulare2.Value
Cells(ActiveCell.Row, Range("Col_e_mail").Column).FormulaR1C1 = Text_Email.Value
End Sub

Sub Fissa_i_valori_nelle_celle_NON_modificabili()
'sono le celle che si possono creare solo quando si fa un vuovo preventivo
Cells(ActiveCell.Row, Range("Col_Descrizione_Sommaria").Column).FormulaR1C1 = Text_Descrizione_Sommaria
Cells(ActiveCell.Row, Range("Col_Cognome").Column).FormulaR1C1 = UCase(Text_Cognome)
Cells(ActiveCell.Row, Range("Col_Nome").Column).FormulaR1C1 = UCase(Text_Nome)
Cells(ActiveCell.Row, Range("Col_Importo_preventivo").Column).FormulaR1C1 = Text_ImportoPrev.Value
If Text_DataPrimoContatto <> "" Then
    Cells(ActiveCell.Row, Range("Col_Data_primo_contatto").Column).FormulaR1C1 = DateSerial(Year(Text_DataPrimoContatto), Month(Text_DataPrimoContatto), Day(Text_DataPrimoContatto))
    Else
    Cells(ActiveCell.Row, Range("Col_Data_primo_contatto").Column).FormulaR1C1 = Text_DataPrimoContatto
End If
Cells(ActiveCell.Row, Range("Col_Venditore_di_riferimento").Column).FormulaR1C1 = ComboBox_Venditore_Preventivo.Value
Cells(ActiveCell.Row, Range("Col_n_prev").Column).FormulaR1C1 = Text_Num_Preventivo.Value
Cells(ActiveCell.Row, Range("Col_Filiale").Column).FormulaR1C1 = ComboBox_Filiale.Value
End Sub
Sub Inserisci_Formule_Sconti_e_Percentuali()
Cells(ActiveCell.Row, Range("Col_sconto_applicato").Column).FormulaR1C1 = "=(Col_importo_ordine_prezzo_pieno-Col_importo_ordine_prezzo_applicato)"
Cells(ActiveCell.Row, Range("Col_perc_sconto").Column).FormulaR1C1 = "=(Col_sconto_applicato/Col_importo_ordine_prezzo_pieno)"
End Sub
