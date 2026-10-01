Attribute VB_Name = "frmImmissione"
Attribute VB_Base = "0{C0527143-27B1-420F-BFDC-96C1B489F011}{F2E79DAF-1857-4810-B572-E7C021E186C1}"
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
    MsgBox ("La data del primo contatto è assente o scritta in maniera errata")
ElseIf Text_DataUltimoContatto = "" And (Text_cont_ultimo_cosa_abbiamo_detto_o_offerto <> "" Or Text_cont_ultimo_Risposta_del_cliente <> "") Then
    MsgBox ("Manca la data dell'ultimo contatto")
ElseIf Text_DataUltimoContatto <> "" And IsDate(Text_DataUltimoContatto) = False Then
    MsgBox ("La data dell'ultimo contatto è scritta in maniera errata")
ElseIf (Text_DataRichiamare = "") Or (IsDate(Text_DataRichiamare) = False And StrConv(Text_DataRichiamare.Value, vbUpperCase) <> "NR") Then
    MsgBox ("La data da Richiamare è assente o scritta in maniera errata")
ElseIf Text_Data_Ordine <> "" And IsDate(Text_Data_Ordine) = False Then
    MsgBox ("La data dell'ordine non è scritta in maniera corretta")
ElseIf Text_chiamato_non_risp <> "" And IsDate(Text_chiamato_non_risp) = False Then
    MsgBox ("La data in cui abbiamo chiamato e non risponde non è scritta in maniera corretta")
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
    Application.Run Range("Macro.xls!Proteggi_foglio")
    ElseIf Cells(ActiveCell.Row, Range("Col_n_prev").Column).Value <> "" And Text_Num_Preventivo.Value <> "" Then
'se la cella del foglio di lavoro con numero preventivo non è vuota ed anche
'la casella numero preventivo nel form non è vuota allora vuol dire che sto' modificando
'un record già esistente e quindi proseguo confermando solo i recor modificabili
    Application.Run Range("Macro.xls!Sproteggi_Foglio")
    Fissa_i_Valori_nelle_celle_modificabili
    Application.Run Range("Macro.xls!Proteggi_Foglio")
    End If
    Unload Me
End If
End Sub
Private Sub Text_DataUltimoContatto_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsDate(Text_DataUltimoContatto) = False And Text_DataUltimoContatto <> "" Then
MsgBox ("Immettere solo valori in formato data: gg/mm/aaaa")
End If
End Sub
Private Sub Text_DataPrimoContatto_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsDate(Text_DataPrimoContatto) = False And Text_DataPrimoContatto <> "" Then
MsgBox ("Immettere solo valori in formato data: gg/mm/aaaa")
End If
End Sub
Private Sub Text_DataRichiamare_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If (IsDate(Text_DataRichiamare) = False And StrConv(Text_DataRichiamare.Value, vbUpperCase) <> "NR") And (Text_DataRichiamare <> "") Then
MsgBox ("Immettere solo valori in formato data: gg/mm/aaaa oppure ""NR"" se non c'è bisogno di richiamare")
End If
End Sub
Private Sub Text_Data_Ordine_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsDate(Text_Data_Ordine) = False And Text_Data_Ordine <> "" Then
MsgBox ("Immettere solo valori in formato data: gg/mm/aaaa")
End If
End Sub
Private Sub Text_chiamato_non_risp_BeforeUpdate(ByVal Cancel As MSForms.ReturnBoolean)
If IsDate(Text_chiamato_non_risp) = False And Text_chiamato_non_risp <> "" Then
MsgBox ("Immettere solo valori in formato data: gg/mm/aaaa")
End If
End Sub

Private Sub UserForm_Initialize()
Text_Cognome = Cells(ActiveCell.Row, Range("Col_Cognome").Column).Value
Text_Nome = Cells(ActiveCell.Row, Range("Col_Nome").Column).Value
Text_Indirizzo = Cells(ActiveCell.Row, Range("Col_Indirizzo").Column).Value
Text_CAP = Cells(ActiveCell.Row, Range("Col_CAP").Column).Value
Text_Città = Cells(ActiveCell.Row, Range("Col_Città").Column).Value
Text_PR = Cells(ActiveCell.Row, Range("Col_PR").Column).Value
Text_Tel = Cells(ActiveCell.Row, Range("Col_Tel").Column).Value
Text_Cel = Cells(ActiveCell.Row, Range("Col_Cel").Column).Value
Text_Email = Cells(ActiveCell.Row, Range("Col_e_mail").Column).Value
Text_ImportoPrev = Cells(ActiveCell.Row, Range("Col_Importo_preventivo").Column).Value
ComboBox_Art1 = Cells(ActiveCell.Row, Range("Col_Art1").Column).Value
ComboBox_Art1.RowSource = "Elenco_Articoli_interesse"
ComboBox_Art2 = Cells(ActiveCell.Row, Range("Col_Art2").Column).Value
ComboBox_Art2.RowSource = "Elenco_Articoli_interesse"
ComboBox_Art3 = Cells(ActiveCell.Row, Range("Col_Art3").Column).Value
ComboBox_Art3.RowSource = "Elenco_Articoli_interesse"
Text_chiamato_non_risp = Cells(ActiveCell.Row, Range("Col_chiamato_non_risp").Column).Value
Text_DataPrimoContatto = Cells(ActiveCell.Row, Range("Col_Data_primo_contatto").Column).Value

Text_DataRichiamare = Cells(ActiveCell.Row, Range("Col_Data_Richiamo").Column).Value
If Cells(ActiveCell.Row, Range("Col_cont_ultimo_cosa_abbiamo_detto_o_offerto").Column).Value <> "" Or Cells(ActiveCell.Row, Range("Col_cont_ultimo_Risposta_del_cliente").Column).Value <> "" Then
    Text_Storia = Cells(ActiveCell.Row, Range("Col_Data_ultimo_contatto").Column).Value & _
    vbCr & "   D: " & Cells(ActiveCell.Row, Range("Col_cont_ultimo_cosa_abbiamo_detto_o_offerto").Column).Value & _
    vbCr & "   R: " & Cells(ActiveCell.Row, Range("Col_cont_ultimo_Risposta_del_cliente").Column).Value & vbCr & vbCr
End If
For i = 1 To 10
If Cells(ActiveCell.Row, Range("Col_cont_" & i & "_cosa_abbiamo_detto_o_offerto").Column).Value <> "" Or Cells(ActiveCell.Row, Range("Col_cont_" & i & "_Risposta_del_cliente").Column).Value <> "" Then
    Text_Storia = Text_Storia & Cells(ActiveCell.Row, Range("Col_Data_" & i & "_contatto").Column).Value & _
    vbCr & "   D: " & Cells(ActiveCell.Row, Range("Col_cont_" & i & "_cosa_abbiamo_detto_o_offerto").Column).Value & _
    vbCr & "   R: " & Cells(ActiveCell.Row, Range("Col_cont_" & i & "_Risposta_del_cliente").Column).Value & vbCr & vbCr
End If
Next i
Text_Venditore_Preventivo = Cells(ActiveCell.Row, Range("Col_Venditore_di_riferimento").Column).Value
Text_Note = Cells(ActiveCell.Row, Range("Col_Note_Richieste").Column).Value
Text_Cliente_Non_Inter = Cells(ActiveCell.Row, Range("Col_Cliente_NON_più_interessato").Column).Value
Text_RichiestaEliminaz = Cells(ActiveCell.Row, Range("Col_Richiesta_eliminazione").Column).Value
Text_Num_Ordine = Cells(ActiveCell.Row, Range("Col_n_ordine").Column).Value
Text_Data_Ordine = Cells(ActiveCell.Row, Range("Col_Data_ordine").Column).Value
Text_Venditore_Ordine = Cells(ActiveCell.Row, Range("Col_ordine_venditore").Column).Value
Text_Importo_Ordine_PrezzoPieno = Cells(ActiveCell.Row, Range("Col_importo_ordine_prezzo_pieno").Column).Value
Text_Importo_Ordine_PrezzoApplicato = Cells(ActiveCell.Row, Range("Col_importo_ordine_prezzo_applicato").Column).Value
Text_Num_Preventivo = Cells(ActiveCell.Row, Range("Col_n_prev").Column).Value
ComboBox_Filiale = Cells(ActiveCell.Row, Range("Col_Filiale").Column).Value
ComboBox_Filiale.RowSource = "Elenco_sedi"

Text_Cognome.Enabled = Text_Num_Preventivo.Value = ""
Text_Nome.Enabled = Text_Num_Preventivo.Value = ""
Text_Indirizzo.Enabled = Text_Num_Preventivo.Value = ""
Text_CAP.Enabled = Text_Num_Preventivo.Value = ""
Text_Città.Enabled = Text_Num_Preventivo.Value = ""
Text_PR.Enabled = Text_Num_Preventivo.Value = ""
Text_Tel.Enabled = Text_Num_Preventivo.Value = ""
Text_Cel.Enabled = Text_Num_Preventivo.Value = ""
Text_Email.Enabled = Text_Num_Preventivo.Value = ""
Text_ImportoPrev.Enabled = Text_Num_Preventivo.Value = ""
ComboBox_Art1.Enabled = Text_Num_Preventivo.Value = ""
ComboBox_Art2.Enabled = Text_Num_Preventivo.Value = ""
ComboBox_Art3.Enabled = Text_Num_Preventivo.Value = ""
Text_DataPrimoContatto.Enabled = Text_Num_Preventivo.Value = ""
Text_DataRichiamare.Enabled = True
Text_DataUltimoContatto.Enabled = True
Text_Storia.Enabled = True
' text_storia enabled è true in quanto altrimeni non sarebbe possibile scorrere la finestra
' in ogni caso il valore interno non è modificabile in quanto ho settato la variabile "locked" = true
Text_cont_ultimo_Risposta_del_cliente.Enabled = True
Text_cont_ultimo_cosa_abbiamo_detto_o_offerto.Enabled = True
Text_Venditore_Preventivo.Enabled = Text_Num_Preventivo.Value = ""
Text_Note.Enabled = True
Text_Cliente_Non_Inter.Enabled = True
Text_RichiestaEliminaz.Enabled = True
Text_Num_Ordine.Enabled = True
Text_Data_Ordine.Enabled = True
Text_Venditore_Ordine.Enabled = True
Text_Importo_Ordine_PrezzoPieno.Enabled = True
Text_Importo_Ordine_PrezzoApplicato.Enabled = True
Text_Num_Preventivo.Enabled = False
ComboBox_Filiale.Enabled = Text_Num_Preventivo.Value = ""
End Sub

Sub Fissa_i_Valori_nelle_celle_modificabili()
'sono le celle che si possono modificare ogni volta che uno vuole
If Text_chiamato_non_risp <> "" Then
    Cells(ActiveCell.Row, Range("Col_chiamato_non_risp").Column).FormulaR1C1 = DateSerial(Year(Text_chiamato_non_risp), Month(Text_chiamato_non_risp), Day(Text_chiamato_non_risp))
    Else
    Cells(ActiveCell.Row, Range("Col_chiamato_non_risp").Column).FormulaR1C1 = Text_chiamato_non_risp
End If
If Text_DataRichiamare <> "" Then
    If StrConv(Text_DataRichiamare.Value, vbUpperCase) = "NR" Then
        Cells(ActiveCell.Row, Range("Col_Data_Richiamo").Column).FormulaR1C1 = "NR"
        Else
        Cells(ActiveCell.Row, Range("Col_Data_Richiamo").Column).FormulaR1C1 = DateSerial(Year(Text_DataRichiamare), Month(Text_DataRichiamare), Day(Text_DataRichiamare))
    End If
    Else
    Cells(ActiveCell.Row, Range("Col_Data_Richiamo").Column).FormulaR1C1 = Text_DataRichiamare
End If
'ora procedo a scalare i vari contatti. L'ultima cosa Detto/Risposta viene scritta nelle Celle di Excel "ultimo Contato".
'Però prima a scalare ricopio l'ultimo contatto nel contatto 1 che scala nel contatto 2 etc. etc.
'la procedura si attiva solo se è presente un qualche valore nelle caselle di testo della finestra di dialogo
' "Text_cont_ultimo_cosa_abbiamo_detto_o_offerto" oppure "Text_cont_ultimo_Risposta_del_cliente".
' ATTENZIONE per far partire la procedura Non mi interessa controllare i valori nelle celle del foglio Excel ma solo quelle nella finestra di dialogo
If Text_cont_ultimo_Risposta_del_cliente <> "" Or Text_cont_ultimo_cosa_abbiamo_detto_o_offerto <> "" Then
    For i = 9 To 1 Step -1
    Cells(ActiveCell.Row, Range("Col_Data_" & i + 1 & "_contatto").Column).FormulaR1C1 = Cells(ActiveCell.Row, Range("Col_Data_" & i & "_contatto").Column).Value
    Cells(ActiveCell.Row, Range("Col_cont_" & i + 1 & "_cosa_abbiamo_detto_o_offerto").Column).FormulaR1C1 = Cells(ActiveCell.Row, Range("Col_cont_" & i & "_cosa_abbiamo_detto_o_offerto").Column).Value
    Cells(ActiveCell.Row, Range("Col_cont_" & i + 1 & "_Risposta_del_cliente").Column).FormulaR1C1 = Cells(ActiveCell.Row, Range("Col_cont_" & i & "_Risposta_del_cliente").Column).Value
    Next i
    Cells(ActiveCell.Row, Range("Col_Data_1_contatto").Column).FormulaR1C1 = Cells(ActiveCell.Row, Range("Col_Data_ultimo_contatto").Column).Value
    Cells(ActiveCell.Row, Range("Col_cont_1_cosa_abbiamo_detto_o_offerto").Column).FormulaR1C1 = Cells(ActiveCell.Row, Range("Col_cont_ultimo_cosa_abbiamo_detto_o_offerto").Column).Value
    Cells(ActiveCell.Row, Range("Col_cont_1_Risposta_del_cliente").Column).FormulaR1C1 = Cells(ActiveCell.Row, Range("Col_cont_ultimo_Risposta_del_cliente").Column).Value

    If Text_DataUltimoContatto <> "" Then
        Cells(ActiveCell.Row, Range("Col_Data_ultimo_contatto").Column).FormulaR1C1 = DateSerial(Year(Text_DataUltimoContatto), Month(Text_DataUltimoContatto), Day(Text_DataUltimoContatto))
    End If
    Cells(ActiveCell.Row, Range("Col_cont_ultimo_cosa_abbiamo_detto_o_offerto").Column).FormulaR1C1 = Text_cont_ultimo_cosa_abbiamo_detto_o_offerto
    Cells(ActiveCell.Row, Range("Col_cont_ultimo_Risposta_del_cliente").Column).FormulaR1C1 = Text_cont_ultimo_Risposta_del_cliente
End If

Cells(ActiveCell.Row, Range("Col_Note_Richieste").Column).FormulaR1C1 = Text_Note
Cells(ActiveCell.Row, Range("Col_Cliente_NON_più_interessato").Column).FormulaR1C1 = Text_Cliente_Non_Inter
Cells(ActiveCell.Row, Range("Col_Richiesta_eliminazione").Column).FormulaR1C1 = Text_RichiestaEliminaz
Cells(ActiveCell.Row, Range("Col_n_ordine").Column).FormulaR1C1 = Text_Num_Ordine.Value
If Text_Data_Ordine <> "" Then
    Cells(ActiveCell.Row, Range("Col_Data_ordine").Column).FormulaR1C1 = DateSerial(Year(Text_Data_Ordine), Month(Text_Data_Ordine), Day(Text_Data_Ordine))
    Else
    Cells(ActiveCell.Row, Range("Col_Data_ordine").Column).FormulaR1C1 = Text_Data_Ordine
End If
Cells(ActiveCell.Row, Range("Col_ordine_venditore").Column).FormulaR1C1 = Text_Venditore_Ordine
Cells(ActiveCell.Row, Range("Col_importo_ordine_prezzo_pieno").Column).FormulaR1C1 = Text_Importo_Ordine_PrezzoPieno.Value
Cells(ActiveCell.Row, Range("Col_importo_ordine_prezzo_applicato").Column).FormulaR1C1 = Text_Importo_Ordine_PrezzoApplicato.Value

End Sub

Sub Fissa_i_valori_nelle_celle_NON_modificabili()
'sono le celle che si possono creare solo quando si fa un vuovo preventivo
Cells(ActiveCell.Row, Range("Col_Cognome").Column).FormulaR1C1 = Text_Cognome
Cells(ActiveCell.Row, Range("Col_Nome").Column).FormulaR1C1 = Text_Nome
Cells(ActiveCell.Row, Range("Col_Indirizzo").Column).FormulaR1C1 = Text_Indirizzo
Cells(ActiveCell.Row, Range("Col_CAP").Column).FormulaR1C1 = Text_CAP
Cells(ActiveCell.Row, Range("Col_Città").Column).FormulaR1C1 = Text_Città
Cells(ActiveCell.Row, Range("Col_PR").Column).FormulaR1C1 = Text_PR
Cells(ActiveCell.Row, Range("Col_Tel").Column).FormulaR1C1 = Text_Tel
Cells(ActiveCell.Row, Range("Col_Cel").Column).FormulaR1C1 = Text_Cel
Cells(ActiveCell.Row, Range("Col_e_mail").Column).FormulaR1C1 = Text_Email
Cells(ActiveCell.Row, Range("Col_Importo_preventivo").Column).FormulaR1C1 = Text_ImportoPrev.Value
Cells(ActiveCell.Row, Range("Col_Art1").Column).FormulaR1C1 = ComboBox_Art1.Value
Cells(ActiveCell.Row, Range("Col_Art2").Column).FormulaR1C1 = ComboBox_Art2.Value
Cells(ActiveCell.Row, Range("Col_Art3").Column).FormulaR1C1 = ComboBox_Art3.Value
If Text_DataPrimoContatto <> "" Then
    Cells(ActiveCell.Row, Range("Col_Data_primo_contatto").Column).FormulaR1C1 = DateSerial(Year(Text_DataPrimoContatto), Month(Text_DataPrimoContatto), Day(Text_DataPrimoContatto))
    Else
    Cells(ActiveCell.Row, Range("Col_Data_primo_contatto").Column).FormulaR1C1 = Text_DataPrimoContatto
End If
Cells(ActiveCell.Row, Range("Col_Venditore_di_riferimento").Column).FormulaR1C1 = Text_Venditore_Preventivo
Cells(ActiveCell.Row, Range("Col_n_prev").Column).FormulaR1C1 = Text_Num_Preventivo.Value
Cells(ActiveCell.Row, Range("Col_Filiale").Column).FormulaR1C1 = ComboBox_Filiale.Value
End Sub
