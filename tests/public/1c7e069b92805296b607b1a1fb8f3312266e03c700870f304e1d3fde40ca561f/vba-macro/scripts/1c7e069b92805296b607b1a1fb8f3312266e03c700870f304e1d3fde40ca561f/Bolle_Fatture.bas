Attribute VB_Name = "Bolle_Fatture"
Sub Modalità_Stampa_bolle_normale()
    ActiveSheet.Shapes.Range(Array("Rett_Up", "Rett_Up2", "Rett_Up3", "Rett_Middle1", "Rett_Down")).Select
    With Selection
    
     'Rettangoli trasparenti
     .ShapeRange.Fill.Visible = msoFalse
     
     'Porta in secondo piano
     .ShapeRange.ZOrder msoSendToBack
     
     ' colorazione del testo bianca
     .Font.ColorIndex = 2
     
     ' rendi l'oggetto NON stampabile
     .PrintObject = False
     
    End With
    Range("A6").Select
End Sub
    
Sub Modalità_Stampa_bolle_Bozza()

    ActiveSheet.Shapes.Range(Array("Rett_Up", "Rett_Up2", "Rett_Up3", "Rett_Middle1", "Rett_Down")).Select
    With Selection
    
     'Rettangoli bianchi e solidi
     .ShapeRange.Fill.Visible = msoTrue
     .ShapeRange.Fill.Solid
     .ShapeRange.Fill.ForeColor.SchemeColor = 9
     
     'Porta in primo piano
     .ShapeRange.ZOrder msoBringToFront
     
     ' colorazione del testo automatica
     .Font.ColorIndex = xlAutomatic
     
     ' rendi l'oggetto stampabile
     .PrintObject = True
     
    End With
    Range("A6").Select
End Sub
Sub Inserisce_Scritta_Trasp_Porto_Ass()
' macro lanciata da pulsante nel modello Fatture per rivenditori come SC-TWO
' Inserisce la Scritta Trasp. nome cliente Porto Ass.
' descrizione del codice TRAPORTO nelle fatture ai rivenditori

'
    If Range("A" & Selection.Row) = "TRASPORTO" Then
    Range("J" & Selection.Row).Select
'   ActiveCell.Offset(0, 2).Range("A1").Select
    ActiveCell.FormulaR1C1 = "=""Trasp. ""&RC[-8]&"" Porto Ass."""
    Selection.Copy
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    Range("L" & Selection.Row).Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "0"
    End If
    
End Sub
    Sub Compilazione_Fattura_Default()

    Range("Note_sull_IVA").FormulaR1C1 = "NON IMPONIBILE IVA CESSIONE INTRACOMUNITARIA ART. 41 D.L. 331/93"
    Range("Causale").FormulaR1C1 = "Vendita"
    
    If Range("J48") <> "contributo CONAI assolto ove dovuto" Then
        MsgBox ("è stato modificato il numero di righe standard nella fattura, la macro verrà quindi interrotta, procedere manualmente")
        Exit Sub
    Else
    
        ' tipo pagamento Bonifico
        Range("J91").FormulaR1C1 = True
    
' seguente passaggio lo metto per ultimo in quanto settare il Flag_Bo attiva un'altra macro che interrompe questa
        Range("Flag_Ro1").FormulaR1C1 = True
    End If
End Sub
Sub Compilazione_Bolla_Default()


    Range("Note_sull_IVA").FormulaR1C1 = "NON IMPONIBILE IVA CESSIONE INTRACOMUNITARIA ART. 41 D.L. 331/93"
    Range("Causale").FormulaR1C1 = "Vendita"
    
    If Range("J48") <> "contributo CONAI assolto ove dovuto" Then
        MsgBox ("è stato modificato il numero di righe standard nella fattura, la macro verrà quindi interrotta, procedere manualmente")
        Exit Sub
    Else
        ' tipo pagamento Bonifico
        Range("J90").FormulaR1C1 = True
    
        ' segue fattura
        Range("Check_Box_Segue_Fattura").FormulaR1C1 = True
    End If
    Range("Flag_Vettore").FormulaR1C1 = True
    Range("Flag_DDT").FormulaR1C1 = True
    Range("Flag_Porto").FormulaR1C1 = "ASSEGNATO"
' seguente passaggio lo metto per ultimo in quanto settare il Flag_Bo attiva un'altra macro che interromep questa
    Range("Flag_Bo").FormulaR1C1 = True
End Sub
Sub Compilazione_Bolla_Amazon_Default()

    
    If Range("J48") <> "contributo CONAI assolto ove dovuto" Then
        MsgBox ("è stato modificato il numero di righe standard nella fattura, la macro verrà quindi interrotta, procedere manualmente")
        Exit Sub
    End If
    
    If MsgBox("Sei Sicuro di voler inserire in automatico i dati per DDT clienti Amazon ?", vbYesNoCancel) <> vbYes Then
        Exit Sub
    End If
    
    ' controllo che in Annotazioni ci sia un valore che le prime tre cifre sono numeriche (che quindi indica un probabile ordine Amazon)
    If IsNumeric(Left(Range("Annotazioni"), 3)) = False Then
        If MsgBox("non sembra che questo sia un cliente di Amazon. Sei davvero sicuro di voler inserire in automatico i dati per DDT clienti Amazon ?", vbYesNoCancel) <> vbYes Then
            Exit Sub
        End If
    End If
    

    ' Sc. Fisc
    Range("Check_Box_Fattura_o_Scontrino").FormulaR1C1 = 2
    Range("Check_Box_Segue_Fattura").FormulaR1C1 = False
    
    ' pulsante tipo pagamento Amazon
    Range("J93").FormulaR1C1 = True
    ' Numero di Scontrino = Numero ordine Amazon
    Range("A72").FormulaR1C1 = Range("Annotazioni")
    ' Peso
    Range("Peso_Kg").FormulaR1C1 = Range("Peso_Calcolato")
    ' Volume
    Range("Volume_m3").FormulaR1C1 = Range("Volume_Calcolato")
    ' Causale "Vendita"
    Range("Causale").FormulaR1C1 = "Vendita"
    ' Sede Emissione
    Range("A69").FormulaR1C1 = "Amz Ord."
    ' tipologia pagament "Amazon"
    Range("A81").FormulaR1C1 = "Amazon"
    ' Data Scontrino = Data DDT
    Range("A75").FormulaR1C1 = Range("Data")
    ' pulsante Vettore
    Range("Flag_Vettore").FormulaR1C1 = True
    ' pulsante Filiale - Cliente
    Range("Flag_DDT").FormulaR1C1 = True
    ' tipo di Porto = Franco
    Range("Flag_Porto").FormulaR1C1 = "FRANCO"
    ' seguente passaggio lo metto per ultimo in quanto settare il Flag_Bo attiva un'altra macro che interrompe questa
    Range("Flag_Bo").FormulaR1C1 = True
    Range("A28").Select
    Application.Run Range("Personal.xls!Inserisci_Contrassegno")
    Range("A26").Select
    
End Sub
Sub Copia_Data_Forzata_nella_cella_Data_nelle_Fatture_Bolle()
If IsDate(Range("Data_Forzata")) Then
    Range("Data_Forzata").Copy
    Range("Data").PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks:=False, Transpose:=False
    Range("N_Progress").FormulaR1C1 = ""
    Application.CutCopyMode = False
Else
    MsgBox ("il valore immesso non è una Data valida")
End If
End Sub
Sub Inserisci_Origine_Merce()
    Dim myRangeSelezione As Range
    Dim myRangeCellaAttuale As Range
    Dim CellaCodice As Range
    Dim NumeroAree As Variant
    Dim NumColonne_Spostamento_per_Colonnna_Codice As Variant

    
    Set myRangeSelezione = Selection
    ColonnaAttuale = Selection.Column
' considero che la colonna dei codici è la prima colonna
    NumColonne_Spostamento_per_Colonnna_Codice = -ColonnaAttuale + 1
    NumeroAree = myRangeSelezione.Areas.Count
    For i = 1 To NumeroAree
        NumCelleNellArea = myRangeSelezione.Areas(i).Count
        For ii = 1 To NumCelleNellArea
            Set myRangeCellaAttuale = myRangeSelezione.Areas(i).Rows(ii)
            Set CellaCodice = myRangeSelezione.Areas(i).Rows(ii).Offset(0, NumColonne_Spostamento_per_Colonnna_Codice)
            If Left(CellaCodice, 6) = "CINTAT" Then
                myRangeCellaAttuale = "CN"
            ElseIf Left(CellaCodice, 6) = "CINZOR" Then
                myRangeCellaAttuale = "CN"
            
            ElseIf Left(CellaCodice, 6) = "LINMAG" Then
                myRangeCellaAttuale = "TW"
            ElseIf Left(CellaCodice, 6) = "LINERG" Then
                myRangeCellaAttuale = "TW"
            ElseIf Left(CellaCodice, 3) = "YAT" Then
                myRangeCellaAttuale = "VN"
                
            ElseIf Left(CellaCodice, 4) = "PFUT" Then
                myRangeCellaAttuale = "PL"
            ElseIf Left(CellaCodice, 4) = "EFUT" Then
                myRangeCellaAttuale = "PL"
            ElseIf Left(CellaCodice, 6) = "SEGSAC" Then
                myRangeCellaAttuale = "PL"
            ElseIf Left(CellaCodice, 6) = "NIPBIL" Then
                myRangeCellaAttuale = "PL"
            ElseIf Left(CellaCodice, 6) = "NIPIDE" Then
                myRangeCellaAttuale = "PL"
            ElseIf Left(CellaCodice, 6) = "NIPLUX" Then
                myRangeCellaAttuale = "PL"
            ElseIf Left(CellaCodice, 6) = "NIPCUS" Then
                myRangeCellaAttuale = "PL"
            ElseIf Left(CellaCodice, 6) = "NIPFUT" Then
                myRangeCellaAttuale = "PL"
            ElseIf Left(CellaCodice, 6) = "NIPFOD" Then
                myRangeCellaAttuale = "PL"
            ElseIf Left(CellaCodice, 4) = "MILB" Then
                myRangeCellaAttuale = "PL"
                
            ElseIf Left(CellaCodice, 6) = "NIPSLA" Then
                myRangeCellaAttuale = "IT"
            ElseIf Left(CellaCodice, 4) = "EAUR" Then
                myRangeCellaAttuale = "IT"
            ElseIf Left(CellaCodice, 7) = "YUMTEST" Then
                myRangeCellaAttuale = "IT"
            ElseIf Left(CellaCodice, 7) = "AURTEST" Then
                myRangeCellaAttuale = "IT"
            ElseIf Left(CellaCodice, 3) = "BOX" Then
                myRangeCellaAttuale = "IT"
            ElseIf Left(CellaCodice, 6) = "POZLEG" Then
                myRangeCellaAttuale = "IT"
            ElseIf Left(CellaCodice, 6) = "NIPSIR" Then
                myRangeCellaAttuale = "IT"
            ElseIf Left(CellaCodice, 6) = "CINBAS" Then
                myRangeCellaAttuale = "IT"
            ElseIf Left(CellaCodice, 6) = "CILCOT" Then
                myRangeCellaAttuale = "IT"
            ElseIf Left(CellaCodice, 6) = "CINROM" Then
                myRangeCellaAttuale = "IT"
            ElseIf Left(CellaCodice, 6) = "PETNOK" Then
                myRangeCellaAttuale = "IT"
            ElseIf Left(CellaCodice, 6) = "NIPNOK" Then
                myRangeCellaAttuale = "IT"
            ElseIf Left(CellaCodice, 6) = "ECOTOK" Then
                myRangeCellaAttuale = "IT"
            ElseIf Left(CellaCodice, 4) = "COMO" Then
                myRangeCellaAttuale = "IT"
            ElseIf Left(CellaCodice, 6) = "CASCOM" Then
                myRangeCellaAttuale = "IT"
            ElseIf Left(CellaCodice, 6) = "COMCOM" Then
                myRangeCellaAttuale = "IT"
            ElseIf Left(CellaCodice, 7) = "TESTCOM" Then
                myRangeCellaAttuale = "IT"
            ElseIf Left(CellaCodice, 6) = "NIPTOK" Then
                myRangeCellaAttuale = "IT"
            ElseIf Left(CellaCodice, 6) = "CINTOK" Then
                myRangeCellaAttuale = "IT"
            ElseIf Left(CellaCodice, 8) = "CINEKTOK" Then
                myRangeCellaAttuale = "IT"
            ElseIf Left(CellaCodice, 6) = "TOKCOM" Then
                myRangeCellaAttuale = "IT"
            ElseIf Left(CellaCodice, 6) = "COMISO" Then
                myRangeCellaAttuale = "IT"
            ElseIf Left(CellaCodice, 4) = "TOKI" Then
                myRangeCellaAttuale = "IT"
            ElseIf Left(CellaCodice, 6) = "TOKSOS" Then
                myRangeCellaAttuale = "IT"
            ElseIf Left(CellaCodice, 6) = "TOKTES" Then
                myRangeCellaAttuale = "IT"
            ElseIf Left(CellaCodice, 4) = "KIBO" Then
                myRangeCellaAttuale = "IT"
                
            ElseIf Left(CellaCodice, 6) = "POZPIS" Then
                myRangeCellaAttuale = "DE"
            End If
        Next
    Next
End Sub

Sub Formatta_Sformatta_celle_descrizione_con_doppia_Altezza_ed_A_Capo()
' macro fatta il 24/05/2024
' nella bolla/fattura formatto o sformatto le celle della descrizione nelle righe selezionate
' con a capo e altezza adeguata
Application.ScreenUpdating = False
Dim cella As Range
Dim Flag_foglio_protetto As Boolean
Dim Flag_Wraptext As Boolean
Dim Colonna_Descrizione As Integer
Colonna_Descrizione = Range("[Macro.xls]Macro1!Col_M_Fatt")
Dim Colonna_Ricopio_Valori As Integer
Colonna_Ricopio_Valori = 131
Dim AltezzaIdealeRiga As Double
AltezzaIdealeRiga = 12.75

Dim Numero_Riga_Inizio_Prodotti As Integer
Numero_Riga_Inizio_Prodotti = Range("Numero_Riga_Inizio_Elenco")
Dim Numero_Riga_Fine_Prodotti As Integer
Numero_Riga_Fine_Prodotti = Range("Numero_Riga_Fine_Elenco")
AltezzaTotaleRigheIdeale = 446.25
    
Flag_foglio_protetto = Application.ActiveSheet.ProtectContents
If Flag_foglio_protetto Then
    Application.Run Range("Macro.xls!Sproteggi_Foglio")
End If
Set rangedescrizioni = Selection.Offset(0, Colonna_Descrizione - Selection.Column).Rows

For Each cella In rangedescrizioni 'salterò  le righe eventualmente selezionate sopra e sotto l'area dei prodotti
    If cella.Row < Numero_Riga_Inizio_Prodotti Then GoTo ProssimoIterazione ' salto al ciclo successivo
    If cella.Row > Numero_Riga_Fine_Prodotti Then GoTo ProssimoIterazione ' salto al ciclo successivo
    Altezza_Riga = cella.RowHeight
    Flag_Wraptext = cella.WrapText

    ' ora controllo la formattazione della cella della descrizione
    ' se è con testo a capo "wraptext" allora lo tolgo e rimetto altezza standard
    ' viceversa se non è "wraptext lo attivo
    If Flag_Wraptext = False Then
        Cells(cella.Row, Colonna_Descrizione).WrapText = True
        ' per far si che la riga della descrizione si adatta in altezza siccome è una cella unita non posso usare il metodo autofit
        ' quindi copio il valore della cella temporaneamente nella colonna AB di modo che l'altezza della riga si aggiusta correttamente
        Cells(cella.Row, Colonna_Ricopio_Valori) = Cells(cella.Row, Colonna_Descrizione).Value
        Altezza_Riga_Nuova = cella.RowHeight
        Rows(cella.Row).RowHeight = Altezza_Riga_Nuova
        ' ora che non serve più cancello la cella nella colonna AB
        Cells(cella.Row, Colonna_Ricopio_Valori).ClearContents
    Else
        Cells(cella.Row, Colonna_Descrizione).WrapText = False
        Rows(cella.Row).AutoFit
    End If
ProssimoIterazione:
Next

If Flag_foglio_protetto Then
    Application.Run Range("Macro.xls!Proteggi_Foglio")
End If
AltezzaTotaleRigheAttuale = WorksheetFunction.Sum(Range("A" & Numero_Riga_Inizio_Prodotti & ":" & "A" & Numero_Riga_Fine_Prodotti).Height) ' Somma le altezze delle celle
Num_Righe_da_Eliminare = ((AltezzaTotaleRigheAttuale - AltezzaTotaleRigheIdeale) / AltezzaIdealeRiga)

If Num_Righe_da_Eliminare <> Int(Num_Righe_da_Eliminare) Then ' Controlla se il numero è decimale non intero
    ' se non è un intero allor alo arrotondo
    Num_Righe_da_Eliminare = Round(Num_Righe_da_Eliminare + 0.5, 0)
End If
If Num_Righe_da_Eliminare > 0 Then
    MsgBox ("Se possibile eliminare " & Num_Righe_da_Eliminare & " righe dal documento")
ElseIf Num_Righe_da_Eliminare < 0 Then
    MsgBox ("Se possibile aggiungere " & -Num_Righe_da_Eliminare & " righe al documento")
End If

End Sub


Sub VerificaDati(Sigla As String)
'questa sub viene lanciata dai vari pulsanti di selezione filiale presenti nelle Bolle e DDT
'bisogna passargli la "Sigla" del pulsante cliccato

    Dim Cella_Anagrafica As String
    Dim Tipo_File As String
    Dim Luogo_CC As String
    Dim Flag_Rivenditore As Boolean
    'Stop
    ' Leggi i valori delle celle con i nomi definiti
    Cella_Anagrafica = Range("Codice_Cliente").Value
    Tipo_File = UCase(Range("Tipo_File").Value)
    Flag_Rivenditore = Range("Flag_Rivenditore").Value
    
    ' Determina Luogo_CC
    If UCase(Left(Cella_Anagrafica, 2)) = "CC" Then
        Luogo_CC = UCase(Mid(Cella_Anagrafica, 3, 2))
    Else
        Luogo_CC = UCase(Cella_Anagrafica)
    End If

    If Sigla = "Pa1" Then
        If Luogo_CC = "PA" Or Luogo_CC = "PARIGI" Or Luogo_CC = "PARIS" Then  'VANNO SCRITTI IN MAIUSCOLO
            ' Tutto OK
        Else
            ' Non tutto OK, imposta falso in Flag_Pa1
            Range("Flag_Pa1").Value = False
        End If
    End If

    If Sigla = "Pd1" Then
        If Luogo_CC = "P1" Or Luogo_CC = "PADOVA" Then   'VANNO SCRITTI IN MAIUSCOLO
            ' Tutto OK
        Else
            ' Non tutto OK, imposta falso in Flag_Pa1
            Range("Flag_Pd1").Value = False
        End If
    End If
    
    If Sigla = "To1" Then
        If Luogo_CC = "T1" Or Luogo_CC = "TORINO" Then   'VANNO SCRITTI IN MAIUSCOLO
            ' Tutto OK
        Else
            ' Non tutto OK, imposta falso in Flag_Pa1
            Range("Flag_To1").Value = False
        End If
    End If
    
    If Sigla = "Ro2" Then
        If Luogo_CC = "R2" Or Luogo_CC = "ROMA" Then   'VANNO SCRITTI IN MAIUSCOLO
            ' Tutto OK
        Else
            ' Non tutto OK, imposta falso in Flag_Pa1
            Range("Flag_Ro2").Value = False
        End If
    End If

    If Sigla = "Mi1" Then
        If Luogo_CC = "M1" Or Luogo_CC = "MILANO" Then   'VANNO SCRITTI IN MAIUSCOLO
            ' Tutto OK
        Else
            ' Non tutto OK, imposta falso in Flag_Pa1
            Range("Flag_Mi1").Value = False
        End If
    End If
    
    If Sigla = "Mi2" Then
        If Luogo_CC = "M2" Then   'VANNO SCRITTI IN MAIUSCOLO
            ' Tutto OK
        Else
            ' Non tutto OK, imposta falso in Flag_Pa1
            Range("Flag_Mi2").Value = False
        End If
    End If
    
    If Sigla = "Fi1" Then
        If Luogo_CC = "R1" Then   'VANNO SCRITTI IN MAIUSCOLO
            ' Tutto OK
        Else
            ' Non tutto OK, imposta falso in Flag_Pa1
            Range("Flag_Fi1").Value = False
        End If
    End If
    
    If Sigla = "Ro1" Then
        If Luogo_CC = "V1" Or Flag_Rivenditore = True Then   'VANNO SCRITTI IN MAIUSCOLO
            ' Tutto OK
        Else
            ' Non tutto OK, imposta falso in Flag_Pa1
            Range("Flag_Ro1").Value = False
        End If
    End If

    If Sigla = "Bo1" Then
        If (Left(Tipo_File, 4) = "FATT" Or Left(Tipo_File, 4) = "NOTA") And (Luogo_CC = "B1" Or Luogo_CC = "BOLOGNA") Then 'VANNO SCRITTI IN MAIUSCOLO
            ' Tutto OK
        ElseIf Left(Tipo_File, 5) = "BOLLA" Then
            ' Tutto OK
        Else
            ' Non tutto OK, imposta falso in Flag_Pa1
            Range("Flag_Bo").Value = False
        End If
    End If

    If Sigla = "Tn1" Then
        If Luogo_CC = "TN" Then   'VANNO SCRITTI IN MAIUSCOLO
            ' Tutto OK
        Else
            ' Non tutto OK, imposta falso in Flag_Pa1
            Range("Flag_Tn1").Value = False
        End If
    End If
    
End Sub

Public Sub Controllo_check_Box_MarcaDaBollo(CheckBox As Object)
'questa sub viene richiamata dall macro che controlla il clic sul checkbox Marca da Bollo presente nelle fatture
' ho esternalizzato il controllo del click su personal.xls di modo da poterlo modificare una sola volta senza doverlo fare per ogni modello di fattura
' a questa sub gli viene passato l'oggetto checkbox marca da bollo
Dim Natura As String
Natura = Range("Note_sull_IVA")
'verifico che la natura della fattura sia compatibile con la marca da bollo
'L’argomento vbTextCompare rende la ricerca case-insensitive, così “art. 15”, “ART. 15”, “Art. 15” sono equivalenti.

If InStr(1, Natura, "Art. 15", vbTextCompare) > 0 _
 Or InStr(1, Natura, "Art. da 7", vbTextCompare) > 0 _
 Or InStr(1, Natura, "Art. 2 c", vbTextCompare) > 0 _
 Or InStr(1, Natura, "Art. 10", vbTextCompare) > 0 Then
    If CheckBox.Value = True Or CheckBox.Value > 0 Then
        Range("Flag_MarcaDaBollo") = 2#
        CheckBox.PrintObject = True
        CheckBox.Caption = "Marca da Bollo "
    Else
        Range("Flag_MarcaDaBollo") = 0
        CheckBox.Caption = "spuntare se c'è da applicare la Marca da Bollo"
        CheckBox.PrintObject = False
    End If
ElseIf CheckBox.Value = True Or CheckBox.Value > 0 Then
    MsgBox ("La Natura della fattura non è compatibile con la Marca da Bollo")
    CheckBox.Value = 0
    Range("Flag_MarcaDaBollo") = 0
    CheckBox.Caption = "spuntare se c'è da applicare la Marca da Bollo"
    CheckBox.PrintObject = False
End If
Range("Flag_MarcaDaBollo").Select


End Sub
