Attribute VB_Name = "Macro_per_Scatolatrice"
Sub Scatolatrice_Macro_Principale()
    If MsgBox("Sei Sicuro di voler creare il file per la Scatolatrice ", vbYesNoCancel) <> vbYes Then
    Exit Sub
    End If
    Scatolatrice_Controllo_file_Armadi_Non_Sia_sola_lettura
    Scatolatrice_Controllo_accesso_Directory_dove_salvare_file_lotti
    Scatolatrice_Macro_che_sistema_i_valori_nelle_celle_da_Esportare
    Scatolatrice_Macro_che_crea_file_txt
    Range("A1").Select
End Sub
Sub Scatolatrice_Macro_che_crea_file_txt()
'
' questa macro parte dal foglio Ordini Imballaggio e crea un file txt per la scatolatrice
' copio il foglio in un altro foglio
' elimino le righe in cui c'è una data di invio a produzione e quelle in cui non c'è la "S"
' in pratica devono rimanere le righe con la "S" e la data vuota
' elimino la riga "1" e le altre colonne non necessarie
' salvo il file in formato txt csv
' chiudo il file senza salvare
' torno al foglio degli Imballaggi, metto una data di produzione in ogni cella con la "S" che ha un codice scatola e che non abbia già una data di produzione
' Salvo Armadi.xls

    Dim DaProdurre As Range
    Dim RigadiPartenza As Range
    Dim cella As Range
    Dim Flag_è_stata_eliminata_una_Riga As String
    Dim MyDate
    MyDate = Date
    ActiveCell.SpecialCells(xlLastCell).Select
'   controllo che l'ultima cella non sia la prima riga, in tal caso significa che non ci sono righe di scatole
    If Selection.Row = 1 Then
        Exit Sub
    End If
    Sheets("Ordini_Imballaggio").Copy
    Set DaProdurre = Range("X2:X" & Selection.Row)
'   elimino le righe in cui c'è una data di invio a produzione e quelle in cui non c'è la "S"
'   siccome dopo aver eliminato una riga il ciclo "For Each" sballa allora faccio ripartire tutto d'accapo
'   per tale motivo ho creato questo ciclo "Do" che si basa sul flag se è stata eliminata una riga
    Do
        Flag_è_stata_eliminata_una_Riga = "NO"
        For Each cella In DaProdurre
        Set RigadiPartenza = cella.EntireRow
        If RigadiPartenza.Range("X1") <> "S" Or RigadiPartenza.Range("Y1") <> "" Then
            RigadiPartenza.Delete Shift:=xlUp
            Flag_è_stata_eliminata_una_Riga = "YES"
            Exit For
        End If
        Next
'   se a forza di eliminare il foglio si svuota la variabile DaProdurre non ha più un oggetto e quindi da' errore
'   quindi attivo per evitare l'arresto anomalo della macro attivo un "on Erro GOTO"
'   in realtà questo controllo non dovrebbe attivarsi in quanto a monte nella Sub precedente ho fatto una preverifica che se non ci
'   sono scatole da produrre la macro si ferma, ma "..non si sa mai.."
    On Error GoTo Cosa_Fare_Se_Non_Ci_Sono_Scatole
    Loop While Flag_è_stata_eliminata_una_Riga = "YES"
'   ora disattivo la gestione degli errori
    On Error GoTo 0
   
'   ora passo ad eliminare tutte le altre riche e colonne inutili
    Columns("X:IU").Delete Shift:=xlToLeft
    Columns("A:C").Delete Shift:=xlToLeft
    Rows("1:1").Delete Shift:=xlUp
    Call Salva_in_formato_testo_con_separatore_a_scelta(";", "lotti.txt", "\\master\root_master\Document\scatolatrice\")
    ' ActiveWorkbook.SaveAs Filename:="\\master\root_master\Document\scatolatrice\lotti.txt", FileFormat:=xlCSV, CreateBackup:=False
    ActiveWindow.Close SaveChanges:=False
    Windows("Armadi.xls").Activate
    Sheets("Ordini_Imballaggio").Select
   
' metto una data di produzione in ogni cella con la "S" che ha un codice scatola e che non abbia già una data di produzione
    ActiveCell.SpecialCells(xlLastCell).Select
    Set DaProdurre = Range("X2:X" & Selection.Row)
    For Each cella In DaProdurre
    Set RigadiPartenza = cella.EntireRow
    If RigadiPartenza.Range("X1") = "S" And RigadiPartenza.Range("Y1") = "" And RigadiPartenza.Range("D1") <> "" Then
        RigadiPartenza.Range("Y1") = MyDate
' oppure si può anche scrivere:       cella.Offset(0, 1).Range("A1").FormulaR1C1 = MyDate
    End If
    Next
'   Salvo Armadi.xls
    ActiveWorkbook.Save
    Range("A2").Select
    Exit Sub
    
Cosa_Fare_Se_Non_Ci_Sono_Scatole:
    ActiveWindow.Close SaveChanges:=False
    Windows("Armadi.xls").Activate
    Sheets("Ordini_Imballaggio").Select
End Sub
Sub Scatolatrice_Macro_che_sistema_i_valori_nelle_celle_da_Esportare()
'
' per ogni riga con "S" e nessuna data di inviato a produzione
' controllo che ci sia un codice scatola altrimenti mi fermo ed avviso
' viceversa metto i quantitativi e valori di default nelle celle opportune
    Dim DaProdurre As Range
    Dim RigadiPartenza As Range
    Dim cella As Range
    Dim Flag_che_almeno_una_Scatola_è_da_Produrre As String
    Flag_che_almeno_una_Scatola_è_da_Produrre = "No"
    ActiveCell.SpecialCells(xlLastCell).Select
    Set DaProdurre = Range("X2:X" & Selection.Row)
    For Each cella In DaProdurre
'    se il valore nella cella è "S" e la "Data Inviato a produzione" è vuota
    Set RigadiPartenza = cella.EntireRow
    If cella = "S" And RigadiPartenza.Range("Y1") = "" Then
        If RigadiPartenza.Range("D1") = "" Then
            MsgBox ("manca il codice della scatola. La procedurà verrà terminata")
            RigadiPartenza.Range("D1").Select
            End
        End If
        
        Flag_che_almeno_una_Scatola_è_da_Produrre = "SI"

'metto il valore "1" nella cella "Linea produzione"
        RigadiPartenza.Range("W1") = 1
' oppure si può anche scrivere:        cella.Offset(0, -1).Range("A1").FormulaR1C1 = 1

'metto il valore "0" nella cella "numero scatole affiancate"
        RigadiPartenza.Range("U1") = 0
' oppure si può anche scrivere:        cella.Offset(0, -3).Range("A1").FormulaR1C1 = 0

'metto il numero di scatole da produrre nella cella "Quantità scatole trasmessa alla scatolatrice" ricopiandolo dalla cella "Quantità Scatole"
        RigadiPartenza.Range("V1") = RigadiPartenza.Range("C1")
' oppure si può anche scrivere:        cella.Offset(0, -2).Range("A1").FormulaR1C1 = cella.Offset(0, -21).Range("A1")
    End If
    Next
    If Flag_che_almeno_una_Scatola_è_da_Produrre = "No" Then
       MsgBox ("Non ci sono scatole da produrre")
       Range("A2").Select
       End
    End If

End Sub

Sub Scatolatrice_Controllo_accesso_Directory_dove_salvare_file_lotti()
    Dim Percorso As String
    Dim File_di_test As String
    Percorso = "\\master\root_master\Document\scatolatrice\"
    File_di_test = "File_di_Test_Percorso_NON_TOCCARE"
    Percorso = "\\master\root_master\Document\scatolatrice\"
    File_di_test = "File_di_Test_Percorso_NON_TOCCARE"
    If Dir(Percorso & File_di_test) = "" Then
            MsgBox ("non si ha accesso alla directory " & Percorso & " sulla scatolatrice. La procedurà verrà terminata")
            Exit Sub
    End If
End Sub
Sub Scatolatrice_Controllo_file_Armadi_Non_Sia_sola_lettura()
    If Workbooks("armadi.xls").ReadOnly = True Then
            MsgBox ("Attenzione il file è in sola lettura. La procedurà verrà terminata")
            Exit Sub
    End If
End Sub

Sub Macro3()
Attribute Macro3.VB_Description = "Macro registrata il 10/12/2019 da Bologna2"
Attribute Macro3.VB_ProcData.VB_Invoke_Func = " \n14"

    Selection.AutoFilter Field:=24, Criteria1:="S"
    Selection.AutoFilter Field:=25, Criteria1:="="
    Range("X2").Select
    ActiveCell.Offset(0, -21).Range("A1").Select
    Selection.Copy
    ActiveCell.Offset(0, 19).Range("A1").Select
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    ActiveCell.Offset(0, -1).Range("A1").Select
    Application.CutCopyMode = False
    ActiveCell.FormulaR1C1 = "0"
    ActiveCell.Offset(0, 2).Range("A1").Select
    ActiveCell.FormulaR1C1 = "1"
    ActiveCell.Offset(0, 2).Range("A1").Select
    ActiveCell.FormulaR1C1 = "=NOW()"
    Selection.Copy
    Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks _
        :=False, Transpose:=False
    ActiveCell.Offset(2, -1).Range("A1").Select
    Range("X2").Select
    Selection.CurrentRegion.Select
    Application.CutCopyMode = False
    Selection.Copy
    Workbooks.Add
    ActiveSheet.Paste
    Columns("A:A").Select
    Application.CutCopyMode = False
    Selection.Delete Shift:=xlToLeft
    Columns("U:W").Select
    Selection.Delete Shift:=xlToLeft
    Rows("1:1").Select
    Selection.Delete Shift:=xlUp
    Range("B4").Select
    ActiveWorkbook.SaveAs Filename:="C:\Users\Cinius\Desktop\lottoel6.txt", _
        FileFormat:=xlCSV, CreateBackup:=False
    ActiveWindow.Close
    ActiveSheet.ShowAllData
    Range("A1").Select
End Sub
