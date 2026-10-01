Attribute VB_Name = "Copia_Incolla"
Sub Copia_le_celle_in_macro()
    ' macro che prima era in linguaggio Excel ed ora ho fatto in VB
    ' per copiare dentro il file Riservato dentro Macro
    
    
    ' Disabilita l'aggiornamento dello schermo
    Application.ScreenUpdating = False
    Dim wsAttuale As Worksheet
    Set wsAttuale = ActiveSheet
    
    Dim ZonaDaCopiare_su_Attuale As Range
    Set ZonaDaCopiare_su_Attuale = Selection
    ZonaDaCopiare_su_Attuale.Copy
    
    Dim wsRiservato As Worksheet
    Set wsRiservato = Workbooks("Macro.xls").Sheets("Riservato")
    wsRiservato.Activate
    Range("A1").Select
    ActiveSheet.Paste
    
    wsAttuale.Activate
    Application.CutCopyMode = False
    
End Sub
Sub Incolla_le_celle_da_macro()
    ' macro che prima era in linguaggio Excel ed ora ho fatot in VB
    ' per copiare dentro il file Riservato dentro Macro
    
    ' Disabilita l'aggiornamento dello schermo
    Application.ScreenUpdating = False
    Dim wsAttuale As Worksheet
    Set wsAttuale = ActiveSheet
    
    Dim wsRiservato As Worksheet
    Set wsRiservato = Workbooks("Macro.xls").Sheets("Riservato")
    wsRiservato.Activate
    
    Dim ZonaDaCopiare_su_Riservato As Range
    Set ZonaDaCopiare_su_Riservato = Selection
    
    
    'se il documento in cui incollare è una Bolla o Fattura e la selezione da incollare su Riservato è a "tutta riga" allora eseguo la macro dedicata ad incollare specifica per le DDT
    If Left(wsAttuale.Name, 4) = "Boll" Or Left(wsAttuale.Name, 4) = "Fatt" Then
        ' Controlla se l'ultima colonna della selezione corrisponde all'ultima colonna del foglio di lavoro
        Dim ultimaColonnaFoglio_Riservato As Long
        ultimaColonnaFoglio_Riservato = Application.Columns.Count
        Dim ultimaColonnaSelezione_su_Riservato As Long
        ultimaColonnaSelezione_su_Riservato = ZonaDaCopiare_su_Riservato.Columns.Count
        If ultimaColonnaFoglio_Riservato = ultimaColonnaSelezione_su_Riservato Then
            wsAttuale.Activate
            IncollaDaMacroRiservato_Su_DDT
            Exit Sub
        End If
    End If
    
    ZonaDaCopiare_su_Riservato.Copy
    
    wsAttuale.Activate
    On Error Resume Next
    ' incollo non solo i valori ma modalità "formula"
    Selection.Range("A1").PasteSpecial Paste:=xlPasteFormulas
    On Error GoTo 0
    
    Application.CutCopyMode = False
    

End Sub

Sub IncollaDaMacroRiservato_Su_DDT()
' questa macro viene lanciata dalla macro Incolla_le_celle_da_macro
' qualora si sta incollando su una Fattura o DDT
' e serve a incollare sulla DDT le righe copiate dall'Assegnato con il pulsante Copia (quello personalizzato)
' considerando solo  i valori delle tre colonne , Codici, Cognome Cliente, CCProdotto
' nel caso parto dal foglio dei rivenditori invece del Cognome Cliente incollo in le Note

    Dim wsRiservato As Worksheet
    Dim rngSelezione As Range
    Dim RangeDaCopiare_Codici As Range
    Dim RangeDaCopiare_Cognomi As Range
    Dim RangeDaCopiare_Note As Range
    Dim RangeDaCopiare_CCProdotto As Range
    Dim wsAttuale As Worksheet
    Dim CellaSelezionata_su_attuale As Range
    Dim RigaSelezionata_su_attuale As Integer
    ' Verifica se è stata effettuata una selezione
    If TypeName(Selection) <> "Range" Then
        MsgBox "Seleziona un'area di celle prima di eseguire questa macro.", vbExclamation
        Exit Sub
    End If
    ' Memorizza il foglio attuale
    Set wsAttuale = ActiveSheet
    ' Memorizza la cella attualmente selezionata
    Set CellaSelezionata_su_attuale = ActiveCell
    ' mi segno il numero di riga sul foglio attuale
    RigaSelezionata_su_attuale = CellaSelezionata_su_attuale.Row
    
    ' Imposto il foglio "Riservato" come foglio da cui copiare
    Set wsRiservato = Workbooks("Macro.xls").Sheets("Riservato")
    wsRiservato.Activate 'il foglio deve essere attivato per poter memorizzare la selezione
    Set rngSelezione = Selection
    
    ' definisco la colonna dei Codici su Riservato
    Colonna_Codici_Riservato = Range("[Macro.xls]Macro1!Col_Cod_T")
    ' Intersezione tra la colonna Codici di "Riservato" e la selezione su Riservato
    Set RangeDaCopiare_Codici = Intersect(wsRiservato.Columns(Colonna_Codici_Riservato), rngSelezione)
     
    ' definisco la colonna delle Note su Riservato
    Colonna_Note_Riservato = Range("[Macro.xls]Macro1!Col_Note_T")
    ' Intersezione tra la colonna Note di "Riservato" e la selezione su Riservato
    Set RangeDaCopiare_Note = Intersect(wsRiservato.Columns(Colonna_Note_Riservato), rngSelezione)
    
    ' definisco la colonna dei Cognomi su Riservato
    Colonna_Cognomi_Riservato = Range("[Macro.xls]Macro1!Col_C_T")
    ' Intersezione tra la colonna Cognomi di "Riservato" e la selezione su Riservato
    Set RangeDaCopiare_Cognomi = Intersect(wsRiservato.Columns(Colonna_Cognomi_Riservato), rngSelezione)
    
    ' definisco la colonna dei CCProdotto su Riservato
    Colonna_CCProdotto_Riservato = Range("[Macro.xls]Macro1!Col_CC_T")
    ' Intersezione tra la colonna CCProdotto di "Riservato" e la selezione su Riservato
    Set RangeDaCopiare_CCProdotto = Intersect(wsRiservato.Columns(Colonna_CCProdotto_Riservato), rngSelezione)
    
    ' conoscere il valore della prima cella nella colonna CCProdotto mi serve per sapere se la selezione è stata copiata dal foglio dell'ASS_RIV
    ' in tal caso infatti nella colonna Riferimenti della DDT incollo le Note anziche i Cognomi
    Dim Contenuto_Prima_Cella_Colonna_CCProdotto As String
    Contenuto_Prima_Cella_Colonna_CCProdotto = rngSelezione.Range(Colonna_CCProdotto_Riservato & 1).Value


    ' Incolla i valori delle celle RangeDaCopiare di "Riservato" nel foglio corrente a partire dalla cella selezionata
    ' ora procedo ad incollare sul foglio originale
    
    wsAttuale.Activate
    
    ' definisco la colonna dei codici su DDT
    Colonna_Codici_DDT = Range("[Macro.xls]Macro1!Col_Cod_T_Fatt")
    ' definisco la colonna de riferimenti su DDT
    Colonna_Riferimenti_DDT = Range("[Macro.xls]Macro1!Col_Rif_T_Fatt_Boll")
    ' definisco la colonna dei CCProdotto su DDT
    Colonna_CCProdotto_DDT = Range("[Macro.xls]Macro1!Col_CC_T_Fatt_Boll")
    ' definisco la colonna Q Ordinata su DDT
    Colonna_Qordinata_DDT = Range("[Macro.xls]Macro1!Col_Q_Ord_T_Fatt_Boll")
    
    If Not RangeDaCopiare_Codici Is Nothing Then
        RangeDaCopiare_Codici.Copy
        Cells(RigaSelezionata_su_attuale, Colonna_Codici_DDT).PasteSpecial Paste:=xlPasteValues
        
        If Left(Contenuto_Prima_Cella_Colonna_CCProdotto, 4) = "CCV1" Then
            RangeDaCopiare_Note.Copy
        Else
            RangeDaCopiare_Cognomi.Copy
        End If
        Cells(RigaSelezionata_su_attuale, Colonna_Riferimenti_DDT).PasteSpecial Paste:=xlPasteValues
        
        RangeDaCopiare_CCProdotto.Copy
        Cells(RigaSelezionata_su_attuale, Colonna_CCProdotto_DDT).PasteSpecial Paste:=xlPasteValues
    
    End If
    'Scrive "1" in tutte le celle a partire dalla cella sulla stessa riga nella colonna D
    For Each cell In Selection
        Riga = cell.Row
        Cells(Riga, Colonna_Qordinata_DDT).Value = 1
     Next cell
     CellaSelezionata_su_attuale.Select
     'alla fine torno alla cella iniziale
     
End Sub
