Attribute VB_Name = "Amazon_preparazione_spedizioni"
' Dichiarazione di una variabile a livello di modulo
Dim ValorePrimaCella As Variant

Sub Amazon_Riempimento_Celle_Dimensioni_Pacco_Template_Amazon_Imballaggio()
' sub che scrive le dimensioni del pacco nelle celle del file Amazon
    Dim valoreCercato As Variant
    Dim File_Con_Database_Pesi_Misure As String
    Dim Foglio_Con_Database_Pesi_Misure As String
    Dim IntervalloRicerca As Range
    Dim colonnaRisultati As Long
    Dim risultato As Variant
    Dim cellaAttiva As Range
    Dim singolaCella As Range
    Dim rangeFinoAllUltimo_Cartone As Range
    Dim NumeroPacchi As Integer
    Dim Cella_Iniziale As Range
    Dim Area_da_sommare As Range
    Dim Colonna_di_Partenza As Integer
    
'Verifico se il file spedizioni di Amazon è aperto
    For Each Cartella In Workbooks
        If Cartella.Name = "Sedie da spedire ad Amazon.xls" Then
            FlagAperto = True
            Exit For
        Else
            FlagAperto = False
        End If
    Next Cartella
    If FlagAperto = False Then
        MsgBox ("il file spedizioni di Amazon non è aperto la macro sarà interrotta")
        Exit Sub
    End If
' il file di Amazon ha una forma di protezione che crea dei problemi , per rimuoverla ho scoperto che è necessario prima proteggere e poi sproteggere il file ,
Application.Run ("Proteggi")
Application.Run ("Sproteggi")

' per prima cosa calcolo il numero di pacchi che mi servirà per poi definire la zona su cui scrivere le dimensioni etc
' poi seleziono la prima cella che è quella contenente la frase "P1 - B1"

' il totale pacchi è la somma delle celle della colonna "Quantità Previste" oppure "Expected quantity"
' cerco quindi tale colonna e poi sommo le celle sotto di essa
    Dim rngFound As Range

    ' Tenta di trovare "Quantità Prevista"
    On Error Resume Next
    Set rngFound = ActiveSheet.UsedRange.Find("Quantità Prevista")
    On Error GoTo 0
    ' Se non trovato, tenta di trovare "Expected quantity"
    If rngFound Is Nothing Then
        On Error Resume Next
        Set rngFound = ActiveSheet.UsedRange.Find("Expected quantity")
        On Error GoTo 0
    End If
    ' Se uno dei due è stato trovato, seleziona la cella
    If Not rngFound Is Nothing Then
        rngFound.Select
    Else
        MsgBox "Nessuna delle diciture 'Quantità Prevista' o 'Expected quantity' trovata.", vbExclamation
    End If
    
    Set Area_da_sommare = Range(ActiveCell.Offset(1, 0), ActiveCell.End(xlDown))
    'prima copio il valore di queste celle nella colonna subito a destra
    Area_da_sommare.Offset(0, 1).Value = Area_da_sommare.Value
    
    NumeroPacchi = Application.Sum(Area_da_sommare)
' lancio la sub che riempe tutte le celle delle quantità per ogni pacco passandogli l'area delle quantità e il numero della colonna su cui iniziare
Colonna_di_Partenza = ActiveSheet.UsedRange.Find(" - B1", LookAt:=xlPart).Column  'questo è il numero di colonna in cui si iniziano ad inserire le quantità pacco
Call Amazon_Riempimento_Celle_Template_Amazon_Imballaggio(Area_da_sommare, Colonna_di_Partenza)
' ora seleziono la cella contenente " - B1"
    Set Cella_Iniziale = ActiveSheet.UsedRange.Find("- B1")
    Cella_Iniziale.Select
    

    Set cellaAttiva = ActiveCell
' definisco la riga dei titoli della zona su cui andare poi a scrivere pesi e dimensioni
    Set rangeFinoAllUltimo_Cartone = Range(cellaAttiva, cellaAttiva.Offset(0, NumeroPacchi - 1))
    
    ' Nome file Excel contenente il range di ricerca dei pesi e dimensioni
    File_Con_Database_Pesi_Misure = "Sedie da Spedire ad Amazon.xls"
    ' Foglio contenente il range di ricerca dei pesi e dimensioni
    Foglio_Con_Database_Pesi_Misure = "Database_Pesi_Misure"
     ' Intervallo in cui cercare il valore
    Set IntervalloRicerca = Workbooks(File_Con_Database_Pesi_Misure).Worksheets(Foglio_Con_Database_Pesi_Misure).Range("Database")
    Offset_della_colonna = o ' Offset della colonna in cui scrivere rispetto a quella iniziale  , inizialmente è zero poi aumenterà di 1 ogni volta
    
For Each singolaCella In rangeFinoAllUltimo_Cartone
    ' lancio la macro che mi riporta la posizione dello SKU del prodotto che è nella colonna A
    Call TrovaPrimoValoreColonnaA(singolaCella)
    valoreCercato = ValorePrimaCella
    ' ora rimuovo dal valore cella ogni undersore, FBA_ o _CBC
    valoreCercato = Replace(valoreCercato, "FBA_", "")
    valoreCercato = Replace(valoreCercato, "_CBC", "")
   
    For colonnaRisultati = 2 To 5
    ' Esegui la ricerca verticale
    risultato = Application.WorksheetFunction.VLookup(valoreCercato, IntervalloRicerca, colonnaRisultati, False)
    ActiveCell.Offset(colonnaRisultati - 1, Offset_della_colonna).Value = risultato
  
    Next colonnaRisultati
        
    Offset_della_colonna = Offset_della_colonna + 1 ' aumento di 1 l'Offset della colonna in cui scrivere rispetto a quella iniziale
    
Next singolaCella


End Sub

Sub TrovaPrimoValoreColonnaA(Cella_su_cui_lavorare As Range)
'Sub che mi riporta il valore della prima cella nella colonna "A" della riga corrispondente alla prima cella piena al di sopra della cella corrente
'macro creata in parte con l'aiuto di chatGpt per il funzionamento di (xlUP)

    Dim PrimaRigaQuantità As Long

    ' Ottieni il numero di riga della prima cella non vuota attiva
    ' Questa macro utilizza il metodo End(xlUp) per trovare la prima cella non vuota al di sopra
    PrimaRigaQuantità = Cella_su_cui_lavorare.End(xlUp).Row

    ' Ottiene il valore della prima cella nella colonna "A" della riga trovatas
    ValorePrimaCella = Cells(PrimaRigaQuantità, 1).Value

End Sub
Sub Amazon_Riempimento_Celle_Template_Amazon_Imballaggio(Selezione As Range, Colonna_di_Partenza As Integer)
'  questa macro si usa nei file scaricati da Amazon in cui si dichiara il contenuto e peso dei pacchi
'  nelle spedizioni ai centri logistici
'  alla macro va passata le selezione di tutte le celle nella colonna delle Quantità previste e il numero di colonna dove iniziar

Dim cella As Range
Dim Quantità As Integer
Dim Quantità_Progressiva As Integer

Quantità_Progessiva = 0
    For Each cella In Selezione
    Quantità = cella.Value
    Range(Cells(cella.Row, Colonna_di_Partenza + Quantità_Progressiva), Cells(cella.Row, Colonna_di_Partenza + Quantità_Progressiva + Quantità - 1)).Select
    Quantità_Progressiva = Quantità_Progressiva + Quantità
    Selection.FormulaR1C1 = "1"
    Next

End Sub


