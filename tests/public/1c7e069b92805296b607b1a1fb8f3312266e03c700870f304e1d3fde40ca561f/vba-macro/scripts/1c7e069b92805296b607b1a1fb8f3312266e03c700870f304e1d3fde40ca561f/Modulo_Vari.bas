Attribute VB_Name = "Modulo_Vari"
Sub aggiungi_colonne()

    Columns("P:P").Select
    Selection.Insert Shift:=xlToRight
    Selection.Insert Shift:=xlToRight
    Selection.Insert Shift:=xlToRight
    Selection.Insert Shift:=xlToRight
    Selection.Insert Shift:=xlToRight
    Selection.Insert Shift:=xlToRight
    Selection.Insert Shift:=xlToRight
    Selection.Insert Shift:=xlToRight
    Selection.Insert Shift:=xlToRight
    Selection.Insert Shift:=xlToRight
    Selection.Insert Shift:=xlToRight
    Selection.Insert Shift:=xlToRight
    Columns("AD:AD").Select
    Selection.Insert Shift:=xlToRight
    Selection.Insert Shift:=xlToRight
    Selection.Insert Shift:=xlToRight
    ActiveWindow.SmallScroll ToRight:=4
    ActiveWindow.LargeScroll ToRight:=1
    Columns("AQ:AQ").Select
    Selection.Delete Shift:=xlToLeft
    Selection.Delete Shift:=xlToLeft
    Columns("AW:AW").Select
    Selection.Cut
    ActiveWindow.LargeScroll ToRight:=-1
    Columns("AD:AD").Select
    Selection.Insert Shift:=xlToRight
    ActiveWindow.LargeScroll ToRight:=2
    Columns("Ax:Ax").Select
    Selection.Insert Shift:=xlToRight
End Sub
Sub Colora_scolora_di_Giallo()
Attribute Colora_scolora_di_Giallo.VB_ProcData.VB_Invoke_Func = " \n14"
'With Selection.Interior
'        .ColorIndex = mycolor
'        .Pattern = xlSolid
'    End With

' Scelta rapida da tastiera: CTRL+MAIUSC+G

Flag_foglio_protetto = Application.ActiveSheet.ProtectContents
If Flag_foglio_protetto Then
Application.Run Range("Macro.xls!Sproteggi_Foglio")
End If

    mycolor = Selection.Interior.ColorIndex
    If mycolor = 6 Then mycolor = xlColorIndexNone Else mycolor = 6
                
    Selection.Interior.ColorIndex = mycolor
If Flag_foglio_protetto Then
Application.Run Range("Macro.xls!Proteggi_Foglio")
End If

End Sub
Sub Colora_scolora_di_Azzurro()
' Scelta rapida da tastiera: CTRL+MAIUSC+B

Flag_foglio_protetto = Application.ActiveSheet.ProtectContents
If Flag_foglio_protetto Then
Application.Run Range("Macro.xls!Sproteggi_Foglio")
End If

    mycolor = Selection.Interior.ColorIndex
    If mycolor = 28 Then mycolor = xlColorIndexNone Else mycolor = 28
                
    Selection.Interior.ColorIndex = mycolor
If Flag_foglio_protetto Then
Application.Run Range("Macro.xls!Proteggi_Foglio")
End If


End Sub

Sub Colora_scolora_di_Rosa()
' Scelta rapida da tastiera: CTRL+MAIUSC+R

Flag_foglio_protetto = Application.ActiveSheet.ProtectContents
If Flag_foglio_protetto Then
Application.Run Range("Macro.xls!Sproteggi_Foglio")
End If

    mycolor = Selection.Interior.ColorIndex
    If mycolor = 38 Then mycolor = xlColorIndexNone Else mycolor = 38
                
    Selection.Interior.ColorIndex = mycolor
If Flag_foglio_protetto Then
Application.Run Range("Macro.xls!Proteggi_Foglio")
End If


End Sub
Sub Colora_di_Rosso(IntervalloDaMacro_Originale As Range)
' Macro lanciata da altre macro che colora di rosso l'elemento di tipo range che gli viene passato
Flag_foglio_protetto = Application.ActiveSheet.ProtectContents
If Flag_foglio_protetto Then
Application.Run Range("Macro.xls!Sproteggi_Foglio")
End If
    IntervalloDaMacro_Originale.Interior.ColorIndex = 3
If Flag_foglio_protetto Then
Application.Run Range("Macro.xls!Proteggi_Foglio")
End If
End Sub
Sub Scolora_La_Cella(IntervalloDaMacro_Originale As Range)
' Macro lanciata da altre macro che scolora di rosso l'elemento di tipo range che gli viene passato
Flag_foglio_protetto = Application.ActiveSheet.ProtectContents
If Flag_foglio_protetto Then
Application.Run Range("Macro.xls!Sproteggi_Foglio")
End If
    IntervalloDaMacro_Originale.Interior.ColorIndex = xlNone
If Flag_foglio_protetto Then
Application.Run Range("Macro.xls!Proteggi_Foglio")
End If
End Sub
Sub Copia_Formato_da_sopra_a_sotto()
Attribute Copia_Formato_da_sopra_a_sotto.VB_ProcData.VB_Invoke_Func = "F\n14"
'
' Scelta rapida da tastiera: CTRL+MAIUSC+F
'
Flag_foglio_protetto = Application.ActiveSheet.ProtectContents
If Flag_foglio_protetto Then
Application.Run Range("Macro.xls!Sproteggi_Foglio")
End If
    ActiveCell.Offset(-1, 0).Range("A1").Select
    Selection.Copy
    ActiveCell.Offset(1, 0).Range("A1").Select
    Selection.PasteSpecial Paste:=xlFormats, Operation:=xlNone, SkipBlanks:= _
        False, Transpose:=False
    Application.CutCopyMode = False
If Flag_foglio_protetto Then
Application.Run Range("Macro.xls!Proteggi_Foglio")
End If
End Sub
Sub Attiva_Form()

If Cells(ActiveCell.Row, Range("Col_n_prev").Column).Value <> "" Then
    frmImmissione.Show
Else
    'se mi trovo nella prima riga o in una riga senza numero di preventivo
MsgBox ("Per avviare il modulo di immissione dati posizionarsi prima sopra il record che si vuole aggiornare")
End If

End Sub
Sub Attiva_Form_Preventivi_Premio()

If Cells(ActiveCell.Row, Range("Col_n_prev").Column).Value <> "" Then
    formPreventivi_Premio.Show
Else
    'se mi trovo nella prima riga o in una riga senza numero di preventivo
MsgBox ("Per avviare il modulo di immissione dati posizionarsi prima sopra il record che si vuole aggiornare")
End If

End Sub

Sub Nuovo_Preventivo()

Cells(WorksheetFunction.CountA(Range("Col_n_prev")) + 1, Range("Col_n_prev").Column).Select
'frmImmissione.Text_Num_Preventivo = 1 + WorksheetFunction.Max(Range("Col_n_prev"))
Application.Run Range("Personal.xls!Inserisci_N_Preventivo")
frmImmissione.Text_Num_Preventivo = Range("[Personal.xls]Macro1!Num_preventivo").Value
MsgBox Range("[Personal.xls]Macro1!Num_preventivo").Value
frmImmissione.Show

End Sub
Sub Nuovo_Preventivo_per_premio()

Cells(WorksheetFunction.CountA(Range("Col_n_prev")) + 1, Range("Col_n_prev").Column).Select
Application.Run Range("Personal.xls!Inserisci_N_Preventivo")
formPreventivi_Premio.Text_Num_Preventivo = Range("[Personal.xls]Macro1!Num_preventivo").Value
'MsgBox Range("[Personal.xls]Macro1!Num_preventivo").Value
formPreventivi_Premio.Show

End Sub

Sub Permetti_Selezione_in_Fogli_Protetti()
    ActiveSheet.EnableSelection = xlNoRestrictions
End Sub

Sub Ridimensiona_altezza_Riga()
'
' Scelta rapida da tastiera: CTRL+MAIUSC+N  (ma l'assegnazione della scelta può essere stata modificata in Auto_Apri

Flag_foglio_protetto = Application.ActiveSheet.ProtectContents
If Flag_foglio_protetto Then
Application.Run Range("Macro.xls!Sproteggi_Foglio")
End If

'    ActiveSheet.Unprotect ("invioinvio")
INIZIO:
    Message = "Immettere l'altezza della riga"
    myheight = Selection.Height
    newheight = InputBox(Message, , myheight)
    If IsNumeric(newheight) = False Then GoTo INIZIO
    Selection.RowHeight = newheight
If Flag_foglio_protetto Then
Application.Run Range("Macro.xls!Proteggi_Foglio")
End If

'    ActiveSheet.Protect ("invioinvio")

End Sub
Sub Trova_New_Macro()
Dim CosaCercare As String
Dim Dove As Object
CosaCercare = ""
If IsError(ActiveCell.Value) Then
    CosaCercare = InputBox("Trova")
Else
'On Error Resume Next
    CosaCercare = InputBox("Trova", , ActiveCell.Value)
End If
If CosaCercare <> "" Then
    Set Dove = ActiveSheet.Cells.Find(What:=CosaCercare, After:=ActiveCell, LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByColumns, SearchDirection:=xlNext, MatchCase:=False)
    If Not Dove Is Nothing Then
      Dove.Select
    Else
      MsgBox ("Impossibile trovare: " & CosaCercare)
    End If
End If
End Sub
Sub Trova_UP_New_Macro()
' identica alla Macro trova ma cerca in SU invece che in giù
Dim CosaCercare As String
Dim Dove As Object
CosaCercare = ""
If IsError(ActiveCell.Value) Then
    CosaCercare = InputBox("Trova")
Else
'On Error Resume Next
    CosaCercare = InputBox("Trova", , ActiveCell.Value)
End If
If CosaCercare <> "" Then
    Set Dove = ActiveSheet.Cells.Find(What:=CosaCercare, After:=ActiveCell, LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByColumns, SearchDirection:=xlPrevious, MatchCase:=False)
    If Not Dove Is Nothing Then
      Dove.Select
    Else
      MsgBox ("Impossibile trovare: " & CosaCercare)
    End If
End If
End Sub



Sub Scopri_tutti_i_fogli_nascosti()
    Dim ws As Worksheet
     For Each ws In ActiveWorkbook.Worksheets
        ws.Visible = xlSheetVisible
    Next ws
End Sub

Sub Salva_ordini_Imballaggio_come_lotti_in_formato_txt()
    
    ActiveSheet.Copy
    ActiveWorkbook.SaveAs Filename:= _
        "\\MASTER\Root_Master\Document\Excel\CARTELLE\lotti.txt" _
        , FileFormat:=xlUnicodeText, CreateBackup:=False
    ActiveWindow.Close SaveChanges:=False


End Sub

Sub Sposta_Files_Conferme_Ordine_In_Corso_nella_Cartella_Ordini_in_Corso()

Dim NomeUtente As String
NomeUtente = Range("[Macro.xls]Macro1!Utente")
Dim AreaUtenti As Range
Set AreaUtenti = Range("[Macro.xls]Macro1!Area_Utenti_Privilegiati")
Dim posizione As Variant
If IsError(Application.Match(NomeUtente, AreaUtenti, 0)) Then
        MsgBox "Utente Non autorizzato a questo comando"
        Exit Sub
End If

MsgBox ("Questa macro serve a spostare tutte le CC selezionate dai vari Assegnati nella cartella Ordini_in_Corso dentro Master\Document\Excel\" & vbCrLf & _
"In tal modo le CC rimaste nella cartella Ordini sono quelle vecchie che si possono rimuovere." & vbCrLf & _
"A lavoro finito rimettere tutte le CC in corso nella cartella ordini." & vbCrLf & _
"(La macro prende i primi 16 caratteri della cella contenente il nome della CC quindi si possono selezionare anche le ZNOTE di Acconti e Saldi")



Dim MiaCella As Object
Dim Area_Elenco As Object
Dir_Ordini = "\\Master\Root_Master\Document\Excel\Ordini"
Dir_Ordini_in_Corso = "\\Master\Root_Master\Document\Excel\Ordini_in_Corso"

'impostiamo (Set)  una variabile (area) che rappresenta tutta la zona selezionata

Set Area_Elenco = Selection
For Each MiaCella In Area_Elenco
Nome_File_da_Spostare = Left(Replace(MiaCella.Value, ".", "_"), 16) & ".xls"
'siccome però la cartella potrebbe non contenere alcun file Excel allora disattivo il controllo errore in fase di spostamento
On Error Resume Next
Name Dir_Ordini & "\" & Nome_File_da_Spostare As Dir_Ordini_in_Corso & "\" & Nome_File_da_Spostare

Next

End Sub

Sub Condivisione_Disattiva()
    If ActiveWorkbook.MultiUserEditing Then  'se il foglio è già condiviso allora tolgo la condivisione
        ActiveWorkbook.ExclusiveAccess
    End If
End Sub

Sub Salva_formato_testo_con_separatore_a_scelta(sSepar As String, sNameFile As String, sPath As String)
' questa macro l'ho trovata su internet fatta a mio parere da un genio
' la macro salva il file in formato testo con il separatore elenco che si vuole
' l'importante è che nessuna cella del foglio abbia valori di errore
' il separatore di elenco va passato alla variabile sSepar
' il nome del file va passato alla variabile sNameFile nel formato ad esempio NomeFile.txt
' il percorso va passato alla variabile sPath nel formato ad esempio "\\MASTER\Root_Master\Document!
' se si vuole salvare sul desktop bisogna passara a sPath il risultato del comando vb :  CreateObject("WScript.Shell").SpecialFolders("Desktop") & "\"

Dim ws As Worksheet
Set ws = ActiveSheet
Dim sFile As String
sFile = sPath & sNameFile  'NOME E PERCORSO FINALE DEL FILE
Dim r As Long, c As Long, i As Long, j As Long
r = ws.Cells.Find(What:="*", SearchOrder:=xlByRows, SearchDirection:=xlPrevious).Row
c = ws.Cells.Find(What:="*", SearchOrder:=xlByColumns, SearchDirection:=xlPrevious).Column
Dim obj As Object
Set obj = CreateObject("ADODB.Stream")
obj.Type = 2
obj.Charset = "utf-8"
'obj.Charset = "unicode"
obj.Open
Dim v() As Variant
ReDim v(1 To c)
For i = 1 To r
For j = 1 To c
v(j) = ws.Cells(i, j).Value
Next j
obj.WriteText Join(v, sSepar), 1
Next i
obj.SaveToFile sFile, 2
Set obj = Nothing
End Sub

Sub Cerca_Codice_nel_File_Produzioni()
' macro creata il 29/07/203

Dim ws As Worksheet
Dim Foglio_di_Partenza As Worksheet
Dim Codice_proposto As String
Application.ScreenUpdating = False
Set Foglio_di_Partenza = ActiveSheet
' chiedo cosa cercare proponendo il valore della cella selezionata

If IsError(Selection.Value) Then
    Codice_proposto = ""
    Else
    Codice_proposto = Selection.Value
End If
Codice_da_Cercare = InputBox("Codice del prodotto da cercare", , Codice_proposto)
If Codice_da_Cercare = "" Then End

' bisogna fare attenzione che il file produzione può avere diversi nomi
' la maniera più sicura quindi per cercare nel file giusto è di aprirlo con la macro "Apri_Armadi" dentro Personal.xls
Application.Run ("Personal.xls!Apri_Armadi")

For Each ws In Worksheets
  If ws.Visible <> 0 Then  ' se il foglio non è nascosto)
    ws.Select
    Set c = ws.Range("a:a").Find(Codice_da_Cercare, LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=False)
    If Not c Is Nothing Then ' se cioè è stato trovato il codice
        c.Select
        Exit For
    End If
   End If
Next ws
If c Is Nothing Then ' se cioè non è stato trovato il codice
    MsgBox ("Valore non trovato")
    Foglio_di_Partenza.Activate
End If
    
End Sub

Sub Esporta_Mod_Cinzia()
' Esporta_Mod_Ciniza Macro
' Macro creata da Paolo con un po' di aiuto da parte di chatgpt4

' tale macro può essere lanciata solo da dentro il Mod_Cinzia
'If ActiveSheet.Name <> "Mod_Cinzia" Then Exit Sub
'End If
Dim sPath As String
Dim dlgSave As FileDialog
Set dlgSave = Application.FileDialog(msoFileDialogSaveAs)

' esporto il foglio Mod_Cinzia
Sheets("Mod_Cinzia").Select
Sheets("Mod_Cinzia").Copy
' definisco la directory dove salvare
Directory_di_Salvataggio = Environ("USERPROFILE") & "\Desktop\"

' questa parte è stata presa da chatgpt4 e sistemata per far apparire una finestra di dialogo che chiede dove salvare
With dlgSave
    .Title = "Salva il file"
    .InitialFileName = Directory_di_Salvataggio & "Nome del file"
    .Show
    ' questo if non so bene cosa serve ma credo che sia utile se per caso invece di scrivere ilnome del file lo si seleziona
    If .SelectedItems.Count > 0 Then
        sPath = .SelectedItems(1)
    End If
End With
' ora salvo il file e lo chiudo
ActiveWorkbook.SaveAs Filename:=sPath, FileFormat:=xlNormal
ActiveWorkbook.Close SaveChanges:=False
' ora mi trovo di nuovo sul mod_cinzia iniziale e cancello tutto
' ma prima lo chiedo per sicurezza
risposta = MsgBox("Ora che il modello è stato salvato su un file nel Desktop vuoi cancellare il contenuto del foglio Mod_Cinzia (Suggerito: SI)", vbYesNo, "Domanda")
If risposta = vbYes Then
    ActiveCell.SpecialCells(xlLastCell).Select
    Range(Selection, Cells(2, 1)).Select
    Selection.ClearContents
End If
Range("A2").Select
 
End Sub

Sub CercaFileEColora()
' questa macro è stata realizzata al 90% con l'aiuto di chatgtp
' e serve per colorare di ROSSO le celle nella colonna BP per cui nella cella AB contiene una conferma ordine CC che
' è presente nelle directory opportune del NAS in attesa di essere Assegnata
' Itera attraverso tutte le celle selezionate

' Specifica le directory dove cercare
Dim contenutoCella As String
Dim posizioneSpazio As Integer
Dim NomeFile As String

Dim NumeroDirectoryInCuiCercare As Integer
Dim directories() As String
Dim i As Integer
Dim percorsoFile As String
Dim fileTrovato As Boolean

' Numero directory da usare
NumeroDirectoryInCuiCercare = Range("[Personal.xls]Macro1!Numero_Posizioni_Ordini").Value

' Ridimensiona l'array delle directory in base al numero scelto
ReDim directories(1 To NumeroDirectoryInCuiCercare)
' Carica i percorsi delle directory dalle celle
For i = 1 To NumeroDirectoryInCuiCercare
    directories(i) = Range("[Personal.xls]Macro1!Posiz_Ordini" & IIf(i = 1, "", i)).Value
Next i

' Trova l'ultima riga con un valore nella colonna AB
Dim ultimaRiga As Long
ultimaRiga = Cells(Rows.Count, "AB").End(xlUp).Row
    
' Definisco la selezione su cui operare
Dim SelezioneSuCuiOperare As Range
Set SelezioneSuCuiOperare = Range("AB1:AB" & ultimaRiga)


For Each cella In SelezioneSuCuiOperare
  ' Verifica se la cella inizia con "CC"
  contenutoCella = cella.Value
  If Left(contenutoCella, 2) = "CC" Then
  ' verifico che la cella contenga uno spazio , in tal caso si tratta di una cella tipo SALDO-No , SALDO-SIBO
  ' e quindi procedo
    posizioneSpazio = InStr(contenutoCella, " ")
    If posizioneSpazio > 0 Then
        ' Sostituisci i punti con gli underscore
        NomeFile = Replace(contenutoCella, ".", "_")
        ' Elimina la parte dopo il primo spazio
        NomeFile = Left(NomeFile, posizioneSpazio - 1)
        NomeFile = NomeFile & ".xls"
        fileTrovato = False
        ' Verifica se il file esiste nelle directory
        For i = 1 To NumeroDirectoryInCuiCercare
            percorsoFile = directories(i) & NomeFile
            If Dir(percorsoFile) <> "" Then
                fileTrovato = True
                Exit For
            End If
        Next i
        If Not fileTrovato Then ' Se il file NON esiste, colora la cella di rosso
            Colora_di_Rosso Cells(cella.Row, "BP")
        Else 'toglie il colore dalla cella
            Scolora_La_Cella Cells(cella.Row, "BP")
        End If
    End If
  End If
Next cella

End Sub

Sub Incolla_Solo_Valori()
    On Error Resume Next
    Selection.PasteSpecial Paste:=xlPasteValues
End Sub

Sub Inserisce_Pivot_Fatture()
' Inserisce una tabella Pivot nel foglio in cui si mostra il recap delle fatture per un dato cliente
' per prima cosa cerco se il nome esiste nel Database_Fatture_Bolle
' viceversa avviso e filtro la tabella pivot nel campo DESTINATARIO1 con il valore vuoto


Risultato_Ricerca = Cerca_Vert_anche_Fogli_Chiusi(Selection.Value, "M:\Document\Excel\Fatture\", "Database_Fatt_Bolle.xls", "Fatt_Bolle", "Col_DESTINATARIO1", 1, "False")
If Risultato_Ricerca = "Non_Trovato" Then
    MsgBox ("Nome cliente non trovato nel Database Fatture Bolle")
    Sheets("Pivot_Fatture").PivotTables("Tabella_pivot1").RefreshTable
    Sheets("Pivot_Fatture").PivotTables("Tabella_pivot1").PivotFields("DESTINATARIO1").CurrentPage = ""
Else

    Flag_foglio_protetto = Application.ActiveSheet.ProtectContents
    If Flag_foglio_protetto Then
        Application.Run Range("Macro.xls!Sproteggi_Foglio")
    End If

    On Error GoTo GestisciErrore_AggiornandoTabellaPivot
    Sheets("Pivot_Fatture").PivotTables("Tabella_pivot1").PivotFields("DESTINATARIO1").CurrentPage = Selection.Value
    On Error GoTo 0 ' Riattiva la gestione degli errori
    
    ActiveWorkbook.ShowPivotTableFieldList = True

    ' inserisco la tabella  Tabella_Pivot_Fatture
    ActiveWorkbook.Sheets("Pivot_Fatture").Range("Tebella_Pivot_Fatture").Copy
    ActiveSheet.Pictures.Paste(Link:=True).Select

    ' Seleziona l'ultima immagine incollata Imposta l'immagine come non bloccata
    ActiveSheet.Shapes(ActiveSheet.Shapes.Count).Locked = False
    ActiveSheet.Shapes(ActiveSheet.Shapes.Count).Fill.ForeColor.SchemeColor = 26
    ActiveSheet.Shapes(ActiveSheet.Shapes.Count).Fill.Solid
    ActiveSheet.Shapes(ActiveSheet.Shapes.Count).Fill.Transparency = 0#
    ActiveSheet.Shapes(ActiveSheet.Shapes.Count).Line.Weight = 2.25
    ActiveSheet.Shapes(ActiveSheet.Shapes.Count).Line.DashStyle = msoLineSolid
    ActiveSheet.Shapes(ActiveSheet.Shapes.Count).Line.ForeColor.SchemeColor = 12
    
    If Flag_foglio_protetto Then
        Application.Run Range("Macro.xls!Proteggi_Foglio")
    End If

End If
Exit Sub

GestisciErrore_AggiornandoTabellaPivot:
    Sheets("Pivot_Fatture").PivotTables("Tabella_pivot1").RefreshTable
    Sheets("Pivot_Fatture").PivotTables("Tabella_pivot1").PivotFields("DESTINATARIO1").CurrentPage = Selection.Value
    Resume Next ' Riprova l'istruzione che ha causato l'errore

End Sub



Sub Rilancia_il_comando_Auto_Apri_su_Personal_e_Macro()
'questa macro è duplicata sia su Personal.xls che su Macro.xls
MsgBox ("ATTENZIONE Excel non riconosce il PC attuale pertanto la precedura attuale viene interrotta e verrà rilanciata la procedura di inizializzazione. Dopo aver immesso la propria password si può procedere")
 Application.Run Range("Personal.xls!Auto_Apri")
 Application.Run Range("Macro.xls!Auto_Apri")
End Sub

Function Attendi_xxx_secondi(xxx As Double)
Dim Pause As Double
Pause = Timer + xxx ' Aspetta 1 secondo
Do While Timer < Pause
    DoEvents
Loop
End Function

Sub Inserisce_Filtro_Avanzato_Prodotti_come_Immagine()
' Inserisce il risultato di un operazione di filtro come immagine
' il filtro opera sui prodotti in cui la Sotto Categoria è : "Pronti"
' quindi accertari che sia passato lo smile sull'inventario

    Dim wsOrigine As Worksheet
    Set wsOrigine = ActiveSheet
    Dim wsFiltro As Worksheet
    Set wsFiltro = Sheets("Foglio_Filtro")
    
    Dim Flag_foglio_protetto As Boolean
    
    ' Verifica protezione foglio
    Flag_foglio_protetto = wsOrigine.ProtectContents
    If Flag_foglio_protetto Then
        Application.Run Range("Macro.xls!Sproteggi_Foglio")
    End If

    On Error GoTo GestisciErrore_CreazioneFiltro
    
    'Sheets("Foglio_Filtro").Select
   ' Sheets(wsOrigine.Name).Columns("A:AZ").AdvancedFilter Action:=xlFilterCopy, CriteriaRange:=Range("Criteri"), CopyToRange:=Range("Estrai"), Unique:=False

    wsOrigine.Columns("A:AZ").AdvancedFilter _
        Action:=xlFilterCopy, _
        CriteriaRange:=wsFiltro.Range("Criteri"), _
        CopyToRange:=wsFiltro.Range("Estrai"), _
        Unique:=False



    On Error GoTo 0 ' Riattiva la gestione degli errori
    
    ' Copia la tabella filtrata da Foglio_Filtro (senza selezionare
    wsFiltro.Range("A1").CurrentRegion.Copy
    ' Torna al foglio origine e incolla come immagine
    wsOrigine.Activate
    wsOrigine.Pictures.Paste(Link:=True).Select

    ' Seleziona l'ultima immagine incollata Imposta l'immagine come non bloccata
    With wsOrigine.Shapes(wsOrigine.Shapes.Count)
        .Locked = False
        .Fill.ForeColor.SchemeColor = 26
        .Fill.Solid
        .Fill.Transparency = 0#
        .Line.Weight = 2.25
        .Line.DashStyle = msoLineSolid
        .Line.ForeColor.SchemeColor = 12
    End With
    
    If Flag_foglio_protetto Then
        Application.Run Range("Macro.xls!Proteggi_Foglio")
    End If


Exit Sub

GestisciErrore_CreazioneFiltro:
        
    MsgBox ("Errore creazione filtro")

End Sub
