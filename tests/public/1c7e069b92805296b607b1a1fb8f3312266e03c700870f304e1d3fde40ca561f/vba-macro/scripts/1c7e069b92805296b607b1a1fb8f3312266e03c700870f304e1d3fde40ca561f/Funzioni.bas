Attribute VB_Name = "Funzioni"
Public wb As Workbook
Public ws As Worksheet
Function Directory_appartenenza_file_attualmente_in_uso() As String
'
' Funzione che restituisce la directory d'appartenenza del file attualmente in uso

Directory_appartenenza_file_attualmente_in_uso = Application.ActiveWorkbook.path


End Function

Function LetteraColonna(colonna As Long) As String
Dim a
a = Split(Cells(1, colonna).Address, "$")
LetteraColonna = a(1)
End Function

Function ConvertToLetter(iCol As Long) As String
   Dim a As Long
   Dim b As Long
   a = iCol
   ConvertToLetter = ""
   Do While iCol > 0
      a = Int((iCol - 1) / 26)
      b = (iCol - 1) Mod 26
      ConvertToLetter = Chr(b + 65) & ConvertToLetter
      iCol = a
   Loop
End Function
Private Function PrelevaMaxValore(path, File, Sheet, rangename)
Dim Argomento As String
Dim Riferimento As String
Argomento = "Max('" & path & "[" & File & "]" & Sheet & "'!" & rangename & ")"
'argomento = "'" & path & "[" & File & "]" & Sheet & "'!" & Range(riferimento).Range("A1").Address(, , xlR1C1)
MsgBox (Argomento)
PrelevaMaxValore = ExecuteExcel4Macro(Argomento)
    End Function
Function Riporta_Contenuto_Cella(Nome_File As String, Nome_Foglio As String, Colonna_Cella As String, Riga_Cella As String, Nome_Cella As String, Optional restituisciRiga As Boolean = False) As Variant
' riporta il contenuto di una cella in un file excel aperto
' Se il parametro nome cella è vuoto allora uso i parametri Riga e Colonna
' se il parametro restituisciRiga è True allora riporto il numero riga
    Set wb = Workbooks(Nome_File)
    Set ws = wb.Sheets(Nome_Foglio)
    On Error GoTo CasoErrore
    
    If restituisciRiga = True Then
        If Nome_Cella = "" Then
            Riporta_Contenuto_Cella = ws.Range(Colonna_Cella & Riga_Cella).Row
        Else
            Riporta_Contenuto_Cella = ws.Range(Nome_Cella).Row
        End If
    Else
        If Nome_Cella = "" Then
            Riporta_Contenuto_Cella = ws.Range(Colonna_Cella & Riga_Cella).Value
        Else
            Riporta_Contenuto_Cella = ws.Range(Nome_Cella).Value
        End If
    End If
    Exit Function
CasoErrore:
    Riporta_Contenuto_Cella = CVErr(xlErrValue)
End Function

Sub Scrivi_Nella_Cella(Nome_File As String, Nome_Foglio As String, Colonna_Cella As String, Riga_Cella As String, Nome_Cella As String, CosaScrivere As String)
' scrivo il parametro CosaScrivere in una cella di un file excel aperto
' Se il parametro nome cella è vuoto allora uso i parametri Riga e Colonna

    Set wb = Workbooks(Nome_File)
    Set ws = wb.Sheets(Nome_Foglio)

    If Nome_Cella = "" Then
        ws.Range(Colonna_Cella & Riga_Cella).Value = CosaScrivere
    Else
        ws.Range(Nome_Cella) = CosaScrivere
    End If

End Sub
Function OraSessagesimale(Ora_Decimale) As String
' funzione che se chiamata, fornendo ad esempio 1.5 lo converte in  1h 30 min

Value = Ora_Decimale * 0.0416666666667
Days = Int(Value)
Hours = Int((Value - Days) * 24)
Minutes = Round(((Value - Days) * 24 - Hours) * 60)
OraSessagesimale = Days & ":" & Format(Hours, "00") & ":" & Format(Minutes, "00")
End Function

Function FileEsiste(Nome_File As String, Posizione_dove_cercare As String) As Boolean
    Dim PercorsoCompleto As String
    
    ' Costruisce il percorso completo del file
    PercorsoCompleto = Posizione_dove_cercare & "\" & Nome_File & ".xls"

    ' Controlla se il file esiste
    If Dir(PercorsoCompleto) <> "" Then
        FileEsiste = True
    Else
        FileEsiste = False
    End If
End Function
Function Cerca_Vert_anche_Fogli_Chiusi(CosaCercare, path, NomeFile, NomeFoglio, Area, Num_Col_da_Estrarre, VeroFalso)
' questa macro identica si trova sia in Personal.xls che in Macro.xls
' questa macro fa il cerca.vert su un file Excel CHIUSO
' bisogna passargli cosa cercare
' il percorso del file
' nome del file
' nome foglio
' area su cui fare la ricerca
' numero colonna da estrarre
' flag vero o falso della funzione CERCA.VERT  taler flag va scritto in Inglese, quindi "True" or "False"

Dim Argomento As String

'Quando ExecuteExcel4Macro trova una cella vuota tramite VLOOKUP, la converte in zero. Questo comportamento non è sempre desiderabile, soprattutto quando vuoi mantenere la distinzione tra una cella vuota e uno zero effettivo.
'ho utilizzato quindi la combinazione di IF e ISBLANK all'interno della  stringa Argomento per gestire correttamente le celle vuote.
Argomento = "IF(ISBLANK(VLOOKUP(""" & CosaCercare & """," & "'" & path & "[" & NomeFile & "]" & NomeFoglio & "'!" & Area & "," & Num_Col_da_Estrarre & "," & VeroFalso & ")),"""",VLOOKUP(""" & CosaCercare & """," & "'" & path & "[" & NomeFile & "]" & NomeFoglio & "'!" & Area & "," & Num_Col_da_Estrarre & "," & VeroFalso & "))"

On Error GoTo ErrHandler
Cerca_Vert_anche_Fogli_Chiusi = ExecuteExcel4Macro(Argomento)
If IsError(Cerca_Vert_anche_Fogli_Chiusi) Then Cerca_Vert_anche_Fogli_Chiusi = "Non_Trovato"
Exit Function
ErrHandler:
' Se si verifica un errore
Cerca_Vert_anche_Fogli_Chiusi = "Non_Trovato"
End Function

