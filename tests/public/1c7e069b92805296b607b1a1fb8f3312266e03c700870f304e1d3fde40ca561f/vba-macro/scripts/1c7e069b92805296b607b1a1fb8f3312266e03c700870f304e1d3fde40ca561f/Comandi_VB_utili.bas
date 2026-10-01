Attribute VB_Name = "Comandi_VB_utili"
'' memorizzare il foglio di partenza per poi tornarci
'' all'inizio della macro
' Dim sourceSheet As Worksheet
' Set sourceSheet = ActiveSheet
'' alla fine della macro
' sourceSheet.Activate

Sub Salva_in_formato_testo_con_separatore_a_scelta(sSepar As String, sNameFile As String, sPath As String)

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

