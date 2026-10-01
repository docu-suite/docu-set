Attribute VB_Name = "PI_e_CF"

Private Function ControllaPartitaIVA_VisualBasic(sPI As String) As Boolean
    Dim s As Integer, i As Integer, c As Integer
    'Macro che Controlla la correttazza della partita IVA.
    If Len(sPI) = 11 Then
        s = 0
        For i = 1 To 10 Step 2
            s = s + Asc(Mid$(sPI, i, 1)) - Asc(0)
        Next i
        
        For i = 2 To 10 Step 2
            c = 2 * (Asc(Mid$(sPI, i, 1)) - Asc(0))
            If c > 9 Then c = c - 9
            s = s + c
        Next i
        
        If ((10 - s Mod 10) Mod 10 <> Asc(Mid$(sPI, 11, 1)) - Asc(0)) Then
            ControllaPartitaIVA_VisualBasic = False
        Else
            ControllaPartitaIVA_VisualBasic = True
        End If
    Else
        ControllaPartitaIVA_VisualBasic = False
    End If
End Function
Private Sub Command1_Click()
    Dim Valida As Boolean
    Valida = ControllaPartitaIVA_VisualBasic(Text1.Text)
    If Valida = True Then
        MsgBox "Partita IVA corretta.", vbInformation, Me.Caption
    Else
        MsgBox "Partita IVA non valida.", vbInformation, Me.Caption
    End If
End Sub
Function VerificaPartitaIVA_Visual_Basic(sPI As String) As Boolean
    Dim i As Byte, Dispari As Byte, Pari As Byte
    Dim SommaD As Byte, SommaP As Byte, cControllo As Byte
    Dim Unita As String, Decine As String
    Dim SommaUD As Byte, SommaTot As Byte
    
    'Macro alternativa che Controlla la correttazza della partita IVA.
    If Len(sPI) = 11 And IsNumeric(sPI) Then
        For i = 1 To Len(sPI) - 1 Step 2
            Dispari = Val(Mid(sPI, i, 1))
            SommaD = SommaD + Dispari
        Next
    
        For i = 2 To Len(sPI) - 1 Step 2
            Pari = (Val(Mid$(sPI, i, 1))) * 2
            If Pari >= 10 Then
                Unita = Right$(Str(Pari), 1)
                Decine = Left$(LTrim$(Str(Pari)), 1)
                SommaUD = Val(Unita) + Val(Decine)
                SommaP = SommaP + SommaUD
            Else
                SommaP = SommaP + Pari
            End If
        Next
    
        SommaTot = SommaP + SommaD
        If SommaTot >= 10 Then
            Unita = Right$(Str(SommaTot), 1)
            cControllo = 10 - Val(Unita)
        End If
    
        If cControllo = Right$(sPI, 1) Then
            VerificaPartitaIVA_Visual_Basic = True
        Else
            VerificaPartitaIVA_Visual_Basic = False
        End If
    Else
        VerificaPartitaIVA_Visual_Basic = False
    End If
End Function
Function ControllaCF_VisualBasic(cf)
If cf = "NN" Then  'se il codice fiscale non è necessario
    ControllaCF_VisualBasic = True
    Exit Function
End If
If cf = "" Then
    ControllaCF_VisualBasic = False
    Exit Function
Else
'------------------------------------------
If Len(cf) <> 16 Then
    ControllaCF_VisualBasic = False
    Exit Function
Else
'--------------------------------------------------
    cf = UCase(cf)
    Dim s, c, s1, s2, i
    s1 = 0
    i = 0
''''''''''''''''''''''''''''''''''''''
'prima versione - meno elegante
'   for i = 1 to 14
'   i = i + 1
''''''''''''''''''''''''''''''''''''''
For i = 2 To 14 Step 2
        c = Mid(cf, i, 1)
        If ("0" <= c And c <= "9") Then
            s1 = s1 + Asc(c) - Asc("0")
''''''''''''''''''''''''
'controlla il loop
'           response.write("c= "& c & " s1= "& s1 &"<br>")
''''''''''''''''''''''''
        Else
            s1 = s1 + Asc(c) - Asc("A")
''''''''''''''''''''''''
'controlla il loop
'           response.write("c= "& c & " s1= "& s1 &"<br>")
''''''''''''''''''''''''
        End If
    Next
'''''''''''''''''''''
'controlla la somma delle cifre pari
'   response.write("s1="&s1&"<br>")
''''''''''''''''''''''
    s2 = 0
'''''''''''''''''''''''''''''''
'prima versione - meno elegante
'   for i = 0 to 14
'   i = i + 1
'''''''''''''''''''''''''''''
For i = 1 To 15 Step 2
        c = Mid(cf, i, 1)
        Select Case (c)
        Case "0"
          s2 = s2 + 1
        Case "1"
          s2 = s2 + 0
        Case "2"
          s2 = s2 + 5
        Case "3"
          s2 = s2 + 7
        Case "4"
          s2 = s2 + 9
        Case "5"
          s2 = s2 + 13
        Case "6"
          s2 = s2 + 15
        Case "7"
          s2 = s2 + 17
        Case "8"
          s2 = s2 + 19
        Case "9"
          s2 = s2 + 21
        Case "A"
          s2 = s2 + 1
        Case "B"
          s2 = s2 + 0
        Case "C"
          s2 = s2 + 5
        Case "D"
          s2 = s2 + 7
        Case "E"
          s2 = s2 + 9
        Case "F"
          s2 = s2 + 13
        Case "G"
          s2 = s2 + 15
        Case "H"
          s2 = s2 + 17
        Case "I"
          s2 = s2 + 19
        Case "J"
          s2 = s2 + 21
        Case "K"
          s2 = s2 + 2
        Case "L"
          s2 = s2 + 4
        Case "M"
          s2 = s2 + 18
        Case "N"
          s2 = s2 + 20
        Case "O"
          s2 = s2 + 11
        Case "P"
          s2 = s2 + 3
        Case "Q"
          s2 = s2 + 6
        Case "R"
          s2 = s2 + 8
        Case "S"
          s2 = s2 + 12
        Case "T"
          s2 = s2 + 14
        Case "U"
          s2 = s2 + 16
        Case "V"
          s2 = s2 + 10
        Case "W"
          s2 = s2 + 22
        Case "X"
          s2 = s2 + 25
        Case "Y"
          s2 = s2 + 24
        Case "Z"
          s2 = s2 + 23
        End Select
''''''''''''''''''''''''
'controlla il loop
'       response.write("c= "& c & " s2= "& s2 &"<br>")
''''''''''''''''''''''''
        Next
        s = s1 + s2
''''''''''''''''''''''''
'controlla la somma dispari
'           response.write("s2="&s2&"<br>")
'controlla il totale
'       response.write(s&"<br>")
''''''''''''''''''''''''
        If Chr((s Mod 26) + Asc("A")) <> Mid(cf, 16, 1) Then
        ControllaCF_VisualBasic = False
        Else
        ControllaCF_VisualBasic = True
        End If
'--------------------------------------------------
    End If
'------------------------------------------
End If
End Function

Function Verifica_Prime_6_Lettere_CodiceFiscale_Con_Nome_Cliente(Intest_Cognome_Nome As String, Codice_Fiscale As String) As Boolean
    ' questa macro fatta con l'aiuto di Chat Gpt controlla che il Cognome Nome del cliente siano coerenti con il Codice Fiscale
    ' Purtroppo Cognome e Nome si trovano in un unica cella quindi avrei il codice splitta la cella appunto in Gognome e  Nome considerando che:
    '-Se la cella Excel contiene due stringhe separate da spazio la prima stringa è il Cognome e la Seconda il nome
    '-Se la Cella Excel contiene 3 stringhe separate da spazio allora la Prima è il cognome, le altre due sono il nome
    '-A prescindere dal numero di stringhe contenute , se nella cella è presente un trattino allora il trattinoa rappresenta la separazione tra gognome e nome

If Intest_Cognome_Nome = "" Or Intest_Cognome_Nome = "," Then  'se non è compilato Nome e Cognome allora interrompo
    Verifica_Prime_6_Lettere_CodiceFiscale_Con_Nome_Cliente = False
    Exit Function
End If
If Codice_Fiscale = "NN" Then  'se il codice fiscale non è necessario
    Verifica_Prime_6_Lettere_CodiceFiscale_Con_Nome_Cliente = True
    Exit Function
End If

    Dim fullText As String
    Dim parole() As String
    Dim Cognome As String
    Dim Nome As String
    Dim CF_Cognome As String
    Dim CF_Nome As String
    ' Legge il valore dalla cella "Intest_Cognome_Nome"
    fullText = Trim(Intest_Cognome_Nome) ' Trim elimina spazi inutili iniziali e finali
    
    If InStr(fullText, "-") > 0 Then ' Controlla se esiste un trattino come separatore tra cognome e nome
        parole = Split(fullText, "-")
        Cognome = Replace(parole(0), " ", "")  'I cognomi che risultano composti da più parti o comunque separati od interrotti, vengono considerati come se fossero scritti secondo un'unica ed ininterrotta successione di caratteri
        Nome = Replace(parole(1), " ", "") 'I nomi doppi, multipli o comunque composti, vengono considerati come scritti per esteso in ogni loro parte e secondo un'unica ed ininterrotta successione di caratteri.
    Else
        ' Separa il testo in base agli spazi
        parole = Split(fullText, " ")
        If UBound(parole) = 1 Then ' Se ci sono due parole
            Cognome = parole(0)
            Nome = parole(1)
        ElseIf UBound(parole) >= 2 Then ' Se ci sono almeno tre parole, per convenzione decisa da me Paolo, prende la prima come Cognome e il resto come Nome
            Cognome = parole(0)
            Nome = parole(1) & parole(2) 'le due o più parole del nome vanno unite senza spazi
        Else
            ' Se c'è solo una parola, assume che sia un errore
            Verifica_Prime_6_Lettere_CodiceFiscale_Con_Nome_Cliente = False
            Exit Function
        End If
    End If

    ' Estrai i primi 3 caratteri del CF dal Cognome e poi i successivi 3 caratteri dal Nome
    ' usando la funzione apposita a cui passo prima una stringa che dice se sto estranedo dal Cognome o Nome e poi appunto il Cognome o Nome
    CF_Cognome = UCase(Estrai_3_Caratteri_del_CF_a_Partire_dal_CognomeNome("Cognome", Cognome))

    CF_Nome = UCase(Estrai_3_Caratteri_del_CF_a_Partire_dal_CognomeNome("Nome", Nome))


    ' Confronta le prime 6 lettere del codice fiscale con le consonanti estratte
    If UCase(Left(Codice_Fiscale, 3)) <> CF_Cognome Or UCase(Left(Mid(Codice_Fiscale, 4), 3)) <> CF_Nome Then
    Verifica_Prime_6_Lettere_CodiceFiscale_Con_Nome_Cliente = False
    Else
    '    MsgBox "Le prime 6 lettere del codice fiscale sembrano corrette."
    Verifica_Prime_6_Lettere_CodiceFiscale_Con_Nome_Cliente = True
    End If
End Function

Function Estrai_3_Caratteri_del_CF_a_Partire_dal_CognomeNome(Cognome_o_Nome As String, Testo_su_cui_Estrarre As String) As String
'function chiamata dalla function Verifica_Prime_6_Lettere_CodiceFiscale_Con_Nome_Cliente
' questa funciotn lavora in modo diverso se deve estrarre da un Cognome o da un Nome
    Dim risultato As String
    Dim Consonanti As String
    Dim Vocali As String
    Dim i As Integer

    ' Inizializzazione
    Consonanti = ""
    Vocali = ""
    risultato = ""
    
    ' Separazione delle consonanti e delle vocali
    For i = 1 To Len(Testo_su_cui_Estrarre)
        If InStr(1, "BCDFGHJKLMNPQRSTVWXYZ", UCase(Mid(Testo_su_cui_Estrarre, i, 1))) > 0 Then
            Consonanti = Consonanti & UCase(Mid(Testo_su_cui_Estrarre, i, 1))
        ElseIf InStr(1, "AEIOU", UCase(Mid(Testo_su_cui_Estrarre, i, 1))) > 0 Then
            Vocali = Vocali & UCase(Mid(Testo_su_cui_Estrarre, i, 1))
        End If
    Next i
    
    ' Costruzione del risultato
    If Cognome_o_Nome = "Cognome" Then  'prendere le prime tre consonanti o aggiungere vocali
        risultato = Left(Consonanti & Vocali & "XXX", 3)
    ElseIf Cognome_o_Nome = "Nome" Then
        If Len(Consonanti) >= 4 Then
            ' Se ci sono almeno 4 consonanti, prendere la 1ª, 3ª e 4ª
            risultato = Mid(Consonanti, 1, 1) & Mid(Consonanti, 3, 1) & Mid(Consonanti, 4, 1)
        Else
            ' Altrimenti, prendere le prime tre consonanti o aggiungere vocali
            risultato = Left(Consonanti & Vocali & "XXX", 3)
        End If
    End If
        
    Estrai_3_Caratteri_del_CF_a_Partire_dal_CognomeNome = risultato
End Function

