Attribute VB_Name = "Macro_su_CC"
Public OpzioneScelta_UserFrom_Stampare As Integer
Public OpzioneScelta_Form_Spieg_Prezzo_Parapetto As Integer

Sub Inserisce_Scritta_Sconto()
'
' Inserisce la Scritta dello sconto
' ma solo se la cella è vuota e compresa nell'intervallo delle celle modificabili
Lingua = Range("Lingua").Value
If Intersect(Range(LetteraColonna(Range("Area_Codici").Column) & Selection.Row), Range("Area_Codici")) Is Nothing Then
    MsgBox ("Non si può scrivere in questa riga")
ElseIf Range("D" & Selection.Row) = "" Then
    If Lingua = "EN" Then
     Range("D" & Selection.Row).FormulaR1C1 = "Discount applied:"
    ElseIf (Lingua = "FR" Or Lingua = "FR Cinius Sarl") Then
     Range("D" & Selection.Row).FormulaR1C1 = "Remise appliquée:"
    Else
     Range("D" & Selection.Row).FormulaR1C1 = "Sconto applicato:"
    End If
    Range("C" & Selection.Row).FormulaR1C1 = 1
Else
    MsgBox ("La cella contiene già un testo, cancellarlo prima di procedere")
End If
End Sub
Sub Inserisce_Scritta_Spedizione_a_Montatore()
'
' Inserisce la Scritta della spedizione a montatore
' ma solo se la cella è vuota e compresa nell'intervallo delle celle modificabili
Lingua = Range("Lingua").Value
If Intersect(Range(LetteraColonna(Range("Area_Codici").Column) & Selection.Row), Range("Area_Codici")) Is Nothing Then
    MsgBox ("Non si può scrivere in questa riga")
ElseIf Range("D" & Selection.Row) = "" Then
    If Lingua = "EN" Then
     Range("D" & Selection.Row).FormulaR1C1 = "Shipment to the installer:"
    ElseIf (Lingua = "FR" Or Lingua = "FR Cinius Sarl") Then
     Range("D" & Selection.Row).FormulaR1C1 = "Livraison à l'installateur:"
    Else
     Range("D" & Selection.Row).FormulaR1C1 = "Spedizione al montatore:"
    End If
    Range("C" & Selection.Row).FormulaR1C1 = 1
Else
    MsgBox ("La cella contiene già un testo, cancellarlo prima di procedere")
End If
End Sub
Sub Inserisce_Scritta_Rateizzazione()
'
' Inserisce la Scritta della Rateizzazione
' ma solo se la cella è vuota e compresa nell'intervallo delle celle modificabili
Lingua = Range("Lingua").Value
If Intersect(Range(LetteraColonna(Range("Area_Codici").Column) & Selection.Row), Range("Area_Codici")) Is Nothing Then
    MsgBox ("Non si può scrivere in questa riga")
ElseIf Range("D" & Selection.Row) = "" Then
    If Lingua = "EN" Then
     'Range("D" & Selection.Row).FormulaR1C1 = "Possible instalments, 20 instalments (subject to financial approval)"
     MsgBox ("La rateizzazione è permessa solo in Italia")
    ElseIf (Lingua = "FR" Or Lingua = "FR Cinius Sarl") Then
     ' Range("D" & Selection.Row).FormulaR1C1 = "Possible rééchelonnement, 20 tranches (soumises d'approbation financière)"
     MsgBox ("La rateizzazione è permessa solo in Italia")
    Else
     Range("D" & Selection.Row).FormulaR1C1 = "Possibile rateizzazione - chiedere informazioni (salvo approvaz. della finanziaria)"
    End If
Else
    MsgBox ("La cella contiene già un testo, cancellarlo prima di procedere")
End If
End Sub
Sub Inserisce_Scritta_Legno_Grezzo()
'
' Inserisce la Scritta del legno grezzo
' ma solo se la cella è vuota e compresa nell'intervallo delle celle della merce
Lingua = Range("Lingua").Value
If Intersect(Range(LetteraColonna(Range("Area_Codici").Column) & Selection.Row), Range("Area_Codici")) Is Nothing Then
    MsgBox ("Non si può scrivere in questa riga")
ElseIf Range("D" & Selection.Row) = "" Then
    If Lingua = "EN" Then
     Range("D" & Selection.Row).FormulaR1C1 = "Unless specified, our products are made of uncolored polished wood"
    ElseIf (Lingua = "FR" Or Lingua = "FR Cinius Sarl") Then
     Range("D" & Selection.Row).FormulaR1C1 = "Sauf indication contraire, nos produits sont en bois brut non teinté"
    Else
     Range("D" & Selection.Row).FormulaR1C1 = "Se non specificato, i nostri prodotti sono in legno levigato non colorato"
    End If
Else
    MsgBox ("La cella contiene già un testo, cancellarlo prima di procedere")
End If
End Sub
Sub Inserisce_Scritta_Costo_Consegna_da_Concordare()
' MACRO PER ORA NON UTILIZZATA NELLE NUOVE CONFERME ORDINE
' Inserisce la Scritta nelle Note ma solo se la cella è vuota
Dim Tempi_Produzione As String
Dim Frase_da_Scrivere As String
Lingua = Range("Lingua").Value
Tempi_Produzione = InputBox("Immettere tempi di produzione in mesi" & vbCrLf & "(esempio: 2/3)" & vbCrLf & "Se i tempi di produzione sono inferiori al mese immettere qualsiasi valore e poi correggere la frase risultante", "", "3")
If (Tempi_Produzione = "" Or Tempi_Produzione = "0" Or IsNumeric(Left(Tempi_Produzione, 1)) = False) Then
    MsgBox ("valore non corretto, ripetere il comando!!")
    Exit Sub
End If
If Tempi_Produzione = "1" Then
        If Lingua = "EN" Then
            Tempi_Produzione = Tempi_Produzione & " month"
        ElseIf (Lingua = "FR" Or Lingua = "FR Cinius Sarl") Then
            Tempi_Produzione = Tempi_Produzione & " mois"
        Else
            Tempi_Produzione = Tempi_Produzione & " mese"
        End If
    Else:
        If Lingua = "EN" Then
            Tempi_Produzione = Tempi_Produzione & " months"
        ElseIf (Lingua = "FR" Or Lingua = "FR Cinius Sarl") Then
            Tempi_Produzione = Tempi_Produzione & " mois"
        Else
            Tempi_Produzione = Tempi_Produzione & " mesi"
        End If
End If

If Range("Note_Cliente") = "" Then
        If Lingua = "EN" Then
            Frase_da_Scrivere = "Any Delivery and assembly cost to be agreed on the basis of the address and apartment floor. Production time about " & Tempi_Produzione & ". To put the goods on the production list, a 30% deposit is required. To just fix the offer for a period of 4 months, a 10% down payment is required instead"
        ElseIf (Lingua = "FR" Or Lingua = "FR Cinius Sarl") Then
            Frase_da_Scrivere = "Le prix d'une éventuelle livraison et de l'installation dépend du lieu de livraison et du nombre d'étages. Le délai de fabrication est de " & Tempi_Produzione & ". Pour que la commande soit mise en attente sur la chaîne de fabrication, un acompte de 30% est demandé. Pour simplement réserver l'offre, pour une période de 4 mois, il est demandé au lieu de cela un acompte de 10 %"
        Else
            Frase_da_Scrivere = "Costo eventuale consegna e montaggio da concordare in base all'indirizzo e piano appartamento. Tempo produzione " & Tempi_Produzione & " circa. Per mettere la merce in lista di produzione si richiede un acconto del 30%. Per solo fissare l'offerta per un periodo di 4 mesi, si richiede invece un acconto del 10%"
        End If
        Range("Note_Cliente").FormulaR1C1 = Frase_da_Scrivere
    Else
        MsgBox ("La cella delle Note contiene già un testo, cancellarlo prima di procedere")
End If
End Sub

Sub Inserisce_Scritta_Costo_Montaggio_Con_Personale_Esterno()
'
' Inserisce la Scritta nelle Note ma solo se la cella è vuota
Dim Tempi_Produzione As String
Dim Frase_da_Scrivere As String
Lingua = Range("Lingua").Value
Tempi_Produzione = InputBox("Immettere tempi di produzione in mesi" & vbCrLf & "(esempio: 2/3)" & vbCrLf & "Se i tempi di produzione sono inferiori al mese immettere qualsiasi valore e poi correggere la frase risultante", "", "3")
If (Tempi_Produzione = "" Or Tempi_Produzione = "0" Or IsNumeric(Left(Tempi_Produzione, 1)) = False) Then
    MsgBox ("valore non corretto, ripetere il comando!!")
    Exit Sub
End If
If Tempi_Produzione = "1" Then
        If Lingua = "EN" Then
            Tempi_Produzione = Tempi_Produzione & " month"
        ElseIf (Lingua = "FR" Or Lingua = "FR Cinius Sarl") Then
            Tempi_Produzione = Tempi_Produzione & " mois"
        Else
            Tempi_Produzione = Tempi_Produzione & " mese"
        End If
    Else:
        If Lingua = "EN" Then
            Tempi_Produzione = Tempi_Produzione & " months"
        ElseIf (Lingua = "FR" Or Lingua = "FR Cinius Sarl") Then
            Tempi_Produzione = Tempi_Produzione & " mois"
        Else
            Tempi_Produzione = Tempi_Produzione & " mesi"
        End If
End If

If Range("Note_Cliente") = "" Then
        If Lingua = "EN" Then
            Frase_da_Scrivere = "Cost of any assembly with personnel external to Cinius to be agreed and to be paid directly to the company carrying out the service. To put the goods on the production list, a 30% deposit is required. To just fix the offer for a period of 4 months, a 10% down payment is required instead. Production time about approximately " & Tempi_Produzione & " (August excluded) starting from the date of the 30% deposit and only when all information such as measurements and other details have been defined."
        ElseIf (Lingua = "FR" Or Lingua = "FR Cinius Sarl") Then
            Frase_da_Scrivere = "Les prix d'une éventuelle installation effectués par un prestataire sont à régler directement au prestataire intervenant. Pour que la commande soit mise en attente sur la chaîne de fabrication, un acompte de 30% est demandé. Pour simplement réserver l'offre, pour une période de 4 mois, il est demandé au lieu de cela un acompte de 10 %. Le délai de fabrication est de environ " & Tempi_Produzione & " (août exclu) à compter de la date de l'acompte de 30% et seulement lorsque toutes les informations telles que les mesures et autres auront été définies."
        Else
            Frase_da_Scrivere = "Costo eventuale montaggio al piano con personale esterno alla Cinius a carico del cliente, da corrispondere alla ditta che effettua il servizio. Per inserire la merce in lista di produzione si richiede un acconto del 30%. Per solo fissare l'offerta per un periodo di 4 mesi, si richiede invece un acconto del 10%. Tempo produzione " & Tempi_Produzione & " circa (Agosto escluso) a partire dalla data dell'acconto del 30% e solo quando tutte le informazioni come misure ed altro sono state definite."
        End If
        Range("Note_Cliente").FormulaR1C1 = Frase_da_Scrivere
    Else
        MsgBox ("La cella delle Note contiene già un testo, cancellarlo prima di procedere")
End If
End Sub
Sub Inserisce_Scritta_Reso_Mobili_Cinius_Usati_con_Valutazione()
' Inserisce la Scritta
' ma solo se la cella è vuota e compresa nell'intervallo delle celle della merce
Lingua = Range("Lingua").Value
Dim Importo_Valutazione_Usato As String
Dim Frase_da_Scrivere As String
Cognome = Replace(Range("Cognome").Value, " ", "")
Cognome = Replace(Cognome, ".", "-")
Cognome = Replace(Cognome, ",", "-")
Nome = Replace(Range("Nome").Value, " ", "")
Nome = Replace(Nome, ".", "-")
Nome = Replace(Nome, ",", "-")
Riga_Nella_CC = Selection.Row
Prefisso = "RES" & Left(Cognome, 5)
If Left(Nome, 2) <> "" Then
    Suffisso = "-" & Left(Nome, 2)
    Else: Suffisso = "-" & Riga_Nella_CC  ' una volta era Suffisso = "-" & Right(Cognome, 2)
End If
If Intersect(Range(LetteraColonna(Range("Area_Codici").Column) & Selection.Row), Range("Area_Codici")) Is Nothing Then
    MsgBox ("Non si può scrivere in questa riga")
ElseIf (Range("D" & Selection.Row) = "" And Range("B" & Selection.Row) = "") Then
    Range("B" & Selection.Row).Select
    ActiveCell.FormulaR1C1 = UCase(Left(ActiveCell.Offset(-1, 0).Value, 5) & Prefisso & "-" & Format(Now, "DDMM") & Suffisso)
    Range("l" & Selection.Row).Select
    ActiveCell.FormulaR1C1 = ""
    Range("c" & Selection.Row).Select
    ActiveCell.FormulaR1C1 = 1
    Importo_Valutazione_Usato = InputBox("Immettere l'importo di valutazione dell'usato", "", "")
    If (Importo_Valutazione_Usato = "" Or Importo_Valutazione_Usato = "0" Or IsNumeric(Left(Importo_Valutazione_Usato, 1)) = False) Then
        MsgBox ("valore non corretto, ripetere il comando!!")
        Exit Sub
    End If
    If Lingua = "EN" Then
        Frase_da_Scrivere = "Il cliente intende vendere a Cinius il suo bene per un valore di Euro: " & Importo_Valutazione_Usato & " come da dichiarazione allegata"
    ElseIf (Lingua = "FR" Or Lingua = "FR Cinius Sarl") Then
        Frase_da_Scrivere = "Il cliente intende vendere a Cinius il suo bene per un valore di Euro: " & Importo_Valutazione_Usato & " come da dichiarazione allegata"
    Else
        Frase_da_Scrivere = "Il cliente intende vendere a Cinius il suo bene per un valore di Euro: " & Importo_Valutazione_Usato & " come da dichiarazione allegata"
' frase vecchia        Frase_da_Scrivere = "Reso Mobili Cinius Usati con Valutazione di Euro: " & Importo_Valutazione_Usato & " come da dichiarazione allegata"
    End If
    Range("D" & Selection.Row).FormulaR1C1 = Frase_da_Scrivere
Else
    MsgBox ("La cella contiene già un testo, cancellarlo prima di procedere")
End If

End Sub


Sub Inserisce_Scritta_Curvatura_Ante()
'
' Inserisce la Scritta nelle Note ma solo se 3 celle sono vuote
Dim Lettera_Col_Descrizione As String
'prima di attivare il forme verifico che sono nell'area giusta e c'è abbastanza spazio
Lettera_Col_Descrizione = Range("[Macro.xls]Macro1!Col_M_Conf_T")
Lingua = Range("Lingua").Value
If Intersect(Range(LetteraColonna(Range("Area_Codici").Column) & Selection.Row), Range("Area_Codici")) Is Nothing Then
    MsgBox ("Non si può scrivere in questa riga")
    Exit Sub
Else
    ' Controlla se la terza riga sotto la cella selezionata è all'interno di Area_Codici e le celle sotto sono vuote
    If Intersect(Range(LetteraColonna(Range("Area_Codici").Column) & (Selection.Row + 2)), Range("Area_Codici")) Is Nothing Then
        MsgBox ("Per inserire questa dicitura sono necessarie 3 righe consecutive vuote")
        Exit Sub
    ElseIf (Range(Lettera_Col_Descrizione & Selection.Row) <> "" Or Range(Lettera_Col_Descrizione & Selection.Row + 1) <> "" Or Range(Lettera_Col_Descrizione & Selection.Row + 2) <> "") Then
        MsgBox ("Per inserire questa dicitura sono necessarie 3 righe consecutive vuote")
        Exit Sub
    End If
End If
If Lingua = "EN" Then
    Range("D" & Selection.Row).FormulaR1C1 = "Note: wooden doors, by their nature sensitive to changes in temperature"
    Range("D" & Selection.Row + 1).FormulaR1C1 = "and humidity, may have a more or less accentuated curvature, but this"
    Range("D" & Selection.Row + 2).FormulaR1C1 = "this does not in any way constitute a lack of conformity of the goods"
ElseIf (Lingua = "FR" Or Lingua = "FR Cinius Sarl") Then
    Range("D" & Selection.Row).FormulaR1C1 = "Note: Les portes coulissantes en bois sont sujettes à subir les variations"
    Range("D" & Selection.Row + 1).FormulaR1C1 = "de températures et d'humidité en se courbant plus ou moins. Néanmoins,"
    Range("D" & Selection.Row + 2).FormulaR1C1 = "cela ne constitue en aucune façon un défaut de conformité du produit."
Else
    Range("D" & Selection.Row).FormulaR1C1 = "Nota: le ante in legno, per sua natura sensibile ai cambiamenti di temperatura"
    Range("D" & Selection.Row + 1).FormulaR1C1 = "ed umidità, possono presentare una curvatura più o meno accentuata"
    Range("D" & Selection.Row + 2).FormulaR1C1 = "ma che non costituisce in alcun modo un difetto di conformità del bene."
End If


End Sub
Sub Inserisce_Scritta_Parapetto()
'
' Inserisce la Scritta nelle Note ma solo se x righe sono vuote
Dim Num_righe_necessarie As Integer
Num_righe_necessarie = 2
Dim Lettera_Col_Descrizione As String
'prima di attivare il forme verifico che sono nell'area giusta e c'è abbastanza spazio
Lettera_Col_Descrizione = Range("[Macro.xls]Macro1!Col_M_Conf_T")
Lingua = Range("Lingua").Value
If Intersect(Range(LetteraColonna(Range("Area_Codici").Column) & Selection.Row), Range("Area_Codici")) Is Nothing Then
    MsgBox ("Non si può scrivere in questa riga")
    Exit Sub
Else
    ' Controlla se la riga ultima di quelle necessarie alla descrizione è all'interno di Area_Codici e le celle sotto sono vuote
    If Intersect(Range(LetteraColonna(Range("Area_Codici").Column) & (Selection.Row + Num_righe_necessarie - 1)), Range("Area_Codici")) Is Nothing Then
        MsgBox ("Per inserire questa dicitura sono necessarie " & Num_righe_necessarie & " righe consecutive vuote")
        Exit Sub
'    ElseIf (Range(Lettera_Col_Descrizione & Selection.Row) <> "" Or Range(Lettera_Col_Descrizione & Selection.Row + 1) <> "" Or Range(Lettera_Col_Descrizione & Selection.Row + 2) <> "") Then
'        MsgBox ("Per inserire questa dicitura sono necessarie " & Num_righe_necessarie & " righe consecutive vuote")
    Else 'controllo che la descrizione sia vuota nelle x celle successive
        For i = 0 To Num_righe_necessarie - 1
            If Range(Lettera_Col_Descrizione & Selection.Row + i) <> "" Then
                MsgBox ("Per inserire questa dicitura sono necessarie " & Num_righe_necessarie & " righe consecutive vuote")
                Exit Sub
            End If
        Next i
    End If
End If
If Lingua = "EN" Then
    Range("D" & Selection.Row).FormulaR1C1 = "NOTE: The bed includes the parapet(s); it's important to read the"
    Range("D" & Selection.Row + 1).FormulaR1C1 = "relevant information in the contract ""Information on safety railings"""
ElseIf (Lingua = "FR" Or Lingua = "FR Cinius Sarl") Then
    Range("D" & Selection.Row).FormulaR1C1 = "NOTE: Le lit comprend le(s) rambarde(s). Il est important de lire la note"
    Range("D" & Selection.Row + 1).FormulaR1C1 = "informative sur la bon de commande ""Informations sur les parapets"""
Else
    Range("D" & Selection.Row).FormulaR1C1 = "NOTA: Il letto comprende il/i parapetti; è importante leggere la relativa"
    Range("D" & Selection.Row + 1).FormulaR1C1 = "informativa presente nel contratto ""Informativa sui Parapetti"""
End If

End Sub
Sub Inserisce_Scritta_Parapetto_Scale()
'
' Inserisce la Scritta ma solo se x righe sono vuote
Dim Num_righe_necessarie As Integer
Num_righe_necessarie = 2
Dim Lettera_Col_Descrizione As String
'prima di attivare il forme verifico che sono nell'area giusta e c'è abbastanza spazio
Lettera_Col_Descrizione = Range("[Macro.xls]Macro1!Col_M_Conf_T")
Lingua = Range("Lingua").Value
If Intersect(Range(LetteraColonna(Range("Area_Codici").Column) & Selection.Row), Range("Area_Codici")) Is Nothing Then
    MsgBox ("Non si può scrivere in questa riga")
    Exit Sub
Else
    ' Controlla se la riga ultima di quelle necessarie alla descrizione è all'interno di Area_Codici e le celle sotto sono vuote
    If Intersect(Range(LetteraColonna(Range("Area_Codici").Column) & (Selection.Row + Num_righe_necessarie - 1)), Range("Area_Codici")) Is Nothing Then
        MsgBox ("Per inserire questa dicitura sono necessarie " & Num_righe_necessarie & " righe consecutive vuote")
        Exit Sub
    Else 'controllo che la descrizione sia vuota nelle x celle successive
        For i = 0 To Num_righe_necessarie - 1
            If Range(Lettera_Col_Descrizione & Selection.Row + i) <> "" Then
                MsgBox ("Per inserire questa dicitura sono necessarie " & Num_righe_necessarie & " righe consecutive vuote")
                Exit Sub
            End If
        Next i
    End If
End If
If Lingua = "EN" Then
    Range("D" & Selection.Row).FormulaR1C1 = "To ensure safety, please specify if the ladder will be installed in areas with"
    Range("D" & Selection.Row + 1).FormulaR1C1 = "open steps/sides, so we can assess the specific railing requirements."
ElseIf (Lingua = "FR" Or Lingua = "FR Cinius Sarl") Then
    Range("D" & Selection.Row).FormulaR1C1 = "Afin d'assurer la sécurité, indiquez si l'échelle sera installée dans des zones"
    Range("D" & Selection.Row + 1).FormulaR1C1 = "avec marches ou côtés ouverts pour déterminer les garde-corps adaptés."
Else
    Range("D" & Selection.Row).FormulaR1C1 = "Per garantire la sicurezza, La preghiamo di indicare se la scala sarà installata"
    Range("D" & Selection.Row + 1).FormulaR1C1 = "in zone con gradini/lati aperti, in modo da valutare i parapetti necessari."
End If

End Sub
Sub Inserisce_Scritta_Spiegazione_Prezzo_Parapetto()
'
' Inserisce la Scritta ma solo se x righe sono vuote
Dim Num_righe_necessarie As Integer
Num_righe_necessarie = 3
Dim Lettera_Col_Descrizione As String
'prima di attivare il form verifico che sono nell'area giusta e c'è abbastanza spazio
Lettera_Col_Descrizione = Range("[Macro.xls]Macro1!Col_M_Conf_T")
Lingua = Range("Lingua").Value
If Intersect(Range(LetteraColonna(Range("Area_Codici").Column) & Selection.Row), Range("Area_Codici")) Is Nothing Then
    MsgBox ("Non si può scrivere in questa riga")
    Exit Sub
Else
    ' Controlla se la riga ultima di quelle necessarie alla descrizione è all'interno di Area_Codici e le celle sotto sono vuote
    If Intersect(Range(LetteraColonna(Range("Area_Codici").Column) & (Selection.Row + Num_righe_necessarie - 1)), Range("Area_Codici")) Is Nothing Then
        MsgBox ("Per inserire questa dicitura sono necessarie " & Num_righe_necessarie & " righe consecutive vuote")
        Exit Sub
    Else 'controllo che la descrizione sia vuota nelle x celle successive
        For i = 0 To Num_righe_necessarie - 1
            If Range(Lettera_Col_Descrizione & Selection.Row + i) <> "" Then
                MsgBox ("Per inserire questa dicitura sono necessarie " & Num_righe_necessarie & " righe consecutive vuote")
                Exit Sub
            End If
        Next i
    End If
End If
If Lingua = "EN" Then
    Range("D" & Selection.Row).FormulaR1C1 = "For safety reasons, railings are mandatory and an integral part of the product."
    Range("D" & Selection.Row + 1).FormulaR1C1 = "They are listed separately for transparency, as they may vary in type, quantity."
    Range("D" & Selection.Row + 2).FormulaR1C1 = "and value - useful also for any future replacements.."
ElseIf (Lingua = "FR" Or Lingua = "FR Cinius Sarl") Then
    Range("D" & Selection.Row).FormulaR1C1 = "Pour des raisons de sécurité, les garde-corps sont obligatoires et font partie"
    Range("D" & Selection.Row + 1).FormulaR1C1 = "du produit. Ils sont indiqués séparément car leur type, quantité et valeur peuvent"
    Range("D" & Selection.Row + 2).FormulaR1C1 = "varier selon le projet - information utile également en cas de remplacement."
Else
    Range("D" & Selection.Row).FormulaR1C1 = "Per motivi di sicurezza, i parapetti sono obbligatori e parte integrante del"
    Range("D" & Selection.Row + 1).FormulaR1C1 = "prodotto. Sono indicati a parte per trasparenza, poiché variano per tipo,"
    Range("D" & Selection.Row + 2).FormulaR1C1 = "quantità e valore - utile anche per eventuali sostituzioni."
End If

End Sub

Sub Inserisce_Subtotale()
'
' Inserisce Subtotale nella Conferma Ordine
' ma solo se la cella è vuota ed è compresa nell'intervallo delle celle della merce
Lingua = Range("Lingua").Value
If Intersect(Range(LetteraColonna(Range("Area_Codici").Column) & Selection.Row), Range("Area_Codici")) Is Nothing Then
    MsgBox ("Non si può scrivere in questa riga")
ElseIf Range("D" & Selection.Row) = "" And Range("B" & Selection.Row) = "" Then
        Range("B" & Selection.Row).FormulaR1C1 = "SUBTOTALE"
        Range("C" & Selection.Row).FormulaR1C1 = ""
            If Lingua = "EN" Then
                Range("D" & Selection.Row).FormulaR1C1 = "Subtotal"
            ElseIf (Lingua = "FR" Or Lingua = "FR Cinius Sarl") Then
                Range("D" & Selection.Row).FormulaR1C1 = "Subtotal"
            Else
                Range("D" & Selection.Row).FormulaR1C1 = "Totale Parziale"
            End If
Else
    MsgBox ("La cella contiene già un testo, cancellarlo prima di procedere")
End If
End Sub

Sub Modalità_Stampa_Preventivo()
' in quest modalità vengono sovrascritte tutte le ultime righe dela Conferma d'ordine
    ActiveSheet.Shapes.Range(Array("Rett_Up", "Rett_Up2", "Venditore", "Venditore_Nome")).Select
    With Selection
    
     'Rettangoli bianchi e solidi
     .ShapeRange.Fill.Visible = msoTrue
     .ShapeRange.Fill.Solid
     .ShapeRange.Fill.ForeColor.SchemeColor = 9
     
     'Porta in primo piano
     .ShapeRange.ZOrder msoBringToFront
     
     ' colorazione del testo automatica
     .Font.ColorIndex = xlAutomatic
     
     ' dimensione testo
     .Font.Size = 9
     
     ' rendi l'oggetto stampabile
     .PrintObject = True
     
    End With
    Range("A1").Select
End Sub

Sub Modalità_Stampa_CC_normale()
    ActiveSheet.Shapes.Range(Array("Rett_Up", "Rett_Up2", "Venditore", "Venditore_Nome")).Select
    With Selection
    
     'Rettangoli trasparenti
     .ShapeRange.Fill.Visible = msoFalse
     
     'Porta in secondo piano
     .ShapeRange.ZOrder msoSendToBack
     
     ' colorazione del testo bianca
     .Font.ColorIndex = 2
     
     ' dimensione testo minima
     .Font.Size = 1
     
     ' rendi l'oggetto NON stampabile
     .PrintObject = False
     
    End With
    Range("A1").Select
End Sub

Sub Inserisci_Elimina_Righe_Conferma_Ordine(Modalità As String)
' macro per inserire od "eliminare" righe sulla conferma ordine
' questa macro è stata ideata da Paolo e creata in parte facendomi aiutare per la sintassi da Gemini
    Application.ScreenUpdating = False
    If Range("Merce_Assegnata") <> "" Then
    MsgBox "Attenzione! questa Conferma Ordine è già stata assegnata.  Spostare le righe potrebbe poi rendere meno efficiente il sistema di scarico automatico delle DDT"
    End If
    Dim NumRigheDaSlittare As Long
    NumRigheDaSlittare = Selection.Rows.Count 'Definisco come NumRigheDaSlittare il numero di righe attualmente selezionate (se ad esempio sono selez. 3 righe dovrò slittare di tre righe)
    
    Dim PrimaRigaSelezione As Long
    PrimaRigaSelezione = Selection.Row
    
    Dim UltimaRigaSelezione As Long
    UltimaRigaSelezione = PrimaRigaSelezione + NumRigheDaSlittare - 1
    
    Dim PrimaRigaAreaCodici As Long
    PrimaRigaAreaCodici = Range("Area_Codici").Row
    
    Dim UltimaRigaAreaCodici As Long
    UltimaRigaAreaCodici = Range("Area_Codici").Rows.Count + Range("Area_Codici").Row - 1
    
    ' Trova l'ultima riga con valore in ciascuna area e determina il massimo
    ' se non ci sono valori in una data area il comando Find(What:="*"  etc. etc. da errore, in tal caso pongo come Ultima riga con valore la prima riga dell'area
    Dim UltimaRigaConValoreArea_Codici As Long
    Dim UltimaRigaConValoreArea_N_Pezzi As Long
    Dim UltimaRigaConValoreArea_Descrizioni As Long
    On Error Resume Next
    UltimaRigaConValoreArea_Codici = Range("Area_Codici").Find(What:="*", After:=Range("Area_Codici").Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious).Row
    If Err.Number <> 0 Then
        UltimaRigaConValoreArea_Codici = Range("Area_Codici").Cells(1, 1).Row
    End If
    On Error GoTo 0 ' Riavvia la gestione degli errori standard
    On Error Resume Next
    UltimaRigaConValoreArea_N_Pezzi = Range("Area_N_Pezzi").Find(What:="*", After:=Range("Area_N_Pezzi").Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious).Row
    If Err.Number <> 0 Then
        UltimaRigaConValoreArea_N_Pezzi = Range("Area_N_Pezzi").Cells(1, 1).Row
    End If
    On Error GoTo 0 ' Riavvia la gestione degli errori standard
    On Error Resume Next
    UltimaRigaConValoreArea_Descrizioni = Range("Area_Descrizioni").Find(What:="*", After:=Range("Area_Descrizioni").Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, SearchOrder:=xlByRows, SearchDirection:=xlPrevious).Row
    If Err.Number <> 0 Then
        UltimaRigaConValoreArea_Descrizioni = Range("Area_Descrizioni").Cells(1, 1).Row
    End If
    On Error GoTo 0 ' Riavvia la gestione degli errori standard
    
    Dim UltimaRigaConValore As Long
    UltimaRigaConValore = Application.Max(UltimaRigaConValoreArea_Codici, UltimaRigaConValoreArea_N_Pezzi, UltimaRigaConValoreArea_Descrizioni)
  
    ' controllo che la selezione  corrente sia fatta da righe contigue (se la selezione non è continua la macro non può funzionare)
    If Selection.Areas.Count > 1 Then
        MsgBox "Seleziona un intervallo di celle contiguo.", vbExclamation
        Exit Sub
    End If

     ' Controlla se la selezione è all'interno dell'area dei codici
    If Not (PrimaRigaSelezione >= PrimaRigaAreaCodici And UltimaRigaSelezione <= UltimaRigaAreaCodici) Then
        MsgBox "La selezione deve essere all'interno dell'area dei codici.", vbExclamation
        Exit Sub
    End If
    
  
   Dim Riga_del_Ciclo As Long
   
   If Modalità = "Inserimento" Then  'caso: Inserimento righe
        'calcolo se c'è spazio per slittare le righe presenti
        If Not (UltimaRigaAreaCodici - UltimaRigaConValore >= NumRigheDaSlittare) Then
            MsgBox "Non ci sono righe sufficienti libere per spostare quelle attuali.", vbExclamation
            Exit Sub
        End If
        ' sproteggo il foglio
        Application.Run Range("Macro.xls!Sproteggi_Foglio")
        For Riga_del_Ciclo = UltimaRigaConValore * 1 To PrimaRigaSelezione * 1 Step -1
            Slitta_Riga Riga_del_Ciclo, Riga_del_Ciclo + NumRigheDaSlittare
        Next Riga_del_Ciclo
        ' Proteggo il foglio
        Application.Run Range("Personal.xls!Proteggi")
   
   ElseIf Modalità = "Eliminazione" Then  'caso: Eliminazione righe
        'avviso che le celle selezionate verranno Eliminate
        If MsgBox("Sei sicuro di voler eliminare le celle selezionate?", vbYesNo, "Conferma eliminazione") = vbNo Then Exit Sub
        ' sproteggo il foglio
        Application.Run Range("Macro.xls!Sproteggi_Foglio")
        For Riga_del_Ciclo = UltimaRigaSelezione + 1 To UltimaRigaConValore
            Slitta_Riga Riga_del_Ciclo, Riga_del_Ciclo - NumRigheDaSlittare
        Next Riga_del_Ciclo
        ' Proteggo il foglio
        Application.Run Range("Personal.xls!Proteggi")

   End If
   
End Sub

Sub Slitta_Riga(Riga_Da As Long, Riga_A As Long)
    ' sub richiamata da Inserisci_Elimina_Righe_Conferma_Ordine per slittare i valori tra due righe
    ' questa macro è stata ideat da Paolo e creata in parte facendomi aiutare per la sintassi da Gemini
    Dim colonneDaCopiare As Variant
    colonneDaCopiare = Array("A", "B", "C", "G", "H", "I", "L", "T", "U")
    colonneUniteDaCopiare = Array("D:F") ' per le colonne unite la procedura è diversa quindi vanno differenziate

    ' Copia le celle non unite  dalla riga "Riga_Da" alla riga "Riga_A" e cancella quelle nella Riga_Da
    Dim colonna As Variant
    For Each colonna In colonneDaCopiare
        Range(colonna & Riga_A).Value = Range(colonna & Riga_Da).Value
        Range(colonna & Riga_Da).ClearContents
    Next colonna
    
    ' per le celle unite opero in modo diverso, per  ogni gruppo di celle unite slitto solo la prima cella
    ' mentre per cancellarne il contenuto lo pongo = "" su tutte le celle una ad una
    Dim colonna_unita As Variant
    For Each colonna_unita In colonneUniteDaCopiare
        PrimaColonna = Left(colonna_unita, InStr(colonna_unita, ":") - 1) ' Estraggo la lettera della prima colonna
        Range(PrimaColonna & Riga_A).Value = Range(PrimaColonna & Riga_Da).Value
        ' cancello tutte le singole celle unite una alla volta
        Dim col As Variant
            For Each col In Range(colonna_unita).Columns
            Cells(Riga_Da, col.Column).Value = ""
        Next col
    Next colonna_unita
    Range("A" & Riga_Da) = True
End Sub

Sub Rendi_Modificabile_Cod_Descr_Prezzo_di_un_Prodotto_Standard()
    ' macro creata il 26/11/2024 con l'aiuto di chapgtp
    ' serve in pratica per far si che in una conferma ordine
    ' un prodotto standard , quindi con codice descrizione e prezzo fissi non modificabili (ottenuti cliccando lo smile dopo aver inserito il codice)
    ' può diventare un prodotto customizzato , quindi con codice descrizione e prezzo modificabili
    ' la macro in sostanza modifica leggermente il codice del prodotto standard e rende i prezzi e descrizione modificabili
    
    Dim Col_Cod As Integer
    Dim Col_Descr As Integer
    Dim Col_P_Cons As Integer
    Dim Col_P_Pieno As Integer
    Dim Col_P_Pieno_2 As Integer
    
    ' Inserisci i numeri di colonna desiderati
    Col_Cod = Range("[Macro.xls]Macro1!Col_Cod_Conf")
    Col_Descr = Range("[Macro.xls]Macro1!Col_M_Conf")
    Col_P_Cons = Range("[Macro.xls]Macro1!Col_P_Consigl_Conf")
    Col_P_Pieno = Range("[Macro.xls]Macro1!Col_P_Pieno_Conf_Autom")
    Col_P_Pieno_Modif = Range("[Macro.xls]Macro1!Col_P_Pieno_Conf")  ' COLONNA PREZZO PIENO MODIFICABILE
    
    Dim PrimaRigaAreaCodici As Long
    PrimaRigaAreaCodici = Range("Area_Codici").Row
    
    Dim UltimaRigaAreaCodici As Long
    UltimaRigaAreaCodici = Range("Area_Codici").Rows.Count + Range("Area_Codici").Row - 1
    
    ' Ottieni il numero della riga attiva
    Dim currentRow As Long
    currentRow = ActiveCell.Row
    
    ' Controlla se la selezione è all'interno dell'area dei codici
    If Not (currentRow >= PrimaRigaAreaCodici And currentRow <= UltimaRigaAreaCodici) Then
        MsgBox "La selezione deve essere all'interno dell'area dei codici.", vbExclamation
        Exit Sub
    End If
    
    ' se esite già un prezzo Pieno modificabile allora la macro non fa nulla
    If Cells(currentRow, Col_P_Pieno_Modif).Value = "" Then
        Application.Run Range("Macro.xls!Sproteggi_Foglio")
        
        ' Aggiunge "-" e il numero della riga al testo nella cella della colonna Col_Cod
        If Cells(currentRow, Col_Cod).Value <> "" Then
            Cells(currentRow, Col_Cod).Value = Cells(currentRow, Col_Cod).Value & "-" & Left(Range("Cognome").Value, 3) & currentRow
        End If

        ' Aggiunge "PROVVISORIO" alla descrizione
        Cells(currentRow, Col_Descr).Value = "PROVVISORIO " & Cells(currentRow, Col_Descr).Value
        
        ' Cancella il contenuto della cella nella colonna Col_P_Cons
        Cells(currentRow, Col_P_Cons).ClearContents

        ' Copia il valore della cella in Col_P_Pieno alla cella in Col_P_Pieno_Modif
        Cells(currentRow, Col_P_Pieno_Modif).Value = Cells(currentRow, Col_P_Pieno).Value

        ' 4. Cancella il valore della cella in Col_P_Pieno
        Cells(currentRow, Col_P_Pieno).ClearContents
        Application.Run Range("Macro.xls!Proteggi_Foglio")
        
    End If

End Sub
Function Trova_se_manca_Nota_Parapetto() As Boolean
' questa FUNCTION  creata con l'aiuto di Gemini
'serve per controllare che nella conferma ordine ci siano le note rigurdanti il parapetto nel caso di ordini di letti che lo prevedono
' riporta vero o falso a seconda che voglio in ogni caso procedere a stampare

Trova_se_manca_Nota_Parapetto = True

'per prima cosa verifico se nella CC è definita l'area "Area_Descrizioni", se non è definita non faccio nulla
Dim rng As Range

On Error Resume Next
Set rng = Range("Area_Descrizioni")
On Error GoTo 0 'ripristina il controllo degli errori
If rng Is Nothing Then
    MsgBox ("Questo file con contiene la definizione dell' ""Area_Descrizioni"", quindi non sarà fatta la verifica sulla dicitura dei Parapetti")
    Trova_se_manca_Nota_Parapetto = True
    Exit Function
End If


' Definisci la lista di parole da cercare per il parapetto del letto
Dim paroleDaCercareLetto(18) As String
paroleDaCercareLetto(0) = "Albero"
paroleDaCercareLetto(1) = "Castello"
paroleDaCercareLetto(2) = "letto Yen-E"
paroleDaCercareLetto(3) = "lit Yen-E"
paroleDaCercareLetto(4) = "bed Yen-E"
paroleDaCercareLetto(5) = "letto YEN"
paroleDaCercareLetto(6) = "lit YEN"
paroleDaCercareLetto(7) = "bed YEN"
paroleDaCercareLetto(8) = "YEN bed"
paroleDaCercareLetto(9) = "RISING"
paroleDaCercareLetto(10) = "RISING Bed"
paroleDaCercareLetto(11) = "Spazio-Bed"
paroleDaCercareLetto(12) = "Spazio Bed"
paroleDaCercareLetto(13) = "Impero"
paroleDaCercareLetto(14) = "Parapetto"
paroleDaCercareLetto(15) = "Parapet"
paroleDaCercareLetto(16) = "Rambarde"
paroleDaCercareLetto(17) = "letto SB"
paroleDaCercareLetto(18) = "Soppalco"

' Definisci la lista di parole da cercare per il parapetto della scala
Dim paroleDaCercareScala(3) As String
paroleDaCercareScala(0) = "Scala"
paroleDaCercareScala(1) = "Ladder"
paroleDaCercareScala(2) = "Escalier"
paroleDaCercareScala(3) = "Échelle"

' Definisco la lista di eccezioni per cui non è importante il papapetto scala anche se viente trovata la parola scala
Dim eccezzioniScala(7) As String
eccezzioniScala(0) = "Scala a pioli"
eccezzioniScala(1) = "Scala pioli"
eccezzioniScala(2) = "Simple wood ladder"
eccezzioniScala(3) = "Escalier avec marches"
eccezzioniScala(4) = "Scala Telescopica"
eccezzioniScala(5) = "ladder ""ApriChiudi"""
eccezzioniScala(6) = "échelle télescopique"
eccezzioniScala(7) = "Escalier télescopique"


' Definisci l 'intervallo di celle da controllare
Dim areaDescrizione As Range
Set areaDescrizione = Range("Area_Descrizioni")

' Flag per indicare se è stata trovata almeno una parola
Dim parolaTrovataLetto As Boolean
Dim notaTrovataLetto As Boolean
parolaTrovataLetto = False
notaTrovataLetto = False

Dim parolaTrovataScala As Boolean
Dim notaTrovataScala As Boolean
parolaTrovataScala = False
notaTrovataScala = False

Dim parola As Variant
Dim eccezione As Variant
Dim cellaTrovata As Range
Dim testoCella As String


' Ciclo per ogni parola da cercare riguardo al letto
For Each parola In paroleDaCercareLetto
    ' Esegui la ricerca
    Set cellaTrovata = areaDescrizione.Find(parola, LookAt:=xlPart, LookIn:=xlValues, MatchCase:=False)
    ' Se la parola è stata trovata
    If Not cellaTrovata Is Nothing Then
        parolaTrovataLetto = True
        Exit For ' Esci dal ciclo delle parole se una è stata trovata
    End If
Next parola

' Ciclo per ogni parola da cercare riguardo alla scala
'For Each parola In paroleDaCercareScala
    ' Esegui la ricerca
'    Set cellaTrovata = areaDescrizione.Find(parola, LookAt:=xlPart, LookIn:=xlValues, MatchCase:=False)
    ' Se la parola è stata trovata
'    If Not cellaTrovata Is Nothing Then
'        parolaTrovataScala = True
'        Exit For ' Esci dal ciclo delle parole se una è stata trovata
'    End If
'Next parola

' Ciclo per ogni parola da cercare riguardo alla scala  ma saltando le eccezioni
For Each parola In paroleDaCercareScala
    Set cellaTrovata = areaDescrizione.Find(parola, LookIn:=xlValues, LookAt:=xlPart, MatchCase:=False)
    
    If Not cellaTrovata Is Nothing Then
        Dim primaCellaTrovata As Range
        Set primaCellaTrovata = cellaTrovata
    
        Do
            testoCella = CStr(cellaTrovata.Value)  ' converte in testo il contenuto di cellaTrovata e lo mette in testoCella
        
            Dim haEccezione As Boolean
            haEccezione = False
        
            ' Controlla se testoCella contiene una delle eccezioni
            For Each eccezione In eccezzioniScala
                If InStr(1, testoCella, eccezione, vbTextCompare) > 0 Then
                    haEccezione = True
                    Exit For
                End If
            Next eccezione
        
        ' Se NON contiene eccezioni, considera valida la parola trovata
            If Not haEccezione Then
                parolaTrovataScala = True
                Exit Do
            End If
        
        ' Continua a cercare altre celle
            Set cellaTrovata = areaDescrizione.FindNext(After:=cellaTrovata)
        
        Loop While Not cellaTrovata Is Nothing And cellaTrovata.Address <> primaCellaTrovata.Address
    End If
    
    If parolaTrovataScala Then Exit For
Next parola



If parolaTrovataLetto Then ' se ha trovato una parola chiave "letto" allora verifica se è stata messa la nota sui parapetti del letto
    Dim NotaDaCercareLetto(2) As String
    NotaDaCercareLetto(0) = "Informativa sui Parapetti"
    NotaDaCercareLetto(1) = "Informations sur les parapets"
    NotaDaCercareLetto(2) = "Information on safety railings"
    ' Ciclo per ogni NOTA da cercare
    For Each Nota In NotaDaCercareLetto
    ' Esegui la ricerca
        Set cellaTrovata = areaDescrizione.Find(Nota, LookIn:=xlValues, LookAt:=xlPart, MatchCase:=False)
        ' Se la NOTA è stata trovata
        If Not cellaTrovata Is Nothing Then
            notaTrovataLetto = True
            Exit For ' Esci dal ciclo delle parole se una è stata trovata
        End If
    Next Nota
End If

If parolaTrovataScala Then ' se ha trovato una parola chiave "Scala" allora verifica se è stata messa la nota sui parapetti della scala
    Dim NotaDaCercareScala(3) As String
    NotaDaCercareScala(0) = "zone con gradini/lati aperti"
    NotaDaCercareScala(1) = "marches ou côtés ouverts"
    NotaDaCercareScala(2) = "open steps/sides"
    NotaDaCercareScala(3) = ". . ." 'questa è una stringa speciale che ho ideato da usare per forzare la sub ad andare avanti anche se non c'è la nota sul parapetto
    ' Ciclo per ogni NOTA da cercare
    For Each Nota In NotaDaCercareScala
    ' Esegui la ricerca
        Set cellaTrovata = areaDescrizione.Find(Nota, LookIn:=xlValues, LookAt:=xlPart, MatchCase:=False)
        ' Se la NOTA è stata trovata
        If Not cellaTrovata Is Nothing Then
            notaTrovataScala = True
            Exit For ' Esci dal ciclo delle parole se una è stata trovata
        End If
    Next Nota
End If

Dim risultato As String

If parolaTrovataLetto = True And notaTrovataLetto = True Then
    If parolaTrovataScala = True And notaTrovataScala = True Then
        risultato = "OK"
    ElseIf parolaTrovataScala = True And notaTrovataScala = False Then
        risultato = "Scala_Nota_Obbligatoria"
    Else
        risultato = "OK"
    End If

ElseIf parolaTrovataLetto = True And notaTrovataLetto = False Then
    If parolaTrovataScala = True And notaTrovataScala = True Then
        risultato = "Solo_Letto"
    ElseIf parolaTrovataScala = True And notaTrovataScala = False Then
        risultato = "Letto_e_Scala_Nota_Obbligatoria"
    Else
        risultato = "Solo_Letto"
    End If

ElseIf parolaTrovataLetto = False And notaTrovataLetto = True Then
    If parolaTrovataScala = True And notaTrovataScala = True Then
        risultato = "OK"
    ElseIf parolaTrovataScala = True And notaTrovataScala = False Then
        risultato = "Scala_Nota_Obbligatoria"
    Else
        risultato = "OK"
    End If

Else
    If parolaTrovataScala = True And notaTrovataScala = False Then
        risultato = "Scala_Nota_Obbligatoria"
    Else
        risultato = "OK"
    End If
End If

UserForm_Stampare.CommandButton1.Enabled = True
UserForm_Stampare.CommandButton1.Visible = True
UserForm_Stampare.LabelNoParapetto.Enabled = True
UserForm_Stampare.LabelNoParapetto.Visible = True
UserForm_Stampare.LabelSI_Parapetto_prima_Riga.Visible = True

If risultato = "Solo_Letto" Then
        UserForm_Stampare.Label_Titolo.Caption = "un LETTO"
        UserForm_Stampare.Label_SottoTitolo.Caption = "del LETTO"
        UserForm_Stampare.Show
        ' Verifica la scelta dell'utente
        If OpzioneScelta_UserFrom_Stampare = 2 Then Trova_se_manca_Nota_Parapetto = False
ElseIf risultato = "Scala_Nota_Obbligatoria" Then
        UserForm_Stampare.Label_Titolo.Caption = "una SCALA"
        UserForm_Stampare.Label_SottoTitolo.Caption = "della SCALA"
        UserForm_Stampare.LabelSI_Parapetto_prima_Riga.Visible = False
        UserForm_Stampare.CommandButton1.Enabled = False
        UserForm_Stampare.CommandButton1.Visible = False
        UserForm_Stampare.LabelNoParapetto.Enabled = False
        UserForm_Stampare.LabelNoParapetto.Visible = False
        UserForm_Stampare.Show
        ' Verifica la scelta dell'utente
        If OpzioneScelta_UserFrom_Stampare = 2 Then Trova_se_manca_Nota_Parapetto = False
ElseIf risultato = "Letto_e_Scala_Nota_Obbligatoria" Then
        UserForm_Stampare.Label_Titolo.Caption = "sia un LETTO che una SCALA"
        UserForm_Stampare.Label_SottoTitolo.Caption = "sia del LETTO che della SCALA"
        UserForm_Stampare.LabelSI_Parapetto_prima_Riga.Visible = False
        UserForm_Stampare.CommandButton1.Enabled = False
        UserForm_Stampare.CommandButton1.Visible = False
        UserForm_Stampare.LabelNoParapetto.Enabled = False
        UserForm_Stampare.LabelNoParapetto.Visible = False
        UserForm_Stampare.Show
        ' Verifica la scelta dell'utente
        If OpzioneScelta_UserFrom_Stampare = 2 Then Trova_se_manca_Nota_Parapetto = False
End If



End Function

Function Controlla_Scritta_Soppalco_senza_Letto()
' questa FUNCTION  creata con l'aiuto di Gemini
' analizza l'intervallo "Area_Descrizione" della conferma ordine e ritorna "falso" se se trova la parola "soppalco" non preceduta da "letto"
    Dim cella As Range
    Dim testoCella As String
    
    Controlla_Scritta_Soppalco_senza_Letto = True
    'per prima cosa verifico se nella CC è definita l'area "Area_Descrizioni", se non è definita non faccio nulla
    Dim rng As Range
    On Error Resume Next
    Set rng = Range("Area_Descrizioni")
    On Error GoTo 0 'ripristina il controllo degli errori
    If rng Is Nothing Then
        MsgBox ("Questo file con contiene la definizione dell' ""Area_Descrizioni"", quindi non sarà fatta la verifica se la scritta ""soppalco"" è preceduta dalla scritta ""Letto"" ")
        Controlla_Scritta_Soppalco_senza_Letto = True
        Exit Function
    End If
    


    Dim combinazioni(1 To 3, 1 To 2) As Variant  ' combinazione è un array bidimensionale 1 To 3: Indica che ci sono 3 righe, 1 To 2: Indica che ci sono 2 colonne
    ' Definiamo le combinazioni "prima" parola, "seconda" parola
    combinazioni(1, 1) = "LETTO"
    combinazioni(1, 2) = "SOPPALCO"
    combinazioni(2, 1) = "BED"
    combinazioni(2, 2) = "LOFT"
    combinazioni(3, 1) = "LIT"
    combinazioni(3, 2) = "MEZZANINE"
    ' ...aggiungi altre combinazioni se necessario
    Dim posizioneLetto As Integer


    With ActiveSheet.Range("Area_Descrizioni")
        For Each cella In .Columns(1).Cells  ' .Columns(1) lo uso per lavorare solo sulla prima colonna dell'area descrizione
            If Not IsEmpty(cella) Then
                testoCella = UCase(cella.Value) '' Converte tutto in maiuscolo per una ricerca più semplice
                For i = 1 To UBound(combinazioni, 1)  ' per ogni riga dell'array delle combinazioni
                    If InStr(1, testoCella, combinazioni(i, 2)) > 0 Then ' la funzione Instr Restituisce un valore che specifica la posizione della prima occorrenza di una stringa all'interno di un'altra.
                        ' Controlla se la prima parola precede la seconda parola
                        If InStr(1, testoCella, combinazioni(i, 1)) = 0 Or _
                            InStr(1, testoCella, combinazioni(i, 2)) < InStr(1, testoCella, combinazioni(i, 1)) Then
                            Controlla_Scritta_Soppalco_senza_Letto = False
                            MsgBox "Trovato 'SOPPALCO' senza 'LETTO' nella cella selezionata"
                            cella.Select ' mi posiziono sulla cella
                            Exit Function
                        End If
                    End If
                Next i
            End If
        Next cella
    End With
End Function


Sub Pulsante_Preventivo_Clic()
' questa macro controlla che diversi campi della Conferma Ordine siano stati compilati prima di poter far diventare un preventivo ordine
' questa macro fa anche in modo che però se il pulsante preventivo è cliccato per fare appunt un preventivo allora viene cancellata la data di Consegna Ideale ed il numero di CC
' definisco un array con elenco campi da controllare e frasi da far apparire
Dim CampiDaControllare(1 To 4, 1 To 2) As Variant  ' combinazione è un array bidimensionale 1 To 3: Indica che ci sono 3 righe, 1 To 2: Indica che ci sono 2 colonne
' Definiamo le combinazioni "prima" parola, "seconda" parola
CampiDaControllare(1, 1) = "Data_Consegna_Ideale"
CampiDaControllare(1, 2) = "Manca la Data Consegna ideale"
CampiDaControllare(2, 1) = "Cap"
CampiDaControllare(2, 2) = "Manca il CAP"
CampiDaControllare(3, 1) = "Città"
CampiDaControllare(3, 2) = "Manca la città"
CampiDaControllare(4, 1) = "Risultato_Pulsante_Opzione_Fattura"
CampiDaControllare(4, 2) = "Manca la specifica se vuole Fattura"

If Range("Flag_Preventivo") = False Then  'questo if si attiva se flag era vero e sta passando a falso (cioè da Preventivo a Ordine)
    For i = 1 To UBound(CampiDaControllare, 1)  ' per ogni riga dell'array delle combinazioni
        If Range(CampiDaControllare(i, 1)) = "" Then
            MsgBox CampiDaControllare(i, 2)
            Range("Flag_Preventivo") = True ' rimetto il valore su True in quanto non posso passare ancora a ORDINE
            Range(CampiDaControllare(i, 1)).Select
            Exit Sub
         End If
    Next i
    ' passando da Preventivo ad Ordine viene in automatico cancellata la data dell'ordine per non rischiare che rimane quella del preventivo
    ' ed anche in numero di preventivo
    Range("Data_ordine") = ""
    Range("N_Conferma_Ordine") = ""
    MsgBox ("Passando da preventivo a ordine è necessario inserire una nuova data d'ordine")
    Range("Data_ordine").Select
Else  'questo si attiva se flag era falso  e sta passando a vero (cioè da Ordine a Preventivo)
    Range("Data_Consegna_Ideale") = ""
    Range("N_Conferma_Ordine") = ""

End If
End Sub
Function Trova_se_manca_Nota_Prezzo_Parapetto() As Boolean
' questa FUNCTION  creata con l'aiuto di Gemini
'serve per controllare che nella conferma ordine ci sia la Nota riguardante il prezzo del parapetto nel caso di ordini in cui il parapetto è prezzato
' riporta vero o falso a seconda che voglio in ogni caso procedere a stampare

Trova_se_manca_Nota_Prezzo_Parapetto = True

'per prima cosa verifico se nella CC è definita l'area "Area_Descrizioni", se non è definita non faccio nulla
Dim rng As Range

On Error Resume Next
Set rng = Range("Area_Descrizioni")
On Error GoTo 0 'ripristina il controllo degli errori
If rng Is Nothing Then
    MsgBox ("Questo file con contiene la definizione dell' ""Area_Descrizioni"", quindi non sarà fatta la verifica sulla frase per i Parapetti prezzati")
    Trova_se_manca_Nota_Prezzo_Parapetto = True
    Exit Function
End If


' Definisci la lista di parole da cercare per il parapetto
Dim paroleDaCercare(10) As String
paroleDaCercare(0) = "Parapetto"
paroleDaCercare(1) = "Parapetti"
paroleDaCercare(2) = "Parapet"
paroleDaCercare(3) = "Parapets"
paroleDaCercare(4) = "Rambarde"
paroleDaCercare(5) = "Rambardes"
paroleDaCercare(6) = "Singolo Parapetto"
paroleDaCercare(7) = "Coppia Parapetto"
paroleDaCercare(8) = "Coppia Parapetti"
paroleDaCercare(9) = "garde-corp"
paroleDaCercare(10) = "garde-corps"


' Definisci l 'intervallo di celle da controllare
Dim areaDescrizione As Range
Set areaDescrizione = Range("Area_Descrizioni")

' Flag per indicare se è stata trovata almeno una parola
Dim parolaTrovata As Boolean
Dim notaTrovata As Boolean
parolaTrovata = False
notaTrovata = False

Dim parola As Variant
Dim cella As Range
Dim Numero_Col_P_Tot_Prod As Long
Numero_Col_P_Tot_Prod = Range("[Macro.xls]Macro1!Col_P_Tot_Prod_Conf")


' Scorro ogni cella dell'area descrizioneFor Each cella In areaDescrizione
For Each cella In areaDescrizione
    If Not IsEmpty(cella.Value) Then
        ' Per ogni parola da cercare
        For Each parola In paroleDaCercare
            If StrComp(Left(Trim(cella.Value), Len(parola)), parola, vbTextCompare) = 0 Then  ' se la parola è trovata all'inizio
                ' Se la parola è stata trovata controllo se il parapetto è prezzato controllando il valore nella colonna Numero_Col_P_Tot_Prod sulla stessa riga
                If IsNumeric(Cells(cella.Row, Numero_Col_P_Tot_Prod).Value) Then
                    If Cells(cella.Row, Numero_Col_P_Tot_Prod).Value > 0 Then
                        parolaTrovata = True
                        Exit For
                    End If
                End If
                Exit For ' Esco già qui dal ciclo delle parole se una è stata trovata
            End If
        Next parola
    End If
    If parolaTrovata Then Exit For 'Esci dal ciclo delle parole se una è stata trovata
Next cella

' Ciclo per ogni parola da cercare riguardo al letto
' For Each parola In paroleDaCercare
    ' Esegui la ricerca
'    Set cellaTrovata = areaDescrizione.Find(parola, lookat:=xlPart, LookIn:=xlValues, MatchCase:=False)
    ' Se la parola è stata trovata
'    If Not cellaTrovata Is Nothing Then
'        parolaTrovata = True
'        Exit For ' Esci dal ciclo delle parole se una è stata trovata
'    End If
'Next parola

If parolaTrovata Then ' se ha trovato una parola chiave allora verifica se è stata messa la nota frase sul prezzo dei parapetti
    Dim NotaDaCercare(2) As String
    NotaDaCercare(0) = "Sono indicati a parte per trasparenza"
    NotaDaCercare(1) = "Ils sont indiqués séparément"
    NotaDaCercare(2) = "They are listed separately"
    ' Ciclo per ogni NOTA da cercare
    For Each Nota In NotaDaCercare
    ' Esegui la ricerca
        Set cellaTrovata = areaDescrizione.Find(Nota, LookIn:=xlValues, LookAt:=xlPart, MatchCase:=False)
        ' Se la NOTA è stata trovata
        If Not cellaTrovata Is Nothing Then
            notaTrovata = True
            Exit For ' Esci dal ciclo delle parole se una è stata trovata
        End If
    Next Nota
End If
If parolaTrovata = True And notaTrovata = False Then ' se non ha trovato una Nota allora scrivo un avviso
        Form_Spieg_Prezzo_Parapetto.Show
        ' Verifica la scelta dell'utente
        If OpzioneScelta_Form_Spieg_Prezzo_Parapetto = 2 Then Trova_se_manca_Nota_Prezzo_Parapetto = False
End If
End Function




