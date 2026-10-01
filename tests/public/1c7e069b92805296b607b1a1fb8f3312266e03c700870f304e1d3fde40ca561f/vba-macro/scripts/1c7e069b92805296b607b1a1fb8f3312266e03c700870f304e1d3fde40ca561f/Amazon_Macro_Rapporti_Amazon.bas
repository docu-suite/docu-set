Attribute VB_Name = "Amazon_Macro_Rapporti_Amazon"
Sub Sistema_Colonne_e_Valori_Report_IVA_Amazon()
Attribute Sistema_Colonne_e_Valori_Report_IVA_Amazon.VB_Description = "Macro registrata il 15/01/2021 da Bologna2"
Attribute Sistema_Colonne_e_Valori_Report_IVA_Amazon.VB_ProcData.VB_Invoke_Func = " \n14"

Application.ScreenUpdating = False

' Cancello la prima riga ma prima controllo che non sia già stata cancellata
If Range("A1") <> "UNIQUE_ACCOUNT_IDENTIFIER" Then
 Rows("1:1").Delete Shift:=xlUp
End If

    Range("A1").Select
    
On Error GoTo Crea_Colonna_ITEM_DESCRIPTION
temp = Rows("1:1").Find(What:="ITEM_DESCRIPTION", LookIn:=xlValues)
On Error GoTo 0
On Error GoTo Crea_Colonna_TAX_COLLECTION_RESPONSIBILITY
temp = Rows("1:1").Find(What:="TAX_COLLECTION_RESPONSIBILITY", LookIn:=xlValues)
On Error GoTo 0


Application.ScreenUpdating = False


Range("A1").Select
' mi  posiziono sull'ultima cella della prima riga ma prima scopro tutte le celle

Range("A1:DA1").EntireColumn.Hidden = False
Range("1:1").Cells(1, Range("1:1").Columns.Count).End(xlToLeft).Select
' inserisco i nomi colonna aggiuntivi
' ActiveCell.Offset(0, 1).FormulaR1C1 = "Totale Articolo (netto) Valore Convertito in Euro"
' ActiveCell.Offset(0, 2).FormulaR1C1 = "Totale spedizioni ed imballo (netto) Valore Convertito in Euro"
' ActiveCell.Offset(0, 3).FormulaR1C1 = "Totale Attivita (netto) Valore Convertito in Euro"
' ActiveCell.Offset(0, 4).FormulaR1C1 = "ITEM_DESCRIPTION"

    Range("A1:DA1").EntireColumn.Hidden = True
    Range("A1").Select
    
    Rows("1:1").Find(What:="TRANSACTION_TYPE", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 16
    
    Rows("1:1").Find(What:="TRANSACTION_EVENT_ID", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 16
    
    Rows("1:1").Find(What:="ACTIVITY_TRANSACTION_ID", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 16
    
        Rows("1:1").Find(What:="VAT_INV_NUMBER", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 16
    
    Rows("1:1").Find(What:="TRANSACTION_COMPLETE_DATE", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 16

    Rows("1:1").Find(What:="SELLER_SKU", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Activate
    ActiveCell.ColumnWidth = 24
    
    Rows("1:1").Find(What:="ITEM_MANUFACTURE_COUNTRY", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Activate
    ActiveCell.ColumnWidth = 10

        Rows("1:1").Find(What:="QTY", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Activate
    ActiveCell.ColumnWidth = 10

        Rows("1:1").Find(What:="TOTAL_ACTIVITY_WEIGHT", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Activate
    ActiveCell.ColumnWidth = 12
    Colonna_Valori_TOTAL_ACTIVITY_WEIGHT = ActiveCell.Column
    
        Rows("1:1").Find(What:="TOTAL_PRICE_OF_ITEMS_AMT_VAT_EXCL", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Activate
    Let_Col_p = Mid(ActiveCell.Address, 2, InStr(2, ActiveCell.Address, "$") - 2)
    ActiveCell.ColumnWidth = 12
    Colonna_Valori_TOTAL_PRICE_OF_ITEMS_AMT_VAT_EXCL = ActiveCell.Column

        Rows("1:1").Find(What:="TOTAL_SHIP_CHARGE_AMT_VAT_EXCL", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Activate
    ActiveCell.ColumnWidth = 12
    Colonna_Valori_TOTAL_SHIP_CHARGE_AMT_VAT_EXCL = ActiveCell.Column
    
        Rows("1:1").Find(What:="TOTAL_GIFT_WRAP_AMT_VAT_EXCL", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Activate
    ActiveCell.ColumnWidth = 12
    Colonna_Valori_TOTAL_GIFT_WRAP_AMT_VAT_EXCL = ActiveCell.Column
    
        Rows("1:1").Find(What:="TOTAL_ACTIVITY_VALUE_AMT_VAT_EXCL", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Activate
    Let_Col_t = Mid(ActiveCell.Address, 2, InStr(2, ActiveCell.Address, "$") - 2)
    ActiveCell.ColumnWidth = 12
    Colonna_Valori_TOTAL_ACTIVITY_VALUE_AMT_VAT_EXCL = ActiveCell.Column
    
        Rows("1:1").Find(What:="TOTAL_PRICE_OF_ITEMS_VAT_AMT", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Activate
    ActiveCell.ColumnWidth = 12
    Colonna_Valori_TOTAL_PRICE_OF_ITEMS_VAT_AMT = ActiveCell.Column

        Rows("1:1").Find(What:="TOTAL_SHIP_CHARGE_VAT_AMT", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Activate
    ActiveCell.ColumnWidth = 12
    Colonna_Valori_TOTAL_SHIP_CHARGE_VAT_AMT = ActiveCell.Column
    
        Rows("1:1").Find(What:="TOTAL_GIFT_WRAP_VAT_AMT", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Activate
    ActiveCell.ColumnWidth = 12
    Colonna_Valori_TOTAL_GIFT_WRAP_VAT_AMT = ActiveCell.Column
    
        Rows("1:1").Find(What:="TOTAL_ACTIVITY_VALUE_VAT_AMT", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Activate
    ActiveCell.ColumnWidth = 12
    Colonna_Valori_TOTAL_ACTIVITY_VALUE_AMT_VAT_EXCL = ActiveCell.Column

        Rows("1:1").Find(What:="TOTAL_PRICE_OF_ITEMS_AMT_VAT_INCL", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Activate
    ActiveCell.ColumnWidth = 12
    Colonna_Valori_TOTAL_PRICE_OF_ITEMS_AMT_VAT_INCL = ActiveCell.Column

        Rows("1:1").Find(What:="TOTAL_SHIP_CHARGE_AMT_VAT_INCL", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Activate
    ActiveCell.ColumnWidth = 12
    Colonna_Valori_TOTAL_SHIP_CHARGE_AMT_VAT_INCL = ActiveCell.Column
    
        Rows("1:1").Find(What:="TOTAL_GIFT_WRAP_AMT_VAT_INCL", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Activate
    ActiveCell.ColumnWidth = 12
    Colonna_Valori_TOTAL_GIFT_WRAP_AMT_VAT_INCL = ActiveCell.Column
    
        Rows("1:1").Find(What:="TOTAL_ACTIVITY_VALUE_AMT_VAT_INCL", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Activate
    ActiveCell.ColumnWidth = 14
    Colonna_Valori_TOTAL_ACTIVITY_VALUE_AMT_VAT_INCL = ActiveCell.Column
    
        Rows("1:1").Find(What:="TRANSACTION_CURRENCY_CODE", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Activate
    ActiveCell.ColumnWidth = 12
    Let_Col_c = Mid(ActiveCell.Address, 2, InStr(2, ActiveCell.Address, "$") - 2)
        Rows("1:1").Find(What:="COMMODITY_CODE", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Activate
    ActiveCell.ColumnWidth = 14
    
        Rows("1:1").Find(What:="DEPARTURE_COUNTRY", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Activate
    ActiveCell.ColumnWidth = 8

        Rows("1:1").Find(What:="TRANSACTION_SELLER_VAT_NUMBER", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Activate
    ActiveCell.ColumnWidth = 16

        Rows("1:1").Find(What:="TAXABLE_JURISDICTION", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Activate
    ActiveCell.ColumnWidth = 14
    Colonna_Valori_TAXABLE_JURISDICTION = ActiveCell.Column
    Selection.Interior.ColorIndex = 38

        Rows("1:1").Find(What:="VAT_INV_EXCHANGE_RATE", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Activate
    ActiveCell.ColumnWidth = 14
    Let_Col_e = Mid(ActiveCell.Address, 2, InStr(2, ActiveCell.Address, "$") - 2)
    Colonna_Valori_VAT_INV_EXCHANGE_RATE = ActiveCell.Column

        Rows("1:1").Find(What:="SALE_DEPART_COUNTRY", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Activate
    ActiveCell.ColumnWidth = 15

        Rows("1:1").Find(What:="SALE_ARRIVAL_COUNTRY", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Activate
    ActiveCell.ColumnWidth = 15

'        Rows("1:1").Find(What:="Totale Articolo (netto) Valore Convertito in Euro", After:=ActiveCell, LookIn:= _
'        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
'        xlNext, MatchCase:=False, SearchFormat:=False).Activate
'    ActiveCell.ColumnWidth = 16
'        ActiveCell.Offset(1, 0).FormulaR1C1 = _
'        "=IF(AND(INDIRECT(""" & Let_Col_c & """&ROW())=""GBP"",INDIRECT(""" & Let_Col_e & """&ROW())<>0),ROUND(INDIRECT(""" & Let_Col_p & """&ROW())*INDIRECT(""" & Let_Col_e & """&ROW()),2),INDIRECT(""" & Let_Col_p & """&ROW()))"

'        Rows("1:1").Find(What:="Totale spedizioni ed imballo (netto) Valore Convertito in Euro", After:=ActiveCell, LookIn:= _
'        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
'        xlNext, MatchCase:=False, SearchFormat:=False).Activate
'    ActiveCell.ColumnWidth = 16
'        ActiveCell.Offset(1, 0).FormulaR1C1 = "=+RC[1]-RC[-1]"

'        Rows("1:1").Find(What:="Totale Attivita (netto) Valore Convertito in Euro", After:=ActiveCell, LookIn:= _
'        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
'        xlNext, MatchCase:=False, SearchFormat:=False).Activate
'    ActiveCell.ColumnWidth = 16
'    With Selection.Interior
'        .ColorIndex = 6
'        .Pattern = xlSolid
'        .PatternColorIndex = xlAutomatic
'    End With
'        ActiveCell.Offset(1, 0).FormulaR1C1 = _
'        "=IF(AND(INDIRECT(""" & Let_Col_c & """&ROW())=""GBP"",INDIRECT(""" & Let_Col_e & """&ROW())<>0),ROUND(INDIRECT(""" & Let_Col_t & """&ROW())*INDIRECT(""" & Let_Col_e & """&ROW()),2),INDIRECT(""" & Let_Col_t & """&ROW()))"
'    With ActiveCell.Offset(1, 0).Interior
'        .ColorIndex = 6
'        .Pattern = xlSolid
'        .PatternColorIndex = xlAutomatic
'    End With

        Rows("1:1").Find(What:="ITEM_DESCRIPTION", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Activate
    ActiveCell.ColumnWidth = 59
    
        Rows("1:1").Find(What:="TAX_COLLECTION_RESPONSIBILITY", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 16

        Rows("1:1").Find(What:="TAX_REPORTING_SCHEME", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 16
    
    Riga_Finale = InputBox("riga Finale", , ActiveCell.SpecialCells(xlLastCell).Row + 2)

     Range(Cells(1, Colonna_Valori_TOTAL_ACTIVITY_WEIGHT), Cells(Riga_Finale, Colonna_Valori_TOTAL_ACTIVITY_WEIGHT)).Select
     Selection.NumberFormat = "0.00"
     Application.Run Range("Personal.xls!Trasforma_valore_celle_in_testo")
     
     Range(Cells(1, Colonna_Valori_TOTAL_PRICE_OF_ITEMS_AMT_VAT_EXCL), Cells(Riga_Finale, Colonna_Valori_TOTAL_PRICE_OF_ITEMS_AMT_VAT_EXCL)).Select
     Selection.NumberFormat = "0.00"
     Application.Run Range("Personal.xls!Trasforma_valore_celle_in_testo")
     
     Range(Cells(1, Colonna_Valori_TOTAL_SHIP_CHARGE_AMT_VAT_EXCL), Cells(Riga_Finale, Colonna_Valori_TOTAL_SHIP_CHARGE_AMT_VAT_EXCL)).Select
     Selection.NumberFormat = "0.00"
     Application.Run Range("Personal.xls!Trasforma_valore_celle_in_testo")
     
     Range(Cells(1, Colonna_Valori_TOTAL_GIFT_WRAP_AMT_VAT_EXCL), Cells(Riga_Finale, Colonna_Valori_TOTAL_GIFT_WRAP_AMT_VAT_EXCL)).Select
     Selection.NumberFormat = "0.00"
     Application.Run Range("Personal.xls!Trasforma_valore_celle_in_testo")
     
     Range(Cells(1, Colonna_Valori_TOTAL_ACTIVITY_VALUE_AMT_VAT_EXCL), Cells(Riga_Finale, Colonna_Valori_TOTAL_ACTIVITY_VALUE_AMT_VAT_EXCL)).Select
     Selection.NumberFormat = "0.00"
     Application.Run Range("Personal.xls!Trasforma_valore_celle_in_testo")
     
     Range(Cells(1, Colonna_Valori_TOTAL_PRICE_OF_ITEMS_VAT_AMT), Cells(Riga_Finale, Colonna_Valori_TOTAL_PRICE_OF_ITEMS_VAT_AMT)).Select
     Selection.NumberFormat = "0.00"
     Application.Run Range("Personal.xls!Trasforma_valore_celle_in_testo")
     
     Range(Cells(1, Colonna_Valori_TOTAL_SHIP_CHARGE_VAT_AMT), Cells(Riga_Finale, Colonna_Valori_TOTAL_SHIP_CHARGE_VAT_AMT)).Select
     Selection.NumberFormat = "0.00"
     Application.Run Range("Personal.xls!Trasforma_valore_celle_in_testo")
     
     Range(Cells(1, Colonna_Valori_TOTAL_GIFT_WRAP_VAT_AMT), Cells(Riga_Finale, Colonna_Valori_TOTAL_GIFT_WRAP_VAT_AMT)).Select
     Selection.NumberFormat = "0.00"
     Application.Run Range("Personal.xls!Trasforma_valore_celle_in_testo")
     
     Range(Cells(1, Colonna_Valori_TOTAL_ACTIVITY_VALUE_AMT_VAT_EXCL), Cells(Riga_Finale, Colonna_Valori_TOTAL_ACTIVITY_VALUE_AMT_VAT_EXCL)).Select
     Selection.NumberFormat = "0.00"
     Application.Run Range("Personal.xls!Trasforma_valore_celle_in_testo")
     
     Range(Cells(1, Colonna_Valori_TOTAL_PRICE_OF_ITEMS_AMT_VAT_INCL), Cells(Riga_Finale, Colonna_Valori_TOTAL_PRICE_OF_ITEMS_AMT_VAT_INCL)).Select
     Selection.NumberFormat = "0.00"
     Application.Run Range("Personal.xls!Trasforma_valore_celle_in_testo")
     
     Range(Cells(1, Colonna_Valori_TOTAL_SHIP_CHARGE_AMT_VAT_INCL), Cells(Riga_Finale, Colonna_Valori_TOTAL_SHIP_CHARGE_AMT_VAT_INCL)).Select
     Selection.NumberFormat = "0.00"
     Application.Run Range("Personal.xls!Trasforma_valore_celle_in_testo")
     
     Range(Cells(1, Colonna_Valori_TOTAL_GIFT_WRAP_AMT_VAT_INCL), Cells(Riga_Finale, Colonna_Valori_TOTAL_GIFT_WRAP_AMT_VAT_INCL)).Select
     Selection.NumberFormat = "0.00"
     Application.Run Range("Personal.xls!Trasforma_valore_celle_in_testo")
     
     Range(Cells(1, Colonna_Valori_TOTAL_ACTIVITY_VALUE_AMT_VAT_INCL), Cells(Riga_Finale, Colonna_Valori_TOTAL_ACTIVITY_VALUE_AMT_VAT_INCL)).Select
     Selection.NumberFormat = "0.00"
     Application.Run Range("Personal.xls!Trasforma_valore_celle_in_testo")
     
     Range(Cells(1, Colonna_Valori_TAXABLE_JURISDICTION), Cells(Riga_Finale, Colonna_Valori_TAXABLE_JURISDICTION)).Select
     Selection.NumberFormat = "General"
     Application.Run Range("Personal.xls!Trasforma_valore_celle_in_testo")
     
     Range(Cells(1, Colonna_Valori_VAT_INV_EXCHANGE_RATE), Cells(Riga_Finale, Colonna_Valori_VAT_INV_EXCHANGE_RATE)).Select
     Selection.NumberFormat = "0.00"
     Application.Run Range("Personal.xls!Trasforma_valore_celle_in_testo")

     

 '   Range("BX1").FormulaR1C1 = "Totale Articolo (netto) Valore Convertito in Euro"
 '   Range("BY1").FormulaR1C1 = "Totale spedizioni ed imballo (netto) Valore Convertito in Euro"
'    Range("BZ1").FormulaR1C1 = "Totale Attivita (netto) Valore Convertito in Euro"
'    Range("CA1").FormulaR1C1 = "ITEM_DESCRIPTION"
    Rows("1:1").Select
    With Selection
        .HorizontalAlignment = xlGeneral
        .VerticalAlignment = xlBottom
        .WrapText = True
        .Orientation = 0
        .AddIndent = False
        .IndentLevel = 0
        .ShrinkToFit = False
        .ReadingOrder = xlContext
        .MergeCells = False
    End With
     Range("A1").Select
     Selection.AutoFilter
Exit Sub
   
Crea_Colonna_ITEM_DESCRIPTION:
Range("1:1").Cells(1, Range("1:1").Columns.Count).End(xlToLeft).Select
' inserisco i nomi colonna aggiuntivi
ActiveCell.Offset(0, 1).FormulaR1C1 = "ITEM_DESCRIPTION"
Resume Next

Crea_Colonna_TAX_COLLECTION_RESPONSIBILITY:
Range("1:1").Cells(1, Range("1:1").Columns.Count).End(xlToLeft).Select
' inserisco i nomi colonna aggiuntivi
ActiveCell.Offset(0, 1).FormulaR1C1 = "TAX_COLLECTION_RESPONSIBILITY"
Resume Next

End Sub
Sub Sistema_Colonne_e_Valori_Report_IVA_Aggiuntiva()

Application.ScreenUpdating = False

' Cancello le prime due righe ma prima controllo che non siano già state cancellate
If Range("A1") <> "FORMAT_ERROR" Then
 Rows("1:2").Delete Shift:=xlUp
End If

    Range("A1").Select
    
On Error GoTo Crea_Colonna_ITEM_DESCRIPTION
temp = Rows("1:1").Find(What:="ITEM_DESCRIPTION", LookIn:=xlValues)
On Error GoTo 0
On Error GoTo Crea_Colonna_TAX_COLLECTION_RESPONSIBILITY
temp = Rows("1:1").Find(What:="TAX_COLLECTION_RESPONSIBILITY", LookIn:=xlValues)
On Error GoTo 0


' mi  posiziono sull'ultima cella della prima riga ma prima scopro tutte le celle

    Range("A1:DA1").EntireColumn.Hidden = False
    Range("1:1").Cells(1, Range("1:1").Columns.Count).End(xlToLeft).Select

' ora nascondo tutto
    Range("A1:DA1").EntireColumn.Hidden = True
    Range("A1").Select
    
' ora scopro le uniche colonne utili

    Rows("1:1").Find(What:="SALES_CHANNEL", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 16
    Selection.Interior.ColorIndex = 6
    
        Rows("1:1").Find(What:="TRANSACTION_TYPE", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 19
    
        Rows("1:1").Find(What:="TRANSACTION_EVENT_ID", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 16
   
        Rows("1:1").Find(What:="TRANSACTION_COMPLETE_DATE_UTC", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 16
    
        Rows("1:1").Find(What:="ITEM_MANUFACTURE_COUNTRY", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 8
    
        Rows("1:1").Find(What:="QTY", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 7
    
        Rows("1:1").Find(What:="TOTAL_ACTIVITY_WEIGHT", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 11
    
        Rows("1:1").Find(What:="TOTAL_PRICE_OF_ITEMS_AMT_VAT_EXCL", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 16
    Colonna_Valori_TOTAL_PRICE_OF_ITEMS_AMT_VAT_EXCL = ActiveCell.Column
    
        Rows("1:1").Find(What:="TOTAL_SHIP_CHARGE_AMT_VAT_EXCL", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 12
    Colonna_Valori_TOTAL_SHIP_CHARGE_AMT_VAT_EXCL = ActiveCell.Column
    
        Rows("1:1").Find(What:="TOTAL_GIFT_WRAP_AMT_VAT_EXCL", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 12
    Colonna_Valori_TOTAL_GIFT_WRAP_AMT_VAT_EXCL = ActiveCell.Column
    
        Rows("1:1").Find(What:="TOTAL_PRICE_OF_ITEMS_VAT_AMT", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 16
    Selection.Interior.ColorIndex = 6
    Colonna_Valori_TOTAL_PRICE_OF_ITEMS_VAT_AMT = ActiveCell.Column
    
        Rows("1:1").Find(What:="TOTAL_SHIP_CHARGE_VAT_AMT", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 16
    Selection.Interior.ColorIndex = 6
    Colonna_Valori_TOTAL_SHIP_CHARGE_VAT_AMT = ActiveCell.Column
    
        Rows("1:1").Find(What:="TOTAL_GIFT_WRAP_VAT_AMT", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 16
    Selection.Interior.ColorIndex = 6
    Colonna_Valori_TOTAL_GIFT_WRAP_VAT_AMT = ActiveCell.Column
    
        Rows("1:1").Find(What:="TOTAL_PRICE_OF_ITEMS_VAT_INCL", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 16
    Colonna_Valori_TOTAL_PRICE_OF_ITEMS_VAT_INCL = ActiveCell.Column
    
        Rows("1:1").Find(What:="TOTAL_SHIP_CHARGE_AMT_VAT_INCL", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 16
    Colonna_Valori_TOTAL_SHIP_CHARGE_AMT_VAT_INCL = ActiveCell.Column
    
        Rows("1:1").Find(What:="TOTAL_GIFT_WRAP_AMT_VAT_INCL", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 16
    Colonna_Valori_TOTAL_GIFT_WRAP_AMT_VAT_INCL = ActiveCell.Column
    
        Rows("1:1").Find(What:="TRANSACTION_CURRENCY_CODE", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 10
    Selection.Interior.ColorIndex = 6
    
        Rows("1:1").Find(What:="COMMODITY_CODE", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 15
    
        Rows("1:1").Find(What:="DEPARTURE_COUNTRY", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 12
    
        Rows("1:1").Find(What:="ARRIVAL_COUNTRY", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 12
    
        Rows("1:1").Find(What:="BUYER_VAT_NUMBER_COUNTRY", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 12
    Colonna_Valori_BUYER_VAT_NUMBER_COUNTRY = ActiveCell.Column

        Rows("1:1").Find(What:="TAXABLE_JURISDICTION", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 12
        Selection.Interior.ColorIndex = 38
    Colonna_Valori_TAXABLE_JURISDICTION = ActiveCell.Column
    
        Rows("1:1").Find(What:="ITEM_DESCRIPTION", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 12

        Rows("1:1").Find(What:="TAX_COLLECTION_RESPONSIBILITY", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 16
    
        Rows("1:1").Find(What:="TAX_REPORTING_SCHEME", After:=ActiveCell, LookIn:= _
        xlFormulas, LookAt:=xlWhole, SearchOrder:=xlByColumns, SearchDirection:= _
        xlNext, MatchCase:=False, SearchFormat:=False).Select
    ActiveCell.ColumnWidth = 16
    

    Riga_Finale = InputBox("riga Finale", , ActiveCell.SpecialCells(xlLastCell).Row + 2)

     Range(Cells(1, Colonna_Valori_TOTAL_PRICE_OF_ITEMS_AMT_VAT_EXCL), Cells(Riga_Finale, Colonna_Valori_TOTAL_PRICE_OF_ITEMS_AMT_VAT_EXCL)).Select
     Selection.NumberFormat = "0.00"
     Application.Run Range("Personal.xls!Trasforma_valore_celle_in_testo")
     
     Range(Cells(1, Colonna_Valori_TOTAL_SHIP_CHARGE_AMT_VAT_EXCL), Cells(Riga_Finale, Colonna_Valori_TOTAL_SHIP_CHARGE_AMT_VAT_EXCL)).Select
     Selection.NumberFormat = "0.00"
     Application.Run Range("Personal.xls!Trasforma_valore_celle_in_testo")
     
     Range(Cells(1, Colonna_Valori_TOTAL_GIFT_WRAP_AMT_VAT_EXCL), Cells(Riga_Finale, Colonna_Valori_TOTAL_GIFT_WRAP_AMT_VAT_EXCL)).Select
     Selection.NumberFormat = "0.00"
     Application.Run Range("Personal.xls!Trasforma_valore_celle_in_testo")
     
     Range(Cells(1, Colonna_Valori_TOTAL_PRICE_OF_ITEMS_VAT_AMT), Cells(Riga_Finale, Colonna_Valori_TOTAL_PRICE_OF_ITEMS_VAT_AMT)).Select
     Selection.NumberFormat = "0.00"
     Application.Run Range("Personal.xls!Trasforma_valore_celle_in_testo")
     
     Range(Cells(1, Colonna_Valori_TOTAL_SHIP_CHARGE_VAT_AMT), Cells(Riga_Finale, Colonna_Valori_TOTAL_SHIP_CHARGE_VAT_AMT)).Select
     Selection.NumberFormat = "0.00"
     Application.Run Range("Personal.xls!Trasforma_valore_celle_in_testo")
     
     Range(Cells(1, Colonna_Valori_TOTAL_GIFT_WRAP_VAT_AMT), Cells(Riga_Finale, Colonna_Valori_TOTAL_GIFT_WRAP_VAT_AMT)).Select
     Selection.NumberFormat = "0.00"
     Application.Run Range("Personal.xls!Trasforma_valore_celle_in_testo")
     
     Range(Cells(1, Colonna_Valori_TOTAL_PRICE_OF_ITEMS_VAT_INCL), Cells(Riga_Finale, Colonna_Valori_TOTAL_PRICE_OF_ITEMS_VAT_INCL)).Select
     Selection.NumberFormat = "0.00"
     Application.Run Range("Personal.xls!Trasforma_valore_celle_in_testo")
     
     Range(Cells(1, Colonna_Valori_TOTAL_SHIP_CHARGE_AMT_VAT_INCL), Cells(Riga_Finale, Colonna_Valori_TOTAL_SHIP_CHARGE_AMT_VAT_INCL)).Select
     Selection.NumberFormat = "0.00"
     Application.Run Range("Personal.xls!Trasforma_valore_celle_in_testo")
     
     Range(Cells(1, Colonna_Valori_TOTAL_GIFT_WRAP_AMT_VAT_INCL), Cells(Riga_Finale, Colonna_Valori_TOTAL_GIFT_WRAP_AMT_VAT_INCL)).Select
     Selection.NumberFormat = "0.00"
     Application.Run Range("Personal.xls!Trasforma_valore_celle_in_testo")
     
     Range(Cells(1, Colonna_Valori_BUYER_VAT_NUMBER_COUNTRY), Cells(Riga_Finale, Colonna_Valori_BUYER_VAT_NUMBER_COUNTRY)).Select
     Selection.NumberFormat = "General"
     Application.Run Range("Personal.xls!Trasforma_valore_celle_in_testo")
     
     Range(Cells(1, Colonna_Valori_TAXABLE_JURISDICTION), Cells(Riga_Finale, Colonna_Valori_TAXABLE_JURISDICTION)).Select
     Selection.NumberFormat = "General"
     Application.Run Range("Personal.xls!Trasforma_valore_celle_in_testo")
     
    Range("A1").Select
    Selection.AutoFilter
Exit Sub
   
Crea_Colonna_ITEM_DESCRIPTION:
Range("1:1").Cells(1, Range("1:1").Columns.Count).End(xlToLeft).Select
' inserisco i nomi colonna aggiuntivi
ActiveCell.Offset(0, 1).FormulaR1C1 = "ITEM_DESCRIPTION"
Resume Next

Crea_Colonna_TAX_COLLECTION_RESPONSIBILITY:
Range("1:1").Cells(1, Range("1:1").Columns.Count).End(xlToLeft).Select
' inserisco i nomi colonna aggiuntivi
ActiveCell.Offset(0, 1).FormulaR1C1 = "TAX_COLLECTION_RESPONSIBILITY"
Resume Next

End Sub



