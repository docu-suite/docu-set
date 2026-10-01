Attribute VB_Name = "Amazon"
Sub Apri_ordine_Amazon()

ActiveWorkbook.FollowHyperlink Address:="https://sellercentral.amazon.it/orders-v3/order/" & Selection.Value

'era   ActiveWorkbook.FollowHyperlink Address:="https://sellercentral.amazon.it/hz/orders/details?_encoding=UTF8&orderId=" & Selection.Value


' prima di questo semplice comando sopraesposto
' la Macro creava un Iperlink dentro la cella A1 del foglio FoglioHiperlink dentro Personal.xls
'  usando il contenuto della cella selezionata , poi apriva il link e  poi lo cancellava
' ma tale procedura mandava in ceash Excel se il foglio Personal era nascoso

'ActiveSheet.Hyperlinks.Add Anchor:=Workbooks("Personal.xls").Worksheets("FoglioHiperlink").Range("A1"), Address:= _
'     "https://sellercentral.amazon.it/hz/orders/details?_encoding=UTF8&orderId=" & Selection.Value
'Workbooks("Personal.xls").Worksheets("FoglioHiperlink").Hyperlinks(1).Follow NewWindow:=False, AddHistory:=True
'Workbooks("Personal.xls").Worksheets("FoglioHiperlink").Hyperlinks(1).Delete
'Workbooks("Personal.xls").Worksheets("FoglioHiperlink").Range("A1").ClearContents

' Invece la procedura qui sotto non usa il foglio FoglioHiperlink dentro Personal.xls ma crea il link direttamente nella cella selezionata
'    ActiveSheet.Hyperlinks.Add Anchor:=Selection, Address:= _
'        "https://sellercentral.amazon.it/hz/orders/details?_encoding=UTF8&orderId=" & Selection.Value
'    Selection.Hyperlinks(1).Follow NewWindow:=False, AddHistory:=True
'    Selection.Hyperlinks(1).Delete
End Sub
Sub Apri_ordine_Amazon_Vendor()
'ActiveWorkbook.FollowHyperlink Address:="https://vendorcentral.amazon.it/st/vendor/members/po-mgmt/order?orderId=" & Selection.Value
ActiveWorkbook.FollowHyperlink Address:="https://vendorcentral.amazon.it/po/vendor/members/po-mgmt/order?poId=" & Selection.Value

' prima di questo semplice comando sopraesposto
' la Macro creava un Iperlink dentro la cella A1 del foglio FoglioHiperlink dentro Personal.xls
'  usando il contenuto della cella selezionata , poi apriva il link e  poi lo cancellava
' ma tale procedura mandava in ceash Excel se il foglio Personal era nascoso

'ActiveSheet.Hyperlinks.Add Anchor:=Workbooks("Personal.xls").Worksheets("FoglioHiperlink").Range("A1"), Address:= _
'     "https://vendorcentral.amazon.it/st/vendor/members/po-mgmt/order?orderId=" & Selection.Value
'Workbooks("Personal.xls").Worksheets("FoglioHiperlink").Hyperlinks(1).Follow NewWindow:=False, AddHistory:=True
'Workbooks("Personal.xls").Worksheets("FoglioHiperlink").Hyperlinks(1).Delete
'Workbooks("Personal.xls").Worksheets("FoglioHiperlink").Range("A1").ClearContents

' Invece la procedura qui sotto non usa il foglio FoglioHiperlink dentro Personal.xls ma crea il link direttamente nella cella selezionata
'    ActiveSheet.Hyperlinks.Add Anchor:=Selection, Address:= _
'        "https://vendorcentral.amazon.it/st/vendor/members/po-mgmt/order?orderId=" & Selection.Value
'    Selection.Hyperlinks(1).Follow NewWindow:=False, AddHistory:=True
'    Selection.Hyperlinks(1).Delete
End Sub
Sub Salva_Additional_Data_in_formato_Unicode()
    
    ActiveSheet.Copy
    ActiveWorkbook.SaveAs Filename:= _
        "\\MASTER\Root_Master\Document\Excel\CARTELLE\IVA Amazon\Additional_Data.txt" _
        , FileFormat:=xlUnicodeText, CreateBackup:=False
    ActiveWindow.Close SaveChanges:=False


End Sub
