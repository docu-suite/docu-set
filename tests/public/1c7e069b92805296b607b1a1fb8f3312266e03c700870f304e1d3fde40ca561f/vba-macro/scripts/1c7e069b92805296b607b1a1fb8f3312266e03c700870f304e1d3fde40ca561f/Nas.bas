Attribute VB_Name = "Nas"
Sub Macro_nas()
Attribute Macro_nas.VB_Description = "Macro registrata il 25/11/98 da Paolo"
Attribute Macro_nas.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Macro registrata il 25/11/98 da Paolo
'

'
    Windows("Roberta.xls").Activate
    Sheets("Inv_Bo").Visible = True
    Sheets("Inventario").Visible = 2
    
End Sub
Sub Macro_sco()
'
' Macro registrata il 25/11/98 da Paolo
'

'
    Windows("Roberta.xls").Activate
    Sheets("Inv_Bo").Visible = 0
    Sheets("Inventario").Visible = True
    
End Sub
Sub Macro_Eli()
'
' Macro registrata il 26/11/98 da Paolo
'

'
    Windows("Roberta.xls").Activate
    Sheets("Inventario").Visible = True
    Sheets("Inventario").Select
    ActiveWindow.SelectedSheets.Delete
    
End Sub
