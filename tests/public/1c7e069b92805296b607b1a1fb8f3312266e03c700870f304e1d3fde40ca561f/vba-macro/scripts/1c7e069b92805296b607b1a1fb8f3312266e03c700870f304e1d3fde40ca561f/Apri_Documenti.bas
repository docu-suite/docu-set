Attribute VB_Name = "Apri_Documenti"
Sub Apri_Bolla()
Attribute Apri_Bolla.VB_Description = "Macro registrata il 18/09/98 da Paolo"
Attribute Apri_Bolla.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Apri_Bolla Macro
' Macro registrata il 18/09/98 da Paolo
'

'
'    Application.Run Range("Personal.xls!Apri_Database_Fatt_Bolle")
    If Workbooks("personal.xls").Sheets("Macro1").Evaluate("sede") = "" Then Call Rilancia_il_comando_Auto_Apri_su_Personal_e_Macro
    If Workbooks("personal.xls").Sheets("Macro1").Evaluate("sede") = "Parigi1" Then
      Workbooks.Add(Template:="BollaFr").RunAutoMacros Which:=xlAutoOpen
    Else
      Workbooks.Add(Template:="Bolla").RunAutoMacros Which:=xlAutoOpen
    End If
End Sub
Sub Apri_Fattura()
Attribute Apri_Fattura.VB_Description = "Macro registrata il 18/09/98 da Paolo"
Attribute Apri_Fattura.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Apri_Fattura Macro
' Macro registrata il 18/09/98 da Paolo
'

'
'    Application.Run Range("Personal.xls!Apri_Database_Fatt_Bolle")
    If Workbooks("personal.xls").Sheets("Macro1").Evaluate("sede") = "" Then Call Rilancia_il_comando_Auto_Apri_su_Personal_e_Macro
    If Workbooks("personal.xls").Sheets("Macro1").Evaluate("sede") = "Parigi1" Then
      Workbooks.Add(Template:="FatturaFr").RunAutoMacros Which:=xlAutoOpen
    Else
      Workbooks.Add(Template:="Fattura").RunAutoMacros Which:=xlAutoOpen
    End If
End Sub
Sub Apri_Fattura_Elettronica()
    Workbooks.Add Template:="Fattura_Elettronica"
    Attiva_AutoOpen
End Sub
Sub Apri_Fatt_Accompagnatoria()
Attribute Apri_Fatt_Accompagnatoria.VB_Description = "Macro registrata il 18/09/98 da Paolo"
Attribute Apri_Fatt_Accompagnatoria.VB_ProcData.VB_Invoke_Func = " \n14"
'
' Apri_Fatt_Accompagnatoria Macro
' Macro registrata il 18/09/98 da Paolo
'

'
'    Application.Run Range("Personal.xls!Apri_Database_Fatt_Bolle")
    If Workbooks("personal.xls").Sheets("Macro1").Evaluate("sede") = "" Then Call Rilancia_il_comando_Auto_Apri_su_Personal_e_Macro
    If Workbooks("personal.xls").Sheets("Macro1").Evaluate("sede") = "Parigi1" Then
      Workbooks.Add(Template:="Fatt_AccFR").RunAutoMacros Which:=xlAutoOpen
    Else
      Workbooks.Add(Template:="Fatt_Acc").RunAutoMacros Which:=xlAutoOpen
    End If
End Sub
Sub Apri_Bolla_con_Valore()
'
' Apri_Bolla_con_Valore Macro
' Macro registrata il 18/09/98 da Paolo
'

'
'    Application.Run Range("Personal.xls!Apri_Database_Fatt_Bolle")
    If Workbooks("personal.xls").Sheets("Macro1").Evaluate("sede") = "" Then Call Rilancia_il_comando_Auto_Apri_su_Personal_e_Macro
    If Workbooks("personal.xls").Sheets("Macro1").Evaluate("sede") = "Parigi1" Then
      Workbooks.Add(Template:="Bolla_con_ValoreFr").RunAutoMacros Which:=xlAutoOpen
    Else
      Workbooks.Add(Template:="Bolla_con_Valore").RunAutoMacros Which:=xlAutoOpen
    End If
End Sub
Sub Salva_Bolla_Fattura()
    Application.Run "wztemplt.xla!Commit"
    ActiveWorkbook.Save
End Sub
Sub Attiva_AutoOpen()
Attribute Attiva_AutoOpen.VB_Description = "Macro registrata il 14/10/98 da Bologna"
Attribute Attiva_AutoOpen.VB_ProcData.VB_Invoke_Func = " \n14"
    Application.Run "wztemplt.xla!AutoOpenFromTemplate"
End Sub
Sub Aggiorna_Casella_discesa_Vai_A_Visual_Basic()
    ActiveSheet.Shapes("Casella_discesa_Vai_A").Select
    With Selection
        .ListFillRange = "Codici.xls!Categoria"
    End With
End Sub
Sub Apri_Costo_Pareti()
    Workbooks.Add Template:="Pareti"
    Application.Run Range("Auto_Open")
End Sub
Sub Apri_Costo_Cornici()
    Workbooks.Add Template:="Costo Cornici"
    Application.Run Range("Auto_Open")
End Sub
Sub Apri_Costo_Cabina_Soffio()
    Workbooks.Add Template:="Costo Cabina Soffio"
    Application.Run Range("Auto_Open")
End Sub
Sub Apri_Costo_Librerie()
    Workbooks.Add Template:="Costo Librerie Vertical"
    Application.Run Range("Auto_Open")
End Sub
Sub Apri_Costo_Tavoli()
    Workbooks.Add Template:="Costo Tavoli"
    Application.Run Range("Auto_Open")
End Sub
Sub Apri_CC()
    Workbooks.Add Template:="Conferma_Ordine"
    Application.Run Range("Auto_Open")
End Sub
Sub Apri_Costo_Parapetto_Elementi_Verticali()
    Workbooks.Add Template:="Costo Parapetto Elementi Verticali"
    Application.Run Range("Auto_apri")
End Sub
Sub Apri_CC_con_Scheda()
    Workbooks.Add Template:="Conferma_Ordine_Con_Scheda"
    Application.Run Range("Auto_apri")
End Sub
Sub Apri_Gestione_Altezze_piano_Rising()
    Workbooks.Add Template:="Gestione Altezze piano Rising"
End Sub
Sub Apri_Gestione_Altezze_piano_YEN()
    Workbooks.Add Template:="Gestione Altezze piano YEN"
End Sub
Sub Apri_Tariffe_Trasporti()
    Workbooks.Add Template:="Tariffe_Trasporti"
End Sub
Sub Aggiorna_Query()
    Selection.QueryTable.Refresh BackgroundQuery:=False
End Sub



