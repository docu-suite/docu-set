Attribute VB_Name = "Test"

' questa Sub va messa dentro il codice del "foglio" excel e non in un modulo
'  e serve per fare la maiuscole automatiche inRange determinati

' a capo di tutto va il comando:

'Option Explicit

' poi successivamente

'Private Sub Worksheet_Change(ByVal Target As Range)
'On Error GoTo Salta_Sub
'    If Target.Cells.Count > 1 And WorksheetFunction.CountA(Target) = 0 Then Exit Sub
'    If Target = "" Then Exit Sub
'    If Not (Application.Intersect(Target, Range("I:I")) Is Nothing) Then
'    Target.Value = UCase(Target.Value)
'    End If
'Salta_Sub:

'End Sub

'-------------------------------------------------------------

Sub CommandBarButton_Click(ByVal Ctrl As CommandBarButton, ByVal CancelDefault As Boolean)
MsgBox ("cliccato")
End Sub


Sub test_paolo_per_doppio_click()
Dim Paolo As CommandBarControl
Set Paolo = CommandBars("Cinius_Moduli").Controls(4)


End Sub



