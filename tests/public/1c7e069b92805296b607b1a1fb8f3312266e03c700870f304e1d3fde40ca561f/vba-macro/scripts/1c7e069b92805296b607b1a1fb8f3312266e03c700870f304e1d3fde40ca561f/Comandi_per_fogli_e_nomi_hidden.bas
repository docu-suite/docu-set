Attribute VB_Name = "Comandi_per_fogli_e_nomi_hidden"
Option Explicit

Sub ListNames()
'tale macro è da lanciare in un foglio pulito
Dim n As Name
Dim txt As String
Dim i As Long, x As Long

Columns("A:G").Clear
With ActiveWorkbook
For Each n In .Names
i = i + 1
Cells(i, 1) = n.Name
Cells(i, 6) = "x=" & n.RefersTo
Next
End With
End Sub

Sub ShowAllNames()
Dim n As Name
For Each n In ActiveWorkbook.Names
n.Visible = True
Next
End Sub

Sub UnHideSheets()
Dim sh
For Each sh In Sheets
sh.Visible = True
Next
End Sub

Sub DelRefErrors()
Dim n As Name
Dim txt As String
Dim i As Long, x As Long
On Error Resume Next
With ActiveWorkbook
For Each n In .Names
txt = n.RefersTo
If InStr(1, txt, "#REF") > 0 Then
n.Delete
x = x + 1
End If
Next
End With
MsgBox x & " #REF errors deleted"
End Sub

Sub DelAllNames()
Dim n As Name
Dim txt As String
Dim i As Long, x As Long

On Error Resume Next
With ActiveWorkbook
For Each n In .Names
n.Delete
Next
End With
End Sub
