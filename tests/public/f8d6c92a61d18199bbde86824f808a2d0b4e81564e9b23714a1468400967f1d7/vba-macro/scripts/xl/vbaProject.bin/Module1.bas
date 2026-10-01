Attribute VB_Name = "Module1"
Sub 自動分頁()
行數 = 40
次數 = 1
'重設分頁線
    Cells.Select
    Range("A229").Activate
    ActiveSheet.ResetAllPageBreaks
'起始列
Rows("9:9").Select
'開始分頁
For 次數 = 1 To 6
    Selection.Offset(行數, 0).Select
    ActiveWindow.SelectedSheets.HPageBreaks.Add Before:=ActiveCell
Next

End Sub

