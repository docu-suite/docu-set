Attribute VB_Name = "TTfrm"
Attribute VB_Base = "0{D8DDCB21-829A-442D-BB4E-1C8C8A55CB1F}{A5A78824-026C-4567-8ABC-EB0AF566BF1E}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False


Option Explicit

Private Sub CommandButton1_Click()

    Dim text As String, t1 As String, t2 As String
    Dim c
    text = Text1.text
    
    For Each c In Selection.Cells
      '  MsgBox c.Formula
      t1 = c.Formula
      If Left(t1, 1) = "=" Then
         t1 = Right(t1, Len(t1) - 1)
         t1 = "(" & t1 & ")"
      End If
      t2 = text
      t2 = Replace(text, "zz", t1, 1, , vbDatabaseCompare)
      c.Formula = "=" & t2
    Next
    End
End Sub

Private Sub CommandButton2_Click()
    End
End Sub

