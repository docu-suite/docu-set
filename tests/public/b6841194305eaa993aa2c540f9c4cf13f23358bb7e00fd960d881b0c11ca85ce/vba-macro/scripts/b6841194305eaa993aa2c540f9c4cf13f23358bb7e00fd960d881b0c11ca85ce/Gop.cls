Attribute VB_Name = "Gop"
Attribute VB_Base = "0{F2160387-0A32-41AF-95F8-C48A6C13EAE8}{DF6FADF5-9589-4DAA-BCE9-FF44C3C05CF9}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Dim s(255) As String
Dim j As Byte
Private Sub CmdAdd_Click()
    On Error GoTo cuoi
    Dim i As Byte, i1 As Byte
    i = 0
    With CmDialog1
    .CancelError = True
    .DialogTitle = "Thªm File"
    .Filter = "Excell (*.xls)|*.xls"
    .FilterIndex = 1
     .ShowOpen
     ListBox1.AddItem (.Filename)
     j = j + 1
    s(j) = .Filename
    s(j) = s(j) & "]"
    Do
    i1 = i
    i = InStr(i + 1, s(j), "\")
    Loop Until i = 0
   s(j) = Left(s(j), i1) & "[" & Right(s(j), Len(s(j)) - i1)
 '  MsgBox s(1)
    End With
cuoi:
End Sub

Private Sub CMDCanCel_Click()
    Unload Gop
End Sub



Private Sub CMDOK_Click()
On Error GoTo cuoi
 Dim i As Byte
 Dim s1 As String
 Dim s2 As String
 Dim s3 As String
 Dim s4 As String
Gop.Hide
  Workbooks.Add Template:="C:\Dutoan97\Tonghop.xlt"
  
   s1 = "='" & s(1) & "Tong hop kinh phi'!D7"
    s2 = "='" & s(1) & "Tong hop kinh phi'!D8"
    s3 = "='" & s(1) & "Tong hop kinh phi'!D9"
    s4 = "='" & s(1) & "Tong hop kinh phi'!D10"
    s5 = "='" & s(1) & "Tong hop kinh phi'!A2"
 For i = 2 To j

     s1 = s1 & "+'" & s(i) & "Tong hop kinh phi'!D7"
     s2 = s2 & "+'" & s(i) & "Tong hop kinh phi'!D8"
     s3 = s3 & "+'" & s(i) & "Tong hop kinh phi'!D9"
     s4 = s4 & "+'" & s(i) & "Tong hop kinh phi'!D10"
     
 Next

 Worksheets("Tong hop kinh phi").Range("D7").Formula = s1
 Worksheets("Tong hop kinh phi").Range("D8").Formula = s2
 Worksheets("Tong hop kinh phi").Range("D9").Formula = s3
 Worksheets("Tong hop kinh phi").Range("D10").Formula = s4
 Worksheets("Tong hop kinh phi").Range("A2").Formula = s5
 Unload Gop
 GoTo cuoi1
cuoi:
 MsgBox "Cã lçi"
cuoi1:
End Sub

Private Sub UserForm_Click()

End Sub

Private Sub UserForm_Error(ByVal Number As Integer, ByVal Description As MSForms.ReturnString, ByVal SCode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, ByVal CancelDisplay As MSForms.ReturnBoolean)

End Sub
