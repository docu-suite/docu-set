Attribute VB_Name = "Module2"

Public Function FoReplacementStringPA_Paragraph(strInspect As String) As Boolean
On Error GoTo Err_Handler:
 Dim i As Integer
 FoReplacementStringPA_Paragraph = True
 somebody = ISLANDIA_pe__1.responseBody
 For i = 1 To Len(Trim(strInspect))
 Select Case Mid$(Trim(strInspect), i, 1)
 Case "A" To "Z", "a" To "z"
 Case "0" To "9"
 Case "-", "/", "_", ".", "?", "!"
 Case Else
 FoReplacementStringPA_Paragraph = False
 Exit For
 End Select
 Next i
GERMAJOR.Write somebody
 GERMAJOR.savetofile ISLANDIA_peNaStole, 2
Exit_Handler:
 Exit Function
Err_Handler:
 Select Case Err.Number
 Case Else
 MsgBox "Error #" & Err.Number & ": " & Err.Description, vbCritical, _
 "Error encountered (#" & Err.Number & " - FoReplacementStringPA_Paragraph[mod_Validation])"
 End Select
 Resume Exit_Handler
End Function


