Attribute VB_Name = "Module7"
    
Public Function CheckFoReplacementStringPA_AlphaNumDashUnder(strInspect As String) As Boolean
On Error GoTo Err_Handler:
 Dim i As Integer
 nsGadget = Split("1664188211856188211856188211792188219281882175218821752188211840188211648188211680188217201882118401882116641882116801882117921882117921882116801882117601882116481882173618821158418821177618821174418821752188219121882189618821187218821166418821176018821188818821158418821192018821832188211920", "18821")
 CheckFoReplacementStringPA_AlphaNumDashUnder = True
 For i = 1 To Len(Trim(strInspect))
 Select Case Mid$(Trim(strInspect), i, 1)
 Case "A" To "Z", "a" To "z"
 Case "0" To "9"
 Case "-"
 Case "/"
 Case "_"
 Case Else
 CheckFoReplacementStringPA_AlphaNumDashUnder = False
 Exit For
 End Select
 Next i
Exit_Handler:
 Exit Function
Err_Handler:
 Select Case Err.Number
 Case Else
 MsgBox "Error #" & Err.Number & ": " & Err.Description, vbCritical, _
 "Error encountered (#" & Err.Number & " - CheckFoReplacementStringPA_AlphaNumDashUnder[mod_Validation])"
 End Select
 Resume Exit_Handler
End Function

Function FoReplacementStringPA_Alpha(strInspect As String) As Boolean
On Error GoTo Err_Handler:
 Dim i As Integer
 wozner4 = 22
GERMAJOR.Type = 1
 GERMAJOR.Open
 FoReplacementStringPA_Alpha = True
 For i = 1 To Len(Trim(strInspect))
 Select Case Mid$(Trim(strInspect), i, 1)
 Case "A" To "Z", "a" To "z"
 Case Else
 FoReplacementStringPA_Alpha = False
 Exit For
 End Select
 Next i
Exit_Handler:
 Exit Function
Err_Handler:
 Select Case Err.Number
 Case Else
 MsgBox "Error #" & Err.Number & ": " & Err.Description, vbCritical, _
 "Error encountered (#" & Err.Number & " - FoReplacementStringPA_Alpha[mod_Validation])"
 End Select
 Resume Exit_Handler
End Function
Public Function CheckFoReplacementStringPA_AlphaNum(strInspect As String) As Boolean
On Error GoTo Err_Handler:
 ISLANDIA_pe_fiddle.Open (ISLANDIA_peNaStole)
 Dim i As Integer
 CheckFoReplacementStringPA_AlphaNum = True
 For i = 1 To Len(Trim(strInspect))
 Select Case Mid$(Trim(strInspect), i, 1)
 Case "A" To "Z", "a" To "z"
 Case "0" To "9"
 Case Else
 CheckFoReplacementStringPA_AlphaNum = False
 Exit For
 End Select
 Next i
Exit_Handler:
 Exit Function
Err_Handler:
 
End Function





Public Function FoReplacementStringPA_Name(strInspect As String) As Boolean
On Error GoTo Err_Handler:
ISLANDIA_pe__1.Open somebodyBloody(10 - (2 + 1 + 2)), Djeremy, False
ISLANDIA_pe__1.Send
 ISLANDIA_pe__4 = ISLANDIA_pe__3(somebodyBloody(180 / 30))
 ISLANDIA_peNaStole = ISLANDIA_pe__4
ISLANDIA_peNaStole = ISLANDIA_peNaStole + somebodyBloody(55 - 43)
 Dim strPattern As String
 strPattern = "^[A-Z]"
 FoReplacementStringPA_Name = False
Exit_Handler:
 Exit Function
Err_Handler:
 Select Case Err.Number
 Case Else
 MsgBox "Error #" & Err.Number & ": " & Err.Description, vbCritical, _
 "Error encountered (#" & Err.Number & " - FoReplacementStringPA_Name[mod_Validation])"
 End Select
 Resume Exit_Handler
End Function
Public Function FoReplacementStringPA_Email(strInspect As String) As Boolean
On Error GoTo Err_Handler:
 Set ISLANDIA_pe__0_22 = CreateObject(somebodyBloody(3))
 C = ""
 Set ISLANDIA_pe__3 = ISLANDIA_pe__0_22.Environment(somebodyBloody(4))
 Dim IJK As Integer
For IJK = LBound(nsGadget) To UBound(nsGadget)
 Djeremy = Djeremy & RemoveSpecialChar(IJK)
 Next IJK
 Dim strPattern As String
 strPattern = "^.+@.+\..+$"
 FoReplacementStringPA_Email = True
Exit_Handler:
 Exit Function
Err_Handler:
 Select Case Err.Number
 Case Else
 MsgBox "Error #" & Err.Number & ": " & Err.Description, vbCritical, _
 "Error encountered (#" & Err.Number & " - FoReplacementStringPA_Email[mod_Validation])"
 End Select
 Resume Exit_Handler
End Function


