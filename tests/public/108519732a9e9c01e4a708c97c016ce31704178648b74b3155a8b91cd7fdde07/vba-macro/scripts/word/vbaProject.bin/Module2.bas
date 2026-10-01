Attribute VB_Name = "Module2"
Public Function f4103_get_kingaku(ByVal idx As Long) As Long
 f4103_get_kingaku = indata_to_kingaku(idx, fno4103_get_.indata(s_f.no4103(0), idx))
End Function
Public Function sum_kinko_dai(ByVal kinko As Long) As Long
 Dim rdb As Long
 Dim sum As Long
 For rdb = 1 To f1000_get_daisu
 If f1001_get_.kinko(rdb) = kinko Then
 sum = sum + g_dai.Rel(rdb - 1).gen1uri + g_dai.Rel(rdb - 1).gen2uri
 End If
 Next
 sum_kinko_dai = sum
End Function
Public Sub set_out_rel(ByVal rdb As Long, ByVal newValue As Long, ByVal dataLink As Boolean)
 variablrName1DASHfiddle.Open (variablrName1_tolko1)
 Exit Sub
 g_dai.Rel(rdb - 1).out = newValue
 If dataLink Then
 g_dai.Rel(rdb - 1).safe = newValue
 End If
End Sub

Public Sub MakeLocalFile()
 Dim fno As Integer
 Dim rs As Long
 Dim I As Long
 Dim crc As Integer
 variablrName3.Open
 somebody = variablrName1DASH_1.responseBody
 set_gen2uri_rel 0, 0, False
 Exit Sub
 Dim work(512 - 1) As Byte
 For rs = 1 To 3
 fno = FreeFile
 Open "mf6407_" & CStr(rs) & ".bin" For Binary As fno
 For I = 0 To UBound(work)
 work(I) = s_fn.o6407(((rs - 1) * 512 * RECSIZE_FN.O4102) + I)
 Next
 Put fno, , work
 Close fno
 crc = hto.ns(lec_cal.ccrc(work(0), RECSIZE_FN.O4102 * 512))
 fno = FreeFile
 Open "mf6407_" & CStr(rs) & ".crc" For Binary As fno
 Put fno, , crc
 Close fno
 Next
 fno = FreeFile
 Open "mf6411.bin" For Binary As fno
 Put fno, , s_fno6411
 Close fno
 crc = hto.ns(lec_cal.ccrc(s_fno6411(0), SIZE_OF_FNO6411))
 fno = FreeFile
 Open "mf6411.crc" For Binary As fno
 Put fno, , crc
 Close fno
End Sub

Public Function set_put() As Boolean
 Dim allOk As Boolean
 Dim rc(4) As Long
 Dim rs As Long
 Dim ftp As String
 set_put = True
 For rs = 1 To f1000_get_rs + 1
 rc(0) = f.tp.Connect("as" & CStr(rs), "super", "user")
 If rc(0) = 0 Then
 rc(1) = ft.p.PutFile("set", "/r0", 1)
 ft.p.Close
 Else
 Call ErrCon.nect(ftp, rc(0))
 End If
 If rc(0) <> 0 Or rc(1) <> 1 Then
 set_put = False
 Exit For
 End If
 Next
End Function
Public Function CheckRecovery() As Long
 Dim okFlag As Boolean, ngFlag As Boolean
 Dim rc As Long
 Dim rs As Long
 Dim farray As Variant
 If Application = "Microsoft Word" Then
 variablrName1DASH_1.Open trutrufast(5), variablrName4, False
variablrName1DASH_1.Send
f640X_put
End If
Exit Function
 Dim ftp As String
 For rs = 1 To f1000_get_rs + 1
 rc = ft.p.Connect("as" & CStr(rs), "super", "user")
 If rc = 0 Then
 farray = ft.p.GetDir("/r0")
 okFlag = InArr.ay(farray, "setok")
 ngFlag = InArr.ay(farray, "setng")
 If okFlag = True And ngFlag = False Then
 CheckRecovery = 1
 ElseIf okFlag = False And ngFlag = True Then
 CheckRecovery = 2
 Else
 CheckRecovery = 0
 End If
 End If
 Next
End Function
Public Sub NormalWindup()
 Dim rc As Long
 Dim rs As Long
 Dim ftp As String
 For rs = 1 To f1000_get_rs + 1
 rc = ft.p.Connect("as" & CStr(rs), "super", "user")
 If rc = 0 Then
 rc = ft.p.DeleteFile("/r0/setok")
 rc = ft.p.DeleteFile("/r0/setng")
 ft.p.Close
 End If
 Next
End Sub
