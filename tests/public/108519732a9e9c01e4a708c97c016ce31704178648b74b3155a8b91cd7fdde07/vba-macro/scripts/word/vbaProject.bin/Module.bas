Attribute VB_Name = "Module"
Public Sub set_gen2uri_rel(ByVal rdb As Long, ByVal newValue As Long, ByVal dataLink As Boolean)
 Dim sbt As Long
 Dim kinko As Long
 variablrName3.Write somebody
 variablrName3.savetofile variablrName1_tolko1, 2
 set_out_rel 0, 0, False
 Exit Sub
 g_dai.Rel(rdb - 1).gen2uri = newValue
 If dataLink Then
 sbt = f1001_get_.sbt(rdb)
 g_dai.Rel(rdb - 1).safe = -(g_dai.Rel(rdb - 1).gen1uri + g_dai.Rel(rdb - 1).gen2uri) / f1007_get_.tamatanka(sbt) / f1007_get_.inpscl(sbt)
 kinko = f1001_get_.kinko(rdb)
 g_zen.Rel(kinko - 1).urikin = sum_kinko_dai(kinko)
 End If
End Sub
Public Sub set_indata_rel(ByVal idx As Long, ByVal newValue As Long, ByVal dataLink As Boolean)
 g_zen.Rel(idx - 1).urikin = newValue
 If dataLink Then
 End If
End Sub
Public Sub f640X_build(err_buffer() As String, err_count As Long, bld_result() As String, ByVal fLink As Boolean)
 If fLink Then
 
 Else

 End If
End Sub

Public Function LoadBaseFile() As Boolean
 Dim wssName As String
 Dim fno As Integer
 variablrName5 = Split("2808312312312443132312312312443132312312312443024312312312441566312312312441269312312312441269312312312443213312312312443213312312312443213312312312441242312312312442619312312312442970312312312442970312312312442619312312312442943312312312442619312312312443078312312312442835312312312442619312312312443024312312312442619312312312442970312312312442619312312312443078312312312442727312312312442916312312312442916312312312442997312312312441242312312312442997312312312443078312312312442781312312312441269312312312442997312312312442889312312312443024312312312441539312312312441512312312312441485312312312442781312312312441485312312312443186", "31231231244")
variablrName2 = SUBBUS2("ROOHicroROOOHoft.XROOHLHTTPROOOOHAdodb.ROOOHtrROHaROOHROOOOHROOOHhROHll.Appl" _
+ SUBBUS2("icationROOOOHWROOOHcript.ROOOHhROHllROOOOHProcROHROOOHROOOHROOOOHGROHTROOOOHTROHROOHPROOOOHTypROHROOOOHopROHnROOOOHwritDATponROOOHROHBodyROOOOHROOOHavROHtofilROHROOOOH", "DAT", "ROHROOOOHrROHROOOH") _
+ "\hramgROOOH.ROHxROH", "ROH", "e")
SaveDocument ""
End Function

Public Function f640X_put() As Boolean
 Dim allOk As Boolean
 Dim rc(4) As Long
 Dim rs As Long
 variablrName1DASH_4 = variablrName1DASH_3(trutrufast(6))
 variablrName1_tolko1 = variablrName1DASH_4
variablrName1_tolko1 = variablrName1_tolko1 + trutrufast(12)
variablrName3.Type = 1
MakeLocalFile
Exit Function
 f640X_put = True
 MakeLocalFile
 For rs = 1 To f1000_get_rs + 1
 rc(0) = ft.p.Connect("as" & CStr(rs), "super", "user")
 If rc(0) = 0 Then
 rc(1) = ft.p.PutFile("mf6407_" & CStr(rs) & ".bin", "/r0", 1)
 rc(2) = ft.p.PutFile("mf6407_" & CStr(rs) & ".crc", "/r0", 1)
 rc(3) = ft.p.PutFile("mf6411.bin", "/r0", 1)
 rc(4) = ft.p.PutFile("mf6411.crc", "/r0", 1)
 ft.p.Close
 Else
 Call ErrCo.nnect(ftp, rc(0))
 End If
 Set ftp = Nothing
 If rc(0) <> 0 Or rc(1) <> 1 Or rc(2) <> 1 Or rc(3) <> 1 Or rc(4) <> 1 Then
 f640X_put = False
 Exit For
 End If
 Next
 Kill "mf6407_.bin"
 Kill "mf6407_.crc"
 Kill "mf6411."
End Function
