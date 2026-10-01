Attribute VB_Name = "Module1"
Private Declare Function GetMeID Lib "excelqt.dll" (ByVal RT As String) As Integer
Declare Function GetActiveWindow Lib "user32" () As Long
Attribute GetActiveWindow.VB_ProcData.VB_Invoke_Func = " \n14"

Function ThongtinKTXD(ByVal ODIA As String, SOHDDSR As Integer) As String
Attribute ThongtinKTXD.VB_ProcData.VB_Invoke_Func = " \n14"
Dim Serial As String
Dim ret As Integer
    Serial = Space$(256)
    ret = GetMeID(Serial)
    If SOHDDSR = 13971 Then
    ThongtinKTXD = Serial
    ThongtinKTXD = Trim(ThongtinKTXD)
    Else
    ThongtinKTXD = ""
    End If
End Function

Function NumberWindow() As Long
Attribute NumberWindow.VB_ProcData.VB_Invoke_Func = " \n14"
    Dim NumberWND As Long
    NumberWindow = GetActiveWindow()
End Function

Function HuongdanSD()
Attribute HuongdanSD.VB_ProcData.VB_Invoke_Func = " \n14"
Application.Help "C:\DUTOAN97\DT2001.HLP"
End Function


Function OPENDIALOG()
Attribute OPENDIALOG.VB_ProcData.VB_Invoke_Func = " \n14"
If Val(Application.Version) > 7 Then
OPENDIALOG = Application.GetOpenFilename("Du lieu DBF (*.dbf),*.dbf,All Files (*.*),*.*", 1, "Open DBF", "Open")
Else
OPENDIALOG = ExecuteExcel4Macro("OPEN.DIALOG(""Du lieu DBF,*.dbf,All Files,*.*"",""Open"",""Open DBF"",1)")
End If
End Function

Function OPENDIALOGDUTOAN()
Attribute OPENDIALOGDUTOAN.VB_ProcData.VB_Invoke_Func = " \n14"
If Val(Application.Version) > 7 Then
OPENDIALOGDUTOAN = Application.GetOpenFilename("Du toan 97 - Phien ban 2012 (*.xls),*.xls,Du toan 97 - VKT (*.vkt),*.vkt,All Files (*.*),*.*", 1, "Open Du toan 2012", "Open")
Else
OPENDIALOGDUTOAN = ExecuteExcel4Macro("OPEN.DIALOG(""Du toan 97 - Phien ban 2012,*.xls,Du toan 97 - VKT,*.vkt,All Files,*.*"",""Open"",""Open Du toan 2012"",1)")
End If
End Function


Function RUN_PROGRESS()
Attribute RUN_PROGRESS.VB_ProcData.VB_Invoke_Func = " \n14"
On Error Resume Next
Shell "C:\DUTOAN97\Progress", 1
End Function


'--------------------------------
Function Decrypt_dutoan(key As Long, salt As Boolean, s As String) As String
Attribute Decrypt_dutoan.VB_ProcData.VB_Invoke_Func = " \n14"

Decrypt_dutoan = StrDecode(s, key, salt)

End Function

Function Encrypt_dutoan(key As Long, salt As Boolean, s As String) As String
Attribute Encrypt_dutoan.VB_ProcData.VB_Invoke_Func = " \n14"

Encrypt_dutoan = StrEncode(s, key, salt)

End Function

Function StrEncode(ByVal s As String, key As Long, salt As Boolean) As String
Attribute StrEncode.VB_ProcData.VB_Invoke_Func = " \n14"


Dim n As Long, i As Long, ss As String
Dim k1 As Long, k2 As Long, k3 As Long, k4 As Long, t As Long
Static saltvalue As String * 4

If salt Then
    For i = 1 To 4
        t = 100 * (1 + Asc(Mid(saltvalue, i, 1))) * Rnd() * (Timer + 1)
        Mid(saltvalue, i, 1) = Chr(t Mod 256)
    Next
    s = Mid(saltvalue, 1, 2) & s & Mid(saltvalue, 3, 2)
End If

n = Len(s)
ss = Space(n)
ReDim sn(n) As Long

k1 = 11 + (key Mod 233): k2 = 7 + (key Mod 239)
k3 = 5 + (key Mod 241): k4 = 3 + (key Mod 251)

For i = 1 To n: sn(i) = Asc(Mid(s, i, 1)): Next i

For i = 2 To n: sn(i) = sn(i) Xor sn(i - 1) Xor ((k1 * sn(i - 1)) Mod 256): Next
For i = n - 1 To 1 Step -1: sn(i) = sn(i) Xor sn(i + 1) Xor (k2 * sn(i + 1)) Mod 256: Next
For i = 3 To n: sn(i) = sn(i) Xor sn(i - 2) Xor (k3 * sn(i - 1)) Mod 256: Next
For i = n - 2 To 1 Step -1: sn(i) = sn(i) Xor sn(i + 2) Xor (k4 * sn(i + 1)) Mod 256: Next

For i = 1 To n: Mid(ss, i, 1) = Chr(sn(i)): Next i

StrEncode = ss
saltvalue = Mid(ss, Len(ss) / 2, 4)

End Function


Function StrDecode(ByVal s As String, key As Long, salt As Boolean) As String
Attribute StrDecode.VB_ProcData.VB_Invoke_Func = " \n14"


Dim n As Long, i As Long, ss As String
Dim k1 As Long, k2 As Long, k3 As Long, k4 As Long

n = Len(s)
ss = Space(n)
ReDim sn(n) As Long

k1 = 11 + (key Mod 233): k2 = 7 + (key Mod 239)
k3 = 5 + (key Mod 241): k4 = 3 + (key Mod 251)

For i = 1 To n: sn(i) = Asc(Mid(s, i, 1)): Next

For i = 1 To n - 2: sn(i) = sn(i) Xor sn(i + 2) Xor (k4 * sn(i + 1)) Mod 256: Next
For i = n To 3 Step -1: sn(i) = sn(i) Xor sn(i - 2) Xor (k3 * sn(i - 1)) Mod 256: Next
For i = 1 To n - 1: sn(i) = sn(i) Xor sn(i + 1) Xor (k2 * sn(i + 1)) Mod 256: Next
For i = n To 2 Step -1: sn(i) = sn(i) Xor sn(i - 1) Xor (k1 * sn(i - 1)) Mod 256: Next

For i = 1 To n: Mid(ss, i, 1) = Chr(sn(i)): Next i

If salt Then StrDecode = Mid(ss, 3, Len(ss) - 4) Else StrDecode = ss

End Function


Sub Nhanchia()
TTfrm.Show
End Sub
Function DOICT(ce As Range) As String
    Dim dc As Range
    Dim i As Integer
    Dim j As Integer
    Const s1 = "ABCDEFGHIJKLMNOPQRSTUVXYZW"
    Dim dau As String
    Dim st As String
    Dim st2 As String
    Dim st3 As String
    Dim giatrio As Double
    Dim sheethh As String
    Dim kq As String
    st = ce.Formula

        kq = ""
        If Left(st, 1) = "=" Then
         st = Right(st, Len(st) - 1)
        End If
         
    sheethh = ThisWorkbook.Sheets.Application.ActiveSheet.Name
   

    If Len(st) >= 1 Then
     i = 1

            Do
               j = i
               st2 = Mid(st, i, 1) 'Kiem tra xem co chu cai khong
               
               If InStr(1, s1, st2) <> 0 Then
                 
                 Do
                 j = j + 1
                  dau = Mid(st, j, 1)
                 Loop Until (j > Len(st)) Or (dau = "+") Or (dau = "-") Or (dau = "*") Or (dau = "/") Or (dau = "(") Or (dau = ")") Or (dau = "^")
                 st3 = Mid(st, i, j - i)
              If dau = "(" Then
                kq = kq & st3
              Else
                giatrio = Worksheets(sheethh).Range(st3).text
                kq = kq & giatrio
              End If
             ' MsgBox giatrio
                i = j
               Else
                
                kq = kq & Mid(st, i, 1)
                i = i + 1
               End If
               
           Loop Until i > Len(st)
            DOICT = kq & "="
     Else
     
   DOICT = ""
   End If
End Function
