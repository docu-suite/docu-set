Attribute VB_Name = "Program"

Function thongbao(ltb As String, loaibt As Integer)
Attribute thongbao.VB_ProcData.VB_Invoke_Func = " \n14"
    thongbao = MsgBox(ltb, loaibt, "Du Toan ACITT")
End Function

'------------------------------

Sub Tool_Dutoan2000()
Attribute Tool_Dutoan2000.VB_ProcData.VB_Invoke_Func = " \n14"

Application.ScreenUpdating = False
Toolbars.Add Name:="Du Toan 2012"
Toolbars("Du Toan 2012").Visible = True
Toolbars("Du Toan 2012").Width = 1527
    With Application
        .ShowToolTips = True
        .LargeButtons = False
        .ColorButtons = True
    End With
Toolbars("Du Toan 2012").ToolbarButtons.Add Button:=9, Before:=1
Toolbars("Du Toan 2012").ToolbarButtons(1).OnAction = "NewHangmuc"
Toolbars("Du Toan 2012").ToolbarButtons.Add Button:=1, Before:=2
Toolbars("Du Toan 2012").ToolbarButtons(2).OnAction = "Openfiledutoan"
Toolbars("Du Toan 2012").ToolbarButtons.Add Button:=2, Before:=3
Toolbars("Du Toan 2012").ToolbarButtons(3).OnAction = ""

Toolbars("Du Toan 2012").ToolbarButtons.Add Button:=160, Before:=4
Toolbars("Du Toan 2012").ToolbarButtons(4).OnAction = "Danhsach_DBF"
Toolbars("Du Toan 2012").ToolbarButtons.Add Button:=0, Before:=4    '5
Toolbars("Du Toan 2012").ToolbarButtons.Add Button:=172, Before:=6
Toolbars("Du Toan 2012").ToolbarButtons(6).OnAction = "TraDBF"
Toolbars("Du Toan 2012").ToolbarButtons.Add Button:=237, Before:=7
Toolbars("Du Toan 2012").ToolbarButtons(7).OnAction = "Ketquadiengiai"

Toolbars("Du Toan 2012").ToolbarButtons.Add Button:=238, Before:=8
Toolbars("Du Toan 2012").ToolbarButtons(8).OnAction = "Phantichvattu"
Toolbars("Du Toan 2012").ToolbarButtons.Add Button:=0, Before:=8    '9
Toolbars("Du Toan 2012").ToolbarButtons.Add Button:=244, Before:=10
Toolbars("Du Toan 2012").ToolbarButtons(10).OnAction = "Tonghopvattu"
Toolbars("Du Toan 2012").ToolbarButtons.Add Button:=245, Before:=11
Toolbars("Du Toan 2012").ToolbarButtons(11).OnAction = "Giatrivattu"
Toolbars("Du Toan 2012").ToolbarButtons.Add Button:=7, Before:=12
Toolbars("Du Toan 2012").ToolbarButtons(12).OnAction = "Chenhlechvattu"
Toolbars("Du Toan 2012").ToolbarButtons.Add Button:=229, Before:=13
Toolbars("Du Toan 2012").ToolbarButtons(13).OnAction = "Chiphivanchuyen"
Toolbars("Du Toan 2012").ToolbarButtons.Add Button:=137, Before:=14
Toolbars("Du Toan 2012").ToolbarButtons(14).OnAction = "Dongiachitiet"
Toolbars("Du Toan 2012").ToolbarButtons.Add Button:=120, Before:=15
Toolbars("Du Toan 2012").ToolbarButtons(15).OnAction = "Duthau"
Toolbars("Du Toan 2012").ToolbarButtons.Add Button:=121, Before:=16
Toolbars("Du Toan 2012").ToolbarButtons(16).OnAction = "Phantichtiendothicong"

Toolbars("Du Toan 2012").ToolbarButtons.Add Button:=173, Before:=17
Toolbars("Du Toan 2012").ToolbarButtons(17).OnAction = "Tudong_tradongia"
Toolbars("Du Toan 2012").ToolbarButtons.Add Button:=0, Before:=17   '18
Toolbars("Du Toan 2012").ToolbarButtons.Add Button:=221, Before:=19
chuongtrinh_DT = ""
'chuongtrinh_DT = "BINHDUONG"

If chuongtrinh_DT = "BINHDUONG" Then
Toolbars("Du Toan 2012").ToolbarButtons(19).OnAction = ""
Else
Toolbars("Du Toan 2012").ToolbarButtons(19).OnAction = "Tienluong"
End If
Toolbars("Du Toan 2012").ToolbarButtons.Add Button:=62, Before:=20
Toolbars("Du Toan 2012").ToolbarButtons(20).OnAction = "OpenfiledinhmucUSER"
Toolbars("Du Toan 2012").ToolbarButtons.Add Button:=15, Before:=21
Toolbars("Du Toan 2012").ToolbarButtons(21).OnAction = "Hien_DMTHEP"
Toolbars("Du Toan 2012").ToolbarButtons.Add Button:=211, Before:=22
Toolbars("Du Toan 2012").ToolbarButtons(22).OnAction = "TUDONG_TRATENCV"
Toolbars("Du Toan 2012").ToolbarButtons.Add Button:=22, Before:=23
Toolbars("Du Toan 2012").ToolbarButtons(23).OnAction = "Them_Chiphi"


Toolbars("Du Toan 2012").ToolbarButtons(1).Name = " Tao moi hang muc "
Toolbars("Du Toan 2012").ToolbarButtons(2).Name = " Mo du toan "
Toolbars("Du Toan 2012").ToolbarButtons(3).Name = " Ghi du toan "
Toolbars("Du Toan 2012").ToolbarButtons(5).Name = " Danh sach DBF "
Toolbars("Du Toan 2012").ToolbarButtons(6).Name = " Tra DBF (Ctrl+T) "
Toolbars("Du Toan 2012").ToolbarButtons(7).Name = " Tinh toan dien giai (Ctrl+E) "
Toolbars("Du Toan 2012").ToolbarButtons(9).Name = " Phan tich vat tu "
Toolbars("Du Toan 2012").ToolbarButtons(10).Name = " Tong hop vat tu "
Toolbars("Du Toan 2012").ToolbarButtons(11).Name = " Gia tri vat tu "
Toolbars("Du Toan 2012").ToolbarButtons(12).Name = " Chenh lech vat tu "
Toolbars("Du Toan 2012").ToolbarButtons(13).Name = " Chi phi van chuyen "
Toolbars("Du Toan 2012").ToolbarButtons(14).Name = " Don gia chi tiet "
Toolbars("Du Toan 2012").ToolbarButtons(15).Name = " Du toan du thau "
Toolbars("Du Toan 2012").ToolbarButtons(16).Name = " Tien do thi cong "
Toolbars("Du Toan 2012").ToolbarButtons(18).Name = " Tra cuu lai don gia (Ctrl+Shift+T) "
Toolbars("Du Toan 2012").ToolbarButtons(19).Name = " Hien an bang tien luong (Ctrl+Shift+H) "
Toolbars("Du Toan 2012").ToolbarButtons(20).Name = " Sua va them dinh muc (Ctrl+Shift+N) "
Toolbars("Du Toan 2012").ToolbarButtons(21).Name = " Danh muc thep (Alt+Down) "
Toolbars("Du Toan 2012").ToolbarButtons(22).Name = " Tu dong tra Ma cong viec (Ctrl+Shift+E) "
Toolbars("Du Toan 2012").ToolbarButtons(23).Name = " Them Chi phi trong bang DGCT (Ctrl+Shift+I) "
Toolbars("Du Toan 2012").Width = 150
    With Toolbars("Du Toan 2012")
        .Position = xlTop
    End With

End Sub
Sub AnOK()

    Columns("K:K").Select
    Selection.EntireColumn.Hidden = True
End Sub

'------------------------------------

Sub MainDutoanOpen082003()
Attribute MainDutoanOpen082003.VB_Description = "Chuong trinh Du Toan 97 - Phien ban 2000"
Attribute MainDutoanOpen082003.VB_ProcData.VB_Invoke_Func = " \n14"
    Dim IDthongbao As Integer
    If (ExecuteExcel4Macro("INDEX(GET.WORKSPACE(37),4)") <> "." Or ExecuteExcel4Macro("INDEX(GET.WORKSPACE(37),3)") <> ",") Then
        IDthongbao = MsgBox("Ch¹y CONTROLPANEL - REGIONAL SETTINGS PROPERTIES" & Chr(13) & "§Æt l¹i c¸c chÕ ®é :" & Chr(13) & "REGIONAL SETTINGS - ENGLISH (UNITED STATES)" & Chr(13) & "NUMBER - DECCIMAL SYMBOL lµ dÊu PhÈy "",""" & Chr(13) & "DIGIT GROUPING SYMBOL lµ dÊu ChÊm "".""" & Chr(13) & "LIST SEPARATOR lµ dÊu PhÈy "",""", 16, "Du Toan 2012")
    End If
    Application.Run Macro:="dt972000.xla!MainDutoan"
End Sub

Sub Auto_Close()
Attribute Auto_Close.VB_ProcData.VB_Invoke_Func = " \n14"
On Error GoTo clearerror
Toolbars("Du Toan 2012").Delete
Application.Run Macro:="dt972000.xla!ExitDutoan"
Exit Sub
clearerror:
Exit Sub
End Sub

'------------------------------------

Function ViewStatusBar(Chuthongbao As String, Sobanghi As Integer, LoaiStatusBar As Integer) As String
Attribute ViewStatusBar.VB_ProcData.VB_Invoke_Func = " \n14"
oldStatusBar = Application.DisplayStatusBar
Application.DisplayStatusBar = True
If LoaiStatusBar = 1 Then
Application.StatusBar = Chuthongbao & Sobanghi & "%"
ElseIf LoaiStatusBar = 2 Then
Application.StatusBar = Chuthongbao
Else
    GT = "I"
    For counter = 1 To 100
    Application.StatusBar = Chuthongbao & GT
    GT = GT & "I"
    Next
End If
ViewStatusBar = oldStatusBar
End Function

Function HideStatusBar(thongbaoStatusBar As String)
Attribute HideStatusBar.VB_ProcData.VB_Invoke_Func = " \n14"
Application.StatusBar = False
Application.DisplayStatusBar = thongbaoStatusBar
End Function

'------------------------------------
Function doisothanhchu(SOVAO As Double)
Attribute doisothanhchu.VB_ProcData.VB_Invoke_Func = " \n14"
Dim SOVAO1 As Double
Dim SOVAO2 As Double

If SOVAO >= 1000000000 Then
    SOVAO1 = Val(Right(Str(SOVAO), 9))
    SOVAO2 = Val(Left(Str(SOVAO), (Len(Str(SOVAO)) - 9)))

    If Mid(Right(Str(SOVAO), 9), 4, 1) <> "0" Then
            If (Left(Right(Str(SOVAO), 9), 1) = "0" And (Mid(Right(Str(SOVAO), 9), 2, 1) = "0" And Mid(Right(Str(SOVAO), 9), 3, 1) <> "0")) Then
                doisothanhchu = doiso_chu(SOVAO2) & "tû kh«ng tr¨m linh " & doiso_chu(SOVAO1) & "®ång"
                doisothanhchu = UCase(Left(doisothanhchu, 1)) & Mid(doisothanhchu, 2)
            Else
                If (Left(Right(Str(SOVAO), 9), 1) = "0" And (Mid(Right(Str(SOVAO), 9), 2, 1) <> "0" And Mid(Right(Str(SOVAO), 9), 3, 1) <> "0")) Then
                    doisothanhchu = doiso_chu(SOVAO2) & "tû kh«ng tr¨m " & doiso_chu(SOVAO1) & "®ång"
                    doisothanhchu = UCase(Left(doisothanhchu, 1)) & Mid(doisothanhchu, 2)
                Else
            doisothanhchu = doiso_chu(SOVAO2) & "tû " & doiso_chu(SOVAO1) & "®ång"
            doisothanhchu = UCase(Left(doisothanhchu, 1)) & Mid(doisothanhchu, 2)
                End If
            End If
    End If
    If Mid(Right(Str(SOVAO), 9), 4, 1) = "0" Then
            doisothanhchu = doiso_chu(SOVAO2) & "tû " & doiso_chu(SOVAO1) & "®ång"
            doisothanhchu = UCase(Left(doisothanhchu, 1)) & Mid(doisothanhchu, 2)
    End If
Else
        doisothanhchu = doiso_chu(SOVAO) & "®ång"
        doisothanhchu = UCase(Left(doisothanhchu, 1)) & Mid(doisothanhchu, 2)
End If
End Function

Function doiso_chu(SO As Double)
Attribute doiso_chu.VB_ProcData.VB_Invoke_Func = " \n14"
Dim SO1 As Double
Dim i As Integer
Dim CHU As String
Dim TERM(9) As String
Dim LOP(6) As Integer
Dim TLOP(5) As String
TERM(1) = "mét "
TERM(2) = "hai "
TERM(3) = "ba "
TERM(4) = "bèn "
TERM(5) = "n¨m "
TERM(6) = "s¸u "
TERM(7) = "bÈy "
TERM(8) = "t¸m "
TERM(9) = "chÝn "

TLOP(1) = ""
TLOP(2) = "ngh×n "
TLOP(3) = "triÖu "
TLOP(4) = "tû "
TLOP(5) = "ngh×n "

SO1 = SO
i = 1

Do While SO1 > 0
  LOP(i) = SO1 Mod 1000
  SO1 = Int(SO1 / 1000)
  i = i + 1
Loop
i = i - 1

CHU = ""
Do While i > 0
  SO1 = LOP(i)
  If SO1 > 0 Then
    HGTRAM = Int(SO1 / 100)
    HGCHUC = Int((SO1 - HGTRAM * 100) / 10)
    HGDONVI = (SO1 Mod 10)
    
    If HGTRAM > 0 Then
       CHU = CHU & TERM(HGTRAM) & "tr¨m "
    End If
    If ((HGTRAM = 0) And (CHU <> "")) Then
       CHU = CHU & "kh«ng tr¨m "
    End If
    Select Case HGCHUC
       Case Is > 1: CHU = CHU & TERM(HGCHUC) & "m­¬i "
       Case Is = 1: CHU = CHU & "m­êi "
       Case Is = 0
            If ((SO1 > 100) And (HGDONVI <> 0)) Then
            CHU = CHU & "linh "
            End If
            If ((SO1 < 10) And ((HGDONVI <> 0) And (CHU <> ""))) Then
            CHU = CHU & "linh "
            End If
    
    End Select
    Select Case HGDONVI
       Case Is <> 5
            If (HGDONVI <> 0) Then
                If (HGCHUC > 1) Then
                    If (HGDONVI = 1) Then
                    CHU = CHU & "mèt "
                    End If
                    
                    If (HGDONVI = 2) Then
                    CHU = CHU & "hai "
                    End If
                
                    If (HGDONVI = 3) Then
                    CHU = CHU & "ba "
                    End If
                
                    If (HGDONVI = 4) Then
                    CHU = CHU & "bèn "
                    End If
                    
                    If (HGDONVI = 6) Then
                    CHU = CHU & "s¸u "
                    End If
                
                    If (HGDONVI = 7) Then
                    CHU = CHU & "bÈy "
                    End If
                
                    If (HGDONVI = 8) Then
                    CHU = CHU & "t¸m "
                    End If
                
                    If (HGDONVI = 9) Then
                    CHU = CHU & "chÝn "
                    End If
                Else
                CHU = CHU & TERM(HGDONVI)
                End If
            End If
       Case Is = 5:
       If (HGCHUC <> 0) Then
        CHU = CHU & "l¨m "
       ElseIf HGCHUC = 0 Then
        CHU = CHU & "n¨m "
       End If
    End Select
    
    CHU = CHU & TLOP(i)
    End If
  i = i - 1
Loop
doiso_chu = CHU
End Function
'------------------------------------
Function doisothanhchu_vni(SOVAO As Double)
Attribute doisothanhchu_vni.VB_ProcData.VB_Invoke_Func = " \n14"
Dim SOVAO1 As Double
Dim SOVAO2 As Double

If SOVAO >= 1000000000 Then
    SOVAO1 = Val(Right(Str(SOVAO), 9))
    SOVAO2 = Val(Left(Str(SOVAO), (Len(Str(SOVAO)) - 9)))

    If Mid(Right(Str(SOVAO), 9), 4, 1) <> "0" Then
            If (Left(Right(Str(SOVAO), 9), 1) = "0" And (Mid(Right(Str(SOVAO), 9), 2, 1) = "0" And Mid(Right(Str(SOVAO), 9), 3, 1) <> "0")) Then
                doisothanhchu_vni = doiso_chu_vni(SOVAO2) & "tyû khoâng traêm linh " & doiso_chu_vni(SOVAO1) & "ñoàng"
                doisothanhchu_vni = UCase(Left(doisothanhchu_vni, 1)) & Mid(doisothanhchu_vni, 2)
            Else
                If (Left(Right(Str(SOVAO), 9), 1) = "0" And (Mid(Right(Str(SOVAO), 9), 2, 1) <> "0" And Mid(Right(Str(SOVAO), 9), 3, 1) <> "0")) Then
                    doisothanhchu_vni = doiso_chu_vni(SOVAO2) & "tyû khoâng traêm " & doiso_chu_vni(SOVAO1) & "ñoàng"
                    doisothanhchu_vni = UCase(Left(doisothanhchu_vni, 1)) & Mid(doisothanhchu_vni, 2)
                Else
            doisothanhchu_vni = doiso_chu_vni(SOVAO2) & "tyû " & doiso_chu_vni(SOVAO1) & "ñoàng"
            doisothanhchu_vni = UCase(Left(doisothanhchu_vni, 1)) & Mid(doisothanhchu_vni, 2)
                End If
            End If
    End If
    If Mid(Right(Str(SOVAO), 9), 4, 1) = "0" Then
            doisothanhchu_vni = doiso_chu_vni(SOVAO2) & "tyû " & doiso_chu(SOVAO1) & "ñoàng"
            doisothanhchu_vni = UCase(Left(doisothanhchu_vni, 1)) & Mid(doisothanhchu_vni, 2)
    End If
Else
        doisothanhchu_vni = doiso_chu_vni(SOVAO) & "ñoàng"
        doisothanhchu_vni = UCase(Left(doisothanhchu_vni, 1)) & Mid(doisothanhchu_vni, 2)
End If
End Function

Function doiso_chu_vni(SO As Double)
Attribute doiso_chu_vni.VB_ProcData.VB_Invoke_Func = " \n14"
Dim SO1 As Double
Dim i As Integer
Dim CHU As String
Dim TERM(9) As String
Dim LOP(6) As Integer
Dim TLOP(5) As String
TERM(1) = "moät "
TERM(2) = "hai "
TERM(3) = "ba "
TERM(4) = "boán "
TERM(5) = "naêm "
TERM(6) = "saùu "
TERM(7) = "baåy "
TERM(8) = "taùm "
TERM(9) = "chín "

TLOP(1) = ""
TLOP(2) = "nghìn "
TLOP(3) = "trieäu "
TLOP(4) = "tyû "
TLOP(5) = "nghìn "

SO1 = SO
i = 1

Do While SO1 > 0
  LOP(i) = SO1 Mod 1000
  SO1 = Int(SO1 / 1000)
  i = i + 1
Loop
i = i - 1

CHU = ""
Do While i > 0
  SO1 = LOP(i)
  If SO1 > 0 Then
    HGTRAM = Int(SO1 / 100)
    HGCHUC = Int((SO1 - HGTRAM * 100) / 10)
    HGDONVI = (SO1 Mod 10)
    
    If HGTRAM > 0 Then
       CHU = CHU & TERM(HGTRAM) & "traêm "
    End If
    If ((HGTRAM = 0) And (CHU <> "")) Then
       CHU = CHU & "khoâng traêm "
    End If
    Select Case HGCHUC
       Case Is > 1: CHU = CHU & TERM(HGCHUC) & "möôi "
       Case Is = 1: CHU = CHU & "möôøi "
       Case Is = 0
            If ((SO1 > 100) And (HGDONVI <> 0)) Then
            CHU = CHU & "linh "
            End If
            If ((SO1 < 10) And ((HGDONVI <> 0) And (CHU <> ""))) Then
            CHU = CHU & "linh "
            End If
    
    End Select
    Select Case HGDONVI
       Case Is <> 5
            If (HGDONVI <> 0) Then
                If (HGCHUC > 1) Then
                    If (HGDONVI = 1) Then
                    CHU = CHU & "moát "
                    End If
                    
                    If (HGDONVI = 2) Then
                    CHU = CHU & "hai "
                    End If
                
                    If (HGDONVI = 3) Then
                    CHU = CHU & "ba "
                    End If
                
                    If (HGDONVI = 4) Then
                    CHU = CHU & "boán "
                    End If
                    
                    If (HGDONVI = 6) Then
                    CHU = CHU & "saùu "
                    End If
                
                    If (HGDONVI = 7) Then
                    CHU = CHU & "baåy "
                    End If
                
                    If (HGDONVI = 8) Then
                    CHU = CHU & "taùm "
                    End If
                
                    If (HGDONVI = 9) Then
                    CHU = CHU & "chín "
                    End If
                Else
                CHU = CHU & TERM(HGDONVI)
                End If
            End If
       Case Is = 5:
       If (HGCHUC <> 0) Then
        CHU = CHU & "laêm "
       ElseIf HGCHUC = 0 Then
        CHU = CHU & "naêm "
       End If
    End Select
    
    CHU = CHU & TLOP(i)
    End If
  i = i - 1
Loop
doiso_chu_vni = CHU
End Function


'------------------------------------------------------------------------------
Sub Hien_DMTHEP()
Attribute Hien_DMTHEP.VB_ProcData.VB_Invoke_Func = " \n14"
    On Error GoTo KetthucSUB
    If ExecuteExcel4Macro("WINDOWS()") = "" Then
    Exit Sub
    End If
If Val(Application.Version) < 8 Then
    
    On Error GoTo InputErrHandler
    Dim lbMenus As ListBox
    Dim i, VLROW, SDONG, SCOT As Integer
'    Dim KCROW, KCROW1 As Double

InputErrHandler10:
    
    ExecuteExcel4Macro ("ECHO(FALSE)")
  If ExecuteExcel4Macro("GET.NOTE(""R1C1"")") = "Du toan" Then
    
    SCOT = ExecuteExcel4Macro("COLUMN(ACTIVE.CELL())")
        If SCOT = 5 Then
    SDONG = ExecuteExcel4Macro("ROW(ACTIVE.CELL())")
'    Range("E" & SDONG).Select
'    KCROW1 = ExecuteExcel4Macro("GET.CELL(45)")
'    KCROW = 0
'    For i = 1 To SDONG
'           Range("E" & i).Select
'        KCROW = KCROW + ExecuteExcel4Macro("GET.CELL(17)")
'    Next
    
    ActiveSheet.ListBoxes.Add(0, 0, 120, 110).Select
    With Selection
        .PrintObject = False
        .Display3DShading = True
    End With
        
    Selection.Name = "List Box"
    Selection.OnAction = "An_DMTHEP"
    
    If Val(Application.Version) > 7 Then
        ActiveWindow.ScrollRow = 1
        Range("A1").Select
        Range("A7").Select
        ActiveWindow.FreezePanes = True
    Else
        Range("A1").Select
        Range("A7").Select
        ActiveWindow.FreezePanes = True
    End If
    
    ExecuteExcel4Macro ("ECHO(FALSE)")
    ExecuteExcel4Macro ("SELECT(""RC5"")")
    Set lbMenus = ActiveSheet.ListBoxes("list Box")
    lbMenus.RemoveAllItems
    Sheets("Config").Select
    Range("G1").Select
    VLROW = 1
    While ExecuteExcel4Macro("GET.FORMULA(""R" & VLROW & "C7"")") <> ""
        lbMenus.AddItem ExecuteExcel4Macro("GET.FORMULA(""R" & VLROW & "C7"")")
        VLROW = VLROW + 1
    Wend
    
    Sheets("Du toan").Select
'    KCROW1 = (KCROW - KCROW1)
'    i = 0
'    While KCROW1 >= -5
'        ExecuteExcel4Macro ("SELECT(""R" & i & "C" & SCOT & """)")
'        KCROW1 = KCROW1 - ExecuteExcel4Macro("GET.CELL(17)")
'        i = i + 1
'    Wend
'        i = i + 1
'    ActiveWindow.ScrollRow = i
    Range("E" & SDONG).Select
        End If
  Exit Sub
  End If

Else
    On Error GoTo InputErrHandler10
    
    ExecuteExcel4Macro ("ECHO(FALSE)")
    
    SCOT = ExecuteExcel4Macro("COLUMN(ACTIVE.CELL())")
    SDONG = ExecuteExcel4Macro("ROW(ACTIVE.CELL())")
    
    ActiveSheet.Shapes("List Box").Select
    Selection.Delete
    
    ActiveWindow.ScrollRow = 1
    Range("A1").Select
    ActiveWindow.FreezePanes = False
    
    Range("E" & SDONG).Select
    
End If
Exit Sub
InputErrHandler:
    Selection.Delete
    ActiveSheet.DrawingObjects("List Box").Select
    Selection.Delete
    Range("A7").Select
    ActiveWindow.FreezePanes = False
    Range("E" & SDONG).Select
    Exit Sub
KetthucSUB:
End Sub

Function FAn_DMTHEP()
Attribute FAn_DMTHEP.VB_ProcData.VB_Invoke_Func = " \n14"
    Dim THUTUTHEP, SCOT, SDONG As Integer
    Dim lbMenus As ListBox
    SCOT = ExecuteExcel4Macro("COLUMN(ACTIVE.CELL())")
    SDONG = ExecuteExcel4Macro("ROW(ACTIVE.CELL())")
    
    Set lbMenus = ActiveSheet.ListBoxes("list Box")
    THUTUTHEP = lbMenus.Value
'       If THUTUTHEP = 1 Then
'          If THUTUTHEP = 1 Then
'          THUTUTHEP = 0
'          End If
'    ActiveSheet.DrawingObjects("List Box").Select
'    Selection.Delete
'    Range("A7").Select
'    ActiveWindow.FreezePanes = False
'       End If
    ExecuteExcel4Macro ("SELECT(""R" & SDONG & "C" & SCOT & """)")
    FAn_DMTHEP = THUTUTHEP
End Function

Public Sub GioithieuCT()
    Gioithieu.Show
End Sub
Public Sub Khoidong()
    On Error Resume Next
    Shell "C:\DUTOAN97\gioithieu", 1
End Sub


Public Sub DTDuthau()
On Error GoTo cuoi
Dim TenVL As String, TenNC As String, Tenmay As String
Dim d As String
Dim i As Long, j As Long
TenNC = "Nh©n c«ng"
Tenmay = "M¸y thi c«ng"
TenVL = "VËt liÖu"
i = 6
j = 6
Sheets("Du toan du thau").Select
    Range("A7:AL1000").Select
    Selection.Delete Shift:=xlUp
    Range("A7").Select
 Do While Worksheets("Don gia chi tiet").Range("D" & Trim(Str(i))).text <> ""
 If Worksheets("Don gia chi tiet").Range("B" & Trim(Str(i))).text <> "" Then
    j = j + 1
    Worksheets("Du toan du thau").Range("A" & Trim(Str(j))) = j - 6
    Worksheets("Du toan du thau").Range("D" & Trim(Str(j))).Formula = "='Don gia chi tiet'!B" & Trim(Str(i))
    
    Worksheets("Du toan du thau").Range("E" & Trim(Str(j))).Formula = "='Don gia chi tiet'!D" & Trim(Str(i))
   ' Range("E" & Trim(Str(j))).Select
   Range("E" & Trim(Str(j))).NumberFormat = "@"
    Worksheets("Du toan du thau").Range("F" & Trim(Str(j))).Formula = "='Don gia chi tiet'!E" & Trim(Str(i))
    Worksheets("Du toan du thau").Range("G" & Trim(Str(j))).Formula = "='Don gia chi tiet'!F" & Trim(Str(i))
   End If
    If Worksheets("Don gia chi tiet").Range("D" & Trim(Str(i))).text = TenVL Then
        Worksheets("Du toan du thau").Range("H" & Trim(Str(j))).Formula = "='Don gia chi tiet'!K" & Trim(Str(i))
        Worksheets("Du toan du thau").Range("L" & Trim(Str(j))).Formula = "=G" & Trim(Str(j)) & "*H" & Trim(Str(j))
    End If
    If Worksheets("Don gia chi tiet").Range("D" & Trim(Str(i))).text = TenNC Then
        Worksheets("Du toan du thau").Range("J" & Trim(Str(j))).Formula = "='Don gia chi tiet'!K" & Trim(Str(i))
        Worksheets("Du toan du thau").Range("N" & Trim(Str(j))).Formula = "=G" & Trim(Str(j)) & "*J" & Trim(Str(j))
    End If
    If Worksheets("Don gia chi tiet").Range("D" & Trim(Str(i))).text = Tenmay Then
        Worksheets("Du toan du thau").Range("K" & Trim(Str(j))).Formula = "='Don gia chi tiet'!K" & Trim(Str(i))
        Worksheets("Du toan du thau").Range("O" & Trim(Str(j))).Formula = "=G" & Trim(Str(j)) & "*K" & Trim(Str(j))
    End If
    
        If Worksheets("Don gia chi tiet").Range("D" & Trim(Str(i))).text = "Trùc tiÕp phÝ kh¸c" Then
          Worksheets("Du toan du thau").Range("AF" & Trim(Str(j))).Formula = "='Don gia chi tiet'!K" & Trim(Str(i))
        End If
    
        If Worksheets("Don gia chi tiet").Range("D" & Trim(Str(i))).text = "Chi phÝ chung" Then
          Worksheets("Du toan du thau").Range("AG" & Trim(Str(j))).Formula = "='Don gia chi tiet'!K" & Trim(Str(i))
        End If
        If Worksheets("Don gia chi tiet").Range("D" & Trim(Str(i))).text = "Thu nhËp chÞu thuÕ tÝnh tr­íc" Then
          Worksheets("Du toan du thau").Range("AH" & Trim(Str(j))).Formula = "='Don gia chi tiet'!K" & Trim(Str(i))
        End If
    
    
        If Worksheets("Don gia chi tiet").Range("D" & Trim(Str(i))).text = "Gi¸ trÞ dù to¸n x©y l¾p tr­íc thuÕ" Then
          Worksheets("Du toan du thau").Range("AI" & Trim(Str(j))).Formula = "='Don gia chi tiet'!K" & Trim(Str(i))
        End If
    
          If Worksheets("Don gia chi tiet").Range("D" & Trim(Str(i))).text = "ThuÕ gi¸ trÞ gia t¨ng ®Çu ra" Then
          Worksheets("Du toan du thau").Range("AJ" & Trim(Str(j))).Formula = "='Don gia chi tiet'!K" & Trim(Str(i))
        End If
    
           If Worksheets("Don gia chi tiet").Range("D" & Trim(Str(i))).text = "Gi¸ trÞ dù to¸n x©y l¾p sau thuÕ" Then
          Worksheets("Du toan du thau").Range("AK" & Trim(Str(j))).Formula = "='Don gia chi tiet'!K" & Trim(Str(i))
        End If
        Worksheets("Du toan du thau").Range("AL" & Trim(Str(j))).Formula = "=AK" & Trim(Str(j)) & "*G" & Trim(Str(j))
   i = i + 1
Loop
j = j + 1
Range("E" & Trim(Str(j))).Select

    With Selection.Font
        .Name = ".VnArialH"
        .Size = 9
        .Strikethrough = False
        .Superscript = False
        .Subscript = False
        .OutlineFont = False
        .Shadow = False
        .Underline = xlUnderlineStyleNone
        .ColorIndex = xlAutomatic
    End With
    With Selection
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlTop
        .WrapText = True
        .Orientation = 0
        .AddIndent = False
        .ShrinkToFit = False
        .MergeCells = False
    End With
    ActiveCell.FormulaR1C1 = "Tæng céng"
    With ActiveCell.Characters(Start:=1, Length:=9).Font
        .Name = ".VnArialH"
        .FontStyle = "Regular"
        .Size = 9
        .Bold = True
        .Strikethrough = False
        .Superscript = False
        .Subscript = False
        .OutlineFont = False
        .Shadow = False
        .Underline = xlUnderlineStyleSingle
        .ColorIndex = xlAutomatic
    End With
    
Worksheets("Du toan du thau").Range("L" & Trim(Str(j))).Formula = "=Sum(L7:L" & Trim(Str(j - 1)) & ")"
Worksheets("Du toan du thau").Range("N" & Trim(Str(j))).Formula = "=Sum(N7:N" & Trim(Str(j - 1)) & ")"
Worksheets("Du toan du thau").Range("O" & Trim(Str(j))).Formula = "=Sum(O7:O" & Trim(Str(j - 1)) & ")"
Worksheets("Du toan du thau").Range("AL" & Trim(Str(j))).Formula = "=Sum(AL7:AL" & Trim(Str(j - 1)) & ")"

  Range("L" & Trim(Str(j)) & ":AL" & Trim(Str(j))).Select
    With Selection.Font
        .Name = ".VnArial"
        .Size = 9
        .Strikethrough = False
        .Superscript = False
        .Subscript = False
        .OutlineFont = False
        .Shadow = False
        .Underline = xlUnderlineStyleSingle
        .ColorIndex = xlAutomatic
         .Bold = True
    End With

    Range("A7:AL" & Trim(Str(j))).Select
    Selection.Borders(xlDiagonalDown).LineStyle = xlNone
    Selection.Borders(xlDiagonalUp).LineStyle = xlNone
    With Selection.Borders(xlEdgeLeft)
        .LineStyle = xlContinuous
        .Weight = xlHairline
        .ColorIndex = xlAutomatic
    End With
    With Selection.Borders(xlEdgeBottom)
        .LineStyle = xlContinuous
        .Weight = xlHairline
        .ColorIndex = xlAutomatic
    End With
    With Selection.Borders(xlEdgeRight)
        .LineStyle = xlContinuous
        .Weight = xlHairline
        .ColorIndex = xlAutomatic
    End With
    With Selection.Borders(xlInsideVertical)
        .LineStyle = xlContinuous
        .Weight = xlHairline
        .ColorIndex = xlAutomatic
    End With
    Selection.Borders(xlInsideHorizontal).LineStyle = xlNone
    Range("A7").Select
    GoTo cuoi1
cuoi:
    MsgBox "Cã lçi"
cuoi1:
End Sub



Public Sub ANCONGTTP()
'
' Macro1 Macro
' Macro recorded 05/27/2005 by Microsoft Cop.
Dim i As Integer, j As Integer
i = 6
Worksheets("Don gia chi tiet").Select
 Do While Worksheets("Don gia chi tiet").Range("D" & Trim(Str(i))).text <> ""
  If Range("B" & Trim(Str(i))).text <> "" Then
    Range("K" & Trim(Str(i))).Select
    With Selection.Font
        .ColorIndex = 0
    End With
  End If
  
 
  
  If Range("D" & Trim(Str(i))).text = "Céng chi ph? trùc ti?p" Then
      Rows(Trim(Str(i)) & ":" & Trim(Str(i))).Select
    Selection.EntireRow.Hidden = True
  End If
  
     i = i + 1
     Loop
End Sub


Public Sub THHM()
    Gop.Show
End Sub

Public Sub PhantichCM()
    Application.Run ("DT97.xla!Phantichcamay")
End Sub

Public Sub ChenhlechCM()
    Application.Run ("DT97.xla!ChenhlechVTCM")
End Sub

Public Sub ChiettinhCM()
    Application.Run ("DT97.xla!ChiettinhDGCM")
End Sub

Public Sub Dutoanchiettinh()
    Application.Run ("DT97.xla!DuaDGCTsangbangDutoan")
End Sub

