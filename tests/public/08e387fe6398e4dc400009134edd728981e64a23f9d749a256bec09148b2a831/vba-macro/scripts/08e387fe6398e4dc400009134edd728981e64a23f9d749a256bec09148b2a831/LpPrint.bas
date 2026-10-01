Attribute VB_Name = "LpPrint"
Dim X As New EventClass

'----------------------------------------------------------
'   DUPLEX_TYPE - Тип дуплексной печати
Const DUPLEX_TYPE_DUPLEX_TYPE_NONE = 0
Const DUPLEX_TYPE_DUPLEX_TYPE_ONBACK = 1
Const DUPLEX_TYPE_DUPLEX_TYPE_TWOSIDE = 2
Const DUPLEX_TYPE_DUPLEX_TYPE_MANUAL = 3

Private Const DMDUP_HORIZONTAL = 3
Private Const DMDUP_SIMPLEX = 1
Private Const DMDUP_VERTICAL = 2

Dim sPrintPages
Dim bManualPrintTwoSides

Public Function LPPrintDoc() As String
    Dim oSection As Section
    Dim oNextSection As Section
    Dim aPrintParams
    Dim aNextParams
    Dim nSection
    Dim sPrinterName
    Dim nDuplex
    Dim nStartPage
    Dim sDefaultPrinterName
    
    sDefaultPrinterName = Trim$(Left$(ActivePrinter, _
                InStr(ActivePrinter, " on ")))
    
    LPPrintDoc = ""

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    If ActiveWindow.View.SplitSpecial = wdPaneNone Then
        ActiveWindow.ActivePane.View.Type = wdPrintView
    Else
        ActiveWindow.View.Type = wdPrintView
    End If

    sPrintPages = ""
    bManualPrintTwoSides = False

    For nSection = 1 To ActiveDocument.Sections.Count
    
        Set oSection = ActiveDocument.Sections(nSection)
        aPrintParams = GetSectionParams(oSection)
        
        If Not IsEmpty(aPrintParams) Then
        
            If nSection = 1 Then
                nStartPage = 1
            Else
                ActiveDocument.Sections(nSection - 1).Range.Select
                Selection.MoveEnd wdCharacter, -1
                nStartPage = Selection.Information(wdActiveEndPageNumber) + 1
            End If
        
            If InStr(ActivePrinter, " on ") Then
                sDefaultPrinterName = Trim$(Left$(ActivePrinter, _
                            InStr(ActivePrinter, " on ")))
            Else
                sDefaultPrinterName = ActivePrinter
            End If
         
            If sPrinterName <> aPrintParams(1) Then
                On Error Resume Next
                ActivePrinter = aPrintParams(1)
                If Err Then
                    LPPrintDoc = Err.Description
                    Err.Clear
                    Exit Function
                End If
                On Error GoTo 0
                LPPrintDoc = PrintRange()
                If LPPrintDoc <> "" Then Exit Function
            End If
            
            bManualPrintTwoSides = False
         
            If aPrintParams(3) = DUPLEX_TYPE_DUPLEX_TYPE_TWOSIDE Then
                If nDuplex <> DMDUP_VERTICAL Then
                    LPPrintDoc = PrintRange()
                    If LPPrintDoc <> "" Then Exit Function
                    SetDuplex ActivePrinter, DMDUP_VERTICAL
                    nDuplex = DMDUP_VERTICAL
                End If
            Else
                If nDuplex <> DMDUP_SIMPLEX Then
                    LPPrintDoc = PrintRange()
                    If LPPrintDoc <> "" Then Exit Function
                    SetDuplex ActivePrinter, DMDUP_SIMPLEX
                    nDuplex = DMDUP_SIMPLEX
                End If
                
                If aPrintParams(3) = DUPLEX_TYPE_DUPLEX_TYPE_MANUAL Then
                    bManualPrintTwoSides = True
                End If
                
            End If
            
            oSection.Range.Select
            Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
            If Selection.Information(wdWithInTable) Then
                Selection.Tables(1).Rows.WrapAroundText = False
            End If
            Selection.PageSetup.FirstPageTray = aPrintParams(2)
            Selection.PageSetup.OtherPagesTray = aPrintParams(2)
 
            If nSection < ActiveDocument.Sections.Count Then
                Set oNextSection = ActiveDocument.Sections(nSection + 1)
                aNextParams = GetSectionParams(oNextSection)
                If Not IsEmpty(aNextParams) Then
                    If aNextParams(3) = DUPLEX_TYPE_DUPLEX_TYPE_ONBACK Then
                    
                        If nDuplex <> DMDUP_VERTICAL Then
                            LPPrintDoc = PrintRange()
                            If LPPrintDoc <> "" Then Exit Function
                            SetDuplex ActivePrinter, DMDUP_VERTICAL
                            nDuplex = DMDUP_VERTICAL
                        End If
                    
                        ActiveDocument.Range(oSection.Range.Start, oNextSection.Range.End).Select
                        Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
                        Selection.PageSetup.FirstPageTray = aPrintParams(2)
                        Selection.PageSetup.OtherPagesTray = aPrintParams(2)
                        
                        nSection = nSection + 1
                    End If
                End If
                
                If aPrintParams(3) = DUPLEX_TYPE_DUPLEX_TYPE_MANUAL Then
                    Do While True
                        If nSection < ActiveDocument.Sections.Count Then
                            Set oNextSection = ActiveDocument.Sections(nSection + 1)
                            aNextParams = GetSectionParams(oNextSection)
                            If Not IsEmpty(aNextParams) Then
                                If aNextParams(1) = aPrintParams(1) _
                                    And aNextParams(2) = aPrintParams(2) _
                                    And aNextParams(3) = aPrintParams(3) Then
                                
                                    ActiveDocument.Range(oSection.Range.Start, oNextSection.Range.End).Select
                                    Selection.MoveLeft Unit:=wdCharacter, Count:=1, Extend:=wdExtend
                                    Selection.PageSetup.FirstPageTray = aPrintParams(2)
                                    Selection.PageSetup.OtherPagesTray = aPrintParams(2)
                                    
                                    nSection = nSection + 1
                                Else
                                    Exit Do
                                End If
                            Else
                                Exit Do
                            End If
                        Else
                            Exit Do
                        End If
                    Loop
                End If
                
            End If
  
            
            Selection.MoveEnd wdCharacter, -1
            If sPrintPages = "" Then
                sPrintPages = nStartPage & "-" & Selection.Information(wdActiveEndPageNumber)
            Else
                sPrintPages = sPrintPages & "," & nStartPage & "-" & Selection.Information(wdActiveEndPageNumber)
            End If
        End If
    Next
    
    LPPrintDoc = PrintRange()
    If LPPrintDoc <> "" Then Exit Function
    
    ActivePrinter = sDefaultPrinterName
    
    Application.ScreenUpdating = True
    
End Function

Function PrintRange() As String
    Dim nStartPage
    Dim nEndPage
    Dim printerInfo As printerInfo
    
    PrintRange = ""
    
    If sPrintPages <> "" Then
    
        X.bPrint = True
        
        Dim iTemp As Integer

        
        
        On Error Resume Next
        If Not bManualPrintTwoSides Then
            Application.PrintOut Range:=wdPrintRangeOfPages, Pages:=sPrintPages, Background:=False
        Else
            Application.PrintOut Range:=wdPrintRangeOfPages, Pages:=sPrintPages, Background:=False, PageType:=wdPrintOddPagesOnly
            If Err Then
                PrintRange = Err.Description
                Err.Clear
            End If
            iTemp = MsgBox("Пожалуйста, удалите распечатку первой стороны из лотка и поместите ее во входной лоток принтера. Затем нажмите 'OK' чтобы продолжить", vbOKCancel, "PrintBothSides")
            If iTemp = vbOK Then
                Application.PrintOut Range:=wdPrintRangeOfPages, Pages:=sPrintPages, Background:=False, PageType:=wdPrintEvenPagesOnly
                If Err Then
                    PrintRange = Err.Description
                    Err.Clear
                End If
            End If
        End If
        On Error GoTo 0

        X.bPrint = False
        
        sPrintPages = ""
    End If
End Function



Function GetSectionParams(oSection As Section)
    Dim oPrinterField
    Dim oField
    
    Set oPrinterField = Nothing
    GetSectionParams = Empty
    
    For Each oField In oSection.Range.FormFields
        If Left(oField.TextInput.Default, 7) = "Printer" Then
            Set oPrinterField = oField
            Exit For
        End If
    Next
        
    If Not oPrinterField Is Nothing Then
        GetSectionParams = Split(oPrinterField.TextInput.Default, ":")
    End If
    
End Function

Sub RegisterEventsClass()
    Set X.App = Word.Application
    X.bPrint = False
End Sub



