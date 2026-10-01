Attribute VB_Name = "Module4"

Private Function getMonthFromString(stringDate As String, source_format As String) As String
    
   
    If source_format = "dd/mm/yyyy" Then
        getMonthFromString = Mid(stringDate, 4, 2)
    ElseIf source_format = "mm/dd/yyyy" Then
        getMonthFromString = Left(stringDate, 2)
    End If

End Function

Private Function getYearFromString(stringDate As String, source_format As String) As String
 
 
     getYearFromString = Right(stringDate, 4)
End Function

Private Function getDayFromString(stringDate As String, source_format As String) As String
     
     If source_format = "dd/mm/yyyy" Then
        getDayFromString = Left(stringDate, 2)
    ElseIf source_format = "mm/dd/yyyy" Then
        getDayFromString = Mid(stringDate, 4, 2)
    End If
End Function

Sub calculate_yearly_rainfall()

    Dim dataStartCell As Range
    Dim outputStartCell As Range
    Dim currentCell As Range
    Dim currentDate As String
    Dim currentMonth As String
    Dim currentYear As String
    Dim dataRange As Range
    Dim yearlySum As Double
    Dim previousMonth As String
    Dim previousYear As String
    Dim yearNum As Integer
    Dim monthList As String
    Dim outMonth As Byte
    Dim cell As Range
    
    Dim dateNum As Double
    Dim inputRangeSize As Integer
    
    
    
    Application.ScreenUpdating = False
    
    Call ClearYearlyResults
    
    
    Set dataStartCell = Worksheets("Given Data Format").Range("A1")
           
    
    Set outputStartCell = Worksheets("Yearly Rainfall").Range("A1")
    
    
    With dataStartCell
        Range(.Offset(1, 0), .End(xlDown)).Name = "dataRange"
    End With
           
    
    Set dataRange = Range("dataRange")
    
    
    yearNum = 1
    
    
    dateNum = 0
    yearlySum = 0
    currentMonth = getMonthFromString(dataStartCell.Offset(1, 0).Value, "dd/mm/yyyy")
    previousMonth = getMonthFromString(dataStartCell.Offset(1, 0).Value, "dd/mm/yyyy")
    previousYear = getYearFromString(dataStartCell.Offset(1, 0).Value, "dd/mm/yyyy")
    
    
    With dataStartCell
    
        For Each cell In dataRange
            
            dateNum = dateNum + 1
            currentDate = cell.Value
            
            currentYear = getYearFromString(currentDate, "dd/mm/yyyy")
            currentMonth = getMonthFromString(currentDate, "dd/mm/yyyy")
                             
                If currentYear = previousYear Then
                    
                    yearlySum = yearlySum + .Offset(dateNum, 1).Value
                Else
                    
                    
                    outputStartCell.Offset(yearNum, 0).Value = previousYear
                    outputStartCell.Offset(yearNum, 1).Value = yearlySum
                    yearNum = yearNum + 1
                    yearlySum = 0
                    previousYear = currentYear
                    
                End If
        Next
        
        outputStartCell.Offset(yearNum, 0).Value = currentYear
        outputStartCell.Offset(yearNum, 1).Value = yearlySum
      
    End With

    
    Application.ScreenUpdating = True
End Sub

Sub calculate_rainfall_by_month()

    Dim dataStartCell As Range
    Dim outputStartCell As Range
    Dim currentCell As Range
    Dim currentDate As String
    Dim currentDay As String
    Dim currentMonth As String
    Dim currentYear As String
    Dim currentRainfall As Double
    Dim dataRange As Range
    Dim yearlySum As Double
    Dim monthlySum As Double
    Dim previousMonth As String
    Dim previousYear As String
    Dim monthList As String
    Dim monthNum As Byte
    Dim yearNum As Byte
    
    Dim cell As Range

    
    
    Application.ScreenUpdating = False
    
    
    
    Call ClearMonthlyResults
    
    
    Set dataStartCell = Worksheets("Given Data Format").Range("A1")
           
    
    Set outputStartCell = Worksheets("Required Format").Range("A1")
    
    
    With dataStartCell
        Range(.Offset(1, 0), .End(xlDown)).Name = "dataRange"
    End With
           
    
    Set dataRange = Range("dataRange")
    
    
    yearNum = 1
    
    
    yearlySum = 0
    monthlySum = 0
    monthNum = 1
    
    
    previousMonth = Month(dataStartCell.Offset(1, 0).Value)
    previousYear = Year(dataStartCell.Offset(1, 0).Value)
    
    
    With dataStartCell
    
        For Each cell In dataRange
            
            currentDate = cell.Value
            
            
            currentDay = Day(currentDate)
            currentYear = Year(currentDate)
            currentMonth = Month(currentDate)
                       
            
            currentRainfall = cell.Offset(0, 1).Value
            
                If currentMonth = previousMonth Then
                    
                    monthlySum = monthlySum + currentRainfall
                    
                    
                Else
                    
                                       
                    
                    
                    outputStartCell.Offset(yearNum, monthNum).Value = monthlySum
                                        
                    
                    monthlySum = 0 + currentRainfall
                    
                    
                    monthNum = monthNum + 1
                    
                End If
                
                If currentYear <> previousYear Then
                    
                    
                    
                    monthlySum = monthlySum + currentRainfall
                    
                    
                    If previousMonth = "12" Then
                        outputStartCell.Offset(yearNum, 0).Value = previousYear
                    End If
                    
                    
                    
                    
                    
                    
                    
                    
                    previousMonth = currentMonth
                    
                    yearlySum = 0
                    yearNum = yearNum + 1
                    
                    
                    monthlySum = 0 + currentRainfall
                    monthNum = 1
                    previousYear = currentYear
                    
                    
                End If

                
                
                previousMonth = currentMonth
                previousYear = currentYear
                
        Next
        
        
        outputStartCell.Offset(yearNum, monthNum) = monthlySum
        outputStartCell.Offset(yearNum, 0).Value = currentYear
        
    End With

    
    Application.ScreenUpdating = True
End Sub

Sub ClearYearlyResults()





    Sheets("Yearly Rainfall").Select
    Range("A2:B2").Select
    Range(Selection, Selection.End(xlDown)).Select
    Range("A2:B57").Select
    Selection.ClearContents
    Range("A1").Select
End Sub

Sub ClearMonthlyResults()





    Dim cell As Range
    
    Range("A3:C3").Select
    Range(Selection, Selection.End(xlToRight)).Select
    Range(Selection, Selection.End(xlDown)).Select
    Selection.ClearContents
    Range("A3").Select

End Sub
