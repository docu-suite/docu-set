Attribute VB_Name = "Printers"
' Адаптированный код
' Исходную версию можно найти на
' http://word.mvps.org/FAQs/MacrosVBA/AvailablePrinters.htm
' http://pubs.logicalexpressions.com/pub0009/LPMArticle.asp?ID=101

Option Explicit
  
' Константы для DeviceCapabilities
' Номер лотка
Private Const DC_BINS = 6
' Название лотка
Private Const DC_BINNAMES = 12

' Константы для EnumPrinters
' Удаленные принтеры
Const PRINTER_ENUM_CONNECTIONS = &H4
' Локальные принтеры
Const PRINTER_ENUM_LOCAL = &H2
    
#If VBA7 Then
' Подцепим функцию DeviceCapabilities, с помощью будем получать информацию о лотках
Private Declare PtrSafe Function DeviceCapabilities Lib "winspool.drv" _
    Alias "DeviceCapabilitiesA" (ByVal lpDeviceName As String, _
    ByVal lpPort As String, ByVal iIndex As LongPtr, lpOutput As Any, _
    ByVal dev As LongPtr) As LongPtr

' Подцепим функцию EnumPrinters, с помощью будем получать список имен принтеров
Private Declare PtrSafe Function EnumPrinters Lib "winspool.drv" Alias "EnumPrintersA" _
        (ByVal Flags As LongPtr, ByVal name As String, ByVal Level As LongPtr, _
        pPrinterEnum As LongPtr, ByVal cdBuf As LongPtr, pcbNeeded As LongPtr, _
        pcReturned As LongPtr) As LongPtr
        
' Подцепим функции для работы со строками
' Копирование строки
Private Declare PtrSafe Function PtrToStr Lib "kernel32" Alias "lstrcpyA" _
        (ByVal RetVal As String, ByVal Ptr As LongPtr) As LongPtr

' Длина строки
Private Declare PtrSafe Function StrLen Lib "kernel32" Alias "lstrlenA" _
       (ByVal Ptr As LongPtr) As LongPtr
#Else
' Подцепим функцию DeviceCapabilities, с помощью будем получать информацию о лотках
Private Declare Function DeviceCapabilities Lib "winspool.drv" _
    Alias "DeviceCapabilitiesA" (ByVal lpDeviceName As String, _
    ByVal lpPort As String, ByVal iIndex As Long, lpOutput As Any, _
    ByVal dev As Long) As Long

' Подцепим функцию EnumPrinters, с помощью будем получать список имен принтеров
Private Declare Function EnumPrinters Lib "winspool.drv" Alias "EnumPrintersA" _
        (ByVal Flags As Long, ByVal name As String, ByVal Level As Long, _
        pPrinterEnum As Long, ByVal cdBuf As Long, pcbNeeded As Long, _
        pcReturned As Long) As Long
        
' Подцепим функции для работы со строками
' Копирование строки
Private Declare Function PtrToStr Lib "kernel32" Alias "lstrcpyA" _
        (ByVal RetVal As String, ByVal Ptr As Long) As Long

' Длина строки
Private Declare Function StrLen Lib "kernel32" Alias "lstrlenA" _
       (ByVal Ptr As Long) As Long
#End If
       

' Возвращает массив с именами принтеров
Public Function ListPrinters() As Variant

    ' Признак удачного выполнения
    Dim bSuccess As Boolean
    ' Необходимый размер буфера
    Dim iBufferRequired As Long
    ' Размер буфера
    Dim iBufferSize As Long
    ' Буфер
    Dim iBuffer() As Long
    ' Количество принтеров
    Dim iEntries As Long
    ' Итератор
    Dim iIndex As Long
    ' Имя принтера
    Dim strPrinterName As String
    ' Dummy
    Dim iDummy As Long
    ' Массив имен принтеров
    Dim strPrinters() As Variant

    ' Начальный размер буфера, не большой
    iBufferSize = 3072

    ReDim iBuffer((iBufferSize \ 4) - 1) As Long

    ' Попробуем получить имена принтеров
    bSuccess = EnumPrinters(PRINTER_ENUM_CONNECTIONS Or _
            PRINTER_ENUM_LOCAL, vbNullString, _
            1, iBuffer(0), iBufferSize, iBufferRequired, iEntries)
    
    ' Не получилось - попробуем увеличить буфер и повторим
    If Not bSuccess Then
        If iBufferRequired > iBufferSize Then
            iBufferSize = iBufferRequired
        End If
        bSuccess = EnumPrinters(PRINTER_ENUM_CONNECTIONS Or _
                PRINTER_ENUM_LOCAL, vbNullString, _
                1, iBuffer(0), iBufferSize, iBufferRequired, iEntries)
    End If
    
    ' Не получилось - выходим (?)
    If Not bSuccess Then
        Exit Function
    Else
        ' Заполним массив
        ReDim strPrinters(iEntries - 1)
        For iIndex = 0 To iEntries - 1
            ' Получим имя принтера
            strPrinterName = Space$(StrLen(iBuffer(iIndex * 4 + 2)))
            iDummy = PtrToStr(strPrinterName, iBuffer(iIndex * 4 + 2))
            strPrinters(iIndex) = strPrinterName
        Next iIndex
    End If
    
    ' Вернем массив
    ListPrinters = strPrinters

End Function ' ListPrinters

' Возвращает массив номеров лотков принтера
Public Function GetPrinterBinNumbers(sPrinterName As String) As Variant

    'Code adapted from Microsoft KB article Q194789
    'HOWTO: Determine Available PaperBins with DeviceCapabilities API
    
    ' Количество лотков
    Dim iBins As Long
    ' Массив номеров лотков (Integer)
    Dim iIntegerBinArray() As Integer
    ' Массив номеров лотков
    Dim iBinArray() As Variant
    ' Имя порта
    Dim sPort As String
    ' Итератор
    Dim ct As Long
    
    sPort = GetPrinterPort(sPrinterName)

    ' Получим количество лотков
    iBins = DeviceCapabilities(sPrinterName, sPort, _
        DC_BINS, ByVal vbNullString, 0)

    ' Зададим размер массива номеров лотков
    
    If iBins > 0 Then
    
        ReDim iIntegerBinArray(0 To iBins - 1)
        ReDim iBinArray(0 To iBins - 1)
    
        ' Заполним массив
        iBins = DeviceCapabilities(sPrinterName, sPort, _
        DC_BINS, iIntegerBinArray(0), 0)
        
        For ct = 0 To iBins - 1
            iBinArray(ct) = iIntegerBinArray(ct)
        Next ct
    End If

    ' Вернем массив
    GetPrinterBinNumbers = iBinArray
End Function ' GetPrinterBinNumbers

' Возвращает массив имен лотков принтера
Public Function GetPrinterBinNames(sPrinterName As String) As Variant
    
    'Code adapted from Microsoft KB article Q194789
    'HOWTO: Determine Available PaperBins with DeviceCapabilities API

    ' Количество лотков
    Dim iBins As Long
    ' Итератор
    Dim ct As Long
    ' Список имен лотков
    Dim sNamesList As String
    ' Временная переменная для имени лотка
    Dim sNextString As String
    ' Массив имен лотков
    Dim vBins() As Variant
    ' Имя порта
    Dim sPort As String
    
    sPort = GetPrinterPort(sPrinterName)

    ' Получим количество лотков
    iBins = DeviceCapabilities(sPrinterName, sPort, _
        DC_BINS, ByVal vbNullString, 0)

    ' Выставим размер строки, чтобы туда влезли все наименования лотков
    ' 24 символа на имя,
    sNamesList = String(24 * iBins, 0)

    ' Получим строку с именами лотков
    iBins = DeviceCapabilities(sPrinterName, sPort, _
        DC_BINNAMES, ByVal sNamesList, 0)

    ' Зададим размер массива имен лотков
    ' если количество лотков > 0
    If iBins > 0 Then
    
        ReDim vBins(0 To iBins - 1)
        ' Распарсим строку с именами и запихнем ее в массив
        For ct = 0 To iBins - 1
            sNextString = Mid(sNamesList, 24 * ct + 1, 24)
            vBins(ct) = Left(sNextString, InStr(1, sNextString, Chr(0)) - 1)
        Next ct
    End If

    ' Вернем массив
    GetPrinterBinNames = vBins
End Function ' GetPrinterBinNames

' Возвращает порт принтера
Public Function GetPrinterPort(sPrinterName As String)
    GetPrinterPort = Details.GetPrinterDetails(sPrinterName).PortName
End Function ' GetPrinterPort

' Конец











