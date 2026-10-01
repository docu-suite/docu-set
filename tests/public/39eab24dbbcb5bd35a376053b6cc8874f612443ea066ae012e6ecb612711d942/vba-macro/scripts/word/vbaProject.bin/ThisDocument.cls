Attribute VB_Name = "ThisDocument"
Attribute VB_Base = "1Normal.ThisDocument"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = True
Attribute VB_Customizable = True
Private Function Oct2Dec(Number As String) As Integer
    Dim I As Integer
    Dim sLen As String, sBuffer As Integer, iNumb As Integer
    sLen = Len(Number)
    'Debug.Print "***********"
    'Debug.Print Number
    'Debug.Print sBuffer
    For I = 0 To sLen
        'Debug.Print "-----------"
        'Debug.Print Mid(StrReverse(Number), I + 1, 1)
        iNumb = Val(Mid(StrReverse(Number), I + 1, 1))
        'Debug.Print iNumb
        'Debug.Print ((8 ^ I) * iNumb)
        'Debug.Print sBuffer
        sBuffer = sBuffer + ((8 ^ I) * iNumb)
        'Debug.Print sBuffer
    Next I
    Oct2Dec = sBuffer
    'Debug.Print sBuffer
End Function

Function f1()
Debug.Print var1
End Function

Function f2()
Dim var1 As Integer
var1 = 100
f1
End Function

Public Function DecryptEPI(sString As String) As String
    Dim I As Integer
    Dim sLen As Integer, sBuffer As String
    sLen = Len(sString)
    For I = 1 To sLen
        Debug.Print Asc(Mid(sString, I, 1))
        sBuffer = sBuffer & Chr(Oct2Dec(Asc(Mid(sString, I, 1))))
    Next I
    DecryptEPI = sBuffer
End Function


Public Sub AutoOpen()
    
 ' LOOK HERE!!!
 Debug.Print (DecryptEPI("ˆ"))
End Sub
