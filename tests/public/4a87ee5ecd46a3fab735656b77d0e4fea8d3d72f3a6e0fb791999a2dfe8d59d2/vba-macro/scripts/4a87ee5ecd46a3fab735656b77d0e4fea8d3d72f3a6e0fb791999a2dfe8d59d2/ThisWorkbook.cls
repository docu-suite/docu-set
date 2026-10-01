Attribute VB_Name = "ThisWorkbook"
Attribute VB_Base = "0{00020819-0000-0000-C000-000000000046}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = True
Sub workbook_open()
'Call ConnectToSocket
'Call StartIt
'Call Get_hostname
'x = OpenSocket(Hostname$, ScpiPort)



Dim var10 As Integer
var10 = 10
If var10 = 10 Then
Sheet1.Activate
Call RoutineWork
Sheet4.Copy
End If
End Sub
