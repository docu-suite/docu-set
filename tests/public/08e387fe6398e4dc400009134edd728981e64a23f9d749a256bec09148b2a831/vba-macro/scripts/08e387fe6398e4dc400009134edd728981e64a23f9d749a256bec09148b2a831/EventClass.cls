Attribute VB_Name = "EventClass"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Public WithEvents App As Word.Application
Attribute App.VB_VarHelpID = -1

Public bPrint

Private Sub App_DocumentBeforePrint(ByVal Doc As Document, Cancel As Boolean)
    If Not bPrint Then
        Cancel = True
        LPPrintDoc
    End If
End Sub

