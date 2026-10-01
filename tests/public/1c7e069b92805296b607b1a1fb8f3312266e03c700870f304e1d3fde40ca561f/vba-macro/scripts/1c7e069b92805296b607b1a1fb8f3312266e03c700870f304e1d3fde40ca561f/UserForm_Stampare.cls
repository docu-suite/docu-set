Attribute VB_Name = "UserForm_Stampare"
Attribute VB_Base = "0{386940B0-DD54-4142-B534-CF3C5AE41CDD}{9B19B1B1-C68C-4436-9D89-D65AF0826F7F}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub CommandButton1_Click()
    ' Assegna il valore corrispondente all'opzione OK STAMPA COMUNQUE
    OpzioneScelta_UserFrom_Stampare = 1
    ' Chiudi la UserForm
    Me.Hide
End Sub
Private Sub CommandButton2_Click()
    ' Assegna il valore corrispondente all'opzione ANNULLA LA STAMPA
    OpzioneScelta_UserFrom_Stampare = 2
    ' Chiudi la UserForm
    Me.Hide
End Sub

Private Sub LabelNoParapetto_Click()
    ' Assegna il valore corrispondente all'opzione OK STAMPA COMUNQUE
    OpzioneScelta_UserFrom_Stampare = 1
    ' Chiudi la UserForm
    Me.Hide
End Sub
Private Sub LabelSI_Parapetto_prima_Riga_Click()
    ' Assegna il valore corrispondente all'opzione ANNULLA LA STAMPA
    OpzioneScelta_UserFrom_Stampare = 2
    ' Chiudi la UserForm
    Me.Hide
End Sub
Private Sub LabelSI_Parapetto_seconda_Riga_Click()
    ' Assegna il valore corrispondente all'opzione ANNULLA LA STAMPA
    OpzioneScelta_UserFrom_Stampare = 2
    ' Chiudi la UserForm
    Me.Hide
End Sub
