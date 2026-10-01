Attribute VB_Name = "Form_Spieg_Prezzo_Parapetto"
Attribute VB_Base = "0{5030B9D6-D051-4066-8AAF-B27B598B7CD8}{EB6E7E2B-10DD-4909-8E27-2275D73DF84C}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub CommandButtonNO_Click()
    ' Assegna il valore corrispondente all'opzione OK STAMPA COMUNQUE
    OpzioneScelta_Form_Spieg_Prezzo_Parapetto = 1
    ' Chiudi la UserForm
    Me.Hide
End Sub
Private Sub CommandButtonSI_Click()
    ' Assegna il valore corrispondente all'opzione ANNULLA LA STAMPA
    OpzioneScelta_Form_Spieg_Prezzo_Parapetto = 2
    ' Chiudi la UserForm
    Me.Hide
End Sub

Private Sub LabelNo_Frase_Click()
    ' Assegna il valore corrispondente all'opzione OK STAMPA COMUNQUE
    OpzioneScelta_Form_Spieg_Prezzo_Parapetto = 1
    ' Chiudi la UserForm
    Me.Hide
End Sub
Private Sub LabelSI_Frase_prima_Riga_Click()
    ' Assegna il valore corrispondente all'opzione ANNULLA LA STAMPA
    OpzioneScelta_Form_Spieg_Prezzo_Parapetto = 2
    ' Chiudi la UserForm
    Me.Hide
End Sub
Private Sub LabelSI_Frase_seconda_Riga_Click()
    ' Assegna il valore corrispondente all'opzione ANNULLA LA STAMPA
    OpzioneScelta_Form_Spieg_Prezzo_Parapetto = 2
    ' Chiudi la UserForm
    Me.Hide
End Sub

