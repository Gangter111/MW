Attribute VB_Name = "UserForm1"
Attribute VB_Base = "0{67C8BCB0-6D95-4361-BAA6-9948C2ED407F}{15BDBFD2-E2BB-47F3-8334-0D0803D6BAE9}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False

Private Sub CommandButton1_Click()
SaveSetting "liliiliiliiiliilli", "Startup", "Dochuongdankichhoat", "CHUA"
Unload Me
UserForm2.Show 1
End Sub

Private Sub CommandButton2_Click()
SaveSetting "liliiliiliiiliilli", "Startup", "Dochuongdankichhoat", "ROI"
Unload Me

End Sub
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then Cancel = True
End Sub
