Attribute VB_Name = "TacHoT"
Attribute VB_Base = "0{27EF4F32-C897-4777-A28F-14C211AB7F83}{55A09D29-1841-4826-A552-C67562C54DC8}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then

SaveSetting "MyWord", "Startup", "QRWORD_OP", ""
Unload Me
    End If
End Sub
Private Sub CommandButton1_Click()
SaveSetting "MyWord", "Startup", "QRWORD_OP", ""
Unload Me
End Sub

Private Sub CommandButton2_Click()
'Call QR_From_Selected_Cells
Unload Me
End Sub

Private Sub OptionButton1_Click()
If OptionButton1.Value = True Then
SaveSetting "MyWord", "Startup", "QRWORD_OP", "Code39"

End If
End Sub

Private Sub OptionButton2_Click()
If OptionButton2.Value = True Then
SaveSetting "MyWord", "Startup", "QRWORD_OP", "Code128"

End If
End Sub



Private Sub OptionButton6_Click()
If OptionButton6.Value = True Then
SaveSetting "MyWord", "Startup", "QRWORD_OP", "QR"
End If

End Sub

Private Sub UserForm_Activate()
OptionButton6.Value = True
SaveSetting "MyWord", "Startup", "QRWORD_OP", "QR"
CommandButton1.Cancel = True
End Sub


