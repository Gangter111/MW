Attribute VB_Name = "zcqr"
Attribute VB_Base = "0{0535380B-381A-4565-9E9D-3A6ACD77254B}{3DFF22E4-A6CD-4B11-B038-157A4AD105F5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False


Private Sub CommandButton1_Click()
Unload Me
End Sub

Private Sub CommandButton2_Click()
Call QR_From_Selected_Cells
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

Private Sub OptionButton3_Click()
If OptionButton3.Value = True Then
SaveSetting "MyWord", "Startup", "QRWORD_OP", "EAN_13"

End If
End Sub

Private Sub OptionButton4_Click()
If OptionButton4.Value = True Then
SaveSetting "MyWord", "Startup", "QRWORD_OP", "UPCA"

End If
End Sub

Private Sub OptionButton5_Click()
If OptionButton5.Value = True Then
SaveSetting "MyWord", "Startup", "QRWORD_OP", "UPCE"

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


