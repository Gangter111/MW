Attribute VB_Name = "LocTheoDK"
Attribute VB_Base = "0{64FAAE77-0B9B-4D68-9153-2A5F88F92548}{FA43DF7B-8F9A-48C6-94FC-9EEF5A975EFC}"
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
SaveSetting "MyWord", "Startup", "DieuKienLoc", TextBox1.Value
Unload Me
End Sub

Private Sub OptionButton1_Click()
SaveSetting "MyWord", "Startup", "KieuLoc", "<>"
End Sub

Private Sub OptionButton10_Click()
SaveSetting "MyWord", "Startup", "KieuLoc", "<="
End Sub

Private Sub OptionButton2_Click()
SaveSetting "MyWord", "Startup", "KieuLoc", "LIKE"
End Sub

Private Sub OptionButton3_Click()
SaveSetting "MyWord", "Startup", "KieuLoc", "NOTLIKE"
End Sub

Private Sub OptionButton6_Click()
SaveSetting "MyWord", "Startup", "KieuLoc", "="
End Sub

Private Sub OptionButton7_Click()
SaveSetting "MyWord", "Startup", "KieuLoc", ">"
End Sub

Private Sub OptionButton8_Click()
SaveSetting "MyWord", "Startup", "KieuLoc", ">="
End Sub

Private Sub OptionButton9_Click()
SaveSetting "MyWord", "Startup", "KieuLoc", "<"
End Sub

Private Sub UserForm_Activate()
OptionButton6.Value = True

CommandButton1.Cancel = True
End Sub


