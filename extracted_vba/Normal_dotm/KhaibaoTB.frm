Attribute VB_Name = "KhaibaoTB"
Attribute VB_Base = "0{79A4A0BE-731F-4843-A3D2-3835164C3601}{2E44700C-09E2-4C3D-B8F4-829195193F82}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False

Private Sub CommandButton1_Click()
If Len(TextBox6.Value) > 5 Then
If InStr(1, LCase(TextBox6.Value), LCase("thunderbird.exe")) > 0 Then
SaveSetting "liliiliiliiiliilli", "liliiliiliiili", "ChonGmail", TextBox6.Value
Else
SaveSetting "liliiliiliiiliilli", "liliiliiliiili", "ChonGmail", Replace(TextBox6.Value & "\thunderbird.exe", "\\", "\")
End If
End Sub

Private Sub CommandButton2_Click()
sntr = InputBox("Link Video Huong Dan", "MyExcel", "https://myexcel.vn/huong-dan-gui-mail-hang-loat-bang-thunderbird-tu-excel/")
Shell "explorer ""https://myexcel.vn/huong-dan-gui-mail-hang-loat-bang-thunderbird-tu-excel/"""
End Sub
