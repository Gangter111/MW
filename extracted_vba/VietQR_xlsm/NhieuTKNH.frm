Attribute VB_Name = "NhieuTKNH"
Attribute VB_Base = "0{DA23BBA7-C106-4960-8CA2-EC10984A2E9C}{CE6B29D4-B40D-4235-917E-2F25FB61563C}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub CommandButton1_Click()
QRNGANHANGOffiline.TextBox2.Value = NhieuTKNH.TextBox2.Value
Unload Me
End Sub

Private Sub CommandButton2_Click()
QRNGANHANGOffiline.TextBox2.Value = NhieuTKNH.TextBox4.Value
Unload Me
End Sub

Private Sub CommandButton3_Click()
QRNGANHANGOffiline.TextBox2.Value = NhieuTKNH.TextBox6.Value
Unload Me
End Sub

Private Sub CommandButton4_Click()
QRNGANHANGOffiline.TextBox2.Value = NhieuTKNH.TextBox8.Value
Unload Me
End Sub

Private Sub CommandButton5_Click()
QRNGANHANGOffiline.TextBox2.Value = NhieuTKNH.TextBox10.Value
Unload Me
End Sub

Private Sub CommandButton6_Click()
QRNGANHANGOffiline.TextBox2.Value = NhieuTKNH.TextBox12.Value
Unload Me
End Sub

Private Sub CommandButton7_Click()
Unload Me
End Sub

Private Sub CommandButton8_Click()
SaveSetting "liliiliiliiiliilli", "GridLight", "TenNHQRTHU1", TextBox1.Value
SaveSetting "liliiliiliiiliilli", "GridLight", "MaQRMauTHU1", TextBox2.Value

SaveSetting "liliiliiliiiliilli", "GridLight", "TenNHQRTHU2", TextBox3.Value
SaveSetting "liliiliiliiiliilli", "GridLight", "MaQRMauTHU2", TextBox4.Value

SaveSetting "liliiliiliiiliilli", "GridLight", "TenNHQRTHU3", TextBox5.Value
SaveSetting "liliiliiliiiliilli", "GridLight", "MaQRMauTHU3", TextBox6.Value

SaveSetting "liliiliiliiiliilli", "GridLight", "TenNHQRTHU4", TextBox7.Value
SaveSetting "liliiliiliiiliilli", "GridLight", "MaQRMauTHU4", TextBox8.Value

SaveSetting "liliiliiliiiliilli", "GridLight", "TenNHQRTHU5", TextBox9.Value
SaveSetting "liliiliiliiiliilli", "GridLight", "MaQRMauTHU5", TextBox10.Value

SaveSetting "liliiliiliiiliilli", "GridLight", "TenNHQRTHU6", TextBox11.Value
SaveSetting "liliiliiliiiliilli", "GridLight", "MaQRMauTHU6", TextBox12.Value
Unload Me
End Sub
Private Sub userform_activate()
 On Error Resume Next
TextBox1.Value = GetSetting("liliiliiliiiliilli", "GridLight", "TenNHQRTHU1")
TextBox2.Value = GetSetting("liliiliiliiiliilli", "GridLight", "MaQRMauTHU1")

TextBox3.Value = GetSetting("liliiliiliiiliilli", "GridLight", "TenNHQRTHU2")
TextBox4.Value = GetSetting("liliiliiliiiliilli", "GridLight", "MaQRMauTHU2")

TextBox5.Value = GetSetting("liliiliiliiiliilli", "GridLight", "TenNHQRTHU3")
TextBox6.Value = GetSetting("liliiliiliiiliilli", "GridLight", "MaQRMauTHU3")

TextBox7.Value = GetSetting("liliiliiliiiliilli", "GridLight", "TenNHQRTHU4")
TextBox8.Value = GetSetting("liliiliiliiiliilli", "GridLight", "MaQRMauTHU4")

TextBox9.Value = GetSetting("liliiliiliiiliilli", "GridLight", "TenNHQRTHU5")
TextBox10.Value = GetSetting("liliiliiliiiliilli", "GridLight", "MaQRMauTHU5")

TextBox11.Value = GetSetting("liliiliiliiiliilli", "GridLight", "TenNHQRTHU6")
TextBox12.Value = GetSetting("liliiliiliiiliilli", "GridLight", "MaQRMauTHU6")
End Sub
