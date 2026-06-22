Attribute VB_Name = "l_i_i_1_i_1_l_1_1_l_l_1"
Attribute VB_Base = "0{7D6ABD4E-CCE5-493A-99D2-5881FA170FAC}{403D4814-CC07-49EE-B9BB-E2463B69834B}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False



Private Sub Chon_Click()
 On Error Resume Next
If Len(l_i_i_1_i_1_l_1_1_l_l_1.TextBox2.Value) > 0 Then
SaveSetting "liliiliiliiiliilli", "GridLight", "MaNganhangQR_FR", l_i_i_1_i_1_l_1_1_l_l_1.TextBox2.Value

End If
If Len(l_i_i_1_i_1_l_1_1_l_l_1.TextBox3.Value) > 0 Then
SaveSetting "liliiliiliiiliilli", "GridLight", "TKNganhangQR_TO", l_i_i_1_i_1_l_1_1_l_l_1.TextBox3.Value
End If
Unload Me
End Sub

Private Sub ComboBox1_Change()
 On Error Resume Next
TextBox2.Value = Mid(ComboBox1.Value, 1, InStr(1, ComboBox1.Value, "|") - 2)
End Sub

Private Sub CommandButton1_Click()
sntr = InputBox("Link ", "MyExcel", "https://sites.google.com/view/nguyengiangvtv/h%C6%B0%E1%BB%9Bng-d%E1%BA%ABn-s%E1%BB%AD-d%E1%BB%A5ng/HamGoogleDich")
Shell "explorer ""https://sites.google.com/view/nguyengiangvtv/h%C6%B0%E1%BB%9Bng-d%E1%BA%ABn-s%E1%BB%AD-d%E1%BB%A5ng/HamGoogleDich"""
Unload Me
End Sub



Private Sub TextBox1_Change()
 On Error Resume Next
TextBox3.Value = Mid(TextBox1.Value, 1, InStr(1, TextBox1.Value, "|") - 2)

End Sub

Private Sub Thoat_Click()
Unload Me
End Sub

Private Sub userform_activate()
 On Error Resume Next
l_i_i_1_i_1_l_1_1_l_l_1.ComboBox1.List = ThisWorkbook.Sheets("Sheet2").Range("A1:A300").Value
l_i_i_1_i_1_l_1_1_l_l_1.TextBox1.List = ThisWorkbook.Sheets("Sheet2").Range("A1:A300").Value
Thoat:
End Sub
