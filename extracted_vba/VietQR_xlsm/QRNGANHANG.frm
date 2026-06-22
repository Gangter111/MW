Attribute VB_Name = "QRNGANHANG"
Attribute VB_Base = "0{B513862F-236B-4549-BBC4-67C2701AD65F}{CC85E1C0-F73D-4B30-A5DB-33C51D5E31D8}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False



Private Sub Chon_Click()
 On Error Resume Next
'If Len(QRNGANHANG.ComboBox1.Value) > 0 Then
'SaveSetting "liliiliiliiiliilli", "GridLight", "TKNganhangQR", QRNGANHANG.TextBox1.Value
'End If
'If Len(QRNGANHANG.TextBox2.Value) > 3 Then
'SaveSetting "liliiliiliiiliilli", "GridLight", "MaNganhangQR", QRNGANHANG.TextBox2.Value
'End If
ThisWorkbook.Sheets("Sheet3").Range("H4").Value = TextBox2.Value
ThisWorkbook.Sheets("Sheet3").Range("K4").Value = Replace(TextBox1.Value, " ", "")
TextBox3.Value = ThisWorkbook.Sheets("Sheet3").Range("B6").Value

QRNGANHANGOffiline.TextBox2.Value = QRNGANHANG.TextBox3.Value

Unload Me
End Sub

Private Sub ComboBox1_Change()
 On Error Resume Next
TextBox2.Value = Mid(ComboBox1.Value, InStr(1, ComboBox1.Value, "|") + 1, 100)
End Sub

Private Sub CommandButton1_Click()
sntr = InputBox("Link ", "MyExcel", "https://sites.google.com/view/nguyengiangvtv/h%C6%B0%E1%BB%9Bng-d%E1%BA%ABn-s%E1%BB%AD-d%E1%BB%A5ng/VietQR?authuser=0/")
Shell "explorer ""https://sites.google.com/view/nguyengiangvtv/h%C6%B0%E1%BB%9Bng-d%E1%BA%ABn-s%E1%BB%AD-d%E1%BB%A5ng/VietQR?authuser=0/"""
Unload Me
End Sub

Private Sub TextBox1_Change()

End Sub

Private Sub Thoat_Click()
Unload Me
End Sub

Private Sub userform_activate()
 On Error Resume Next
QRNGANHANG.ComboBox1.List = ThisWorkbook.Sheets("Sheet1").Range("A1:A200").Value
Thoat:
End Sub
