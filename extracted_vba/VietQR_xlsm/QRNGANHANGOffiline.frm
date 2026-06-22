Attribute VB_Name = "QRNGANHANGOffiline"
Attribute VB_Base = "0{90FA807D-690D-402C-857F-B09EE268179E}{9DAD828C-AC62-45E7-81DA-A5CD5FBF3E04}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False


Private Sub Chon_Click()
Call dongdauqr

Unload Me
End Sub


Private Sub CommandButton1_Click()

Unload Me
HuongDanKhaibao.Show 1

End Sub

Private Sub CommandButton2_Click()
DieuKhoan.Show 1
End Sub

Private Sub CommandButton3_Click()
If Len(QRNGANHANGOffiline.TextBox3.Value) > 2 Then
SaveSetting "liliiliiliiiliilli", "GridLight", "SoTKQRG", QRNGANHANGOffiline.TextBox3.Value
End If
If Len(QRNGANHANGOffiline.TextBox4.Value) > 2 Then
SaveSetting "liliiliiliiiliilli", "GridLight", "TenTKQRG", QRNGANHANGOffiline.TextBox4.Value
End If
If Len(QRNGANHANGOffiline.TextBox5.Value) > 2 Then
SaveSetting "liliiliiliiiliilli", "GridLight", "MotaiTKQRG", QRNGANHANGOffiline.TextBox5.Value
End If
SaveSetting "liliiliiliiiliilli", "GridLight", "SoTKQRGMT", "A" & QRNGANHANGOffiline.TextBox11.Value

End Sub

Private Sub CommandButton5_Click()
Call Luuqr22
End Sub

Private Sub CommandButton6_Click()
QRNGANHANG.Show 1
End Sub

Private Sub CommandButton7_Click()

End Sub

Private Sub Label9_Click()
sntr = InputBox("Link ", "MyExcel", "https://vietqr.net/")
Shell "explorer ""https://vietqr.net/"""

End Sub

Private Sub TextBox2_Change()

End Sub

Private Sub TextBox2_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
If GetSetting("liliiliiliiiliilli", "liliiliiliiili", "nangcao") = "b" Then

NhieuTKNH.Show 1
End If
End Sub

Private Sub Thoat_Click()
Unload Me
End Sub

Private Sub userform_activate()
 On Error Resume Next
 
 Me.MultiPage1.Pages("Page3").Visible = False
 If GetSetting("liliiliiliiiliilli", "GridLight", "SoTKQRGMT") = "A2024" Then
 Me.MultiPage1.Pages("Page3").Visible = True
 End If

Thoat:
End Sub
