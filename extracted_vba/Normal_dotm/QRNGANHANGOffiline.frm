Attribute VB_Name = "QRNGANHANGOffiline"
Attribute VB_Base = "0{C9AAB1E9-5FB5-49A4-B675-15E05621845E}{C9211658-4EB8-49DB-91AD-D990CECEB0AA}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False



Private Sub Chon_Click()

SaveSetting "liliiliiliiiliilli", "GridLight", "TextT49W", TextTR49(QRNGANHANGOffiline.TextBox2.Value)
SaveSetting "liliiliiliiiliilli", "GridLight", "Text49vaNoiDungW", TextGiua2k(QRNGANHANGOffiline.TextBox2.Value)
Unload Me
End Sub


Private Sub CommandButton1_Click()

Unload Me

sntr = InputBox("Link Video Huong Dan", "MyWord", "https://myexcel.vn/huong-dan-khai-bao-tai-khoan-vietqr-vao-myword/")
Shell "explorer ""https://myexcel.vn/huong-dan-khai-bao-tai-khoan-vietqr-vao-myword/"""
End Sub

Private Sub CommandButton2_Click()
DieuKhoan.Show 1
End Sub

Private Sub CommandButton3_Click()
    FolderPath = ThisDocument.Path

        Shell "explorer.exe """ & FolderPath & """", vbNormalFocus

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



Private Sub Thoat_Click()
Unload Me
End Sub

Private Sub UserForm_Activate()
 On Error Resume Next
 


Thoat:
End Sub
