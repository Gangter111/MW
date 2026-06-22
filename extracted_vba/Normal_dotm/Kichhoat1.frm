Attribute VB_Name = "Kichhoat1"
Attribute VB_Base = "0{C3497C55-2720-4231-B856-217D8FB615BE}{9853FA6F-1BBF-4958-9584-4BE3EC8A1757}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False





Private Sub CommandButton3_Click()
SaveSetting "MyWord", "Startup", "CNKH", "OK"
End Sub







Private Sub CommandButton4_Click()
On Error Resume Next
sntr = InputBox("Link Video Huong Dan", "MyWord", "https://myexcel.vn/mot-so-cau-hoi-thuong-gap-khi-kich-hoat-myword/")
Shell "explorer ""https://myexcel.vn/mot-so-cau-hoi-thuong-gap-khi-kich-hoat-myword/"""
End Sub

Private Sub Image5_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
Call Bamm2
MsgBox "OK"
End Sub

Private Sub Image6_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
Call Lamm1
MsgBox "OK"
End Sub

Private Sub KichHoatTienICh_Click()
If GetSetting("liliiliiliiiliilli", "Startup", "luuk2W2W") <> "okw" Or Len(TBA1.Value) < 5 Then
Unload Me
UserForm1.Show
GoTo Thoat
Else
SaveSetting "liliiliiliiiliilli", "StartupKCEWORD", "luu", KeyCD.Value
Call ViPhamQuyenTacGia
'MyWord se dung moi cach de bao ve Quyen va Loi ich chinh dang cua minh
End If
Unload Me
Thoat:
End Sub



Private Sub UserForm_Activate()
Dim l_i_i_i_1_1_l_1_1_1_l_l As String, l_i_i_i_1_1_1_l_l_l_1_1 As String, l_i_i_i_1_1_1_l_l_1_l_1 As String
Dim l_i_i_i_1_1_1_l_l_1_1_l
On Error Resume Next
TBA1.Value = GetIDM_C() & "W"
TextBox21.Value = l_i_i_l_1_l_i_1_1_1_1_l("Max masy ") & TBA1.Value & l_i_i_l_1_l_i_1_1_1_1_l(" ddax thanh toasn vafo TP BANK")
If Len(GetSetting("liliiliiliiiliilli", "StartupKCEWORD", "luu")) > 5 Then
KeyCD.Value = GetSetting("liliiliiliiiliilli", "StartupKCEWORD", "luu")
End If
End Sub


