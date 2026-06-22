Attribute VB_Name = "l_i_i_i_1_l_1_1_1_l_l_1"
Attribute VB_Base = "0{9258E6E8-3E6F-4613-A928-D7900C5B06DC}{A3182919-F4D5-4632-AD8F-8D1ED1CF47C9}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False



Private Sub Chon_Click()
On Error Resume Next
If InStr(1, l_i_i_i_1_l_1_1_1_l_l_1.TextBox4, "</p>") = 0 Then
SaveSetting "liliiliiliiiliilli", "Gmail", "ChuKyGmail", l_i_i_i_1_l_1_1_1_l_l_1.TextBox5 & Replace(l_i_i_i_1_l_1_1_1_l_l_1.TextBox4, Chr(10), "<br>") & "</span></p>"
Else
SaveSetting "liliiliiliiiliilli", "Gmail", "ChuKyGmail", "<br><br><br><br><br><br><br><br>" & Replace(l_i_i_i_1_l_1_1_1_l_l_1.TextBox4, Chr(10), "<br>")
End If
SaveSetting "liliiliiliiiliilli", "Gmail", "ChuKyGmailCoKo", "Co"
Unload Me
Set l_i_i_i_1_l_1_1_1_l_l_1 = Nothing
End Sub
Private Sub CommandButton10_Click()
On Error Resume Next
ActiveWorkbook.FollowHyperlink "https://www.google.com/search?q=bat+pop+va+imap+cho+tai+khoan+gmail"
End Sub
Private Sub CommandButton11_Click()
On Error Resume Next
Dim str As String
str = InputBox("Link Video Huong dan Lay Mat khau ung dung", "MyExcel.uk", "https://www.youtube.com/watch?v=X3jsnzyiInU")
Shell "explorer ""https://www.youtube.com/watch?v=X3jsnzyiInU"""
End Sub
Private Sub CommandButton12_Click()
On Error Resume Next
Unload Me
sntr = InputBox("Link Video Huong Dan", "MyExcel", "https://sites.google.com/view/nguyengiangvtv/HuongDan/HuongdankhaibaoTKguithu")
Shell "explorer ""https://sites.google.com/view/nguyengiangvtv/HuongDan/HuongdankhaibaoTKguithu"""
End Sub
Private Sub commandbutton9_click()
On Error Resume Next
SaveSetting "liliiliiliiiliilli", "Gmail", "ChuKyGmail", ""
SaveSetting "liliiliiliiiliilli", "Gmail", "ChuKyGmailCoKo", "Ko"
Unload Me
Set l_i_i_i_1_l_1_1_1_l_l_1 = Nothing
End Sub
Private Sub CommandButton1_Click()
Unload Me
Set l_i_i_i_1_l_1_1_1_l_l_1 = Nothing
End Sub
Private Sub commandbutton8_click()
Unload Me
Set l_i_i_i_1_l_1_1_1_l_l_1 = Nothing
End Sub
Private Sub CommandButton2_Click()
On Error Resume Next
l_i_i_i_1_l_1_1_1_l_l_1.Thugui = "ThuGui"
Call l_i_i_l_i_1_l_1_1_1_l_1
Unload Me
Set l_i_i_i_1_l_1_1_1_l_l_1 = Nothing
End Sub
Private Sub CommandButton3_Click()
'On Error Resume Next
Call l_i_i_i_1_1_l_1_1_l_1_l 'dck
Label42.Visible = True
Call l_i_i_l_i_1_l_1_1_1_l_1
Unload Me
Set l_i_i_i_1_l_1_1_1_l_l_1 = Nothing
End Sub
Private Sub CommandButton4_Click()
On Error Resume Next
Dim l_i_i_i_1_l_1_1_1_l_1_l As Office.FileDialog
Set l_i_i_i_1_l_1_1_1_l_1_l = Application.FileDialog(msoFileDialogFilePicker)
With l_i_i_i_1_l_1_1_1_l_1_l
.AllowMultiSelect = False
.InitialFileName = Application.ActiveWorkbook.Path & "\"
.Filters.Clear
.Filters.Add "All File", "*.*"
.Filters.Add "Word", "*.doc*"
.Filters.Add "Excel", "*.xls*"
If .Show = True Then
SelectedFile = .SelectedItems(1)
l_i_i_i_1_l_1_1_1_l_l_1.TextBox1 = Application.FileDialog(msoFileDialogFilePicker).SelectedItems.item(1)
End If
End With
End Sub
Private Sub CommandButton5_Click()
On Error Resume Next
Dim l_i_i_i_1_l_1_1_1_l_1_l As Office.FileDialog
Set l_i_i_i_1_l_1_1_1_l_1_l = Application.FileDialog(msoFileDialogFilePicker)
With l_i_i_i_1_l_1_1_1_l_1_l
.AllowMultiSelect = False
.InitialFileName = Application.ActiveWorkbook.Path & "\"
.Filters.Clear
.Filters.Add "All File", "*.*"
.Filters.Add "Word", "*.doc*"
.Filters.Add "Excel", "*.xls*"
If .Show = True Then
SelectedFile = .SelectedItems(1)
l_i_i_i_1_l_1_1_1_l_l_1.TextBox2 = Application.FileDialog(msoFileDialogFilePicker).SelectedItems.item(1)
End If
End With
End Sub
Private Sub CommandButton6_Click()
On Error Resume Next
Dim l_i_i_i_1_l_1_1_1_l_1_l As Office.FileDialog
Set l_i_i_i_1_l_1_1_1_l_1_l = Application.FileDialog(msoFileDialogFilePicker)
With l_i_i_i_1_l_1_1_1_l_1_l
.AllowMultiSelect = False
.InitialFileName = Application.ActiveWorkbook.Path & "\"
.Filters.Clear
.Filters.Add "All File", "*.*"
.Filters.Add "Word", "*.doc*"
.Filters.Add "Excel", "*.xls*"
If .Show = True Then
SelectedFile = .SelectedItems(1)
l_i_i_i_1_l_1_1_1_l_l_1.TextBox3 = Application.FileDialog(msoFileDialogFilePicker).SelectedItems.item(1)
End If
End With
End Sub
Private Sub huongdan_click()
On Error Resume Next
'ActiveWorkbook.FollowHyperlink "https://sites.google.com/view/nguyengiangvtv/HuongDan/GM1Gmail"
Shell "explorer ""https://www.youtube.com/playlist?list=PLMaq39BTAz-JN_-C82ug9JA4bNDZ7UT5R"""
Unload Me
Set l_i_i_i_1_l_1_1_1_l_l_1 = Nothing
End Sub
Private Sub khaibaogmai_click()
On Error Resume Next

SaveSetting "liliiliiliiiliilli", "Gmail", "UseName", l_i_i_i_1_l_1_1_1_l_l_1.UGmail
If l_i_i_i_1_l_1_1_1_l_l_1.PGmail <> "************" Then
SaveSetting "liliiliiliiiliilli", "Gmail", "Pass", l_i_i_i_1_l_1_1_1_l_l_1.PGmail
End If
SaveSetting "liliiliiliiiliilli", "Gmail", "SMTP", l_i_i_i_1_l_1_1_1_l_l_1.SMTP
SaveSetting "liliiliiliiiliilli", "Gmail", "port", l_i_i_i_1_l_1_1_1_l_l_1.port
SaveSetting "liliiliiliiiliilli", "Gmail", "send", l_i_i_i_1_l_1_1_1_l_l_1.Send

If Len(GetSetting("liliiliiliiiliilli", "Gmail", "Pass")) < 3 Or InStr(1, GetSetting("liliiliiliiiliilli", "Gmail", "Usename"), "@") = 0 Or InStr(1, GetSetting("liliiliiliiiliilli", "Gmail", "Usename"), ".") = 0 Then
Mgsbox ("Khoong thaasy tafi khoran vaf maajt khaaru Gmail, vui lofng Khai Baso laji")
GoTo KetThuc
End If



Unload Me
Set l_i_i_i_1_l_1_1_1_l_l_1 = Nothing
KetThuc:
End Sub
Private Sub label28_click()
On Error Resume Next
ActiveWorkbook.FollowHyperlink "https://wordtohtml.net/"
End Sub
Private Sub label33_click()
ActiveWorkbook.FollowHyperlink "https://myaccount.google.com/security"
End Sub

Private Sub Label49_Click()
On Error Resume Next
Shell "explorer.exe " & (GetSetting("liliiliiliiiliilli", "liliiliiliiili", "DuongDanADDin") & "FileVidu\Mail don gian\"), 1
Unload Me
End Sub

Private Sub UserForm_Activate()
Application.ScreenUpdating = True
On Error Resume Next
CommandButton8.Cancel = True
TBA3.ControlTipText = l_i_i_l_1_l_i_1_1_1_1_l("Trong vufng duwx lieeju khoong cos oo nafo bij ") & "Merger"
Label5.ControlTipText = l_i_i_l_1_l_i_1_1_1_1_l("Trong vufng duwx lieeju khoong cos oo nafo bij ") & "Merger"
port.ControlTipText = l_i_i_l_1_l_i_1_1_1_1_l("Neesu tafi khoarn, maajt khaaru ddusng, cos keest noosi ") & "Internet" & l_i_i_l_1_l_i_1_1_1_1_l(" maf vaaxn khoong guwri dduwowjc thuw bajn thuwr ddoori sang ") & "Port khác (vd 465) "
Label22.ControlTipText = l_i_i_l_1_l_i_1_1_1_1_l("Neesu tafi khoarn, maajt khaaru ddusng, cos keest noosi ") & "Internet" & l_i_i_l_1_l_i_1_1_1_1_l(" maf vaaxn khoong guwri dduwowjc thuw bajn thuwr ddoori sang ") & "Port khác (vd 465) "
Label42.Visible = False
PGmail.ControlTipText = l_i_i_l_1_l_i_1_1_1_1_l("ddojc huwowsng daaxn laasy maajt khaaru uwsng dujng Gmail owr been duwowsi")
Frame1.Caption = l_i_i_l_1_l_i_1_1_1_1_l("File ddisnh kefm (chung cho taast car nguwowfi nhaajn)")
Frame3.Caption = l_i_i_l_1_l_i_1_1_1_1_l("Khai baso Tafi khoarn Gmail")
l_i_i_l_i_1_l_1_l_1_1_1 = 0

If l_i_i_l_i_1_l_1_l_1_1_1 = 0 Then GoTo khonglaythongso

khonglaythongso:

l_i_i_i_1_l_1_1_1_l_l_1.UGmail = GetSetting("liliiliiliiiliilli", "Gmail", "UseName")
If Len(GetSetting("liliiliiliiiliilli", "Gmail", "SMTP")) > 0 Then
l_i_i_i_1_l_1_1_1_l_l_1.SMTP = GetSetting("liliiliiliiiliilli", "Gmail", "SMTP")
End If
If Len(GetSetting("liliiliiliiiliilli", "Gmail", "Port")) > 0 Then
l_i_i_i_1_l_1_1_1_l_l_1.port = GetSetting("liliiliiliiiliilli", "Gmail", "Port")
End If
If Len(GetSetting("liliiliiliiiliilli", "Gmail", "Send")) > 0 Then
l_i_i_i_1_l_1_1_1_l_l_1.Send = GetSetting("liliiliiliiiliilli", "Gmail", "Send")
End If

Dim l_i_i_i_1_l_1_1_1_1_l_l As String
If Len(GetSetting("liliiliiliiiliilli", "Gmail", "Pass")) > 3 Then
l_i_i_i_1_l_1_1_1_1_l_l = "************"
Else
l_i_i_i_1_l_1_1_1_1_l_l = "Chua co Mat Khau"
End If
l_i_i_i_1_l_1_1_1_l_l_1.PGmail = l_i_i_i_1_l_1_1_1_1_l_l


MultiPage1.page2.Caption = l_i_i_l_1_l_i_1_1_1_1_l("Khai baso Gmail")

End Sub
