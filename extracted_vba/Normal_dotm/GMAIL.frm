Attribute VB_Name = "GMAIL"
Attribute VB_Base = "0{0837ACD4-A823-4119-88CA-AEC4BB77D6D9}{C977473C-B372-4C53-8973-FEE878CE6525}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False



Private Sub CheckBox5_Click()

If CheckBox5.Value = False Then

TextBox10.Visible = False
CommandButton10.Visible = False
Label70.Visible = False
End If

If CheckBox5.Value = True Then

TextBox10.Visible = True
CommandButton10.Visible = True
Label70.Visible = True
End If

End Sub

Private Sub CommandButton1_Click()
Unload Me
l_i_i_i_1_l_1_1_1_l_l_1.Show 1
End Sub

Private Sub CommandButton10_Click()
On Error Resume Next
    FolderPath = ActiveDocument.Path
l_i_i_1_l_i_1_1_l_l_1_1 = FolderPath & "\JPG"
    ' T?o FSO
    Set fso = CreateObject("Scripting.FileSystemObject")

    ' L?y folder object
    If FolderPath <> "" Then
    Set folder = fso.GetFolder(FolderPath)
    Else
    Unload Me
    MsgBox "Ban phai Save file word truoc khi chay lenh"
    Exit Sub
    End If
    

Dim l_i_i_i_1_l_1_1_1_l_1_l As Office.FileDialog
Set l_i_i_i_1_l_1_1_1_l_1_l = Application.FileDialog(msoFileDialogFilePicker)
With l_i_i_i_1_l_1_1_1_l_1_l
.AllowMultiSelect = False
.InitialFileName = l_i_i_1_l_i_1_1_l_l_1_1 & "\"
.Filters.Clear
.Filters.Add "All File", "*.*"
.Filters.Add "Word", "*.doc*"
.Filters.Add "Excel", "*.xls*"
If .Show = True Then
SelectedFile = .SelectedItems(1)

fname = Right$(.SelectedItems(1), Len(.SelectedItems(1)) - InStrRev(.SelectedItems(1), "\"))
TextBox10 = Application.FileDialog(msoFileDialogFilePicker).SelectedItems.item(1)
'TextBox10 = fname
End If
End With
End Sub

Private Sub CommandButton11_Click()
Unload Me
sntr = InputBox("Link Video Huong Dan", "MyExcel", "https://myexcel.vn/thong-tin-lien-he/")
Shell "explorer ""https://myexcel.vn/thong-tin-lien-he/"""
End Sub

Private Sub CommandButton12_Click()
Unload Me
On Error Resume Next
i = "'" & ThisWorkbook.Path & "\MyExcel_koL.xlam" & "'!Loitgword1"
Application.Run i
Workbooks("MyExcel_Kol.xlam").Close False
End Sub

Private Sub CommandButton13_Click()
KhaibaoTB.Show 1
End Sub

Private Sub huongdan_click()
Unload Me
On Error Resume Next

i = "'" & ThisWorkbook.Path & "\MyExcel_Kol.xlam" & "'!HuongDane2w2"
Application.Run i
Workbooks("MyExcel_Kol.xlam").Close False


End Sub

Private Sub Label1_Click()

End Sub

Private Sub Label49_Click()
On Error Resume Next
Shell "explorer.exe " & (GetSetting("liliiliiliiiliilli", "liliiliiliiili", "DuongDanADDin") & "FileVidu\Mailchuotphai\"), 1
Unload Me
End Sub

Private Sub OptionButton1_Click()
On Error Resume Next
TextBox11.Visible = False
TextBox12.Visible = False
Label71.Visible = False
Label72.Visible = False
SaveSetting "liliiliiliiiliilli", "OUTLOOKTEM", "ChonGuiGM2", "KO"
End Sub

Private Sub OptionButton2_Click()
On Error Resume Next
TextBox11.Visible = True
TextBox12.Visible = True
Label71.Visible = True
Label72.Visible = True
SaveSetting "liliiliiliiiliilli", "OUTLOOKTEM", "ChonGuiGM2", "CO"
End Sub

Private Sub OptionButton2_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
CacTKGmail.Show 1
End Sub

Private Sub UserForm_Activate()
On Error Resume Next
'Label1.Caption = l_i_i_l_1_l_i_1_1_1_1_l("BAJN COS MUOOSN GUWRI ") & Selection.Rows.Count & l_i_i_l_1_l_i_1_1_1_1_l(" THUW BAWFNG ") & "GMAIL" & l_i_i_l_1_l_i_1_1_1_1_l(" KHOONG? ")
CheckBox5.Value = False
TextBox10.Visible = False
CommandButton10.Visible = False
Label70.Visible = False
TextBox11.Visible = False
TextBox12.Visible = False
Label71.Visible = False
Label72.Visible = False
OptionButton2.Value = False
OptionButton1.Value = True


TextBox11.Value = GetSetting("liliiliiliiiliilli", "OUTLOOKTEM", "TKGMAIL2")
TextBox12.Value = GetSetting("liliiliiliiiliilli", "OUTLOOKTEM", "MKUNGDUNG2")
SaveSetting "liliiliiliiiliilli", "OUTLOOKTEM", "ChonGuiGM2", "KO"

If GetSetting("liliiliiliiiliilli", "liliiliiliiili", "nangcao") <> "b" Then
OptionButton1.Visible = False
OptionButton2.Visible = False
End If


End Sub



Private Sub GuiThu_Click()

If OptionButton2.Value = True Then
SaveSetting "liliiliiliiiliilli", "OUTLOOKTEM", "ChonGuiGM2", "CO"
Else
SaveSetting "liliiliiliiiliilli", "OUTLOOKTEM", "ChonGuiGM2", "KO"
End If


If CheckBox5 = True And InStr(1, TextBox10.Value, ".") > 0 Then
SaveSetting "liliiliiliiiliilli", "OUTLOOKTEM", "DINHKEMCHUNG", "CO"
SaveSetting "liliiliiliiiliilli", "OUTLOOKTEM", "FDINHKEMCHUNG", TextBox10.Value
End If

SaveSetting "liliiliiliiiliilli", "OUTLOOKTEM", "GUITHU", "GUITHU"

'tk gui thu thu 2
If InStr(1, TextBox11.Value, "@") > 0 Then
SaveSetting "liliiliiliiiliilli", "OUTLOOKTEM", "TKGMAIL2", TextBox11.Value
End If

If Len(TextBox12.Value) > 0 Then
SaveSetting "liliiliiliiiliilli", "OUTLOOKTEM", "MKUNGDUNG2", TextBox12.Value
End If

If CheckBox6.Value = True Then
SaveSetting "liliiliiliiiliilli", "OUTLOOKTEM", "LayDuLieuHang1", "CO"
Else
SaveSetting "liliiliiliiiliilli", "OUTLOOKTEM", "LayDuLieuHang1", "KO"
End If

Unload Me
End Sub

Private Sub KHong_Click()
SaveSetting "liliiliiliiiliilli", "OUTLOOKTEM", "GUITHU", "KHONG"
Unload Me
End Sub


Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then

SaveSetting "liliiliiliiiliilli", "OUTLOOKTEM", "GUITHU", "KHONG"
Unload Me
    End If
End Sub

Private Sub Xemtruoc_Click()
SaveSetting "liliiliiliiiliilli", "OUTLOOKTEM", "GUITHU", "XEMTRUOC"
Unload Me
End Sub
