Attribute VB_Name = "W2WordMail"
Attribute VB_Base = "0{8DE05D52-9808-4AB6-8CE4-0D31B20D3999}{AF0CB9F2-02A3-4F94-B76F-68739678E539}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False





Private Sub CommandButton1_Click()
SaveSetting "MyWord", "Startup", "TenFileDInhkem", LoaiDau(TextBox11.Value)
SaveSetting "MyWord", "Startup", "CotSTTMail", Split(ComboBox1.Value, "|")(1)
SaveSetting "MyWord", "Startup", "NoiDungMail", Replace(TextBox1.Value, vbCrLf, "<br>")
SaveSetting "MyWord", "Startup", "DInhkemChung", TextBox10.Value

  If Len(TextBox2.Value) > 0 Then
  SaveSetting "MyWord", "Startup", "TieuDeThuW2W", TextBox2.Value
  End If
  
     
     If Selection.Information(wdWithInTable) = False Then
        MsgBox "Vung Select Phai nam trong Bang du lieu"
        SaveSetting "MyWord", "Startup", "BoQuaTronW", ""
  
   GoTo Thoat
    End If
    
 SaveSetting "MyWord", "Startup", "BoQuaTronW", "F"
    Dim i As Long
    Dim fullPath As String

    For i = 0 To ListFile.ListCount - 1
        If ListFile.Selected(i) Then
            fullPath = DuongDanFolder.Value & "\" & ListFile.List(i)
            SaveSetting "MyWord", "Startup", "TenFileTron", ListFile.List(i)
            SaveSetting "MyWord", "Startup", "DuongDanFileTron", fullPath
        End If
    Next i
    
        For i = 0 To ListBox1.ListCount - 1
        If ListBox1.Selected(i) Then
            fullPath2 = DuongDanFolder.Value & "\" & ListBox1.List(i)
            SaveSetting "MyWord", "Startup", "TenMauMailTron", ListBox1.List(i)
            SaveSetting "MyWord", "Startup", "DuongDanMauMailTron", fullPath2
        End If
    Next i
    
    
    
   SaveSetting "MyWord", "Startup", "DuongDanFolderMau", DuongDanFolder.Value
   
   SaveSetting "MyWord", "Startup", "DuongDanFolderKQ", DuongDanKetQua.Value
   

   

   SaveSetting "MyWord", "Startup", "CotTenEmailW2W", ComboBox1.Value
   
    Set fso = CreateObject("Scripting.FileSystemObject")
     If Not fso.FolderExists(GetSetting("MyWord", "Startup", "DuongDanFolderKQ")) Then
        fso.CreateFolder GetSetting("MyWord", "Startup", "DuongDanFolderKQ")
    End If

    Set fso = Nothing
  
Thoat:
   Unload Me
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

'fname = Right$(.SelectedItems(1), Len(.SelectedItems(1)) - InStrRev(.SelectedItems(1), "\"))
fname = .SelectedItems(1)
'TextBox10 = Application.FileDialog(msoFileDialogFilePicker).SelectedItems.Item(1)
TextBox10 = fname
End If
End With
End Sub

Private Sub CommandButton11_Click()
SaveSetting "MyWord", "Startup", "TenFileDInhkem", LoaiDau(TextBox11.Value)
SaveSetting "MyWord", "Startup", "CotSTTMail", Split(ComboBox1.Value, "|")(1)
SaveSetting "MyWord", "Startup", "NoiDungMail", Replace(TextBox1.Value, vbCrLf, "<br>")

  If Len(TextBox2.Value) > 0 Then
  SaveSetting "MyWord", "Startup", "TieuDeThuW2W", TextBox2.Value
  End If
End Sub

Private Sub CommandButton2_Click()
Unload Me
SaveSetting "MyWord", "Startup", "BoQuaTronW", ""
End Sub

Private Sub FolderKQ_Click()
 Dim fso As Object
    Dim fDialog As FileDialog
    Dim FolderPath As String
    Dim f As Object
    Dim file As Object

    ' T?o FileDialog ch?n thu m?c
    Set fDialog = Application.FileDialog(msoFileDialogFolderPicker)
    With fDialog
        .Title = "Chon Thu muc Chua File Word Mau"
        .AllowMultiSelect = False

        ' N?u không ch?n thu m?c th́ thoát
        If .Show <> -1 Then Exit Sub

        FolderPath = .SelectedItems(1)
    End With

    ' Gán du?ng d?n vào TextBox
    Me.DuongDanKetQua.Value = FolderPath

    ' Xóa danh sách cu
    Me.ListFile.Clear

    ' T?o FSO
    Set fso = CreateObject("Scripting.FileSystemObject")

    ' Ki?m tra thu m?c t?n t?i
    If Not fso.FolderExists(FolderPath) Then Exit Sub

    

    ' Gi?i phóng
    Set file = Nothing
    Set f = Nothing
    Set fso = Nothing
    Set fDialog = Nothing
End Sub

Private Sub FolderMau_Click()
 Dim fso As Object
    Dim fDialog As FileDialog
    Dim FolderPath As String
    Dim f As Object
    Dim file As Object

    ' T?o FileDialog ch?n thu m?c
    Set fDialog = Application.FileDialog(msoFileDialogFolderPicker)
    With fDialog
        .Title = "Chon Thu muc Chua File Word Mau"
        .AllowMultiSelect = False

        ' N?u không ch?n thu m?c th́ thoát
        If .Show <> -1 Then Exit Sub

        FolderPath = .SelectedItems(1)
    End With

    ' Gán du?ng d?n vào TextBox
    Me.DuongDanFolder.Value = FolderPath

    ' Xóa danh sách cu
    Me.ListFile.Clear

    ' T?o FSO
    Set fso = CreateObject("Scripting.FileSystemObject")

    ' Ki?m tra thu m?c t?n t?i
    If Not fso.FolderExists(FolderPath) Then Exit Sub

    Set f = fso.GetFolder(FolderPath)

    ' Duy?t file trong thu m?c
    For Each file In f.files
        If InStr(1, LCase(fso.GetExtensionName(file.Name)), "docx") > 0 And InStr(file.Name, "~$") = 0 Then
            Me.ListFile.AddItem file.Name
        End If
        

            
    Next file

    ' Gi?i phóng
    Set file = Nothing
    Set f = Nothing
    Set fso = Nothing
    Set fDialog = Nothing
End Sub

Private Sub ODoc_Click()
If ODoc.Value = False Then
SaveSetting "MyWord", "Startup", "LuaChonNoiDungThu", "Text"
TextBox1.Visible = True
ListBox1.Visible = False
End If

If ODoc.Value = True Then
SaveSetting "MyWord", "Startup", "LuaChonNoiDungThu", "W"
TextBox1.Visible = False
ListBox1.Visible = True
End If
End Sub



Private Sub OptionButton3_Click()
SaveSetting "MyWord", "Startup", "LuaChonKetQua2", "KhongDinhKem"
End Sub

Private Sub OText_Click()
If OText.Value = True Then
SaveSetting "MyWord", "Startup", "LuaChonNoiDungThu", "Text"
TextBox1.Visible = True
ListBox1.Visible = False
End If

If OText.Value = False Then
SaveSetting "MyWord", "Startup", "LuaChonNoiDungThu", "W"
TextBox1.Visible = False
ListBox1.Visible = True
End If
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then

SaveSetting "MyWord", "Startup", "BoQuaTronW", ""
Unload Me
    End If
End Sub
Private Sub OptionButton1_Click()
SaveSetting "MyWord", "Startup", "LuaChonKetQua", "W"
End Sub

Private Sub OptionButton2_Click()
SaveSetting "MyWord", "Startup", "LuaChonKetQua", "PDF"
End Sub



Private Sub UserForm_Activate()

    Dim fso As Object
    Dim folder As Object
    Dim file As Object
    Dim FolderPath As String
    Dim ext As String
    
    SaveSetting "MyWord", "Startup", "LuaChonKetQua2", ""
    If GetSetting("MyWord", "Startup", "GuiBangOLLOOK") = "F" Then
    ODoc.Visible = False
    End If
    
    If GetSetting("MyWord", "Startup", "GUIBANGMAILNAO") = "T" Then
    Image2.Visible = True
    Label72.Caption = "THUNDERBIRD"
    End If
    
    If GetSetting("MyWord", "Startup", "GUIBANGMAILNAO") = "O" Then
    Image3.Visible = True
    Label72.Caption = "OUTLOOK"
    End If
    
        If GetSetting("MyWord", "Startup", "GUIBANGMAILNAO") = "G" Then
    Image1.Visible = True
    Label72.Caption = "GMAIL"
    End If
    
    
   If Len(GetSetting("MyWord", "Startup", "LuaChonNoiDungThu")) = 0 Then
   SaveSetting "MyWord", "Startup", "LuaChonNoiDungThu", "Text"
   OText.Value = True
   End If
   
    
    TextBox11.Value = GetSetting("MyWord", "Startup", "TenFileDInhkem")
    
   TextBox2.Value = GetSetting("MyWord", "Startup", "TieuDeThuW2W")
  TextBox1.Value = Replace(GetSetting("MyWord", "Startup", "NoiDungMail"), "<br>", vbCrLf)
    
    OText.Value = True
    ListBox1.Visible = False
    
    If Len(GetSetting("MyWord", "Startup", "LuaChonKetQua")) = 0 Then
    OptionButton1.Value = True
    End If

 If GetSetting("MyWord", "Startup", "LuaChonKetQua") = "W" Then
 OptionButton1.Value = True
 End If
 

 
  If GetSetting("MyWord", "Startup", "LuaChonKetQua") = "PDF" Then
 OptionButton2.Value = True
 End If
 

 
    
    ' Clear list
    ListFile.Clear

    ' Đu?ng d?n thu m?c ch?a file Word hi?n t?i
    FolderPath = ActiveDocument.Path
 Set fso = CreateObject("Scripting.FileSystemObject")
If fso.FolderExists(ActiveDocument.Path & "\MauBieu") = True Then
FolderPath = ActiveDocument.Path & "\MauBieu"
End If

DuongDanFolder.Value = FolderPath
DuongDanKetQua.Value = FolderPath & "\docx"
    ' T?o FSO
   

    ' L?y folder object
    If FolderPath <> "" Then
    Set folder = fso.GetFolder(FolderPath)
    Else
    Unload Me
    MsgBox "Ban phai Save file word truoc khi chay lenh"
    Exit Sub
    End If
    

    ' Duy?t file trong folder
    For Each file In folder.files
        ext = LCase(fso.GetExtensionName(file.Name))
        
        ' Ch? l?y file Word
        If ext = "doc" Or ext = "docx" Or ext = "docm" Then
            
            ' Không load file dang m?
            If file.Name <> ActiveDocument.Name And InStr(file.Name, "~$") = 0 Then
                ListFile.AddItem file.Name
                ListBox1.AddItem file.Name
            End If
            
        End If
    Next file
    
    'Select File vua chon
        For i = 0 To ListFile.ListCount - 1
        If GetSetting("MyWord", "Startup", "TenFileTron") = ListFile.List(i) Then
        ListFile.Selected(i) = True
        End If
    Next i
    
            For i2 = 0 To ListBox1.ListCount - 1
        If GetSetting("MyWord", "Startup", "TenMauMailTron") = ListBox1.List(i2) Then
       ' If ODoc.Value = True Then
        ListBox1.Selected(i2) = True
        'End If
        End If
    Next i2
    
    
    '_______ LOAD TEN COT
       Dim tbl As Table
    Dim iCol As Long
    Dim cellText As String

    ' Ki?m tra có dang ch?n b?ng không
If Selection.Information(wdWithInTable) = False Then Exit Sub

    Set tbl = Selection.Tables(1)

    ' Xóa d? li?u cu
    CotTenFile.Clear

    ' Duy?t t?t c? các c?t – l?y hàng d?u tiên
    For iCol = 1 To tbl.Columns.count
        cellText = tbl.cell(1, iCol).range.text

        ' Lo?i b? kư t? xu?ng ḍng & kư t? cu?i ô (Chr(13) & Chr(7))
        cellText = Replace(cellText, Chr(13), "")
        cellText = Replace(cellText, Chr(7), "")
        cellText = Trim(cellText)

        ' Ch? add n?u có n?i dung
        If cellText <> "" Then
            'CotTenFile.AddItem cellText & "                                                                  |" & iCol
            ComboBox1.AddItem cellText & "                                                                  |" & iCol
        Else
            'CotTenFile.AddItem "Cot " & iCol & "                                                                  |" & iCol
            ComboBox1.AddItem "Cot " & iCol & "                                                                  |" & iCol
        End If
    Next iCol
    
    'Neu ten cot Khop voi gia tri luu thi hien thi ten cot
    

    For i = 0 To ComboBox1.ListCount - 1
        If ComboBox1.List(i) = GetSetting("MyWord", "Startup", "CotTenEmailW2W") Then
            ComboBox1.ListIndex = i
            Exit For
        End If
    Next i

CommandButton1.Default = True
CommandButton2.Cancel = True

End Sub
