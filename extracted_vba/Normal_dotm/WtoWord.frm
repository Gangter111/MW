Attribute VB_Name = "WtoWord"
Attribute VB_Base = "0{87D9D9CB-B494-4FCE-BA1A-1A5523BE09B4}{49A051D3-B711-4AD3-9CF3-D8BD694B1AA3}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False







Private Sub CommandButton1_Click()
     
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
    
    
   SaveSetting "MyWord", "Startup", "DuongDanFolderMau", DuongDanFolder.Value
   
   SaveSetting "MyWord", "Startup", "DuongDanFolderKQ", DuongDanKetQua.Value
   
   If Len(CotTenFile.Value) = 0 Or InStr(CotTenFile.Value, "|") = 0 Then
   SaveSetting "MyWord", "Startup", "CotTenFileKQ", ""
   Else
   SaveSetting "MyWord", "Startup", "CotTenFileKQ", Split(CotTenFile.Value, "|")(1)
   End If
   
   SaveSetting "MyWord", "Startup", "CotTenFileKQFull", CotTenFile.Value
   
    Set fso = CreateObject("Scripting.FileSystemObject")
     If Not fso.FolderExists(GetSetting("MyWord", "Startup", "DuongDanFolderKQ")) Then
        fso.CreateFolder GetSetting("MyWord", "Startup", "DuongDanFolderKQ")
    End If

    Set fso = Nothing
  
Thoat:
   Unload Me
End Sub


Private Sub CommandButton2_Click()
Unload Me
SaveSetting "MyWord", "Startup", "BoQuaTronW", ""
End Sub

Private Sub CommandButton3_Click()
Application.Dialogs(wdDialogFilePrintSetup).Show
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
 .InitialFileName = ActiveDocument.Path & "\"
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

Private Sub OptionButton5_Click()
SaveSetting "MyWord", "Startup", "LuaChonKetQua", "W_noi"
CommandButton3.Visible = False
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then

SaveSetting "MyWord", "Startup", "BoQuaTronW", ""
Unload Me
    End If
End Sub
Private Sub OptionButton1_Click()
SaveSetting "MyWord", "Startup", "LuaChonKetQua", "W"
CommandButton3.Visible = False
End Sub

Private Sub OptionButton2_Click()
SaveSetting "MyWord", "Startup", "LuaChonKetQua", "PDF"
CommandButton3.Visible = False
End Sub

Private Sub OptionButton3_Click()
SaveSetting "MyWord", "Startup", "LuaChonKetQua", "PDF24"
CommandButton3.Visible = False
End Sub

Private Sub OptionButton4_Click()
SaveSetting "MyWord", "Startup", "LuaChonKetQua", "In"
CommandButton3.Visible = True
End Sub

Private Sub UserForm_Activate()
CommandButton3.Visible = False
    Dim fso As Object
    Dim folder As Object
    Dim file As Object
    Dim FolderPath As String
    Dim ext As String
    
    If Len(GetSetting("MyWord", "Startup", "LuaChonKetQua")) = 0 Then
    OptionButton1.Value = True
    End If

 If GetSetting("MyWord", "Startup", "LuaChonKetQua") = "W" Then
 OptionButton1.Value = True
 End If
 
  If GetSetting("MyWord", "Startup", "LuaChonKetQua") = "W_noi" Then
 OptionButton5.Value = True
 End If
 
  If GetSetting("MyWord", "Startup", "LuaChonKetQua") = "PDF" Then
 OptionButton2.Value = True
 End If
 
  If GetSetting("MyWord", "Startup", "LuaChonKetQua") = "PDF24" Then
 OptionButton3.Value = True
 End If
 
   If GetSetting("MyWord", "Startup", "LuaChonKetQua") = "In" Then
 OptionButton4.Value = True
 CommandButton3.Visible = True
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
            End If
            
        End If
    Next file
    
    'Select File vua chon
        For i = 0 To ListFile.ListCount - 1
        If GetSetting("MyWord", "Startup", "TenFileTron") = ListFile.List(i) Then
        ListFile.Selected(i) = True
        End If
    Next i
    
    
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
            CotTenFile.AddItem cellText & "                                                                  |" & iCol
        Else
            CotTenFile.AddItem "Cot " & iCol & "                                                                  |" & iCol
        End If
    Next iCol
    
    'Neu ten cot Khop voi gia tri luu thi hien thi ten cot
    

    For i = 0 To CotTenFile.ListCount - 1
        If CotTenFile.List(i) = GetSetting("MyWord", "Startup", "CotTenFileKQFull") Then
            CotTenFile.ListIndex = i
            Exit For
        End If
    Next i

CommandButton1.Default = True
CommandButton2.Cancel = True

End Sub
