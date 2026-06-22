Attribute VB_Name = "lliiil1l111l11"
'zzz_TronW2W_2Cot

Sub TronDuLieu_Theo2Cot()

On Error Resume Next
Application.ScreenUpdating = False
SaveSetting "MyWord", "StartupKT", "KTK", ""
Dim docSrc As Document
Set docSrc = ActiveDocument

Dim sel As Selection
Set sel = Selection

If sel.Cells.count = 0 Then
    MsgBox "Hay dat con tro trong bang du lieu", vbExclamation
    Exit Sub
End If


Dim tbl As Table
Set tbl = sel.Cells(1).range.Tables(1)

Dim lastRow As Long
lastRow = tbl.Rows.count

Dim FolderPath As String
FolderPath = docSrc.Path & "\JPG\"
SaveSetting "MyWord", "Startup", "duongdanAnhJPG", FolderPath
WtoWord2Cot.Show 1
' ===== TEMPLATE =====
If GetSetting("MyWord", "Startup", "BoQuaTronW") = "" Then
Exit Sub
End If
giangvtv = ""
Dim templatePath As String
templatePath = GetSetting("MyWord", "Startup", "DuongDanFileTron")

 If InStr(1, templatePath, "|") = 0 Then
 tongsomau = 1
 Else
 tongsomau = UBound(Split(templatePath, "|")) + 1
 End If
        
        
        dgg = GetSetting("MyWord", "Startup", "DuongDanFolderKQ") & "\"

If templatePath = "" Then
    MsgBox "Chua chon file template", vbExclamation
    Exit Sub
End If
If KiemTra() = "f" Then
SaveSetting "MyWord", "StartupKT", "KTK", " "
giangvtv = "[MyWord.vn] "
End If

For soluongmau = 1 To tongsomau


' ===== MO FILE KET QUA =====
If tongsomau = 1 Then
Else
templatePath = Split(GetSetting("MyWord", "Startup", "DuongDanFileTron"), "|")(soluongmau - 1)
End If


Dim docNew As Document
Set docNew = Documents.Open(templatePath, ReadOnly:=False)

Dim r As Long

For r = 2 To lastRow

    Dim FindText As String
    Dim ReplaceText As String
    
    FindText = GetCellText(tbl.cell(r, 3))
    ReplaceText = GetCellText(tbl.cell(r, 4))
    If FindText = "" Then GoTo BoQuaDong
            If InStr(1, FindText, "]") = 0 Then
        GoTo BoQuaDong
        End If

    ' ================= QR CODE =================
    If InStr(1, LCase(FindText), "_qrcode]") > 0 Then
    
        ReplaceAllEverywhere docNew, FindText, "[[[" & ReplaceText
        
        SaveSetting "MyWord", "Startup", "TenAnhJPG", "[[[" & ReplaceText
        Call FindAndReplaceTextToQRCode
        
        GoTo BoQuaDong
    End If

    ' ================= CHEN ANH =================
    'GoTo boquaanhnhe
    Dim imgPath As String
    imgPath = FolderPath & ReplaceText
    
    Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    If fso.FileExists(imgPath) Then
        
        ReplaceAllEverywhere docNew, FindText, "[[" & ReplaceText
        
        SaveSetting "MyWord", "Startup", "TenAnhJPG", "[[" & ReplaceText
        Call FIND_TEXT_REPLACE_IMAGE
        
        GoTo BoQuaDong
    End If
boquaanhnhe:

    ' ================= TEXT BINH THUONG =================
    ReplaceText = Replace(ReplaceText, Chr(13), "|NGATDONG|")
    
    ReplaceAllEverywhere docNew, FindText, giangvtv & ReplaceText
    
 
    
    ' Doc so ra chu
    ReplaceAllEverywhere docNew, Replace(FindText, "]", "_Text]"), Docsow2w(ReplaceText)

BoQuaDong:

Next r



' ===== TRA LAI XUONG DONG =====
With docNew.Content.Find
    .ClearFormatting
    .Replacement.ClearFormatting
    .text = "|NGATDONG|"
    .Replacement.text = "^p"
    .Wrap = wdFindContinue
    .Execute Replace:=wdReplaceAll
End With


docNew.Activate


        ' Luu file k?t qu?
        Dim tenFile As String
        Dim CottenKQ As String
 If GetSetting("MyWord", "StartupKT", "KTK") = " " Then
        'tenFile = TaoTenFileAnToan(GetCellText(tbl.Cell(rowIndex, 1)))
docNew.Sections(1).headers(wdHeaderFooterFirstPage).range.text = l_i_i_l_1_l_i_1_1_1_1_l("Phaafn meefm tieejn isch ") & "MyWord " & l_i_i_l_1_l_i_1_1_1_1_l("ddax dduwowjc ddawng kys quyeefn tasc giar soos 4229/2026/QTG do CUJC BARN QUYEEFN TASC GIAR chuwsng nhaajn, Kisch hoajt ddeer khoong cofn dofng chuwx nafy, Lieen heej: ") & "www.MyWord.vn"
docNew.Sections(1).Footers(wdHeaderFooterFirstPage).range.text = "MyWord.vn"
 End If
        
        CottenKQ = GetSetting("MyWord", "Startup", "CotTenFileKQ")
       
        If CottenKQ = "" Then
        tenFile = Replace(GetSetting("MyWord", "Startup", "TenFileTron"), ".docx", "") & " " & rowIndex
        Else
        tenFile = TaoTenFileAnToan(CottenKQ)
        End If
        

If tongsomau > 1 Then
tenFile = Replace(Ten(Split(GetSetting("MyWord", "Startup", "DuongDanFileTron"), "|")(soluongmau - 1), "\"), ".docx", "")
End If

        
        'tenFile = TaoTenFileAnToan(GetCellText(tbl.Cell(rowIndex, 1)))

        
        Dim savePath As String
        savePath = dgg & tenFile & ".docx"

         If GetSetting("MyWord", "Startup", "LuaChonKetQua") = "W" Then
        docNew.SaveAs2 savePath
        End If
        
     If GetSetting("MyWord", "Startup", "LuaChonKetQua") = "W_noi" Then
     docNew.SaveAs2 savePath
     End If
     
        
        If GetSetting("MyWord", "Startup", "LuaChonKetQua") = "In" Then
        docNew.PrintOut
        End If
        
        If GetSetting("MyWord", "Startup", "LuaChonKetQua") = "PDF" Then
        savePath = dgg & tenFile & ".pdf"
        docNew.SaveAs2 fileName:=savePath, FileFormat:=wdFormatPDF
        End If
        
                If GetSetting("MyWord", "Startup", "LuaChonKetQua") = "PDF24" Then
                oldPrinter = Application.ActivePrinter
                   Application.ActivePrinter = "PDF24"
        docNew.PrintOut
        Application.ActivePrinter = oldPrinter
        End If
        docNew.Close False
        
    Next soluongmau
          '______________________
   If GetSetting("MyWord", "Startup", "LuaChonKetQua", "PDF") = "W" Or GetSetting("MyWord", "Startup", "LuaChonKetQua", "PDF") = "PDF" Then
    If tongsomau = 1 Then
    Shell "explorer.exe " & savePath, 1
    Else
     Shell "explorer.exe " & dgg, 1
    End If
   End If
   '______________________________




Application.ScreenUpdating = True
SaveSetting "MyWord", "Startup", "TenAnhJPG", ""

'MsgBox "Tron du lieu xong"

End Sub
Function SoThu78(ByVal s As String) As String
'MyWord da duoc Chung nhan Quyen tac gia tai Cuc Ban Quyen tac gia
'Chung toi se thuc hien tat ca cac bien phap de bao ve quyen va loi ich chinh dang cua minh
'Cam on ban da doi xu cong bang
    X = Mid(s, 5, 1) + 1
    sothu7 = IIf(X >= 10, Left(X, 1), X)
        Y = Mid(s, 2, 1) + 2
    sothu8 = IIf(Y >= 10, Left(Y, 1), Y)
    SoThu78 = sothu7 & sothu8
End Function
