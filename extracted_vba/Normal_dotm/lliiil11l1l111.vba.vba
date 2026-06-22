Attribute VB_Name = "lliiil11l1l111"

'zzz_TronW2WHangLoat2

Sub TROnW2W_Chung()
On Error Resume Next
Application.ScreenUpdating = False

    
Dim rng As range
       Dim docSrc As Document
    Set docSrc = Application.ActiveDocument   ' CH?T NG? C?NH

    Dim sel As Selection
    Set sel = Application.Selection            ' L?Y SELECTION HI?N HÀNH
FolderPath = docSrc.Path & "\JPG\"
 SaveSetting "MyWord", "Startup", "duongdanAnhJPG", FolderPath
SaveSetting "MyWord", "StartupKT", "KTK", ""
    If sel Is Nothing Then
        MsgBox "Khong xac dinh duoc vung chon", vbExclamation
        Exit Sub
    End If



    Dim tbl As Table
    'Set tbl = docSrc.sel.Cells(1).range.Tables(1)
    Set tbl = sel.Cells(1).range.Tables(1)
    
   ' Set tbl = docSrc.Tables(sel.Cells(1).range.Tables(1).Index)

    ' Xác d?nh ḍng du?c ch?n
    Dim minRow As Long, maxRow As Long
    Dim c As cell

    minRow = sel.Cells(1).rowIndex
    maxRow = sel.Cells(1).rowIndex
giangvtv = ""

    
    For Each c In sel.Cells
        If c.rowIndex < minRow Then minRow = c.rowIndex
        If c.rowIndex > maxRow Then maxRow = c.rowIndex
    Next c

    If minRow = 1 Then
        MsgBox "Khong duoc chon dong so 1", vbCritical
        Exit Sub
    End If

    ' L?y header (t? khóa) t? ḍng 1
    Dim colCount As Long
    colCount = tbl.Columns.count


    Dim headers() As String
    ReDim headers(1 To colCount)

    Dim i As Long
    For i = 1 To colCount
        headers(i) = GetCellText(tbl.cell(1, i))
       ' headers(i) = tbl.Cell(1, i)
    Next i

    ' File m?u
    Dim templatePath As String
    Dim fd As Office.FileDialog

WtoWord.Show 1
'test toc do
If KiemTra() = "f" Then
SaveSetting "MyWord", "StartupKT", "KTK", " "
giangvtv = "MyWord.vn"
Else
 If Len(GetSetting("liliiliiliiiliilli", "StartupKCEWORD", "luu")) > 5 Then
 SaveSetting "MyWord", "Startup", "DKH", "t"
 End If
End If

GoTo boquatruyenthong

Set fd = Application.FileDialog(msoFileDialogFilePicker)

With fd
    .InitialFileName = Application.ActiveDocument.Path & "\"
    .Title = "Lua chon File Word Mau"
    .AllowMultiSelect = False
    
    .Filters.Clear
    .Filters.Add "Word 2007 - 2021 (*.docx)", "*.docx"
    .Filters.Add "Word Macro-Enabled (*.docm)", "*.docm"
    .Filters.Add "Word 2003 - Khong ho tro (*.doc)", "*.doc"
    
    If .Show = True Then
        templatePath = .SelectedItems(1)
    Else
        MsgBox "Ban chua chon File word mau", vbExclamation
        Exit Sub
    End If
End With

boquatruyenthong:



If GetSetting("MyWord", "Startup", "BoQuaTronW") = "" Then
Exit Sub
End If
                    Dim fso As Object
                Set fso = CreateObject("Scripting.FileSystemObject")
                
                
templatePath = GetSetting("MyWord", "Startup", "DuongDanFileTron")

        dgg = GetSetting("MyWord", "Startup", "DuongDanFolderKQ") & "\"
        'CODE XU LY DE NOI FILE
                newFolder = "TEMP_MYWORD"
        If GetSetting("MyWord", "Startup", "LuaChonKetQua", "PDF") = "W_noi" Then
          dgg = dgg & newFolder & "\"
          dgg2 = GetSetting("MyWord", "Startup", "DuongDanFolderKQ") & "\" & newFolder
        SaveSetting "MyWord", "Startup", "LuaChonKetQua_noi", dgg
          If fso.FolderExists(dgg2) Then
          fso.DeleteFolder dgg2, True
          End If
          If Not fso.FolderExists(dgg2) Then
          fso.CreateFolder dgg2
          End If
        End If
        '__________
        

    Dim rowIndex As Long
    For rowIndex = minRow To maxRow

        Dim docNew As Document
        Set docNew = Documents.Open(templatePath, ReadOnly:=False)
Dim noisuy As String
        For i = 1 To colCount
        If InStr(1, headers(i), "]") = 0 Then
        GoTo boanh
        End If
        
            
            If InStr(1, LCase(headers(i)), "_qrcode]") Then
            ReplaceAllEverywhere docNew, headers(i), "[[[" & GetCellText(tbl.cell(rowIndex, i))
            SaveSetting "MyWord", "Startup", "TenAnhJPG", "[[[" & GetCellText(tbl.cell(rowIndex, i))
            Call FindAndReplaceTextToQRCode
            End If
            
            If InStr(1, LCase(headers(i)), "_vietqr]") Then
            

            sodau = GetSetting("liliiliiliiiliilli", "GridLight", "TextT49W")
            sogiua = GetSetting("liliiliiliiiliilli", "GridLight", "Text49vaNoiDungW")
            noidung = LoaiDau(GetCellText(tbl.cell(rowIndex, i)))
            
            noidung = DemKyTuThem0(noidung) & noidung
           
            sotien = Replace(GetCellText(tbl.cell(rowIndex, i + 1)), ".", "")
            sotien = DemKyTuThem0(sotien) & sotien
                        bbb = Len(noidung) + 2
            If bbb < 10 Then
            bbb = "0" & bbb
            End If
            sogiua = Replace(sogiua, "02VN6211", "02VN62" & bbb)
            
            noisuy = sodau & sotien & sogiua & noidung & "6304"
            textqr = noisuy & (lliiill11llllili1illi111(noisuy))
       
           ' MsgBox textqr
            ReplaceAllEverywhere docNew, headers(i), "[[[" & textqr
            
            
            
            SaveSetting "MyWord", "Startup", "TenAnhJPG", "[[[" & textqr
            Call FindAndReplaceTextToQRCode
            End If
            
            
            'GoTo tamboquaAnh
                    imgPath = FolderPath & GetCellText(tbl.cell(rowIndex, i))
                    

                   If fso.FileExists(imgPath) Then
                    ReplaceAllEverywhere docNew, headers(i), "[[" & GetCellText(tbl.cell(rowIndex, i))
                    SaveSetting "MyWord", "Startup", "TenAnhJPG", "[[" & GetCellText(tbl.cell(rowIndex, i))
                    Call FIND_TEXT_REPLACE_IMAGE
                    End If
tamboquaAnh:

            Dim cellText As String

cellText = tbl.cell(rowIndex, i).range.text
cellText = Left(cellText, Len(cellText) - 2)
cellText = Replace(cellText, Chr(13), "|NGATDONG|")

If GetSetting("MyWord", "StartupKT", "KTK") = " " Then
mama = "[" & giangvtv & "] "
Else
mama = ""
End If
           ReplaceAllEverywhere docNew, headers(i), mama & cellText
                    
'ReplaceAllEverywhere docNew, headers(i), GetCellText(tbl.cell(rowIndex, i))
                    
            'Doc so ra chu
            ReplaceAllEverywhere docNew, Replace(headers(i), "]", "_Text]"), Docsow2w(GetCellText(tbl.cell(rowIndex, i)))
        

        
         With ActiveDocument.Content.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .text = "|NGATDONG|"
        .Replacement.text = "^p"
        .Forward = True
        .Wrap = wdFindContinue
        .MatchWildcards = False
        .Execute Replace:=wdReplaceAll
         End With


    
boanh:
    
        Next i
        
        

        ' Luu file k?t qu?
        Dim tenFile As String
        
        CottenKQ = GetSetting("MyWord", "Startup", "CotTenFileKQ")
        
        If CottenKQ = "" Then
        tenFile = Replace(GetSetting("MyWord", "Startup", "TenFileTron"), ".docx", "") & " " & rowIndex
        Else
        tenFile = TaoTenFileAnToan(GetCellText(tbl.cell(rowIndex, CottenKQ)))
        End If
        

If GetSetting("MyWord", "StartupKT", "KTK") = " " Then
        'tenFile = TaoTenFileAnToan(GetCellText(tbl.Cell(rowIndex, 1)))
docNew.Sections(1).headers(wdHeaderFooterFirstPage).range.text = l_i_i_l_1_l_i_1_1_1_1_l("Phaafn meefm tieejn isch ") & "MyWord " & l_i_i_l_1_l_i_1_1_1_1_l("ddax dduwowjc ddawng kys quyeefn tasc giar soos 4229/2026/QTG do CUJC BARN QUYEEFN TASC GIAR chuwsng nhaajn, Kisch hoajt ddeer khoong cofn dofng chuwx nafy, Lieen heej: ") & "www.MyWord.vn"
docNew.Sections(1).Footers(wdHeaderFooterFirstPage).range.text = "MyWord.vn"
 End If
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

    Next rowIndex
    
     If GetSetting("MyWord", "Startup", "LuaChonKetQua") = "W_noi" Then
     Call NoiWOrd
     GoTo ketthucc
     End If
     
  '______________________
   If GetSetting("MyWord", "Startup", "LuaChonKetQua", "PDF") = "W" Or GetSetting("MyWord", "Startup", "LuaChonKetQua", "PDF") = "PDF" Then
    If minRow = maxRow Then
    Shell "explorer.exe " & savePath, 1
    Else
     Shell "explorer.exe " & dgg, 1
    End If
   End If
   '______________________________
ketthucc:
SaveSetting "MyWord", "Startup", "TenAnhJPG", ""
 Application.ScreenUpdating = True
End Sub
Sub NoiWOrd()
Dim objNewDoc As Document
    Dim strFolder As String, strFile As String
    Dim firstFile As Boolean
    Dim rng As range
    
    Dim fso As Object
    Dim folder As Object
    Dim file As Object
    Dim fileList As Collection
    Dim i As Long
    
    strFolder = GetSetting("MyWord", "Startup", "LuaChonKetQua_noi")
    If Right(strFolder, 1) <> "\" Then strFolder = strFolder & "\"
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set folder = fso.GetFolder(strFolder)
    Set fileList = New Collection
    
    ' ===== L?y danh sách file .docx =====
    For Each file In folder.files
        If LCase(fso.GetExtensionName(file.Name)) = "docx" Then
            fileList.Add file.Name
        End If
    Next file
    
    If fileList.count = 0 Then Exit Sub
    
    ' ===== M? FILE Đ?U TIÊN LÀM FILE G?C =====
    Set objNewDoc = Documents.Open(strFolder & fileList(1))
    firstFile = False
    
    ' ===== N?I CÁC FILE C̉N L?I =====
    For i = 2 To fileList.count
        
        Set rng = objNewDoc.range
        rng.Collapse wdCollapseEnd
        
        ' T?o section m?i tru?c khi chèn file ti?p theo
        rng.InsertBreak wdSectionBreakNextPage
        rng.Collapse wdCollapseEnd
        
        ' Chèn file
        rng.InsertFile strFolder & fileList(i)
        
    Next i

End Sub

Function SoThu9(ByVal s As String) As String
'MyWord da duoc Chung nhan Quyen tac gia tai Cuc Ban Quyen tac gia
'Chung toi se thuc hien tat ca cac bien phap de bao ve quyen va loi ich chinh dang cua minh
'Cam on ban da doi xu cong bang
    SoThu9 = Mid(s, 12, 1)
End Function


