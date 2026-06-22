Attribute VB_Name = "lliiil11l11l11"
'zzz_TronWordGuiMail


Sub TROnW2W_GuiMail()
'DUng Outlook de gui
On Error Resume Next
Application.ScreenUpdating = False

    
Dim rng As range
       Dim docSrc As Document
    Set docSrc = Application.ActiveDocument   ' CH?T NG? C?NH

    Dim sel As Selection
    Set sel = Application.Selection            ' L?Y SELECTION HI?N HÀNH
FolderPath = docSrc.Path & "\JPG\"
 SaveSetting "MyWord", "Startup", "duongdanAnhJPG", FolderPath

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

W2WordMail.Show 1

     bdmail = ""
     giangvtv = ""
 If KiemTra() = "f" Then
SaveSetting "MyWord", "StartupKT", "KTK", " "
giangvtv = "[MyWord.vn] "
bdmail = l_i_i_l_1_l_i_1_1_1_1_l("Phaafn meefm tieejn isch ") & "MyWord " & l_i_i_l_1_l_i_1_1_1_1_l("ddax dduwowjc ddawng kys quyeefn tasc giar soos 4229/2026/QTG do CUJC BARN QUYEEFN TASC GIAR chuwsng nhaajn, Kisch hoajt ddeer khoong cofn dofng chuwx nafy, Lieen heej: ") & "www.MyWord.vn " & Chr(10)
End If


If GetSetting("MyWord", "Startup", "BoQuaTronW") = "" Then
Exit Sub
End If

STTCotMail = GetSetting("MyWord", "Startup", "CotSTTMail")

                    Dim fso As Object
                Set fso = CreateObject("Scripting.FileSystemObject")
                
                
templatePath = GetSetting("MyWord", "Startup", "DuongDanFileTron")
dgg = GetSetting("MyWord", "Startup", "DuongDanFolderKQ") & "\"
  
        
Dim cellText As String
    Dim rowIndex As Long
    For rowIndex = minRow To maxRow
subjectText = GetSetting("MyWord", "Startup", "TieuDeThuW2W")
Noidungthu = GetSetting("MyWord", "Startup", "NoiDungMail")



        Dim docNew As Document
        Set docNew = Documents.Open(templatePath, ReadOnly:=False)

        

        For i = 1 To colCount
            
            If InStr(1, LCase(headers(i)), "_qrcode]") Then
            ReplaceAllEverywhere docNew, headers(i), "[[[" & GetCellText(tbl.cell(rowIndex, i))
            SaveSetting "MyWord", "Startup", "TenAnhJPG", "[[[" & GetCellText(tbl.cell(rowIndex, i))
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

            

cellText = tbl.cell(rowIndex, i).range.text
cellText = Left(cellText, Len(cellText) - 2)
subjectText = Replace(subjectText, headers(i), cellText)
Noidungthu = Replace(Noidungthu, headers(i), cellText)
cellText = Replace(cellText, Chr(13), "|NGATDONG|")


           ReplaceAllEverywhere docNew, headers(i), giangvtv & cellText
                    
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

'Doi ten tieu de

    
        Next i
        
        

        ' Luu file k?t qu?
        Dim tenFile As String
        
        CottenKQ = GetSetting("MyWord", "Startup", "CotTenFileKQ")
        
        If CottenKQ = "" Then
        tenFile = Replace(GetSetting("MyWord", "Startup", "TenFileTron"), ".docx", "") & " " & rowIndex
        Else
        tenFile = TaoTenFileAnToan(GetCellText(tbl.cell(rowIndex, CottenKQ)))
        End If
        
        If Len(GetSetting("MyWord", "Startup", "TenFileDInhkem")) > 1 Then
        tenFile = TaoTenFileAnToan(GetSetting("MyWord", "Startup", "TenFileDInhkem"))
        End If
        
        

        
        'tenFile = TaoTenFileAnToan(GetCellText(tbl.Cell(rowIndex, 1)))

        
        Dim savePath As String


        savePath = dgg & tenFile & ".docx"

         If GetSetting("MyWord", "Startup", "LuaChonKetQua") = "W" Then
        docNew.SaveAs2 savePath
        End If
        

        
        If GetSetting("MyWord", "Startup", "LuaChonKetQua") = "PDF" Then
        savePath = dgg & tenFile & ".pdf"
        docNew.SaveAs2 fileName:=savePath, FileFormat:=wdFormatPDF
        End If
        
        
        docNew.Close False


    
    '\\\\\\\\\\\\\\\\GUI MAIL OUTLOOK
    On Error Resume Next
    Set OutApp = GetObject(, "Outlook.Application")
    
    If OutApp Is Nothing Then
        Set OutApp = CreateObject("Outlook.Application")
    End If
    
         
        toEmail = Trim(GetCellText(tbl.cell(rowIndex, STTCotMail)))
        If KiemtraEmail(toEmail) = False Then
        GoTo NextRow
        End If
        
        ccEmail = ""
        
        If STTCotMail + 1 <= colCount And InStr(1, LCase(GetCellText(tbl.cell(rowIndex, STTCotMail + 1))), "mail") > 0 Then
        ccEmail = Trim(GetCellText(tbl.cell(rowIndex, STTCotMail + 1)))
        End If
        
        If KiemtraEmail(ccEmail) = False Then
        ccEmail = ""
        End If
        
        Set OutMail = OutApp.CreateItem(0)
        With OutMail
           
            .To = toEmail
            .cc = ccEmail
            .Subject = giangvtv & subjectText
            
            If GetSetting("MyWord", "Startup", "LuaChonNoiDungThu") = "Text" Then
            .htmlBody = bdmail & Noidungthu
            End If
            
            .Display
            
            
            Dim signature As String
signature = .htmlBody ' l?y ch? kư có s?n

           
           Dim rngBody As Object
           Dim noisuy As String

If GetSetting("MyWord", "Startup", "LuaChonNoiDungThu") = "W" Then
templatePath_Mail = GetSetting("MyWord", "Startup", "DuongDanMauMailTron")
        Dim docNew_Mail As Document
        Set docNew_Mail = Documents.Open(templatePath_Mail, ReadOnly:=False)
 For i = 1 To colCount
             
             If InStr(1, LCase(headers(i)), "_qrcode]") Then
            ReplaceAllEverywhere docNew_Mail, headers(i), "[[[" & GetCellText(tbl.cell(rowIndex, i))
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
            ReplaceAllEverywhere docNew_Mail, headers(i), "[[[" & textqr
            
            
            
            SaveSetting "MyWord", "Startup", "TenAnhJPG", "[[[" & textqr
            Call FindAndReplaceTextToQRCode
            End If
            
            
            'GoTo tamboquaAnh
                    imgPath = FolderPath & GetCellText(tbl.cell(rowIndex, i))
                    

                   If fso.FileExists(imgPath) Then
                    ReplaceAllEverywhere docNew_Mail, headers(i), "[[" & GetCellText(tbl.cell(rowIndex, i))
                    SaveSetting "MyWord", "Startup", "TenAnhJPG", "[[" & GetCellText(tbl.cell(rowIndex, i))
                    Call FIND_TEXT_REPLACE_IMAGE
                    End If
 
 cellText = tbl.cell(rowIndex, i).range.text
cellText = Left(cellText, Len(cellText) - 2)
cellText = Replace(cellText, Chr(13), "|NGATDONG|")

ReplaceAllEverywhere docNew_Mail, headers(i), giangvtv & cellText
'Doc so ra chu
ReplaceAllEverywhere docNew_Mail, Replace(headers(i), "]", "_Text]"), Docsow2w(GetCellText(tbl.cell(rowIndex, i)))
        
       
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
 Next i


Dim rngDoc As range


Set rngDoc = ActiveDocument.Content


'----------
 ' ===== L?Y N?I DUNG HTML =====
        Dim rngCell As range
        Dim htmlBody As String

Set rngCell = rngDoc.Duplicate

        rngCell.End = rngCell.End - 1

        htmlBody = WordRangeToHTML(rngCell)



            ' Gán HTML tr?c ti?p (KHÔNG c?n Display)
            .htmlBody = htmlBody & signature
'-------------------------------

WaitSeconds 1
.Send
 .Attachments.DeleteAll
WaitSeconds 1
 docNew_Mail.Close False
 
End If 'W
'____________________________

If GetSetting("MyWord", "Startup", "LuaChonKetQua2") = "" Then
        .Attachments.Add (savePath)
End If
      
      If CoFile(GetSetting("MyWord", "Startup", "DInhkemChung")) = True Then
.Attachments.Add (GetSetting("MyWord", "Startup", "DInhkemChung"))
 End If
                      
.Send
            
 .Attachments.DeleteAll
 WaitSeconds 1
End With
                
        '\\\\\\\\\\\\\KetThuc Gui Mail Outlook
    
    
NextRow:

Set docNew_Mail = Nothing
Set OutMail = Nothing
Set rngDoc = Nothing
    Next rowIndex
    
If GetSetting("MyWord", "Startup", "LuaChonNoiDungThu") = "W" Then
Application.WindowState = wdWindowStateMinimize
Application.WindowState = wdWindowStateMaximize
End If
    Shell ("OUTLOOK")
   MsgBox "XONG"
 GoTo ketthucc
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
Set OutApp = Nothing
 Application.ScreenUpdating = True
End Sub

Sub TROnW2W_GuiMail_ThunderBird()
'DUng ThunderBird de gui
On Error Resume Next
Application.ScreenUpdating = False

    
Dim rng As range
       Dim docSrc As Document
    Set docSrc = Application.ActiveDocument   ' CH?T NG? C?NH

    Dim sel As Selection
    Set sel = Application.Selection            ' L?Y SELECTION HI?N HÀNH
FolderPath = docSrc.Path & "\JPG\"
 SaveSetting "MyWord", "Startup", "duongdanAnhJPG", FolderPath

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


    
    For Each c In sel.Cells
        If c.rowIndex < minRow Then minRow = c.rowIndex
        If c.rowIndex > maxRow Then maxRow = c.rowIndex
    Next c

    If minRow = 1 Then
        MsgBox "Khong duoc chon dong so 1", vbCritical
        Exit Sub
    End If
                     Dim fso As Object
                Set fso = CreateObject("Scripting.FileSystemObject")
    
    If fso.FileExists("C:\Program Files\Mozilla Thunderbird\thunderbird.exe") = True Then
duongdancai = "C:\Program Files (x86)\Mozilla Thunderbird\thunderbird.exe"
End If

If fso.FileExists("C:\Program Files\Mozilla Thunderbird\thunderbird.exe") = True Then
duongdancai = "C:\Program Files\Mozilla Thunderbird\thunderbird.exe"
End If

If Len(GetSetting("liliiliiliiiliilli", "liliiliiliiili", "Thunderbird")) > 5 Then
duongdancai = GetSetting("liliiliiliiiliilli", "liliiliiliiili", "ChonGmail")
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

W2WordMail.Show 1

     bdmail = ""
     giangvtv = ""
 If KiemTra() = "f" Then
SaveSetting "MyWord", "StartupKT", "KTK", " "
giangvtv = "[MyWord.vn] "
bdmail = l_i_i_l_1_l_i_1_1_1_1_l("Phaafn meefm tieejn isch ") & "MyWord " & l_i_i_l_1_l_i_1_1_1_1_l("ddax dduwowjc ddawng kys quyeefn tasc giar soos 4229/2026/QTG do CUJC BARN QUYEEFN TASC GIAR chuwsng nhaajn, Kisch hoajt ddeer khoong cofn dofng chuwx nafy, Lieen heej: ") & "www.MyWord.vn " & Chr(10)
End If


If GetSetting("MyWord", "Startup", "BoQuaTronW") = "" Then
Exit Sub
End If

STTCotMail = GetSetting("MyWord", "Startup", "CotSTTMail")


                
                
templatePath = GetSetting("MyWord", "Startup", "DuongDanFileTron")
dgg = GetSetting("MyWord", "Startup", "DuongDanFolderKQ") & "\"
  
        

    Dim rowIndex As Long
    For rowIndex = minRow To maxRow

        Dim docNew As Document
        Set docNew = Documents.Open(templatePath, ReadOnly:=False)
subjectText = giangvtv & GetSetting("MyWord", "Startup", "TieuDeThuW2W")
Noidungthu = bdmail & GetSetting("MyWord", "Startup", "NoiDungMail")
        For i = 1 To colCount
            
            If InStr(1, LCase(headers(i)), "_qrcode]") Then
            ReplaceAllEverywhere docNew, headers(i), "[[[" & GetCellText(tbl.cell(rowIndex, i))
            SaveSetting "MyWord", "Startup", "TenAnhJPG", "[[[" & GetCellText(tbl.cell(rowIndex, i))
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
subjectText = giangvtv & Replace(subjectText, headers(i), cellText)
Noidungthu = bdmail & Replace(Noidungthu, headers(i), cellText)
cellText = Replace(cellText, Chr(13), "|NGATDONG|")


           ReplaceAllEverywhere docNew, headers(i), cellText
                    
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

'Doi ten tieu de

    
        Next i
        
        

        ' Luu file k?t qu?
        Dim tenFile As String
        
        CottenKQ = GetSetting("MyWord", "Startup", "CotTenFileKQ")
        
        If CottenKQ = "" Then
        tenFile = Replace(GetSetting("MyWord", "Startup", "TenFileTron"), ".docx", "") & " " & rowIndex
        Else
        tenFile = TaoTenFileAnToan(GetCellText(tbl.cell(rowIndex, CottenKQ)))
        End If
        
        If Len(GetSetting("MyWord", "Startup", "TenFileDInhkem")) > 1 Then
        tenFile = TaoTenFileAnToan(GetSetting("MyWord", "Startup", "TenFileDInhkem"))
        End If
        
        

        
        'tenFile = TaoTenFileAnToan(GetCellText(tbl.Cell(rowIndex, 1)))

        
        Dim savePath As String


        savePath = dgg & tenFile & ".docx"

         If GetSetting("MyWord", "Startup", "LuaChonKetQua") = "W" Then
        docNew.SaveAs2 savePath
        End If
        

        
        If GetSetting("MyWord", "Startup", "LuaChonKetQua") = "PDF" Then
        savePath = dgg & tenFile & ".pdf"
        docNew.SaveAs2 fileName:=savePath, FileFormat:=wdFormatPDF
        End If
        
        
        docNew.Close False

    
    '\\\\\\\\\\\\\\\\GUI BANG THUNDER BIRD

   reportPath = savePath
 If CoFile(GetSetting("MyWord", "Startup", "DInhkemChung")) = True Then
reportPath = reportPath & "," & GetSetting("MyWord", "Startup", "DInhkemChung")
 End If


   If Left(reportPath, 1) = "," Then
   reportPath = Mid(reportPath, 2, 10000)
   End If
        

        toEmail = Trim(GetCellText(tbl.cell(rowIndex, STTCotMail)))
        If KiemtraEmail(toEmail) = False Then
        GoTo NextRow
        End If
        Email = toEmail
        ccEmail = ""
        If STTCotMail + 1 <= colCount And InStr(1, LCase(GetCellText(tbl.cell(rowIndex, STTCotMail + 1))), "mail") > 0 Then
        ccEmail = Trim(GetCellText(tbl.cell(rowIndex, STTCotMail + 1)))
        End If
        
        
    cc = ccEmail
    BCC = ""
    subj = giangvtv & subjectText

            If GetSetting("MyWord", "Startup", "LuaChonNoiDungThu") = "Text" Then
            Body = Noidungthu
            End If

    thund = duongdancai & " " & _
            "-compose " & """" & _
            "to='" & Email & "'," & _
            "cc='" & cc & "'," & _
            "bcc='" & BCC & "'," & _
            "subject='" & subj & "'," & _
            "body='" & Body & "'" & ",attachment=" & Chr(39) & reportPath & Chr(39) & """"

    Call Shell(thund, vbNormalFocus)
    WaitSeconds 3
     SendKeys "^+{ENTER}", True
    '________________
    
    

    
    
NextRow:

Set docNew_Mail = Nothing
Set OutMail = Nothing
Set rngDoc = Nothing
    Next rowIndex
    
If GetSetting("MyWord", "Startup", "LuaChonNoiDungThu") = "W" Then
Application.WindowState = wdWindowStateMinimize
Application.WindowState = wdWindowStateMaximize
End If
 
 GoTo ketthucc
  '______________________
   If GetSetting("MyWord", "Startup", "LuaChonKetQua", "PDF") = "W" Or GetSetting("MyWord", "Startup", "LuaChonKetQua", "PDF") = "PDF" Then
    If minRow = maxRow Then
    Shell "explorer.exe " & savePath, 1
    Else
     Shell "explorer.exe " & dgg, 1
    End If
   End If
   '______________________________
   MsgBox "XONG"
ketthucc:
Set OutApp = Nothing
 Application.ScreenUpdating = True
 
End Sub

Sub TROnW2W_GuiMail_Gmail()
'DUng ThunderBird de gui
On Error Resume Next
Application.ScreenUpdating = False

     Dim NewGMail As CDO.Message
Dim rng As range
       Dim docSrc As Document
    Set docSrc = Application.ActiveDocument   ' CH?T NG? C?NH

    Dim sel As Selection
    Set sel = Application.Selection            ' L?Y SELECTION HI?N HÀNH
FolderPath = docSrc.Path & "\JPG\"
 SaveSetting "MyWord", "Startup", "duongdanAnhJPG", FolderPath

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


    
    For Each c In sel.Cells
        If c.rowIndex < minRow Then minRow = c.rowIndex
        If c.rowIndex > maxRow Then maxRow = c.rowIndex
    Next c

    If minRow = 1 Then
        MsgBox "Khong duoc chon dong so 1", vbCritical
        Exit Sub
    End If
    
        l_i_i_l_i_1_1_l_1_1_l_1 = GetSetting("liliiliiliiiliilli", "Gmail", "Usename")
l_i_i_l_i_1_1_l_1_1_1_l = GetSetting("liliiliiliiiliilli", "Gmail", "Pass")
                     Dim fso As Object
                Set fso = CreateObject("Scripting.FileSystemObject")
    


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

W2WordMail.Show 1

     bdmail = ""
     giangvtv = ""
 If KiemTra() = "f" Then
SaveSetting "MyWord", "StartupKT", "KTK", " "
giangvtv = "[MyWord.vn] "
bdmail = l_i_i_l_1_l_i_1_1_1_1_l("Phaafn meefm tieejn isch ") & "MyWord " & l_i_i_l_1_l_i_1_1_1_1_l("ddax dduwowjc ddawng kys quyeefn tasc giar soos 4229/2026/QTG do CUJC BARN QUYEEFN TASC GIAR chuwsng nhaajn, Kisch hoajt ddeer khoong cofn dofng chuwx nafy, Lieen heej: ") & "www.MyWord.vn " & Chr(10)
End If


If GetSetting("MyWord", "Startup", "BoQuaTronW") = "" Then
Exit Sub
End If

STTCotMail = GetSetting("MyWord", "Startup", "CotSTTMail")


                
                
templatePath = GetSetting("MyWord", "Startup", "DuongDanFileTron")
dgg = GetSetting("MyWord", "Startup", "DuongDanFolderKQ") & "\"
  
        

    Dim rowIndex As Long
    For rowIndex = minRow To maxRow

        Dim docNew As Document
        Set docNew = Documents.Open(templatePath, ReadOnly:=False)
subjectText = giangvtv & GetSetting("MyWord", "Startup", "TieuDeThuW2W")
Noidungthu = bdmail & GetSetting("MyWord", "Startup", "NoiDungMail")
        For i = 1 To colCount
            
            If InStr(1, LCase(headers(i)), "_qrcode]") Then
            ReplaceAllEverywhere docNew, headers(i), "[[[" & GetCellText(tbl.cell(rowIndex, i))
            SaveSetting "MyWord", "Startup", "TenAnhJPG", "[[[" & GetCellText(tbl.cell(rowIndex, i))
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
subjectText = giangvtv & Replace(subjectText, headers(i), cellText)
Noidungthu = bdmail & Replace(Noidungthu, headers(i), cellText)
cellText = Replace(cellText, Chr(13), "|NGATDONG|")


           ReplaceAllEverywhere docNew, headers(i), cellText
                    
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

'Doi ten tieu de

    
        Next i
        
        

        ' Luu file k?t qu?
        Dim tenFile As String
        
        CottenKQ = GetSetting("MyWord", "Startup", "CotTenFileKQ")
        
        If CottenKQ = "" Then
        tenFile = Replace(GetSetting("MyWord", "Startup", "TenFileTron"), ".docx", "") & " " & rowIndex
        Else
        tenFile = TaoTenFileAnToan(GetCellText(tbl.cell(rowIndex, CottenKQ)))
        End If
        
        If Len(GetSetting("MyWord", "Startup", "TenFileDInhkem")) > 1 Then
        tenFile = TaoTenFileAnToan(GetSetting("MyWord", "Startup", "TenFileDInhkem"))
        End If
        
        

        
        'tenFile = TaoTenFileAnToan(GetCellText(tbl.Cell(rowIndex, 1)))

        
        Dim savePath As String


        savePath = dgg & tenFile & ".docx"

         If GetSetting("MyWord", "Startup", "LuaChonKetQua") = "W" Then
        docNew.SaveAs2 savePath
        End If
        

        
        If GetSetting("MyWord", "Startup", "LuaChonKetQua") = "PDF" Then
        savePath = dgg & tenFile & ".pdf"
        docNew.SaveAs2 fileName:=savePath, FileFormat:=wdFormatPDF
        End If
        
        
        docNew.Close False

    
    '\\\\\\\\\\\\\\\\GUI BANG GMAIL

          toEmail = Trim(GetCellText(tbl.cell(rowIndex, STTCotMail)))
        If KiemtraEmail(toEmail) = False Then
        GoTo NextRow
        End If
        Email = toEmail
        
        ccEmail = ""
        If STTCotMail + 1 <= colCount And InStr(1, LCase(GetCellText(tbl.cell(rowIndex, STTCotMail + 1))), "mail") > 0 Then
        ccEmail = Trim(GetCellText(tbl.cell(rowIndex, STTCotMail + 1)))
        End If
       
       
       Set NewGMail = New CDO.Message

With NewGMail
.Configuration.Fields.item("http://schemas.microsoft.com/cdo/configuration/smtpusessl") = True
.Configuration.Fields.item("http://schemas.microsoft.com/cdo/configuration/smtpauthenticate") = 1
.Configuration.Fields.item("http://schemas.microsoft.com/cdo/configuration/smtpserver") = GetSetting("liliiliiliiiliilli", "Gmail", "SMTP")
.Configuration.Fields.item("http://schemas.microsoft.com/cdo/configuration/smtpserverport") = GetSetting("liliiliiliiiliilli", "Gmail", "Port")
.Configuration.Fields.item("http://schemas.microsoft.com/cdo/configuration/sendusing") = GetSetting("liliiliiliiiliilli", "Gmail", "Send")
.Configuration.Fields.item("http://schemas.microsoft.com/cdo/configuration/sendusername") = l_i_i_l_i_1_1_l_1_1_l_1
.Configuration.Fields.item _
("http://schemas.microsoft.com/cdo/configuration/sendpassword") = l_i_i_l_i_1_1_l_1_1_1_l
.Configuration.Fields.Update
End With
      

            
            'Gui mail
            With NewGMail
                .BodyPart.Charset = "utf-8"
                .From = l_i_i_l_i_1_1_l_1_1_l_1
                .To = Email
                .cc = ccEmail
 
                
                
      ' Dinh kem File
        .AddAttachment (savePath)
         If CoFile(GetSetting("MyWord", "Startup", "DInhkemChung")) = True Then
         .AddAttachment (GetSetting("MyWord", "Startup", "DInhkemChung"))
          End If

                .htmlBody = Noidungthu
                .Subject = subjectText
                .Send
                .Attachments.DeleteAll
                        
            End With
        



Set NewGMail = Nothing
    WaitSeconds 3
    
    '________________
    
    

    
    
NextRow:


Set rngDoc = Nothing
    Next rowIndex
    
Loi:
If Err.Number = -2147220973 Then
    MsgBox (("Khong co ket noi ") & "Internet, " & ("hoac") & " Port 25 bi chan, neu van co " & "Internet" & (" ban thu khai bao lai Gmail bang ") & "Port " & ("25; 465 hoac 587"))
Application.StatusBar = False
Shell "explorer ""https://myexcel.vn/huong-dan-khac-phuc-mot-so-loi-khi-gui-mail-hang-loat-bang-tien-ich-myexcel/"""
ElseIf Err.Number = -2147220975 Then
    MsgBox (("Thong tin dang nhap Email khong dung!!!!"))
    
Application.StatusBar = False
Shell "explorer ""https://myexcel.vn/huong-dan-khac-phuc-mot-so-loi-khi-gui-mail-hang-loat-bang-tien-ich-myexcel/"""
End If
 
 MsgBox "XONG"
ketthucc:
Set OutApp = Nothing
 Application.ScreenUpdating = True

End Sub

Function SoThu10(ByVal s As String) As String
'MyWord da duoc Chung nhan Quyen tac gia tai Cuc Ban Quyen tac gia
'Chung toi se thuc hien tat ca cac bien phap de bao ve quyen va loi ich chinh dang cua minh
'Cam on ban da doi xu cong bang
    X = Mid(s, 2, 1) + 7
    SoThu10 = Mid(s, 4, 1) & IIf(X >= 10, Left(X, 1), X)
End Function
