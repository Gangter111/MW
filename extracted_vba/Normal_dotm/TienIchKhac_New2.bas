Attribute VB_Name = "TienIchKhac_New2"



Sub TinhTongVungSelect(control As IRibbonControl)
    
    Dim kq As Double
    
    kq = SumSelectedCellsVN()
    
   ' MsgBox "SUM = " & Format(kq, "#,##0.00"), vbInformation
    txt = InputBox("SUM :", "Tinh tong", Format(kq, "#,##0.00"))
    
End Sub
Function SumSelectedCellsVN() As Double
    Dim c As cell
    Dim txt As String
    Dim total As Double
    Dim re As Object
    
    ' Regex ki?m tra chu?i b?t d?u và k?t thúc b?ng s?
    Set re = CreateObject("VBScript.RegExp")
    re.Pattern = "^\s*\d{1,3}(\.\d{3})*(,\d+)?\s*$"
    re.Global = False
    
    If Not Selection.Information(wdWithInTable) Then
        MsgBox "Hăy ch?n các ô trong b?ng", vbExclamation
        Exit Function
    End If
    
    For Each c In Selection.Cells
        
        txt = c.range.text
        
        ' b? kư t? cu?i c?a ô (Chr(13) & Chr(7))
        txt = Left(txt, Len(txt) - 2)
        txt = Trim(txt)
        
        If re.Test(txt) Then
            
            ' d?i d?nh d?ng VN -> d?ng VBA hi?u
            txt = Replace(txt, ".", "")
            txt = Replace(txt, ",", ".")
            
            total = total + CDbl(txt)
        
        End If
        
    Next
    
    SumSelectedCellsVN = total
    
End Function
Sub XoaDongThua_Select(control As IRibbonControl)

    Dim p As Paragraph
    Dim s As String
    Dim dem As Long
    
    If Selection.range.text = "" Then
        MsgBox "Chua chon vung xu ly!", vbExclamation
        Exit Sub
    End If
    
    If MsgBox("Xoa toan bo dong trong trong vung select?", vbYesNo + vbQuestion) = vbNo Then Exit Sub
    
    Application.ScreenUpdating = False
    
    For Each p In Selection.Paragraphs
    
        s = p.range.text
        
        'lo?i kư t? xu?ng ḍng
        s = Replace(s, vbCr, "")
        
        'lo?i tab
        s = Replace(s, vbTab, "")
        
        'lo?i kho?ng tr?ng
        s = Trim(s)
        
        If s = "" Then
            p.range.Delete
            dem = dem + 1
        End If
        
    Next
    
    Application.ScreenUpdating = True
    
    MsgBox "Da xoa " & dem & " ḍng thua", vbInformation

End Sub
Sub XoaDongNeuOTrongTrongVungChon(control As IRibbonControl)

    Dim c As cell
    Dim txt As String
    Dim rowsToDelete As Object
    Dim msg As String
    Dim i As Long
    
    If Not Selection.Information(wdWithInTable) Then
        MsgBox "Con tro khong nam trong bang."
        Exit Sub
    End If
    
    ' Dùng Dictionary d? tránh trùng ḍng
    Set rowsToDelete = CreateObject("Scripting.Dictionary")
    
    ' ?? Duy?t t?ng ô trong vùng ch?n
    For Each c In Selection.Cells
        
        txt = c.range.text
        txt = Left(txt, Len(txt) - 2)
       ' txt = Trim(txt)
        
        If txt = "" Or txt = " " Then
            If Not rowsToDelete.Exists(c.rowIndex) Then
                rowsToDelete.Add c.rowIndex, c.rowIndex
            End If
        End If
        
    Next c
    
    ' ? Không có ḍng nào
    If rowsToDelete.count = 0 Then
        MsgBox "Khong co dong nao can xoa."
        Exit Sub
    End If
    
    ' ?? Xác nh?n
    msg = "Co " & rowsToDelete.count & " dong se bi xoa. Ban co chac khong?"
    
    If MsgBox(msg, vbYesNo + vbQuestion, "Xac nhan") = vbNo Then Exit Sub
    
    ' ?? Xóa t? du?i lên
    Dim key As Variant
    Dim arr()
    
    arr = rowsToDelete.Keys
    
    For i = UBound(arr) To 0 Step -1
        Selection.Tables(1).Rows(arr(i)).Delete
    Next i
    


End Sub
Sub CanTrenNhanh(control As IRibbonControl)

    If Not Selection.Information(wdWithInTable) Then Exit Sub
    Selection.Cells.VerticalAlignment = wdCellAlignVerticalTop

End Sub
Sub CanGiuaNhanh(control As IRibbonControl)
    If Not Selection.Information(wdWithInTable) Then Exit Sub
    'Selection.ParagraphFormat.Alignment = wdAlignParagraphCenter
    Selection.Cells.VerticalAlignment = wdCellAlignVerticalCenter
End Sub
Sub CanDuoiNhanh(control As IRibbonControl)

    If Not Selection.Information(wdWithInTable) Then Exit Sub
    
    Selection.Cells.VerticalAlignment = wdCellAlignVerticalBottom

End Sub
Sub ThemPhanCachhangnghin(control As IRibbonControl)

    Dim c As cell
    Dim txt As String
    
    ' Ki?m tra có dang ch?n trong b?ng không
    If Selection.Information(wdWithInTable) = False Then
        MsgBox "Vui long dat con tro trong Bang du lieu"
        Exit Sub
    End If
    
    ' Duy?t CH? các ô dang du?c ch?n
    For Each c In Selection.Cells
        
        txt = c.range.text
        
        ' B? kư t? k?t thúc ô (Chr(13) + Chr(7))
        txt = Left(txt, Len(txt) - 2)
        
        txt = ProcessNumber(txt)
        
        c.range.text = txt
        
    Next c

End Sub


Function ProcessNumber(txt As String) As String

    Dim i As Long
    Dim numStr As String
    Dim result As String
    
    i = 1
    
    Do While i <= Len(txt)
    
        If Mid(txt, i, 1) Like "[0-9]" Then
        
            numStr = ""
            
            Do While i <= Len(txt) And Mid(txt, i, 1) Like "[0-9]"
                numStr = numStr & Mid(txt, i, 1)
                i = i + 1
            Loop
            
            result = result & AddDot(numStr)
        
        Else
        
            result = result & Mid(txt, i, 1)
            i = i + 1
        
        End If
        
    Loop
    
    ProcessNumber = result

End Function


Function AddDot(s As String) As String

    Dim i As Long
    Dim cnt As Long
    Dim out As String
    
    For i = Len(s) To 1 Step -1
    
        out = Mid(s, i, 1) & out
        cnt = cnt + 1
        
        If cnt = 3 And i > 1 Then
            out = "." & out
            cnt = 0
        End If
        
    Next i
    
    AddDot = out

End Function
Function ChonNhieuPDF() As Collection
    Dim fd As FileDialog
    Dim f As Variant
    Dim col As New Collection
    
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    
    With fd
        .Title = "Chon cac File PDF"
        .Filters.Clear
        .Filters.Add "PDF Files", "*.pdf"
        .AllowMultiSelect = True
        .InitialFileName = ActiveDocument.Path & "\"
        
        If .Show = -1 Then
            For Each f In .SelectedItems
                col.Add f
            Next
        End If
    End With
    
    Set ChonNhieuPDF = col
End Function
Sub GhepPDF_BangPDF24(control As IRibbonControl)

    Dim files As Collection
    Dim f As Variant
    Dim cmd As String
    Dim outputFile As String
    Dim pdf24Path As String
    
    ' Đu?ng d?n PDF24
    pdf24Path = """C:\Program Files\PDF24\pdf24-DocTool.exe"""
    
    If Dir("C:\Program Files\PDF24\pdf24-DocTool.exe") = "" Then
    pdf24Path = """C:\Program Files (x86)\PDF24\pdf24-DocTool.exe"""
    End If
    
    
    ' Ch?n file
    Set files = ChonNhieuPDF()
    
    If files.count = 0 Then
        'MsgBox "Ban chua chon File Nao!"
        Exit Sub
    End If
    
    ' File output
    outputFile = "C:\GhepPDF.pdf"
    
    ' T?o chu?i input
    cmd = pdf24Path & " -joinFiles "
    
    For Each f In files
        cmd = cmd & """" & f & """ "
    Next
    
  '  cmd = cmd & " -outputFile """ & outputFile & """"
    
    ' Debug ki?m tra l?nh
   ' Debug.Print cmd
    
    ' Ch?y l?nh
    Shell cmd, vbNormalFocus
    
End Sub
Sub LoaiDauTVnh(control As IRibbonControl)

    Dim r As range
    Dim originalText As String
    Dim newText As String
    
    If Selection.range.Start = Selection.range.End Then
        MsgBox "Boi den vung can loai dau!"
        Exit Sub
    End If
    
    
    Set r = Selection.range.Duplicate
    originalText = r.text
    
    ' N?u ch?n tr?n ô b?ng th́ b? end-cell marker
    If Right(originalText, 2) = Chr(13) & Chr(7) Then
        originalText = Left(originalText, Len(originalText) - 2)
    End If
    
    If Trim(originalText) <> "" Then
        newText = LoaiDau(originalText)
        r.text = newText
    End If
    

    
    MsgBox "xong!"
    
End Sub

Sub AnNhieuDongTrongBang(control As IRibbonControl)

    Dim tbl As Table
    Dim cel As cell
    Dim dict As Object
    Dim rowIndex As Long
    
    ' Ki?m tra có dang ? trong b?ng không
    If Not Selection.Information(wdWithInTable) Then
        MsgBox "Vui ḷng ch?n ô trong b?ng!"
        Exit Sub
    End If
    
    Set tbl = Selection.Tables(1)
    
    ' Dùng Dictionary d? tránh ?n trùng ḍng
    Set dict = CreateObject("Scripting.Dictionary")
    
    ' L?y t?t c? các ḍng có ô du?c ch?n
    For Each cel In Selection.Cells
        rowIndex = cel.rowIndex
        If Not dict.Exists(rowIndex) Then
            dict.Add rowIndex, rowIndex
        End If
    Next cel
    
    ' ?n t?ng ḍng (duy?t ngu?c d? an toàn)
    Dim i As Long
    For i = dict.count - 1 To 0 Step -1
        tbl.Rows(dict.Items()(i)).range.Font.Hidden = True
    Next i

End Sub
Sub HienNhieuDong(control As IRibbonControl)

    Dim cel As cell
    Dim dict As Object
    Dim tbl As Table
    Dim rowIndex As Long
    
    If Not Selection.Information(wdWithInTable) Then Exit Sub
    
    Set tbl = Selection.Tables(1)
    Set dict = CreateObject("Scripting.Dictionary")
    
    For Each cel In Selection.Cells
        rowIndex = cel.rowIndex
        If Not dict.Exists(rowIndex) Then
            dict.Add rowIndex, rowIndex
        End If
    Next cel
    
    Dim i As Long
    For i = dict.count - 1 To 0 Step -1
        tbl.Rows(dict.Items()(i)).range.Font.Hidden = False
    Next i

End Sub
Sub HienThiToanBoNoiDungBang(control As IRibbonControl)
    Dim tbl As Table
    
    If Not Selection.Information(wdWithInTable) Then Exit Sub
    
    Set tbl = Selection.Tables(1)
    
    tbl.range.Font.Hidden = False
End Sub
Sub SendToPowerPoint(control As IRibbonControl)

    Dim pptApp As Object
    Dim pptPres As Object
    Dim slide As Object
    Dim Doc As Document
    Dim para As Paragraph
    Dim slideIndex As Long
    Dim contentRange As Object
    
    Set Doc = ActiveDocument
    
    ' M? PowerPoint
    On Error Resume Next
    Set pptApp = GetObject(, "PowerPoint.Application")
    If pptApp Is Nothing Then
        Set pptApp = CreateObject("PowerPoint.Application")
    End If
    On Error GoTo 0
    
    pptApp.Visible = True
    Set pptPres = pptApp.Presentations.Add
    
    slideIndex = 1
    
    For Each para In Doc.Paragraphs
    
    Dim paraText As String
    paraText = CleanText(para.range.text)
    
    ' ===== N?u ch?a ||| ? b?t k? dâu ? t?o slide m?i =====
    If InStr(1, paraText, "\\\\", vbTextCompare) > 0 Then
        
        ' Xóa toàn b? ||| trong do?n
        paraText = Replace(paraText, "\\\\", "")
        paraText = Trim(paraText)
        
        Set slide = pptPres.Slides.Add(slideIndex, 2) ' Title + Content
        slide.Shapes(1).TextFrame.TextRange.text = paraText
        
        slide.Shapes(2).TextFrame.TextRange.ParagraphFormat.Bullet.Visible = False
        
        slideIndex = slideIndex + 1
        
    Else
        
        Select Case para.OutlineLevel
            
            ' ===== OutlineLevel1 ? Slide m?i =====
            Case wdOutlineLevel1
                
                'Set slide = pptPres.Slides.Add(slideIndex, 2)
               ' slide.Shapes(1).TextFrame.TextRange.Text = paraText
                'slide.Shapes(2).TextFrame.TextRange.ParagraphFormat.Bullet.Visible = False
                
               ' slideIndex = slideIndex + 1
            
            ' ===== BodyText ? N?i dung =====
            Case wdOutlineLevelBodyText
                
                If Not slide Is Nothing Then
                    
                    Set contentRange = slide.Shapes(2).TextFrame.TextRange
                    
                    Dim lineCount As Long
                    If Trim(contentRange.text) = "" Then
                        lineCount = 0
                    Else
                        lineCount = UBound(Split(contentRange.text, vbCrLf)) + 1
                    End If
                    
                    If lineCount < 30 Then
                        
                        If Trim(contentRange.text) = "" Then
                            contentRange.text = paraText
                        Else
                            contentRange.text = contentRange.text & vbCrLf & paraText
                        End If
                        
                        contentRange.ParagraphFormat.Bullet.Visible = False
                        contentRange.ParagraphFormat.Alignment = 4 ' Justify
                        contentRange.ParagraphFormat.SpaceWithin = 1
                        
                    End If
                    
                End If
                
        End Select
        
    End If
    
Next para


End Sub
Sub DANHDAUTIEUDE(control As IRibbonControl)
    Dim p As Paragraph
    Dim rng As range
    Dim txt As String
    
    ' Xác d?nh do?n ch?a con tr?
    Set p = Selection.Paragraphs(1)
    
    ' L?y n?i dung do?n (không g?m kư t? xu?ng ḍng cu?i)
    Set rng = p.range
    rng.End = rng.End - 1
    
    txt = rng.text
    
    ' N?u chua có \\\ ? cu?i th́ m?i thêm
    If Right(txt, 3) <> "\\\\" Then
        rng.InsertAfter "\\\\"
    End If

End Sub

Sub ThayNhieuTK(control As IRibbonControl)

    Dim docNguon As Document
    Dim tbl As Table
    Dim arrFind() As String
    Dim arrReplace() As String
    Dim i As Long, n As Long
    Dim filePath As String
    Dim fd As FileDialog
    Dim rng As range
    
    ' ==== Chon file chua bang tu khoa ====
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    
    With fd
        .Title = l_i_i_l_1_l_i_1_1_1_1_l("Ch?n file Word ch?a b?ng t? khóa")
        .Filters.Clear
        .Filters.Add "Word Files", "*.doc; *.docx"
        If .Show <> -1 Then Exit Sub
        filePath = .SelectedItems(1)
    End With
    
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    
    Set docNguon = Documents.Open(filePath, ReadOnly:=True)
    
    If docNguon.Tables.count = 0 Then
        MsgBox l_i_i_l_1_l_i_1_1_1_1_l("File không có b?ng!"), vbExclamation
        docNguon.Close False
        GoTo KetThuc
    End If
    
    Set tbl = docNguon.Tables(1)
    
    If tbl.Columns.count < 2 Then
        MsgBox l_i_i_l_1_l_i_1_1_1_1_l("B?ng ph?i có ít nh?t 2 c?t!"), vbExclamation
        docNguon.Close False
        GoTo KetThuc
    End If
    
    ' ==== Dua vao mang (rat nhanh) ====
    n = tbl.Rows.count
    ReDim arrFind(1 To n)
    ReDim arrReplace(1 To n)
    
    For i = 1 To n
        arrFind(i) = CleanCellText_N2(tbl.cell(i, 1).range.text)
        arrReplace(i) = CleanCellText_N2(tbl.cell(i, 2).range.text)
    Next i
    
    docNguon.Close False
    
    Set rng = ActiveDocument.Content
    
    ' ==== ReplaceAll cuc nhanh ====
    For i = 1 To n
        
        If Len(arrFind(i)) > 0 And arrFind(i) <> " " Then
            
            With rng.Find
                .ClearFormatting
                .Replacement.ClearFormatting
                .text = arrFind(i)
                .Replacement.text = arrReplace(i)
                .Forward = True
                .Wrap = wdFindContinue
                .Format = False
                .MatchCase = False
                .MatchWholeWord = False
                .MatchWildcards = True
                .Execute Replace:=wdReplaceAll
            End With
            
        End If
        
    Next i
    
KetThuc:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    
    MsgBox l_i_i_l_1_l_i_1_1_1_1_l("Đă hoàn thành thay th?!"), vbInformation

End Sub


Private Function CleanCellText_N2(txt As String) As String
    CleanCellText_N2 = Trim(Replace(txt, Chr(13) & Chr(7), ""))
End Function

Private Function CleanText(strText As String) As String
    CleanText = Trim(Replace(strText, vbCr, ""))
End Function
