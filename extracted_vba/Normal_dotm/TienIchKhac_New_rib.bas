Attribute VB_Name = "TienIchKhac_New_rib"


Sub DongBoChieuCao(control As IRibbonControl)
    Dim r As row
    Dim h As Single
    
    If Not Selection.Information(wdWithInTable) Then
        MsgBox "Con tro khong nam trong Bang."
        Exit Sub
    End If
    
    ' L?y chi?u cao c?a ḍng d?u tiên trong vùng ch?n
    h = Selection.Rows(1).Height
    
    ' Áp d?ng cho các ḍng du?c ch?n
    For Each r In Selection.Rows
        r.HeightRule = wdRowHeightExactly
        r.Height = h
    Next r

End Sub

Sub AnNoiDungDangChon(control As IRibbonControl)
    If Selection.range.text = "" Then
        MsgBox "B?n chua ch?n n?i dung.", vbExclamation
        Exit Sub
    End If
    
    Selection.range.Font.Hidden = True
End Sub
Sub HienNoiDungDangChon(control As IRibbonControl)
    If Selection.range.text = "" Then
        MsgBox "B?n chua ch?n n?i dung.", vbExclamation
        Exit Sub
    End If
    
    Selection.range.Font.Hidden = False
End Sub
Sub UocTinhThoiGianDoc(control As IRibbonControl)

     Dim rng As range
    Dim wordCount As Long
    Dim readingSpeed As Double
    Dim totalMinutes As Double
    Dim minutesPart As Long
    Dim secondsPart As Long
    Dim userInput As String
    

    
  If Selection.Information(wdWithInTable) Then
     If Selection.Cells.count > 1 Then
     MsgBox "Ban chi duoc Select 1 ô"
     Exit Sub
     End If
    
    ' Đ?m s? t? c?a vùng dang select
    selectedWordCount = Selection.range.ComputeStatistics(wdStatisticWords)
    
    If selectedWordCount > 2 Then
        
        ' N?u >10 t? ? ch? d?m vùng select
        Set rng = Selection.range.Duplicate
        
    Else
        
        ' N?u =10 t? ? d?m toàn b? n?i dung c?a ô
        Set cellRng = Selection.Cells(1).range.Duplicate
        
        ' B? kư t? End of Cell (Chr(7))
        cellRng.End = cellRng.End - 1
        
        Set rng = cellRng
        
    End If
        
    Else ' Không ph?i b?ng ? x? lư b́nh thu?ng
            If Selection.range.text = "" Then
            MsgBox "Ban chua Select vung can Uoc tinh Thoi gian.", vbExclamation
           Exit Sub
           End If
        Set rng = Selection.range
    End If
    
    
    
    
    ' Đ?m dúng nhu Word Count
    wordCount = rng.ComputeStatistics(wdStatisticWords)
    
    tdd = GetSetting("MyWord", "Startup", "tocdodoc")
    If Len(tdd) = 0 Or tdd = 0 Or tdd = "0" Then
    SaveSetting "MyWord", "Startup", "tocdodoc", 230
    tdd = 230
    End If
    
    userInput = tdd
    

    
    readingSpeed = Val(userInput)
    
    totalMinutes = wordCount / readingSpeed
    minutesPart = Int(totalMinutes)
    secondsPart = Round((totalMinutes - minutesPart) * 60, 0)
    
    SaveSetting "MyWord", "Startup", "minutesPart", minutesPart
    SaveSetting "MyWord", "Startup", "secondsPart", secondsPart
    
    ThoiGianDoc.Show
    
   

End Sub

Sub TexttoViber(control As IRibbonControl)

    Dim rngSource As range
    Dim rngCopy As range
    Dim Doc As Document
    
    If Trim(Selection.range.text) = "" Then
        MsgBox "B?n chua bôi ch?n n?i dung.", vbExclamation
        Exit Sub
    End If
    
    Application.ScreenUpdating = False
    
    Set Doc = ActiveDocument
    Set rngSource = Selection.range
    
    ' Copy n?i dung g?c
    rngSource.Copy
    
    ' Di chuy?n xu?ng cu?i tài li?u
    Set rngCopy = Doc.range(Doc.Content.End - 1, Doc.Content.End - 1)
    rngCopy.InsertAfter vbCrLf
    rngCopy.Collapse wdCollapseEnd
    
    ' Dán n?i dung
    rngCopy.Paste
    
    ' L?y l?i dúng vùng v?a dán
    Set rngCopy = Doc.range(rngCopy.Start, Doc.Content.End - 1)
    
    ' X? lư trên b?n copy
    WrapFormat rngCopy, True, True, False, "_*", "*_"
    WrapFormat rngCopy, True, False, False, "*", "*"
    WrapFormat rngCopy, False, True, False, "_", "_"
    WrapFormat rngCopy, False, False, True, "~", "~"
    
    Application.ScreenUpdating = True

End Sub


Sub WrapFormat(baseRng As range, isBold As Variant, isItalic As Variant, isStrike As Variant, prefix As String, suffix As String)

    Dim r As range
    Set r = baseRng.Duplicate

    With r.Find
        .ClearFormatting
        .text = ""
        .Replacement.text = ""
        .Forward = True
        .Wrap = wdFindStop
        .Format = True
        
        If Not IsMissing(isBold) Then .Font.Bold = isBold
        If Not IsMissing(isItalic) Then .Font.Italic = isItalic
        If Not IsMissing(isStrike) Then .Font.StrikeThrough = isStrike
    End With

    Do While r.Find.Execute
        
        Dim tmp As range
        Set tmp = r.Duplicate
        
        If Left(tmp.text, Len(prefix)) <> prefix And Right(tmp.text, Len(suffix)) <> suffix Then
            
            tmp.InsertBefore prefix
            tmp.Collapse wdCollapseEnd
            tmp.InsertAfter suffix
            
        End If
        
        r.Collapse wdCollapseEnd
        
    Loop

End Sub


Sub ChenCheckBox(control As IRibbonControl)

    Dim cc As ContentControl
    
    Set cc = Selection.range.ContentControls.Add(wdContentControlCheckBox)
    
    With cc
        .Title = ""
        .Tag = "MyWord.vn"
    End With

End Sub

Sub ChenTruongNgay(control As IRibbonControl)

    Dim cc As ContentControl
    
    Set cc = Selection.range.ContentControls.Add(wdContentControlDate)
    
    With cc
        .Title = ""
        .Tag = "MyWord"
        .DateDisplayFormat = "dd/MM/yyyy"
    End With

End Sub

Sub TaoDanhSachComBobox(control As IRibbonControl)

    Dim tbl As Table
    Dim colIndex As Long
    Dim i As Long
    Dim cellText As String
    
    Dim dict As Object
    Set dict = CreateObject("Scripting.Dictionary")
    
    Dim cc As ContentControl
    
    '===== Ki?m tra có dang select trong b?ng không =====
    If Selection.Information(wdWithInTable) = False Then Exit Sub
    
    Set tbl = Selection.Tables(1)
    
    '===== Xác d?nh c?t dang select =====
    colIndex = Selection.Cells(1).ColumnIndex
    
    '===== L?y d? li?u trong c?t =====
    For i = 1 To tbl.Rows.count
        
        cellText = tbl.cell(i, colIndex).range.text
        cellText = Replace(cellText, Chr(13) & Chr(7), "")
        cellText = Trim(cellText)
        
        If Len(cellText) > 0 Then
            If Not dict.Exists(cellText) Then
                dict.Add cellText, ""
            End If
        End If
        
    Next i
    
    '===== Xóa n?i dung ô d?u tiên =====
    tbl.cell(1, colIndex).range.text = ""
    
    '===== Chèn ComboBox Content Control =====
    Set cc = tbl.cell(1, colIndex).range.ContentControls.Add(wdContentControlComboBox)
    
    '===== Đ? danh sách vào ComboBox =====
    For i = 0 To dict.count - 1
        cc.DropdownListEntries.Add dict.Keys()(i)
    Next i

End Sub
Sub InCHAN1(control As IRibbonControl)
SaveSetting "MyWord", "Startup", "PDFF24", "N"
SaveSetting "MyWord", "Startup", "Chan_Le", "Chan"
Call InChung
End Sub
Sub InLE1(control As IRibbonControl)
SaveSetting "MyWord", "Startup", "PDFF24", "N"
SaveSetting "MyWord", "Startup", "Chan_Le", "Le"
Call InChung
End Sub
Sub InCHAN124(control As IRibbonControl)
SaveSetting "MyWord", "Startup", "PDFF24", "Y"
SaveSetting "MyWord", "Startup", "Chan_Le", "Chan"
Call InChung
End Sub
Sub InLE124(control As IRibbonControl)
SaveSetting "MyWord", "Startup", "PDFF24", "Y"
SaveSetting "MyWord", "Startup", "Chan_Le", "Le"
Call InChung
End Sub

Sub InChung()
On Error Resume Next
    Dim Doc As Document
    Dim inputText As String
    Dim arr As Variant
    Dim tuTrang As Long
    Dim denTrang As Long
    Dim totalPages As Long
    Dim i As Long
    Dim strPages As String
chanle = GetSetting("MyWord", "Startup", "Chan_Le")
mayin = GetSetting("MyWord", "Startup", "PDFF24")
    Set Doc = ActiveDocument
    
    ' Đ?m t?ng s? trang
    totalPages = Doc.ComputeStatistics(wdStatisticPages)
    
    inputText = InputBox("Nhap Tu trang Den trang (vd: 1-10)" & vbCrLf & _
                         "Chi in trang chan", _
                         "Chon trang in", _
                         "1-" & totalPages)
    
    If inputText = "" Then Exit Sub
    
    If InStr(inputText, "-") = 0 Then
        MsgBox "Sai dinh dang, vi du: 1-10"
        Exit Sub
    End If
    
    arr = Split(inputText, "-")
    
    If Not IsNumeric(arr(0)) Or Not IsNumeric(arr(1)) Then
        MsgBox "Trang phai la so!"
        Exit Sub
    End If
    
    tuTrang = CLng(arr(0))
    denTrang = CLng(arr(1))
    
    If tuTrang < 1 Or denTrang > totalPages Or tuTrang > denTrang Then
        MsgBox "Khoang trang khong hop le!"
        Exit Sub
    End If

    ' N?u b?t d?u là s? l? th́ chuy?n sang trang ch?n k? ti?p
    
    If chanle = "Le" Then
    If tuTrang Mod 2 = 0 Then tuTrang = tuTrang + 1
    Else
    If tuTrang Mod 2 = 1 Then tuTrang = tuTrang + 1
    End If
    

    ' T?o danh sách trang ch?n
    
    For i = tuTrang To denTrang Step 2
        strPages = strPages & i & ","
    Next i

    If strPages = "" Then
        
        Exit Sub
    End If

    strPages = Left(strPages, Len(strPages) - 1)

    ' In
    oldPrinter = Application.ActivePrinter
    
   If mayin = "N" Then
   Application.ActivePrinter = oldPrinter
    Doc.PrintOut _
        range:=wdPrintRangeOfPages, _
        Pages:=strPages
    Else
    Application.ActivePrinter = "PDF24"
    Doc.PrintOut _
    range:=wdPrintRangeOfPages, _
    Pages:=strPages
    'Application.ActivePrinter = oldPrinter
    End If
    
Application.ActivePrinter = oldPrinter
End Sub

Sub In2Trang_TheoChieuNgang(control As IRibbonControl)
SaveSetting "MyWord", "Startup", "PDFF24", "N"
Call In2Ngang
End Sub
Sub In2Trang_TheoChieuNgang24(control As IRibbonControl)
SaveSetting "MyWord", "Startup", "PDFF24", "Y"
Call In2Ngang
End Sub


Sub In2Ngang()
On Error Resume Next
    Dim Doc As Document
    Dim inputText As String
    Dim arr As Variant
    Dim tuTrang As Long
    Dim denTrang As Long
    Dim totalPages As Long
    
    Set Doc = ActiveDocument
  mayin = GetSetting("MyWord", "Startup", "PDFF24")
    ' Đ?m t?ng s? trang
    totalPages = Doc.ComputeStatistics(wdStatisticPages)
    
    ' InputBox m?c d?nh 1-totalPages
    inputText = InputBox("Nhap Tu trang Den trang (vd: 1-5)" & vbCrLf & _
                         "Mac dinh: in toàn bo", _
                         "Chon trang in", _
                         "1-" & totalPages)
    
    If inputText = "" Then Exit Sub
    
    ' Ki?m tra d?nh d?ng
    If InStr(inputText, "-") = 0 Then
        MsgBox "Sai dinh dang, vi du dung: 1-5"
        Exit Sub
    End If
    
    arr = Split(inputText, "-")
    
    If UBound(arr) <> 1 Then
         MsgBox "Sai dinh dang, vi du dung: 1-5"
        Exit Sub
    End If
    
    If Not IsNumeric(arr(0)) Or Not IsNumeric(arr(1)) Then
        MsgBox "Trang phai la so!"
        Exit Sub
    End If
    
    tuTrang = CLng(arr(0))
    denTrang = CLng(arr(1))
    
    If tuTrang < 1 Or denTrang > totalPages Or tuTrang > denTrang Then
        MsgBox "Khong hop le!"
        Exit Sub
    End If
    
    ' In 2 trang / 1 t?
            oldPrinter = Application.ActivePrinter
    
   If mayin = "N" Then
   Application.ActivePrinter = oldPrinter
    Doc.PrintOut _
        Copies:=1, _
        range:=wdPrintRangeOfPages, _
        Pages:=tuTrang & "-" & denTrang, _
        PrintZoomColumn:=2, _
        PrintZoomRow:=1
        Else
        Application.ActivePrinter = "PDF24"
    Doc.PrintOut _
        Copies:=1, _
        range:=wdPrintRangeOfPages, _
        Pages:=tuTrang & "-" & denTrang, _
        PrintZoomColumn:=2, _
        PrintZoomRow:=1
        
        End If
        
Application.ActivePrinter = oldPrinter
End Sub
Sub In2Trang_TheoChieuDoc(control As IRibbonControl)
SaveSetting "MyWord", "Startup", "PDFF24", "N"
Call In2Doc
End Sub
Sub In2Trang_TheoChieuDoc24(control As IRibbonControl)
SaveSetting "MyWord", "Startup", "PDFF24", "Y"
Call In2Doc
End Sub
Sub WordToPDF_MultiFiles(control As IRibbonControl)

    Dim fd As FileDialog
    Dim fso As Object
    Dim f As Variant

    Dim BaseFolder As String
    Dim OutFolder As String
    Dim FolderName As String
    Dim PdfName As String

    Dim Doc As Document

    Set fd = Application.FileDialog(msoFileDialogFilePicker)

    With fd
        .Title = "Chon cac File Word can chuyen PDF"
        .AllowMultiSelect = True

        .Filters.Clear
        .Filters.Add "Word Files", "*.doc;*.docx;*.docm"

        If .Show <> -1 Then Exit Sub
        If .SelectedItems.count = 0 Then Exit Sub

        Set fso = CreateObject("Scripting.FileSystemObject")

        BaseFolder = fso.GetParentFolderName(.SelectedItems(1))

        FolderName = Format(Now, "mmddyyhhnnss")
        OutFolder = BaseFolder & "\" & FolderName

        If Not fso.FolderExists(OutFolder) Then
            fso.CreateFolder OutFolder
        End If

        For Each f In .SelectedItems

            Set Doc = Documents.Open( _
                fileName:=CStr(f), _
                ReadOnly:=True, _
                AddToRecentFiles:=False, _
                Visible:=False)

            PdfName = OutFolder & "\" & _
                      fso.GetBaseName(CStr(f)) & ".pdf"

            Doc.ExportAsFixedFormat _
                OutputFileName:=PdfName, _
                ExportFormat:=wdExportFormatPDF

            Doc.Close SaveChanges:=False

        Next f

    End With

    CreateObject("WScript.Shell").Run _
        "explorer.exe """ & OutFolder & """", 1, False

    MsgBox "Da chuyen " & fd.SelectedItems.count & _
           " file sang PDF.", vbInformation

End Sub
Sub XuatPDFTrangHienTai(control As IRibbonControl)
On Error Resume Next
     Dim Doc As Document
    Dim inputText As String
    Dim arr As Variant
    Dim tuTrang As Long
    Dim denTrang As Long
    Dim totalPages As Long
    
    Set Doc = ActiveDocument
 mayin = GetSetting("MyWord", "Startup", "PDFF24")
    ' Đ?m t?ng s? trang
    totalPages = Doc.ComputeStatistics(wdStatisticPages)
    
    ' InputBox m?c d?nh 1-totalPages
    inputText = InputBox("Nhap Tu trang Den trang (vd: 1-5)" & vbCrLf & _
                         "Mac dinh: in toàn bo", _
                         "Chon trang in", _
                         "1-" & totalPages)
    
    If inputText = "" Then Exit Sub
    
    ' Ki?m tra d?nh d?ng
    If InStr(inputText, "-") = 0 Then
        MsgBox "Sai dinh dang, vi du dung: 1-5"
        Exit Sub
    End If
    
    arr = Split(inputText, "-")
    
    If UBound(arr) <> 1 Then
         MsgBox "Sai dinh dang, vi du dung: 1-5"
        Exit Sub
    End If
    
    If Not IsNumeric(arr(0)) Or Not IsNumeric(arr(1)) Then
        MsgBox "Trang phai la so!"
        Exit Sub
    End If
    
    tuTrang = CLng(arr(0))
    denTrang = CLng(arr(1))
    
    If tuTrang < 1 Or denTrang > totalPages Or tuTrang > denTrang Then
        MsgBox "Khong hop le!"
        Exit Sub
    End If
    
    ' In 2 trang / 1 t?
    
            oldPrinter = Application.ActivePrinter
    

         Application.ActivePrinter = "PDF"
    Doc.PrintOut _
        Copies:=1, _
        range:=wdPrintRangeOfPages, _
        Pages:=tuTrang & "-" & denTrang

 Application.ActivePrinter = oldPrinter
End Sub
Sub PDF_To_Word_MultiFiles(control As IRibbonControl)

    Dim fd As FileDialog
    Dim pdfFile As Variant
    Dim fso As Object

    Dim OutFolder As String
    Dim BasePath As String

    Dim DocPDF As Document
    Dim NewName As String
    Dim i As Long

    Set fd = Application.FileDialog(msoFileDialogFilePicker)

    With fd
        .Title = "Chon cac File PDF can chuyen sang Word (tinh nang nay chi chuyen duoc File PDF don gian tren Office 2016 tro len)"
        .AllowMultiSelect = True
        .Filters.Clear
        .Filters.Add "PDF Files", "*.pdf"

        If .Show <> -1 Then Exit Sub

        If .SelectedItems.count = 0 Then Exit Sub

        Set fso = CreateObject("Scripting.FileSystemObject")

        BasePath = fso.GetParentFolderName(.SelectedItems(1))

        OutFolder = BasePath & "\" & Format(Now, "mmddyyhhnnss")

        If Not fso.FolderExists(OutFolder) Then
            fso.CreateFolder OutFolder
        End If

        Application.ScreenUpdating = False
        Application.DisplayAlerts = wdAlertsNone

        For Each pdfFile In .SelectedItems

            On Error Resume Next

            Set DocPDF = Documents.Open( _
                            fileName:=CStr(pdfFile), _
                            ConfirmConversions:=False, _
                            ReadOnly:=True, _
                            AddToRecentFiles:=False, _
                            Visible:=False)

            If Err.Number = 0 Then

                NewName = fso.GetBaseName(CStr(pdfFile))

                DocPDF.SaveAs2 _
                    fileName:=OutFolder & "\" & NewName & ".docx", _
                    FileFormat:=wdFormatXMLDocument

                DocPDF.Close SaveChanges:=False

            End If

            Err.Clear
            On Error GoTo 0

        Next pdfFile

        Application.DisplayAlerts = wdAlertsAll
        Application.ScreenUpdating = True

        Shell "explorer.exe """ & OutFolder & """", vbNormalFocus

        MsgBox "Ok.", vbInformation

    End With

End Sub


Sub In2Doc()
On Error Resume Next
     Dim Doc As Document
    Dim inputText As String
    Dim arr As Variant
    Dim tuTrang As Long
    Dim denTrang As Long
    Dim totalPages As Long
    
    Set Doc = ActiveDocument
 mayin = GetSetting("MyWord", "Startup", "PDFF24")
    ' Đ?m t?ng s? trang
    totalPages = Doc.ComputeStatistics(wdStatisticPages)
    
    ' InputBox m?c d?nh 1-totalPages
    inputText = InputBox("Nhap Tu trang Den trang (vd: 1-5)" & vbCrLf & _
                         "Mac dinh: in toàn bo", _
                         "Chon trang in", _
                         "1-" & totalPages)
    
    If inputText = "" Then Exit Sub
    
    ' Ki?m tra d?nh d?ng
    If InStr(inputText, "-") = 0 Then
        MsgBox "Sai dinh dang, vi du dung: 1-5"
        Exit Sub
    End If
    
    arr = Split(inputText, "-")
    
    If UBound(arr) <> 1 Then
         MsgBox "Sai dinh dang, vi du dung: 1-5"
        Exit Sub
    End If
    
    If Not IsNumeric(arr(0)) Or Not IsNumeric(arr(1)) Then
        MsgBox "Trang phai la so!"
        Exit Sub
    End If
    
    tuTrang = CLng(arr(0))
    denTrang = CLng(arr(1))
    
    If tuTrang < 1 Or denTrang > totalPages Or tuTrang > denTrang Then
        MsgBox "Khong hop le!"
        Exit Sub
    End If
    
    ' In 2 trang / 1 t?
    
            oldPrinter = Application.ActivePrinter
    
      If mayin = "N" Then
   Application.ActivePrinter = oldPrinter
    Doc.PrintOut _
        Copies:=1, _
        range:=wdPrintRangeOfPages, _
        Pages:=tuTrang & "-" & denTrang, _
        PrintZoomColumn:=1, _
        PrintZoomRow:=2
        Else
         Application.ActivePrinter = "PDF24"
    Doc.PrintOut _
        Copies:=1, _
        range:=wdPrintRangeOfPages, _
        Pages:=tuTrang & "-" & denTrang, _
        PrintZoomColumn:=1, _
        PrintZoomRow:=2
        End If
 Application.ActivePrinter = oldPrinter
End Sub
Sub In4Trang_TheoChieuNgang(control As IRibbonControl)
SaveSetting "MyWord", "Startup", "PDFF24", "N"
Call In4TrangNgang

End Sub
Sub In4Trang_TheoChieuNgang24(control As IRibbonControl)
SaveSetting "MyWord", "Startup", "PDFF24", "Y"
Call In4TrangNgang

End Sub

Sub In4TrangNgang()
On Error Resume Next
    Dim Doc As Document
    Dim inputText As String
    Dim arr As Variant
    Dim tuTrang As Long
    Dim denTrang As Long
    Dim totalPages As Long
    
    Set Doc = ActiveDocument
    
    ' Đ?m t?ng s? trang
    totalPages = Doc.ComputeStatistics(wdStatisticPages)
    mayin = GetSetting("MyWord", "Startup", "PDFF24")
    ' InputBox m?c d?nh 1-totalPages
    inputText = InputBox("Nhap Tu trang Den trang (vd: 1-5)" & vbCrLf & _
                         "Mac dinh: in toàn bo", _
                         "Chon trang in", _
                         "1-" & totalPages)
    
    If inputText = "" Then Exit Sub
    
    ' Ki?m tra d?nh d?ng
    If InStr(inputText, "-") = 0 Then
        MsgBox "Sai dinh dang, vi du dung: 1-5"
        Exit Sub
    End If
    
    arr = Split(inputText, "-")
    
    If UBound(arr) <> 1 Then
         MsgBox "Sai dinh dang, vi du dung: 1-5"
        Exit Sub
    End If
    
    If Not IsNumeric(arr(0)) Or Not IsNumeric(arr(1)) Then
        MsgBox "Trang phai la so!"
        Exit Sub
    End If
    
    tuTrang = CLng(arr(0))
    denTrang = CLng(arr(1))
    
    If tuTrang < 1 Or denTrang > totalPages Or tuTrang > denTrang Then
        MsgBox "Khong hop le!"
        Exit Sub
    End If
    
    ' In 2 trang / 1 t?
            oldPrinter = Application.ActivePrinter
    
      If mayin = "N" Then
   Application.ActivePrinter = oldPrinter
    Doc.PrintOut _
        Copies:=1, _
        range:=wdPrintRangeOfPages, _
        Pages:=tuTrang & "-" & denTrang, _
        PrintZoomColumn:=2, _
        PrintZoomRow:=2
        Else
           Application.ActivePrinter = "PDF24"
    Doc.PrintOut _
        Copies:=1, _
        range:=wdPrintRangeOfPages, _
        Pages:=tuTrang & "-" & denTrang, _
        PrintZoomColumn:=2, _
        PrintZoomRow:=2
        End If
        
Application.ActivePrinter = oldPrinter
End Sub

Sub KiemTraMailMergeExcel()

    Dim strDataSource As String
    
    ' Ki?m tra tài li?u có ph?i Mail Merge không
    If ActiveDocument.MailMerge.MainDocumentType = wdNotAMergeDocument Then
        MsgBox "File Word này chua thi?t l?p Mail Merge.", vbInformation
        Exit Sub
    End If
    
    ' Ki?m tra có ngu?n d? li?u không
    If ActiveDocument.MailMerge.DataSource Is Nothing Then
        MsgBox "File Word chua liên k?t v?i ngu?n d? li?u.", vbInformation
        Exit Sub
    End If
    
    ' L?y du?ng d?n file d? li?u
    strDataSource = ActiveDocument.MailMerge.DataSource.Name
    
    If strDataSource = "" Then
        MsgBox "Không t́m th?y ngu?n d? li?u.", vbExclamation
    Else
        MsgBox "File dang liên k?t d?n:" & vbCrLf & strDataSource, vbInformation
    End If

End Sub
Sub ThemNgoacVuongW(control As IRibbonControl)
    Dim tbl As Table
    Dim cel As cell
    Dim txt As String

    ' Ki?m tra con tr? dang n?m trong b?ng
    If Not Selection.Information(wdWithInTable) Then Exit Sub

    Set tbl = Selection.Tables(1)

    ' Ch? duy?t ḍng s? 1
    For Each cel In tbl.Rows(1).Cells
        ' L?y n?i dung ô (lo?i b? kư t? cu?i ô Chr(13) & Chr(7))
        txt = cel.range.text
        txt = Left(txt, Len(txt) - 2)
        txt = Trim(txt)

        ' N?u dă có [ ] th́ b? qua
        If Left(txt, 1) <> "[" Or Right(txt, 1) <> "]" Then
            cel.range.text = "[" & txt & "]"
            Else
            MsgBox "Phai Select dong dau tien"
            GoTo Thoat
        End If
    Next cel
Thoat:
End Sub
Sub ThoiLuongHoiNghi(control As IRibbonControl)
On Error Resume Next
    Dim c As cell
    Dim txt As String
    Dim arr() As String
    
    Dim startMin As Long, endMin As Long
    Dim totalMinutes As Long
    Dim firstStartMinutes As Long
    Dim isFirst As Boolean
    isFirst = True
    
    If Selection.Cells.count = 0 Then
        MsgBox "Vui long chon cac o chua Thoi Gian trong 1 cot.", vbExclamation
        Exit Sub
    End If
    
    For Each c In Selection.Cells
        txt = Trim(Replace(c.range.text, Chr(13) & Chr(7), ""))
        If Len(txt) = 0 Or txt = " " Then GoTo NextCell
        
        txt = Replace(txt, "–", "-")
        arr = Split(txt, "-")
        If UBound(arr) <> 1 Then GoTo NextCell
        
        startMin = TimeTextToMinutes(arr(0))
        endMin = TimeTextToMinutes(arr(1))
        
        ' Qua ngày
        If endMin < startMin Then
            endMin = endMin + 1440
        End If
        
        If isFirst Then
            firstStartMinutes = startMin
            isFirst = False
        End If
        
        totalMinutes = totalMinutes + (endMin - startMin)
        
NextCell:
    Next c
    
    If totalMinutes <= 0 Then
        MsgBox "Không có d? li?u h?p l?.", vbCritical
        Exit Sub
    End If
    
    ' Quy d?i t?ng th?i lu?ng
    Dim h As Long, m As Long
    h = totalMinutes \ 60
    m = totalMinutes Mod 60
    
    ' Gi? k?t thúc h?i ngh?
    Dim endTotal As Long
    endTotal = firstStartMinutes + totalMinutes
    
    Dim endH As Long, endM As Long
    endH = (endTotal \ 60) Mod 24
    endM = endTotal Mod 60
    
    MsgBox _
        "Tong thoi luong: " & totalMinutes & " phút" & vbCrLf & _
        "Tuong duong: " & h & " gi? " & m & " phút" & vbCrLf & _
        "Gio ket thuc: " & _
        Format(endH, "00") & ":" & Format(endM, "00"), _
        vbInformation, "Ket qua"
End Sub
Function TimeTextToMinutes(t As String) As Long
    Dim h As Long, m As Long
    Dim arr() As String
    
    t = LCase(Trim(t))
    t = Replace(t, " ", "")
    
    If InStr(t, "h") > 0 Then
        arr = Split(t, "h")
        h = Val(arr(0))
        If UBound(arr) = 1 Then
            m = Val(arr(1))
        Else
            m = 0
        End If
    ElseIf InStr(t, ":") > 0 Then
        arr = Split(t, ":")
        h = Val(arr(0))
        m = Val(arr(1))
    Else
        h = Val(t)
        m = 0
    End If
    
    TimeTextToMinutes = h * 60 + m
End Function
Sub ChonFileDinhKemgg(control As IRibbonControl)

    Dim fd As FileDialog
    Dim filePath As String
    Dim fileName As String
    Dim cell As cell
    Dim FolderPath As String
    
    ' Ki?m tra có dang ch?n trong b?ng không
    If Not Selection.Information(wdWithInTable) Then
        MsgBox "Vui ḷng select các ô trong b?ng.", vbExclamation
        Exit Sub
    End If
    
    ' L?y thu m?c cùng v? trí file Word
    FolderPath = ActiveDocument.Path
    
    ' M? h?p tho?i ch?n file JPG
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    
    With fd
        .Title = "Ch?n file JPG"
        .InitialFileName = FolderPath & "\JPG\"
        .Filters.Clear
        .Filters.Add "File", "*.*"
        .AllowMultiSelect = False
        
        If .Show <> -1 Then Exit Sub
        
        filePath = .SelectedItems(1)
    End With
    
    ' L?y tên file không g?m du?ng d?n
    Dim fso As Object
Dim f As Object

Set fso = CreateObject("Scripting.FileSystemObject")
Set f = fso.GetFile(filePath)

fileName = f.Name
    
    ' Ghi tên file vào các ô dang select
    For Each cell In Selection.Cells
        
        cell.range.text = fileName
        
    Next cell

End Sub

Sub FillDown_WordTable()

    Dim tbl As Table
    Dim cl As cell
    Dim col As Long
    Dim row As Long
    Dim firstRow As Long
    Dim lastRow As Long
    Dim firstCol As Long
    Dim lastCol As Long
    
    ' Ki?m tra dang ch?n trong b?ng
    If Not Selection.Information(wdWithInTable) Then
        MsgBox "Vui ḷng ch?n các ô trong b?ng.", vbExclamation
        Exit Sub
    End If
    
    Set tbl = Selection.Tables(1)
    
    ' Xác d?nh ph?m vi ch?n
    firstRow = Selection.Cells(1).rowIndex
    lastRow = Selection.Cells(Selection.Cells.count).rowIndex
    
    firstCol = Selection.Cells(1).ColumnIndex
    lastCol = Selection.Cells(Selection.Cells.count).ColumnIndex
    
    ' Fill Down theo t?ng c?t
    For col = firstCol To lastCol
        
        For row = firstRow + 1 To lastRow
            
            tbl.cell(row, col).range.FormattedText = _
            tbl.cell(row - 1, col).range.FormattedText
            
        Next row
        
    Next col

End Sub

Sub GiaTriTrungNhau1_2(control As IRibbonControl)
    Dim dict As Object
    Dim arrText() As String
    Dim arrCells() As range
    Dim i As Long, n As Long
    Dim txt As String

    ' Ch? ch?y khi dang ch?n trong b?ng
    If Not Selection.Information(wdWithInTable) Then Exit Sub

    Set dict = CreateObject("Scripting.Dictionary")

    n = Selection.Cells.count
    ReDim arrText(1 To n)
    ReDim arrCells(1 To n)

    ' Bu?c 1: dua d? li?u vào m?ng + d?m
    For i = 1 To n
        Set arrCells(i) = Selection.Cells(i).range
        txt = arrCells(i).text

        ' Chu?n hoá text trong ô Word
        txt = Replace(txt, Chr(13), "")
        txt = Replace(txt, Chr(7), "")
        txt = Trim(txt)

        arrText(i) = txt

        If txt <> "" Then
            If dict.Exists(txt) Then
                dict(txt) = dict(txt) + 1
            Else
                dict.Add txt, 1
            End If
        End If
    Next i

    ' Bu?c 2: tô màu các giá tr? DUY NH?T
    For i = 1 To n
        txt = arrText(i)
        If txt <> "" Then
            If dict(txt) = 1 Then
                arrCells(i).Shading.BackgroundPatternColor = wdColorLightGreen
            Else
                arrCells(i).Shading.BackgroundPatternColor = wdColorAutomatic
            End If
        End If
    Next i
End Sub

Sub GiaTriTrungNhau1_1(control As IRibbonControl)
    Dim dict As Object
    Dim arrText() As String
    Dim arrCells() As range
    Dim i As Long, n As Long
    Dim txt As String

    ' Ch? ch?y khi dang ch?n trong b?ng
    If Not Selection.Information(wdWithInTable) Then Exit Sub

    Set dict = CreateObject("Scripting.Dictionary")

    n = Selection.Cells.count
    ReDim arrText(1 To n)
    ReDim arrCells(1 To n)

    ' Bu?c 1: dua d? li?u vào m?ng
    For i = 1 To n
        Set arrCells(i) = Selection.Cells(i).range
        txt = arrCells(i).text

        ' Chu?n hoá text trong ô (b? kư t? k?t thúc ô)
        txt = Replace(txt, Chr(13), "")
        txt = Replace(txt, Chr(7), "")
        txt = Trim(txt)

        arrText(i) = txt

        If txt <> "" Then
            If dict.Exists(txt) Then
                dict(txt) = dict(txt) + 1
            Else
                dict.Add txt, 1
            End If
        End If
    Next i

    ' Bu?c 2: tô màu các giá tr? trùng
    For i = 1 To n
        txt = arrText(i)
        If txt <> "" Then
            If dict(txt) > 1 Then
                arrCells(i).Shading.BackgroundPatternColor = wdColorYellow
            Else
                arrCells(i).Shading.BackgroundPatternColor = wdColorAutomatic
            End If
        End If
    Next i
End Sub
Sub ToMauCachMotHang_1(control As IRibbonControl)
    Dim r As row
    Dim tbl As Table
    Dim startRow As Long
    Dim endRow As Long
    Dim visibleIndex As Long   ' d?m ch? các ḍng dang hi?n th?
    
    If Not Selection.Information(wdWithInTable) Then Exit Sub
    Set tbl = Selection.Tables(1)

    startRow = Selection.Cells(1).rowIndex
    endRow = Selection.Cells(Selection.Cells.count).rowIndex

    visibleIndex = 0
    
    For Each r In tbl.Rows
        
        ' Ch? x? lư trong vùng select
        If r.Index >= startRow And r.Index <= endRow Then
            
            ' ?? CH? xét ḍng dang hi?n th?
            If r.range.Font.Hidden = False Then
                
                ' Tô màu cách ḍng d?a trên visibleIndex
                If visibleIndex Mod 2 = 0 Then
                    r.Shading.BackgroundPatternColor = wdColorGray10
                Else
                    r.Shading.BackgroundPatternColor = wdColorAutomatic
                End If
                
                visibleIndex = visibleIndex + 1
                
            End If
            
        End If
        
    Next r
End Sub


Sub TachHoTen_Hien(control As IRibbonControl)
Call TachHoTen_Selected_Cells
End Sub

Sub FormatSoTheoLogic(control As IRibbonControl)

 Dim cell As cell
    Dim txt As String
    Dim phanNguyen As String
    Dim phanThapPhan As String
    Dim posComma As Long
    Dim i As Long
    Dim kq As String
    Dim dem As Long
    Dim arr() As String
    Dim isValid As Boolean
    
    ' ===== Ki?m tra trong b?ng =====
    If Not Selection.Information(wdWithInTable) Then
        MsgBox "Vui ḷng ch?n ô trong b?ng", vbExclamation
        Exit Sub
    End If
    
    ' ===== N?u click 1 ô ? ch?n c? ḍng =====
    If Selection.Cells.count = 1 Then
        Selection.Cells(1).row.Select
    End If
    
    ' ===== Duy?t t?ng ô =====
    For Each cell In Selection.Cells
        
        txt = cell.range.text
        txt = Left(txt, Len(txt) - 2)
        txt = Trim(txt)
        
        If txt = "" Then GoTo NextCell
        
        ' ===== Ph?i b?t d?u và k?t thúc b?ng s? =====
        If Not (IsNumeric(Left(txt, 1)) And IsNumeric(Right(txt, 1))) Then GoTo NextCell
        
        ' ===== B? toàn b? d?u . =====
        'txt = Replace(txt, ".", "")
        
        ' ===== Tách ph?n th?p phân =====
        posComma = InStr(txt, ",")
        
        If posComma > 0 Then
            phanNguyen = Left(txt, posComma - 1)
            phanThapPhan = Mid(txt, posComma)
        Else
            phanNguyen = txt
            phanThapPhan = ""
        End If
        
        ' ===== Thêm d?u . m?i 3 s? =====
        kq = ""
        dem = 0
        If InStr(1, txt, ".") > 0 Or Left(txt, 1) = "0" Then
        GoTo boquavicocham
        End If
        
        For i = Len(phanNguyen) To 1 Step -1
            
            kq = Mid(phanNguyen, i, 1) & kq
            dem = dem + 1
            
            If dem = 3 And i > 1 Then
                kq = "." & kq
                dem = 0
            End If
            
        Next i
        
        txt = kq & phanThapPhan
        
        ' ===== Ghi l?i n?i dung =====
        cell.range.text = txt
        
        ' ===== KI?M TRA QUY T?C D?U CH?M =====
boquavicocham:
        If InStr(txt, ",") > 0 Then
            phanNguyen = Left(txt, InStr(txt, ",") - 1)
        Else
            phanNguyen = txt
        End If
        
        If InStr(phanNguyen, ".") > 0 Then
            
            arr = Split(phanNguyen, ".")
            isValid = True
            
            '//
'Nhóm cu?i ph?i d? 3 s?
            If Len(arr(UBound(arr))) <> 3 Then isValid = False
            
            ' Nhóm gi?a ph?i d? 3 s?
            For i = 1 To UBound(arr)
                If Len(arr(i)) <> 3 Then
                    isValid = False
                    Exit For
                End If
            Next i
            
            ' Nhóm d?u t? 1 d?n 3 s?
            If Len(arr(0)) < 1 Or Len(arr(0)) > 3 Then isValid = False
            
            ' ===== Tô màu n?u sai =====
            If Not isValid Then
                cell.Shading.BackgroundPatternColor = wdColorYellow
            Else
                cell.Shading.BackgroundPatternColor = wdColorAutomatic
            End If
            
        End If
        
NextCell:
    Next cell

End Sub

Sub TachHoTen_Selected_Cells()
    Dim tbl As Table
    Dim cel As cell
    Dim targetCell As cell
    Dim qrText As String
    Dim rng As range
    Dim fld As Field

DichCHuyenCot = GetSetting("MyWord", "Startup", "QRWORD_Dichchuyencot")
DichCHuyenCot = 1
    ' Ki?m tra có dang ch?n trong b?ng không
    If Selection.Information(wdWithInTable) = False Then
        MsgBox "Vui long chon cac dong trong 1 bang.", vbExclamation
        Exit Sub
    End If
    

TacHoT.Show 1
  MaQR = GetSetting("MyWord", "Startup", "QRWORD_OP")
  If MaQR = "" Then
  GoTo thoatthoi
  End If
  
    Set tbl = Selection.Tables(1)
    colCount = tbl.Columns.count
    ' Duy?t t?ng ô dang du?c ch?n
    For Each cel In Selection.Cells
        qrText = Trim(Replace(cel.range.text, Chr(13) & Chr(7), ""))

        ' B? qua ô r?ng
        If qrText <> "" Then
            ' Ki?m tra có c?t bên ph?i không
            If cel.ColumnIndex < tbl.Columns.count Then
                
                If MaQR = "QR" Then
                Set targetCell = tbl.cell(cel.rowIndex, cel.ColumnIndex + 1)
                targetCell.range.text = Ten(qrText)
                End If
                
                If MaQR = "Code39" Then
                Set targetCell = tbl.cell(cel.rowIndex, cel.ColumnIndex + 1)
                targetCell.range.text = HoDem(qrText)
                Set targetCell1 = tbl.cell(cel.rowIndex, cel.ColumnIndex + 2)
                targetCell1.range.text = Ten(qrText)
                End If
                
                If MaQR = "Code128" Then
         
                Set targetCell = tbl.cell(cel.rowIndex, cel.ColumnIndex + 1)
                targetCell.range.text = Ho(qrText)
                Set targetCell1 = tbl.cell(cel.rowIndex, cel.ColumnIndex + 2)
                targetCell1.range.text = TenDem(qrText)
                
                Set targetCell2 = tbl.cell(cel.rowIndex, cel.ColumnIndex + 3)
                targetCell2.range.text = Ten(qrText)
         
                End If

                
  
            End If
        End If
    Next cel
thoatthoi:
  
End Sub

Sub DanhSoThuTuOTrongBang(control As IRibbonControl)
    Dim startNum As Long
    Dim i As Long
    Dim c As cell
    Dim rng As range
    Dim rowIndex As Long
    Dim tbl As Table
    
    ' Ki?m tra có dang ch?n trong b?ng không
    If Not Selection.Information(wdWithInTable) Then
        MsgBox "Vui long chon o trong Bang", vbExclamation
        Exit Sub
    End If
    
    Set tbl = Selection.Tables(1)

    startNum = Val(InputBox("Nhap so Bat dau:", "MyWord.vn", 1))
    i = startNum
    
    ' L?p qua các ô du?c ch?n
    For Each c In Selection.Cells
        
        rowIndex = c.rowIndex
        
        ' Ki?m tra ḍng có b? ?n không
        If tbl.Rows(rowIndex).range.Font.Hidden = False Then
            
            Set rng = c.range
            rng.End = rng.End - 1   ' b? kư t? end of cell
            
            rng.text = i
            i = i + 1
            
        End If
        
    Next c
End Sub

Sub ChenNgayHienTai(control As IRibbonControl)
    Selection.TypeText Format(Date, "dd/MM/yyyy")
End Sub

Sub ChenNgayHienTai_text(control As IRibbonControl)
    Selection.TypeText NgayThangNam(Format(Date, "dd/MM/yyyy"))
End Sub
