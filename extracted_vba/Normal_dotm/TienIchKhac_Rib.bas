Attribute VB_Name = "TienIchKhac_Rib"
Sub QRSelectCot(control As IRibbonControl)
    If Selection.Information(wdWithInTable) = False Then
        MsgBox "Vui long chon cac dong trong 1 bang.", vbExclamation
        Exit Sub
    End If
zcqr.Show 1
End Sub

Sub QR_From_Selected_Cells()
    Dim tbl As Table
    Dim cel As cell
    Dim targetCell As cell
    Dim qrText As String
    Dim rng As range
    Dim fld As Field
MaQR = GetSetting("MyWord", "Startup", "QRWORD_OP")
DichCHuyenCot = GetSetting("MyWord", "Startup", "QRWORD_Dichchuyencot")
DichCHuyenCot = 1
    ' Ki?m tra có dang ch?n trong b?ng không
    If Selection.Information(wdWithInTable) = False Then
        MsgBox "Vui long chon cac dong trong 1 bang.", vbExclamation
        Exit Sub
    End If
    
    

    

    Set tbl = Selection.Tables(1)

    ' Duy?t t?ng ô dang du?c ch?n
    For Each cel In Selection.Cells
        qrText = Trim(Replace(cel.range.text, Chr(13) & Chr(7), ""))

        ' B? qua ô r?ng
        If qrText <> "" Then
            ' Ki?m tra có c?t bên ph?i không
            If cel.ColumnIndex < tbl.Columns.count Then
                Set targetCell = tbl.cell(cel.rowIndex, cel.ColumnIndex + DichCHuyenCot)

                ' Xóa n?i dung cu c?a ô dích
                targetCell.range.text = ""
                Set rng = targetCell.range
                rng.Collapse wdCollapseStart

  If MaQR = "QR" Then
  Set fld = ActiveDocument.Fields.Add(range:=rng, Type:=wdFieldEmpty, text:="DISPLAYBARCODE """ & qrText & """ QR \q 3", PreserveFormatting:=False)
  End If
  
  If MaQR = "Code39" Then
  Set fld = ActiveDocument.Fields.Add(range:=rng, Type:=wdFieldEmpty, text:="DISPLAYBARCODE """ & qrText & """ CODE39 \d \t", PreserveFormatting:=False)
  End If
  
    If MaQR = "Code128" Then
  Set fld = ActiveDocument.Fields.Add(range:=rng, Type:=wdFieldEmpty, text:="DISPLAYBARCODE """ & qrText & """ CODE128 \t", PreserveFormatting:=False)
  End If
  
      If MaQR = "EAN_13" Then
  Set fld = ActiveDocument.Fields.Add(range:=rng, Type:=wdFieldEmpty, text:="DISPLAYBARCODE """ & qrText & """ EAN13 \t", PreserveFormatting:=False)
  End If
  
        If MaQR = "UPCA" Then
  Set fld = ActiveDocument.Fields.Add(range:=rng, Type:=wdFieldEmpty, text:="DISPLAYBARCODE """ & qrText & """ UPCA \t \x", PreserveFormatting:=False)
  End If
  
          If MaQR = "UPCE" Then
  Set fld = ActiveDocument.Fields.Add(range:=rng, Type:=wdFieldEmpty, text:="DISPLAYBARCODE """ & qrText & """ UPCE \t \x", PreserveFormatting:=False)
  End If
  
                
                fld.Update
            End If
        End If
    Next cel

  
End Sub


Sub QRSelect(control As IRibbonControl)
    Dim qrText As String
    Dim rng As range
    Dim fld As Field
    
        If Selection.Information(wdWithInTable) = True Then
       If Selection.Cells.count > 1 Then
        MsgBox "Vui long Khong Select nhieu o", vbExclamation
        Exit Sub
        End If
    End If
    

    qrText = Selection.text
    If Len(Trim(qrText)) = 0 Then
        MsgBox "Chua ch?n n?i dung d? t?o QR", vbExclamation
        Exit Sub
    End If

    Set rng = Selection.range
    rng.text = ""   ' xoá text g?c

    Set fld = ActiveDocument.Fields.Add( _
        range:=rng, _
        Type:=wdFieldEmpty, _
        text:="DISPLAYBARCODE """ & qrText & """ QR \q 3", _
        PreserveFormatting:=False _
    )

    fld.Update

End Sub
Sub W2PDF(control As IRibbonControl)

    Dim dlg As FileDialog
    Dim savePath As String
    Dim fileName As String
    Dim fullPath As String
    Dim defaultName As String
    
    ' Ch?n thu m?c luu
    Set dlg = Application.FileDialog(msoFileDialogFolderPicker)
    dlg.Title = "Chon Thu muc Luu File PDF"
    
    If dlg.Show <> -1 Then Exit Sub
    savePath = dlg.SelectedItems(1)

    ' Xác d?nh tên m?c d?nh
    If ActiveDocument.Path = "" Then
        ' File chua du?c luu
        defaultName = "File_PDF"
    Else
        ' File dă du?c luu ? b? duôi .docx
        defaultName = Left(ActiveDocument.Name, InStrRev(ActiveDocument.Name, ".") - 1)
    End If

    ' Nh?p tên file PDF
    fileName = InputBox("Nhap ten File PDF:", "Dat ten File PDF", defaultName)
    If Trim(fileName) = "" Then Exit Sub

    ' Đu?ng d?n d?y d?
    fullPath = savePath & "\" & fileName & ".pdf"

    ' Xu?t PDF
    ActiveDocument.ExportAsFixedFormat _
        OutputFileName:=fullPath, _
        ExportFormat:=wdExportFormatPDF, _
        OpenAfterExport:=True, _
        OptimizeFor:=wdExportOptimizeForPrint, _
        range:=wdExportAllDocument, _
        item:=wdExportDocumentContent, _
        IncludeDocProps:=True, _
        KeepIRM:=True, _
        CreateBookmarks:=wdExportCreateHeadingBookmarks, _
        DocStructureTags:=True, _
        BitmapMissingFonts:=True, _
        UseISO19005_1:=False

   

End Sub
Sub BulkHighlighter(control As IRibbonControl)
TimKiemDanhDau.Show 1
End Sub
Sub LapLaidongTieude(control As IRibbonControl)

If Selection.Rows.HeadingFormat = True Then
Selection.Rows.HeadingFormat = False
Else
Selection.Rows.HeadingFormat = True
End If

End Sub
Sub XayNgangTrangDangSelect(control As IRibbonControl)
Dim intCurrentLine As Integer
intCurrentLine = _
    Selection.range.Information(wdActiveEndPageNumber)
    
If intCurrentLine > 1 Then
Selection.GoTo What:=wdGoToPage, Which:=wdGoToPrevious, count:=1
Selection.GoTo What:=wdGoToPage, Which:=wdGoToNext, count:=1
Selection.InsertBreak Type:=wdSectionBreakNextPage
Selection.GoTo What:=wdGoToPage, Which:=wdGoToNext, count:=1
Selection.InsertBreak Type:=wdSectionBreakNextPage
Selection.GoTo What:=wdGoToPage, Which:=wdGoToPrevious, count:=1
   If Selection.PageSetup.Orientation = wdOrientPortrait Then
        Selection.PageSetup.Orientation = wdOrientLandscape
    Else
        Selection.PageSetup.Orientation = wdOrientPortrait
    End If
        
End If

If intCurrentLine = 1 Then
Selection.GoTo What:=wdGoToPage, Which:=wdGoToPrevious, count:=1
Selection.GoTo What:=wdGoToPage, Which:=wdGoToNext, count:=1
Selection.InsertBreak Type:=wdSectionBreakNextPage

Selection.GoTo What:=wdGoToPage, Which:=wdGoToPrevious, count:=1
   If Selection.PageSetup.Orientation = wdOrientPortrait Then
        Selection.PageSetup.Orientation = wdOrientLandscape
    Else
        Selection.PageSetup.Orientation = wdOrientPortrait
    End If
        
End If

End Sub

Sub MergeMultiDocsIntoOne(control As IRibbonControl)
  Dim dlgFile As FileDialog
  Dim nTotalFiles As Integer
  Dim nEachSelectedFile As Integer

  Set dlgFile = Application.FileDialog(msoFileDialogFilePicker)
 
  With dlgFile
    .AllowMultiSelect = True
    If .Show <> -1 Then
      Exit Sub
    Else
      nTotalFiles = .SelectedItems.count
    End If
  End With
 
  For nEachSelectedFile = 1 To nTotalFiles
    Selection.InsertFile dlgFile.SelectedItems.item(nEachSelectedFile)
    If nEachSelectedFile < nTotalFiles Then
      Selection.InsertBreak Type:=wdPageBreak
    Else
      If nEachSelectedFile = nTotalFiles Then
        Exit Sub
      End If
    End If
  Next nEachSelectedFile
End Sub
Sub MergeFilesInAFolderIntoOneDoc(control As IRibbonControl)
 Call NoiFilewordtrong1Thumucj
End Sub
Sub NoiFilewordtrong1Thumucj()
 Dim dlgFile As FileDialog
  Dim objDoc As Document, objNewDoc As Document
  Dim strFolder As String, strFile As String
 
  Set dlgFile = Application.FileDialog(msoFileDialogFolderPicker)
 
  With dlgFile
    If .Show = -1 Then
      strFolder = .SelectedItems(1) & "\"
    Else
      MsgBox ("Ko folder nao duoc selecte!")
      Exit Sub
    End If
  End With
  
      
 
  strFile = Dir(strFolder & "*.docx", vbNormal)
  Set objNewDoc = Documents.Add
 
  While strFile <> ""
    Set objDoc = Documents.Open(fileName:=strFolder & strFile)
    objDoc.range.Copy
    objNewDoc.Activate
    With Selection
      .Paste
      .InsertBreak Type:=wdPageBreak
      .Collapse wdCollapseEnd
    End With
 
    objDoc.Close SaveChanges:=wdDoNotSaveChanges
 
    strFile = Dir()
  Wend
 
  objNewDoc.Activate
  Selection.EndKey Unit:=wdStory
  Selection.Delete
End Sub
Sub TitleSentence(control As IRibbonControl)
'
' Macro7 Macro
'
'
    Selection.range.Case = wdTitleSentence

End Sub
Sub LowerCas(control As IRibbonControl)
    Selection.range.Case = wdLowerCase
End Sub
Sub UpperCass(control As IRibbonControl)
    Selection.range.Case = wdUpperCase
End Sub
Sub TitleWord(control As IRibbonControl)
    Selection.range.Case = wdTitleWord
End Sub
Sub ToggleCase(control As IRibbonControl)
    Selection.range.Case = wdToggleCase
End Sub
Sub ShowParagraph1(control As IRibbonControl)
If ActiveWindow.View.ShowParagraphs = True Then
ActiveWindow.View.ShowParagraphs = False
Else
ActiveWindow.View.ShowParagraphs = True
End If
End Sub
Sub ShowTab1(control As IRibbonControl)

    If ActiveWindow.View.ShowTabs = True Then
    ActiveWindow.View.ShowTabs = False
    Else
    ActiveWindow.View.ShowTabs = True
    End If

End Sub
Sub ShowSpace1(control As IRibbonControl)

    If ActiveWindow.View.ShowSpaces = True Then
    ActiveWindow.View.ShowSpaces = False
    Else
    ActiveWindow.View.ShowSpaces = True
    End If

End Sub
Sub ShowAll1(control As IRibbonControl)
i = GetSetting("MyWord", "Startup", "HienthiDauhieu")

If i <> "hienthi" Then
    
    ActiveWindow.View.ShowParagraphs = True
    ActiveWindow.View.ShowTabs = True
    ActiveWindow.View.ShowSpaces = True
    ActiveWindow.View.ShowHiddenText = True
    SaveSetting "MyWord", "Startup", "HienthiDauhieu", "hienthi"
    Else
    ActiveWindow.View.ShowParagraphs = False
    ActiveWindow.View.ShowTabs = False
    ActiveWindow.View.ShowSpaces = False
    ActiveWindow.View.ShowHiddenText = False
    SaveSetting "MyWord", "Startup", "HienthiDauhieu", "kohienthi"
    End If
    

End Sub
Sub InFilesInAFolder(control As IRibbonControl)
SaveSetting "MyWord", "Startup", "PDFF24", "N"
Call InFilesWordtrongthuMuc
End Sub
Sub InFilesInAFolder24(control As IRibbonControl)
SaveSetting "MyWord", "Startup", "PDFF24", "Y"
Call InFilesWordtrongthuMuc
End Sub
Sub InFilesWordtrongthuMuc()
On Error Resume Next
     Dim dlg As FileDialog
    Dim i As Long
    Dim objDoc As Document
    Dim fso As Object
    Dim filePath As String
    
    Set fso = CreateObject("Scripting.FileSystemObject")
 mayin = GetSetting("MyWord", "Startup", "PDFF24")
    ' Ch?n nhi?u file
    Set dlg = Application.FileDialog(msoFileDialogFilePicker)
    
    With dlg
        .Title = "Chon File Word"
        .AllowMultiSelect = True
        
        ' L?c file Word
        .Filters.Clear
        .Filters.Add "Word Files", "*.doc; *.docx"
        
        If .Show <> -1 Then
            
            Exit Sub
        End If
    End With
    
    ' Duy?t t?ng file dă ch?n
     oldPrinter = Application.ActivePrinter
    For i = 1 To dlg.SelectedItems.count
        
        filePath = dlg.SelectedItems(i)
        
        ' Ki?m tra file t?n t?i b?ng FSO
        If fso.FileExists(filePath) Then
            
            Set objDoc = Documents.Open(fileName:=filePath, ReadOnly:=True)
            
                       
    
      If mayin = "N" Then
   Application.ActivePrinter = oldPrinter
            
            objDoc.PrintOut Copies:=1
            Else
               Application.ActivePrinter = "PDF24"
            
            objDoc.PrintOut Copies:=1
            End If
            
            
            objDoc.Close SaveChanges:=wdDoNotSaveChanges
            
        End If
        
    Next i
     Application.ActivePrinter = oldPrinter
    
    MsgBox "xong!"

End Sub
Sub DocumentSplitter(control As IRibbonControl)

Dim MyPath As String
Dim objSFolders As Object
Set objSFolders = CreateObject("WScript.Shell").SpecialFolders
 j = Replace(Now(), "/", ".")
j = Replace(j, ":", ".")
MyPath = objSFolders("mydocuments")

    Dim xDoc As Document, xNewDoc As Document
    Dim xSplit As String, xCount As Long, xLast As Long
    Dim xRngSplit As range, xDocName As String, xFileExt As String
    Dim xRegEx As RegExp
    Dim xPageCount As Integer
    Dim xShell As Object, xFolder As Object, xFolderItem As Object
    Dim xFilePath As String
    On Error Resume Next
    Set xDoc = Application.ActiveDocument
    Set xShell = CreateObject("Shell.Application")

    xFilePath = MyPath & "\"
    Application.ScreenUpdating = True
    Set xNewDoc = Documents.Add(Visible:=False)
    xDoc.Content.WholeStory
    xDoc.Content.Copy
    xNewDoc.Content.PasteAndFormat wdFormatOriginalFormatting
    With xNewDoc
        xPageCount = .ActiveWindow.Panes(1).Pages.count
L1:     xSplit = InputBox("File Van ban nay gom: " & xPageCount & " Trang." & _
                 vbCrLf & vbCrLf & " Danh so trang ban muon chia tach:", "MyWord", xSplit)
        If Len(Trim(xSplit)) = 0 Then Exit Sub
        Set xRegEx = New RegExp
        With xRegEx
            .MultiLine = False
            .Global = True
            .IgnoreCase = True
            .Pattern = "[^0-9]"
        End With
        If xRegEx.Test(xSplit) = True Then
            MsgBox "Please enter the page number:", vbInformation, "MyWord"
            Exit Sub
        End If
        If VBA.Int(xSplit) >= xPageCount Then
            MsgBox "So trang ban danh nhieu hon so trang Van ban nay dang co." & vbCrLf & "Vui long nhap lai", vbInformation, "MyWord"
            GoTo L1
        End If
        xDocName = xDoc.Name
        xFileExt = VBA.Right(xDocName, Len(xDocName) - InStrRev(xDocName, ".") + 1)
        xDocName = Left(xDocName, InStrRev(xDocName, ".") - 1) & "_"
        xFilePath = xFilePath & xDocName
        For xCount = 0 To Int(xPageCount / xSplit)
            xPageCount = .ActiveWindow.Panes(1).Pages.count
            If xPageCount > xSplit Then
                xLast = xSplit
            Else
                xLast = xPageCount
            End If
            Set xRngSplit = .GoTo(What:=wdGoToPage, Name:=xLast)
            Set xRngSplit = xRngSplit.GoTo(What:=wdGoToBookmark, Name:="\page")
            xRngSplit.Start = .range.Start
            xRngSplit.Cut
            Documents.Add
            Selection.Paste
            ActiveDocument.SaveAs fileName:=xFilePath & xCount + 1 & xFileExt, AddToRecentFiles:=False
            ActiveWindow.Close
        Next xCount
        Set xRngSplit = Nothing
        xNewDoc.Close wdDoNotSaveChanges
        Set xNewDoc = Nothing
    End With
    Application.ScreenUpdating = True
End Sub



