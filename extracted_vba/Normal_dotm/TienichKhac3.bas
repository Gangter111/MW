Attribute VB_Name = "TienichKhac3"
Sub SoSanh2VanBan(control As IRibbonControl)
    Dim dlg As FileDialog
    Dim fileOld As String
    Dim fileNew As String
    
    Dim docOld As Document
    Dim docNew As Document
    Dim docCompare As Document
    Dim docFinal As Document


    '========================
    ' ch?n file CU
    '========================
    Set dlg = Application.FileDialog(msoFileDialogFilePicker)
    
    With dlg
        .Title = "Chon Van Ban Cu"
        .Filters.Clear
        .Filters.Add "Word files", "*.doc; *.docx"
        .AllowMultiSelect = False
        
        If .Show <> -1 Then Exit Sub
        
        fileOld = .SelectedItems(1)
    End With


    '========================
    ' ch?n file M?I
    '========================
    Set dlg = Application.FileDialog(msoFileDialogFilePicker)
    
    With dlg
        .Title = "Chon Van ban moi"
        .Filters.Clear
        .Filters.Add "Word files", "*.doc; *.docx"
        .AllowMultiSelect = False
        
        If .Show <> -1 Then Exit Sub
        
        fileNew = .SelectedItems(1)
    End With


    '========================
    ' m? 2 file
    '========================
    Set docOld = Documents.Open(fileOld, ReadOnly:=True)
    Set docNew = Documents.Open(fileNew, ReadOnly:=True)


    '========================
    ' so sánh
    '========================
    Set docCompare = Application.CompareDocuments( _
            OriginalDocument:=docOld, _
            RevisedDocument:=docNew, _
            Destination:=wdCompareDestinationNew, _
            Granularity:=wdGranularityWordLevel, _
            CompareFormatting:=True, _
            CompareCaseChanges:=True, _
            CompareWhitespace:=True, _
            CompareTables:=True, _
            CompareHeaders:=True, _
            CompareFootnotes:=True, _
            CompareTextboxes:=True, _
            CompareFields:=True, _
            CompareComments:=True, _
            CompareMoves:=True)


    '========================
    ' copy k?t qu? compare
    '========================
    docCompare.Content.Copy


    '========================
    ' t?o file m?i
    '========================
    Set docFinal = Documents.Add


    'dán n?i dung
    docFinal.Content.Paste


    '========================
    ' chuy?n thành van b?n b́nh thu?ng
    '========================
    'docFinal.Revisions.AcceptAll
    'docFinal.TrackRevisions = False


    '========================
    ' dóng file compare
    '========================
    docCompare.Close SaveChanges:=False


    '========================
    ' dóng 2 file g?c
    '========================
    docOld.Close SaveChanges:=False
    docNew.Close SaveChanges:=False


    '========================
    ' hi?n th? file k?t qu? cu?i
    '========================
    docFinal.Activate


    MsgBox "Da Xong", vbInformation


End Sub
Sub SosanhBangdulieu(control As IRibbonControl)

    Dim tbl As Table
    Dim i As Long
    
    Dim docOld As Document
    Dim docNew As Document
    Dim docCompare As Document
    
    Dim txtOld As String
    Dim txtNew As String
    
    If Selection.Tables.count = 0 Then
        MsgBox "Dat con tro trong bang truoc khi chay", vbExclamation
        Exit Sub
    End If
    
    Set tbl = Selection.Tables(1)
    
    For i = 2 To tbl.Rows.count
        
        txtOld = CleanCellText_Khac3(tbl.cell(i, 3))
        txtNew = CleanCellText_Khac3(tbl.cell(i, 4))
        
        If txtOld <> "" Or txtNew <> "" Then
        
            't?o 2 document t?m
            Set docOld = Documents.Add
            docOld.Content.text = txtOld
            
            Set docNew = Documents.Add
            docNew.Content.text = txtNew
            
            'so sánh
            Set docCompare = Application.CompareDocuments( _
                OriginalDocument:=docOld, _
                RevisedDocument:=docNew, _
                Destination:=wdCompareDestinationNew, _
                Granularity:=wdGranularityWordLevel)
            

            
            'd?nh d?ng k?t qu?
            Call FormatCompareResult(docCompare)
            
            'd? k?t qu? vào c?t 5
            tbl.cell(i, 5).range.FormattedText = docCompare.Content
            
            docOld.Close False
            docNew.Close False
            docCompare.Close False
            
        End If
        
    Next i
    
    MsgBox "Hoàn thành so sánh", vbInformation

End Sub


Function CleanCellText_Khac3(c As cell) As String
    Dim s As String
    
    s = c.range.text
    
    'b? kư t? cu?i ô
    s = Left(s, Len(s) - 2)
    
    CleanCellText_Khac3 = Trim(s)

End Function


Sub FormatCompareResult(Doc As Document)

    Dim rev As Revision
    
    For Each rev In Doc.Revisions
        
        Select Case rev.Type
            
            Case wdRevisionInsert
                rev.range.Font.Bold = True
                
            Case wdRevisionDelete
                rev.range.Font.StrikeThrough = True
                
        End Select
        
    Next rev
    
End Sub

Sub Compare2Doan(control As IRibbonControl)

  Dim para1 As Paragraph
    Dim para2 As Paragraph
    
    Dim docOld As Document
    Dim docNew As Document
    Dim docCompare As Document
    Dim docResult As Document
    
    If Selection.Paragraphs.count <> 2 Then
        MsgBox "Hay chon 2 doan van ban de so sanh, ban dang chon " & Selection.Paragraphs.count, vbExclamation
        Exit Sub
    End If
    
    Set para1 = Selection.Paragraphs(1)
    Set para2 = Selection.Paragraphs(2)
    
    't?o 2 file t?m
    Set docOld = Documents.Add(Visible:=False)
    docOld.Content.text = para1.range.text
    
    Set docNew = Documents.Add(Visible:=False)
    docNew.Content.text = para2.range.text
    
    'so sánh b?ng Compare c?a Word
    Set docCompare = Application.CompareDocuments( _
        OriginalDocument:=docOld, _
        RevisedDocument:=docNew, _
        Destination:=wdCompareDestinationNew, _
        Granularity:=wdGranularityWordLevel)
    
    't?o file k?t qu? m?i
    Set docResult = Documents.Add
    
    docResult.Content.FormattedText = docCompare.Content
    
    'HI?N TH? NGAY file k?t qu?
    Application.ScreenUpdating = True
    
    docResult.Activate
    
    docResult.TrackRevisions = True
    docResult.ShowRevisions = True
    
    With docResult.ActiveWindow.View
        .Type = wdPrintView
        .RevisionsView = wdRevisionsViewFinal
        .RevisionsFilter.Markup = wdRevisionsMarkupAll
    End With
    
    'dóng file t?m
    docOld.Close False
    docNew.Close False
    docCompare.Close False
    SendKeys "%{TAB}"
    'MsgBox "Da tao File ket qua So sanh", vbInformation

End Sub

Sub CompareTextBySeparator(control As IRibbonControl)

    Dim txt As String
    Dim arr
    
    Dim docOld As Document
    Dim docNew As Document
    Dim docCompare As Document
    Dim docResult As Document
    
    'l?y n?i dung vùng ch?n
    txt = Trim(Selection.range.text)
    
    If txt = "" Then
        MsgBox "Vung chon khong co du lieu", vbExclamation
        Exit Sub
    End If
    
    'tách theo d?u |
    arr = Split(txt, "|")
    
    If UBound(arr) <> 1 Then
        MsgBox "Du lieu phai chua dau | de tach 2 doan", vbExclamation
        Exit Sub
    End If
    
    't?o 2 file t?m
    Set docOld = Documents.Add(Visible:=False)
    docOld.Content.text = Trim(arr(0))
    
    Set docNew = Documents.Add(Visible:=False)
    docNew.Content.text = Trim(arr(1))
    
    'so sánh b?ng Compare c?a Word
    Set docCompare = Application.CompareDocuments( _
        OriginalDocument:=docOld, _
        RevisedDocument:=docNew, _
        Destination:=wdCompareDestinationNew, _
        Granularity:=wdGranularityWordLevel)
    
    't?o file k?t qu?
    Set docResult = Documents.Add
    
    docResult.Content.FormattedText = docCompare.Content
    
    'hi?n th? ALL MARKUP
    docResult.Activate
    
    docResult.TrackRevisions = True
    docResult.ShowRevisions = True
    
    With ActiveWindow.View
        .Type = wdPrintView
        .RevisionsView = wdRevisionsViewFinal
        .RevisionsFilter.Markup = wdRevisionsMarkupAll
    End With
    
    'dóng file t?m
    docOld.Close False
    docNew.Close False
    docCompare.Close False
   SendKeys "%{TAB}"
End Sub

Sub LocDLtheoDKCUUUUU(control As IRibbonControl)
    Dim r As row
    Dim colIndex As Long
    Dim cellText As String
    Dim dieuKien As String
    Dim arr() As String
    Dim i As Long
    Dim matchFound As Boolean
    
    LocTheoDK.Show 1
    
    dieuKien = GetSetting("MyWord", "Startup", "DieuKienLoc")
    
    arr = Split(dieuKien, "|")
    
    If Not Selection.Information(wdWithInTable) Then
        MsgBox "Hăy ch?n vùng trong b?ng"
        Exit Sub
    End If
    
    colIndex = Selection.Cells(1).ColumnIndex
    
    For Each r In Selection.Rows
        
        ' ?? CH? x? lư ḍng dang hi?n th?
        If r.range.Font.Hidden = False Then
            
            cellText = r.Cells(colIndex).range.text
            cellText = Left(cellText, Len(cellText) - 2)
            cellText = LCase(Trim(cellText))
            
            matchFound = False
            
            For i = LBound(arr) To UBound(arr)
                If cellText = LCase(Trim(arr(i))) Then
                    matchFound = True
                    Exit For
                End If
            Next i
            
            If matchFound Then
                r.range.Font.Hidden = False
            Else
                r.range.Font.Hidden = True
            End If
            
        End If
        
    Next r
End Sub
Sub LocDLtheoDK(control As IRibbonControl)

    Dim r As row
    Dim colIndex As Long
    Dim cellText As String
    Dim dieuKien As String
    Dim arr() As String
    Dim i As Long
    Dim matchFound As Boolean
    Dim kieuLoc As String
    
    Dim cellValNum As Double
    Dim dkNum As Double
    Dim isNumberCell As Boolean
    Dim isNumberDK As Boolean
    
    ' Form nh?p di?u ki?n
    LocTheoDK.Show 1
    
    dieuKien = GetSetting("MyWord", "Startup", "DieuKienLoc")
    kieuLoc = UCase(GetSetting("MyWord", "Startup", "KieuLoc"))
    
    If dieuKien = "" Then Exit Sub
    
    arr = Split(dieuKien, "|")
    
    If Not Selection.Information(wdWithInTable) Then
        MsgBox "Hăy ch?n vùng trong b?ng"
        Exit Sub
    End If
    
    colIndex = Selection.Cells(1).ColumnIndex
    
    Application.ScreenUpdating = False
    
    For Each r In Selection.Rows
        
        cellText = r.Cells(colIndex).range.text
        cellText = Left(cellText, Len(cellText) - 2)
        cellText = Trim(cellText)
        
        ' ki?m tra s?
        isNumberCell = IsNumeric(cellText)
        If isNumberCell Then cellValNum = CDbl(cellText)
        
        matchFound = False
        
        For i = LBound(arr) To UBound(arr)
            
            Dim dk As String
            dk = Trim(arr(i))
            
            isNumberDK = IsNumeric(dk)
            If isNumberDK Then dkNum = CDbl(dk)
            
            Select Case kieuLoc
            
                Case "="
                    If LCase(cellText) = LCase(dk) Then matchFound = True
                
                Case "<>"
                    If LCase(cellText) = LCase(dk) Then matchFound = True
                
               Case "LIKE"
    If LCase(cellText) Like "*" & LCase(dk) & "*" Then matchFound = True

Case "NOTLIKE"
    If Not (LCase(cellText) Like "*" & LCase(dk) & "*") Then matchFound = True
                
                Case ">"
                    If isNumberCell And isNumberDK Then
                        If cellValNum > dkNum Then matchFound = True
                    End If
                
                Case ">="
                    If isNumberCell And isNumberDK Then
                        If cellValNum >= dkNum Then matchFound = True
                    End If
                
                Case "<"
                    If isNumberCell And isNumberDK Then
                        If cellValNum < dkNum Then matchFound = True
                    End If
                
                Case "<="
                    If isNumberCell And isNumberDK Then
                        If cellValNum <= dkNum Then matchFound = True
                    End If
                    
            End Select
            
            If matchFound Then Exit For
            
        Next i
        
        ' ===== ÁP D?NG HI?N TH? =====
        Select Case kieuLoc
        
            Case "="
                r.range.Font.Hidden = Not matchFound
                
            Case "<>"
                r.range.Font.Hidden = matchFound
                
            Case "LIKE"
                r.range.Font.Hidden = Not matchFound
                
            Case "NOTLIKE"
                r.range.Font.Hidden = matchFound
                
            Case ">", ">=", "<", "<="
                r.range.Font.Hidden = Not matchFound
                
        End Select
        
    Next r
    
    Application.ScreenUpdating = True
    
End Sub
