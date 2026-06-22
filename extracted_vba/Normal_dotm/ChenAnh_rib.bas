Attribute VB_Name = "ChenAnh_rib"


Sub ThemAnhVuaOTI(control As IRibbonControl)

    Dim tbl As Table
    Dim startCell As cell
    Dim fd As FileDialog
    Dim imgPath As String
    Dim fso As Object
    Dim insertIndex As Long
    Dim totalCells As Long
    Dim i As Long
    
    If Not Selection.Information(wdWithInTable) Then
        MsgBox "Vui ḷng d?t con tr? trong ô c?a b?ng.", vbExclamation
        Exit Sub
    End If
    
    Set startCell = Selection.Cells(1)
    Set tbl = Selection.Tables(1)
    
    ' ===== TÍNH V? TRÍ Ô B?T Đ?U =====
    insertIndex = (startCell.rowIndex - 1) * tbl.Columns.count + startCell.ColumnIndex
    totalCells = tbl.range.Cells.count
    
    ' ===== CH?N ?NH =====
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "Ch?n ?nh d? chèn"
        .Filters.Clear
        .Filters.Add "Image Files", "*.jpg; *.jpeg; *.png; *.bmp"
        .InitialFileName = ActiveDocument.Path & "\JPG\"
        .AllowMultiSelect = True
        If .Show <> -1 Then Exit Sub
    End With
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    tbl.AllowAutoFit = False
    
    ' ===== 1 ?NH =====
    If fd.SelectedItems.count = 1 Then
        
        imgPath = fd.SelectedItems(1)
        If fso.FileExists(imgPath) Then
            ChenAnhTiLe tbl.range.Cells(insertIndex), imgPath
        End If
        Exit Sub
        
    End If
    
    ' ===== NHI?U ?NH =====
    For i = 1 To fd.SelectedItems.count
        
        If insertIndex > totalCells Then Exit For
        
        imgPath = fd.SelectedItems(i)
        
        If fso.FileExists(imgPath) Then
            ChenAnhTiLe tbl.range.Cells(insertIndex), imgPath
        End If
        
        insertIndex = insertIndex + 1
        
    Next i

End Sub
Private Sub ChenAnhTiLe(cel As cell, imgPath As String)

    Dim rng As range
    Dim ish As InlineShape
    Dim maxW As Single, maxH As Single
    Dim scaleW As Double, scaleH As Double
    
    cel.HeightRule = wdRowHeightExactly
    
    ' Xóa n?i dung cu
    cel.range.text = ""
    Set rng = cel.range
    rng.End = rng.End - 1
    
    ' Chèn ?nh
    Set ish = rng.InlineShapes.AddPicture(imgPath, False, True)
    
    ish.LockAspectRatio = True
    cel.VerticalAlignment = wdCellAlignVerticalCenter
    rng.ParagraphFormat.Alignment = wdAlignParagraphCenter
    
    ' Kích thu?c t?i da trong ô
    maxW = cel.Width - 2
    maxH = cel.Height - 2
    
    ' Tính t? l? scale
    scaleW = maxW / ish.Width
    scaleH = maxH / ish.Height
    
    If scaleW < scaleH Then
        ish.Width = maxW
    Else
        ish.Height = maxH
    End If
    
End Sub

Sub ThemAnhVuaO(control As IRibbonControl)

    Dim tbl As Table
    Dim startCell As cell
    Dim fd As FileDialog
    Dim imgPath As String
    Dim fso As Object
    Dim i As Long
    Dim insertIndex As Long
    Dim totalCells As Long
    
    If Not Selection.Information(wdWithInTable) Then
        MsgBox "Vui ḷng d?t con tr? trong ô c?a b?ng.", vbExclamation
        Exit Sub
    End If
    
    Set startCell = Selection.Cells(1)
    Set tbl = Selection.Tables(1)
    
    ' ===== TÍNH INDEX ĐÚNG CHO WORD =====
    insertIndex = (startCell.rowIndex - 1) * tbl.Columns.count + startCell.ColumnIndex
    totalCells = tbl.range.Cells.count
    
    ' Ch?n ?nh
    Set fd = Application.FileDialog(msoFileDialogFilePicker)
    With fd
        .Title = "Ch?n ?nh d? chèn"
        .Filters.Clear
        .Filters.Add "Image Files", "*.jpg; *.jpeg; *.png; *.bmp"
        .AllowMultiSelect = True
        .InitialFileName = ActiveDocument.Path & "\JPG\"
        If .Show <> -1 Then Exit Sub
    End With
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    tbl.AllowAutoFit = False
    
    ' ===== N?u 1 ?nh =====
    If fd.SelectedItems.count = 1 Then
        
        imgPath = fd.SelectedItems(1)
        If fso.FileExists(imgPath) Then
            Call ChenAnhVaoCell(tbl.range.Cells(insertIndex), imgPath)
        End If
        
        Exit Sub
    End If
    
    ' ===== N?u nhi?u ?nh =====
    For i = 1 To fd.SelectedItems.count
        
        If insertIndex > totalCells Then Exit For
        
        imgPath = fd.SelectedItems(i)
        If fso.FileExists(imgPath) Then
            Call ChenAnhVaoCell(tbl.range.Cells(insertIndex), imgPath)
        End If
        
        insertIndex = insertIndex + 1
        
    Next i

End Sub
Private Sub ChenAnhVaoCell(cel As cell, imgPath As String)

    Dim rng As range
    Dim ish As InlineShape
    
    ' Gi? chi?u cao ḍng c? d?nh
    cel.HeightRule = wdRowHeightExactly
    
    ' Xóa n?i dung cu
    cel.range.text = ""
    Set rng = cel.range
    rng.End = rng.End - 1
    
    ' Xóa padding
    cel.TopPadding = 0
    cel.BottomPadding = 0
    cel.LeftPadding = 0
    cel.RightPadding = 0
    
    rng.ParagraphFormat.SpaceBefore = 0
    rng.ParagraphFormat.SpaceAfter = 0
    rng.ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
    rng.ParagraphFormat.Alignment = wdAlignParagraphCenter
    
    ' Chèn ?nh
    Set ish = rng.InlineShapes.AddPicture(imgPath, False, True)
    
    ' Cho phép kéo giăn
    ish.LockAspectRatio = False
    
    ' Resize full ô
    ish.Width = cel.Width
    ish.Height = cel.Height
    
    ' Can gi?a d?c
    cel.VerticalAlignment = wdCellAlignVerticalCenter
    
End Sub

Sub ChenAHL(control As IRibbonControl)

    Dim tbl As Table
    Dim celName As cell
    Dim celTarget As cell
    Dim rngInsert As range
    Dim ish As InlineShape
    Dim fso As Object
    Dim FolderPath As String
    Dim imgPath As String
    Dim tenAnh As String
    Dim colInsert As Long
    Dim i As Long
    Dim maxW As Single, maxH As Single
    
    ' Ki?m tra có ch?n trong b?ng không
    If Not Selection.Information(wdWithInTable) Then
        MsgBox "Vui ḷng ch?n các ô ch?a tên ?nh.", vbExclamation
        Exit Sub
    End If
    
    Set tbl = Selection.Tables(1)
    
    ' ==== T̀M C?T CÓ D̉NG 1 CH?A _JPG ====
    colInsert = 0
    
    For i = 1 To tbl.Columns.count
        If InStr(1, _
            Replace(tbl.cell(1, i).range.text, Chr(13) & Chr(7), ""), _
            "_JPG", vbTextCompare) > 0 Then
            
            colInsert = i
            Exit For
        End If
    Next i
    
    If colInsert = 0 Then
        MsgBox "Không t́m th?y c?t có ḍng d?u ch?a _JPG.", vbCritical
        Exit Sub
    End If
    
    ' ==== THU M?C JPG ====
    FolderPath = ActiveDocument.Path & "\JPG\"
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    If Not fso.FolderExists(FolderPath) Then
        MsgBox "Không t́m th?y thu m?c JPG.", vbCritical
        Exit Sub
    End If
    
    Application.ScreenUpdating = False
    tbl.AllowAutoFit = False
    
    ' ==== DUY?T T?NG Ô TÊN ?NH ====
    For Each celName In Selection.Cells
        
        tenAnh = Replace(celName.range.text, Chr(13) & Chr(7), "")
        
        If tenAnh <> "" Then
            
            imgPath = FolderPath & tenAnh
            
            If fso.FileExists(imgPath) Then
                
                Set celTarget = tbl.cell(celName.rowIndex, colInsert)
                
                celTarget.range.text = ""
                Set rngInsert = celTarget.range
                rngInsert.End = rngInsert.End - 1
                
                Set ish = rngInsert.InlineShapes.AddPicture(imgPath, False, True)
                
                celTarget.VerticalAlignment = wdCellAlignVerticalCenter
                ish.LockAspectRatio = True
                
                maxW = celTarget.Width - 2
                maxH = celTarget.Height - 2
                
                If (maxW / ish.Width) < (maxH / ish.Height) Then
                    ish.Width = maxW
                Else
                    ish.Height = maxH
                End If
                
            End If
            
        End If
        
    Next celName
    
    Application.ScreenUpdating = True
    
    

End Sub

Sub ChenAnhHangLoatVuaKhitO(control As IRibbonControl)

    Dim tbl As Table
    Dim selCells As Cells
    Dim celName As cell
    Dim celTarget As cell
    Dim rngInsert As range
    Dim ish As InlineShape
    Dim fso As Object
    Dim FolderPath As String
    Dim imgPath As String
    Dim tenAnh As String
    Dim colInsert As Long
    Dim i As Long
    
    ' Ph?i luu file tru?c
    If ActiveDocument.Path = "" Then
        MsgBox "Vui ḷng luu file tru?c.", vbExclamation
        Exit Sub
    End If
    
    If Not Selection.Information(wdWithInTable) Then
        MsgBox "Vui ḷng ch?n các ô ch?a tên ?nh.", vbExclamation
        Exit Sub
    End If
    
    Set tbl = Selection.Tables(1)
    Set selCells = Selection.Cells
    
    ' ==== T̀M C?T CÓ _JPG ====
    For i = 1 To tbl.Columns.count
        If InStr(1, Replace(tbl.cell(1, i).range.text, Chr(13) & Chr(7), ""), _
                 "_JPG", vbTextCompare) > 0 Then
            colInsert = i
            Exit For
        End If
    Next i
    
    If colInsert = 0 Then
        MsgBox "Không t́m th?y c?t có _JPG.", vbCritical
        Exit Sub
    End If
    
    FolderPath = ActiveDocument.Path & "\JPG\"
    
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    If Not fso.FolderExists(FolderPath) Then
        MsgBox "Không t́m th?y thu m?c JPG.", vbCritical
        Exit Sub
    End If
    
    Application.ScreenUpdating = False
    tbl.AllowAutoFit = False
    
    ' ==== DUY?T T?NG Ô ====
    For i = 1 To selCells.count
        
        Set celName = selCells(i)
        
        ' Làm s?ch tên
        tenAnh = celName.range.text
        tenAnh = Replace(tenAnh, Chr(13), "")
        tenAnh = Replace(tenAnh, Chr(7), "")
        tenAnh = Trim(tenAnh)
        
        If tenAnh <> "" Then
            
            imgPath = FolderPath & tenAnh
            
            If fso.FileExists(imgPath) Then
                
                Set celTarget = tbl.cell(celName.rowIndex, colInsert)
                
                ' Khóa chi?u cao ḍng
                celTarget.row.HeightRule = wdRowHeightExactly
                
                ' Xóa n?i dung cu
                celTarget.range.text = ""
                Set rngInsert = celTarget.range
                rngInsert.End = rngInsert.End - 1
                
                ' Xóa padding d? ?nh ph? kín
                celTarget.TopPadding = 0
                celTarget.BottomPadding = 0
                celTarget.LeftPadding = 0
                celTarget.RightPadding = 0
                
                rngInsert.ParagraphFormat.SpaceBefore = 0
                rngInsert.ParagraphFormat.SpaceAfter = 0
                rngInsert.ParagraphFormat.LineSpacingRule = wdLineSpaceSingle
                rngInsert.ParagraphFormat.Alignment = wdAlignParagraphCenter
                
                ' Chèn ?nh
                Set ish = rngInsert.InlineShapes.AddPicture(imgPath, False, True)
                
                ' Cho phép kéo giăn full ô
                ish.LockAspectRatio = False
                
                ish.Width = celTarget.Width
                ish.Height = celTarget.Height
                
                celTarget.VerticalAlignment = wdCellAlignVerticalCenter
                
            End If
            
        End If
        
    Next i
    
    Application.ScreenUpdating = True

End Sub

