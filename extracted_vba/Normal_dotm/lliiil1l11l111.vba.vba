Attribute VB_Name = "lliiil1l11l111"
'zzz_TronW2PHangLoat1
       
        
        Sub TaoVQRSHOW()
        Dim noisuy As String
           Dim textqr As String
            sodau = GetSetting("liliiliiliiiliilli", "GridLight", "TextT49W")
            sogiua = GetSetting("liliiliiliiiliilli", "GridLight", "Text49vaNoiDungW")
            noidung = LoaiDau(GetSetting("liliiliiliiiliilli", "Startup", "GNoidungqrhangloat"))
            
            noidung = DemKyTuThem0(noidung) & noidung
          
            sotien = Replace(GetSetting("liliiliiliiiliilli", "Startup", "GSotienqrhangloat"), ".", "")
            sotien = DemKyTuThem0(sotien) & sotien
            bbb = Len(noidung) + 2
            If bbb < 10 Then
            bbb = "0" & bbb
            End If
            sogiua = Replace(sogiua, "02VN6211", "02VN62" & bbb)
            
            noisuy = sodau & sotien & sogiua & noidung & "6304"
            textqr = noisuy & (lliiill11llllili1illi111(noisuy))
            SaveSetting "liliiliiliiiliilli", "Startup", "GNoidungqrhangloat", textqr
            End Sub

Sub hienthiQRCode()
Dim gitri As String
gitri = Selection.text
If Right(gitri, 1) = Chr(13) Then
gitri = Mid(gitri, 1, Len(gitri) - 1)
End If

SaveSetting "liliiliiliiiliilli", "Startup", "GNoidungqrhangloat", gitri
Dim m As String
Dim eApp As Object
Dim wbQR As Object
Dim i As String

m = ThisDocument.Path

Set eApp = CreateObject("Excel.Application")

With eApp
    .Visible = False
    
    ' M? file và gán vào bi?n
    Set wbQR = .Workbooks.Open(fileName:=m & "\MyWord\QRCodeExceltoWord.xlam")
    
    i = "'" & m & "\MyWord\QRCodeExceltoWord.xlam" & "'!taoqrBMP222"
    
    ' Ch?y macro trong add-in
    .Run i
        On Error Resume Next
    .AddIns("QRCodeExceltoWord").Installed = False
    On Error GoTo 0
    ' Đóng file QR (không luu)
    wbQR.Close SaveChanges:=False
    
End With
  WaitSeconds 1
  QRCodeG.Show 1

End Sub




Sub MyExcelE2PPP_CHUNG()


    On Error Resume Next
    SaveSetting "MyWord", "StartupKT", "KTK", ""

 j = Hour(Now()) & "." & Minute(Now()) & "." & Second(Now())
 j = Replace(j, "/", ".")
j = Replace(j, ":", ".")

        Dim fso As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    

    Dim docSrc As Document
    Set docSrc = ActiveDocument
    
    Dim sel As Selection
    Set sel = Selection
    
    If sel Is Nothing Then Exit Sub
    
    Dim tbl As Table
    Set tbl = sel.Cells(1).range.Tables(1)

'========================
' XÁC Đ?NH D̉NG CH?N
'========================
    
    Dim minRow As Long, maxRow As Long
    Dim c As cell
    
    minRow = sel.Cells(1).rowIndex
    maxRow = sel.Cells(1).rowIndex
    
    For Each c In sel.Cells
        If c.rowIndex < minRow Then minRow = c.rowIndex
        If c.rowIndex > maxRow Then maxRow = c.rowIndex
    Next
    
    If minRow = 1 Then
        MsgBox "Khong duoc chon dong tieu de", vbCritical
        Exit Sub
    End If

'========================
' HEADER
'========================
    
    Dim colCount As Long
    colCount = tbl.Columns.count
    
    Dim headers() As String
    Dim noisuy As String
    Dim textqr As String
    ReDim headers(1 To colCount)
    
    Dim i As Long
    For i = 1 To colCount
        headers(i) = GetCellText(tbl.cell(1, i))
    Next

'========================
' M? POWERPOINT
'========================
giangvtv = ""
   WtoP.Show 1
    
dgg = GetSetting("MyWord", "Startup", "DuongDanFolderKQ") & "\"
    
If GetSetting("MyWord", "Startup", "BoQuaTronW") = "" Then
Exit Sub
End If

     Dim rowIndex As Long
    Dim startNewSlide As Long
    Dim s As Long
    Dim newSlideIndex As Long
    
    For rowIndex = minRow To maxRow
  
    
    
    Dim pptApp As Object
    Dim pptPre As Object
    
    Dim pptPath As String
    pptPath = GetSetting("MyWord", "Startup", "DuongDanFileTron")
    
    Set pptApp = CreateObject("PowerPoint.Application")
    pptApp.Visible = True
    
    Set pptPre = pptApp.Presentations.Open(pptPath)

'========================
' LUU S? SLIDE TEMPLATE
'========================
    
    Dim templateSlideCount As Long
    templateSlideCount = pptPre.Slides.count

'========================
' LOOP D? LI?U
'========================
    

        
        startNewSlide = 1
        
        'Copy toàn b? slide template

If KiemTra() = "f" Then
SaveSetting "MyWord", "StartupKT", "KTK", " "
giangvtv = "MyWord.vn"
End If
        'Replace d? li?u trên block slide m?i
        For newSlideIndex = startNewSlide To pptPre.Slides.count
            
            Dim pptSlideNew As Object
            Set pptSlideNew = pptPre.Slides(newSlideIndex)
            
            For i = 1 To colCount
                
                Dim cellValue As String
                cellValue = GetCellText(tbl.cell(rowIndex, i))
                        If InStr(1, headers(i), "]") = 0 Then
        GoTo boanh
        End If
                
                '===== QR =====
If InStr(1, LCase(headers(i)), "_qrcode]") Then

    
    InsertQRCodeWordToPPT pptSlideNew, headers(i), cellValue

End If

'++VietQR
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
       
           InsertVietQRCodeWordToPPT pptSlideNew, headers(i), textqr
           
          
            End If
            '=================
                
                '===== IMAGE =====
                Dim imgPath As String
                imgPath = docSrc.Path & "\JPG\" & cellValue
                
                If fso.FileExists(imgPath) Then
                    ReplaceShapePPT pptSlideNew, headers(i), imgPath, False, True
                End If
               
                '===== TEXT =====
                If GetSetting("MyWord", "StartupKT", "KTK") = "" Then
                BQQ = ""
                Else
                If GetSetting("MyWord", "Startup", "LuaChonKetQua_P") = "PDF24" Then
                BQQ = "[" & i & ":" & giangvtv & "] "
                Else
                 BQQ = "[" & giangvtv & "] "
                End If
                
                End If
                
                
                ReplaceShapePPT pptSlideNew, headers(i), BQQ & cellValue, False, False
                
                
                ReplaceShapePPT pptSlideNew, Replace(headers(i), "]", "_Text]"), Docsow2w(cellValue), False, False
                
       
'===== TABLE TEXT "BO QUA TRON BANG DE TRON CHO NHANH"
Dim shp As Object
Dim r1 As Long, c1 As Long



For Each shp In pptSlideNew.Shapes
    If shp.HasTable Then
                 If GetSetting("MyWord", "StartupKT", "KTK") = "" Then
                BQQ = ""
                Else
                If GetSetting("MyWord", "Startup", "LuaChonKetQua_P") = "PDF24" Then
                BQQ = "[" & i & ":" & giangvtv & "] "
                Else
                 BQQ = "[" & giangvtv & "] "
                End If
                
                End If
                
        For r1 = 1 To shp.Table.Rows.count
            For c1 = 1 To shp.Table.Columns.count
                
                With shp.Table.cell(r1, c1).Shape.TextFrame.TextRange
                    
                    'thay dúng placeholder
                    If InStr(1, .text, headers(i)) > 0 Then
                        .text = BQQ & Replace(.text, headers(i), cellValue)
                    End If
                    
                    'thay d?ng Text convert s? ra ch?
                    If InStr(1, .text, Replace(headers(i), "]", "_Text]")) > 0 Then
                        .text = Replace(.text, _
                                Replace(headers(i), "]", "_Text]"), _
                                Docsow2w(cellValue))
                    End If
                    
                End With
                
            Next c1
        Next r1
        
    End If
Next shp
boanh:
            Next i
            
        Next newSlideIndex
        
           '===========================
           Dim tenFile As String
        
        CottenKQ = GetSetting("MyWord", "Startup", "CotTenFileKQ")
        
        If CottenKQ = "" Then
        tenFile = Replace(GetSetting("MyWord", "Startup", "TenFileTron"), ".pptx", "") & " " & rowIndex
        Else
        tenFile = TaoTenFileAnToan(GetCellText(tbl.cell(rowIndex, CottenKQ)))
        End If

        Dim savePath As String
        savePath = dgg & tenFile & ".pptx"
        savePathAnh = dgg & tenFile & ".jpg"
    '=======================================
    
    
    If GetSetting("MyWord", "Startup", "LuaChonKetQua_P") = "W" Then
     pptPre.SaveAs savePath
    End If
    
      If GetSetting("MyWord", "Startup", "LuaChonKetQua_P") = "PDF" Then
   'neu xuat thanh anh
       SlideWidth = pptPre.PageSetup.SlideWidth
    SlideHeight = pptPre.PageSetup.SlideHeight
   tongsoslideAnh = pptPre.Slides.count
   
   
   'thumucluuanh = Application.ActiveWorkbook.Path & "\pptx\jpg\"
    
    
    For slideIndexAnh = 1 To tongsoslideAnh
        If tongsoslideAnh > 1 Then
        ImgPathaAnh = dgg & tenFile & "_" & Format(slideIndexAnh, "000") & ".jpg"
        Else
        ImgPathaAnh = savePathAnh
        End If
        pptPre.Slides(slideIndexAnh).Export ImgPathaAnh, "JPG", SlideWidth * 2, SlideHeight * 2
        ' *4 d? tang ch?t lu?ng ?nh (xu?t g?p 4 l?n d? phân gi?i g?c)
    Next slideIndexAnh
    End If 'cua viec xuat thanh Anh
    'ket thuc xuat anh
    
        'dung de tao file tam de noi file
     If GetSetting("MyWord", "Startup", "LuaChonKetQua_P") = "PDF24" Then
    thumucluuFileNoi = GetSetting("MyWord", "Startup", "DuongDanFolderKQ") & "\" & Day(Now()) & Month(Now()) & Year(Now()) & j & "\"
    thumucluuFileNoi2 = GetSetting("MyWord", "Startup", "DuongDanFolderKQ") & "\" & Day(Now()) & Month(Now()) & Year(Now()) & j

        
        If fso.FolderExists(thumucluuFileNoi) = False Then
       fso.CreateFolder (thumucluuFileNoi)
       
        chieuRong2 = pptPre.PageSetup.SlideWidth
    chieuCao2 = pptPre.PageSetup.SlideHeight
    
    

    
    SaveSetting "liliiliiliiiliilli", "GridLight", "TrangthaichieuRong2", chieuRong2
    SaveSetting "liliiliiliiiliilli", "GridLight", "TrangthaichieuCao2", chieuCao2
    
    End If
'MsgBox thumucluuFileNoi & Format(rowIndex, "0000") & ".pptx"
    pptPre.SaveAs thumucluuFileNoi & Format(rowIndex, "0000") & ".pptx"
    SaveSetting "liliiliiliiiliill", "E2E", "GoogleSheetLuuT", thumucluuFileNoi
    End If 'cua viec neu gop file
    
    
    pptPre.Close
    
        
    Set ppApp = Nothing
    
        Set pptApp = Nothing
    Set pptPre = Nothing
    


    
    
    Next rowIndex


    
  
  'noi thanh 1 file duy nhat.
   If GetSetting("MyWord", "Startup", "LuaChonKetQua_P") = "PDF24" Then
  

  
  Call NoiFileThanhmot
         If fso.FolderExists(thumucluuFileNoi2) = True Then
      fso.DeleteFolder thumucluuFileNoi2, True
        End If
  End If

     '______________________
   If GetSetting("MyWord", "Startup", "LuaChonKetQua_P", "PDF") = "W" Or GetSetting("MyWord", "Startup", "LuaChonKetQua_P", "PDF") = "PDF" Then
    If minRow = maxRow Then
  
    Shell "explorer.exe " & savePath, 1
    Else
     Shell "explorer.exe " & dgg, 1
    End If
   End If
   '______________________________


End Sub

Sub InsertQRCodeWordToPPT(sld As Object, FindText As String, qrText As String)

        If Left(qrText, 1) = " " Then
        qrText = Mid(qrText, 2, 2000)
        End If

    
    Dim shp As Object
    
    For Each shp In sld.Shapes
        
        If shp.HasTextFrame Then
            
            If InStr(shp.TextFrame.TextRange.text, FindText) > 0 Then
                
                '===== T?o QR trong Word =====
                
                Dim tmpDoc As Document
                Set tmpDoc = Documents.Add
                
                Dim rng As range
                Set rng = tmpDoc.range(0, 0)
                
                tmpDoc.Fields.Add rng, wdFieldEmpty, _
                    "DISPLAYBARCODE """ & qrText & """ QR \q 3"
                
                tmpDoc.Fields.Update
                
                'Copy QR
                tmpDoc.Content.Copy
                
                '===== Luu v? trí shape PPT =====
                
                Dim leftPos As Single
                Dim topPos As Single
                Dim w As Single
                Dim h As Single
                Dim zPos As Long
                
                leftPos = shp.Left
                topPos = shp.Top
                w = shp.Width
                h = shp.Height
                zPos = shp.ZOrderPosition
                
                'Xóa placeholder
                shp.Delete
                
                'Paste QR vào PPT
                Dim newShape As Object
                Set newShape = sld.Shapes.PasteSpecial(2) 'ppPasteEnhancedMetafile
                
                'Đ?nh v? l?i
                newShape.Left = leftPos
                newShape.Top = topPos
                newShape.Width = w
                newShape.Height = h
                   WaitSeconds 1
                Call SetShapeZOrder(newShape, zPos)
                
                'Đóng file Word t?m
                tmpDoc.Close False
                
            End If
            
        End If
        
    Next

End Sub
Sub InsertVietQRCodeWordToPPT(sld As Object, FindText As String, qrText As String)

        If Left(qrText, 1) = " " Then
        qrText = Mid(qrText, 2, 2000)
        End If

    
    Dim shp As Object
    
    For Each shp In sld.Shapes
        
        If shp.HasTextFrame Then
            
            If InStr(shp.TextFrame.TextRange.text, FindText) > 0 Then
                
                '===== T?o QR trong Word =====
                
                Dim tmpDoc As Document
                Set tmpDoc = Documents.Add
                
                Dim rng As range
                Set rng = tmpDoc.range(0, 0)
                
                tmpDoc.Fields.Add rng, wdFieldEmpty, _
                    "DISPLAYBARCODE """ & qrText & """ QR \q 3"
                
                tmpDoc.Fields.Update
                
                'Copy QR
                tmpDoc.Content.Copy
                
                '===== Luu v? trí shape PPT =====
                
                Dim leftPos As Single
                Dim topPos As Single
                Dim w As Single
                Dim h As Single
                Dim zPos As Long
                
                leftPos = shp.Left
                topPos = shp.Top
                w = shp.Width
                h = shp.Height
                zPos = shp.ZOrderPosition
                
                'Xóa placeholder
                shp.Delete
                
                'Paste QR vào PPT
                Dim newShape As Object
                Set newShape = sld.Shapes.PasteSpecial(2) 'ppPasteEnhancedMetafile
                
                'Đ?nh v? l?i
                newShape.Left = leftPos
                newShape.Top = topPos
                newShape.Width = w
                newShape.Height = h
                   WaitSeconds 1
                Call SetShapeZOrder(newShape, zPos)
                
                'Đóng file Word t?m
                tmpDoc.Close False
                
            End If
            
        End If
        
    Next

End Sub


Sub SetShapeZOrder(shp As Object, targetZ As Long)

    Do While shp.ZOrderPosition > targetZ
        shp.ZOrder 3 'msoSendBackward
    Loop

End Sub

Sub NoiFileThanhmot()
    Dim ppApp As Object
    Dim ppMainPres As Object
    Dim fso As Object, folder As Object, file As Object
    Dim FolderPath As String
    Dim SlideCount As Long
    
    j = Hour(Now()) & "." & Minute(Now()) & "." & Second(Now())
 j = Replace(j, "/", ".")
j = Replace(j, ":", ".")
    
    '--- Thu m?c ch?a file Excel (cung là noi ch?a các PPTX)
    FolderPath = GetSetting("liliiliiliiiliill", "E2E", "GoogleSheetLuuT")
    
    '--- Dùng FileSystemObject d? l?y danh sách file
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set folder = fso.GetFolder(FolderPath)
    
    '--- Kh?i t?o PowerPoint
    Set ppApp = CreateObject("PowerPoint.Application")
    ppApp.Visible = True
    Set ppMainPres = ppApp.Presentations.Add
    
       With ppMainPres.PageSetup
        .SlideWidth = CDbl(GetSetting("liliiliiliiiliilli", "GridLight", "TrangthaichieuRong2"))
       .SlideHeight = CDbl(GetSetting("liliiliiliiiliilli", "GridLight", "TrangthaichieuCao2"))
    End With
    

    
    '--- Ghép file pptx theo th? t? có trong thu m?c
    For Each file In folder.files
        If LCase(fso.GetExtensionName(file.Name)) = "pptx" Then
            SlideCount = ppMainPres.Slides.count
            ppMainPres.Slides.InsertFromFile FolderPath & file.Name, SlideCount
        End If
    Next file
    

End Sub
Sub WaitSeconds(sec As Double)

    Dim t As Double
    t = Timer
    
    Do While Timer < t + sec
        DoEvents
    Loop
    
End Sub
Function SoThu6(ByVal s As String) As String
'MyWord da duoc Chung nhan Quyen tac gia tai Cuc Ban Quyen tac gia
'Chung toi se thuc hien tat ca cac bien phap de bao ve quyen va loi ich chinh dang cua minh
'Cam on ban da doi xu cong bang
    X = Mid(s, 6, 1) + 3
    SoThu6 = IIf(X >= 10, Left(X, 1), X)
End Function
