Attribute VB_Name = "DinhDang_rib"
Sub FileOpenP(control As IRibbonControl)
Shell Environ("windir") & "\Explorer.exe " & ActiveDocument.Path, vbMaximizedFocus
End Sub
Sub DinhDangA4(control As IRibbonControl)
    With ActiveDocument.PageSetup
        .PaperSize = wdPaperA4
        
        .TopMargin = CentimetersToPoints(2)
        .BottomMargin = CentimetersToPoints(2)
        .LeftMargin = CentimetersToPoints(3)
        .RightMargin = CentimetersToPoints(1.5)
    End With

    ' Áp d?ng font và c? ch? cho toàn b? van b?n
    With ActiveDocument.Content.Font
        .Name = "Times New Roman"
        .Size = 14
    End With

    MsgBox "Da chinh thanh Kho A4, le tren 2cm, le duoi 2cm, trai 3cm, phai 1.5cm; font Time New Roman, size 14", vbInformation
End Sub

Sub Dinh_dang(control As IRibbonControl)
'
' Macro1 Macro
'
'

   On Error Resume Next
Selection.range.ListFormat.RemoveNumbers NumberType:=wdNumberParagraph
Selection.range.ListFormat.RemoveNumbers NumberType:=wdNumberParagraph
Selection.range.ListFormat.RemoveNumbers NumberType:=wdNumberParagraph

    May_cham = InputBox("Nhap So (vd: 1 hoac 1.1 hoac 1.1.1) ")
    If Len(May_cham) = 0 Then
    'do nothing
    Else
    
    If May_cham = "+" Then
    Call Dau_cong
    Call Daucong2
    Else
      If May_cham = "-" Then
      Call Dau_tru12
      Call Daucong2
         Else
         If May_cham = "MD" Then
         Call Mac_dinh1
            Else
            
                 'Neu la so thi them 4.1 4.2 ...-------------------
                 With ListGalleries(wdNumberGallery).ListTemplates(1).ListLevels(1)
        '.NumberFormat = May_cham & ".%1"
         .NumberFormat = May_cham & "."
            
  ' Dinh dang vung duoc danh dau
    
     Selection.ParagraphFormat.Alignment = wdAlignParagraphJustify
    With Selection.ParagraphFormat
        .SpaceBefore = 0
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .LineUnitBefore = 0
    End With
    With Selection.ParagraphFormat
        .SpaceBefore = 0
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .LineUnitBefore = 0
    End With
    With Selection.ParagraphFormat
        .SpaceBefore = 6
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .LineUnitBefore = 0
    End With
    With Selection.ParagraphFormat
        .SpaceBeforeAuto = False
        .SpaceAfter = 6
        .SpaceAfterAuto = False
        .LineUnitAfter = 0
    End With
    With Selection.ParagraphFormat
    .SpaceBefore = 6
            .SpaceAfter = 6
        .FirstLineIndent = CentimetersToPoints(1)
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .LineSpacingRule = wdLineSpaceExactly
        .LineSpacing = 17
    End With

    
    '-----------------------
        
        
        .TrailingCharacter = wdTrailingTab
        .NumberStyle = wdListNumberStyleArabic
        .NumberPosition = CentimetersToPoints(0.63)
        .Alignment = wdListLevelAlignLeft
        .TextPosition = CentimetersToPoints(1.27)
        .TabPosition = wdUndefined
        .ResetOnHigher = 0
        .StartAt = 1

    End With
    ListGalleries(wdNumberGallery).ListTemplates(1).Name = ""
    Selection.range.ListFormat.ApplyListTemplateWithLevel ListTemplate:= _
        ListGalleries(wdNumberGallery).ListTemplates(1), ContinuePreviousList:= _
        False, ApplyTo:=wdListApplyToSelection, DefaultListBehavior:= _
        wdWord10ListBehavior
    With Selection.ParagraphFormat
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .FirstLineIndent = CentimetersToPoints(-1.27)
    End With
    With Selection.ParagraphFormat
        .LeftIndent = CentimetersToPoints(1)
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
    End With
    With Selection.ParagraphFormat
        .LineSpacingRule = wdLineSpaceExactly
        .LineSpacing = 17
         .SpaceBefore = 6
            .SpaceAfter = 6
        .FirstLineIndent = CentimetersToPoints(-1)
        .CollapsedByDefault = False
    End With
Call Daucong2
                 
            

End If
End If
End If
End If
Selection.Style.NoSpaceBetweenParagraphsOfSameStyle = False
End Sub

    
Sub Dau_cong(control As IRibbonControl)
    Dim para As Paragraph
    Dim txt As String
    
    For Each para In Selection.Paragraphs
        
        txt = Trim(para.range.text)
        
        ' B? kư t? cu?i do?n (Chr(13))
        txt = Replace(txt, Chr(13), "")
        
        ' N?u chua b?t d?u b?ng d?u +
        If Left(txt, 1) <> "+" Then
            
            para.range.InsertBefore "+ "
            
        End If
        
    Next para
End Sub





Sub XoaTuDauMoiDong()

    Dim i As Long
    Dim rng As range
    Dim txt As String
    Dim pos As Long
    
    For i = Selection.Paragraphs.count To 1 Step -1
        
        Set rng = Selection.Paragraphs(i).range
        rng.End = rng.End - 1 ' b? kư t? xu?ng ḍng
        
        txt = Trim(rng.text)
        
        pos = InStr(txt, " ")
        
        If pos > 0 Then
            rng.text = Mid(txt, pos + 1)
        Else
            rng.text = ""
        End If
        
    Next i

End Sub




Sub Dau_tru(control As IRibbonControl)
    Dim para As Paragraph
    Dim txt As String
    
    For Each para In Selection.Paragraphs
        
        txt = Trim(para.range.text)
        
        ' B? kư t? cu?i do?n (Chr(13))
        txt = Replace(txt, Chr(13), "")
        
        ' N?u chua b?t d?u b?ng d?u +
        If Left(txt, 1) <> "-" Then
            
            para.range.InsertBefore "- "
            
        End If
        
    Next para
End Sub
Sub Dau_tru12()

On Error Resume Next
Selection.range.ListFormat.RemoveNumbers NumberType:=wdNumberParagraph
Selection.range.ListFormat.RemoveNumbers NumberType:=wdNumberParagraph
Selection.range.ListFormat.RemoveNumbers NumberType:=wdNumberParagraph

' Dinh dang vung duoc danh dau
    'Selection.ClearFormatting
    Selection.range.ListFormat.RemoveNumbers NumberType:=wdNumberParagraph
     Selection.ParagraphFormat.Alignment = wdAlignParagraphJustify
    With Selection.ParagraphFormat
        .SpaceBefore = 0
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .LineUnitBefore = 0
    End With
    With Selection.ParagraphFormat
        .SpaceBefore = 0
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .LineUnitBefore = 0
    End With
    With Selection.ParagraphFormat
        .SpaceBefore = 6
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .LineUnitBefore = 0
    End With
    With Selection.ParagraphFormat
        .SpaceBeforeAuto = False
        .SpaceAfter = 6
        .SpaceAfterAuto = False
        .LineUnitAfter = 0
    End With
    With Selection.ParagraphFormat
    .SpaceBefore = 6
            .SpaceAfter = 6
        .FirstLineIndent = CentimetersToPoints(1)
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .LineSpacingRule = wdLineSpaceExactly
        .LineSpacing = 17

    End With
    
    '--------
    
    
    '-----------------------
'
    With ListGalleries(wdBulletGallery).ListTemplates(1).ListLevels(1)
        .NumberFormat = "-"
        .TrailingCharacter = wdTrailingTab
        .NumberStyle = wdListNumberStyleBullet
        .NumberPosition = CentimetersToPoints(0.63)
        .Alignment = wdListLevelAlignLeft
        .TextPosition = CentimetersToPoints(1.27)
        .TabPosition = wdUndefined
        .ResetOnHigher = 0
        .StartAt = 1
        With .Font
            .Bold = wdUndefined
            .Italic = wdUndefined
            .StrikeThrough = wdUndefined
            .Subscript = wdUndefined
            .Superscript = wdUndefined
            .Shadow = wdUndefined
            .Outline = wdUndefined
            .Emboss = wdUndefined
            .Engrave = wdUndefined
            .AllCaps = wdUndefined
            .Hidden = wdUndefined
            .Underline = wdUndefined
            .color = wdUndefined
            .Size = wdUndefined
            .Animation = wdUndefined
            .DoubleStrikeThrough = wdUndefined
            .Name = "Times New Roman"
           
        End With
        .LinkedStyle = ""
    End With
    ListGalleries(wdBulletGallery).ListTemplates(1).Name = ""
    Selection.range.ListFormat.ApplyListTemplateWithLevel ListTemplate:= _
        ListGalleries(wdBulletGallery).ListTemplates(1), ContinuePreviousList:= _
        False, ApplyTo:=wdListApplyToSelection, DefaultListBehavior:= _
        wdWord10ListBehavior
    With Selection.ParagraphFormat
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .FirstLineIndent = CentimetersToPoints(-1.27)
    End With
    With Selection.ParagraphFormat
        .LeftIndent = CentimetersToPoints(1)
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
    End With
    With Selection.ParagraphFormat
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .FirstLineIndent = CentimetersToPoints(-1)
        
    End With
    Selection.Style.NoSpaceBetweenParagraphsOfSameStyle = False
End Sub

Sub Mac_dinh(control As IRibbonControl)
Dim para As Paragraph
    Dim rng As range
    
    Set rng = Selection.range
    
    For Each para In rng.Paragraphs
        
        ' N?u KHÔNG n?m trong b?ng th́ m?i d?nh d?ng
        If para.range.Information(wdWithInTable) = False Then
            
            With para.Format
                
                .SpaceBeforeAuto = False
                .SpaceAfterAuto = False
                
                .LeftIndent = 0
                .FirstLineIndent = CentimetersToPoints(1)
                
                .SpaceBefore = 6
                .SpaceAfter = 6
                
                .LineSpacingRule = wdLineSpaceExactly
                .LineSpacing = 17
                
                .Alignment = wdAlignParagraphJustify
                
                ' Thêm Tab 1.5 cm
                .TabStops.Add _
                    Position:=CentimetersToPoints(1.5), _
                    Alignment:=wdAlignTabLeft, _
                    Leader:=wdTabLeaderSpaces
                    
            End With
            
        End If
        
    Next para
    
End Sub
Sub Mac_dinh1()


'
' Macro6 Macro
'
'
    'Selection.WholeStory
    'With ActiveDocument.Styles(wdStyleNormal).Font
        'If .NameFarEast = .NameAscii Then
          '  .NameAscii = ""
       ' End If
        '.NameFarEast = ""
    'End With
    Selection.ClearFormatting
    With ActiveDocument.PageSetup
        .LineNumbering.Active = False
        .Orientation = wdOrientPortrait
        .TopMargin = CentimetersToPoints(2)
        .BottomMargin = CentimetersToPoints(2)
        .LeftMargin = CentimetersToPoints(3)
        .RightMargin = CentimetersToPoints(2)
        .Gutter = CentimetersToPoints(0)
        .HeaderDistance = CentimetersToPoints(1.27)
        .FooterDistance = CentimetersToPoints(1.02)
        .PageWidth = CentimetersToPoints(21)
        .PageHeight = CentimetersToPoints(29.7)
        .FirstPageTray = wdPrinterDefaultBin
        .OtherPagesTray = wdPrinterDefaultBin
        .SectionStart = wdSectionNewPage
        .OddAndEvenPagesHeaderFooter = False
        .DifferentFirstPageHeaderFooter = False
        .VerticalAlignment = wdAlignVerticalTop
        .SuppressEndnotes = False
        .MirrorMargins = False
        .TwoPagesOnOne = False
        .BookFoldPrinting = False
        .BookFoldRevPrinting = False
        .BookFoldPrintingSheets = 1
        .GutterPos = wdGutterPosLeft
    End With
    Selection.ParagraphFormat.Alignment = wdAlignParagraphJustify
    With Selection.ParagraphFormat
        .SpaceBefore = 0
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .LineUnitBefore = 0
    End With
    With Selection.ParagraphFormat
        .SpaceBefore = 0
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .LineUnitBefore = 0
    End With
    With Selection.ParagraphFormat
        .SpaceBefore = 6
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .LineUnitBefore = 0
    End With
    With Selection.ParagraphFormat
        .SpaceBeforeAuto = False
        .SpaceAfter = 6
        .SpaceAfterAuto = False
        .LineUnitAfter = 0
    End With
    With Selection.ParagraphFormat
    .SpaceBefore = 6
            .SpaceAfter = 6
        .FirstLineIndent = CentimetersToPoints(1)
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .LineSpacingRule = wdLineSpaceExactly
        .LineSpacing = 17
    End With
    Selection.Font.Name = "Times New Roman"
    Selection.Font.Size = 14
End Sub

Sub Chu_a(control As IRibbonControl)
'
' Macro1 Macro
'
'

    
    May_cham = InputBox("Nhap Chu (vd: a hoac b) ")
    If Len(May_cham) = 0 Then
    'do nothing
    Else
    
    If May_cham = "+" Then
    Call Dau_cong
    Else
      If May_cham = "-" Then
      Call Dau_tru
         Else
         If May_cham = "MD" Then
         Call Mac_dinh
            Else
            
                 'Neu la so thi them 4.1 4.2 ...-------------------
                 With ListGalleries(wdNumberGallery).ListTemplates(1).ListLevels(1)
        '.NumberFormat = May_cham & ".%1"
         .NumberFormat = May_cham & ")"
            
  ' Dinh dang vung duoc danh dau
    Selection.ClearFormatting
     Selection.ParagraphFormat.Alignment = wdAlignParagraphJustify
    With Selection.ParagraphFormat
        .SpaceBefore = 0
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .LineUnitBefore = 0
    End With
    With Selection.ParagraphFormat
        .SpaceBefore = 0
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .LineUnitBefore = 0
    End With
    With Selection.ParagraphFormat
        .SpaceBefore = 6
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .LineUnitBefore = 0
    End With
    With Selection.ParagraphFormat
        .SpaceBeforeAuto = False
        .SpaceAfter = 6
        .SpaceAfterAuto = False
        .LineUnitAfter = 0
    End With
    With Selection.ParagraphFormat
    .SpaceBefore = 6
            .SpaceAfter = 6
        .FirstLineIndent = CentimetersToPoints(1)
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .LineSpacingRule = wdLineSpaceExactly
        .LineSpacing = 17
    End With
    Selection.Font.Name = "Times New Roman"
    Selection.Font.Size = 14
    
    '-----------------------
        
        
        .TrailingCharacter = wdTrailingTab
        .NumberStyle = wdListNumberStyleArabic
        .NumberPosition = CentimetersToPoints(0.63)
        .Alignment = wdListLevelAlignLeft
        .TextPosition = CentimetersToPoints(1.27)
        .TabPosition = wdUndefined
        .ResetOnHigher = 0
        .StartAt = 1

    End With
    ListGalleries(wdNumberGallery).ListTemplates(1).Name = ""
    Selection.range.ListFormat.ApplyListTemplateWithLevel ListTemplate:= _
        ListGalleries(wdNumberGallery).ListTemplates(1), ContinuePreviousList:= _
        False, ApplyTo:=wdListApplyToSelection, DefaultListBehavior:= _
        wdWord10ListBehavior
    With Selection.ParagraphFormat
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .FirstLineIndent = CentimetersToPoints(-1.27)
    End With
    With Selection.ParagraphFormat
        .LeftIndent = CentimetersToPoints(1)
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
    End With
    With Selection.ParagraphFormat
        .LineSpacingRule = wdLineSpaceExactly
        .LineSpacing = 17
         .SpaceBefore = 6
            .SpaceAfter = 6
        .FirstLineIndent = CentimetersToPoints(-1)
        .CollapsedByDefault = False
    End With

                 
            

End If
End If
End If
End If
Selection.Style.NoSpaceBetweenParagraphsOfSameStyle = False
End Sub


Sub Macro1()
Attribute Macro1.VB_ProcData.VB_Invoke_Func = "Normal.DinhDang_rib.Macro1"
'
' Macro1 Macro
'
'
    ActiveDocument.MailMerge.Fields.Add range:=Selection.range, Name:="H" & _
        ChrW(7885) & "_tên_ph" & ChrW(7909) & "_huynh"
End Sub
Sub Macro2()
Attribute Macro2.VB_ProcData.VB_Invoke_Func = "Normal.NewMacros.Macro2"
'
' Macro2 Macro
'
'
    ActiveDocument.MailMerge.Fields.Add range:=Selection.range, Name:="L" & _
        ChrW(7899) & "p"
    Selection.TypeParagraph
End Sub

Sub Macro3()
Attribute Macro3.VB_ProcData.VB_Invoke_Func = "Normal.NewMacros.Macro3"
Excel.Application.Workbooks.Open fileName:="C:\MyExcel\Danh sach lop.xlsx"
End Sub

Sub Macro4()
Attribute Macro4.VB_ProcData.VB_Invoke_Func = "Normal.NewMacros.Macro4"
'
' Macro4 Macro
'
'
    Options.DefaultHighlightColorIndex = wdYellow
    Selection.range.HighlightColorIndex = wdYellow
End Sub
Sub Macro5()
Attribute Macro5.VB_ProcData.VB_Invoke_Func = "Normal.NewMacros.Macro5"
'
' Macro5 Macro
'
'
    Options.DefaultHighlightColorIndex = wdYellow
    Selection.range.HighlightColorIndex = wdYellow
End Sub
Sub Macro6()
Attribute Macro6.VB_ProcData.VB_Invoke_Func = "Normal.NewMacros.Macro6"
'
' Macro6 Macro
'
'
    Selection.range.Case = wdUpperCase
End Sub
Sub Macro7()
Attribute Macro7.VB_ProcData.VB_Invoke_Func = "Normal.NewMacros.Macro7"
'
' Macro7 Macro
'
'
    Selection.range.Case = wdTitleSentence
    Selection.range.Case = wdLowerCase
    Selection.range.Case = wdUpperCase
    Selection.range.Case = wdTitleWord
    Selection.range.Case = wdToggleCase
End Sub
Sub Macro8()
Attribute Macro8.VB_ProcData.VB_Invoke_Func = "Normal.NewMacros.Macro8"
'
' Macro8 Macro
'
'
End Sub

Sub ShowParagraph()
Attribute ShowParagraph.VB_ProcData.VB_Invoke_Func = "Normal.NewMacros.Macro10"
If ActiveWindow.View.ShowParagraphs = True Then
ActiveWindow.View.ShowParagraphs = False
Else
ActiveWindow.View.ShowParagraphs = True
End If
End Sub
Sub ShowTab()
Attribute ShowTab.VB_ProcData.VB_Invoke_Func = "Normal.NewMacros.Macro11"

    If ActiveWindow.View.ShowTabs = True Then
    ActiveWindow.View.ShowTabs = False
    Else
    ActiveWindow.View.ShowTabs = True
    End If

End Sub
Sub ShowSpace()

    If ActiveWindow.View.ShowSpaces = True Then
    ActiveWindow.View.ShowSpaces = False
    Else
    ActiveWindow.View.ShowSpaces = True
    End If

End Sub
Sub ShowAll()

    If ActiveWindow.View.ShowAll = True Then
    ActiveWindow.View.ShowAll = False
    Else
    ActiveWindow.View.ShowAll = True
    End If

End Sub
Sub ShowHiddenText()

    If ActiveWindow.View.ShowHiddenText = True Then
    ActiveWindow.View.ShowHiddenText = False
    Else
    ActiveWindow.View.ShowHiddenText = True
    End If

End Sub


Sub Daucong2()
Attribute Daucong2.VB_ProcData.VB_Invoke_Func = "Normal.NewMacros.Macro13"
'
' Macro13 Macro
On Error Resume Next

'
'
    With Selection.ParagraphFormat
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .FirstLineIndent = CentimetersToPoints(-0.25)
    End With
    With Selection.ParagraphFormat
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .FirstLineIndent = CentimetersToPoints(0)
    End With
    With Selection.ParagraphFormat
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .FirstLineIndent = CentimetersToPoints(0)
    End With
    With Selection.ParagraphFormat
        .LeftIndent = CentimetersToPoints(0.75)
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
    End With
    With Selection.ParagraphFormat
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .FirstLineIndent = CentimetersToPoints(0.25)
    End With
    With Selection.ParagraphFormat
        .LeftIndent = CentimetersToPoints(0.5)
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
    End With
    With Selection.ParagraphFormat
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .FirstLineIndent = CentimetersToPoints(0.5)
    End With
    With Selection.ParagraphFormat
        .LeftIndent = CentimetersToPoints(0.25)
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
    End With
    With Selection.ParagraphFormat
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .FirstLineIndent = CentimetersToPoints(0.75)
    End With
    With Selection.ParagraphFormat
        .LeftIndent = CentimetersToPoints(0)
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
    End With
    With Selection.ParagraphFormat
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .FirstLineIndent = CentimetersToPoints(1)
    End With
    With Selection.ParagraphFormat
        .LeftIndent = CentimetersToPoints(0)
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
    End With
    With Selection.ParagraphFormat
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .FirstLineIndent = CentimetersToPoints(1)
    End With
    Selection.ParagraphFormat.TabStops.Add Position:=CentimetersToPoints(1.5), _
         Alignment:=wdAlignTabLeft, Leader:=wdTabLeaderSpaces
End Sub

Sub Daucong3()
Attribute Daucong3.VB_ProcData.VB_Invoke_Func = "Normal.NewMacros.Macro11"
'
' Macro11 Macro
'
'
   On Error Resume Next
   
  
   
    With Selection.ParagraphFormat
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .FirstLineIndent = CentimetersToPoints(1.25)
    End With
    With Selection.ParagraphFormat
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .FirstLineIndent = CentimetersToPoints(1.5)
    End With
    With Selection.ParagraphFormat
        .SpaceBeforeAuto = False
        .SpaceAfterAuto = False
        .FirstLineIndent = CentimetersToPoints(1.5)
    End With
    Selection.ParagraphFormat.TabStops(CentimetersToPoints(1.5)).Position = _
        CentimetersToPoints(1.5)
  '  Selection.ParagraphFormat.TabStops(CentimetersToPoints(1.5)).Position = _
        CentimetersToPoints(1.75)
    Selection.ParagraphFormat.TabStops(CentimetersToPoints(1.5)).Position = _
        CentimetersToPoints(2)
    Selection.ParagraphFormat.TabStops(CentimetersToPoints(1.5)).Position = _
        CentimetersToPoints(2)
End Sub

