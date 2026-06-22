Attribute VB_Name = "MUCLUCTUDONG_Rib"

Sub hehe()
Selection.Style = ActiveDocument.Styles("Heading 1")
End Sub
Sub CapNhatMucLuc(control As IRibbonControl)

    Dim toc As TableOfContents
    
    If ActiveDocument.TablesOfContents.count = 0 Then
        MsgBox "Tai Lieu chua co Muc Luc!", vbExclamation
        Exit Sub
    End If
    
    For Each toc In ActiveDocument.TablesOfContents
        toc.Update
    Next toc
    
    MsgBox "Da cap nhat Muc Luc!", vbInformation
End Sub
Sub TAOMUCLUC(control As IRibbonControl)

    Dim rng As range
    
 
    
    Set rng = Selection.range
    
    ' Chèn tiêu d? gi?ng Automatic Table 1
    rng.text = "MUC LUC"
    rng.Style = wdStyleTocHeading
    rng.InsertParagraphAfter
    rng.Collapse wdCollapseEnd
    
    ' Chèn m?c l?c
    ActiveDocument.TablesOfContents.Add _
        range:=rng, _
        UseHeadingStyles:=True, _
        UpperHeadingLevel:=1, _
        LowerHeadingLevel:=4, _
        UseFields:=False, _
        RightAlignPageNumbers:=True, _
        IncludePageNumbers:=True, _
        UseHyperlinks:=True, _
        HidePageNumbersInWeb:=True, _
        UseOutlineLevels:=True

    Application.ScreenUpdating = True

End Sub
Sub DANHDAUMUCLUC(control As IRibbonControl)
Attribute DANHDAUMUCLUC.VB_ProcData.VB_Invoke_Func = "Normal.NewMacros.Macro2"
    If Len(Trim(Selection.text)) > 0 Then
        Selection.ParagraphFormat.OutlineLevel = wdOutlineLevel1
    End If

End Sub
Sub DANHDAUMUCLUC_L2(control As IRibbonControl)

    If Len(Trim(Selection.text)) > 0 Then
        Selection.ParagraphFormat.OutlineLevel = wdOutlineLevel2
    End If

End Sub
Sub DANHDAUMUCLUC_L3(control As IRibbonControl)

    If Len(Trim(Selection.text)) > 0 Then
        Selection.ParagraphFormat.OutlineLevel = wdOutlineLevel3
    End If

End Sub
Sub DANHDAUMUCLUC_L4(control As IRibbonControl)

    If Len(Trim(Selection.text)) > 0 Then
        Selection.ParagraphFormat.OutlineLevel = wdOutlineLevel4
    End If

End Sub
Sub HUYDANHDAUMUCLUC(control As IRibbonControl)

    If Selection.range.Start <> Selection.range.End Then
        Selection.range.ParagraphFormat.OutlineLevel = wdOutlineLevelBodyText
    End If

End Sub
Sub heheh()
SaveSetting "MyWord", "Startup", "GiaMyWord", "429.000"
End Sub
Sub TMDANHDAUMUCLUC(control As IRibbonControl)
    Dim rng As range
    
    Application.ScreenUpdating = False
    
    '================ LEVEL 1 =================
    Call HighlightByLevel(wdOutlineLevel1, wdBrightGreen)
    
    '================ LEVEL 2 =================
    Call HighlightByLevel(wdOutlineLevel2, wdYellow)
    
    '================ LEVEL 3 =================
    Call HighlightByLevel(wdOutlineLevel3, wdDarkYellow)
    
    '================ LEVEL 4 =================
    Call HighlightByLevel(wdOutlineLevel4, wdRed)

    Application.ScreenUpdating = True
End Sub
Sub BoToMau(control As IRibbonControl)

    Dim rng As range
    
    Application.ScreenUpdating = False
    
    '================ LEVEL 1 =================
    Call HighlightByLevel(wdOutlineLevel1, wdNoHighlight)
    
    '================ LEVEL 2 =================
    Call HighlightByLevel(wdOutlineLevel2, wdNoHighlight)
    
    '================ LEVEL 3 =================
    Call HighlightByLevel(wdOutlineLevel3, wdNoHighlight)
    
    '================ LEVEL 4 =================
    Call HighlightByLevel(wdOutlineLevel4, wdNoHighlight)

    Application.ScreenUpdating = True
    
End Sub


Private Sub HighlightByLevel(level As WdOutlineLevel, color As WdColorIndex)

    Dim rng As range
    
    Set rng = ActiveDocument.Content
    
    With rng.Find
        .ClearFormatting
        .Replacement.ClearFormatting
        .text = ""
        .Format = True
        .Forward = True
        .Wrap = wdFindStop
        .ParagraphFormat.OutlineLevel = level
    End With
    
    Do While rng.Find.Execute = True
        
        ' Highlight toàn b? do?n
        rng.Paragraphs(1).range.HighlightColorIndex = color
        
        ' Di chuy?n sang do?n ti?p theo
        rng.Collapse wdCollapseEnd
        
    Loop

End Sub


Sub BoToMau_Cu(control As IRibbonControl)
   Dim rng As range
    

    
    ' ===== LEVEL 1 – XANH LÁ =====
    Set rng = ActiveDocument.Content
    With rng.Find
        .ClearFormatting
        .text = ""
        .Forward = True
        .Wrap = wdFindStop
        .Format = True
        .ParagraphFormat.OutlineLevel = wdOutlineLevel1
    End With
    
    Do While rng.Find.Execute
        rng.End = rng.End - 1
        rng.HighlightColorIndex = wdNoHighlight
        rng.Collapse wdCollapseEnd
    Loop
    
    
    ' ===== LEVEL 2 – VÀNG =====
    Set rng = ActiveDocument.Content
    With rng.Find
        .ClearFormatting
        .text = ""
        .Forward = True
        .Wrap = wdFindStop
        .Format = True
        .ParagraphFormat.OutlineLevel = wdOutlineLevel2
    End With
    
    Do While rng.Find.Execute
        rng.End = rng.End - 1
        rng.HighlightColorIndex = wdNoHighlight
        rng.Collapse wdCollapseEnd
    Loop
    
    
    ' ===== LEVEL 3 – Đ? =====
    Set rng = ActiveDocument.Content
    With rng.Find
        .ClearFormatting
        .text = ""
        .Forward = True
        .Wrap = wdFindStop
        .Format = True
        .ParagraphFormat.OutlineLevel = wdOutlineLevel3
    End With
    
    Do While rng.Find.Execute
        rng.End = rng.End - 1
        rng.HighlightColorIndex = wdNoHighlight
        rng.Collapse wdCollapseEnd
    Loop
    
       ' ===== LEVEL 3 – Đ? =====
    Set rng = ActiveDocument.Content
    With rng.Find
        .ClearFormatting
        .text = ""
        .Forward = True
        .Wrap = wdFindStop
        .Format = True
        .ParagraphFormat.OutlineLevel = wdOutlineLevel4
    End With
    
    Do While rng.Find.Execute
        rng.End = rng.End - 1
        rng.HighlightColorIndex = wdNoHighlight
        rng.Collapse wdCollapseEnd
    Loop
    
    Application.ScreenUpdating = True
End Sub
