Attribute VB_Name = "lliiill11l1111"
'zzz_HamtrongWGuiM3
Function TaoTenFileAnToan(txt As String) As String

    Dim badChars As Variant
    badChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")

    Dim i As Long
    For i = LBound(badChars) To UBound(badChars)
        txt = Replace(txt, badChars(i), "")
    Next i

    TaoTenFileAnToan = Trim(txt)

End Function
Function GetCellText(c As cell) As String
    Dim txt As String
    txt = c.range.text
    txt = Replace(txt, Chr(13), "")
    txt = Replace(txt, Chr(7), "")
    GetCellText = txt 'Trim(txt)
End Function


Sub ReplaceAllEverywhere(Doc As Document, FindText As String, ReplaceText As String)
'sua ca ky tu dai
    Dim rngStory As range
    Dim rng As range
If Len(GetSetting("liliiliiliiiliilli", "liliiliiliii112", "K")) > 8 And (SoThu10(GetSetting("liliiliiliiiliilli", "liliiliiliii112", "M"))) <> Mid(GetSetting("liliiliiliiiliilli", "liliiliiliii112", "K"), 10, 1) & Mid(GetSetting("liliiliiliiiliilli", "liliiliiliii112", "K"), 11, 1) Then GoTo Thoat
    ' ===== STORYRANGES =====
    For Each rngStory In Doc.StoryRanges
        Set rng = rngStory

        Do
            With rng.Find
                .ClearFormatting
                .text = FindText
                .Forward = True
                .Wrap = wdFindStop
                .MatchWildcards = False
            End With

            Do While rng.Find.Execute
                ' Xóa n?i dung t́m th?y
                rng.text = ReplaceText
                ' Di chuy?n con tr? d? tránh l?p vô h?n
                rng.Collapse wdCollapseEnd
            Loop

            Set rng = rng.NextStoryRange
        Loop Until rng Is Nothing
    Next rngStory

    ' ===== TEXTBOX / SHAPE =====
    Dim shp As Shape
    Dim tr As range

    For Each shp In Doc.Shapes
        If shp.TextFrame.HasText Then
            Set tr = shp.TextFrame.TextRange

            With tr.Find
                .ClearFormatting
                .text = FindText
                .Forward = True
                .Wrap = wdFindStop
                .MatchWildcards = False
            End With

            Do While tr.Find.Execute
                tr.text = ReplaceText
                tr.Collapse wdCollapseEnd
            Loop
        End If
    Next shp
Thoat:
End Sub

Sub ReplaceShapePPT(sld As Object, FindText As String, _
                    ReplaceText As String, _
                    isQR As Boolean, _
                    isImage As Boolean)

    Dim shp As Object
    If Len(GetSetting("liliiliiliiiliilli", "liliiliiliii112", "K")) > 8 And (SoThu10(GetSetting("liliiliiliiiliilli", "liliiliiliii112", "M"))) <> Mid(GetSetting("liliiliiliiiliilli", "liliiliiliii112", "K"), 10, 1) & Mid(GetSetting("liliiliiliiiliilli", "liliiliiliii112", "K"), 11, 1) Then GoTo Thoat

    For Each shp In sld.Shapes
        
        If shp.HasTextFrame Then
            
            If InStr(shp.TextFrame.TextRange.text, FindText) > 0 Then
                
                '===== IMAGE =====
                If isImage Then
                    
                    shp.TextFrame.TextRange.text = ""
                    shp.Fill.UserPicture ReplaceText
                    shp.Line.Visible = False
                
                '===== QR =====
                ElseIf isQR Then
                    
                    shp.TextFrame.TextRange.text = ReplaceText
                
                '===== TEXT =====
                Else
                    
                    shp.TextFrame.TextRange.text = Replace( _
                        shp.TextFrame.TextRange.text, _
                        FindText, ReplaceText)
                
                End If
                
            End If
            
        End If
        
    Next
Thoat:
End Sub


Function ReplaceNumberToLetter(ByVal txt As String) As String
'phuc vu tao ma may
    Dim i As Long
    Dim ch As String
    Dim n As Long

    txt = UCase$(txt)

    For i = 1 To Len(txt)

        ch = Mid$(txt, i, 1)

        ' N?u là ch? A-Z
        If ch Like "[A-Z]" Then

            ' A=1, B=2 ... I=9, J=1...
            n = ((Asc(ch) - 65) Mod 9) + 1

            Mid$(txt, i, 1) = CStr(n)

        End If

    Next i
 
    
    ReplaceNumberToLetter = txt

End Function
Function RemoveSpecialChars(ByVal txt As String) As String
'phuc vu tao ma may
    Dim i As Long
    Dim ch As String
    Dim result As String

    result = txt

    For i = 1 To Len(result)

        ch = Mid$(result, i, 1)

        If Not ch Like "[A-Za-z0-9]" Then
            Mid$(result, i, 1) = "0"
        End If

    Next

    RemoveSpecialChars = result

End Function


Function CheckDigit(ByVal s As String) As String
'MyWord da duoc Chung nhan Quyen tac gia tai Cuc Ban Quyen tac gia
'Chung toi se thuc hien tat ca cac bien phap de bao ve quyen va loi ich chinh dang cua minh
'Cam on ban da doi xu cong bang
    CheckDigit = (Mid(s, 3, 1) * 3) Mod 10
End Function

' Hàm làm s?ch text trong cell Word
Function CleanCellText(strText As String) As String
If Len(GetSetting("liliiliiliiiliilli", "liliiliiliii112", "K")) > 8 And (SoThu10(GetSetting("liliiliiliiiliilli", "liliiliiliii112", "M"))) <> Mid(GetSetting("liliiliiliiiliilli", "liliiliiliii112", "K"), 10, 1) & Mid(GetSetting("liliiliiliiiliilli", "liliiliiliii112", "K"), 11, 1) Then GoTo Thoat
    strText = Replace(strText, Chr(13), "")
    strText = Replace(strText, Chr(7), "")
    
    CleanCellText = Trim(strText)
Thoat:
End Function
