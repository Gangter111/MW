Attribute VB_Name = "lliiil11ll1111"
'zzz_TronW2W_HamTronAnh_zzz_
Sub FIND_TEXT_REPLACE_IMAGE()

    Dim Doc As Document
    Dim rng As range
    Dim FindText As String
    Dim imgPath As String
    Dim FolderPath As String
    
    Dim fso As Object

    Set Doc = ActiveDocument

    FindText = GetSetting("MyWord", "Startup", "TenAnhJPG")
    FolderPath = GetSetting("MyWord", "Startup", "duongdanAnhJPG")

    imgPath = FolderPath & Mid(FindText, 3, 1000)

    ' ===== Thay Dir b?ng FSO =====
    Set fso = CreateObject("Scripting.FileSystemObject")
    
    If Not fso.FileExists(imgPath) Then
        MsgBox "Khong Tim thay Anh: " & imgPath, vbExclamation
        Exit Sub
    End If
    ' ============================

    Set rng = Doc.Content
    rng.Find.ClearFormatting
    rng.Find.text = FindText
    rng.Find.Forward = True
    rng.Find.Wrap = wdFindStop

    Do While rng.Find.Execute

        rng.text = ""

        rng.InlineShapes.AddPicture _
            fileName:=imgPath, _
            LinkToFile:=False, _
            SaveWithDocument:=True

        rng.Collapse wdCollapseEnd
    Loop

End Sub

Function GetImagePath(FolderPath As String, baseName As String) As String
    Dim ext As Variant
    For Each ext In Array(".jpg", ".png", ".jpeg", ".bmp")
        If Dir(FolderPath & baseName & ext) <> "" Then
            GetImagePath = FolderPath & baseName & ext
            Exit Function
        End If
    Next
End Function
Function KiemTra() As String
  KiemTra = "t"
End Function
