Attribute VB_Name = "FileViDu_Rib"
Sub ConvertNumberToWord(control As IRibbonControl)
   If InStr(1, Selection.text, "/") > 0 Then
   Call docngayrac
   GoTo Thoat:
   End If
    Dim xDigit As Double
    Dim xBuff As String
    On Error Resume Next
    i = Selection.text

   j = Replace(i, ".", "")
   k = Replace(j, ",", ".")

   
    xDigit = Val(Trim(k))
    Selection.TypeText i & " " & Trim(DocSo(xDigit))
Thoat:
End Sub

Sub DocNgayThangRaChu_TuSelection(control As IRibbonControl)
Call docngayrac
End Sub
Sub DichAnhVietN(control As IRibbonControl)
SaveSetting "MyWord", "Startup", "DichGoogle_Tu", "en"
SaveSetting "MyWord", "Startup", "DichGoogle_Den", "vi"
    i = Selection.text
    Selection.TypeText i & " " & Dich_EN_VI(i)
End Sub

Sub DichVietAnh(control As IRibbonControl)
SaveSetting "MyWord", "Startup", "DichGoogle_Tu", "vi"
SaveSetting "MyWord", "Startup", "DichGoogle_Den", "en"
    i = Selection.text
    Selection.TypeText i & " " & Dich_EN_VI(i, "vi", "en")
End Sub

Sub DichSongNgu(control As IRibbonControl)
GooGleD.Show 1

    i = Selection.text
    Selection.TypeText i & " " & Dich_EN_VI(i)
End Sub
Sub ViduSS(control As IRibbonControl)
    FolderPath = ThisDocument.Path & "\MyWord\FileViDu\SoSanh"

        Shell "explorer.exe """ & FolderPath & """", vbNormalFocus

End Sub

Sub taitienichw(control As IRibbonControl)
sntr = InputBox("Link", "MyWord", "https://myexcel.vn/")

    FolderPath = "https://myexcel.vn/"

        Shell "explorer.exe """ & FolderPath & """", vbNormalFocus

End Sub
Sub MyExcelE2P_VD(control As IRibbonControl)
    FolderPath = ThisDocument.Path & "\MyWord\FileViDu\TRON POWERPOINT"

        Shell "explorer.exe """ & FolderPath & """", vbNormalFocus

End Sub

Sub VDTACHHOTEN(control As IRibbonControl)
    FolderPath = ThisDocument.Path & "\MyWord\FileViDu\HOTEN"

        Shell "explorer.exe """ & FolderPath & """", vbNormalFocus
End Sub
Sub ViDUPFDNHE(control As IRibbonControl)
    FolderPath = ThisDocument.Path & "\MyWord\FileViDu\PDF"

        Shell "explorer.exe """ & FolderPath & """", vbNormalFocus
End Sub
Sub MyExcelE2P_VD2(control As IRibbonControl)
    FolderPath = ThisDocument.Path & "\MyWord\FileViDu\Tao Slide"

        Shell "explorer.exe """ & FolderPath & """", vbNormalFocus

End Sub
Sub ViduGuiMailDOnGian(control As IRibbonControl)
    FolderPath = ThisDocument.Path & "\MyWord\FileViDu\Gui Mail don gian"
        Shell "explorer.exe """ & FolderPath & """", vbNormalFocus
End Sub
Sub ViduGuiMailDOnTron(control As IRibbonControl)
    FolderPath = ThisDocument.Path & "\MyWord\FileViDu\Gui Mail Tron Word"
        Shell "explorer.exe """ & FolderPath & """", vbNormalFocus
End Sub
Sub ChenanhVDDN(control As IRibbonControl)
    FolderPath = ThisDocument.Path & "\MyWord\FileViDu\Chen Anh"
        Shell "explorer.exe """ & FolderPath & """", vbNormalFocus
End Sub
Sub TronTheoCothi(control As IRibbonControl)
    FolderPath = ThisDocument.Path & "\MyWord\FileViDu\Tron sang Word Theo Cot"
        Shell "explorer.exe """ & FolderPath & """", vbNormalFocus
End Sub
Sub VidutaoMucluc(control As IRibbonControl)
    FolderPath = ThisDocument.Path & "\MyWord\FileViDu\Tao Muc luc"
        Shell "explorer.exe """ & FolderPath & """", vbNormalFocus
End Sub
Sub VDNhapLieuNhanh(control As IRibbonControl)
    FolderPath = ThisDocument.Path & "\MyWord\FileViDu\VDNhapLieuNhanh"
        Shell "explorer.exe """ & FolderPath & """", vbNormalFocus
End Sub

