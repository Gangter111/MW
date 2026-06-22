Attribute VB_Name = "bHienThiQRdocLap"
Sub HIenThiQRDL()
If Len(ActiveCell.Value) > 0 Then
SaveSetting "liliiliiliiiliilli", "Startup", "GNoidungqrhangloat", ActiveCell.Value
Call taoqrBMP222
QRCodeG.Show 1
Else
MsgBox "Ô dang Select khong co du lieu"
End If

End Sub


Sub HIenThiVietQRDL()
Dim noidung As String
If Selection.Count = 2 Then
oSo = 0
    For Each c In Selection.Cells
        If c.Value <> "" And IsNumeric(c.Value) Then
            Set oSo = c
        Else
            Set oConLai = c
        End If
    Next
    
    


noidung = oConLai
If noidung = " " Or Len(noidung) < 3 Then
nodung = ""
End If


SaveSetting "liliiliiliiiliilli", "Startup", "GNoidungVIETqr", zLoaiDau(noidung)
SaveSetting "liliiliiliiiliilli", "Startup", "GSotienVIETqr", oSo


End If '=2

If Selection.Count = 1 Then

If IsNumeric(ActiveCell.Value) = True Then
oSo = ActiveCell.Value
Else
oSo = 0
End If

noidung = ""

SaveSetting "liliiliiliiiliilli", "Startup", "GNoidungVIETqr", noidung
SaveSetting "liliiliiliiiliilli", "Startup", "GSotienVIETqr", oSo
End If '=1
          
          

           
SaveSetting "liliiliiliiiliilli", "Startup", "GTenVietqr", "v" & i & k & ".BMP"

Call taoVIETqrBMP222

VietQRCodeG.Show 1

thoat:
End Sub

Sub KiemTraHaiO()

    Dim c As Range
    Dim oSo As Range
    Dim oConLai As Range
    
    'Ch? ch?y khi ch?n dúng 2 ô
    If TypeName(Selection) <> "Range" Then Exit Sub
    If Selection.Cells.Count <> 2 Then Exit Sub
    
    'T́m ô ch? ch?a s?
    For Each c In Selection.Cells
        If c.Value <> "" And IsNumeric(c.Value) Then
            Set oSo = c
        Else
            Set oConLai = c
        End If
    Next
    
    'N?u không có ô nào là s?
    If oSo Is Nothing Then
        MsgBox "Không có ô nào ch? ch?a s?"
        Exit Sub
    End If
    
    'Ví d? x? lư
    MsgBox "Ô ch?a s?: " & oSo.Address & " = " & oSo.Value & vbCrLf & _
           "Ô c̣n l?i: " & oConLai.Address & " = " & oConLai.Value

End Sub

