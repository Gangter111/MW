Attribute VB_Name = "l_i_i_1_l_1_l_1_1_1_l_i"

Sub ChekKK()
CheckIn.Show 1
End Sub
Function TextMG(text, Optional ByVal na) As String
  On Error Resume Next
 If IsMissing(na) Then
TextMG = text.text
Else
 If text = 0 Or text = "" Then
 TextMG = ""
 Else
 TextMG = na & text.text
 End If
End If
End Function

Sub KhaiBaoNHQR()
QRNGANHANGOffiline.Show 1
End Sub

Function DongDauQR1(DulieuMau As String)
ADulieuMau = "A" & DulieuMau
i = InStr(1, "A" & DulieuMau, "49494949") - 4
DongDauQR1 = Mid(ADulieuMau, 2, i)
End Function
Function SoCuoiQR1(DulieuMau As String)
ADulieuMau = "A" & DulieuMau
i = InStr(1, "A" & DulieuMau, "myexcel") - 4
SoCuoiQR1 = Mid(Mid(ADulieuMau, i + 11, 1000), 1, Len(Mid(ADulieuMau, i + 11, 1000)) - 4)
End Function
Function SogiuaQR1(DulieuMau As String)
ADulieuMau = "A" & DulieuMau
i = InStr(1, "A" & DulieuMau, "49494949")
a = Mid(ADulieuMau, i + 8, 1000)
j = InStr(1, a, "myexcel")
SogiuaQR1 = Mid(a, 1, j - 7)
End Function

Sub dongdauqr()
If InStr(1, QRNGANHANGOffiline.TextBox2.Value, "49494949") = 0 Then
MsgBox ("Ban chua khai bao so tien mau 49494949")
GoTo Thoat
End If

If InStr(1, QRNGANHANGOffiline.TextBox2.Value, "myexcel") = 0 Then
MsgBox ("Ban chua khai bao Noi dung chuyen tien mau la chu myexcel")
GoTo Thoat
End If

If Len(QRNGANHANGOffiline.TextBox2.Value) > 10 Then
SaveSetting "liliiliiliiiliilli", "GridLight", "MaNganhangDongDauQR1", DongDauQR1((QRNGANHANGOffiline.TextBox2.Value))
SaveSetting "liliiliiliiiliilli", "GridLight", "MaNganhangSogiuaQR1", SogiuaQR1((QRNGANHANGOffiline.TextBox2.Value))
SaveSetting "liliiliiliiiliilli", "GridLight", "MaNganhangSoCuoiQR1", SoCuoiQR1((QRNGANHANGOffiline.TextBox2.Value))
End If
Thoat:
End Sub

Sub logo1()
Logo.Show 1
End Sub

Sub chenlogo1()
Dim j As String
j = ThisWorkbook.Path & "\" & "vietqr.jpg"
    ActiveSheet.Pictures.Insert(j).Select
End Sub
Sub chenlogo2()
Dim j As String
j = ThisWorkbook.Path & "\" & "vietqr1.jpg"

    ActiveSheet.Pictures.Insert(j).Select
End Sub


Sub Luuqr22()
If Len(QRNGANHANGOffiline.TextBox6.Value) > 10 Then
SaveSetting "liliiliiliiiliilli", "GridLight", "MaNganhang6DongDauQR1", DongDauQR1((QRNGANHANGOffiline.TextBox6.Value))
SaveSetting "liliiliiliiiliilli", "GridLight", "MaNganhang6SogiuaQR1", SogiuaQR1((QRNGANHANGOffiline.TextBox6.Value))
SaveSetting "liliiliiliiiliilli", "GridLight", "MaNganhang6SoCuoiQR1", SoCuoiQR1((QRNGANHANGOffiline.TextBox6.Value))
End If

If Len(QRNGANHANGOffiline.TextBox7.Value) > 10 Then
SaveSetting "liliiliiliiiliilli", "GridLight", "MaNganhang7DongDauQR1", DongDauQR1((QRNGANHANGOffiline.TextBox7.Value))
SaveSetting "liliiliiliiiliilli", "GridLight", "MaNganhang7SogiuaQR1", SogiuaQR1((QRNGANHANGOffiline.TextBox7.Value))
SaveSetting "liliiliiliiiliilli", "GridLight", "MaNganhang7SoCuoiQR1", SoCuoiQR1((QRNGANHANGOffiline.TextBox7.Value))
End If

If Len(QRNGANHANGOffiline.TextBox8.Value) > 10 Then
SaveSetting "liliiliiliiiliilli", "GridLight", "MaNganhang8DongDauQR1", DongDauQR1((QRNGANHANGOffiline.TextBox8.Value))
SaveSetting "liliiliiliiiliilli", "GridLight", "MaNganhang8SogiuaQR1", SogiuaQR1((QRNGANHANGOffiline.TextBox8.Value))
SaveSetting "liliiliiliiiliilli", "GridLight", "MaNganhang8SoCuoiQR1", SoCuoiQR1((QRNGANHANGOffiline.TextBox8.Value))
End If

If Len(QRNGANHANGOffiline.TextBox9.Value) > 10 Then
SaveSetting "liliiliiliiiliilli", "GridLight", "MaNganhang9DongDauQR1", DongDauQR1((QRNGANHANGOffiline.TextBox9.Value))
SaveSetting "liliiliiliiiliilli", "GridLight", "MaNganhang9SogiuaQR1", SogiuaQR1((QRNGANHANGOffiline.TextBox9.Value))
SaveSetting "liliiliiliiiliilli", "GridLight", "MaNganhang9SoCuoiQR1", SoCuoiQR1((QRNGANHANGOffiline.TextBox9.Value))
End If

If Len(QRNGANHANGOffiline.TextBox10.Value) > 10 Then
SaveSetting "liliiliiliiiliilli", "GridLight", "MaNganhang10DongDauQR1", DongDauQR1((QRNGANHANGOffiline.TextBox10.Value))
SaveSetting "liliiliiliiiliilli", "GridLight", "MaNganhang10SogiuaQR1", SogiuaQR1((QRNGANHANGOffiline.TextBox10.Value))
SaveSetting "liliiliiliiiliilli", "GridLight", "MaNganhang10SoCuoiQR1", SoCuoiQR1((QRNGANHANGOffiline.TextBox10.Value))
End If


Thoat:
End Sub



