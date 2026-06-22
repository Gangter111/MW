Attribute VB_Name = "abvietqr"
Const CodUni = "225  224  7843 227  7841 259  7855 7857 7859 7861 7863 226  7845 7847 7849 7851 7853 233  232  7867 7869 7865 234  7871 7873 7875 7877 7879 237  236  7881 297  7883 243  242  7887 245  7885 244  7889 7891 7893 7895 7897 417  7899 7901 7903 7905 7907 250  249  7911 361  7909 432  7913 7915 7917 7919 7921 253  7923 7927 7929 7925 273  193  193  192  192  7842 7842 195  195  7840 7840 258  258  7854 7854 7856 7856 7858 7858 7860 7860 7862 7862 194  194  7844 7844 7846 7846 7848 7848 7850 7850 7852 7852 201  201  200  200  7866 7866 7868 7868 7864 7864 202  202  7870 7870 7872 7872 7874 7874 7876 7876 7878 7878 205  204  7880 296  7882 211  211  210  210  7886 7886 213  213  7884 7884 212  212  7888 7888 7890 7890 7892 7892 7894 7894 7896 7896 416  7898 7898 7900 7900 7902 7902 7904 7904 7906 7906 218  218  217  217  7910 7910 360  360  7908 7908 431  7912 7912 7914 7914 7916 7916 7918 7918 7920 7920 221  221  7922 7922 7926 7926 7928 7928 7924 272  "
Const StrDau = "12345 12345 1234512345 123451234512345 12345 1234512345 1234512345 1122334455  1122334455  11223344551122334455  1122334455123451122334455  1122334455 11223344551122334455 1122334455112233445 "
Const StrMa = "a  a  a  a  a  az az az az az az azzazzazzazzazzazze  e  e  e  e  ez ez ez ez ez ez i  i  i  i  i  o  o  o  o  o  oz oz oz oz oz oz ozzozzozzozzozzozzu  u  u  u  u  uz uz uz uz uz uz y  y  y  y  y  dz a  a  a  a  a  a  a  a  a  a  az az az az az az az az az az az az azzazzazzazzazzazzazzazzazzazzazzazze  e  e  e  e  e  e  e  e  e  ez ez ez ez ez ez ez ez ez ez ez ez i  i  i  i  i  o  o  o  o  o  o  o  o  o  o  oz oz oz oz oz oz oz oz oz oz oz oz ozzozzozzozzozzozzozzozzozzozzozzu  u  u  u  u  u  u  u  u  u  uz uz uz uz uz uz uz uz uz uz uz y  y  y  y  y  y  y  y  y  dz"
Const Str0dau = "aaaaaaaaaaaaaaaaaeeeeeeeeeeeiiiiiooooooooooooooooouuuuuuuuuuuyyyyydAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAEEEEEEEEEEEEEEEEEEEEEEIIIIIOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOUUUUUUUUUUUUUUUUUUUUUYYYYYYYYYD"




Function zLoaiDau(Text As String) As String
Text = Text & " "
madau = " "
For n = 1 To Len(Text) - 1
  kytu = Mid(Text, n, 1)
  codkytu = AscW(kytu) & String(5 - Len(CStr(AscW(kytu))), " ")
  ViTri = (InStr(1, CodUni, codkytu, 0) + 4) / 5
  If ViTri >= 1 Then
    NewText = NewText & Mid(Str0dau, ViTri, 1)
  Else
    NewText = NewText & kytu
  End If
Next
zLoaiDau1 = NewText
zLoaiDau = Mid(zLoaiDau1, 1, 90)
End Function
Function TenFile(Text) As String

TenFile = Replace(Replace(Replace(Replace(Replace(Replace(Replace(Text, "\", "."), "/", "."), ">", "."), "<", "."), ":", "."), "?", "."), "*", ".")
End Function
Function TenFile3(Text) As String

TenFile31 = Replace(Replace(Replace(Replace(Replace(Replace(Replace(Text, "\", "."), "/", "."), ">", "."), "<", "."), ":", "."), "?", "."), "*", ".")
TenFile3 = Replace(Replace(Replace(Replace(Replace(Replace(Replace(TenFile31, "_", "."), "(", "."), ")", "."), "&", "."), ";", "."), "@", "."), "#", ".")
End Function

Sub taoVietqrhangloat()
    If Len(m_tempFolder) = 0 Then
        m_tempFolder = Environ$("TEMP")
    End If

Dim sbls As Symbols
Dim noidung As String
Set sbls = CreateSymbols(charsetName:="UTF-8")
noidung = TenFile3(GetSetting("liliiliiliiiliilli", "Startup", "GNoidungVIETqrhangloat"))
SoTien = Int(GetSetting("liliiliiliiiliilli", "Startup", "GSotienVIETqrhangloat"))

Dim NoiSuyVQRtruocKT As String
noidung = zLoaiDau(noidung)
If Len(SoTien) > 9 Then
soluongkitusotien = Len(SoTien)
Else
soluongkitusotien = "0" & Len(SoTien)
End If
If Len(noidung) > 9 Then
soluongkitunoidung = Len(noidung)
Else
soluongkitunoidung = "0" & Len(noidung)
End If
If Len(noidung) + 4 > 9 Then
soluongkitunoidung4 = Len(noidung) + 4
Else
soluongkitunoidung4 = "0" & (Len(noidung) + 4)
End If

If GetSetting("liliiliiliiiliilli", "ViQR", "BatTat") <> "A2024" Then
NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangDongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSoCuoiQR1")
GoTo hgiang
End If


If Range("E1").HasFormula = True Then
NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangDongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSoCuoiQR1")
GoTo hgiang
End If

If Left(Range("E1").Value, 2) = "||" And Right(Range("E1").Value, 2) = "||" Then
aa1 = DongDauQR1(Replace(Range("E1").Value, "||", ""))
aa2 = SogiuaQR1(Replace(Range("E1").Value, "||", ""))
aa3 = SoCuoiQR1(Replace(Range("E1").Value, "||", ""))
NoiSuyVQRtruocKT = aa1 & soluongkitusotien & SoTien & aa2 & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
aa3
Else
NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangDongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSoCuoiQR1")
End If
hgiang:


sbls.AppendText NoiSuyVQRtruocKT & crc_ccitt_ffff(NoiSuyVQRtruocKT)
sbls(0).SaveAs m_tempFolder & "\" & GetSetting("liliiliiliiiliilli", "Startup", "GTenVietqrhangloat"), fmt:=fmtPNG

End Sub

Sub taoVIETqrpng()
On Error Resume Next
Dim sbls As Symbols
Dim noidung As String
Set sbls = CreateSymbols(charsetName:="UTF-8")
noidung = TenFile3(GetSetting("liliiliiliiiliilli", "Startup", "GNoidungVIETqr"))
SoTien = Int(GetSetting("liliiliiliiiliilli", "Startup", "GSotienVIETqr"))

Dim NoiSuyVQRtruocKT As String
noidung = zLoaiDau(noidung)
If Len(SoTien) > 9 Then
soluongkitusotien = Len(SoTien)
Else
soluongkitusotien = "0" & Len(SoTien)
End If
If Len(noidung) > 9 Then
soluongkitunoidung = Len(noidung)
Else
soluongkitunoidung = "0" & Len(noidung)
End If
If Len(noidung) + 4 > 9 Then
soluongkitunoidung4 = Len(noidung) + 4
Else
soluongkitunoidung4 = "0" & (Len(noidung) + 4)
End If

If GetSetting("liliiliiliiiliilli", "ViQR", "BatTat") <> "A2024" Then
NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangDongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSoCuoiQR1")
GoTo hgiang
End If


If Range("E1").HasFormula = True Then
NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangDongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSoCuoiQR1")
GoTo hgiang
End If

If Left(Range("E1").Value, 2) = "||" And Right(Range("E1").Value, 2) = "||" Then
aa1 = DongDauQR1(Replace(Range("E1").Value, "||", ""))
aa2 = SogiuaQR1(Replace(Range("E1").Value, "||", ""))
aa3 = SoCuoiQR1(Replace(Range("E1").Value, "||", ""))
NoiSuyVQRtruocKT = aa1 & soluongkitusotien & SoTien & aa2 & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
aa3
Else
NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangDongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSoCuoiQR1")
End If
hgiang:


sbls.AppendText NoiSuyVQRtruocKT & crc_ccitt_ffff(NoiSuyVQRtruocKT)
sbls(0).SaveAs Application.ActiveWorkbook.Path & "\jpg\" & GetSetting("liliiliiliiiliilli", "Startup", "GTenVietqr"), fmt:=fmtPNG
End Sub
Sub taoVIETqrBMP()
'Sub nay dung de chay Tu Cac File duoc Lap trinh Truc Tiep TRen File
On Error Resume Next
Dim sbls As Symbols
Dim noidung As String
Set sbls = CreateSymbols(charsetName:="UTF-8")
noidung = TenFile3(GetSetting("liliiliiliiiliilli", "Startup", "GNoidungVIETqr"))
SoTien = Int(GetSetting("liliiliiliiiliilli", "Startup", "GSotienVIETqr"))

Dim NoiSuyVQRtruocKT As String
noidung = zLoaiDau(noidung)
If Len(SoTien) > 9 Then
soluongkitusotien = Len(SoTien)
Else
soluongkitusotien = "0" & Len(SoTien)
End If
If Len(noidung) > 9 Then
soluongkitunoidung = Len(noidung)
Else
soluongkitunoidung = "0" & Len(noidung)
End If
If Len(noidung) + 4 > 9 Then
soluongkitunoidung4 = Len(noidung) + 4
Else
soluongkitunoidung4 = "0" & (Len(noidung) + 4)
End If

If GetSetting("liliiliiliiiliilli", "ViQR", "BatTat") <> "A2024" Then
NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangDongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSoCuoiQR1")
GoTo hgiang
End If


If Range("E1").HasFormula = True Then
NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangDongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSoCuoiQR1")
GoTo hgiang
End If

If Left(Range("E1").Value, 2) = "||" And Right(Range("E1").Value, 2) = "||" Then
aa1 = DongDauQR1(Replace(Range("E1").Value, "||", ""))
aa2 = SogiuaQR1(Replace(Range("E1").Value, "||", ""))
aa3 = SoCuoiQR1(Replace(Range("E1").Value, "||", ""))
NoiSuyVQRtruocKT = aa1 & soluongkitusotien & SoTien & aa2 & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
aa3
Else
NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangDongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSoCuoiQR1")
End If
hgiang:


sbls.AppendText NoiSuyVQRtruocKT & crc_ccitt_ffff(NoiSuyVQRtruocKT)
sbls(0).SaveAs Application.ActiveWorkbook.Path & "\jpg\" & GetSetting("liliiliiliiiliilli", "Startup", "GTenVietqr"), fmt:=fmtBMP
End Sub

Sub taoqrBMP222()
'Dung De Hien thi Form QR co Ten QRCodeG
    SaveSetting "liliiliiliiiliilli", "liliiliiliiili", "DuongDanADDinMyWordMyWord", ThisWorkbook.Path & "\"
        m_tempFolder = GetSetting("liliiliiliiiliilli", "liliiliiliiili", "DuongDanADDinMyWordMyWord")

Dim sbls As Symbols
Set sbls = CreateSymbols(charsetName:="UTF-8")
sbls.AppendText GetSetting("liliiliiliiiliilli", "Startup", "GNoidungqrhangloat")
sbls(0).SaveAs m_tempFolder & "v.bmp", fmt:=fmtBMP


End Sub

Sub taoVIETqrBMP222()
'Dung De Hien thi Form VietQR co Ten VietQRCodeG
On Error Resume Next
Dim sbls As Symbols
Dim noidung As String
Set sbls = CreateSymbols(charsetName:="UTF-8")
noidung = TenFile3(GetSetting("liliiliiliiiliilli", "Startup", "GNoidungVIETqr"))
SoTien = Int(GetSetting("liliiliiliiiliilli", "Startup", "GSotienVIETqr"))

Dim NoiSuyVQRtruocKT As String
noidung = zLoaiDau(noidung)
If Len(SoTien) > 9 Then
soluongkitusotien = Len(SoTien)
Else
soluongkitusotien = "0" & Len(SoTien)
End If
If Len(noidung) > 9 Then
soluongkitunoidung = Len(noidung)
Else
soluongkitunoidung = "0" & Len(noidung)
End If
If Len(noidung) + 4 > 9 Then
soluongkitunoidung4 = Len(noidung) + 4
Else
soluongkitunoidung4 = "0" & (Len(noidung) + 4)
End If

If GetSetting("liliiliiliiiliilli", "ViQR", "BatTat") <> "A2024" Then
NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangDongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSoCuoiQR1")
GoTo hgiang
End If


If Range("E1").HasFormula = True Then
NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangDongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSoCuoiQR1")
GoTo hgiang
End If

If Left(Range("E1").Value, 2) = "||" And Right(Range("E1").Value, 2) = "||" Then
aa1 = DongDauQR1(Replace(Range("E1").Value, "||", ""))
aa2 = SogiuaQR1(Replace(Range("E1").Value, "||", ""))
aa3 = SoCuoiQR1(Replace(Range("E1").Value, "||", ""))
NoiSuyVQRtruocKT = aa1 & soluongkitusotien & SoTien & aa2 & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
aa3
Else
NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangDongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSoCuoiQR1")
End If
hgiang:


sbls.AppendText NoiSuyVQRtruocKT & crc_ccitt_ffff(NoiSuyVQRtruocKT)
ddadin = GetSetting("liliiliiliiiliilli", "liliiliiliiili", "DuongDanADDin")
sbls(0).SaveAs ddadin & GetSetting("liliiliiliiiliilli", "Startup", "GTenVietqr"), fmt:=fmtBMP
End Sub
Function VietQR_SoTien_NoiDung(SoTien, noidung As String)
On Error Resume Next
noidung = TenFile3(noidung)
SoTien = Int(SoTien)
Dim NoiSuyVQRtruocKT As String
noidung = zLoaiDau(noidung)
If Len(SoTien) > 9 Then
soluongkitusotien = Len(SoTien)
Else
soluongkitusotien = "0" & Len(SoTien)
End If
If Len(noidung) > 9 Then
soluongkitunoidung = Len(noidung)
Else
soluongkitunoidung = "0" & Len(noidung)
End If
If Len(noidung) + 4 > 9 Then
soluongkitunoidung4 = Len(noidung) + 4
Else
soluongkitunoidung4 = "0" & (Len(noidung) + 4)
End If

If GetSetting("liliiliiliiiliilli", "ViQR", "BatTat") <> "A2024" Then
NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangDongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSoCuoiQR1")
GoTo hgiang
End If


If Range("E1").HasFormula = True Then
NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangDongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSoCuoiQR1")
GoTo hgiang
End If

If Left(Range("E1").Value, 2) = "||" And Right(Range("E1").Value, 2) = "||" Then
aa1 = DongDauQR1(Replace(Range("E1").Value, "||", ""))
aa2 = SogiuaQR1(Replace(Range("E1").Value, "||", ""))
aa3 = SoCuoiQR1(Replace(Range("E1").Value, "||", ""))
NoiSuyVQRtruocKT = aa1 & soluongkitusotien & SoTien & aa2 & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
aa3
Else
NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangDongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSoCuoiQR1")
End If
hgiang:
VietQR_SoTien_NoiDung = QR(NoiSuyVQRtruocKT & crc_ccitt_ffff(NoiSuyVQRtruocKT))
VietQR_SoTien_NoiDung = ""
End Function

Function E2E_QrBank_SoTien_NoiDung(SoTien, noidung As String)
On Error Resume Next
noidung = TenFile3(noidung)
SoTien = Int(SoTien)
  Application.Volatile
Dim NoiSuyVQRtruocKT As String
noidung = zLoaiDau(noidung)
If Len(SoTien) > 9 Then
soluongkitusotien = Len(SoTien)
Else
soluongkitusotien = "0" & Len(SoTien)
End If
If Len(noidung) > 9 Then
soluongkitunoidung = Len(noidung)
Else
soluongkitunoidung = "0" & Len(noidung)
End If
If Len(noidung) + 4 > 9 Then
soluongkitunoidung4 = Len(noidung) + 4
Else
soluongkitunoidung4 = "0" & (Len(noidung) + 4)
End If
If GetSetting("liliiliiliiiliilli", "ViQR", "BatTat") <> "A2024" Then
NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangDongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSoCuoiQR1")
GoTo hgiang
End If


If Range("E1").HasFormula = True Then
NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangDongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSoCuoiQR1")
GoTo hgiang
End If

If Left(Range("E1").Value, 2) = "||" And Right(Range("E1").Value, 2) = "||" Then
aa1 = DongDauQR1(Replace(Range("E1").Value, "||", ""))
aa2 = SogiuaQR1(Replace(Range("E1").Value, "||", ""))
aa3 = SoCuoiQR1(Replace(Range("E1").Value, "||", ""))
NoiSuyVQRtruocKT = aa1 & soluongkitusotien & SoTien & aa2 & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
aa3
Else
NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangDongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSoCuoiQR1")
End If
hgiang:
E2E_QrBank_SoTien_NoiDung = QR(NoiSuyVQRtruocKT & crc_ccitt_ffff(NoiSuyVQRtruocKT))
E2E_QrBank_SoTien_NoiDung = ""
End Function
Function QrBank_SoTien_NoiDung(SoTien, noidung As String)
On Error Resume Next
noidung = TenFile3(noidung)
SoTien = Int(SoTien)
    If GetSetting("liliiliiliiiliilli", "QrcodeE2E", "TuDongTinh") = "BAT" Then
    Application.Volatile
    End If
Dim NoiSuyVQRtruocKT As String
noidung = zLoaiDau(noidung)
If Len(SoTien) > 9 Then
soluongkitusotien = Len(SoTien)
Else
soluongkitusotien = "0" & Len(SoTien)
End If
If Len(noidung) > 9 Then
soluongkitunoidung = Len(noidung)
Else
soluongkitunoidung = "0" & Len(noidung)
End If
If Len(noidung) + 4 > 9 Then
soluongkitunoidung4 = Len(noidung) + 4
Else
soluongkitunoidung4 = "0" & (Len(noidung) + 4)
End If
If GetSetting("liliiliiliiiliilli", "ViQR", "BatTat") <> "A2024" Then
NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangDongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSoCuoiQR1")
GoTo hgiang
End If


If Range("E1").HasFormula = True Then
NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangDongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSoCuoiQR1")
GoTo hgiang
End If

If Left(Range("E1").Value, 2) = "||" And Right(Range("E1").Value, 2) = "||" Then
aa1 = DongDauQR1(Replace(Range("E1").Value, "||", ""))
aa2 = SogiuaQR1(Replace(Range("E1").Value, "||", ""))
aa3 = SoCuoiQR1(Replace(Range("E1").Value, "||", ""))
NoiSuyVQRtruocKT = aa1 & soluongkitusotien & SoTien & aa2 & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
aa3
Else
NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangDongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSoCuoiQR1")
End If
hgiang:
QrBank_SoTien_NoiDung = QR(NoiSuyVQRtruocKT & crc_ccitt_ffff(NoiSuyVQRtruocKT))
QrBank_SoTien_NoiDung = ""
End Function

Function QrBank_KetHopTinhNangKhac(SoTien, noidung As String)
On Error Resume Next
noidung = TenFile3(noidung)
SoTien = Int(SoTien)
If GetSetting("liliiliiliiiliilli", "GridLight", "BatTatQRBank") = "TAT" Then
GoTo thoat
End If
    
    Application.Volatile
 
noidung = zLoaiDau(noidung)
Dim NoiSuyVQRtruocKT As String
If Len(SoTien) > 9 Then
soluongkitusotien = Len(SoTien)
Else
soluongkitusotien = "0" & Len(SoTien)
End If
If Len(noidung) > 9 Then
soluongkitunoidung = Len(noidung)
Else
soluongkitunoidung = "0" & Len(noidung)
End If
If Len(noidung) + 4 > 9 Then
soluongkitunoidung4 = Len(noidung) + 4
Else
soluongkitunoidung4 = "0" & (Len(noidung) + 4)
End If
If GetSetting("liliiliiliiiliilli", "ViQR", "BatTat") <> "A2024" Then
NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangDongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSoCuoiQR1")
GoTo hgiang
End If


If Range("E1").HasFormula = True Then
NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangDongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSoCuoiQR1")
GoTo hgiang
End If

If Left(Range("E1").Value, 2) = "||" And Right(Range("E1").Value, 2) = "||" Then
aa1 = DongDauQR1(Replace(Range("E1").Value, "||", ""))
aa2 = SogiuaQR1(Replace(Range("E1").Value, "||", ""))
aa3 = SoCuoiQR1(Replace(Range("E1").Value, "||", ""))
NoiSuyVQRtruocKT = aa1 & soluongkitusotien & SoTien & aa2 & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
aa3
Else
NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangDongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhangSoCuoiQR1")
End If
hgiang:
QrBank_KetHopTinhNangKhac = QR(NoiSuyVQRtruocKT & crc_ccitt_ffff(NoiSuyVQRtruocKT))
QrBank_KetHopTinhNangKhac = ""
thoat:
End Function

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
Function Tk2VietQR(SoTien, noidung As String)
On Error Resume Next
noidung = TenFile3(noidung)
SoTien = Int(SoTien)
Dim NoiSuyVQRtruocKT As String
noidung = zLoaiDau(noidung)
If Len(SoTien) > 9 Then
soluongkitusotien = Len(SoTien)
Else
soluongkitusotien = "0" & Len(SoTien)
End If
If Len(noidung) > 9 Then
soluongkitunoidung = Len(noidung)
Else
soluongkitunoidung = "0" & Len(noidung)
End If
If Len(noidung) + 4 > 9 Then
soluongkitunoidung4 = Len(noidung) + 4
Else
soluongkitunoidung4 = "0" & (Len(noidung) + 4)
End If

NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhang6DongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhang6SogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhang6SoCuoiQR1")
Tk2VietQR = QR(NoiSuyVQRtruocKT & crc_ccitt_ffff(NoiSuyVQRtruocKT))
Tk2VietQR = ""
End Function
Function Tk3VietQR(SoTien, noidung As String)
On Error Resume Next
noidung = TenFile3(noidung)
SoTien = Int(SoTien)
Dim NoiSuyVQRtruocKT As String
noidung = zLoaiDau(noidung)
If Len(SoTien) > 9 Then
soluongkitusotien = Len(SoTien)
Else
soluongkitusotien = "0" & Len(SoTien)
End If
If Len(noidung) > 9 Then
soluongkitunoidung = Len(noidung)
Else
soluongkitunoidung = "0" & Len(noidung)
End If
If Len(noidung) + 4 > 9 Then
soluongkitunoidung4 = Len(noidung) + 4
Else
soluongkitunoidung4 = "0" & (Len(noidung) + 4)
End If

NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhang7DongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhang7SogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhang7SoCuoiQR1")
Tk3VietQR = QR(NoiSuyVQRtruocKT & crc_ccitt_ffff(NoiSuyVQRtruocKT))
Tk3VietQR = ""
End Function
Function Tk4VietQR(SoTien, noidung As String)
On Error Resume Next
noidung = TenFile3(noidung)
SoTien = Int(SoTien)
Dim NoiSuyVQRtruocKT As String
noidung = zLoaiDau(noidung)
If Len(SoTien) > 9 Then
soluongkitusotien = Len(SoTien)
Else
soluongkitusotien = "0" & Len(SoTien)
End If
If Len(noidung) > 9 Then
soluongkitunoidung = Len(noidung)
Else
soluongkitunoidung = "0" & Len(noidung)
End If
If Len(noidung) + 4 > 9 Then
soluongkitunoidung4 = Len(noidung) + 4
Else
soluongkitunoidung4 = "0" & (Len(noidung) + 4)
End If

NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhang8DongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhang8SogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhang8SoCuoiQR1")
Tk4VietQR = QR(NoiSuyVQRtruocKT & crc_ccitt_ffff(NoiSuyVQRtruocKT))
Tk4VietQR = ""
End Function
Function Tk5VietQR(SoTien, noidung As String)
On Error Resume Next
noidung = TenFile3(noidung)
SoTien = Int(SoTien)
Dim NoiSuyVQRtruocKT As String
noidung = zLoaiDau(noidung)
If Len(SoTien) > 9 Then
soluongkitusotien = Len(SoTien)
Else
soluongkitusotien = "0" & Len(SoTien)
End If
If Len(noidung) > 9 Then
soluongkitunoidung = Len(noidung)
Else
soluongkitunoidung = "0" & Len(noidung)
End If
If Len(noidung) + 4 > 9 Then
soluongkitunoidung4 = Len(noidung) + 4
Else
soluongkitunoidung4 = "0" & (Len(noidung) + 4)
End If

NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhang9DongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhang9SogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhang9SoCuoiQR1")
Tk5VietQR = QR(NoiSuyVQRtruocKT & crc_ccitt_ffff(NoiSuyVQRtruocKT))
Tk5VietQR = ""
End Function
Function Tk6VietQR(SoTien, noidung As String)
On Error Resume Next
noidung = TenFile3(noidung)
SoTien = Int(SoTien)
Dim NoiSuyVQRtruocKT As String
noidung = zLoaiDau(noidung)
If Len(SoTien) > 9 Then
soluongkitusotien = Len(SoTien)
Else
soluongkitusotien = "0" & Len(SoTien)
End If
If Len(noidung) > 9 Then
soluongkitunoidung = Len(noidung)
Else
soluongkitunoidung = "0" & Len(noidung)
End If
If Len(noidung) + 4 > 9 Then
soluongkitunoidung4 = Len(noidung) + 4
Else
soluongkitunoidung4 = "0" & (Len(noidung) + 4)
End If

NoiSuyVQRtruocKT = GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhang10DongDauQR1") & soluongkitusotien & SoTien & GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhang10SogiuaQR1") & soluongkitunoidung4 & "08" & soluongkitunoidung & noidung & _
GetSetting("liliiliiliiiliilli", "GridLight", "MaNganhang10SoCuoiQR1")
Tk6VietQR = QR(NoiSuyVQRtruocKT & crc_ccitt_ffff(NoiSuyVQRtruocKT))
Tk6VietQR = ""
End Function

