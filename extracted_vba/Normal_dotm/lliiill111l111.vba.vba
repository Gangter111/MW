Attribute VB_Name = "lliiill111l111"
'zzz_HamDungChung_zzz_
Sub KhoGiayToiDa()
    Dim maxSize As Double
    
    ' 1584 mm ? point
    maxSize = 1500
    
    With ActiveDocument.PageSetup
        .PageWidth = maxSize
        .PageHeight = maxSize
    End With
End Sub

Function CoFile(duongdan As String) As Boolean
On Error Resume Next
    Dim MyFSO As Object
    Set MyFSO = CreateObject("Scripting.FileSystemObject")
    CoFile = MyFSO.FileExists(duongdan)
End Function
Function Codinhkem(duongdan As String) As Boolean
On Error Resume Next
If Left(Right(duongdan, 3), 1) = "." Or Left(Right(duongdan, 4), 1) = "." Or Left(Right(duongdan, 5), 1) = "." Or Left(Right(duongdan, 6), 1) = "." Or Left(Right(duongdan, 7), 1) = "." Then
Codinhkem = True
Else
Codinhkem = False
End If
End Function
Function KiemtraEmail(ByVal sEmail As String) As Boolean
    Dim posAt As Long
    Dim posDot As Long
    
    sEmail = Trim(sEmail)
    
    'Ph?i có @
    posAt = InStr(1, sEmail, "@")
    If posAt <= 1 Or posAt = Len(sEmail) Then
        KiemtraEmail = False
        Exit Function
    End If
    
        If Len(sEmail) < 3 Then
        KiemtraEmail = False
        Exit Function
    End If
    
    'Ph?i có d?u . sau @
    posDot = InStr(posAt + 1, sEmail, ".")
    If posDot <= posAt + 1 Or posDot = Len(sEmail) Then
        KiemtraEmail = False
        Exit Function
    End If
    
    KiemtraEmail = True
End Function
Function lliiill11llllili1111(lliiill11l1111 As String)
Dim lliiill111l111() As Byte, lliiill1111l11 As Long, lliiill11111l1 As Long, lliiil1ll11111 As Long
ReDim lliiill111l111(0 To Len(lliiill11l1111) * 4)
lliiil1ll11111 = -1
For lliiill1111l11 = 1 To Len(lliiill11l1111)
lliiill11111l1 = AscW(Mid$(lliiill11l1111, lliiill1111l11, 1))
If lliiill11111l1 < 0 And lliiill11111l1 > -32768 Then lliiill11111l1 = lliiill11111l1 And 65535
If lliiill11111l1 < 128 Then
lliiil1ll11111 = lliiil1ll11111 + 1: lliiill111l111(lliiil1ll11111) = lliiill11111l1
ElseIf lliiill11111l1 < 2048 Then
lliiil1ll11111 = lliiil1ll11111 + 1: lliiill111l111(lliiil1ll11111) = (lliiill11111l1 \ 64) Or 192
lliiil1ll11111 = lliiil1ll11111 + 1: lliiill111l111(lliiil1ll11111) = (lliiill11111l1 And 63) Or 128
ElseIf ((lliiill11111l1 And 64512) = 55296) And (lliiill1111l11 + 1) <= Len(lliiill11l1111) Then
If ((AscW(Mid$(lliiill11l1111, lliiill1111l11 + 1, 1)) And 64512) = 56320) Then
lliiill11111l1 = 65536 + ((lliiill11111l1 And 1023) * 1024) + (AscW(Mid$(lliiill11l1111, lliiill1111l11 + 1, 1)) And 1023)
lliiil1ll11111 = lliiil1ll11111 + 1: lliiill111l111(lliiil1ll11111) = (lliiill11111l1 \ 262144) Or 240
lliiil1ll11111 = lliiil1ll11111 + 1: lliiill111l111(lliiil1ll11111) = ((lliiill11111l1 \ 4096) And 63) Or 128
lliiil1ll11111 = lliiil1ll11111 + 1: lliiill111l111(lliiil1ll11111) = (lliiill11111l1 And 63) Or 128
End If
Else
lliiil1ll11111 = lliiil1ll11111 + 1: lliiill111l111(lliiil1ll11111) = (lliiill11111l1 \ 4096) Or 224
lliiil1ll11111 = lliiil1ll11111 + 1: lliiill111l111(lliiil1ll11111) = ((lliiill11111l1 \ 64) And 63) Or 128
lliiil1ll11111 = lliiil1ll11111 + 1: lliiill111l111(lliiil1ll11111) = (lliiill11111l1 And 63) Or 128
End If
Next lliiill1111l11
ReDim Preserve lliiill111l111(0 To lliiil1ll11111)
lliiill11llllili1111 = lliiill111l111
End Function
Function lliiill11llllili1illi1111(lliiill11l1111 As String)
Dim lliiil1l11l111() As Byte, lliiill1111l11 As Long
If Len(lliiill11l1111) Mod 2 = 1 Then

Exit Function
End If
ReDim lliiil1l11l111(0 To Len(lliiill11l1111) \ 2 - 1)
For lliiill1111l11 = 1 To Len(lliiill11l1111) Step 2
lliiil1l11l111((lliiill1111l11 - 1) \ 2) = Val("&H" & Mid$(lliiill11l1111, lliiill1111l11, 2))
Next lliiill1111l11
lliiill11llllili1illi1111 = lliiil1l11l111
End Function
Public Function lliiill11llllili1illi111(lliiill11l1111 As String, Optional lliiil1l1111l1 As Boolean = False) As String
Const lliiil11ll1111 As Long = &H1021&
Const lliiil11l1l111 As Long = &HFFFF&
Dim lliiil11l11l11 As Long, b() As Byte, lliiill11111l1 As Long, lliiill1111l11 As Long, lliiil11l111l1 As Long
Static lliiil111ll111(0 To 255) As Long, lliiil111l1l11 As Boolean
If Not lliiil111l1l11 Then
For lliiill1111l11 = 0 To 255
lliiil11l11l11 = 0
lliiill11111l1 = lliiill1111l11 * 256
For lliiil11l111l1 = 0 To 7
If (lliiil11l11l11 Xor lliiill11111l1) And 32768 Then
lliiil11l11l11 = (lliiil11l11l11 * 2) Xor lliiil11ll1111
Else
lliiil11l11l11 = lliiil11l11l11 * 2
End If
lliiill11111l1 = lliiill11111l1 * 2
Next lliiil11l111l1
lliiil111ll111(lliiill1111l11) = lliiil11l11l11 And 65535
Next lliiill1111l11
lliiil111l1l11 = True
End If
If lliiil1l1111l1 Then b = lliiill11llllili1illi1111(lliiill11l1111) Else b = lliiill11llllili1111(lliiill11l1111)
lliiil11l11l11 = lliiil11l1l111
For lliiill1111l11 = 0 To UBound(b)
lliiil11l11l11 = (lliiil11l11l11 * 256) Xor lliiil111ll111(((lliiil11l11l11 \ 256) Xor b(lliiill1111l11)) And 255)
lliiil11l11l11 = lliiil11l11l11 And 65535
Next lliiill1111l11
lliiill11llllili1illi111 = Hex(lliiil11l11l11)

If Len(lliiill11llllili1illi111) = 1 Then
lliiill11llllili1illi111 = "000" & lliiill11llllili1illi111
End If

If Len(lliiill11llllili1illi111) = 2 Then
lliiill11llllili1illi111 = "00" & lliiill11llllili1illi111
End If

If Len(lliiill11llllili1illi111) = 3 Then
lliiill11llllili1illi111 = "0" & lliiill11llllili1illi111
End If
End Function
Function TextTR49(s As String) As String
    Dim p As Long
    
    p = InStr(1, s, "0849494949", vbTextCompare)
    
    If p > 0 Then
        TextTR49 = Left(s, p - 1)
    Else
        TextTR49 = ""
    End If
End Function
Function TextGiua2k(s As String) As String
   
    p1 = InStr(1, s, "0849494949", vbTextCompare)
    
    If p1 > 0 Then
        p1 = p1 + Len("0849494949")
        
        p2 = InStr(p1, s, "07myexcel", vbTextCompare)
        
        If p2 > 0 Then
            TextGiua2k = Mid(s, p1, p2 - p1)
        End If
    End If
End Function

Function DemKyTuThem0(ByVal txt As String) As String
    Dim soKyTu As Long
    
    soKyTu = Len(txt)
    
    If soKyTu < 10 Then
        DemKyTuThem0 = "0" & soKyTu
    Else
        DemKyTuThem0 = CStr(soKyTu)
    End If
End Function
