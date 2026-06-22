Attribute VB_Name = "aaaHamQR"
'MIT License

'Copyright (c) 2017 Yasunori Ikeda

'Permission is hereby granted, free of charge, to any person obtaining a copy
'of this software and associated documentation files (the "Software"), to deal
'in the Software without restriction, including without limitation the rights
'to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
'copies of the Software, and to permit persons to whom the Software is
'furnished to do so, subject to the following conditions:

'The above copyright notice and this permission notice shall be included in all
'copies or substantial portions of the Software.

'THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
'IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
'FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
'AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
'LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
'OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
'SOFTWARE.

Option Explicit

Private m_fs As Object
Private m_tempFolder As String

Sub taoqrpng()
Dim sbls As Symbols
Set sbls = CreateSymbols(charsetName:="UTF-8")
sbls.AppendText GetSetting("liliiliiliiiliilli", "Startup", "GNoidungqr")
sbls(0).SaveAs Application.ActiveWorkbook.Path & "\jpg\" & GetSetting("liliiliiliiiliilli", "Startup", "GTenqr"), fmt:=fmtPNG
End Sub
Sub hehe()
MsgBox GetSetting("liliiliiliiiliilli", "Startup", "GNoidungqrhangloat")
End Sub
Sub taoqrhangloat()
    If Len(m_tempFolder) = 0 Then
        m_tempFolder = Environ$("TEMP")
    End If
Dim sbls As Symbols
Set sbls = CreateSymbols(charsetName:="UTF-8")
sbls.AppendText GetSetting("liliiliiliiiliilli", "Startup", "GNoidungqrhangloat")
sbls(0).SaveAs m_tempFolder & "\" & GetSetting("liliiliiliiiliilli", "Startup", "GTenqrhangloat"), fmt:=fmtPNG
End Sub
Public Function E2E_QR(ByVal s As String, _
                   Optional ByVal charsetName As String = "UTF-8") As Variant
    
    Application.Volatile
    If Not (TypeOf Application.Caller Is Range) Then Exit Function

    If m_fs Is Nothing Then
        Set m_fs = CreateObject("Scripting.FileSystemObject")
    End If

    If Len(m_tempFolder) = 0 Then
        m_tempFolder = Environ$("TEMP")
    End If

On Error GoTo Catch
    Dim rng As Range
    Set rng = Application.Caller.MergeArea
    Call DeletePictures(rng)

    If Len(s) = 0 Then Exit Function

    Dim sbls As Symbols
    Set sbls = CreateSymbols(charsetName:=charsetName)
    Call sbls.AppendText(s)

    Dim filePath As String
    filePath = m_tempFolder & "\" & m_fs.GetTempName()

    If m_fs.FileExists(filePath) Then Call m_fs.DeleteFile(filePath)
    Call sbls(0).SaveAs(filePath, 2, fmt:=fmtEMF)

    Dim shp As Shape
    Set shp = AddPicture(filePath, rng)
    Call FitToCell(shp)
    Call FillShape(shp, vbWhite)

    E2E_QR = ""

Finally:
On Error GoTo 0
    If m_fs.FileExists(filePath) Then Call m_fs.DeleteFile(filePath)
    Exit Function
Catch:
    E2E_QR = CVErr(xlErrValue)
    Resume Finally
End Function
Public Function QR(ByVal s As String, _
                   Optional ByVal charsetName As String = "UTF-8") As Variant

    
    If Not (TypeOf Application.Caller Is Range) Then Exit Function

    If m_fs Is Nothing Then
        Set m_fs = CreateObject("Scripting.FileSystemObject")
    End If

    If Len(m_tempFolder) = 0 Then
        m_tempFolder = Environ$("TEMP")
    End If

On Error GoTo Catch
    Dim rng As Range
    Set rng = Application.Caller.MergeArea
    Call DeletePictures(rng)

    If Len(s) = 0 Then Exit Function

    Dim sbls As Symbols
    Set sbls = CreateSymbols(charsetName:=charsetName)
    Call sbls.AppendText(s)

    Dim filePath As String
    filePath = m_tempFolder & "\" & m_fs.GetTempName()

    If m_fs.FileExists(filePath) Then Call m_fs.DeleteFile(filePath)
    Call sbls(0).SaveAs(filePath, 2, fmt:=fmtEMF)

    Dim shp As Shape
    Set shp = AddPicture(filePath, rng)
    Call FitToCell(shp)
    Call FillShape(shp, vbWhite)

    QR = ""

Finally:
On Error GoTo 0
    If m_fs.FileExists(filePath) Then Call m_fs.DeleteFile(filePath)
    Exit Function
Catch:
    QR = CVErr(xlErrValue)
    Resume Finally
End Function

Private Sub DeletePictures(ByVal Target As Range)
    Dim ws As Worksheet
    Set ws = Target.Parent

    Dim shps As Shapes
    Set shps = ws.Shapes

    Dim shp As Shape
    Dim rng As Range
    Dim i As Long
    For i = shps.Count To 1 Step -1
        Set shp = shps(i)
        If shp.Type = msoPicture Then
            Set rng = ws.Range(shp.TopLeftCell, shp.BottomRightCell)
            If Not (Intersect(Target, rng) Is Nothing) Then shp.Delete
        End If
    Next
End Sub

Private Function AddPicture(ByVal filePath As String, ByVal Target As Range) As Shape
    Dim shps As Shapes
    Set shps = Target.Parent.Shapes

    Dim shp As Shape
    Set shp = shps.AddPicture(filePath, msoFalse, msoTrue, Target.Left, Target.Top, 0, 0)

    With shp
        Call .ScaleHeight(1, msoTrue)
        Call .ScaleWidth(1, msoTrue)
        .LockAspectRatio = msoTrue
        .Placement = xlMoveAndSize
    End With

    Set AddPicture = shp
End Function

Private Sub FillShape(ByVal shp As Shape, ByVal colorRgb As Long)
    With shp.Fill
        .ForeColor.RGB = colorRgb
        .Transparency = 0
        .Solid
    End With
End Sub

Private Sub FitToCell(ByVal shp As Shape)
    Dim rng As Range
    Set rng = shp.TopLeftCell.MergeArea

    If rng.Height * shp.Width <= rng.Width * shp.Height Then
        shp.Height = rng.Height - 3
    Else
        shp.Width = rng.Width - 3
    End If

    shp.Left = rng.Left + rng.Width / 2 - shp.Width / 2
    shp.Top = rng.Top + rng.Height / 2 - shp.Height / 2
End Sub
Function stringToUtf8ByteArray(strParam As String)

  Dim out() As Byte, i As Long, c As Long, p As Long
  ReDim out(0 To Len(strParam) * 4)
  p = -1
  For i = 1 To Len(strParam)
      c = AscW(Mid$(strParam, i, 1))
      If c < 0 And c > -32768 Then c = c And 65535
      If c < 128 Then
         p = p + 1: out(p) = c
      ElseIf c < 2048 Then
         p = p + 1: out(p) = (c \ 64) Or 192
         p = p + 1: out(p) = (c And 63) Or 128
      ElseIf ((c And 64512) = 55296) And (i + 1) <= Len(strParam) Then
        If ((AscW(Mid$(strParam, i + 1, 1)) And 64512) = 56320) Then
           c = 65536 + ((c And 1023) * 1024) + (AscW(Mid$(strParam, i + 1, 1)) And 1023)
           p = p + 1: out(p) = (c \ 262144) Or 240
           p = p + 1: out(p) = ((c \ 4096) And 63) Or 128
           p = p + 1: out(p) = (c And 63) Or 128
        End If
      Else
         p = p + 1: out(p) = (c \ 4096) Or 224
         p = p + 1: out(p) = ((c \ 64) And 63) Or 128
         p = p + 1: out(p) = (c And 63) Or 128
      End If
  Next i
  ReDim Preserve out(0 To p)
  stringToUtf8ByteArray = out
End Function

Function hexToByteArray(strParam As String)
  Dim arr() As Byte, i As Long
  If Len(strParam) Mod 2 = 1 Then
     MsgBox "Key string length must be multiple of 2"
     Exit Function
  End If
  ReDim arr(0 To Len(strParam) \ 2 - 1)
  For i = 1 To Len(strParam) Step 2
      arr((i - 1) \ 2) = VAL("&H" & Mid$(strParam, i, 2))
  Next i
  hexToByteArray = arr
End Function

Public Function crc_ccitt_ffff(strParam As String, Optional isHexString As Boolean = False) As String

  Const CRC_POLY_CCITT       As Long = &H1021&
  Const CRC_START_CCITT_FFFF As Long = &HFFFF&

  Dim CRC As Long, b() As Byte, c As Long, i As Long, j As Long
  Static crc_tabccitt(0 To 255) As Long, isInit As Boolean
                                                                             
  If Not isInit Then
     For i = 0 To 255
         CRC = 0
         c = i * 256
         For j = 0 To 7
             If (CRC Xor c) And 32768 Then
                CRC = (CRC * 2) Xor CRC_POLY_CCITT
             Else
                CRC = CRC * 2
             End If
             c = c * 2
         Next j
         crc_tabccitt(i) = CRC And 65535
     Next i
     isInit = True
  End If
                                                                             
                                                                             
                                    '
  If isHexString Then b = hexToByteArray(strParam) Else b = stringToUtf8ByteArray(strParam)
  CRC = CRC_START_CCITT_FFFF
  For i = 0 To UBound(b)
      CRC = (CRC * 256) Xor crc_tabccitt(((CRC \ 256) Xor b(i)) And 255)
      CRC = CRC And 65535
  Next i
  crc_ccitt_ffff = Hex(CRC)
  
       If Len(crc_ccitt_ffff) = 1 Then
  crc_ccitt_ffff = "000" & crc_ccitt_ffff
  End If
  
    If Len(crc_ccitt_ffff) = 2 Then
  crc_ccitt_ffff = "00" & crc_ccitt_ffff
  End If
  
  If Len(crc_ccitt_ffff) = 3 Then
  crc_ccitt_ffff = "0" & crc_ccitt_ffff
  End If
End Function

