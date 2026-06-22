Attribute VB_Name = "TimKiemDanhDau"
Attribute VB_Base = "0{76B8A89B-6C52-4E09-81FE-FE837B5073B9}{02EBAF07-A93C-499E-A6D6-AC822429A3FD}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub CommandButton1_Click()
Application.ScreenUpdating = False
Dim j As Long, strFnd As String, HiLt As Long
HiLt = Options.DefaultHighlightColorIndex
Options.DefaultHighlightColorIndex = wdBrightGreen

strFnd = TextBox1.Value

With ActiveDocument.range.Find
  .ClearFormatting
  .Replacement.ClearFormatting
  .MatchWholeWord = True
  .MatchCase = False
  .Replacement.Highlight = True
  For j = 0 To UBound(Split(strFnd, "|"))
    .text = Split(strFnd, "|")(j)
    .Replacement.text = "^&"
    .Execute Replace:=wdReplaceAll
  Next
End With
Options.DefaultHighlightColorIndex = HiLt
Application.ScreenUpdating = True
End Sub

Private Sub CommandButton2_Click()
Call NguyenGiangVTV1
Call NguyenGiangVTV2
End Sub

Sub NguyenGiangVTV1()
   Dim strArray
    Dim range As range
    Dim i As Long
    Dim numberOfUniqMatches As Integer
    Dim totalMatches As Integer
    
    totalMatches = 0
   
    Dim xlApp As Object
    Dim xlBook As Object
    Const strWorkBookName As String = "C:\BanThoisu\NguyenTac_Chung.xlsx"
    On Error Resume Next
    Set xlApp = GetObject(, "Excel.Application")
    If Err Then
        Set xlApp = CreateObject("Excel.Application")
    End If
    On Error GoTo 0
    
    Set xlBook = xlApp.Workbooks.Open(fileName:=strWorkBookName)

    xlApp.Visible = True

    dongcuoi = xlApp.ActiveSheet.range("A65000").End(xlUp).row
    strArray = xlApp.ActiveSheet.range("A1:A" & dongcuoi).Value
    xlBook.Close SaveChanges:=False
    Set xlBook = Nothing
    'xlApp.Quit
    
     
    Set xlApp = Nothing

For i = 1 To UBound(strArray, 1)
 If Len(strArray(i, 1)) = 0 Or strArray(i, 1) = " " Then
 GoTo boqua
 End If
    numberOfUniqMatches = 0
    Set range = ActiveDocument.range

    With range.Find
    .text = strArray(i, 1)
    .Format = True
    .MatchCase = False
    .MatchWholeWord = False
    .MatchWildcards = False
    .MatchFuzzy = False
    .MatchPhrase = True
    .MatchSoundsLike = False
    .MatchAllWordForms = False
        Do While .Execute(Forward:=True) = True
                numberOfUniqMatches = numberOfUniqMatches + 1
                totalMatches = totalMatches + 1
                range.HighlightColorIndex = wdYellow
        Loop
    End With
boqua:
Next

    If totalMatches <= 0 Then
        SaveSetting "NguyenGiangVTV", "Startup", "HienthiDauhieu", "Ko"
    Else
        SaveSetting "NguyenGiangVTV", "Startup", "HienthiDauhieu", "Co"
    End If
End Sub

Sub NguyenGiangVTV2()
   Dim strArray
    Dim range As range
    Dim i As Long
    Dim numberOfUniqMatches As Integer
    Dim totalMatches As Integer
    
    totalMatches = 0
   
    Dim xlApp As Object
    Dim xlBook As Object
    Const strWorkBookName As String = "C:\BanThoisu\NguyenTac_CaNhan.xlsx"
    On Error Resume Next
    Set xlApp = GetObject(, "Excel.Application")
    If Err Then
        Set xlApp = CreateObject("Excel.Application")
    End If
    On Error GoTo 0
    
    Set xlBook = xlApp.Workbooks.Open(fileName:=strWorkBookName)

    xlApp.Visible = True

    dongcuoi = xlApp.ActiveSheet.range("A65000").End(xlUp).row
    strArray = xlApp.ActiveSheet.range("A1:A" & dongcuoi).Value
    xlBook.Close SaveChanges:=False
    Set xlBook = Nothing
    'xlApp.Quit
    
     
    Set xlApp = Nothing

For i = 1 To UBound(strArray, 1)
 If Len(strArray(i, 1)) = 0 Or strArray(i, 1) = " " Then
 GoTo boqua
 End If
    numberOfUniqMatches = 0
    Set range = ActiveDocument.range

    With range.Find
    .text = strArray(i, 1)
    .Format = True
    .MatchCase = False
    .MatchWholeWord = False
    .MatchWildcards = False
    .MatchFuzzy = False
    .MatchPhrase = True
    .MatchSoundsLike = False
    .MatchAllWordForms = False
        Do While .Execute(Forward:=True) = True
                numberOfUniqMatches = numberOfUniqMatches + 1
                totalMatches = totalMatches + 1
                range.HighlightColorIndex = wdYellow
        Loop
    End With
boqua:
Next

    If totalMatches <= 0 And GetSetting("NguyenGiangVTV", "Startup", "HienthiDauhieu") = "Ko" Then
        MsgBox "Khong co tu nao Vi pham nguyen tac."
    Else
        MsgBox "Da tim thay cac Tu vi pham nguyen tac va danh dau thanh mau Vang"
    End If
End Sub

