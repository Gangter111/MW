Attribute VB_Name = "lliiilll111111"
'zzz_Docso_zzz_
Const l_i_i_l_1_l_i_l_1_1_1_1 = "225  224  7843 227  7841 259  7855 7857 7859 7861 7863 226  7845 7847 7849 7851 7853 233  232  7867 7869 7865 234  7871 7873 7875 7877 7879 237  236  7881 297  7883 243  242  7887 245  7885 244  7889 7891 7893 7895 7897 417  7899 7901 7903 7905 7907 250  249  7911 361  7909 432  7913 7915 7917 7919 7921 253  7923 7927 7929 7925 273  193  193  192  192  7842 7842 195  195  7840 7840 258  258  7854 7854 7856 7856 7858 7858 7860 7860 7862 7862 194  194  7844 7844 7846 7846 7848 7848 7850 7850 7852 7852 201  201  200  200  7866 7866 7868 7868 7864 7864 202  202  7870 7870 7872 7872 7874 7874 7876 7876 7878 7878 205  204  7880 296  7882 211  211  210  210  7886 7886 213  213  7884 7884 212  212  7888 7888 7890 7890 7892 7892 7894 7894 7896 7896 416  7898 7898 7900 7900 7902 7902 7904 7904 7906 7906 218  218  217  217  7910 7910 360  360  7908 7908 431  7912 7912 7914 7914 7916 7916 7918 7918 7920 7920 221  221  7922 7922 7926 7926 7928 7928 7924 272  "
Const l_i_i_l_1_l_i_1_l_1_1_1 = "12345 12345 1234512345 123451234512345 12345 1234512345 1234512345 1122334455  1122334455  11223344551122334455  1122334455123451122334455  1122334455 11223344551122334455 1122334455112233445 "
Const l_i_i_l_1_l_i_1_1_l_1_1 = "a  a  a  a  a  az az az az az az azzazzazzazzazzazze  e  e  e  e  ez ez ez ez ez ez i  i  i  i  i  o  o  o  o  o  oz oz oz oz oz oz ozzozzozzozzozzozzu  u  u  u  u  uz uz uz uz uz uz y  y  y  y  y  dz a  a  a  a  a  a  a  a  a  a  az az az az az az az az az az az az azzazzazzazzazzazzazzazzazzazzazzazze  e  e  e  e  e  e  e  e  e  ez ez ez ez ez ez ez ez ez ez ez ez i  i  i  i  i  o  o  o  o  o  o  o  o  o  o  oz oz oz oz oz oz oz oz oz oz oz oz ozzozzozzozzozzozzozzozzozzozzozzu  u  u  u  u  u  u  u  u  u  uz uz uz uz uz uz uz uz uz uz uz y  y  y  y  y  y  y  y  y  dz"
Const l_i_i_l_1_l_i_1_1_1_l_1 = "aaaaaaaaaaaaaaaaaeeeeeeeeeeeiiiiiooooooooooooooooouuuuuuuuuuuyyyyydAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAEEEEEEEEEEEEEEEEEEEEEEIIIIIOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOUUUUUUUUUUUUUUUUUUUUUYYYYYYYYYD"
Function l_i_i_l_1_l_i_1_1_1_1_l(text As String) As String
Dim l_i_i_l_1_l_l_i_1_1_1_1, CharCode, l_i_i_1_1_l_i_1_l_l_1_1, l_i_i_i_1_1_1_1_1_l_l_l As Long
l_i_i_l_1_l_i_1_1_1_1_l = text
l_i_i_l_1_l_l_i_1_1_1_1 = Array("aws", "awf", "awr", "awx", "awj", "aas", "aaf", "aar", "aax", "aaj", "ees", _
"eef", "eer", "eex", "eej", "oos", "oof", "oor", "oox", "ooj", "ows", "owf", "owr", "owx", _
"owj", "uws", "uwf", "uwr", "uwx", "uwj", "as", "af", "ar", "ax", "aj", "aw", "aa", "dd", _
"es", "ef", "er", "ex", "ej", "ee", "is", "if", "ir", "ix", "ij", "os", "of", "or", "ox", _
"oj", "oo", "ow", "us", "uf", "ur", "ux", "uj", "uw", "ys", "yf", "yr", "yx", "yj")
CharCode = Array(ChrW(7855), ChrW(7857), ChrW(7859), ChrW(7861), ChrW(7863), ChrW(7845), ChrW(7847), _
ChrW(7849), ChrW(7851), ChrW(7853), ChrW(7871), ChrW(7873), ChrW(7875), ChrW(7877), ChrW(7879), _
ChrW(7889), ChrW(7891), ChrW(7893), ChrW(7895), ChrW(7897), ChrW(7899), ChrW(7901), ChrW(7903), _
ChrW(7905), ChrW(7907), ChrW(7913), ChrW(7915), ChrW(7917), ChrW(7919), ChrW(7921), ChrW(225), _
ChrW(224), ChrW(7843), ChrW(227), ChrW(7841), ChrW(259), ChrW(226), ChrW(273), ChrW(233), ChrW(232), _
ChrW(7867), ChrW(7869), ChrW(7865), ChrW(234), ChrW(237), ChrW(236), ChrW(7881), ChrW(297), ChrW(7883), _
ChrW(243), ChrW(242), ChrW(7887), ChrW(245), ChrW(7885), ChrW(244), ChrW(417), ChrW(250), ChrW(249), _
ChrW(7911), ChrW(361), ChrW(7909), ChrW(432), ChrW(253), ChrW(7923), ChrW(7927), ChrW(7929), ChrW(7925))
l_i_i_1_1_l_i_1_l_l_1_1 = l_i_i_l_1_l_l_i_1_1_1_1

For l_i_i_i_1_1_1_1_1_l_l_l = 0 To UBound(CharCode)
l_i_i_l_1_l_i_1_1_1_1_l = Replace(l_i_i_l_1_l_i_1_1_1_1_l, l_i_i_1_1_l_i_1_l_l_1_1(l_i_i_i_1_1_1_1_1_l_l_l), CharCode(l_i_i_i_1_1_1_1_1_l_l_l))
l_i_i_l_1_l_i_1_1_1_1_l = Replace(l_i_i_l_1_l_i_1_1_1_1_l, UCase(l_i_i_1_1_l_i_1_l_l_1_1(l_i_i_i_1_1_1_1_1_l_l_l)), UCase(CharCode(l_i_i_i_1_1_1_1_1_l_l_l)))
Next l_i_i_i_1_1_1_1_1_l_l_l
Thoat:
End Function
Function HoTen(n, Optional ByVal na) As String


If IsMissing(na) Then na = " "
    Dim FirstName As String, LastName As String, cfname As String
       
    FirstName = Left(n, InStr(1, n, na))
    LastName = Right(n, Len(n) - InStrRev(n, na))
 HoTen = FirstName & LastName
    End Function

    
Function HoDem(n, Optional ByVal na) As String


If IsMissing(na) Then na = " "
    Dim FirstName As String, LastName As String, cfname As String
        
        LastName = Right(n, Len(n) - InStrRev(n, na))
    cfname = Left(n, Len(Trim(n)) - Len(LastName) - 1)
    HoDem = cfname
    End Function
    Function TenDem(n, Optional ByVal na) As String
On Error Resume Next
If InStr(HoDem(n), " ") > 0 Then
TenDem = Mid(HoDem(n), InStr(HoDem(n), " ") + 1, Len(n))
Else
TenDem = "a"
End If

    End Function

 Function Ho(n, Optional ByVal na) As String
 

 If IsMissing(na) Then na = " "
 Dim FirstName As String, LastName As String, cfname As String
        
    FirstName = Left(n, InStr(1, n, na) - 1)
    LastName = Right(n, Len(n) - InStrRev(n, na))
 Ho = FirstName
 
    End Function
    
    Function Ten(n, Optional ByVal na) As String

If IsMissing(na) Then na = " "
    Dim FirstName As String, LastName As String, cfname As String
          LastName = Right(n, Len(n) - InStrRev(n, na))
          Ten = LastName
    End Function

Function DocSo(So) As String
Dim Keyy As String
Keyy = Format(Fix(Abs(So)), "000000000000000000")
ijij = Array(l_i_i_l_1_l_i_1_1_1_1_l("khoong "), l_i_i_l_1_l_i_1_1_1_1_l("moojt "), "hai ", "ba ", l_i_i_l_1_l_i_1_1_1_1_l("boosn "), l_i_i_l_1_l_i_1_1_1_1_l("nawm "), _
l_i_i_l_1_l_i_1_1_1_1_l("sasu "), l_i_i_l_1_l_i_1_1_1_1_l("bary "), l_i_i_l_1_l_i_1_1_1_1_l("tasm "), l_i_i_l_1_l_i_1_1_1_1_l("chisn "), l_i_i_l_1_l_i_1_1_1_1_l("trieeju "), l_i_i_l_1_l_i_1_1_1_1_l("nghifn "), l_i_i_l_1_l_i_1_1_1_1_l("tyr "), l_i_i_l_1_l_i_1_1_1_1_l("trieeju "), l_i_i_l_1_l_i_1_1_1_1_l("nghifn "), "", l_i_i_l_1_l_i_1_1_1_1_l("trawm "), l_i_i_l_1_l_i_1_1_1_1_l("muwowi "), l_i_i_l_1_l_i_1_1_1_1_l("khoong muwowi khoong "), l_i_i_l_1_l_i_1_1_1_1_l("khoong muwowi"), l_i_i_l_1_l_i_1_1_1_1_l("ler"), l_i_i_l_1_l_i_1_1_1_1_l("muwowi khoong"), l_i_i_l_1_l_i_1_1_1_1_l("muwowi"), l_i_i_l_1_l_i_1_1_1_1_l("muwowi nawm"), l_i_i_l_1_l_i_1_1_1_1_l("muwowi lawm"), l_i_i_l_1_l_i_1_1_1_1_l("moojt muwowi"), l_i_i_l_1_l_i_1_1_1_1_l("muwowfi"), l_i_i_l_1_l_i_1_1_1_1_l("muwowi moojt"), l_i_i_l_1_l_i_1_1_1_1_l("muwowi moost"), l_i_i_l_1_l_i_1_1_1_1_l("aam "), "", "", "")
If So = 0 Then
DocSo = ijij(0)
Else
DocSo = ""
End If
For i = 1 To Len(Keyy)
If Left(Keyy, i) <> 0 And Mid(Keyy, (Int((i + 2) / 3) - 1) * 3 + 1, 3) <> 0 Then
DocSo = DocSo & ijij(Mid(Keyy, i, 1)) & ijij(-(9 + i / 3) * (i Mod 3 = 0) - (15 + i Mod 3) * (i Mod 3 <> 0))
ElseIf i = 9 And Mid(Keyy, 7, 3) = 0 And Left(Keyy, 6) <> 0 Then
DocSo = DocSo & ijij(12)
End If
Next
DocSo = IIf(So = 0, ijij(0), "") & IIf(Fix(So) <> 0, DocSo, "") & IIf(Fix(So) <> 0 And Fix(So) <> So, ijij(31), "") & IIf(Fix(So) <> So, IIf(Abs(So - Fix(So)) < 0.1, "", ijij(Left(Right(Format(Abs(So), "#.00"), 2), 1)) & ijij(17)) & ijij(Right(Format(So, "#.00"), 1)) & ijij(32), "")
DocSo = Trim(Replace(Replace(Replace(Replace(Replace(Replace(Replace(DocSo, ijij(18), ijij(15)), ijij(19), ijij(20)), ijij(21), ijij(22)), ijij(23), ijij(24)), ijij(25), ijij(26)), ijij(27), ijij(28)), ", ", " "))
If So < 0 Then
DocSo = ijij(29) & DocSo
End If
DocSo = UCase(Left(DocSo, 1)) & Mid(DocSo, 2)
End Function

Function Docsow2w(So As String) As String

    If InStr(1, So, "/") > 0 Then
    
    Dim sText As String
    Dim d As Date
    Dim dDay As Integer, dMonth As Integer, dYear As Integer
    Dim arr() As String


     socu = So
    sText = Trim(So)
    sText = Replace(sText, Chr(13), "")
    sText = Replace(sText, Chr(7), "")

   
    If Not (sText Like "##/##/##" Or sText Like "##/##/####") Then
        Docsow2w = ""
        GoTo tdnhe
    End If

    arr = Split(sText, "/")
    dDay = CInt(arr(0))
    dMonth = CInt(arr(1))
    dYear = CInt(arr(2))

    ' T? hi?u nam 2 ch? s?
    If Len(arr(2)) = 2 Then
        If dYear <= 49 Then
            dYear = 2000 + dYear
        Else
            dYear = 1900 + dYear
        End If
    End If


    d = DateSerial(dYear, dMonth, dDay)

    Docsow2w = NgayThangNam(d)
    GoTo tdnhe
    
Else

   j = Replace(So, ".", "")
   k = Replace(j, ",", ".")

   
    xDigit = Val(Trim(k))
    Docsow2w = Trim(DocSo(xDigit))
    
End If 'If InStr(1, so, "/") > 0 Then

tdnhe:
End Function

Function NgayThangNam(ByVal bDate As Date) As String
    Dim NGAY As String, Thang As String
    Dim Nam As Integer

    If Len(Day(bDate)) = 2 Then
        NGAY = Day(bDate)
    Else
        NGAY = "0" & Day(bDate)
    End If

    If Len(Month(bDate)) = 2 Then
        Thang = Month(bDate)
    Else
        Thang = "0" & Month(bDate)
    End If

    Nam = Year(bDate)

    NgayThangNam = l_i_i_l_1_l_i_1_1_1_1_l("Ngafy ") & _
                   NGAY & _
                   l_i_i_l_1_l_i_1_1_1_1_l(" thasng ") & _
                   Thang & _
                   " n" & ChrW(259) & "m " & Nam
End Function




Sub docngayrac()
    Dim sText As String
    Dim d As Date
    Dim dDay As Integer, dMonth As Integer, dYear As Integer
    Dim arr() As String

    ' Ki?m tra có ch?n van b?n không
    If Selection.Type <> wdSelectionNormal Then
        MsgBox "Vui ḷng bôi den ngày c?n d?c.", vbExclamation
        Exit Sub
    End If
socu = Selection.text
    sText = Trim(Selection.text)
    sText = Replace(sText, Chr(13), "")
    sText = Replace(sText, Chr(7), "")

    ' Ki?m tra d?nh d?ng dd/mm/yy ho?c dd/mm/yyyy
  '  If Not (sText Like "##/##/##" Or sText Like "##/##/####") Then
      '  MsgBox "Ngày không dúng d?nh d?ng dd/mm/yy ho?c dd/mm/yyyy", vbCritical
      '  Exit Sub
  '  End If
  
  If InStr(1, sText, "/") = 0 Then
  Exit Sub
  End If

    arr = Split(sText, "/")
    dDay = CInt(arr(0))
    dMonth = CInt(arr(1))
    dYear = CInt(arr(2))

    ' T? hi?u nam 2 ch? s?
    If Len(arr(2)) = 2 Then
        If dYear <= 49 Then
            dYear = 2000 + dYear
        Else
            dYear = 1900 + dYear
        End If
    End If

    On Error GoTo LoiNgay
    d = DateSerial(dYear, dMonth, dDay)

    ' Thay th? Selection b?ng ch?
    Selection.text = socu & " " & NgayThangNam(d)
    Exit Sub

LoiNgay:
    MsgBox "Không th? chuy?n d?i ngày tháng.", vbCritical
End Sub

Function Dich_EN_VI(ByVal sText$, Optional ByVal FromLang, Optional ByVal ToLang)
On Error Resume Next
Dim p1&, p2&, url$, resp$
If IsMissing(FromLang) Then FromLang = GetSetting("MyWord", "Startup", "DichGoogle_Tu")
  If IsMissing(ToLang) Then ToLang = GetSetting("MyWord", "Startup", "DichGoogle_Den")
url = "https://translate.google.com/m?hl=[from]&sl=[from]&tl=[to]&ie=UTF-8&prev=_m&q=" & WorksheetFunction.EncodeURL(sText)
url = Replace(url, "[to]", ToLang)
url = Replace(url, "[from]", FromLang)
resp = WorksheetFunction.WebService(url)
p1 = InStr(resp, "<div class=""result-container"">")
If p1 Then
    p1 = p1 + Len("<div class=""result-container"">")
    p2 = InStr(p1, resp, "</div>")
    Dich_EN_VI = Mid$(resp, p1, p2 - p1)
End If
End Function




