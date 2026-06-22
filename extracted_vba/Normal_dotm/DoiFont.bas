Attribute VB_Name = "DoiFont"
'Option Explicit
Const CodUni = "225  224  7843 227  7841 259  7855 7857 7859 7861 7863 226  7845 7847 7849 7851 7853 233  232  7867 7869 7865 234  7871 7873 7875 7877 7879 237  236  7881 297  7883 243  242  7887 245  7885 244  7889 7891 7893 7895 7897 417  7899 7901 7903 7905 7907 250  249  7911 361  7909 432  7913 7915 7917 7919 7921 253  7923 7927 7929 7925 273  193  193  192  192  7842 7842 195  195  7840 7840 258  258  7854 7854 7856 7856 7858 7858 7860 7860 7862 7862 194  194  7844 7844 7846 7846 7848 7848 7850 7850 7852 7852 201  201  200  200  7866 7866 7868 7868 7864 7864 202  202  7870 7870 7872 7872 7874 7874 7876 7876 7878 7878 205  204  7880 296  7882 211  211  210  210  7886 7886 213  213  7884 7884 212  212  7888 7888 7890 7890 7892 7892 7894 7894 7896 7896 416  7898 7898 7900 7900 7902 7902 7904 7904 7906 7906 218  218  217  217  7910 7910 360  360  7908 7908 431  7912 7912 7914 7914 7916 7916 7918 7918 7920 7920 221  221  7922 7922 7926 7926 7928 7928 7924 272  "
Const StrDau = "12345 12345 1234512345 123451234512345 12345 1234512345 1234512345 1122334455  1122334455  11223344551122334455  1122334455123451122334455  1122334455 11223344551122334455 1122334455112233445 "
Const StrMa = "a  a  a  a  a  az az az az az az azzazzazzazzazzazze  e  e  e  e  ez ez ez ez ez ez i  i  i  i  i  o  o  o  o  o  oz oz oz oz oz oz ozzozzozzozzozzozzu  u  u  u  u  uz uz uz uz uz uz y  y  y  y  y  dz a  a  a  a  a  a  a  a  a  a  az az az az az az az az az az az az azzazzazzazzazzazzazzazzazzazzazzazze  e  e  e  e  e  e  e  e  e  ez ez ez ez ez ez ez ez ez ez ez ez i  i  i  i  i  o  o  o  o  o  o  o  o  o  o  oz oz oz oz oz oz oz oz oz oz oz oz ozzozzozzozzozzozzozzozzozzozzozzu  u  u  u  u  u  u  u  u  u  uz uz uz uz uz uz uz uz uz uz uz y  y  y  y  y  y  y  y  y  dz"
Const Str0dau = "aaaaaaaaaaaaaaaaaeeeeeeeeeeeiiiiiooooooooooooooooouuuuuuuuuuuyyyyydAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAEEEEEEEEEEEEEEEEEEEEEEIIIIIOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOOUUUUUUUUUUUUUUUUUUUUUYYYYYYYYYD"
Function LoaiDau(text As String) As String
text = text & " "
madau = " "
For n = 1 To Len(text) - 1
  kytu = Mid(text, n, 1)
  codkytu = AscW(kytu) & String(5 - Len(CStr(AscW(kytu))), " ")
  ViTri = (InStr(1, CodUni, codkytu, 0) + 4) / 5
  If ViTri >= 1 Then
    newText = newText & Mid(Str0dau, ViTri, 1)
  Else
    newText = newText & kytu
  End If
Next
LoaiDau = newText
End Function
Function TCVN3toVNI(vnstr As String)
Dim c As String, i As Long
   For i = 1 To Len(vnstr)
      c = Mid(vnstr, i, 1)
      Select Case c
         Case "a": c = "a"
         Case "¸": c = "aù"
         Case "µ": c = "aø"
         Case "¶": c = "aû"
         Case "·": c = "aơ"
         Case "¹": c = "aï"
         Case "¨": c = "aê"
         Case "¾": c = "aé"
         Case "»": c = "aè"
         Case "¼": c = "aú"
         Case "½": c = "aü"
         Case "Æ": c = "aë"
         Case "©": c = "aâ"
         Case "Ê": c = "aá"
         Case "Ç": c = "aà"
         Case "È": c = "aå"
         Case "É": c = "aă"
         Case "Ë": c = "aä"
         Case "e": c = "e"
         Case "Đ": c = "eù"
         Case "̀": c = "eø"
         Case "Î": c = "eû"
         Case "Ï": c = "eơ"
         Case "Ñ": c = "eï"
         Case "ª": c = "eâ"
         Case "Ơ": c = "eá"
         Case "̉": c = "eà"
         Case "Ó": c = "eå"
         Case "Ô": c = "eă"
         Case "Ö": c = "eä"
         Case "o": c = "o"
         Case "ă": c = "où"
         Case "ß": c = "oø"
         Case "á": c = "oû"
         Case "â": c = "oơ"
         Case "ä": c = "oï"
         Case "«": c = "oâ"
         Case "è": c = "oá"
         Case "å": c = "oà"
         Case "æ": c = "oå"
         Case "ç": c = "oă"
         Case "é": c = "oä"
         Case "¬": c = "ô"
         Case "í": c = "ôù"
         Case "ê": c = "ôø"
         Case "ë": c = "ôû"
         Case "́": c = "ôơ"
         Case "î": c = "ôï"
         Case "i": c = "i"
         Case "Ư": c = "í"
         Case "×": c = "́"
         Case "Ø": c = "æ"
         Case "Ü": c = "ó"
         Case "̃": c = "̣"
         Case "u": c = "u"
         Case "ó": c = "uù"
         Case "ï": c = "uø"
         Case "ñ": c = "uû"
         Case "̣": c = "uơ"
         Case "ô": c = "uï"
         Case "­": c = "ö"
         Case "ø": c = "öù"
         Case "ơ": c = "uø"
         Case "ö": c = "öû"
         Case "÷": c = "öơ"
         Case "ù": c = "öï"
         Case "y": c = "y"
         Case "ư": c = "yù"
         Case "ú": c = "yø"
         Case "û": c = "yû"
         Case "ü": c = "yơ"
         Case "₫": c = "î"
         Case "®": c = "ñ"
         Case "A": c = "A"
         Case "¡": c = "AÊ"
         Case "¢": c = "AÂ"
         Case "E": c = "E"
         Case "£": c = "EÂ"
         Case "O": c = "O"
         Case "¤": c = "OÂ"
         Case "¥": c = "Ô"
         Case "I": c = "I"
         Case "U": c = "U"
         Case "¦": c = "Ö"
         Case "Y": c = "Y"
         Case "§": c = "Ñ"
      End Select
      TCVN3toVNI = TCVN3toVNI + c
   Next i
End Function
Function TCVN3toUNICODE(vnstr As String)
Dim c As String, i As Long
   For i = 1 To Len(vnstr)
      c = Mid(vnstr, i, 1)
      Select Case c
         Case "a": c = ChrW$(97)
         Case "¸": c = ChrW$(225)
         Case "µ": c = ChrW$(224)
         Case "¶": c = ChrW$(7843)
         Case "·": c = ChrW$(227)
         Case "¹": c = ChrW$(7841)
         Case "¨": c = ChrW$(259)
         Case "¾": c = ChrW$(7855)
         Case "»": c = ChrW$(7857)
         Case "¼": c = ChrW$(7859)
         Case "½": c = ChrW$(7861)
         Case "Æ": c = ChrW$(7863)
         Case "©": c = ChrW$(226)
         Case "Ê": c = ChrW$(7845)
         Case "Ç": c = ChrW$(7847)
         Case "È": c = ChrW$(7849)
         Case "É": c = ChrW$(7851)
         Case "Ë": c = ChrW$(7853)
         Case "e": c = ChrW$(101)
         Case "Đ": c = ChrW$(233)
         Case "̀": c = ChrW$(232)
         Case "Î": c = ChrW$(7867)
         Case "Ï": c = ChrW$(7869)
         Case "Ñ": c = ChrW$(7865)
         Case "ª": c = ChrW$(234)
         Case "Ơ": c = ChrW$(7871)
         Case "̉": c = ChrW$(7873)
         Case "Ó": c = ChrW$(7875)
         Case "Ô": c = ChrW$(7877)
         Case "Ö": c = ChrW$(7879)
         Case "o": c = ChrW$(111)
         Case "ă": c = ChrW$(243)
         Case "ß": c = ChrW$(242)
         Case "á": c = ChrW$(7887)
         Case "â": c = ChrW$(245)
         Case "ä": c = ChrW$(7885)
         Case "«": c = ChrW$(244)
         Case "è": c = ChrW$(7889)
         Case "å": c = ChrW$(7891)
         Case "æ": c = ChrW$(7893)
         Case "ç": c = ChrW$(7895)
         Case "é": c = ChrW$(7897)
         Case "¬": c = ChrW$(417)
         Case "í": c = ChrW$(7899)
         Case "ê": c = ChrW$(7901)
         Case "ë": c = ChrW$(7903)
         Case "́": c = ChrW$(7905)
         Case "î": c = ChrW$(7907)
         Case "i": c = ChrW$(105)
         Case "Ư": c = ChrW$(237)
         Case "×": c = ChrW$(236)
         Case "Ø": c = ChrW$(7881)
         Case "Ü": c = ChrW$(297)
         Case "̃": c = ChrW$(7883)
         Case "u": c = ChrW$(117)
         Case "ó": c = ChrW$(250)
         Case "ï": c = ChrW$(249)
         Case "ñ": c = ChrW$(7911)
         Case "̣": c = ChrW$(361)
         Case "ô": c = ChrW$(7909)
         Case "­": c = ChrW$(432)
         Case "ø": c = ChrW$(7913)
         Case "ơ": c = ChrW$(7915)
         Case "ö": c = ChrW$(7917)
         Case "÷": c = ChrW$(7919)
         Case "ù": c = ChrW$(7921)
         Case "y": c = ChrW$(121)
         Case "ư": c = ChrW$(253)
         Case "ú": c = ChrW$(7923)
         Case "û": c = ChrW$(7927)
         Case "ü": c = ChrW$(7929)
         Case "₫": c = ChrW$(7925)
         Case "®": c = ChrW$(273)
         Case "A": c = ChrW$(65)
         Case "¡": c = ChrW$(258)
         Case "¢": c = ChrW$(194)
         Case "E": c = ChrW$(69)
         Case "£": c = ChrW$(202)
         Case "O": c = ChrW$(79)
         Case "¤": c = ChrW$(212)
         Case "¥": c = ChrW$(416)
         Case "I": c = ChrW$(73)
         Case "U": c = ChrW$(85)
         Case "¦": c = ChrW$(431)
         Case "Y": c = ChrW$(89)
         Case "§": c = ChrW$(272)
      End Select
      TCVN3toUNICODE = TCVN3toUNICODE + c
   Next i
End Function
Function UNICODEtoTCVN3(vnstr As String)
Dim c As String, i As Long
   For i = 1 To Len(vnstr)
      c = Mid(vnstr, i, 1)
      Select Case c
         Case ChrW$(97): c = "a"
         Case ChrW$(225): c = "¸"
         Case ChrW$(224): c = "µ"
         Case ChrW$(7843): c = "¶"
         Case ChrW$(227): c = "·"
         Case ChrW$(7841): c = "¹"
         Case ChrW$(259): c = "¨"
         Case ChrW$(7855): c = "¾"
         Case ChrW$(7857): c = "»"
         Case ChrW$(7859): c = "¼"
         Case ChrW$(7861): c = "½"
         Case ChrW$(7863): c = "Æ"
         Case ChrW$(226): c = "©"
         Case ChrW$(7845): c = "Ê"
         Case ChrW$(7847): c = "Ç"
         Case ChrW$(7849): c = "È"
         Case ChrW$(7851): c = "É"
         Case ChrW$(7853): c = "Ë"
         Case ChrW$(101): c = "e"
         Case ChrW$(233): c = "Đ"
         Case ChrW$(232): c = "̀"
         Case ChrW$(7867): c = "Î"
         Case ChrW$(7869): c = "Ï"
         Case ChrW$(7865): c = "Ñ"
         Case ChrW$(234): c = "ª"
         Case ChrW$(7871): c = "Ơ"
         Case ChrW$(7873): c = "̉"
         Case ChrW$(7875): c = "Ó"
         Case ChrW$(7877): c = "Ô"
         Case ChrW$(7879): c = "Ö"
         Case ChrW$(111): c = "o"
         Case ChrW$(243): c = "ă"
         Case ChrW$(242): c = "ß"
         Case ChrW$(7887): c = "á"
         Case ChrW$(245): c = "â"
         Case ChrW$(7885): c = "ä"
         Case ChrW$(244): c = "«"
         Case ChrW$(7889): c = "è"
         Case ChrW$(7891): c = "å"
         Case ChrW$(7893): c = "æ"
         Case ChrW$(7895): c = "ç"
         Case ChrW$(7897): c = "é"
         Case ChrW$(417): c = "¬"
         Case ChrW$(7899): c = "í"
         Case ChrW$(7901): c = "ê"
         Case ChrW$(7903): c = "ë"
         Case ChrW$(7905): c = "́"
         Case ChrW$(7907): c = "î"
         Case ChrW$(105): c = "i"
         Case ChrW$(237): c = "Ư"
         Case ChrW$(236): c = "×"
         Case ChrW$(7881): c = "Ø"
         Case ChrW$(297): c = "Ü"
         Case ChrW$(7883): c = "̃"
         Case ChrW$(117): c = "u"
         Case ChrW$(250): c = "ó"
         Case ChrW$(249): c = "ï"
         Case ChrW$(7911): c = "ñ"
         Case ChrW$(361): c = "̣"
         Case ChrW$(7909): c = "ô"
         Case ChrW$(432): c = "­"
         Case ChrW$(7913): c = "ø"
         Case ChrW$(7915): c = "ơ"
         Case ChrW$(7917): c = "ö"
         Case ChrW$(7919): c = "÷"
         Case ChrW$(7921): c = "ù"
         Case ChrW$(121): c = "y"
         Case ChrW$(253): c = "ư"
         Case ChrW$(7923): c = "ú"
         Case ChrW$(7927): c = "û"
         Case ChrW$(7929): c = "ü"
         Case ChrW$(7925): c = "₫"
         Case ChrW$(273): c = "®"
         Case ChrW$(65): c = "A"
         Case ChrW$(193): c = "¸"
         Case ChrW$(192): c = "µ"
         Case ChrW$(7842): c = "¶"
         Case ChrW$(195): c = "·"
         Case ChrW$(7840): c = "¹"
         Case ChrW$(258): c = "¡"
         Case ChrW$(7854): c = "¾"
         Case ChrW$(7856): c = "»"
         Case ChrW$(7858): c = "¼"
         Case ChrW$(7860): c = "½"
         Case ChrW$(7862): c = "Æ"
         Case ChrW$(194): c = "¢"
         Case ChrW$(7844): c = "Ê"
         Case ChrW$(7846): c = "Ç"
         Case ChrW$(7848): c = "È"
         Case ChrW$(7850): c = "É"
         Case ChrW$(7852): c = "Ë"
         Case ChrW$(69): c = "E"
         Case ChrW$(201): c = "Đ"
         Case ChrW$(200): c = "̀"
         Case ChrW$(7866): c = "Î"
         Case ChrW$(7868): c = "Ï"
         Case ChrW$(7864): c = "Ñ"
         Case ChrW$(202): c = "£"
         Case ChrW$(7870): c = "Ơ"
         Case ChrW$(7872): c = "̉"
         Case ChrW$(7874): c = "Ó"
         Case ChrW$(7876): c = "Ô"
         Case ChrW$(7878): c = "Ö"
         Case ChrW$(79): c = "O"
         Case ChrW$(211): c = "ă"
         Case ChrW$(210): c = "ß"
         Case ChrW$(7886): c = "á"
         Case ChrW$(213): c = "â"
         Case ChrW$(7884): c = "ä"
         Case ChrW$(212): c = "¤"
         Case ChrW$(7888): c = "è"
         Case ChrW$(7890): c = "å"
         Case ChrW$(7892): c = "æ"
         Case ChrW$(7894): c = "ç"
         Case ChrW$(7896): c = "é"
         Case ChrW$(416): c = "¥"
         Case ChrW$(7898): c = "í"
         Case ChrW$(7900): c = "ê"
         Case ChrW$(7902): c = "ë"
         Case ChrW$(7904): c = "́"
         Case ChrW$(7906): c = "î"
         Case ChrW$(73): c = "I"
         Case ChrW$(205): c = "Ư"
         Case ChrW$(204): c = "×"
         Case ChrW$(7880): c = "Ø"
         Case ChrW$(296): c = "Ü"
         Case ChrW$(7882): c = "̃"
         Case ChrW$(85): c = "U"
         Case ChrW$(218): c = "ó"
         Case ChrW$(217): c = "ï"
         Case ChrW$(7910): c = "ñ"
         Case ChrW$(360): c = "̣"
         Case ChrW$(7908): c = "ô"
         Case ChrW$(431): c = "¦"
         Case ChrW$(7912): c = "ø"
         Case ChrW$(7914): c = "ơ"
         Case ChrW$(7916): c = "ö"
         Case ChrW$(7918): c = "÷"
         Case ChrW$(7920): c = "ù"
         Case ChrW$(89): c = "Y"
         Case ChrW$(221): c = "ư"
         Case ChrW$(7922): c = "ú"
         Case ChrW$(7926): c = "û"
         Case ChrW$(7928): c = "ü"
         Case ChrW$(7924): c = "₫"
         Case ChrW$(272): c = "§"
      End Select
      UNICODEtoTCVN3 = UNICODEtoTCVN3 + c
   Next i
End Function
Function UNICODEtoVNI(vnstr As String)
Dim c As String, i As Long
   For i = 1 To Len(vnstr)
      c = Mid(vnstr, i, 1)
      Select Case c
         Case ChrW$(97): c = "a"
         Case ChrW$(225): c = "aù"
         Case ChrW$(224): c = "aø"
         Case ChrW$(7843): c = "aû"
         Case ChrW$(227): c = "aơ"
         Case ChrW$(7841): c = "aï"
         Case ChrW$(259): c = "aê"
         Case ChrW$(7855): c = "aé"
         Case ChrW$(7857): c = "aè"
         Case ChrW$(7859): c = "aú"
         Case ChrW$(7861): c = "aü"
         Case ChrW$(7863): c = "aë"
         Case ChrW$(226): c = "aâ"
         Case ChrW$(7845): c = "aá"
         Case ChrW$(7847): c = "aà"
         Case ChrW$(7849): c = "aå"
         Case ChrW$(7851): c = "aă"
         Case ChrW$(7853): c = "aä"
         Case ChrW$(101): c = "e"
         Case ChrW$(233): c = "eù"
         Case ChrW$(232): c = "eø"
         Case ChrW$(7867): c = "eû"
         Case ChrW$(7869): c = "eơ"
         Case ChrW$(7865): c = "eï"
         Case ChrW$(234): c = "eâ"
         Case ChrW$(7871): c = "eá"
         Case ChrW$(7873): c = "eà"
         Case ChrW$(7875): c = "eå"
         Case ChrW$(7877): c = "eă"
         Case ChrW$(7879): c = "eä"
         Case ChrW$(111): c = "o"
         Case ChrW$(243): c = "où"
         Case ChrW$(242): c = "oø"
         Case ChrW$(7887): c = "oû"
         Case ChrW$(245): c = "oơ"
         Case ChrW$(7885): c = "oï"
         Case ChrW$(244): c = "oâ"
         Case ChrW$(7889): c = "oá"
         Case ChrW$(7891): c = "oà"
         Case ChrW$(7893): c = "oå"
         Case ChrW$(7895): c = "oă"
         Case ChrW$(7897): c = "oä"
         Case ChrW$(417): c = "ô"
         Case ChrW$(7899): c = "ôù"
         Case ChrW$(7901): c = "ôø"
         Case ChrW$(7903): c = "ôû"
         Case ChrW$(7905): c = "ôơ"
         Case ChrW$(7907): c = "ôï"
         Case ChrW$(105): c = "i"
         Case ChrW$(237): c = "í"
         Case ChrW$(236): c = "́"
         Case ChrW$(7881): c = "æ"
         Case ChrW$(297): c = "ó"
         Case ChrW$(7883): c = "̣"
         Case ChrW$(117): c = "u"
         Case ChrW$(250): c = "uù"
         Case ChrW$(249): c = "uø"
         Case ChrW$(7911): c = "uû"
         Case ChrW$(361): c = "uơ"
         Case ChrW$(7909): c = "uï"
         Case ChrW$(432): c = "ö"
         Case ChrW$(7913): c = "öù"
         Case ChrW$(7915): c = "uø"
         Case ChrW$(7917): c = "öû"
         Case ChrW$(7919): c = "öơ"
         Case ChrW$(7921): c = "öï"
         Case ChrW$(121): c = "y"
         Case ChrW$(253): c = "yù"
         Case ChrW$(7923): c = "yø"
         Case ChrW$(7927): c = "yû"
         Case ChrW$(7929): c = "yơ"
         Case ChrW$(7925): c = "î"
         Case ChrW$(273): c = "ñ"
         Case ChrW$(65): c = "A"
         Case ChrW$(193): c = "AÙ"
         Case ChrW$(192): c = "AØ"
         Case ChrW$(7842): c = "AÛ"
         Case ChrW$(195): c = "AƠ"
         Case ChrW$(7840): c = "AÏ"
         Case ChrW$(258): c = "AÊ"
         Case ChrW$(7854): c = "AÉ"
         Case ChrW$(7856): c = "AÈ"
         Case ChrW$(7858): c = "AÚ"
         Case ChrW$(7860): c = "AÜ"
         Case ChrW$(7862): c = "AË"
         Case ChrW$(194): c = "AÂ"
         Case ChrW$(7844): c = "AÁ"
         Case ChrW$(7846): c = "AÀ"
         Case ChrW$(7848): c = "AÅ"
         Case ChrW$(7850): c = "AĂ"
         Case ChrW$(7852): c = "AÄ"
         Case ChrW$(69): c = "E"
         Case ChrW$(201): c = "EÙ"
         Case ChrW$(200): c = "EØ"
         Case ChrW$(7866): c = "EÛ"
         Case ChrW$(7868): c = "EƠ"
         Case ChrW$(7864): c = "EÏ"
         Case ChrW$(202): c = "EÂ"
         Case ChrW$(7870): c = "EÁ"
         Case ChrW$(7872): c = "EÀ"
         Case ChrW$(7874): c = "EÅ"
         Case ChrW$(7876): c = "EĂ"
         Case ChrW$(7878): c = "EÄ"
         Case ChrW$(79): c = "O"
         Case ChrW$(211): c = "OÙ"
         Case ChrW$(210): c = "OØ"
         Case ChrW$(7886): c = "OÛ"
         Case ChrW$(213): c = "OƠ"
         Case ChrW$(7884): c = "OÏ"
         Case ChrW$(212): c = "OÂ"
         Case ChrW$(7888): c = "OÁ"
         Case ChrW$(7890): c = "OÀ"
         Case ChrW$(7892): c = "OÅ"
         Case ChrW$(7894): c = "OĂ"
         Case ChrW$(7896): c = "OÄ"
         Case ChrW$(416): c = "Ô"
         Case ChrW$(7898): c = "ÔÙ"
         Case ChrW$(7900): c = "ÔØ"
         Case ChrW$(7902): c = "ÔÛ"
         Case ChrW$(7904): c = "ÔƠ"
         Case ChrW$(7906): c = "ÔÏ"
         Case ChrW$(73): c = "I"
         Case ChrW$(205): c = "Í"
         Case ChrW$(204): c = "̀"
         Case ChrW$(7880): c = "Æ"
         Case ChrW$(296): c = "Ó"
         Case ChrW$(7882): c = "̉"
         Case ChrW$(85): c = "U"
         Case ChrW$(218): c = "UÙ"
         Case ChrW$(217): c = "UØ"
         Case ChrW$(7910): c = "UÛ"
         Case ChrW$(360): c = "UƠ"
         Case ChrW$(7908): c = "UÏ"
         Case ChrW$(431): c = "Ö"
         Case ChrW$(7912): c = "ÖÙ"
         Case ChrW$(7914): c = "ÖØ"
         Case ChrW$(7916): c = "ÖÛ"
         Case ChrW$(7918): c = "ÖƠ"
         Case ChrW$(7920): c = "ÖÏ"
         Case ChrW$(89): c = "Y"
         Case ChrW$(221): c = "YÙ"
         Case ChrW$(7922): c = "YØ"
         Case ChrW$(7926): c = "YÛ"
         Case ChrW$(7928): c = "YƠ"
         Case ChrW$(7924): c = "Î"
         Case ChrW$(272): c = "Ñ"
      End Select
      UNICODEtoVNI = UNICODEtoVNI + c
   Next i
End Function

Function VNItoUNICODE(vnstr As String)
Dim c As String, i As Long
Dim db As Boolean
   For i = 1 To Len(vnstr)
      db = False
      If i < Len(vnstr) Then
         c = Mid(vnstr, i + 1, 1)
         If c = "ù" Or c = "ø" Or c = "û" Or c = "ơ" Or c = "ï" Or _
            c = "ê" Or c = "é" Or c = "è" Or c = "ú" Or c = "ü" Or c = "ë" Or _
            c = "â" Or c = "á" Or c = "à" Or c = "å" Or c = "ă" Or c = "ä" Or _
            c = "Ù" Or c = "Ø" Or c = "Û" Or c = "Ơ" Or c = "Ï" Or _
            c = "Ê" Or c = "É" Or c = "È" Or c = "Ú" Or c = "Ü" Or c = "Ë" Or _
            c = "Â" Or c = "Á" Or c = "À" Or c = "Å" Or c = "Ă" Or c = "Ä" Then db = True
      End If
      If db Then
         c = Mid(vnstr, i, 2)
         Select Case c
            Case "aù": c = ChrW$(225)
            Case "aø": c = ChrW$(224)
            Case "aû": c = ChrW$(7843)
            Case "aơ": c = ChrW$(227)
            Case "aï": c = ChrW$(7841)
            Case "aê": c = ChrW$(259)
            Case "aé": c = ChrW$(7855)
            Case "aè": c = ChrW$(7857)
            Case "aú": c = ChrW$(7859)
            Case "aü": c = ChrW$(7861)
            Case "aë": c = ChrW$(7863)
            Case "aâ": c = ChrW$(226)
            Case "aá": c = ChrW$(7845)
            Case "aà": c = ChrW$(7847)
            Case "aå": c = ChrW$(7849)
            Case "aă": c = ChrW$(7851)
            Case "aä": c = ChrW$(7853)
            Case "eù": c = ChrW$(233)
            Case "eø": c = ChrW$(232)
            Case "eû": c = ChrW$(7867)
            Case "eơ": c = ChrW$(7869)
            Case "eï": c = ChrW$(7865)
            Case "eâ": c = ChrW$(234)
            Case "eá": c = ChrW$(7871)
            Case "eà": c = ChrW$(7873)
            Case "eå": c = ChrW$(7875)
            Case "eă": c = ChrW$(7877)
            Case "eä": c = ChrW$(7879)
            Case "où": c = ChrW$(243)
            Case "oø": c = ChrW$(242)
            Case "oû": c = ChrW$(7887)
            Case "oơ": c = ChrW$(245)
            Case "oï": c = ChrW$(7885)
            Case "oâ": c = ChrW$(244)
            Case "oá": c = ChrW$(7889)
            Case "oà": c = ChrW$(7891)
            Case "oå": c = ChrW$(7893)
            Case "oă": c = ChrW$(7895)
            Case "oä": c = ChrW$(7897)
            Case "ôù": c = ChrW$(7899)
            Case "ôø": c = ChrW$(7901)
            Case "ôû": c = ChrW$(7903)
            Case "ôơ": c = ChrW$(7905)
            Case "ôï": c = ChrW$(7907)
            Case "uù": c = ChrW$(250)
            Case "uø": c = ChrW$(249)
            Case "uû": c = ChrW$(7911)
            Case "uơ": c = ChrW$(361)
            Case "uï": c = ChrW$(7909)
            Case "öù": c = ChrW$(7913)
            Case "öø": c = ChrW$(7915)
            Case "öû": c = ChrW$(7917)
            Case "öơ": c = ChrW$(7919)
            Case "öï": c = ChrW$(7921)
            Case "yù": c = ChrW$(253)
            Case "yø": c = ChrW$(7923)
            Case "yû": c = ChrW$(7927)
            Case "yơ": c = ChrW$(7929)
            Case "AÙ": c = ChrW$(193)
            Case "AØ": c = ChrW$(192)
            Case "AÛ": c = ChrW$(7842)
            Case "AƠ": c = ChrW$(195)
            Case "AÏ": c = ChrW$(7840)
            Case "AÊ": c = ChrW$(258)
            Case "AÉ": c = ChrW$(7854)
            Case "AÈ": c = ChrW$(7856)
            Case "AÚ": c = ChrW$(7858)
            Case "AÜ": c = ChrW$(7860)
            Case "AË": c = ChrW$(7862)
            Case "AÂ": c = ChrW$(194)
            Case "AÁ": c = ChrW$(7844)
            Case "AÀ": c = ChrW$(7846)
            Case "AÅ": c = ChrW$(7848)
            Case "AĂ": c = ChrW$(7850)
            Case "AÄ": c = ChrW$(7852)
            Case "EÙ": c = ChrW$(201)
            Case "EØ": c = ChrW$(200)
            Case "EÛ": c = ChrW$(7866)
            Case "EƠ": c = ChrW$(7868)
            Case "EÏ": c = ChrW$(7864)
            Case "EÂ": c = ChrW$(202)
            Case "EÁ": c = ChrW$(7870)
            Case "EÀ": c = ChrW$(7872)
            Case "EÅ": c = ChrW$(7874)
            Case "EĂ": c = ChrW$(7876)
            Case "EÄ": c = ChrW$(7878)
            Case "OÙ": c = ChrW$(211)
            Case "OØ": c = ChrW$(210)
            Case "OÛ": c = ChrW$(7886)
            Case "OƠ": c = ChrW$(213)
            Case "OÏ": c = ChrW$(7884)
            Case "OÂ": c = ChrW$(212)
            Case "OÁ": c = ChrW$(7888)
            Case "OÀ": c = ChrW$(7890)
            Case "OÅ": c = ChrW$(7892)
            Case "OĂ": c = ChrW$(7894)
            Case "OÄ": c = ChrW$(7896)
            Case "ÔÙ": c = ChrW$(7898)
            Case "ÔØ": c = ChrW$(7900)
            Case "ÔÛ": c = ChrW$(7902)
            Case "ÔƠ": c = ChrW$(7904)
            Case "ÔÏ": c = ChrW$(7906)
            Case "UÙ": c = ChrW$(218)
            Case "UØ": c = ChrW$(217)
            Case "UÛ": c = ChrW$(7910)
            Case "UƠ": c = ChrW$(360)
            Case "UÏ": c = ChrW$(7908)
            Case "ÖÙ": c = ChrW$(7912)
            Case "ÖØ": c = ChrW$(7914)
            Case "ÖÛ": c = ChrW$(7916)
            Case "ÖƠ": c = ChrW$(7918)
            Case "ÖÏ": c = ChrW$(7920)
            Case "YÙ": c = ChrW$(221)
            Case "YØ": c = ChrW$(7922)
            Case "YÛ": c = ChrW$(7926)
            Case "YƠ": c = ChrW$(7928)
         End Select
      Else
         c = Mid(vnstr, i, 1)
         Select Case c
            Case "ô": c = ChrW$(417)
            Case "í": c = ChrW$(237)
            Case "́": c = ChrW$(236)
            Case "æ": c = ChrW$(7881)
            Case "ó": c = ChrW$(297)
            Case "̣": c = ChrW$(7883)
            Case "ö": c = ChrW$(432)
            Case "î": c = ChrW$(7925)
            Case "ñ": c = ChrW$(273)
            Case "Ô": c = ChrW$(416)
            Case "Í": c = ChrW$(205)
            Case "̀": c = ChrW$(204)
            Case "Æ": c = ChrW$(7880)
            Case "Ó": c = ChrW$(296)
            Case "̉": c = ChrW$(7882)
            Case "Ö": c = ChrW$(431)
            Case "Î": c = ChrW$(7924)
            Case "Ñ": c = ChrW$(272)
         End Select
      End If
      VNItoUNICODE = VNItoUNICODE + c
      If db Then i = i + 1
   Next i
End Function
Function VNItoTCVN3(vnstr As String)
Dim c As String, i As Long
Dim db As Boolean
   For i = 1 To Len(vnstr)
      db = False
      If i < Len(vnstr) Then
         c = Mid(vnstr, i + 1, 1)
         If c = "ù" Or c = "ø" Or c = "û" Or c = "ơ" Or c = "ï" Or _
            c = "ê" Or c = "é" Or c = "è" Or c = "ú" Or c = "ü" Or c = "ë" Or _
            c = "â" Or c = "á" Or c = "à" Or c = "å" Or c = "ă" Or c = "ä" Or _
            c = "Ù" Or c = "Ø" Or c = "Û" Or c = "Ơ" Or c = "Ï" Or _
            c = "Ê" Or c = "É" Or c = "È" Or c = "Ú" Or c = "Ü" Or c = "Ë" Or _
            c = "Â" Or c = "Á" Or c = "À" Or c = "Å" Or c = "Ă" Or c = "Ä" Then db = True
      End If
      If db Then
         c = Mid(vnstr, i, 2)
         Select Case c
            Case "aù": c = "¸"
            Case "aø": c = "µ"
            Case "aû": c = "¶"
            Case "aơ": c = "·"
            Case "aï": c = "¹"
            Case "aê": c = "¨"
            Case "aé": c = "¾"
            Case "aè": c = "»"
            Case "aú": c = "¼"
            Case "aü": c = "½"
            Case "aë": c = "Æ"
            Case "aâ": c = "©"
            Case "aá": c = "Ê"
            Case "aà": c = "Ç"
            Case "aå": c = "È"
            Case "aă": c = "É"
            Case "aä": c = "Ë"
            Case "eù": c = "Đ"
            Case "eø": c = "̀"
            Case "eû": c = "Î"
            Case "eơ": c = "Ï"
            Case "eï": c = "Ñ"
            Case "eâ": c = "ª"
            Case "eá": c = "Ơ"
            Case "eà": c = "̉"
            Case "eå": c = "Ó"
            Case "eă": c = "Ô"
            Case "eä": c = "Ö"
            Case "où": c = "ă"
            Case "oø": c = "ß"
            Case "oû": c = "á"
            Case "oơ": c = "â"
            Case "oï": c = "ä"
            Case "oâ": c = "«"
            Case "oá": c = "è"
            Case "oà": c = "å"
            Case "oå": c = "æ"
            Case "oă": c = "ç"
            Case "oä": c = "é"
            Case "ôù": c = "í"
            Case "ôø": c = "ê"
            Case "ôû": c = "ë"
            Case "ôơ": c = "́"
            Case "ôï": c = "î"
            Case "uù": c = "ó"
            Case "uø": c = "ï"
            Case "uû": c = "ñ"
            Case "uơ": c = "̣"
            Case "uï": c = "ô"
            Case "öù": c = "ø"
            Case "öø": c = "ơ"
            Case "öû": c = "ö"
            Case "öơ": c = "÷"
            Case "öï": c = "ù"
            Case "yù": c = "ư"
            Case "yø": c = "ú"
            Case "yû": c = "û"
            Case "yơ": c = "ü"
            Case "AÙ": c = "¸"
            Case "AØ": c = "µ"
            Case "AÛ": c = "¶"
            Case "AƠ": c = "·"
            Case "AÏ": c = "¹"
            Case "AÉ": c = "¾"
            Case "AÈ": c = "»"
            Case "AÚ": c = "¼"
            Case "AÜ": c = "½"
            Case "AË": c = "Æ"
            Case "AÁ": c = "Ê"
            Case "AÀ": c = "Ç"
            Case "AÅ": c = "È"
            Case "AĂ": c = "É"
            Case "AÄ": c = "Ë"
            Case "EÙ": c = "Đ"
            Case "EØ": c = "̀"
            Case "EÛ": c = "Î"
            Case "EƠ": c = "Ï"
            Case "EÏ": c = "Ñ"
            Case "EÁ": c = "Ơ"
            Case "EÀ": c = "̉"
            Case "EÅ": c = "Ó"
            Case "EĂ": c = "Ô"
            Case "EÄ": c = "Ö"
            Case "OÙ": c = "ă"
            Case "OØ": c = "ß"
            Case "OÛ": c = "á"
            Case "OƠ": c = "â"
            Case "OÏ": c = "ä"
            Case "OÁ": c = "è"
            Case "OÀ": c = "å"
            Case "OÅ": c = "æ"
            Case "OĂ": c = "ç"
            Case "OÄ": c = "é"
            Case "ÔÙ": c = "í"
            Case "ÔØ": c = "ê"
            Case "ÔÛ": c = "ë"
            Case "ÔƠ": c = "́"
            Case "ÔÏ": c = "î"
            Case "UÙ": c = "ó"
            Case "UØ": c = "ï"
            Case "UÛ": c = "ñ"
            Case "UƠ": c = "̣"
            Case "UÏ": c = "ô"
            Case "ÖÙ": c = "ø"
            Case "ÖØ": c = "ơ"
            Case "ÖÛ": c = "ö"
            Case "ÖƠ": c = "÷"
            Case "ÖÏ": c = "ù"
            Case "YÙ": c = "ư"
            Case "YØ": c = "ú"
            Case "YÛ": c = "û"
            Case "YƠ": c = "ü"
            Case "AÊ": c = "¡"
            Case "AÂ": c = "¢"
            Case "EÂ": c = "£"
            Case "OÂ": c = "¤"
         End Select
      Else
         c = Mid(vnstr, i, 1)
         Select Case c
            Case "ô": c = "¬"
            Case "i": c = "i"
            Case "í": c = "Ư"
            Case "́": c = "×"
            Case "æ": c = "Ø"
            Case "ó": c = "Ü"
            Case "̣": c = "̃"
            Case "ö": c = "­"
            Case "î": c = "₫"
            Case "ñ": c = "®"
            Case "A": c = "A"
            Case "Ô": c = "¥"
            Case "I": c = "I"
            Case "Í": c = "Æ"
            Case "Ư": c = "Ø"
            Case "U": c = "U"
            Case "Ö": c = "¦"
            Case "Y": c = "Y"
            Case "Ñ": c = "§"
         End Select
      End If
      VNItoTCVN3 = VNItoTCVN3 + c
      If db Then i = i + 1
   Next i
End Function


Sub TCVN3toVNI_1(control As IRibbonControl)
Selection.TypeText TCVN3toVNI(Selection.text)
End Sub
Sub TCVN3toUNICODE_1(control As IRibbonControl)
Selection.TypeText TCVN3toUNICODE(Selection.text)
End Sub
Sub UNICODEtoTCVN3_1(control As IRibbonControl)
Selection.TypeText UNICODEtoTCVN3(Selection.text)
End Sub
Sub UNICODEtoVNI_1(control As IRibbonControl)
Selection.TypeText UNICODEtoVNI(Selection.text)
End Sub
Sub VNItoUNICODE_1(control As IRibbonControl)
Selection.TypeText VNItoUNICODE(Selection.text)
End Sub
Sub VNItoTCVN3_1(control As IRibbonControl)
Selection.TypeText VNItoTCVN3(Selection.text)

End Sub

