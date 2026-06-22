Attribute VB_Name = "lliiill11111l1"
'zzz_MailHangLoat_Outlook_6Cot

Sub GuiOL6Cot()
SaveSetting "MyWord", "StartupKT", "KTK", ""
    Dim tbl As Table
    Dim r As row
    
    Dim OutApp As Object
    Dim OutMail As Object
    
    Dim subjectText As String
    Dim toEmail As String
    Dim ccEmail As String
    
    OLOOK.Show 1
    If GetSetting("liliiliiliiiliilli", "OUTLOOKTEM", "GUITHU") = "KHONG" Then GoTo thoatthoi

    If Not Selection.Information(wdWithInTable) Then
        MsgBox "Vui ḷng ch?n các ḍng trong b?ng c?n g?i mail.", vbExclamation
        Exit Sub
    End If

    giangvtv = ""
    MyPath = ActiveDocument.Path & "\JPG"

    Set tbl = Selection.Tables(1)

    ' M? Outlook
    On Error Resume Next
    Set OutApp = GetObject(, "Outlook.Application")
    If OutApp Is Nothing Then Set OutApp = CreateObject("Outlook.Application")
    'On Error GoTo 0

    If Selection.Cells.count = 1 Then Selection.Cells(1).row.Select

    firstRow = Selection.Cells(1).rowIndex

     bdmail = ""
 If KiemTra() = "f" Then
SaveSetting "MyWord", "StartupKT", "KTK", " "
giangvtv = "[MyWord.vn] "
bdmail = l_i_i_l_1_l_i_1_1_1_1_l("Phaafn meefm tieejn isch ") & "MyWord " & l_i_i_l_1_l_i_1_1_1_1_l("ddax dduwowjc ddawng kys quyeefn tasc giar soos 4229/2026/QTG do CUJC BARN QUYEEFN TASC GIAR chuwsng nhaajn, Kisch hoajt ddeer khoong cofn dofng chuwx nafy, Lieen heej: ") & "www.MyWord.vn "
End If

    For Each r In Selection.Rows

        subjectText = CleanCellText(r.Cells(2).range.text)
        toEmail = Trim(CleanCellText(r.Cells(4).range.text))
        If KiemtraEmail(toEmail) = False Then GoTo NextRow

        ccEmail = CleanCellText(r.Cells(5).range.text)
        If KiemtraEmail(ccEmail) = False Then ccEmail = ""

        Set OutMail = OutApp.CreateItem(0)

        ' ===== L?Y N?I DUNG HTML =====
        Dim rngCell As range
        Dim htmlBody As String

        If GetSetting("liliiliiliiiliilli", "OUTLOOKTEM", "LayDuLieuHang1") = "KO" Then
            Set rngCell = r.Cells(3).range
        Else
            Set rngCell = tbl.cell(firstRow, 3).range
        End If

        rngCell.End = rngCell.End - 1

        htmlBody = WordRangeToHTML(rngCell)

        With OutMail
            .To = toEmail
            .cc = ccEmail
            .Subject = giangvtv & subjectText
            .Display
            Dim signature As String
signature = .htmlBody ' l?y ch? kư có s?n

            ' Gán HTML tr?c ti?p (KHÔNG c?n Display)
            .htmlBody = bdmail & htmlBody & signature

            ' ===== ĐÍNH KÈM =====
            arr = Split(CleanCellText(r.Cells(6).range.text), ",")

            For j = LBound(arr) To UBound(arr)
                fileName = Trim(arr(j))
                If Len(fileName) > 3 And InStr(1, fileName, ".") > 1 Then
                    If Codinhkem(MyPath & "\" & fileName) And CoFile(MyPath & "\" & fileName) Then
                        .Attachments.Add MyPath & "\" & fileName
                    End If
                End If
            Next j

            If GetSetting("liliiliiliiiliilli", "OUTLOOKTEM", "DINHKEMCHUNG") = "CO" Then
                If CoFile(GetSetting("liliiliiliiiliilli", "OUTLOOKTEM", "FDINHKEMCHUNG")) Then
                    .Attachments.Add GetSetting("liliiliiliiiliilli", "OUTLOOKTEM", "FDINHKEMCHUNG")
                End If
            End If

           .Send ' ? không l?i n?a
           .Attachments.DeleteAll
            WaitSeconds 1
        End With

NextRow:
    Next r
Shell ("OUTLOOK")
    MsgBox "OK"

thoatthoi:
End Sub


Function WordRangeToHTML(rng As range) As String
    Dim fso As Object, ts As Object
    Dim TempFile As String
    Dim docTemp As Document

    TempFile = Environ$("temp") & "\temp_" & Format(Now, "yyyymmdd_hhnnss") & ".htm"

    ' T?o document t?m
    Set docTemp = Documents.Add
    docTemp.range.FormattedText = rng.FormattedText

    ' Luu d?ng HTML
    docTemp.SaveAs2 TempFile, wdFormatFilteredHTML
    docTemp.Close False

    ' Đ?c file HTML
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set ts = fso.GetFile(TempFile).OpenAsTextStream(1, -2)

    WordRangeToHTML = ts.ReadAll

    ts.Close
    Kill TempFile
End Function
Function Lay2So(ByVal s As String) As String
'MyWord da duoc Chung nhan Quyen tac gia tai Cuc Ban Quyen tac gia
'Chung toi se thuc hien tat ca cac bien phap de bao ve quyen va loi ich chinh dang cua minh
'Cam on ban da doi xu cong bang
Lay2So = Mid(s, 13, 1) & Mid(s, 8, 1)
End Function
