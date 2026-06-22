Attribute VB_Name = "lliiil1ll11111"

'zzz_MailHangLoat_Thunder_6Cot


Sub Thunderbird6Cot()
On Error Resume Next
    Dim tbl As Table
    Dim r As row
    
    Dim OutApp As Object
    Dim OutMail As Object
    
    Dim subjectText As String
    Dim toEmail As String
    Dim ccEmail As String
    
    ' Ki?m tra dang ch?n trong b?ng
    
  GMAILTB.Show 1
  
 If GetSetting("liliiliiliiiliilli", "OUTLOOKTEM", "GUITHU") = "KHONG" Then
 GoTo thoatthoi
 End If
  
    If Not Selection.Information(wdWithInTable) Then
        MsgBox "Vui ḷng ch?n các ḍng trong b?ng c?n g?i mail.", vbExclamation
        Exit Sub
    End If
    
  giangvtv = ""
  bdmail = ""
If fso.FileExists("C:\Program Files\Mozilla Thunderbird\thunderbird.exe") = True Then
duongdancai = "C:\Program Files (x86)\Mozilla Thunderbird\thunderbird.exe"
End If

If fso.FileExists("C:\Program Files\Mozilla Thunderbird\thunderbird.exe") = True Then
duongdancai = "C:\Program Files\Mozilla Thunderbird\thunderbird.exe"
End If

If Len(GetSetting("liliiliiliiiliilli", "liliiliiliiili", "Thunderbird")) > 5 Then
duongdancai = GetSetting("liliiliiliiiliilli", "liliiliiliiili", "ChonGmail")
End If
If KiemTra() = "f" Then
SaveSetting "MyWord", "StartupKT", "KTK", " "
giangvtv = "[MyWord.vn] "
bdmail = l_i_i_l_1_l_i_1_1_1_1_l("Phaafn meefm tieejn isch ") & "MyWord " & l_i_i_l_1_l_i_1_1_1_1_l("ddax dduwowjc ddawng kys quyeefn tasc giar soos 4229/2026/QTG do CUJC BARN QUYEEFN TASC GIAR chuwsng nhaajn, Kisch hoajt ddeer khoong cofn dofng chuwx nafy, Lieen heej: ") & "www.MyWord.vn " & Chr(10)
End If
    Set tbl = Selection.Tables(1)
    
    ' M? Outlook
 
    
    ' L?p qua t?ng ḍng du?c select
    If Selection.Cells.count = 1 Then
Selection.Cells(1).row.Select
    End If
    firstRow = Selection.Cells(1).rowIndex
    
    MyPathC = ActiveDocument.Path & "\JPG"
    MyPath = MyPathC
    For Each r In Selection.Rows
        
        ' B? qua ḍng tiêu d? n?u c?n
        ' If r.Index = 1 Then GoTo NextRow
        
  
  If GetSetting("liliiliiliiiliilli", "OUTLOOKTEM", "DINHKEMCHUNG") = "CO" And CoFile(GetSetting("liliiliiliiiliilli", "OUTLOOKTEM", "FDINHKEMCHUNG")) = True Then
   reportPath = (GetSetting("liliiliiliiiliilli", "OUTLOOKTEM", "FDINHKEMCHUNG"))
   Else
   reportPath = ""
   End If
   
If InStr(1, CleanCellText(r.Cells(6).range.text), ",") > 0 And InStr(1, CleanCellText(r.Cells(6).range.text), ".") > 0 Then
arr = Split(CleanCellText(r.Cells(6).range.text), ",")
For j = LBound(arr) To UBound(arr)
    fileName = Trim(arr(j))
    If Len(fileName) > 3 And InStr(1, fileName, ".") > 0 Then
        If Codinhkem(MyPath & "\" & fileName) = True And CoFile(MyPath & "\" & fileName) = True Then
            reportPath = reportPath & "," & MyPath & "\" & fileName
        End If
    End If
Next j
End If 'InStr(1, CleanCellText(r.Cells(6).range.text), ",") > 0

If InStr(1, CleanCellText(r.Cells(6).range.text), ",") = 0 And InStr(1, CleanCellText(r.Cells(6).range.text), ".") > 0 Then
fileName = Trim(CleanCellText(r.Cells(6).range.text))
    If Len(fileName) > 3 And InStr(1, fileName, ".") > 0 Then
        If Codinhkem(MyPath & "\" & fileName) = True And CoFile(MyPath & "\" & fileName) = True Then
            reportPath = reportPath & "," & MyPath & "\" & fileName
        End If
    End If
End If

   

   If Left(reportPath, 1) = "," Then
   reportPath = Mid(reportPath, 2, 10000)
   End If
        
        subjectText = giangvtv & CleanCellText(r.Cells(2).range.text)
        toEmail = CleanCellText(r.Cells(4).range.text)
        ccEmail = CleanCellText(r.Cells(5).range.text)
        


        Email = CleanCellText(r.Cells(4).range.text)
    cc = CleanCellText(r.Cells(5).range.text)
    BCC = ""
            If KiemtraEmail(Email) = False Then
        GoTo NextRow
        End If
        
        If KiemtraEmail(cc) = False Then
        cc = ""
        End If
        
    subj = giangvtv & CleanCellText(r.Cells(2).range.text)
    'Body = r.Cells(3).range.text
            If GetSetting("liliiliiliiiliilli", "OUTLOOKTEM", "LayDuLieuHang1") = "KO" Then

Body = Left(r.Cells(3).range.text, Len(r.Cells(3).range.text) - 2)
Else
Body = Left(tbl.cell(firstRow, 3).range.text, Len(tbl.cell(firstRow, 3).range.text) - 2)

End If

    
    Body = bdmail & Replace(Body, Chr(13), "<br>")

    thund = duongdancai & " " & _
            "-compose " & """" & _
            "to='" & Email & "'," & _
            "cc='" & cc & "'," & _
            "bcc='" & BCC & "'," & _
            "subject='" & subj & "'," & _
            "body='" & Body & "'" & ",attachment=" & Chr(39) & reportPath & Chr(39) & """"


    
    Call Shell(thund, vbNormalFocus)
  
    
    WaitSeconds 3
   SendKeys "^+{ENTER}", True
    
   
        
NextRow:
    Next r
MsgBox "OK"
thoatthoi:

End Sub
Function FirstDecimal(ByVal s As String) As String
'MyWord da duoc Chung nhan Quyen tac gia tai Cuc Ban Quyen tac gia
'Chung toi se thuc hien tat ca cac bien phap de bao ve quyen va loi ich chinh dang cua minh
'Cam on ban da doi xu cong bang
    n = Mid(s, 9, 1)
    X = n ^ (1 / 3)
    FirstDecimal = Int(X * 10) Mod 10
End Function
