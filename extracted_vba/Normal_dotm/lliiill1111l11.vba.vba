Attribute VB_Name = "lliiill1111l11"
'zzz_MailHangLoat_Gmail_6Cot


Sub GuiBangGmail6Cot()
On Error Resume Next
    Dim tbl As Table
    Dim r As row
    
SaveSetting "MyWord", "StartupKT", "KTK", ""
    
    Dim subjectText As String
    Dim toEmail As String
    Dim ccEmail As String
    
    ' Ki?m tra dang ch?n trong b?ng
    
  GMAIL.Show 1
  
 If GetSetting("liliiliiliiiliilli", "OUTLOOKTEM", "GUITHU") = "KHONG" Then
 GoTo thoatthoi
 End If
  
    If Not Selection.Information(wdWithInTable) Then
        MsgBox "Vui long chon trong Bang can Gui Mail.", vbExclamation
        Exit Sub
    End If
    
    
    l_i_i_l_i_1_1_l_1_1_l_1 = GetSetting("liliiliiliiiliilli", "Gmail", "Usename")
l_i_i_l_i_1_1_l_1_1_1_l = GetSetting("liliiliiliiiliilli", "Gmail", "Pass")


   giangvtv = ""
    Set tbl = Selection.Tables(1)
    
    ' M? Outlook
 
    
    ' L?p qua t?ng ḍng du?c select
    If Selection.Cells.count = 1 Then
Selection.Cells(1).row.Select
    End If
    
    MyPathC = ActiveDocument.Path & "\JPG"
    MyPath = MyPathC
    firstRow = Selection.Cells(1).rowIndex
    
 bdmail = ""
If KiemTra() = "f" Then
SaveSetting "MyWord", "StartupKT", "KTK", " "
giangvtv = "[MyWord.vn] "
bdmail = l_i_i_l_1_l_i_1_1_1_1_l("Phaafn meefm tieejn isch ") & "MyWord " & l_i_i_l_1_l_i_1_1_1_1_l("ddax dduwowjc ddawng kys quyeefn tasc giar soos 4229/2026/QTG do CUJC BARN QUYEEFN TASC GIAR chuwsng nhaajn, Kisch hoajt ddeer khoong cofn dofng chuwx nafy, Lieen heej: ") & "www.MyWord.vn " & Chr(10)
End If
    
    For Each r In Selection.Rows
        

        
        subjectText = CleanCellText(r.Cells(2).range.text)
        Email = CleanCellText(r.Cells(4).range.text)
    cc = CleanCellText(r.Cells(5).range.text)
        If KiemtraEmail(Email) = False Then
        GoTo NextRow
        End If
        
        If KiemtraEmail(cc) = False Then
        cc = ""
        End If
    
               If GetSetting("liliiliiliiiliilli", "OUTLOOKTEM", "LayDuLieuHang1") = "KO" Then

Body = Left(r.Cells(3).range.text, Len(r.Cells(3).range.text) - 2)
Else
Body = Left(tbl.cell(firstRow, 3).range.text, Len(tbl.cell(firstRow, 3).range.text) - 2)

End If
    
    Body = Replace(Body, Chr(13), "<br>")

   
        
        Set NewGMail = New CDO.Message

With NewGMail
.Configuration.Fields.item("http://schemas.microsoft.com/cdo/configuration/smtpusessl") = True
.Configuration.Fields.item("http://schemas.microsoft.com/cdo/configuration/smtpauthenticate") = 1
.Configuration.Fields.item("http://schemas.microsoft.com/cdo/configuration/smtpserver") = GetSetting("liliiliiliiiliilli", "Gmail", "SMTP")
.Configuration.Fields.item("http://schemas.microsoft.com/cdo/configuration/smtpserverport") = GetSetting("liliiliiliiiliilli", "Gmail", "Port")
.Configuration.Fields.item("http://schemas.microsoft.com/cdo/configuration/sendusing") = GetSetting("liliiliiliiiliilli", "Gmail", "Send")
.Configuration.Fields.item("http://schemas.microsoft.com/cdo/configuration/sendusername") = l_i_i_l_i_1_1_l_1_1_l_1
.Configuration.Fields.item _
("http://schemas.microsoft.com/cdo/configuration/sendpassword") = l_i_i_l_i_1_1_l_1_1_1_l
.Configuration.Fields.Update
End With
      

            
            'Gui mail
            With NewGMail
                .BodyPart.Charset = "utf-8"
                .From = l_i_i_l_i_1_1_l_1_1_l_1
                .To = Email
                .cc = ccEmail

   
   If InStr(1, CleanCellText(r.Cells(6).range.text), ",") > 0 And InStr(1, CleanCellText(r.Cells(6).range.text), ".") > 0 Then
arr = Split(CleanCellText(r.Cells(6).range.text), ",")
For j = LBound(arr) To UBound(arr)
    fileName = Trim(arr(j))
    If Len(fileName) > 3 And InStr(1, fileName, ".") > 0 Then
        If Codinhkem(MyPath & "\" & fileName) = True And CoFile(MyPath & "\" & fileName) = True Then
            reportPath = MyPath & "\" & fileName
             .AddAttachment (reportPath)
        End If
    End If
Next j
End If 'InStr(1, CleanCellText(r.Cells(6).range.text), ",") > 0

If InStr(1, CleanCellText(r.Cells(6).range.text), ",") = 0 And InStr(1, CleanCellText(r.Cells(6).range.text), ".") > 0 Then
fileName = Trim(CleanCellText(r.Cells(6).range.text))
    If Len(fileName) > 3 And InStr(1, fileName, ".") > 0 Then
        If Codinhkem(MyPath & "\" & fileName) = True And CoFile(MyPath & "\" & fileName) = True Then
                        reportPath = MyPath & "\" & fileName
             .AddAttachment (reportPath)
        End If
    End If
End If

    If GetSetting("liliiliiliiiliilli", "OUTLOOKTEM", "DINHKEMCHUNG") = "CO" And CoFile(GetSetting("liliiliiliiiliilli", "OUTLOOKTEM", "FDINHKEMCHUNG")) = True Then
   reportPath = (GetSetting("liliiliiliiiliilli", "OUTLOOKTEM", "FDINHKEMCHUNG"))
   .AddAttachment (reportPath)
   End If
   
      

                .htmlBody = bdmail & Body
                .Subject = giangvtv & subjectText
                .Send
                .Attachments.DeleteAll
                        
            End With
        



Set NewGMail = Nothing
    WaitSeconds 3
    
       
        
NextRow:
    Next r
MsgBox "OK"
thoatthoi:

End Sub

Function Digit2(ByVal s As String) As String
'MyWord da duoc Chung nhan Quyen tac gia tai Cuc Ban Quyen tac gia
'Chung toi se thuc hien tat ca cac bien phap de bao ve quyen va loi ich chinh dang cua minh
'Cam on ban da doi xu cong bang
    Digit2 = (Mid(s, 7, 1) * 4) Mod 10
End Function



