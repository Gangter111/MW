Attribute VB_Name = "lliiil1l1111l1"
'zzz_TronW2W_HamTaoQR_zzz_
Sub FindAndReplaceTextToQRCode()

    Dim FindText As String
    Dim rng As range
    Dim qrText As String
    Dim fld As Field

    ' Text c?n t́m
    FindText = GetSetting("MyWord", "Startup", "TenAnhJPG")
    

    Set rng = ActiveDocument.Content

    With rng.Find
        .ClearFormatting
        .text = FindText
        .Forward = True
        .Wrap = wdFindStop
        .Format = False
        .MatchCase = False
        .MatchWholeWord = True
    End With

    Application.ScreenUpdating = False

    Do While rng.Find.Execute

        qrText = rng.text   ' text t́m du?c

        ' Xóa text g?c
        rng.text = ""

        ' Chèn QR Code
        Set fld = ActiveDocument.Fields.Add( _
            range:=rng, _
            Type:=wdFieldEmpty, _
            text:="DISPLAYBARCODE """ & Mid(qrText, 4, 1000) & """ QR \q 3", _
            PreserveFormatting:=False _
        )

        fld.Update

        ' Di chuy?n range ra sau field v?a t?o d? t́m ti?p
        rng.Start = fld.result.End
        rng.End = ActiveDocument.Content.End

    Loop



End Sub
