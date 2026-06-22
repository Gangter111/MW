Attribute VB_Name = "VietQRCodeG"
Attribute VB_Base = "0{1D55162C-01A0-4471-A8B9-29DD0352EC8A}{03D1F121-1C44-4FD5-BBB0-269CF6E3C6E5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False


Private Sub CommandButton1_Click()
    
       If Len(TextBox1.Value) > 5 Then
    SaveSetting "liliiliiliiiliilli", "Startup", "LUUJGTenVietqr3", TextBox1.Value
    End If
    

    

    
Unload Me
End Sub

Private Sub CommandButton2_Click()
        If Len(TextBox1.Value) > 5 Then
    SaveSetting "liliiliiliiiliilli", "Startup", "LUUJGTenVietqr3", TextBox1.Value
    End If
    

    
    ddadin = GetSetting("liliiliiliiiliilli", "liliiliiliiili", "DuongDanADDin")
    imgPath = ddadin & "v.bmp"

    ActiveSheet.Shapes.AddPicture _
        Filename:=imgPath, _
        LinkToFile:=msoFalse, _
        SaveWithDocument:=msoTrue, _
        Left:=ActiveCell.Left, _
        Top:=ActiveCell.Top, _
        Width:=-1, _
        Height:=-1

Unload Me

End Sub

Private Sub CommandButton3_Click()
On Error Resume Next
'ActiveWorkbook.FollowHyperlink "https://sites.google.com/view/nguyengiangvtv/HuongDan/2TimKiem"
sntr = InputBox("Link Video Huong Dan", "MyExcel", "https://youtu.be/6_AI6HhwsCU")
Shell "explorer ""https://youtu.be/6_AI6HhwsCU"""
Unload Me
End Sub

Private Sub UserForm_Activate()
CommandButton2.Default = True
CommandButton1.Cancel = True
TextBox1.Value = GetSetting("liliiliiliiiliilli", "Startup", "LUUJGTenVietqr3")
noidung = GetSetting("liliiliiliiiliilli", "Startup", "GNoidungVIETqr")
TextBox2.Value = noidung

    Dim imgPath As String
    ddadin = GetSetting("liliiliiliiiliilli", "liliiliiliiili", "DuongDanADDin")
    imgPath = ddadin & "v.bmp"
    
    'Ki?m tra file t?n t?i
    If Dir(imgPath) <> "" Then
        Me.Image1.Picture = LoadPicture(imgPath)
        
        'Tùy ch?n: t? co giăn ?nh v?a khung
        Me.Image1.PictureSizeMode = fmPictureSizeModeZoom
    
    End If
    
        Dim ws As Worksheet
    Dim lastRow As Long
    Dim i As Long
    

oSo = GetSetting("liliiliiliiiliilli", "Startup", "GSotienVIETqr")
    Me.Label8.Caption = Format(oSo, "#,##0")
    
    
   
    

    
End Sub




Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)



    If Len(TextBox1.Value) > 5 Then
    SaveSetting "liliiliiliiiliilli", "Startup", "LUUJGTenVietqr3", TextBox1.Value
    End If
    

End Sub


