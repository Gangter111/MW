Attribute VB_Name = "QRCodeG"
Attribute VB_Base = "0{062E495E-BC47-4808-AA01-3934A448A804}{7F3680A3-ABDD-4E1C-903E-A337BA3D1518}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False


Private Sub CommandButton1_Click()
 
    
Unload Me
End Sub

Private Sub CommandButton2_Click()

    
    ddadin = GetSetting("liliiliiliiiliilli", "liliiliiliiili", "DuongDanADDinMyWordMyWord")
    imgPath = ddadin & "v.bmp"


    
    Dim shp As Shape
    
    Set shp = ActiveDocument.Shapes.AddPicture( _
        fileName:=imgPath, _
        LinkToFile:=False, _
        SaveWithDocument:=True)
    
    ' ?? Set Wrap Text = In Front of Text
    shp.WrapFormat.Type = wdWrapFront

Unload Me

End Sub

Private Sub CommandButton3_Click()
SaveSetting "liliiliiliiiliilli", "Startup", "GNoidungqrhangloat", TextBox1.text
SaveSetting "liliiliiliiiliilli", "Startup", "GSotienqrhangloat", TextBox2.text

 If Len(TextBox2.text) > 0 Then
 Call TaoVQRSHOW
 Image2.Visible = True
 Else
 Image2.Visible = False
 'SaveSetting "liliiliiliiiliilli", "Startup", "GNoidungqrhangloat", textqr
 End If
 
Dim m As String
Dim eApp As Object
Dim wbQR As Object
Dim i As String

m = ThisDocument.Path

Set eApp = CreateObject("Excel.Application")

With eApp
    .Visible = False
    
    ' M? file và gán vào bi?n
    Set wbQR = .Workbooks.Open(fileName:=m & "\MyWord\QRCodeExceltoWord.xlam")
    
    i = "'" & m & "\MyWord\QRCodeExceltoWord.xlam" & "'!taoqrBMP222"
    
    ' Ch?y macro trong add-in
    .Run i
        On Error Resume Next
    .AddIns("QRCodeExceltoWord").Installed = False
    On Error GoTo 0
    ' Đóng file QR (không luu)
    wbQR.Close SaveChanges:=False
    
End With
  WaitSeconds 1
  
      Dim imgPath As String
    ddadin = GetSetting("liliiliiliiiliilli", "liliiliiliiili", "DuongDanADDinMyWordMyWord")
    imgPath = ddadin & "v.bmp"
    
    'Ki?m tra file t?n t?i
    If Dir(imgPath) <> "" Then
        Me.Image1.Picture = LoadPicture(imgPath)
        
        'Tùy ch?n: t? co giăn ?nh v?a khung
        Me.Image1.PictureSizeMode = fmPictureSizeModeZoom
    
    End If
    

End Sub

Private Sub CommandButton4_Click()
Call GGamm3
MsgBox "OK"
Unload Me

End Sub

Private Sub UserForm_Activate()
On Error Resume Next
CommandButton2.Default = True
CommandButton1.Cancel = True


    Dim imgPath As String
    ddadin = GetSetting("liliiliiliiiliilli", "liliiliiliiili", "DuongDanADDinMyWordMyWord")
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
    
    
    TextBox1.Value = GetSetting("liliiliiliiiliilli", "Startup", "GNoidungqrhangloat")
    
    
   
    

    
End Sub






