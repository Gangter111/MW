Attribute VB_Name = "QRCodeG"
Attribute VB_Base = "0{BF02CD78-427F-4157-B9DB-6BB983890570}{7FB60174-AA90-423F-B287-D94F943F32EE}"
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

Private Sub UserForm_Activate()
CommandButton2.Default = True
CommandButton1.Cancel = True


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
    
    
    Me.Label8.Caption = Format(ActiveCell.Value, "#,##0")
    
    
   
    

    
End Sub






