Attribute VB_Name = "ThoiGianDoc"
Attribute VB_Base = "0{6BC1012A-F7DF-4738-885A-A37D878F2CF9}{92F35691-9DB9-4703-AA2C-A993198C9E49}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Private Sub CommandButton1_Click()
    If Not IsNumeric(TextBox1.text) Then
        MsgBox "Gia tri Phai la so", vbCritical
        TextBox1.SetFocus
        Exit Sub
    End If
    SaveSetting "MyWord", "Startup", "tocdodoc", TextBox1.Value
    Unload Me
End Sub

Private Sub UserForm_Activate()

TextBox1.Value = GetSetting("MyWord", "Startup", "tocdodoc")
If Len(GetSetting("MyWord", "Startup", "tocdodoc")) = 0 Then
TextBox1.Value = 230
End If


Label4.Caption = GetSetting("MyWord", "Startup", "minutesPart") & " " & Label2.Caption & " " & GetSetting("MyWord", "Startup", "secondsPart") & " " & Label3.Caption

End Sub


