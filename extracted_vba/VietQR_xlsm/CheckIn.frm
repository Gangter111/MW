Attribute VB_Name = "CheckIn"
Attribute VB_Base = "0{AF611765-77E3-4058-AAB4-56475852F760}{A20FCF2F-2F02-4AE4-AFAE-19C6A56C8FDD}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False

Sub CheckBox1_Click()

End Sub

Private Sub CheckBox6_Click()
If CheckBox6.Value = True Then
CheckBox7 = False
End If
End Sub

Private Sub CheckBox7_Click()
If CheckBox7.Value = True Then
CheckBox6 = False
End If

End Sub

Private Sub CommandButton1_Click()
On Error Resume Next
SaveSetting "liliiliiliiiliilli", "GridLight", "checkinKiemke6", CheckBox6.Value
SaveSetting "liliiliiliiiliilli", "GridLight", "checkinKiemke7", CheckBox7.Value
SaveSetting "liliiliiliiiliilli", "GridLight", "checkinKiemke5", CheckBox5.Value
SaveSetting "liliiliiliiiliilli", "GridLight", "checkinKiemke4", CheckBox4.Value
SaveSetting "liliiliiliiiliilli", "GridLight", "checkinKiemke1", CheckBox1.Value
Dim rng As Range, BarQR As String
BarQR = Me.TB1.Value
If Me.TB1.Tag = "" And BarQR <> "" Then  'enter
    Set rng = Range("B2:B65000").Find(What:=BarQR, LookAt:=xlWhole, SearchFormat:=False)
    If rng Is Nothing Then
        If CheckBox4.Value = fale Then
        MsgBox "Không t́m thây mă : " & BarQR
        Else
        dongcuoi = Range("B65000").End(xlUp).Row + 1
        Range("B" & dongcuoi).Value = BarQR
        Range("E" & dongcuoi).Value = 1
                   If CheckBox1.Value = True Then
           Range("F" & dongcuoi).Value = Now()
           End If
        Range("B" & dongcuoi).Select
        End If
    Else
        If CheckBox5 = False Then
        rng.Offset(, 3).Value = rng.Offset(, 3).Value + TB2.Value
        Else
          If rng.Offset(, 3).Value >= 1 Then
          MsgBox "Trùng"
          Else
          rng.Offset(, 3).Value = rng.Offset(, 3).Value + TB2.Value
          End If
        End If 'CheckBox5 = False
        
        rng.Select
           If CheckBox1.Value = True Then
           rng.Offset(, 4).Value = Now()
           End If
    
    End If
    Me.TB1.SelStart = 0
    Me.TB1.SelLength = Len(BarQR)
    Me.TB1.Tag = "x"
    TB2.Value = 1


End If
a = TB2.Value
TB1.SetFocus
End Sub

Private Sub CommandButton2_Click()
Unload Me
End Sub

Private Sub TB1_Change()
On Error Resume Next
Dim rng As Range, BarQR As String
BarQR = Me.TB1.Value

'Tu them khi khop++++++++++++++++++++
If CheckBox6 = True Then
If Len(BarQR) > 0 Then
    Set rng = Range("B2:B65000").Find(What:=BarQR, LookAt:=xlWhole, SearchFormat:=False)
    If rng Is Nothing Then
        'MsgBox "Không t́m thây mă : " & BarQR
    LB1.Caption = ""
    Else
        If CheckBox5 = False Then
        rng.Offset(, 3).Value = rng.Offset(, 3).Value + TB2.Value
        Else
          If rng.Offset(, 3).Value >= 1 Then
          MsgBox "Trùng"
          Else
          rng.Offset(, 3).Value = rng.Offset(, 3).Value + TB2.Value
          End If
        End If 'CheckBox5 = False
        
        rng.Select
            Me.TB1.SelStart = 0
    Me.TB1.SelLength = Len(BarQR)
    Me.TB1.Tag = "x"
    LB1.Caption = rng.Offset(, 1).Value & " | " & rng.Offset(, 2).Value
    TB2.Value = 1
    End If
Else
LB1.Caption = ""
End If 'BarQR

If CheckBox1.Value = True Then
rng.Offset(, 4).Value = Now()
End If



End If 'Ket thuc tu them khi khop++++++++++++++++

'Tu Tab khi khop++++++++++++++++++++
If CheckBox7 = True And CheckBox6 = False Then
If Len(BarQR) > 0 Then
    Set rng = Range("B2:B65000").Find(What:=BarQR, LookAt:=xlWhole, SearchFormat:=False)
    If rng Is Nothing Then
        'MsgBox "Không t́m thây mă : " & BarQR
    LB1.Caption = ""
    Else
      '  rng.Offset(, 3).Value = rng.Offset(, 3).Value + TB2.Value
      '  rng.Select
            Me.TB1.SelStart = 0
    Me.TB1.SelLength = Len(BarQR)
    Me.TB1.Tag = ""
    LB1.Caption = rng.Offset(, 1).Value & " | " & rng.Offset(, 2).Value
    Me.TB2.TabStop = True
    Application.SendKeys ("{TAB}")
    TB2.Value = 1
    End If
Else
LB1.Caption = ""
End If 'BarQR
If CheckBox1.Value = True Then
rng.Offset(, 4).Value = Now()
End If

End If 'Ket thuc tu them khi khop++++++++++++++++

'themgio
SaveSetting "liliiliiliiiliilli", "GridLight", "checkinKiemke6", CheckBox6.Value
SaveSetting "liliiliiliiiliilli", "GridLight", "checkinKiemke7", CheckBox7.Value
SaveSetting "liliiliiliiiliilli", "GridLight", "checkinKiemke5", CheckBox5.Value
SaveSetting "liliiliiliiiliilli", "GridLight", "checkinKiemke4", CheckBox4.Value
SaveSetting "liliiliiliiiliilli", "GridLight", "checkinKiemke1", CheckBox1.Value
End Sub

Private Sub TB1_KeyDown(ByVal KeyBarQR As MSForms.ReturnInteger, ByVal Shift As Integer)
On Error Resume Next
Dim rng As Range, BarQR As String
BarQR = Me.TB1.Value
If KeyBarQR = 13 And Me.TB1.Tag = "" And BarQR <> "" Then 'enter
SaveSetting "liliiliiliiiliilli", "GridLight", "checkinKiemke6", CheckBox6.Value
SaveSetting "liliiliiliiiliilli", "GridLight", "checkinKiemke7", CheckBox7.Value
SaveSetting "liliiliiliiiliilli", "GridLight", "checkinKiemke5", CheckBox5.Value
SaveSetting "liliiliiliiiliilli", "GridLight", "checkinKiemke4", CheckBox4.Value
SaveSetting "liliiliiliiiliilli", "GridLight", "checkinKiemke1", CheckBox1.Value
    Set rng = Range("B2:B65000").Find(What:=BarQR, LookAt:=xlWhole, SearchFormat:=False)
    If rng Is Nothing Then
        If CheckBox4.Value = fale Then
        MsgBox "Không t́m thây mă : " & BarQR
        Else
        dongcuoi = Range("B65000").End(xlUp).Row + 1
        Range("B" & dongcuoi).Value = BarQR
        Range("E" & dongcuoi).Value = 1
                   If CheckBox1.Value = True Then
           Range("F" & dongcuoi).Value = Now()
           End If
        Range("B" & dongcuoi).Select
        End If
    Else
        If CheckBox5 = False Then
        rng.Offset(, 3).Value = rng.Offset(, 3).Value + TB2.Value
        Else
          If rng.Offset(, 3).Value >= 1 Then
          MsgBox "Trùng"
          Else
          rng.Offset(, 3).Value = rng.Offset(, 3).Value + TB2.Value
          End If
        End If 'CheckBox5 = False
        
        rng.Select
           If CheckBox1.Value = True Then
           rng.Offset(, 4).Value = Now()
           End If
    
    End If
    Me.TB1.SelStart = 0
    Me.TB1.SelLength = Len(BarQR)
    Me.TB1.Tag = "x"
    TB2.Value = 1


End If
a = TB2.Value
If KeyBarQR = 9 And Me.TB1.Tag = "" And BarQR <> "" Then
SaveSetting "liliiliiliiiliilli", "GridLight", "checkinKiemke6", CheckBox6.Value
SaveSetting "liliiliiliiiliilli", "GridLight", "checkinKiemke7", CheckBox7.Value
SaveSetting "liliiliiliiiliilli", "GridLight", "checkinKiemke5", CheckBox5.Value
SaveSetting "liliiliiliiiliilli", "GridLight", "checkinKiemke4", CheckBox4.Value
SaveSetting "liliiliiliiiliilli", "GridLight", "checkinKiemke1", CheckBox1.Value
Me.TB2.TabStop = True
'Me.TB2.SetFocus
Me.TB2.SelStart = 0
Me.TB2.SelLength = Len(a)
Me.TB2.Tag = "v"
'Me.TB2.Value = a



End If
End Sub
Private Sub TB1_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
Me.TB1.Tag = ""
Me.TB2.TabStop = False

'End If



End Sub


Private Sub TB2_KeyDown(ByVal KeyBarQR As MSForms.ReturnInteger, ByVal Shift As Integer)
On Error Resume Next
Dim rng As Range, BarQR As String
BarQR = Me.TB1.Value
If KeyBarQR = 13 And Me.TB1.Tag = "" And BarQR <> "" Then
SaveSetting "liliiliiliiiliilli", "GridLight", "checkinKiemke6", CheckBox6.Value
SaveSetting "liliiliiliiiliilli", "GridLight", "checkinKiemke7", CheckBox7.Value
SaveSetting "liliiliiliiiliilli", "GridLight", "checkinKiemke5", CheckBox5.Value
SaveSetting "liliiliiliiiliilli", "GridLight", "checkinKiemke4", CheckBox4.Value
SaveSetting "liliiliiliiiliilli", "GridLight", "checkinKiemke1", CheckBox1.Value
    Set rng = Range("B2:B65000").Find(What:=BarQR, LookAt:=xlWhole, SearchFormat:=False)
    If rng Is Nothing Then
        MsgBox "Không t́m thây mă : " & BarQR
    Else
        rng.Offset(, 3).Value = rng.Offset(, 3).Value + TB2.Value
        rng.Select
    End If
    Me.TB1.SelStart = 0
    Me.TB1.SelLength = Len(BarQR)
    Me.TB1.Tag = "x"
    TB2.Value = 1
End If

End Sub
Private Sub TB2_KeyPress(ByVal KeyAscii As MSForms.ReturnInteger)
Me.TB2.Tag = ""
End Sub
Private Sub userform_activate()
 On Error Resume Next
 CommandButton2.Cancel = True
TB2.AddItem 1
TB2.AddItem 2
TB2.AddItem 3
TB2.AddItem 4
TB2.AddItem 5
TB2.AddItem 6
TB2.AddItem 7
TB2.AddItem 8
TB2.AddItem 9
TB2.AddItem 10

If Len(GetSetting("liliiliiliiiliilli", "GridLight", "checkinKiemke6")) <> 0 Then
CheckBox6.Value = GetSetting("liliiliiliiiliilli", "GridLight", "checkinKiemke6")
CheckBox7.Value = GetSetting("liliiliiliiiliilli", "GridLight", "checkinKiemke7")

CheckBox5.Value = GetSetting("liliiliiliiiliilli", "GridLight", "checkinKiemke5")

CheckBox4.Value = GetSetting("liliiliiliiiliilli", "GridLight", "checkinKiemke4")
CheckBox1.Value = GetSetting("liliiliiliiiliilli", "GridLight", "checkinKiemke1")
End If

Thoat:
End Sub

