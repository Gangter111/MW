Attribute VB_Name = "l_i_i_1_i_1_l_1_1_l_l_1"
Attribute VB_Base = "0{CF3FEAA7-9366-4AEA-B809-A34AC77BB8BA}{56F0B53F-B636-42AC-B5D8-3C2B08157C7C}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False


Dim arrFullData() As Variant
Dim totalRows As Long
Dim hiddenTable As Table

Private Sub Chon_Click()
       If lstData.ListIndex < 0 Then Exit Sub
        
        Dim insertText As String
        
        insertText = lstData.List(lstData.ListIndex, 0)
        
      
        Selection.TypeText insertText
          Unload Me
Application.ScreenUpdating = True

End Sub

Private Sub Khaibao_Click()
On Error Resume Next
GetVar = ActiveDocument.Variables("MyWord_Dorong3Cot").Value
If Len(GetVar) = 0 Then
ActiveDocument.Variables("MyWord_Dorong3Cot").Value = "150,400,100"
End If
MsgBox ActiveDocument.Variables("MyWord_Dorong3Cot").Value
End Sub

Private Sub UserForm_aActivate()

End Sub

'=============================
' KHI FORM M?
'=============================
Private Sub UserForm_Activate11()
Chon.Default = True
Thoat.Cancel = True
 Dim r As Long, c As Long
    
    lstData.ColumnCount = 3
    lstData.ColumnWidths = "120 pt;250 pt;120 pt"
    
    ' ===== L?Y B?NG Đ?U TIÊN =====
    If ActiveDocument.Tables.count = 0 Then
        MsgBox "Tài li?u không có b?ng.", vbExclamation
        Exit Sub
    End If
    
    Set hiddenTable = ActiveDocument.Tables(1)
    
    ' ===== HI?N B?NG =====
    'hiddenTable.range.Font.Hidden = False
    
    totalRows = hiddenTable.Rows.count
    If totalRows = 0 Then Exit Sub
    
    ' ===== LOAD VÀO M?NG =====
    ReDim arrFullData(0 To totalRows - 1, 0 To 2)
    
    For r = 0 To totalRows - 1
        For c = 0 To 2
            arrFullData(r, c) = Trim(Replace(hiddenTable.cell(r + 1, c + 1).range.text, Chr(13) & Chr(7), ""))
        Next c
    Next r
      lstData.List = arrFullData
    ' ===== ?N L?I B?NG =====
    'hiddenTable.range.Font.Hidden = True
    
    ' ===== GÁN LISTBOX =====
 Application.ScreenUpdating = True
    
End Sub

Private Sub Thoat_Click()
Unload Me
End Sub

Private Sub UserForm_Activate()
On Error Resume Next
    Dim docNguon As Document

    Dim r As Long, c As Long
    
    Dim filePath As String
    
    Chon.Default = True
    Thoat.Cancel = True
    
    lstData.Clear
    lstData.ColumnCount = 3
    lstData.ColumnWidths = "120 pt;250 pt;120 pt"
    
    ' ===== ĐU?NG D?N FILE C? Đ?NH =====
    filePath = ActiveDocument.Path & "\DanhSach1.docx"
    
    ' ===== KI?M TRA FILE T?N T?I =====

    
    Application.ScreenUpdating = False
    
    ' ===== M? FILE ? CH? Đ? ?N =====
    Set docNguon = Documents.Open(fileName:=filePath, ReadOnly:=True, AddToRecentFiles:=False, Visible:=False)
    
    ' ===== KI?M TRA CÓ B?NG KHÔNG =====
    
    ' ===== L?Y B?NG Đ?U TIÊN =====
    Set hiddenTable = docNguon.Tables(1)
    
    totalRows = hiddenTable.Rows.count
    If totalRows = 0 Then
        docNguon.Close False
        GoTo KetThuc
    End If
    
    ' ===== LOAD VÀO M?NG =====
    ReDim arrFullData(0 To totalRows - 1, 0 To 2)
    
    For r = 0 To totalRows - 1
        For c = 0 To 2
            arrFullData(r, c) = Trim(Replace( _
                hiddenTable.cell(r + 1, c + 1).range.text, _
                Chr(13) & Chr(7), ""))
        Next c
    Next r
    
    lstData.List = arrFullData
    
    ' ===== ĐÓNG FILE NGU?N =====
    docNguon.Close SaveChanges:=False

KetThuc:
    Application.ScreenUpdating = True

End Sub

'=============================
' T̀M KI?M REALTIME
'=============================
Private Sub txtSearch_Change()

    Dim Temp() As Variant
    Dim result() As Variant
    Dim i As Long
    Dim j As Long
    Dim count As Long
    Dim keyword As String
    Dim rowText As String
    
    keyword = LCase(Trim(txtSearch.text))
    
    If totalRows = 0 Then Exit Sub
    
    ' N?u r?ng ? tr? full
    If keyword = "" Then
        lstData.List = arrFullData
        Exit Sub
    End If
    
    ' M?ng t?m kích thu?c t?i da
    ReDim Temp(0 To totalRows - 1, 0 To 2)
    count = 0
    
    For i = 0 To totalRows - 1
        
        rowText = LCase(arrFullData(i, 0) & " " & _
                        arrFullData(i, 1) & " " & _
                        arrFullData(i, 2))
        
        If InStr(rowText, keyword) > 0 Then
            
            Temp(count, 0) = arrFullData(i, 0)
            Temp(count, 1) = arrFullData(i, 1)
            Temp(count, 2) = arrFullData(i, 2)
            
            count = count + 1
            
        End If
        
    Next i
    
    If count = 0 Then
        lstData.Clear
        Exit Sub
    End If
    
    ' T?o m?ng dúng kích thu?c
    ReDim result(0 To count - 1, 0 To 2)
    
    For i = 0 To count - 1
        For j = 0 To 2
            result(i, j) = Temp(i, j)
        Next j
    Next i
    
    lstData.List = result
    If lstData.ListCount > 0 Then
    lstData.ListIndex = 0
End If
  Application.ScreenUpdating = True
End Sub

'=============================
' ENTER Đ? CHÈN
'=============================
Private Sub lstData_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, _
                            ByVal Shift As Integer)

    If KeyCode = vbKeyReturn Then
        
        KeyCode = 0 ' Ch?n ti?ng bíp
        
        If lstData.ListIndex < 0 Then Exit Sub
        
        Dim insertText As String
        
        insertText = lstData.List(lstData.ListIndex, 0)
        
        
        Selection.TypeText insertText
        Unload Me
    End If
Application.ScreenUpdating = True
End Sub

