Attribute VB_Name = "FinderPattern"
Attribute VB_Base = "0{FCFB3D2A-A0FA-1068-A738-08002B3371B5}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False
Option Explicit

Private Const VAL As Long = Values.FINDER_PTN

Private m_values() As Variant

Private Sub Class_Initialize()
    m_values = Array( _
        LongArray(VAL, VAL, VAL, VAL, VAL, VAL, VAL), _
        LongArray(VAL, -VAL, -VAL, -VAL, -VAL, -VAL, VAL), _
        LongArray(VAL, -VAL, VAL, VAL, VAL, -VAL, VAL), _
        LongArray(VAL, -VAL, VAL, VAL, VAL, -VAL, VAL), _
        LongArray(VAL, -VAL, VAL, VAL, VAL, -VAL, VAL), _
        LongArray(VAL, -VAL, -VAL, -VAL, -VAL, -VAL, VAL), _
        LongArray(VAL, VAL, VAL, VAL, VAL, VAL, VAL) _
    )
End Sub

Public Sub Place(ByRef moduleMatrix() As Variant)
    Dim offset As Long
    offset = (UBound(moduleMatrix) + 1) - (UBound(m_values) + 1)

    Dim i As Long
    Dim j As Long
    Dim v As Long
    For i = 0 To UBound(m_values)
        For j = 0 To UBound(m_values(i))
            v = m_values(i)(j)

            moduleMatrix(i)(j) = v
            moduleMatrix(i)(j + offset) = v
            moduleMatrix(i + offset)(j) = v
        Next
    Next
End Sub
