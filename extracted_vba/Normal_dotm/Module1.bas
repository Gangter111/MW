Attribute VB_Name = "Module1"
Public Function CurrentParagraphNum() As Integer
'AIM: Return the number of the paragraph where the cursor currently is placed.
'NOTE: If more than one paragraph is selected, it returns the number of the first parahraph in the selection.
Dim myrange As range
Set myrange = ActiveDocument.range(Start:=0, End:=Selection.Start + 1)
MsgBox myrange.Paragraphs.count
End Function


