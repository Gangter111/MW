Attribute VB_Name = "Module2"
Sub hehe()
ActiveDocument.SaveAs2 fileName:="myDoc", Password:="mySecret", WritePassword:="mySecret2", AddToRecentFiles:=False
End Sub

Sub hehe3()
ActiveDocument.SaveAs2 fileName:="myDoc", AddToRecentFiles:=False, Password:="mySecret", WritePassword:="mySecret2", FileFormat:=WdSaveFormat.wdFormatPDF
End Sub
