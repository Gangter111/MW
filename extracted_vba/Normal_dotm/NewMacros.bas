Attribute VB_Name = "NewMacros"
Sub Macro1()
'
' Macro1 Macro
'
'
    Application.PrintOut fileName:="", range:=wdPrintRangeOfPages, item:= _
        wdPrintDocumentWithMarkup, Copies:=1, Pages:="1-3", PageType:= _
        wdPrintAllPages, Collate:=True, Background:=True, PrintToFile:=False, _
        PrintZoomColumn:=0, PrintZoomRow:=0, PrintZoomPaperWidth:=0, _
        PrintZoomPaperHeight:=0
End Sub
