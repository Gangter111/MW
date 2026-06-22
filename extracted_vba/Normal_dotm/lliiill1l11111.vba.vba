Attribute VB_Name = "lliiill1l11111"
'zzz_LayMaCPU

Function GetIDM_C() As String

    Dim obj As Object, item As Object
    Dim serialBoard As String
    Dim cpuID As String
    
    serialBoard = "0000000"
    cpuID = "0000000"

    Set obj = GetObject("winmgmts:\root\CIMV2").ExecQuery("SELECT * FROM Win32_BaseBoard")
    
    For Each item In obj
    
        serialBoard = Trim(item.SerialNumber)
        serialBoard = RemoveSpecialChars(Right(serialBoard, 7))
        If Len(serialBoard) >= 7 Then
            serialBoard = Right(serialBoard, 7)
            Else
            serialBoard = (serialBoard & String(7 - Len(serialBoard), "0"))
        End If
        
    Next
    

    Set obj = GetObject("winmgmts:\root\CIMV2").ExecQuery("SELECT * FROM Win32_Processor")
    
    For Each item In obj
    
        cpuID = Trim(item.ProcessorId)
        cpuID = RemoveSpecialChars(Left(cpuID, 7))
        
        If Len(cpuID) >= 7 Then
            cpuID = (Left(cpuID, 7))
                     Else
             cpuID = (cpuID & String(7 - Len(cpuID), "0"))
        End If
        
    Next
    

    GetIDM_C = ReplaceNumberToLetter(serialBoard & cpuID)

End Function






