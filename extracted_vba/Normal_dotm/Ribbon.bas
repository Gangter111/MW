Attribute VB_Name = "Ribbon"
Sub VietQRKB(control As IRibbonControl)
QRNGANHANGOffiline.Show 1
End Sub

Sub KenhYMD(control As IRibbonControl)
Shell "explorer ""https://www.youtube.com/channel/UCbmu-rPpdJoTW-eVbtjIA6A"""
End Sub
Sub MyExcelE2PPPAnhHD(control As IRibbonControl)
Shell "explorer ""https://myexcel.vn/tao-anh-hang-loat-tren-word/"""
End Sub

Sub HuongDanTron1VB(control As IRibbonControl)
Shell "explorer ""https://www.youtube.com/playlist?list=PLtKUPubYn0mDdhZWyUbCqhaWlFC7gt8hI"""
End Sub
Sub ViDuInan(control As IRibbonControl)
m = ThisDocument.Path
Shell "explorer.exe " & m & "\MyWord\FileVidu\In an\", 1
End Sub
Sub KhaibaoGuiThu(control As IRibbonControl)
Shell "explorer ""https://www.youtube.com/watch?v=_1d1hRsQZdU"""

End Sub
Sub crrw(control As IRibbonControl)
UserForm2.Show 1

End Sub
Sub ViduPDFF(control As IRibbonControl)
m = ThisDocument.Path
Shell "explorer.exe " & m & "\MyWord\FileVidu\PDF\", 1
End Sub


Sub GUIMAILHANGLOATOL(control As IRibbonControl)
Shell "explorer ""https://www.youtube.com/playlist?list=PLtKUPubYn0mDfA_VrWlIUXXYhKlPJW-eC"""
End Sub
Sub GUIMAILHANGLOATGM(control As IRibbonControl)
Shell "explorer ""https://www.youtube.com/playlist?list=PLtKUPubYn0mBG9Y5ZyQW0qhX_mvAq3rWr"""
End Sub
Sub TaoMKGM(control As IRibbonControl)
Shell "explorer ""https://www.youtube.com/playlist?list=PLtKUPubYn0mAO1BjMTd5DSAWUsfxDivWy"""
End Sub
Sub TaoMuclucHD(control As IRibbonControl)
Shell "explorer ""https://www.youtube.com/playlist?list=PLtKUPubYn0mDDnle7LWyfmIzXqyZ2GoI5"""
End Sub
Sub GuiLuongHD(control As IRibbonControl)
Shell "explorer ""https://www.youtube.com/playlist?list=PLtKUPubYn0mD4NfPSEIpwxnGMIc8NMwWR"""
End Sub

Sub FIVDGUIMAILHANGLOATOL(control As IRibbonControl)
m = ThisDocument.Path
Shell "explorer.exe " & m & "\MyWord\FileVidu\Mail don gian\", 1
End Sub
Sub FileViDuHuongDanTron1VB(control As IRibbonControl)
m = ThisDocument.Path
Shell "explorer.exe " & m & "\MyWord\FileVidu\Tron Word sang Word\", 1
End Sub
Sub MailhangloatGiuDinhDang()
m = ThisDocument.Path
Shell "explorer.exe " & m & "\MyWord\FileVidu\Mail don gian 2\", 1
End Sub
Sub FIVDMucLuc(control As IRibbonControl)
m = ThisDocument.Path
Shell "explorer.exe " & m & "\MyWord\FileVidu\MucLuc\", 1
End Sub
Sub FIVDGuiLuong(control As IRibbonControl)
m = ThisDocument.Path
Shell "explorer.exe " & m & "\MyWord\FileVidu\Luong Email\", 1
End Sub
