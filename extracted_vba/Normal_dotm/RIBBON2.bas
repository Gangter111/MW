Attribute VB_Name = "RIBBON2"
'TRon Word sang Powerpoint
Sub MyExcelE2PPP(control As IRibbonControl)
'Xuat PPP binh thuong
SaveSetting "MyWord", "Startup", "LuaChonKetQua_P", "W"
Call MyExcelE2PPP_CHUNG
End Sub
Sub MyExcelE2PPPAnh(control As IRibbonControl)
'Xuat PPP ra Anh
SaveSetting "MyWord", "Startup", "LuaChonKetQua_P", "PDF"
Call MyExcelE2PPP_CHUNG
End Sub
Sub MyExcelE2PPPOne(control As IRibbonControl)
'Xuat PPP Noi thanh 1 File
SaveSetting "MyWord", "Startup", "LuaChonKetQua_P", "PDF24"
Call MyExcelE2PPP_CHUNG
End Sub

'Tron Word sang WOrd
'\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
Sub TronDuLL(control As IRibbonControl)
SaveSetting "MyWord", "Startup", "LuaChonKetQua", "W"

Call TROnW2W_Chung
End Sub
Sub TaoNhanhVBWord_PDF(control As IRibbonControl)
SaveSetting "MyWord", "Startup", "LuaChonKetQua", "PDF"
Call TROnW2W_Chung
End Sub
Sub TaoNhanhVBWord_One(control As IRibbonControl)
SaveSetting "MyWord", "Startup", "LuaChonKetQua", "W_noi"
Call TROnW2W_Chung
End Sub
Sub TaoNhanhVBWord_In(control As IRibbonControl)
SaveSetting "MyWord", "Startup", "LuaChonKetQua", "In"
Call TROnW2W_Chung
End Sub
Sub TaoNhanhVBWord_Inpdf24(control As IRibbonControl)
SaveSetting "MyWord", "Startup", "LuaChonKetQua", "PDF24"
Call TROnW2W_Chung
End Sub

'Tron Word sang WOrd 2 Cot
'\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
Sub TronDuLL2cot(control As IRibbonControl)
SaveSetting "MyWord", "Startup", "LuaChonKetQua", "W"
Call TronDuLieu_Theo2Cot
End Sub
Sub TaoNhanhVBWord_PDF2cot(control As IRibbonControl)
SaveSetting "MyWord", "Startup", "LuaChonKetQua", "PDF"
Call TronDuLieu_Theo2Cot
End Sub
Sub TaoNhanhVBWord_One2cot(control As IRibbonControl)
SaveSetting "MyWord", "Startup", "LuaChonKetQua", "W_noi"
Call TronDuLieu_Theo2Cot
End Sub
Sub TaoNhanhVBWord_In2cot(control As IRibbonControl)
SaveSetting "MyWord", "Startup", "LuaChonKetQua", "In"
Call TronDuLieu_Theo2Cot
End Sub
Sub TaoNhanhVBWord_Inpdf242cot(control As IRibbonControl)
SaveSetting "MyWord", "Startup", "LuaChonKetQua", "PDF24"
Call TronDuLieu_Theo2Cot
End Sub


'Tron Word Gui mail
'\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\\
Sub TronThuGuiM(control As IRibbonControl)
SaveSetting "MyWord", "Startup", "GuiBangOLLOOK", "T"
SaveSetting "MyWord", "Startup", "GUIBANGMAILNAO", "O"
If Len(GetSetting("MyWord", "Startup", "LuaChonKetQua")) = 0 Then
SaveSetting "MyWord", "Startup", "LuaChonKetQua", "PDF"
End If

Call TROnW2W_GuiMail
End Sub

Sub TronThuThunderbirdOL(control As IRibbonControl)
SaveSetting "MyWord", "Startup", "GUIBANGMAILNAO", "T"
SaveSetting "MyWord", "Startup", "GuiBangOLLOOK", "F"
SaveSetting "MyWord", "Startup", "LuaChonNoiDungThu", "Text"
If Len(GetSetting("MyWord", "Startup", "LuaChonKetQua")) = 0 Then
SaveSetting "MyWord", "Startup", "LuaChonKetQua", "PDF"
End If
Call TROnW2W_GuiMail_ThunderBird
End Sub

Sub TronThuGuiBangGM(control As IRibbonControl)
SaveSetting "MyWord", "Startup", "GUIBANGMAILNAO", "G"
SaveSetting "MyWord", "Startup", "GuiBangOLLOOK", "F"
SaveSetting "MyWord", "Startup", "LuaChonNoiDungThu", "Text"
If Len(GetSetting("MyWord", "Startup", "LuaChonKetQua")) = 0 Then
SaveSetting "MyWord", "Startup", "LuaChonKetQua", "PDF"
End If
Call TROnW2W_GuiMail_Gmail
End Sub

'Gui mail hang loat
Sub GuiBangGM(control As IRibbonControl)
Call GuiBangGmail6Cot
End Sub

Sub GMOLNHE(control As IRibbonControl)
Call GuiOL6Cot
End Sub

Sub ThunderbirdOL(control As IRibbonControl)
Call Thunderbird6Cot
End Sub
Sub KeyDangky21(control As IRibbonControl)
MsgBox "Tien ich MyWord dang tinh chinh cac tinh nang va lam video huong dan su dung tren youtube. Tuy nhien, neu ban van muon kich hoat ban quyen de su dung cac tinh nang thi lam theo huong dan o Form phia sau. Xin cam on"
Kichhoat1.Show 1
Thoat:
End Sub
Sub getLabelActive(control As IRibbonControl, ByRef returnedVal)
 returnedVal = "Đã kích hoạt"
End Sub
