Attribute VB_Name = "GooGleD"
Attribute VB_Base = "0{19FB83A0-88A9-4675-82B6-E8F52B3179F0}{42640727-5730-461B-B10F-ECCF394E9025}"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Attribute VB_TemplateDerived = False
Attribute VB_Customizable = False




Private Sub Chon_Click()
 On Error Resume Next
SaveSetting "MyWord", "Startup", "DichGoogle_Tu", ComboBox1.Value
SaveSetting "MyWord", "Startup", "DichGoogle_Den", TextBox1.Value
Unload Me
End Sub

Private Sub ComboBox1_Change()
 On Error Resume Next
TextBox2.Value = Mid(ComboBox1.Value, 1, InStr(1, ComboBox1.Value, "|") - 2)
End Sub

Private Sub CommandButton1_Click()
sntr = InputBox("Link ", "MyExcel", "https://sites.google.com/view/nguyengiangvtv/h%C6%B0%E1%BB%9Bng-d%E1%BA%ABn-s%E1%BB%AD-d%E1%BB%A5ng/HamGoogleDich")
Shell "explorer ""https://sites.google.com/view/nguyengiangvtv/h%C6%B0%E1%BB%9Bng-d%E1%BA%ABn-s%E1%BB%AD-d%E1%BB%A5ng/HamGoogleDich"""
Unload Me
End Sub



Private Sub TextBox1_Change()
 On Error Resume Next
TextBox3.Value = Mid(TextBox1.Value, 1, InStr(1, TextBox1.Value, "|") - 2)

End Sub

Private Sub Thoat_Click()
Unload Me
End Sub



Private Sub UserForm_Activate()
    With Me.ComboBox1
        .Clear
        .ColumnCount = 2
        .ColumnWidths = "40 pt;150 pt"

        .AddItem "en": .List(.ListCount - 1, 1) = "English"
        .AddItem "fr": .List(.ListCount - 1, 1) = "French"
        .AddItem "es": .List(.ListCount - 1, 1) = "Spanish"
        .AddItem "it": .List(.ListCount - 1, 1) = "Italian"
        .AddItem "de": .List(.ListCount - 1, 1) = "German"
        .AddItem "af": .List(.ListCount - 1, 1) = "Afrikaans"
        .AddItem "sq": .List(.ListCount - 1, 1) = "Albanian"
        .AddItem "am": .List(.ListCount - 1, 1) = "Amharic"
        .AddItem "ar": .List(.ListCount - 1, 1) = "Arabic"
        .AddItem "hy": .List(.ListCount - 1, 1) = "Armenian"
        .AddItem "az": .List(.ListCount - 1, 1) = "Azerbaijani"
        .AddItem "eu": .List(.ListCount - 1, 1) = "Basque"
        .AddItem "be": .List(.ListCount - 1, 1) = "Belarusian"
        .AddItem "bn": .List(.ListCount - 1, 1) = "Bengali"
        .AddItem "bs": .List(.ListCount - 1, 1) = "Bosnian"
        .AddItem "bg": .List(.ListCount - 1, 1) = "Bulgarian"
        .AddItem "ca": .List(.ListCount - 1, 1) = "Catalan"
        .AddItem "ceb": .List(.ListCount - 1, 1) = "Cebuano"
        .AddItem "ny": .List(.ListCount - 1, 1) = "Chichewa"
        .AddItem "zh-CN": .List(.ListCount - 1, 1) = "Chinese (Simplified)"
        .AddItem "zh-TW": .List(.ListCount - 1, 1) = "Chinese (Traditional)"
        .AddItem "ja": .List(.ListCount - 1, 1) = "Japanese"
        .AddItem "ko": .List(.ListCount - 1, 1) = "Korean"
        .AddItem "vi": .List(.ListCount - 1, 1) = "Vietnamese"
        .AddItem "ru": .List(.ListCount - 1, 1) = "Russian"
        .AddItem "fr": .List(.ListCount - 1, 1) = "French"
        .AddItem "de": .List(.ListCount - 1, 1) = "German"
        .AddItem "th": .List(.ListCount - 1, 1) = "Thai"
        .AddItem "tr": .List(.ListCount - 1, 1) = "Turkish"
        .AddItem "uk": .List(.ListCount - 1, 1) = "Ukrainian"
        .AddItem "ur": .List(.ListCount - 1, 1) = "Urdu"
        .AddItem "uz": .List(.ListCount - 1, 1) = "Uzbek"
        .AddItem "cy": .List(.ListCount - 1, 1) = "Welsh"
        .AddItem "xh": .List(.ListCount - 1, 1) = "Xhosa"
        .AddItem "yi": .List(.ListCount - 1, 1) = "Yiddish"
        .AddItem "yo": .List(.ListCount - 1, 1) = "Yoruba"
        .AddItem "zu": .List(.ListCount - 1, 1) = "Zulu"

        ' Ch?n m?c d?nh
        .ListIndex = 0
    End With
    
        With Me.TextBox1
        .Clear
        .ColumnCount = 2
        .ColumnWidths = "40 pt;150 pt"

        .AddItem "en": .List(.ListCount - 1, 1) = "English"
        .AddItem "fr": .List(.ListCount - 1, 1) = "French"
        .AddItem "es": .List(.ListCount - 1, 1) = "Spanish"
        .AddItem "it": .List(.ListCount - 1, 1) = "Italian"
        .AddItem "de": .List(.ListCount - 1, 1) = "German"
        .AddItem "af": .List(.ListCount - 1, 1) = "Afrikaans"
        .AddItem "sq": .List(.ListCount - 1, 1) = "Albanian"
        .AddItem "am": .List(.ListCount - 1, 1) = "Amharic"
        .AddItem "ar": .List(.ListCount - 1, 1) = "Arabic"
        .AddItem "hy": .List(.ListCount - 1, 1) = "Armenian"
        .AddItem "az": .List(.ListCount - 1, 1) = "Azerbaijani"
        .AddItem "eu": .List(.ListCount - 1, 1) = "Basque"
        .AddItem "be": .List(.ListCount - 1, 1) = "Belarusian"
        .AddItem "bn": .List(.ListCount - 1, 1) = "Bengali"
        .AddItem "bs": .List(.ListCount - 1, 1) = "Bosnian"
        .AddItem "bg": .List(.ListCount - 1, 1) = "Bulgarian"
        .AddItem "ca": .List(.ListCount - 1, 1) = "Catalan"
        .AddItem "ceb": .List(.ListCount - 1, 1) = "Cebuano"
        .AddItem "ny": .List(.ListCount - 1, 1) = "Chichewa"
        .AddItem "zh-CN": .List(.ListCount - 1, 1) = "Chinese (Simplified)"
        .AddItem "zh-TW": .List(.ListCount - 1, 1) = "Chinese (Traditional)"
        .AddItem "ja": .List(.ListCount - 1, 1) = "Japanese"
        .AddItem "ko": .List(.ListCount - 1, 1) = "Korean"
        .AddItem "vi": .List(.ListCount - 1, 1) = "Vietnamese"
        .AddItem "ru": .List(.ListCount - 1, 1) = "Russian"
        .AddItem "fr": .List(.ListCount - 1, 1) = "French"
        .AddItem "de": .List(.ListCount - 1, 1) = "German"
        .AddItem "th": .List(.ListCount - 1, 1) = "Thai"
        .AddItem "tr": .List(.ListCount - 1, 1) = "Turkish"
        .AddItem "uk": .List(.ListCount - 1, 1) = "Ukrainian"
        .AddItem "ur": .List(.ListCount - 1, 1) = "Urdu"
        .AddItem "uz": .List(.ListCount - 1, 1) = "Uzbek"
        .AddItem "cy": .List(.ListCount - 1, 1) = "Welsh"
        .AddItem "xh": .List(.ListCount - 1, 1) = "Xhosa"
        .AddItem "yi": .List(.ListCount - 1, 1) = "Yiddish"
        .AddItem "yo": .List(.ListCount - 1, 1) = "Yoruba"
        .AddItem "zu": .List(.ListCount - 1, 1) = "Zulu"

        ' Ch?n m?c d?nh
        .ListIndex = 23
    End With
    
End Sub
