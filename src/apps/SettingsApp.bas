Attribute VB_Name = "SettingsApp"
Option Explicit

Private gCat As String

Public Sub SettingsOpen(Optional ByVal cat As String = "")
    If cat = "" Then cat = "appearance"
    gCat = cat
    OpenWindow "settings", "System Settings", 260, 100, 840, 560, cat
End Sub

Public Sub SettingsRender(ByRef w As WinRec)
    Trace "SettingsRender enter"
    Dim y0 As Single, y1 As Single, sx As Single, cx As Single, cw As Single
    Dim cats() As String, labs() As String, i As Long, sy As Single
    Dim nm As String
    If gCat = "" Then gCat = w.Meta
    If gCat = "" Then gCat = "appearance"

    y0 = w.Y + 37
    y1 = w.Y + 74
    AddBox SName("settool"), w.X + 1, y0, w.W - 2, 37, TToolbar(), TToolbar(), 0, False, 0
    AddText SName("settitle"), w.X + 16, y0 + 5, 300, 26, "System Settings", 15, TText(), True
    AddBox SName("setsearch"), w.X + w.W - 210, y0 + 6, 180, 24, TField(), TSeparator(), 0, True, 0.6, 0.4
    AddClickText SName("setsearcht"), w.X + w.W - 204, y0 + 7, 170, 22, "Q  Search", 11, TText2(), "settings:search"

    sx = w.X + 1
    AddBox SName("setside"), sx, y1, 200, w.Y + w.H - y1 - 1, TSidebar(), TSidebar(), 0, False, 0
    cats = Split("wifi,bluetooth,network,notifications,appearance,wallpaper,dock,general,about", ",")
    labs = Split("Wi-Fi,Bluetooth,Network,Notifications,Appearance,Wallpaper,Dock & Menu Bar,General,About This Mac", ",")
    For i = 0 To UBound(cats)
        sy = y1 + 10 + i * 30
        If cats(i) = gCat Then AddBox SName("setsel"), sx + 8, sy, 184, 27, AccentColor(), AccentColor(), 0.72, True, 0.3, 0.1
        AddClickText SName("setcat"), sx + 18, sy + 2, 168, 23, labs(i), 11.5, _
                     IIf(cats(i) = gCat, RGB(255, 255, 255), TText()), "settings:cat:" & cats(i), cats(i) = gCat
    Next i

    cx = sx + 201
    cw = w.X + w.W - cx - 1
    AddBox SName("setcontent"), cx, y1, cw, w.Y + w.H - y1 - 1, TWindow(), TWindow(), 0, False, 0
    nm = labs(0)
    For i = 0 To UBound(cats)
        If cats(i) = gCat Then nm = labs(i)
    Next i
    AddText SName("seth"), cx + 22, y1 + 14, cw - 44, 28, nm, 17, TText(), True

    Trace "SettingsRender before select: " & gCat
    Select Case gCat
        Case "appearance": RenderAppearance cx + 22, y1 + 56, cw - 44
        Case "wallpaper": RenderWallpaper cx + 22, y1 + 56, cw - 44
        Case "dock": RenderDockSettings cx + 22, y1 + 56, cw - 44
        Case "wifi", "bluetooth", "network", "notifications": RenderSimpleToggle cx + 22, y1 + 56, cw - 44
        Case "general": RenderGeneral cx + 22, y1 + 56, cw - 44
        Case "about": RenderAboutPane cx + 22, y1 + 56, cw - 44
    End Select
End Sub

Private Sub RenderAppearance(ByVal x As Single, ByVal y As Single, ByVal w As Single)
    Trace "RenderAppearance enter"
    Dim cardW As Single
    cardW = (w - 20) / 2
    AddText SName("aph"), x, y, 300, 20, "Appearance", 13, TText(), True
    AddBox SName("ac1"), x, y + 28, cardW, 96, RGB(248, 248, 250), RGB(200, 200, 208), 0, True, 0.8, 0.06
    AddBox SName("ac1b"), x + 10, y + 38, cardW - 20, 60, RGB(240, 240, 244), RGB(210, 210, 218), 0, True, 0.5, 0.04
    AddClickText SName("ac1h"), x, y + 28, cardW, 96, "", 1, RGB(255, 255, 255), "settings:act:light"
    AddText SName("ac1t"), x, y + 128, cardW, 20, "Light", 12, TText(), False, -4108

    AddBox SName("ac2"), x + cardW + 20, y + 28, cardW, 96, RGB(34, 34, 38), RGB(20, 20, 24), 0, True, 0.8, 0.06
    AddBox SName("ac2b"), x + cardW + 30, y + 38, cardW - 20, 60, RGB(60, 60, 66), RGB(40, 40, 44), 0, True, 0.5, 0.04
    AddClickText SName("ac2h"), x + cardW + 20, y + 28, cardW, 96, "", 1, RGB(255, 255, 255), "settings:act:dark"
    AddText SName("ac2t"), x + cardW + 20, y + 128, cardW, 20, "Dark", 12, TText(), False, -4108

    Trace "RenderAppearance before accent"
    AddText SName("ach2"), x, y + 164, 300, 20, "Accent color", 13, TText(), True
    Dim cols() As String, i As Long
    cols = Split("0A84FF,30D158,FF9F0A,FF453A,BF5AF2,64D2FF,FFD60A,8E8E93", ",")
    For i = 0 To UBound(cols)
        AddOval SName("acol"), x + i * 32, y + 192, 24, 24, HexToRGB(cols(i)), ShiftColor(HexToRGB(cols(i)), -30), 0, 0.5
        AddClickText SName("acolh"), x + i * 32 - 2, y + 190, 28, 28, "", 1, RGB(255, 255, 255), "settings:act:accent:" & cols(i)
    Next i

    Trace "RenderAppearance before glass"
    AddText SName("ach3"), x, y + 234, 300, 20, "Liquid Glass transparency", 13, TText(), True
    Dim v As Long, j As Long
    v = GlassValue()
    For j = 0 To 4
        AddButton x + j * 62, y + 262, 54, 26, CStr(j * 25) & "%", "settings:act:glass:" & CStr(j * 25), _
                  IIf(v = j * 25, AccentColor(), -1), IIf(v = j * 25, RGB(255, 255, 255), -1), 11
    Next j
    Trace "RenderAppearance done"
    AddText SName("achint"), x, y + 298, w, 36, "New in macOS 27: a system-wide control from Ultra Clear to Fully Tinted.", 11, TText2()
End Sub

Private Sub RenderWallpaper(ByVal x As Single, ByVal y As Single, ByVal w As Single)
    Dim cols(1 To 5) As Long, i As Long, cw As Single
    cols(1) = RGB(18, 26, 48): cols(2) = RGB(24, 52, 92): cols(3) = RGB(66, 24, 82)
    cols(4) = RGB(18, 68, 62): cols(5) = RGB(88, 38, 30)
    cw = (w - 40) / 5
    For i = 1 To 5
        AddBox SName("wpv"), x + (i - 1) * (cw + 10), y + 10, cw, 100, cols(i), ShiftColor(cols(i), -25), 0, True, 0.8, 0.05
        AddOval SName("wpo"), x + (i - 1) * (cw + 10) + 12, y + 34, cw - 24, 44, MixColor(cols(i), RGB(255, 180, 90), 0.55), MixColor(cols(i), RGB(255, 180, 90), 0.55), 0.3, 0.5
        AddClickText SName("wph"), x + (i - 1) * (cw + 10), y + 10, cw, 100, "", 1, RGB(255, 255, 255), "settings:act:wall:" & CStr(i)
        If WallpaperIndex() = i Then AddBox SName("wpcheck"), x + (i - 1) * (cw + 10) + cw - 22, y + 14, 14, 14, AccentColor(), AccentColor(), 0, True, 0.3, 0.5
    Next i
    AddText SName("wphint"), x, y + 130, w, 60, _
            "Wallpaper 1 uses the built-in Golden Gate inspired image; wallpapers 2-5 are procedural gradients.", 11.5, TText2()
End Sub

Private Sub RenderDockSettings(ByVal x As Single, ByVal y As Single, ByVal w As Single)
    AddText SName("dkh"), x, y, 300, 20, "Dock size", 13, TText(), True
    AddButton x, y + 28, 76, 30, "Small", "settings:act:dock:0", IIf(GetSetting("DockSize", "1") = "0", AccentColor(), -1)
    AddButton x + 88, y + 28, 76, 30, "Medium", "settings:act:dock:1", IIf(GetSetting("DockSize", "1") = "1", AccentColor(), -1)
    AddButton x + 176, y + 28, 76, 30, "Large", "settings:act:dock:2", IIf(GetSetting("DockSize", "1") = "2", AccentColor(), -1)
    AddToggleRow x, y + 82, w, "Magnification", "Magnify", GetSetting("Magnify", "1") = "1"
    AddToggleRow x, y + 124, w, "Show desktop icons", "ShowDesktopIcons", GetSetting("ShowDesktopIcons", "1") = "1"
    AddToggleRow x, y + 166, w, "Use 24-hour clock", "Clock24", GetSetting("Clock24", "1") = "1"
End Sub

Private Sub RenderSimpleToggle(ByVal x As Single, ByVal y As Single, ByVal w As Single)
    Dim key As String, desc As String
    Select Case gCat
        Case "wifi": key = "WiFi": desc = "Connected to CellOS-Network"
        Case "bluetooth": key = "Bluetooth": desc = "Bluetooth is on"
        Case "network": key = "WiFi": desc = "Virtual network connected"
        Case Else: key = "Notifications": desc = "Allow notifications"
    End Select
    AddToggleRow x, y, w, gCat, key, GetSetting(key, "0") = "1"
    AddText SName("stdesc"), x, y + 52, w, 40, desc, 12, TText2()
End Sub

Private Sub AddToggleRow(ByVal x As Single, ByVal y As Single, ByVal w As Single, _
                         ByVal label As String, ByVal key As String, ByVal isOn As Boolean)
    AddBox SName("trow"), x, y, w, 36, TField(), TSeparator(), 0, True, 0.5, 0.1
    AddClickText SName("trowl"), x + 12, y + 6, w - 90, 24, label, 12.5, TText(), "settings:act:toggle:" & key
    If isOn Then
        AddBox SName("togon"), x + w - 62, y + 8, 44, 20, AccentColor(), AccentColor(), 0, True, 0.3, 0.5
        AddOval SName("togk"), x + w - 26, y + 9, 18, 18, RGB(255, 255, 255), RGB(255, 255, 255), 0, 0
    Else
        AddBox SName("togon"), x + w - 62, y + 8, 44, 20, RGB(150, 150, 156), RGB(150, 150, 156), 0, True, 0.3, 0.5
        AddOval SName("togk"), x + w - 60, y + 9, 18, 18, RGB(255, 255, 255), RGB(255, 255, 255), 0, 0
    End If
    AddClickText SName("togh"), x + w - 68, y + 4, 56, 28, "", 1, TField(), "settings:act:toggle:" & key
End Sub

Private Sub RenderGeneral(ByVal x As Single, ByVal y As Single, ByVal w As Single)
    AddToggleRow x, y, w, "24-hour clock", "Clock24", GetSetting("Clock24", "1") = "1"
    AddToggleRow x, y + 48, w, "Desktop icons", "ShowDesktopIcons", GetSetting("ShowDesktopIcons", "1") = "1"
    AddButton x, y + 104, 160, 34, "About This Mac...", "settings:act:about", , , 12
    AddButton x + 176, y + 104, 160, 34, "Save Now", "over:save", , , 12
    AddText SName("gtext"), x, y + 158, w, 70, _
            "CellOS 27 Golden Gate" & vbCrLf & "A cross-platform Excel desktop simulator." & vbCrLf & _
            "Hidden sheets provide the virtual file system; data is saved with the workbook.", 11.5, TText2()
End Sub

Private Sub RenderAboutPane(ByVal x As Single, ByVal y As Single, ByVal w As Single)
    DrawIcon "about", x + 10, y + 6, 72
    AddText SName("abt1"), x + 100, y + 6, 300, 26, "CellOS 27 Golden Gate", 18, TText(), True
    AddText SName("abt2"), x + 100, y + 34, 300, 20, "Version 27.2 (27D219)", 12, TText2()
    AddSep x, y + 100, w
    AddText SName("abt3"), x + 10, y + 116, w - 20, 160, _
            "Chip: Apple M5 Pro (simulated)" & vbCrLf & _
            "Memory: 36 GB Unified (simulated)" & vbCrLf & _
            "Startup Disk: Macintosh HD" & vbCrLf & _
            "Serial: C0ELL0S0001" & vbCrLf & _
            "Host: Microsoft Excel " & Application.Version, 12.5, TText(), False, -4131, "Segoe UI", 1
End Sub

Public Sub SettingsAction(ByVal action As String)
    Dim t() As String, cmd As String
    t = Split(action, ":")
    cmd = Arg(t, 1)
    Select Case cmd
        Case "cat"
            gCat = Arg(t, 2)
            RenderAll
        Case "search"
            Notice "System Settings", "Categories: Wi-Fi, Bluetooth, Network, Notifications, Appearance, Wallpaper, Dock, General, About This Mac."
        Case "act"
            SettingsDoAction Arg(t, 2), Arg(t, 3)
    End Select
End Sub

Private Sub SettingsDoAction(ByVal a As String, ByVal v As String)
    Select Case a
        Case "light", "dark"
            SetSetting "Appearance", IIf(a = "dark", "Dark", "Light")
            RenderAll
        Case "accent"
            SetSetting "Accent", v
            RenderAll
        Case "glass"
            SetSetting "Glass", v
            RenderAll
        Case "dock"
            SetSetting "DockSize", v
            RenderAll
        Case "wall"
            SetSetting "Wallpaper", v
            RenderAll
        Case "toggle"
            ToggleSetting v
            RenderAll
        Case "about"
            AboutOpen
    End Select
End Sub