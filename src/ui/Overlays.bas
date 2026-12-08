Attribute VB_Name = "Overlays"
Option Explicit

Public Sub RenderLaunchpad()
    AddBox SName("lpdim"), 0, MENU_H, CANVAS_W, CANVAS_H - MENU_H, RGB(22, 24, 32), RGB(22, 24, 32), 0.28, False, 0
    AddClickText SName("lpdismiss"), 0, MENU_H, CANVAS_W, CANVAS_H - MENU_H, "", 1, RGB(22, 24, 32), "over:close"
    AddClickText SName("lpsearch"), (CANVAS_W - 300) / 2, MENU_H + 34, 300, 32, "Q  Search", 14, RGB(210, 210, 218), "lp:search", False, -4108

    Dim cols As Long, rows As Long, sz As Single, gx As Single, gy As Single
    Dim i As Long, cx As Single, cy As Single, id As String
    cols = 5: rows = 4
    sz = 66
    gx = (CANVAS_W - cols * (sz + 46)) / 2 + 30
    gy = MENU_H + 100
    For i = 1 To gAppCount
        If i <= cols * rows Then
            cx = gx + ((i - 1) Mod cols) * (sz + 46)
            cy = gy + ((i - 1) \ cols) * (sz + 36)
            id = gApps(i).Id
            DrawIcon id, cx, cy, sz
            AddClickText SName("lphit"), cx - 4, cy - 4, sz + 8, sz + 8, "", 1, RGB(255, 255, 255), "launch:" & id
            AddClickText SName("lplabel"), cx - 18, cy + sz + 3, sz + 36, 24, gApps(i).Title, 11, RGB(245, 245, 250), _
                         "launch:" & id, False, -4108
        End If
    Next i
    AddText SName("lppage"), (CANVAS_W - 80) / 2, CANVAS_H - 46, 80, 16, "-", 12, RGB(200, 200, 210), False, -4108
End Sub

Public Sub RenderSpotlight()
    AddBox SName("spdim"), 0, MENU_H, CANVAS_W, CANVAS_H - MENU_H, RGB(10, 12, 20), RGB(10, 12, 20), 0.45, False, 0
    AddClickText SName("spdismiss"), 0, MENU_H, CANVAS_W, CANVAS_H - MENU_H, "", 1, RGB(10, 12, 20), "over:close"
    Dim x As Single, y As Single, w As Single, h As Single
    w = 580: h = 330
    x = (CANVAS_W - w) / 2
    y = 130
    AddGlass x, y, w, h, 0.055, True
    AddBox SName("spfield"), x + 20, y + 20, w - 40, 46, TField(), TSeparator(), 0, True, 0.8, 0.16
    AddClickText SName("spinput"), x + 36, y + 24, w - 70, 38, "Q  Search apps, files and settings", 16, TText2(), "spot:input"
    AddSep x + 20, y + 78, w - 40
    AddText SName("sphead"), x + 30, y + 88, 120, 22, "Suggestions", 12, TText2(), True

    Dim i As Long, ids() As String
    ids = Split("finder,notes,calculator,terminal,settings,safari", ",")
    For i = 0 To UBound(ids)
        DrawIcon ids(i), x + 30, y + 118 + i * 34, 24
        AddClickText SName("spitem"), x + 64, y + 118 + i * 34, 200, 24, AppTitle(ids(i)), 12.5, TText(), "launch:" & ids(i)
    Next i
    AddText SName("sptip"), x + 330, y + 122, 210, 150, _
            "Spotlight searches apps and virtual files." & vbCrLf & vbCrLf & _
            "Press Esc to close", 11, TText2(), False, -4131, "Segoe UI", 1
End Sub

Public Sub RenderControlCenter()
    AddBox SName("ccdim"), 0, MENU_H, CANVAS_W, CANVAS_H - MENU_H, RGB(0, 0, 0), RGB(0, 0, 0), 0.18, False, 0
    AddClickText SName("ccdismiss"), 0, MENU_H, CANVAS_W - 320, CANVAS_H - MENU_H, "", 1, RGB(0, 0, 0), "over:close"
    Dim x As Single, y As Single, w As Single
    w = 300: x = CANVAS_W - w - 10: y = MENU_H + 8
    AddGlass x, y, w, 540, 0.055, True
    AddText SName("cctitle"), x + 20, y + 14, 160, 24, "Control Center", 15, TText(), True

    AddToggles x + 20, y + 52
    AddSliders x + 20, y + 196
    AddButton x + 20, y + 360, 260, 34, "System Settings...", "launch:settings", , , 12
    AddButton x + 20, y + 402, 260, 34, "Lock Screen", "menu:lock", , , 12
    AddButton x + 20, y + 444, 260, 34, IIf(gKiosk, "Exit Full Screen", "Enter Full Screen"), "menu:fullscreen", , , 12
    AddButton x + 20, y + 486, 260, 34, "Shut Down...", "menu:shutdown", TRed(), RGB(255, 255, 255), 12, True, True
End Sub

Private Sub AddToggles(ByVal x As Single, ByVal y As Single)
    Dim keys() As String, labs() As String, i As Long
    keys = Split("WiFi,Bluetooth,AirDrop,Notifications", ",")
    labs = Split("Wi-Fi,Bluetooth,AirDrop,Notifications", ",")
    For i = 0 To 3
        AddBox SName("cccard"), x, y + i * 34, 260, 30, TField(), TSeparator(), 0, True, 0.5, 0.16
        AddClickText SName("cclab"), x + 12, y + i * 34 + 3, 150, 24, labs(i), 12, TText(), "cc:toggle:" & keys(i)
        If GetSetting(keys(i), "0") = "1" Then
            AddBox SName("ccon"), x + 218, y + i * 34 + 6, 32, 18, AccentColor(), AccentColor(), 0, True, 0.3, 0.5
            AddOval SName("ccknob"), x + 234, y + i * 34 + 7, 16, 16, RGB(255, 255, 255), RGB(255, 255, 255), 0, 0
        Else
            AddBox SName("ccon"), x + 218, y + i * 34 + 6, 32, 18, RGB(150, 150, 156), RGB(150, 150, 156), 0, True, 0.3, 0.5
            AddOval SName("ccknob"), x + 220, y + i * 34 + 7, 16, 16, RGB(255, 255, 255), RGB(255, 255, 255), 0, 0
        End If
        AddClickText SName("cctog"), x + 212, y + i * 34 + 2, 44, 26, "", 1, TField(), "cc:toggle:" & keys(i)
    Next i
End Sub

Private Sub AddSliders(ByVal x As Single, ByVal y As Single)
    Dim labels() As String, keys() As String, i As Long, v As Long, j As Long
    labels = Split("Display Brightness,Volume,Liquid Glass", ",")
    keys = Split("Brightness,Volume,Glass", ",")
    For i = 0 To 2
        If i = 2 Then v = GlassValue() Else v = CLng(Val(GetSetting(keys(i), "60")))
        AddText SName("ccsl"), x, y + i * 54, 140, 22, labels(i), 11.5, TText2()
        AddBox SName("ccsbg"), x, y + i * 54 + 24, 260, 12, TField(), TSeparator(), 0, True, 0.4, 0.5
        AddBox SName("ccsfill"), x, y + i * 54 + 24, 260 * v / 100, 12, AccentColor(), AccentColor(), 0, True, 0.4, 0.5
        AddOval SName("ccknob"), x + 260 * v / 100 - 7, y + i * 54 + 20, 20, 20, RGB(255, 255, 255), TSeparator(), 0, 0.6
        For j = 0 To 4
            AddClickText SName("ccseg"), x + j * 52, y + i * 54 + 18, 52, 22, "", 1, TField(), "cc:set:" & keys(i) & ":" & CStr(j * 25)
        Next j
    Next i
End Sub

Public Sub RenderMissionControl()
    AddBox SName("mcdim"), 0, MENU_H, CANVAS_W, CANVAS_H - MENU_H, RGB(12, 14, 22), RGB(12, 14, 22), 0.35, False, 0
    AddClickText SName("mcdismiss"), 0, MENU_H, CANVAS_W, CANVAS_H - MENU_H, "", 1, RGB(12, 14, 22), "over:close"
    Dim order(1 To MAX_WINDOWS) As Long, zs(1 To MAX_WINDOWS) As Long
    Dim i As Long, j As Long, n As Long, tmp As Long, cols As Long
    Dim tw As Single, th As Single, x As Single, y As Single, idx As Long
    For i = 1 To MAX_WINDOWS
        If gWins(i).Id <> "" And Not gWins(i).Minimized Then
            n = n + 1: order(n) = i: zs(n) = gWins(i).Z
        End If
    Next i
    For i = 1 To n - 1
        For j = i + 1 To n
            If zs(i) > zs(j) Then
                tmp = zs(i): zs(i) = zs(j): zs(j) = tmp
                tmp = order(i): order(i) = order(j): order(j) = tmp
            End If
        Next j
    Next i
    If n = 0 Then
        AddText SName("mcempty"), 0, 300, CANVAS_W, 40, "No open windows", 18, RGB(230, 230, 240), False, -4108
        Exit Sub
    End If
    cols = Application.Min(n, 4)
    tw = 250: th = 160
    For i = 1 To n
        idx = order(i)
        x = (CANVAS_W - cols * (tw + 24)) / 2 + ((i - 1) Mod cols) * (tw + 24)
        y = 200 + ((i - 1) \ cols) * (th + 40)
        AddGlass x, y, tw, th, 0.04, True
        AddBox SName("mctitle"), x + 1, y + 1, tw - 2, 24, TToolbar(), TToolbar(), 0, True, 0.3, 0.04
        AddText SName("mctxt"), x + 10, y + 3, tw - 20, 20, gWins(idx).Title, 11, TText(), True, -4108
        AddClickText SName("mchit"), x, y, tw, th, "", 1, TGlass(), "menu:focuswin:" & gWins(idx).Id
    Next i
End Sub

Public Sub RenderDragHint()
    Dim r As Long, c As Long, gw As Single, gh As Single
    Dim px As Single, py As Single
    AddGlass (CANVAS_W - 320) / 2, MENU_H + 12, 320, 34, 0.2, True
    AddText SName("draghint"), (CANVAS_W - 310) / 2, MENU_H + 16, 310, 26, _
             "Click a target on the desktop to move the window - Esc to cancel", 11.5, TText(), False, -4108
    gw = CANVAS_W / 8
    gh = (CANVAS_H - MENU_H - DOCK_H) / 6
    For r = 0 To 5
        For c = 0 To 7
            px = c * gw + gw / 2
            py = MENU_H + r * gh + gh / 2
            AddClickText SName("dragzone"), c * gw, MENU_H + r * gh, gw, gh, "", 1, TGlass(), _
                         "win:place:" & gDrag & ":" & CStr(px) & ":" & CStr(py)
        Next c
    Next r
End Sub

Public Sub LaunchpadToggle()
    If gView = "launchpad" Then gView = "desktop" Else gView = "launchpad"
    gMenu = ""
    RenderAll
End Sub

Public Sub SpotlightToggle()
    If gView = "spotlight" Then gView = "desktop" Else gView = "spotlight"
    gMenu = ""
    RenderAll
End Sub

Public Sub ControlCenterToggle()
    If gView = "controlcenter" Then gView = "desktop" Else gView = "controlcenter"
    gMenu = ""
    RenderAll
End Sub

Public Sub MissionControlToggle()
    If gView = "missioncontrol" Then gView = "desktop" Else gView = "missioncontrol"
    gMenu = ""
    RenderAll
End Sub

Public Sub LaunchpadAction(ByVal action As String)
    Dim t() As String
    t = Split(action, ":")
    If Arg(t, 1) = "search" Then
        Dim s As String
        s = AskText("Search apps:", "Launchpad", "", False)
        If s <> "" Then
            Dim i As Long
            For i = 1 To gAppCount
                If InStr(1, gApps(i).Title, s, vbTextCompare) > 0 Then
                    gView = "desktop"
                    LaunchApp gApps(i).Id
                    Exit Sub
                End If
            Next i
            Notice "Launchpad", "App not found: " & s
        End If
    End If
End Sub

Public Sub SpotlightAction(ByVal action As String)
    Dim t() As String, q As String, n As Long
    t = Split(action, ":")
    If Arg(t, 1) <> "input" Then Exit Sub
    q = AskText("Search apps, files and settings:", "Spotlight", "", False)
    If q = "" Then gView = "desktop": RenderAll: Exit Sub
    For n = 1 To gAppCount
        If InStr(1, LCase$(gApps(n).Title), LCase$(q)) > 0 Or InStr(1, LCase$(gApps(n).Id), LCase$(q)) > 0 Then
            gView = "desktop"
            LaunchApp gApps(n).Id
            Exit Sub
        End If
    Next n
    Dim ids() As String, names() As String, types() As String, stamps() As String
    n = FS_Children("root", ids, names, types, stamps)
    For n = 1 To UBound(ids)
        If ids(n) <> "" And InStr(1, LCase$(names(n)), LCase$(q)) > 0 Then
            gView = "desktop"
            If types(n) = "dir" Then FinderOpen FS_PathOf(ids(n)) Else TextEditOpen ids(n)
            Exit Sub
        End If
    Next n
    Notice "Spotlight", "No results for "" & q & ""."
End Sub

Public Sub ControlCenterAction(ByVal action As String)
    Dim t() As String, k As String
    t = Split(action, ":")
    If Arg(t, 1) = "toggle" Then
        ToggleSetting Arg(t, 2)
        RenderAll
    ElseIf Arg(t, 1) = "set" Then
        k = Arg(t, 2)
        If k = "Glass" Then
            SetSetting "Glass", Arg(t, 3)
        Else
            SetSetting k, Arg(t, 3)
        End If
        RenderAll
    End If
End Sub