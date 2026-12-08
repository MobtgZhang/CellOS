Attribute VB_Name = "MenuBar"
Option Explicit

Public Sub RenderMenuBar()
    Dim x As Single, appName As String
    AddBox SName("menubar"), 0, 0, CANVAS_W, MENU_H, TGlass(), TGlass(), GlassTransparency(), False, 0

    AddClickText SName("apple"), 11, 2, 22, MENU_H - 4, "o", 15, TMenuText(), "menu:apple", False, -4108, "Segoe UI Symbol"
    If gActiveWin <> "" Then
        If FindWinIndex(gActiveWin) > 0 Then
            appName = AppTitle(gWins(FindWinIndex(gActiveWin)).AppId)
        Else
            appName = "Finder"
        End If
    Else
        appName = "Finder"
    End If
    AddClickText SName("appname"), 36, 3, 92, MENU_H - 6, appName, 12.5, TMenuText(), "menu:apple", True

    x = 132
    AddMenuItem "File", x, "menu:file": x = x + 42
    AddMenuItem "Edit", x, "menu:edit": x = x + 42
    AddMenuItem "View", x, "menu:view": x = x + 42
    AddMenuItem "Go", x, "menu:go": x = x + 42
    AddMenuItem "Window", x, "menu:window": x = x + 42
    AddMenuItem "Help", x, "menu:help": x = x + 42

    ' Right status items.
    AddClickText SName("wifi"), CANVAS_W - 228, 3, 22, MENU_H - 6, "W", 12, TMenuText(), "over:controlcenter", False, -4108, "Segoe UI Symbol"
    AddClickText SName("battery"), CANVAS_W - 200, 3, 34, MENU_H - 6, "BATBAT", 10, TMenuText(), "over:controlcenter", False, -4108, "Segoe UI Symbol"
    AddClickText SName("cc"), CANVAS_W - 160, 3, 24, MENU_H - 6, "C", 13, TMenuText(), "over:controlcenter", False, -4108, "Segoe UI Symbol"
    AddClickText SName("spot"), CANVAS_W - 126, 3, 24, MENU_H - 6, "Q", 15, TMenuText(), "over:spotlight", False, -4108, "Segoe UI Symbol"
    AddClickText SName("clock"), CANVAS_W - 98, 3, 94, MENU_H - 6, ClockText(), 11.5, TMenuText(), "over:controlcenter", False, -4152
End Sub

Private Sub AddMenuItem(ByVal label As String, ByVal x As Single, ByVal action As String)
    AddClickText SName("menu"), x, 3, 42, MENU_H - 6, label, 12.5, TMenuText(), action, False, -4108
End Sub

Public Sub RenderMenuDropdown()
    Dim x As Single, w As Single, labels() As String, acts() As String
    Dim n As Long, i As Long, h As Single
    Select Case gMenu
        Case "apple"
            x = 8: w = 228
            ReDim labels(1 To 9): ReDim acts(1 To 9)
            labels(1) = "About This Mac": acts(1) = "menu:about"
            labels(2) = "System Settings...": acts(2) = "menu:settings"
            labels(3) = "App Store...": acts(3) = "menu:appstore"
            labels(4) = "-": acts(4) = ""
            labels(5) = "Recent Items": acts(5) = "menu:recent"
            labels(6) = "-": acts(6) = ""
            labels(7) = "Lock Screen": acts(7) = "menu:lock"
            labels(8) = "Quit CellOS...": acts(8) = "menu:quit"
            labels(9) = "Shut Down...": acts(9) = "menu:shutdown"
            n = 9
        Case "file"
            x = 126: w = 220
            ReDim labels(1 To 5): ReDim acts(1 To 5)
            labels(1) = "New Finder Window": acts(1) = "menu:newfinder"
            labels(2) = "New Note": acts(2) = "menu:newnote"
            labels(3) = "-": acts(3) = ""
            labels(4) = "Save All": acts(4) = "over:save"
            labels(5) = "Close Window": acts(5) = "menu:closewin"
            n = 5
        Case "edit"
            x = 168: w = 200
            ReDim labels(1 To 4): ReDim acts(1 To 4)
            labels(1) = "Undo": acts(1) = "menu:none"
            labels(2) = "Copy": acts(2) = "menu:none"
            labels(3) = "Paste": acts(3) = "menu:none"
            labels(4) = "Select All": acts(4) = "menu:none"
            n = 4
        Case "view"
            x = 210: w = 200
            ReDim labels(1 To 4): ReDim acts(1 To 4)
            labels(1) = "Switch Appearance": acts(1) = "menu:theme"
            labels(2) = "Mission Control": acts(2) = "over:mission"
            labels(3) = "Launchpad": acts(3) = "over:launchpad"
            labels(4) = "Toggle Full Screen": acts(4) = "menu:fullscreen"
            n = 4
        Case "go"
            x = 252: w = 210
            ReDim labels(1 To 5): ReDim acts(1 To 5)
            labels(1) = "Favorites": acts(1) = "menu:home"
            labels(2) = "Documents": acts(2) = "menu:documents"
            labels(3) = "Downloads": acts(3) = "menu:downloads"
            labels(4) = "Applications": acts(4) = "menu:applications"
            labels(5) = "Trash": acts(5) = "menu:trash"
            n = 5
        Case "window"
            x = 294: w = 230
            n = MenuWindowItems(labels, acts)
        Case "help"
            x = 336: w = 220
            ReDim labels(1 To 3): ReDim acts(1 To 3)
            labels(1) = "CellOS Help": acts(1) = "menu:helpme"
            labels(2) = "Keyboard Shortcuts": acts(2) = "menu:keys"
            labels(3) = "About CellOS": acts(3) = "menu:about"
            n = 3
        Case Else
            Exit Sub
    End Select
    h = n * 25 + 10
    AddGlass x, MENU_H + 2, w, h, 0.045, True
    For i = 1 To n
        If labels(i) = "-" Then
            AddSep x + 12, MENU_H + 2 + i * 25 - 8, w - 24
        Else
            AddClickText SName("mi"), x + 14, MENU_H + 2 + (i - 1) * 25 + 3, w - 28, 20, _
                         labels(i), 12.5, TText(), acts(i), False, -4131
        End If
    Next i
End Sub

Private Function MenuWindowItems(ByRef labels() As String, ByRef acts() As String) As Long
    Dim i As Long, n As Long
    ReDim labels(1 To MAX_WINDOWS + 3)
    ReDim acts(1 To MAX_WINDOWS + 3)
    n = 1
    labels(1) = "Minimize": acts(1) = "menu:minwin": n = 2
    labels(2) = "Zoom": acts(2) = "menu:zoomwin": n = 3
    labels(3) = "-": acts(3) = ""
    For i = 1 To MAX_WINDOWS
        If gWins(i).Id <> "" Then
            n = n + 1
            labels(n) = gWins(i).Title
            acts(n) = "menu:focuswin:" & gWins(i).Id
        End If
    Next i
    MenuWindowItems = n
End Function

Public Sub MenuAction(ByVal cmd As String)
    Dim parts() As String
    parts = Split(cmd, "-")
    Select Case cmd
        Case "apple", "file", "edit", "view", "go", "window", "help"
            gMenu = cmd
            RenderAll
            Exit Sub
    End Select
    gMenu = ""
    Select Case parts(0)
        Case "about": AboutOpen
        Case "settings": SettingsOpen
        Case "appstore": LaunchApp "appstore"
        Case "quit": Shutdown
        Case "shutdown": ShutdownComputer
        Case "fullscreen": ToggleKiosk
        Case "newfinder": FinderOpen "/"
        Case "newnote": NotesNew
        Case "closewin": If gActiveWin <> "" Then CloseWindow gActiveWin
        Case "minwin": If gActiveWin <> "" Then MinimizeWindow gActiveWin
        Case "zoomwin": If gActiveWin <> "" Then ZoomWindow gActiveWin
        Case "theme"
            If GetSetting("Appearance", "Light") = "Light" Then SetSetting "Appearance", "Dark" Else SetSetting "Appearance", "Light"
            RenderAll
        Case "home": FinderOpen "/"
        Case "documents": FinderOpen "/Documents"
        Case "downloads": FinderOpen "/Downloads"
        Case "applications": FinderOpen "/Applications"
        Case "trash": LaunchApp "trash"
        Case "helpme"
            Notice "CellOS Help", "Click apps in the Dock below." & vbCrLf & "Ctrl + Space: Spotlight" & vbCrLf & "F3: Mission Control" & vbCrLf & "Click a window title, then click the desktop to move it."
        Case "keys"
            Notice "Keyboard Shortcuts", "Ctrl + Space  Spotlight" & vbCrLf & "F3  Mission Control" & vbCrLf & "Esc  Close menus or overlays"
        Case "recent", "lock", "none"
        Case Else
            If Left$(cmd, 9) = "focuswin:" Then FocusWindow Mid$(cmd, 10)
    End Select
    If gMenu <> "" Then RenderAll
End Sub