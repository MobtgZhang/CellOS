Attribute VB_Name = "WindowManager"
Option Explicit

Public Function CenterWindow(ByVal w As Single, ByVal h As Single) As String
    CenterWindow = "P:" & CStr((CANVAS_W - w) / 2) & ":" & CStr((CANVAS_H - h) / 2 - 10)
End Function

Public Function OpenWindow(ByVal appId As String, ByVal title As String, _
                           ByVal x As Single, ByVal y As Single, _
                           ByVal w As Single, ByVal h As Single, _
                           Optional ByVal meta As String = "") As String
    Dim id As String, i As Long
    id = FindWinByApp(appId)
    If id <> "" Then
        i = FindWinIndex(id)
        gWins(i).Visible = True
        gWins(i).Minimized = False
        gWins(i).Title = title
        If meta <> "" Then gWins(i).Meta = meta
        FocusWindow id
        OpenWindow = id
        Exit Function
    End If
    For i = 1 To MAX_WINDOWS
        If gWins(i).Id = "" Then
            gTopZ = gTopZ + 1
            gWins(i).Id = "W" & CStr(i)
            gWins(i).AppId = appId
            gWins(i).Title = title
            gWins(i).X = x
            gWins(i).Y = y
            gWins(i).W = w
            gWins(i).H = h
            gWins(i).Z = gTopZ
            gWins(i).Visible = True
            gWins(i).Minimized = False
            gWins(i).Meta = meta
            gWinCount = gWinCount + 1
            gActiveWin = gWins(i).Id
            gView = "desktop"
            gMenu = ""
            OpenWindow = gWins(i).Id
            RenderAll
            Exit Function
        End If
    Next i
    OpenWindow = ""
End Function

Public Sub CloseWindow(ByVal id As String)
    Dim i As Long
    i = FindWinIndex(id)
    If i = 0 Then Exit Sub
    gWins(i).Id = ""
    gWins(i).AppId = ""
    gWins(i).Visible = False
    gWins(i).Minimized = False
    gWins(i).Meta = ""
    gWinCount = gWinCount - 1
    If gActiveWin = id Then gActiveWin = TopVisibleWindow()
    gMenu = ""
    RenderAll
End Sub

Public Sub MinimizeWindow(ByVal id As String)
    Dim i As Long
    i = FindWinIndex(id)
    If i = 0 Then Exit Sub
    gWins(i).Minimized = True
    If gActiveWin = id Then gActiveWin = TopVisibleWindow()
    gDrag = ""
    RenderAll
End Sub

Public Sub RestoreWindow(ByVal id As String)
    Dim i As Long
    i = FindWinIndex(id)
    If i = 0 Then Exit Sub
    gWins(i).Minimized = False
    FocusWindow id
End Sub

Public Sub FocusWindow(ByVal id As String)
    Dim i As Long
    i = FindWinIndex(id)
    If i = 0 Then Exit Sub
    If gWins(i).Minimized Then gWins(i).Minimized = False
    gTopZ = gTopZ + 1
    gWins(i).Z = gTopZ
    gActiveWin = id
    gView = "desktop"
    gMenu = ""
    RenderAll
End Sub

Public Function TopVisibleWindow() As String
    Dim i As Long, best As Long, z As Long
    z = -1
    For i = 1 To MAX_WINDOWS
        If gWins(i).Id <> "" And Not gWins(i).Minimized Then
            If gWins(i).Z > z Then z = gWins(i).Z: best = i
        End If
    Next i
    If best > 0 Then TopVisibleWindow = gWins(best).Id
End Function

Public Sub ZoomWindow(ByVal id As String)
    Dim i As Long
    i = FindWinIndex(id)
    If i = 0 Then Exit Sub
    If gWins(i).X <= 2 And gWins(i).Y <= MENU_H + 2 Then
        gWins(i).X = 120: gWins(i).Y = 70: gWins(i).W = 900: gWins(i).H = 560
    Else
        gWins(i).X = 2: gWins(i).Y = MENU_H + 2
        gWins(i).W = CANVAS_W - 4: gWins(i).H = CANVAS_H - MENU_H - DOCK_H - 6
    End If
    FocusWindow id
End Sub

Public Sub MoveWindowTo(ByVal id As String, ByVal px As Single, ByVal py As Single)
    Dim i As Long, w As WinRec
    i = FindWinIndex(id)
    If i = 0 Then Exit Sub
    w = gWins(i)
    gWins(i).X = Application.Max(2, Application.Min(px, CANVAS_W - w.W - 2))
    gWins(i).Y = Application.Max(MENU_H + 2, Application.Min(py, CANVAS_H - DOCK_H - w.H - 2))
    gDrag = ""
    FocusWindow id
End Sub

Public Sub RenderWindows()
    Dim order(1 To MAX_WINDOWS) As Long, zs(1 To MAX_WINDOWS) As Long
    Dim i As Long, j As Long, n As Long, idx As Long, tmp As Long, t As Long
    For i = 1 To MAX_WINDOWS
        If gWins(i).Id <> "" And Not gWins(i).Minimized Then
            n = n + 1
            order(n) = i
            zs(n) = gWins(i).Z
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
    For i = 1 To n
        idx = order(i)
        RenderWindowFrame gWins(idx)
        RenderWindowBody gWins(idx)
    Next i
End Sub

Private Sub RenderWindowFrame(ByRef w As WinRec)
    Dim active As Boolean
    Dim bar As Long, title As Long
    active = (w.Id = gActiveWin)
    bar = IIf(active, TToolbar(), ShiftColor(TSidebar(), -6))
    title = IIf(active, TText(), TText3())

    AddGlass w.X, w.Y, w.W, w.H, 0.035, True
    AddBox SName("wbg"), w.X + 1, w.Y + 36, w.W - 2, w.H - 37, TWindow(), TWindow(), 0, False, 0
    AddBox SName("wbar"), w.X + 1, w.Y + 1, w.W - 2, 35, bar, bar, 0, True, 0, 0.035
    AddBox SName("wbarfill"), w.X + 1, w.Y + 24, w.W - 2, 12, bar, bar, 0, False, 0

    ' Focus catcher (behind content).
    AddClickText SName("wfocus"), w.X + 2, w.Y + 37, w.W - 4, w.H - 38, "", 1, TWindow(), "win:focus:" & w.Id

    AddTraffic w.X + 12, w.Y + 12, w.Id
    AddClickText SName("wtitle"), w.X + 66, w.Y + 7, w.W - 132, 23, w.Title, 13, title, _
                 "win:drag:" & w.Id, True, -4108
    AddSep w.X + 1, w.Y + 36, w.W - 2
End Sub

Private Sub RenderWindowBody(ByRef w As WinRec)
    Select Case LCase$(w.AppId)
        Case "finder": FinderRender w
        Case "trash": FinderRender w
        Case "notes": NotesRender w
        Case "calculator": CalculatorRender w
        Case "terminal": TerminalRender w
        Case "settings": SettingsRender w
        Case "about": AboutRender w
        Case "safari": SafariRender w
        Case "photos": PhotosRender w
        Case "calendar": CalendarRender w
        Case "music": MusicRender w
        Case "messages": MessagesRender w
        Case "appstore": AppStoreRender w
        Case "siri": SiriRender w
        Case "textedit": TextEditRender w
    End Select
End Sub

Public Sub FocusAppWindow(ByVal appId As String)
    Dim id As String
    id = FindWinByApp(appId)
    If id <> "" Then FocusWindow id
End Sub