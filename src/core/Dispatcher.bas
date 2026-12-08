Attribute VB_Name = "Dispatcher"
Option Explicit

' Central render loop, event dispatcher, keyboard shortcuts and clock.

Public Sub RenderAll()
    Application.ScreenUpdating = False
    ClearUI
    EnsureWallpaper
    RenderWallpaperTint
    If gView <> "launchpad" And GetSetting("ShowDesktopIcons", "1") = "1" Then RenderDesktopIcons
    RenderWindows
    If gView <> "launchpad" Then RenderDock
    Select Case gView
        Case "launchpad": RenderLaunchpad
        Case "spotlight": RenderSpotlight
        Case "controlcenter": RenderControlCenter
        Case "missioncontrol": RenderMissionControl
    End Select
    RenderMenuBar
    If gMenu <> "" Then RenderMenuDropdown
    If gDrag <> "" Then RenderDragHint
    Application.ScreenUpdating = True
End Sub

Public Sub COS_Click()
    On Error GoTo EH
    Dim nm As String, shp As Shape, action As String, alt As String
    nm = CStr(Application.Caller)
    Set shp = DS().Shapes(nm)
    alt = shp.AlternativeText
    If Left$(alt, 4) = "COS|" Then
        action = Mid$(alt, 5)
    Else
        action = ""
    End If
    HandleAction action
    Exit Sub
EH:
    If gBuildMode Then Err.Raise Err.Number, "CellOS.Dispatcher", Err.Description
    MsgBox "CellOS action failed: " & Err.Description, vbExclamation, "CellOS"
End Sub

Public Sub HandleAction(ByVal action As String)
    Dim t() As String
    If action = "" Then Exit Sub
    t = Split(action, ":")

    Select Case LCase$(t(0))
        Case "app": LaunchApp Arg(t, 1)
        Case "launch": LaunchApp Arg(t, 1)
        Case "dock": ToggleDockApp Arg(t, 1)
        Case "desktop": DesktopAction Arg(t, 1)
        Case "over": OverlayAction Arg(t, 1), Arg(t, 2)
        Case "menu": MenuAction Arg(t, 1)
        Case "win": WindowAction action
        Case "finder": FinderAction action
        Case "notes": NotesAction action
        Case "calc": CalculatorAction Arg(t, 1)
        Case "term": TerminalAction Arg(t, 1)
        Case "settings": SettingsAction action
        Case "about": AboutAction Arg(t, 1)
        Case "safari": SafariAction action
        Case "photos": PhotosAction action
        Case "calendar": CalendarAction action
        Case "music": MusicAction action
        Case "messages": MessagesAction action
        Case "appstore": AppStoreAction action
        Case "siri": SiriAction action
        Case "textedit": TextEditAction action
        Case "lp": LaunchpadAction action
        Case "spot": SpotlightAction action
        Case "cc": ControlCenterAction action
        Case "dialog": DialogAction Arg(t, 1), Arg(t, 2)
    End Select
End Sub

Public Function Arg(ByRef t() As String, ByVal i As Long) As String
    If i <= UBound(t) Then Arg = t(i) Else Arg = ""
End Function

Private Sub WindowAction(ByVal action As String)
    Dim t() As String, cmd As String, id As String
    t = Split(action, ":")
    cmd = Arg(t, 1)
    id = Arg(t, 2)
    Select Case cmd
        Case "close": CloseWindow id
        Case "min": MinimizeWindow id
        Case "zoom": ZoomWindow id
        Case "focus": FocusWindow id
        Case "drag"
            FocusWindowNoRender id
            gDrag = id
            gMenu = ""
            RenderAll
        Case "place"
            MoveWindowTo id, CSng(Val(Arg2(action, 2))), CSng(Val(Arg2(action, 3)))
    End Select
End Sub

Private Function Arg2(ByVal action As String, ByVal idx As Long) As String
    Dim t() As String
    t = Split(action, ":")
    Arg2 = Arg(t, idx)
End Function

Public Sub FocusWindowNoRender(ByVal id As String)
    Dim i As Long
    i = FindWinIndex(id)
    If i = 0 Then Exit Sub
    gTopZ = gTopZ + 1
    gWins(i).Z = gTopZ
    gWins(i).Minimized = False
    gActiveWin = id
    gView = "desktop"
End Sub

Private Sub OverlayAction(ByVal cmd As String, ByVal arg1 As String)
    Select Case cmd
        Case "close"
            gView = "desktop"
            gMenu = ""
            RenderAll
        Case "launchpad": LaunchpadToggle
        Case "spotlight": SpotlightToggle
        Case "controlcenter": ControlCenterToggle
        Case "mission": MissionControlToggle
        Case "save"
            gDirty = False
            SaveWorkbookQuiet
            Notice "CellOS", "All changes saved."
        Case "quit": Shutdown
    End Select
End Sub

Private Sub DialogAction(ByVal kind As String, ByVal arg1 As String)
    Dim s As String
    Select Case kind
        Case "rename"
            s = AskText("New name:", "Rename", arg1, False)
            If s <> "" Then
                If arg1 = "finder" Then
                    FinderRenameSelected s
                ElseIf arg1 = "note" Then
                    NotesRenameSelected s
                End If
            End If
    End Select
End Sub

Public Sub Notice(ByVal title As String, ByVal msg As String)
    If gBuildMode Then Exit Sub
    MsgBox msg, vbInformation, title
End Sub

Public Function AskText(ByVal prompt As String, ByVal title As String, _
                        Optional ByVal def As String = "", _
                        Optional ByVal multiline As Boolean = False, _
                        Optional ByVal height As Single = 120) As String
    On Error GoTo EH
    With frmDialog
        .Caption = title
        .lblPrompt.Caption = prompt
        .txtInput.Text = def
        .txtInput.MultiLine = multiline
        .txtInput.ScrollBars = IIf(multiline, 2, 0)
        .Result = ""
        .Show
        AskText = .Result
    End With
    Exit Function
EH:
    AskText = InputBox(prompt, title, def)
End Function

Public Sub SaveWorkbookQuiet()
    On Error Resume Next
    If Not ThisWorkbook.ReadOnly Then ThisWorkbook.Save
    On Error GoTo 0
End Sub

Public Sub StartClock()
    If gTimerOn Then Exit Sub
    gTimerOn = True
    gLastClock = Format$(Now, "hh:mm")
    gNextTick = Now + TimeSerial(0, 0, 10)
    Application.OnTime EarliestTime:=gNextTick, Procedure:="COS_Tick", Schedule:=True
End Sub

Public Sub StopClock()
    If Not gTimerOn Then Exit Sub
    On Error Resume Next
    Application.OnTime EarliestTime:=gNextTick, Procedure:="COS_Tick", Schedule:=False
    On Error GoTo 0
    gTimerOn = False
End Sub

Public Sub COS_ResizeTick()
    If Not gResizeOn Then Exit Sub
    On Error Resume Next
    ' Disable mouse-wheel scrolling by pinning the view to the canvas origin.
    If ActiveWindow.ScrollRow <> 1 Then ActiveWindow.ScrollRow = 1
    If ActiveWindow.ScrollColumn <> 1 Then ActiveWindow.ScrollColumn = 1
    If Abs(ActiveWindow.Width - gLastWinW) > 2 Or Abs(ActiveWindow.Height - gLastWinH) > 2 Then
        gLastWinW = ActiveWindow.Width
        gLastWinH = ActiveWindow.Height
        FitCanvas
        If gBooted Then RenderAll
    End If
    On Error GoTo 0
    gNextResize = Now + (0.5 / 86400)
    Application.OnTime EarliestTime:=gNextResize, Procedure:="COS_ResizeTick", Schedule:=True
End Sub

Public Sub COS_Tick()
    Dim nowClock As String
    nowClock = Format$(Now, "hh:mm")
    If nowClock <> gLastClock Then
        gLastClock = nowClock
        RenderAll
    End If
    gNextTick = Now + TimeSerial(0, 0, 10)
    Application.OnTime EarliestTime:=gNextTick, Procedure:="COS_Tick", Schedule:=True
End Sub

Public Sub SetupKeys()
    Application.OnKey "^{ }", "COS_Spotlight"
    Application.OnKey "{F3}", "COS_MissionControl"
    Application.OnKey "{ESC}", "COS_Escape"
    Application.OnKey "^+m", "COS_MissionControl"
End Sub

Public Sub ClearKeys()
    On Error Resume Next
    Application.OnKey "^{ }", ""
    Application.OnKey "{F3}", ""
    Application.OnKey "{ESC}", ""
    Application.OnKey "^+m", ""
    On Error GoTo 0
End Sub

Public Sub COS_Spotlight()
    SpotlightToggle
End Sub

Public Sub COS_MissionControl()
    MissionControlToggle
End Sub

Public Sub COS_Escape()
    If gDrag <> "" Then
        gDrag = ""
    ElseIf gMenu <> "" Then
        gMenu = ""
    ElseIf gView <> "desktop" Then
        gView = "desktop"
    End If
    RenderAll
End Sub

Public Function ClockText() As String
    If Clock24() Then
        ClockText = Format$(Now, "mmm d ddd hh:mm")
    Else
        ClockText = Format$(Now, "mmm d ddd h:mm AM/PM")
    End If
End Function
