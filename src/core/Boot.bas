Attribute VB_Name = "BootModule"
Option Explicit

Public Sub Boot()
    On Error GoTo EH
    If LCase$(Environ$("CELLOS_BUILD")) = "1" Then gBuildMode = True
    Application.ScreenUpdating = False
    Application.EnableEvents = False

    If gBooted Then
        Application.EnableEvents = True
        Application.ScreenUpdating = True
        Exit Sub
    End If

    ' Remember host state for clean exit.
    gSavedZoom = ActiveWindow.Zoom
    gSavedGrid = ActiveWindow.DisplayGridlines
    gSavedHeadings = ActiveWindow.DisplayHeadings
    gSavedScrollRow = ActiveWindow.ScrollRow
    gSavedScrollCol = ActiveWindow.ScrollColumn
    gSavedFullScreen = Application.DisplayFullScreen
    gSavedStatusBar = Application.DisplayStatusBar
    gSavedFormulaBar = Application.DisplayFormulaBar
    On Error Resume Next
    gSavedWorkbookTabs = ActiveWindow.DisplayWorkbookTabs
    gSavedHScroll = ActiveWindow.DisplayHorizontalScrollBar
    gSavedVScroll = ActiveWindow.DisplayVerticalScrollBar
    gSavedCellColor = ThisWorkbook.Worksheets("Desktop").Cells.Interior.Color
    gSavedCellPattern = ThisWorkbook.Worksheets("Desktop").Cells.Interior.Pattern
    gSavedActiveSheet = ActiveSheet.Name
    gSavedCellAddress = ActiveCell.Address(False, False)
    On Error GoTo 0

    State_Init
    FS_Init
    Settings_Init
    Apps_Init
    EnsureDesktopSheet
    EnsureWallpaper

    With ThisWorkbook.Worksheets("Desktop")
        .Activate
        .Cells.Interior.Color = RGB(18, 26, 48)
    End With
    ApplyKiosk True
    With ActiveWindow
        .DisplayGridlines = False
        .DisplayHeadings = False
        .ScrollRow = 1
        .ScrollColumn = 1
    End With
    FitCanvas
    gLastWinW = ActiveWindow.Width
    gLastWinH = ActiveWindow.Height
    ThisWorkbook.Worksheets("Desktop").Range("A1").Select

    gBooted = True
    SetupKeys
    If Not gBuildMode Then
        StartClock
        StartResizeWatch
    End If
    RenderAll

    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Exit Sub
EH:
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    If gBuildMode Then Err.Raise Err.Number, "CellOS.Boot", Err.Description
    MsgBox "CellOS failed to start: " & Err.Description, vbCritical, "CellOS"
End Sub

Public Sub FitCanvas()
    Dim zw As Double, zh As Double, z As Double
    On Error Resume Next
    zw = ActiveWindow.Width / (CANVAS_W + 8) * 100
    zh = ActiveWindow.Height / (CANVAS_H + 8) * 100
    z = Application.Min(zw, zh)
    If z > 200 Then z = 200
    If z < 20 Then z = 20
    ActiveWindow.Zoom = z
    ActiveWindow.ScrollRow = 1
    ActiveWindow.ScrollColumn = 1
    ' The visible window area in sheet points; used to stretch the wallpaper
    ' so no white/dark cell margins remain around the desktop.
    gWallW = ActiveWindow.Width / (z / 100) + 24
    gWallH = ActiveWindow.Height / (z / 100) + 24
    EnsureWallpaper
    On Error GoTo 0
End Sub

Public Sub StartResizeWatch()
    If gResizeOn Then Exit Sub
    gResizeOn = True
    gLastWinW = ActiveWindow.Width
    gLastWinH = ActiveWindow.Height
    gNextResize = Now + (0.5 / 86400)
    On Error Resume Next
    Application.OnTime EarliestTime:=gNextResize, Procedure:="COS_ResizeTick", Schedule:=True
    On Error GoTo 0
End Sub

Public Sub StopResizeWatch()
    If Not gResizeOn Then Exit Sub
    On Error Resume Next
    Application.OnTime EarliestTime:=gNextResize, Procedure:="COS_ResizeTick", Schedule:=False
    On Error GoTo 0
    gResizeOn = False
End Sub

Public Sub ApplyKiosk(ByVal enabled As Boolean)
    On Error Resume Next
    Application.DisplayFullScreen = enabled
    Application.DisplayStatusBar = Not enabled
    Application.DisplayFormulaBar = Not enabled
    ActiveWindow.DisplayWorkbookTabs = Not enabled
    ActiveWindow.DisplayHorizontalScrollBar = Not enabled
    ActiveWindow.DisplayVerticalScrollBar = Not enabled
    On Error GoTo 0
    gKiosk = enabled
End Sub

Public Sub ToggleKiosk()
    ApplyKiosk Not gKiosk
    RenderAll
End Sub

Public Sub Shutdown()
    On Error Resume Next
    StopClock
    StopResizeWatch
    ClearKeys
    AudioShutdown
    ClearUI

    ' Restore the original Desktop cell background.
    With ThisWorkbook.Worksheets("Desktop")
        If gSavedCellPattern = -4142 Then
            .Cells.Interior.Pattern = xlPatternNone
        Else
            .Cells.Interior.Color = gSavedCellColor
            .Cells.Interior.Pattern = gSavedCellPattern
        End If
    End With

    ' Restore Excel host configuration exactly as it was before CellOS opened.
    Application.DisplayFullScreen = gSavedFullScreen
    Application.DisplayStatusBar = gSavedStatusBar
    Application.DisplayFormulaBar = gSavedFormulaBar
    ActiveWindow.DisplayWorkbookTabs = gSavedWorkbookTabs
    ActiveWindow.DisplayHorizontalScrollBar = gSavedHScroll
    ActiveWindow.DisplayVerticalScrollBar = gSavedVScroll
    ActiveWindow.DisplayGridlines = gSavedGrid
    ActiveWindow.DisplayHeadings = gSavedHeadings
    If gSavedZoom > 0 Then ActiveWindow.Zoom = gSavedZoom
    ActiveWindow.ScrollRow = gSavedScrollRow
    ActiveWindow.ScrollColumn = gSavedScrollCol
    If gSavedActiveSheet <> "" Then
        If gSavedActiveSheet <> ActiveSheet.Name Then ThisWorkbook.Worksheets(gSavedActiveSheet).Activate
        If gSavedCellAddress <> "" Then ThisWorkbook.Worksheets(gSavedActiveSheet).Range(gSavedCellAddress).Select
    End If
    If gDirty And Not gBuildMode Then SaveWorkbookQuiet
    On Error GoTo 0
    gBooted = False
    gKiosk = False
    gView = "desktop"
    gMenu = ""
    gDrag = ""
End Sub

Public Sub Restart()
    Shutdown
    Boot
End Sub

Public Sub ShutdownComputer()
    On Error Resume Next
    Shutdown
    ThisWorkbook.Saved = True
    Application.Quit
    On Error GoTo 0
End Sub

Public Sub SaveAndContinue()
    gDirty = False
    SaveWorkbookQuiet
End Sub