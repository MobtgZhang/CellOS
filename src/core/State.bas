Attribute VB_Name = "State"
Option Explicit

' ============================================================
' CellOS 27 - global state and shared types
' ============================================================

Public Const OS_NAME As String = "CellOS"
Public Const OS_VERSION As String = "27"
Public Const OS_CODENAME As String = "Golden Gate"
Public Const OS_BUILD As String = "27.2 (27D219)"
Public Const OS_HOST As String = "Microsoft Excel"

Public Const CANVAS_W As Single = 1280
Public Const CANVAS_H As Single = 800
Public Const MENU_H As Single = 26
Public Const DOCK_H As Single = 68

Public Const MAX_WINDOWS As Long = 32
Public Const MAX_APPS As Long = 40

Public Type WinRec
    Id As String
    AppId As String
    Title As String
    X As Single
    Y As Single
    W As Single
    H As Single
    Z As Long
    Visible As Boolean
    Minimized As Boolean
    Meta As String
End Type

Public Type AppRec
    Id As String
    Title As String
    Category As String
    Icon As String
    Accent As Long
    Proc As String
End Type

Public gWins(1 To MAX_WINDOWS) As WinRec
Public gWinCount As Long
Public gApps(1 To MAX_APPS) As AppRec
Public gAppCount As Long

Public gActiveWin As String
Public gTopZ As Long
Public gView As String
Public gMenu As String
Public gDrag As String
Public gDirty As Boolean
Public gTimerOn As Boolean
Public gNextTick As Double
Public gLastClock As String
Public gDialogResult As String
Public gSeq As Long
Public gBooted As Boolean
Public gBuildMode As Boolean
Public gSavedZoom As Double
Public gSavedGrid As Boolean
Public gSavedHeadings As Boolean
Public gSavedScrollRow As Long
Public gSavedScrollCol As Long
Public gSavedFullScreen As Boolean
Public gSavedStatusBar As Boolean
Public gSavedFormulaBar As Boolean
Public gSavedWorkbookTabs As Boolean
Public gSavedHScroll As Boolean
Public gSavedVScroll As Boolean
Public gKiosk As Boolean
Public gSavedCellColor As Long
Public gSavedCellPattern As Long
Public gSavedActiveSheet As String
Public gSavedCellAddress As String
Public gResizeOn As Boolean
Public gNextResize As Double
Public gLastWinW As Double
Public gLastWinH As Double
Public gWallW As Single
Public gWallH As Single

Public Sub State_Init()
    gView = "desktop"
    gMenu = ""
    gDrag = ""
    gActiveWin = ""
    gTopZ = 0
    gWinCount = 0
    gAppCount = 0
    gDirty = False
    gBooted = False
    gSeq = 0
End Sub

Public Sub SetBuildMode(ByVal v As Boolean)
    gBuildMode = v
End Sub

Public Sub Trace(ByVal s As String)
    If Not gBuildMode Then Exit Sub
    On Error Resume Next
    Dim f As Long
    f = FreeFile
    Open Environ$("TEMP") & "\cellos_trace.txt" For Append As #f
    Print #f, Format$(Now, "hh:mm:ss") & " " & s
    Close #f
    On Error GoTo 0
End Sub

Public Function NextSeq() As Long
    gSeq = gSeq + 1
    NextSeq = gSeq
End Function

Public Function MacroTag() As String
    MacroTag = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!"
End Function

Public Function FindWinIndex(ByVal id As String) As Long
    Dim i As Long
    For i = 1 To gWinCount
        If gWins(i).Id = id Then FindWinIndex = i: Exit Function
    Next i
    FindWinIndex = 0
End Function

Public Function FindWinByApp(ByVal appId As String) As String
    Dim i As Long
    For i = 1 To gWinCount
        If gWins(i).AppId = appId Then FindWinByApp = gWins(i).Id: Exit Function
    Next i
    FindWinByApp = ""
End Function

Public Function GetWin(ByVal id As String) As WinRec
    Dim i As Long
    i = FindWinIndex(id)
    If i > 0 Then GetWin = gWins(i)
End Function

Public Sub SetWinMeta(ByVal id As String, ByVal meta As String)
    Dim i As Long
    i = FindWinIndex(id)
    If i > 0 Then
        gWins(i).Meta = meta
        gDirty = True
    End If
End Sub

Public Function GetWinMeta(ByVal id As String) As String
    Dim i As Long
    i = FindWinIndex(id)
    If i > 0 Then GetWinMeta = gWins(i).Meta
End Function

Public Function FileNamePart(ByVal path As String) As String
    Dim p As Long
    p = InStrRev(path, "/")
    If p > 0 Then
        FileNamePart = Mid$(path, p + 1)
    Else
        FileNamePart = path
    End If
    If FileNamePart = "" Then FileNamePart = "Macintosh HD"
End Function

Public Function ParentPath(ByVal path As String) As String
    Dim p As Long
    p = InStrRev(path, "/")
    If p > 0 Then ParentPath = Left$(path, p - 1) Else ParentPath = ""
End Function

Public Function JoinPath(ByVal a As String, ByVal b As String) As String
    If a = "" Or a = "/" Then
        JoinPath = b
    Else
        JoinPath = a & "/" & b
    End If
End Function

Public Function Pad2(ByVal n As Long) As String
    Pad2 = Right$("0" & CStr(n), 2)
End Function