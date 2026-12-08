Attribute VB_Name = "AppManager"
Option Explicit

Public Sub Apps_Init()
    gAppCount = 0
    AppAdd "finder", "Finder", "System", "finder", RGB(24, 152, 240), "FinderOpen"
    AppAdd "launchpad", "Launchpad", "System", "launchpad", RGB(180, 180, 188), "LaunchpadToggle"
    AppAdd "safari", "Safari Browser", "Network", "safari", RGB(10, 132, 255), "SafariOpen"
    AppAdd "notes", "Notes", "Productivity", "notes", RGB(255, 214, 56), "NotesOpen"
    AppAdd "calculator", "Calculator", "Productivity", "calculator", RGB(255, 149, 10), "CalculatorOpen"
    AppAdd "terminal", "Terminal", "Developer", "terminal", RGB(40, 40, 46), "TerminalOpen"
    AppAdd "settings", "System Settings", "System", "settings", RGB(142, 142, 148), "SettingsOpen"
    AppAdd "about", "About This Mac", "System", "about", RGB(90, 90, 96), "AboutOpen"
    AppAdd "photos", "Photos", "Creativity", "photos", RGB(255, 45, 138), "PhotosOpen"
    AppAdd "calendar", "Calendar", "Productivity", "calendar", RGB(255, 59, 48), "CalendarOpen"
    AppAdd "music", "Music", "Entertainment", "music", RGB(250, 55, 100), "MusicOpen"
    AppAdd "messages", "Messages", "Communication", "messages", RGB(40, 210, 96), "MessagesOpen"
    AppAdd "appstore", "App Store", "System", "appstore", RGB(18, 132, 250), "AppStoreOpen"
    AppAdd "siri", "Siri AI", "System", "siri", RGB(88, 86, 214), "SiriOpen"
    AppAdd "textedit", "Text Editor", "Productivity", "textedit", RGB(60, 100, 180), "TextEditOpen"
    AppAdd "trash", "Trash", "System", "trash", RGB(190, 196, 206), "TrashOpen"
End Sub

Private Sub AppAdd(ByVal id As String, ByVal title As String, ByVal cat As String, _
                   ByVal icon As String, ByVal accent As Long, ByVal proc As String)
    gAppCount = gAppCount + 1
    gApps(gAppCount).Id = id
    gApps(gAppCount).Title = title
    gApps(gAppCount).Category = cat
    gApps(gAppCount).Icon = icon
    gApps(gAppCount).Accent = accent
    gApps(gAppCount).Proc = proc
End Sub

Public Function AppById(ByVal id As String) As AppRec
    Dim i As Long
    For i = 1 To gAppCount
        If gApps(i).Id = id Then AppById = gApps(i): Exit Function
    Next i
End Function

Public Function AppTitle(ByVal id As String) As String
    AppTitle = AppById(id).Title
    If AppTitle = "" Then AppTitle = id
End Function

Public Function AppIcon(ByVal id As String) As String
    AppIcon = AppById(id).Icon
    If AppIcon = "" Then AppIcon = id
End Function

Public Function AppColor(ByVal id As String) As Long
    AppColor = AppById(id).Accent
    If AppColor = 0 Then AppColor = RGB(150, 150, 158)
End Function

Public Sub LaunchApp(ByVal id As String, Optional ByVal arg As String = "")
    Select Case LCase$(id)
        Case "finder": FinderOpen arg
        Case "trash": TrashOpen
        Case "launchpad": LaunchpadToggle
        Case "safari": SafariOpen
        Case "notes": NotesOpen
        Case "calculator": CalculatorOpen
        Case "terminal": TerminalOpen
        Case "settings": SettingsOpen
        Case "about": AboutOpen
        Case "photos": PhotosOpen
        Case "calendar": CalendarOpen
        Case "music": MusicOpen
        Case "messages": MessagesOpen
        Case "appstore": AppStoreOpen
        Case "siri": SiriOpen
        Case "textedit": TextEditOpen "f_welcome"
        Case Else: MsgBox "Unknown app: " & id, vbExclamation, "CellOS"
    End Select
End Sub

Public Sub ToggleDockApp(ByVal id As String)
    Dim wid As String
    wid = FindWinByApp(id)
    If wid <> "" Then
        If gWins(FindWinIndex(wid)).Minimized Then
            RestoreWindow wid
        ElseIf gActiveWin = wid Then
            MinimizeWindow wid
        Else
            FocusWindow wid
        End If
    Else
        LaunchApp id
    End If
End Sub