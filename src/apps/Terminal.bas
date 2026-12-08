Attribute VB_Name = "TerminalApp"
Option Explicit

Private gLines(1 To 120) As String
Private gLineCount As Long

Public Sub TerminalOpen()
    If gLineCount = 0 Then
        AddLine "CellOS Shell [Version 27.2]  Golden Gate"
        AddLine "Host: Microsoft Excel  |  Runtime: VBA"
        AddLine "Type help for available commands."
        AddLine ""
    End If
    OpenWindow "terminal", "cell - -zsh - 80x24", 320, 130, 720, 430
End Sub

Private Sub AddLine(ByVal s As String)
    If gLineCount >= 120 Then
        Dim i As Long
        For i = 1 To 119
            gLines(i) = gLines(i + 1)
        Next i
        gLineCount = 119
    End If
    gLineCount = gLineCount + 1
    gLines(gLineCount) = s
End Sub

Public Sub TerminalRender(ByRef w As WinRec)
    Dim x As Single, y As Single, i As Long, n As Long
    Dim cwd As String, prompt As String
    Dim maxLines As Long
    x = w.X + 10
    y = w.Y + 44
    AddBox SName("tbg"), w.X + 3, w.Y + 38, w.W - 6, w.H - 41, RGB(22, 22, 26), RGB(22, 22, 26), 0, False, 0
    cwd = GetWinMeta(FindWinByApp("terminal"))
    If cwd = "" Then cwd = "/"
    prompt = "cell@macbook-pro " & cwd & " %"
    maxLines = Int((w.H - 70) / 15)
    n = Application.Min(gLineCount, maxLines)
    For i = gLineCount - n + 1 To gLineCount
        AddText SName("tline"), x, y, w.W - 24, 14, gLines(i), 11.5, RGB(230, 232, 238), False, -4131, "Consolas", 1, False
        y = y + 15
    Next i
    AddClickText SName("tinput"), x, y + 2, w.W - 24, 20, prompt & " _", 11.5, RGB(120, 230, 160), "term:input", False, -4131, "Consolas"
    AddClickText SName("tbghit"), w.X + 4, w.Y + 40, w.W - 8, w.H - 44, "", 1, RGB(22, 22, 26), "term:input"
End Sub

Public Sub TerminalAction(ByVal cmd As String)
    If cmd <> "input" Then Exit Sub
    Dim wid As String, cwd As String, q As String
    wid = FindWinByApp("terminal")
    cwd = GetWinMeta(wid)
    If cwd = "" Then cwd = "/"
    q = AskText("cell@macbook-pro " & cwd & " %", "Terminal", "", False)
    If q = "" Then Exit Sub
    AddLine "cell@macbook-pro " & cwd & " % " & q
    RunCommand q, cwd
    If wid <> "" Then SetWinMeta wid, cwd
    RenderAll
End Sub

Private Sub RunCommand(ByVal q As String, ByRef cwd As String)
    Dim parts() As String, cmd As String, a1 As String, a2 As String
    Dim id As String, i As Long
    Dim ids() As String, names() As String, types() As String, st() As String
    Dim n As Long, s As String
    q = Trim$(q)
    If q = "" Then Exit Sub
    parts = Split(q, " ")
    cmd = LCase$(parts(0))
    If UBound(parts) >= 1 Then a1 = parts(1)
    If UBound(parts) >= 2 Then a2 = parts(2)

    Select Case cmd
        Case "help"
            AddLine "Available commands:"
            AddLine "  help                Show help"
            AddLine "  ls [dir]            List files"
            AddLine "  pwd                 Print working directory"
            AddLine "  cd <dir>            Change directory"
            AddLine "  mkdir <name>        Create folder"
            AddLine "  touch <name>        Create file"
            AddLine "  cat <file>          Read text file"
            AddLine "  rm <name>           Remove item"
            AddLine "  open <app>          Launch app"
            AddLine "  clear               Clear screen"
            AddLine "  date                Show date and time"
            AddLine "  whoami              Show current user"
            AddLine "  theme light|dark    Switch appearance"
            AddLine "  neofetch            System information"
        Case "ls"
            id = FS_Resolve(a1, FS_Resolve(cwd, "root"))
            If id = "" Then AddLine "ls: no such directory: " & a1: Exit Sub
            n = FS_Children(id, ids, names, types, st)
            s = ""
            For i = 1 To n
                If ids(i) <> "" Then s = s & names(i) & IIf(types(i) = "dir", "/  ", "  ")
            Next i
            If s = "" Then s = "(empty)"
            AddLine s
        Case "pwd"
            AddLine cwd
        Case "cd"
            If a1 = "" Then a1 = "/"
            id = FS_Resolve(a1, FS_Resolve(cwd, "root"))
            If id = "" Then
                AddLine "cd: no such directory: " & a1
            Else
                cwd = FS_PathOf(id)
            End If
        Case "mkdir"
            If a1 = "" Then AddLine "Usage: mkdir <name>": Exit Sub
            If FS_FindChild(FS_Resolve(cwd, "root"), a1) <> "" Then
                AddLine "mkdir: already exists: " & a1
            Else
                FS_Create FS_Resolve(cwd, "root"), a1, True
                AddLine "Created folder " & a1
                SaveWorkbookQuiet
            End If
        Case "touch"
            If a1 = "" Then AddLine "Usage: touch <name>": Exit Sub
            If FS_FindChild(FS_Resolve(cwd, "root"), a1) = "" Then
                FS_Create FS_Resolve(cwd, "root"), a1, False
                SaveWorkbookQuiet
            End If
            AddLine "Created file " & a1
        Case "cat"
            id = FS_Resolve(a1, FS_Resolve(cwd, "root"))
            If id = "" Then AddLine "cat: no such file: " & a1: Exit Sub
            AddLine Replace(FS_Read(id), vbCrLf, " ")
        Case "rm"
            id = FS_Resolve(a1, FS_Resolve(cwd, "root"))
            If id = "" Or id = "root" Or id = "trash" Then AddLine "rm: cannot remove: " & a1: Exit Sub
            FS_Delete id
            AddLine "Removed " & a1
            SaveWorkbookQuiet
        Case "open"
            Select Case LCase$(a1)
                Case "notes", "Notes": LaunchApp "notes"
                Case "finder", "Finder": FinderOpen cwd
                Case "calc", "calculator", "Calculator": LaunchApp "calculator"
                Case "settings", "Settings": LaunchApp "settings"
                Case "safari": LaunchApp "safari"
                Case "terminal": LaunchApp "terminal"
                Case Else
                    If AppById(LCase$(a1)).Id <> "" Then LaunchApp LCase$(a1) Else AddLine "open: unknown app: " & a1
            End Select
            AddLine "Launching " & a1 & "..."
        Case "clear"
            gLineCount = 0
        Case "date"
            AddLine Format$(Now, "yyyy-mm-dd hh:mm:ss dddd")
        Case "whoami"
            AddLine "cell"
        Case "theme"
            If LCase$(a1) = "dark" Then SetSetting "Appearance", "Dark" Else SetSetting "Appearance", "Light"
            AddLine "Appearance switched."
        Case "echo"
            AddLine Mid$(q, 6)
        Case "neofetch"
            AddLine ""
            AddLine "                    c."
            AddLine "              ,xNMM."
            AddLine "            .OMMMMo"
            AddLine "  OS:      CellOS 27 Golden Gate"
            AddLine "  Host:    " & OS_HOST
            AddLine "  Kernel:  VBA 7.x"
            AddLine "  Uptime:  " & Format$(Now - Date, "hh:mm") & " today"
            AddLine "  Shell:   CellShell 0.3"
            AddLine "  Storage: Hidden Worksheets"
            AddLine "  Desktop: CellUI / Liquid Glass"
            AddLine "  Apps:    " & CStr(gAppCount)
            AddLine ""
        Case Else
            AddLine "command not found: " & cmd & "  (type help for commands)"
    End Select
End Sub