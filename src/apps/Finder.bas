Attribute VB_Name = "Finder"
Option Explicit

Private gBack As String
Private gForward As String
Private gSelected As String

Public Sub FinderOpen(Optional ByVal path As String = "/")
    Dim wid As String
    If path = "" Then path = "/"
    wid = OpenWindow("finder", "Finder", 150, 90, 900, 560, path)
    If wid <> "" Then
        gBack = "": gForward = ""
    End If
End Sub

Public Sub TrashOpen()
    FinderOpen "/Trash"
End Sub

Public Sub FinderRender(ByRef w As WinRec)
    Dim path As String, parentId As String
    Dim y0 As Single, y1 As Single, sx As Single, cx As Single, cw As Single
    Dim ids() As String, names() As String, types() As String, stamps() As String
    Dim n As Long, i As Long, ry As Single
    path = w.Meta
    If path = "" Then path = "/"
    parentId = FS_Resolve(path, "root")
    If parentId = "" Then parentId = "root"

    y0 = w.Y + 37
    y1 = w.Y + 74

    ' Toolbar
    AddBox SName("ftool"), w.X + 1, y0, w.W - 2, 37, TToolbar(), TToolbar(), 0, False, 0
    AddButton w.X + 10, y0 + 6, 30, 24, "<", "finder:back", , , 17
    AddButton w.X + 43, y0 + 6, 30, 24, ">", "finder:forward", , , 17
    AddButton w.X + 78, y0 + 6, 30, 24, "^", "finder:up", , , 14
    AddClickText SName("ftitle"), w.X + 118, y0 + 5, w.W - 360, 27, FileNamePart(path), 14, TText(), "finder:up", True, -4108
    AddBox SName("fsearch"), w.X + w.W - 232, y0 + 6, 130, 24, TField(), TSeparator(), 0, True, 0.6, 0.4
    AddClickText SName("fsearcht"), w.X + w.W - 226, y0 + 7, 120, 22, "Q  Search", 11, TText2(), "finder:search"
    AddButton w.X + w.W - 92, y0 + 6, 26, 24, "+", "finder:newfolder", , , 15
    AddButton w.X + w.W - 60, y0 + 6, 24, 24, "Edit", "finder:rename", , , 12
    AddButton w.X + w.W - 30, y0 + 6, 24, 24, "X", "finder:delete", , , 12

    ' Sidebar
    sx = w.X + 1
    AddBox SName("fside"), sx, y1, 178, w.Y + w.H - y1 - 1, TSidebar(), TSidebar(), 0, False, 0
    AddText SName("fsideh"), sx + 14, y1 + 8, 150, 18, "Favorites", 10.5, TText3(), True
    SidebarItem "airdrop", "AirDrop", sx, y1 + 30, "/"
    SidebarItem "folder", "Recents", sx, y1 + 58, "/Documents"
    SidebarItem "folder", "Applications", sx, y1 + 86, "/Applications"
    SidebarItem "folder", "Desktop", sx, y1 + 114, "/Desktop"
    SidebarItem "folder", "Documents", sx, y1 + 142, "/Documents"
    SidebarItem "folder", "Downloads", sx, y1 + 170, "/Downloads"
    SidebarItem "folder", "Pictures", sx, y1 + 198, "/Pictures"
    AddText SName("fsideh2"), sx + 14, y1 + 232, 150, 18, "Locations", 10.5, TText3(), True
    SidebarItem "disk", "Macintosh HD", sx, y1 + 254, "/"
    SidebarItem "trash", "Trash", sx, y1 + 282, "/Trash"

    ' Content
    cx = sx + 179
    cw = w.X + w.W - cx - 1
    AddBox SName("fcontent"), cx, y1, cw, w.Y + w.H - y1 - 1, TWindow(), TWindow(), 0, False, 0
    n = FS_Children(parentId, ids, names, types, stamps)
    If n = 0 Then
        AddText SName("fempty"), cx + 24, y1 + 40, cw - 48, 60, "This folder is empty", 15, TText2(), False, -4108
    End If
    For i = 1 To n
        If i <= 16 Then
            ry = y1 + 8 + (i - 1) * 29
            If ids(i) = gSelected Then AddBox SName("fsel"), cx + 4, ry, cw - 8, 27, AccentColor(), AccentColor(), 0.72, True, 0.3, 0.1
            DrawIcon IIf(types(i) = "dir", "folder", "file"), cx + 14, ry + 3, 20
            AddClickText SName("fname"), cx + 42, ry + 2, 250, 23, names(i), 12, _
                         IIf(ids(i) = gSelected, RGB(255, 255, 255), TText()), "finder:open:" & ids(i), False, -4131, "Segoe UI"
            AddClickText SName("fdate"), cx + cw - 260, ry + 2, 150, 23, stamps(i), 10.5, TText2(), "finder:open:" & ids(i), False, -4152, "Segoe UI"
            AddClickText SName("fkind"), cx + cw - 100, ry + 2, 80, 23, IIf(types(i) = "dir", "Folder", "Text"), 10.5, TText2(), "finder:open:" & ids(i), False, -4152, "Segoe UI"
        End If
    Next i
    AddClickText SName("fblank"), cx + 4, y1 + 8 + 16 * 29, cw - 8, 200, "", 1, TWindow(), "finder:blank"
End Sub

Private Sub SidebarItem(ByVal icon As String, ByVal label As String, ByVal sx As Single, _
                        ByVal sy As Single, ByVal path As String)
    DrawIcon icon, sx + 12, sy + 2, 18
    AddClickText SName("fsi"), sx + 36, sy, 132, 22, label, 11.5, TText(), "finder:nav:" & path
End Sub

Public Sub FinderAction(ByVal action As String)
    Dim t() As String, id As String, typ As String
    t = Split(action, ":")
    Select Case Arg(t, 1)
        Case "nav"
            FinderNavigate Arg(t, 2)
        Case "up"
            FinderNavigate ParentPath(CurrentFinderPath())
        Case "back"
            If gBack <> "" Then
                gForward = CurrentFinderPath()
                FinderNavigate gBack, True
            End If
        Case "forward"
            If gForward <> "" Then
                gBack = CurrentFinderPath()
                FinderNavigate gForward, True
            End If
        Case "search"
            Dim q As String
            q = AskText("Search file name:", "Finder", "", False)
            If q <> "" Then
                Dim ids() As String, names() As String, types() As String, st() As String
                Dim n As Long, i As Long
                n = FS_Children(FS_Resolve(CurrentFinderPath(), "root"), ids, names, types, st)
                For i = 1 To n
                    If InStr(1, LCase$(names(i)), LCase$(q)) > 0 Then
                        If types(i) = "dir" Then FinderNavigate FS_PathOf(ids(i)) Else TextEditOpen ids(i)
                        Exit Sub
                    End If
                Next i
                Notice "Finder", "No matching items found."
            End If
        Case "newfolder"
            Dim nm As String
            nm = AskText("New folder name:", "Finder", "Untitled Folder", False)
            If nm <> "" Then
                FS_Create FS_Resolve(CurrentFinderPath(), "root"), nm, True
                SaveWorkbookQuiet
                RenderAll
            End If
        Case "open"
            id = Arg(t, 2)
            gSelected = id
            typ = FS_Type(id)
            If typ = "dir" Then
                FinderNavigate FS_PathOf(id)
            Else
                TextEditOpen id
            End If
        Case "rename"
            If gSelected <> "" Then
                Dim nn As String
                nn = AskText("Rename to:", "Finder", FS_Name(gSelected), False)
                If nn <> "" Then FS_Rename gSelected, nn: SaveWorkbookQuiet: RenderAll
            Else
                Notice "Finder", "Please select an item first."
            End If
        Case "delete"
            If gSelected <> "" Then
                If MsgBox("Move "" & FS_Name(gSelected) & "" to Trash?", vbQuestion + vbYesNo, "Finder") = vbYes Then
                    FS_Move gSelected, "trash"
                    gSelected = ""
                    SaveWorkbookQuiet
                    RenderAll
                End If
            Else
                Notice "Finder", "Please select an item first."
            End If
        Case "blank"
            gSelected = ""
    End Select
End Sub

Private Function CurrentFinderPath() As String
    Dim wid As String
    wid = FindWinByApp("finder")
    If wid <> "" Then CurrentFinderPath = GetWinMeta(wid) Else CurrentFinderPath = "/"
End Function

Public Sub FinderNavigate(ByVal path As String, Optional ByVal keepBack As Boolean = False)
    Dim wid As String
    If path = "" Then path = "/"
    wid = FindWinByApp("finder")
    If wid = "" Then FinderOpen path: Exit Sub
    If Not keepBack Then
        gBack = GetWinMeta(wid)
        gForward = ""
    End If
    SetWinMeta wid, path
    gSelected = ""
    RenderAll
End Sub

Public Sub FinderRenameSelected(ByVal nm As String)
    If gSelected <> "" Then FS_Rename gSelected, nm: SaveWorkbookQuiet: RenderAll
End Sub