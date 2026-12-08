Attribute VB_Name = "FileSystem"
Option Explicit

' Virtual file system stored on hidden _VFS worksheet.

Private Function VFS() As Worksheet
    Set VFS = ThisWorkbook.Worksheets("_VFS")
End Function

Private Function ColIndex(ByVal header As String) As Long
    Dim ws As Worksheet, c As Long
    Set ws = VFS()
    For c = 1 To 12
        If CStr(ws.Cells(1, c).Value) = header Then ColIndex = c: Exit Function
    Next c
    ColIndex = 0
End Function

Public Sub FS_Init()
    On Error GoTo FSEH
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("_VFS")
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = "_VFS"
        ws.Range("A1").Value = "ID"
        ws.Range("B1").Value = "ParentID"
        ws.Range("C1").Value = "Name"
        ws.Range("D1").Value = "Type"
        ws.Range("E1").Value = "Content"
        ws.Range("F1").Value = "CreatedAt"
        ws.Range("G1").Value = "UpdatedAt"
        ws.Range("H1").Value = "Size"
        ws.Range("A1:H1").Font.Bold = True
    End If
    ws.Visible = xlSheetVeryHidden
    If FS_Row("root") = 0 Then FS_Put "root", "", "", "dir", "", ""
    FS_SeedDir "d_desktop", "root", "Desktop"
    FS_SeedDir "d_documents", "root", "Documents"
    FS_SeedDir "d_downloads", "root", "Downloads"
    FS_SeedDir "d_pictures", "root", "Pictures"
    FS_SeedDir "d_music", "root", "Music"
    FS_SeedDir "d_movies", "root", "Movies"
    FS_SeedDir "d_applications", "root", "Applications"
    FS_SeedDir "d_notes", "root", "Notes"
    FS_SeedDir "trash", "root", "Trash"
    If FS_Row("f_welcome") = 0 Then
        FS_Put "f_welcome", "root", "Welcome to CellOS.txt", "file", _
            "Welcome to CellOS 27 Golden Gate." & vbCrLf & vbCrLf & _
            "A tiny desktop environment running inside Microsoft Excel." & vbCrLf & _
            "Click apps in the Dock below to explore." & vbCrLf & vbCrLf & _
            "Tips:" & vbCrLf & _
            "- Ctrl + Space opens Spotlight" & vbCrLf & _
            "- F3 opens Mission Control" & vbCrLf & _
            "- Type help in Terminal for commands", Now
    End If
    If FS_Row("f_readme") = 0 Then
        FS_Put "f_readme", "d_documents", "README.md", "file", _
            "# CellOS 27" & vbCrLf & "A tiny desktop OS inside Microsoft Excel." & vbCrLf & _
            "Version 27.2 - Golden Gate", Now
    End If
    If FS_Row("n_1") = 0 Then
        FS_Put "n_1", "d_notes", "First Note", "file", _
            "This is your first note." & vbCrLf & "Click Edit to modify the content.", Now
    End If
    Exit Sub
FSEH:
    If gBuildMode Then Err.Raise Err.Number, "FileSystem.FS_Init", Err.Description
End Sub


Private Sub FS_SeedDir(ByVal id As String, ByVal parent As String, ByVal nm As String)
    If FS_Row(id) = 0 Then FS_Put id, parent, nm, "dir", "", ""
End Sub

Private Sub FS_Put(ByVal id As String, ByVal parent As String, ByVal nm As String, _
                   ByVal typ As String, ByVal content As String, ByVal stamp As Variant)
    Dim ws As Worksheet, r As Long
    Set ws = VFS()
    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    If r < 2 Then r = 2
    ws.Cells(r, 1).Value = id
    ws.Cells(r, 2).Value = parent
    ws.Cells(r, 3).Value = nm
    ws.Cells(r, 4).Value = typ
    ws.Cells(r, 5).Value = "'" & content
    ws.Cells(r, 6).Value = Now
    ws.Cells(r, 7).Value = Now
    ws.Cells(r, 8).Value = IIf(typ = "dir", 0, Len(content))
    gDirty = True
End Sub

Public Function FS_Row(ByVal id As String) As Long
    Dim ws As Worksheet, r As Long
    Set ws = VFS()
    r = 2
    Do While Len(CStr(ws.Cells(r, 1).Value)) > 0
        If CStr(ws.Cells(r, 1).Value) = id Then FS_Row = r: Exit Function
        r = r + 1
        If r > 20000 Then Exit Do
    Loop
    FS_Row = 0
End Function

Public Function FS_Name(ByVal id As String) As String
    Dim r As Long
    r = FS_Row(id)
    If r > 0 Then FS_Name = CStr(VFS().Cells(r, 3).Value)
End Function

Public Function FS_Type(ByVal id As String) As String
    Dim r As Long
    r = FS_Row(id)
    If r > 0 Then FS_Type = CStr(VFS().Cells(r, 4).Value)
End Function

Public Function FS_Parent(ByVal id As String) As String
    Dim r As Long
    r = FS_Row(id)
    If r > 0 Then FS_Parent = CStr(VFS().Cells(r, 2).Value)
End Function

Public Function FS_Read(ByVal id As String) As String
    Dim r As Long, s As String
    r = FS_Row(id)
    If r = 0 Then FS_Read = "": Exit Function
    s = CStr(VFS().Cells(r, 5).Value)
    If Left$(s, 1) = "'" Then s = Mid$(s, 2)
    FS_Read = s
End Function

Public Sub FS_Write(ByVal id As String, ByVal content As String)
    Dim r As Long, ws As Worksheet
    r = FS_Row(id)
    If r = 0 Then Exit Sub
    Set ws = VFS()
    ws.Cells(r, 5).Value = "'" & content
    ws.Cells(r, 7).Value = Now
    ws.Cells(r, 8).Value = Len(content)
    gDirty = True
End Sub

Public Function FS_Create(ByVal parentId As String, ByVal nm As String, ByVal isDir As Boolean) As String
    Dim id As String, ws As Worksheet, r As Long
    id = "n" & Format$(Now, "yymmddhhnnss") & CStr(Int(Rnd() * 900) + 100)
    Set ws = VFS()
    r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
    If r < 2 Then r = 2
    ws.Cells(r, 1).Value = id
    ws.Cells(r, 2).Value = parentId
    ws.Cells(r, 3).Value = nm
    ws.Cells(r, 4).Value = IIf(isDir, "dir", "file")
    ws.Cells(r, 5).Value = "'"
    ws.Cells(r, 6).Value = Now
    ws.Cells(r, 7).Value = Now
    ws.Cells(r, 8).Value = 0
    gDirty = True
    FS_Create = id
End Function

Public Sub FS_Delete(ByVal id As String)
    Dim ws As Worksheet, r As Long, i As Long
    Dim childIds(1 To 500) As String, cnt As Long
    If id = "root" Or id = "trash" Then Exit Sub
    Set ws = VFS()
    r = 2
    Do While Len(CStr(ws.Cells(r, 1).Value)) > 0
        If CStr(ws.Cells(r, 2).Value) = id Then
            cnt = cnt + 1
            If cnt <= 500 Then childIds(cnt) = CStr(ws.Cells(r, 1).Value)
        End If
        r = r + 1
    Loop
    For i = 1 To cnt
        FS_Delete childIds(i)
    Next i
    r = FS_Row(id)
    If r > 0 Then ws.Rows(r).Delete
    gDirty = True
End Sub

Public Sub FS_Rename(ByVal id As String, ByVal nm As String)
    Dim r As Long
    r = FS_Row(id)
    If r = 0 Then Exit Sub
    VFS().Cells(r, 3).Value = nm
    VFS().Cells(r, 7).Value = Now
    gDirty = True
End Sub

Public Sub FS_Move(ByVal id As String, ByVal newParent As String)
    Dim r As Long
    r = FS_Row(id)
    If r = 0 Then Exit Sub
    VFS().Cells(r, 2).Value = newParent
    VFS().Cells(r, 7).Value = Now
    gDirty = True
End Sub

Public Function FS_Children(ByVal parentId As String, ByRef ids() As String, _
                            ByRef names() As String, ByRef types() As String, _
                            ByRef stamps() As String) As Long
    Dim ws As Worksheet, r As Long, n As Long
    ReDim ids(1 To 500)
    ReDim names(1 To 500)
    ReDim types(1 To 500)
    ReDim stamps(1 To 500)
    Set ws = VFS()
    r = 2
    Do While Len(CStr(ws.Cells(r, 1).Value)) > 0
        If CStr(ws.Cells(r, 2).Value) = parentId Then
            n = n + 1
            If n <= 500 Then
                ids(n) = CStr(ws.Cells(r, 1).Value)
                names(n) = CStr(ws.Cells(r, 3).Value)
                types(n) = CStr(ws.Cells(r, 4).Value)
                stamps(n) = Format$(CDate(ws.Cells(r, 7).Value), "yyyy-mm-dd hh:mm")
            End If
        End If
        r = r + 1
        If r > 20000 Then Exit Do
    Loop
    ' Folders first, then files, alphabetical.
    Dim i As Long, j As Long, tmp As String
    For i = 1 To n - 1
        For j = i + 1 To n
            If (types(i) = "file" And types(j) = "dir") Or _
               (types(i) = types(j) And LCase$(names(i)) > LCase$(names(j))) Then
                tmp = ids(i): ids(i) = ids(j): ids(j) = tmp
                tmp = names(i): names(i) = names(j): names(j) = tmp
                tmp = types(i): types(i) = types(j): types(j) = tmp
                tmp = stamps(i): stamps(i) = stamps(j): stamps(j) = tmp
            End If
        Next j
    Next i
    FS_Children = n
End Function

Public Function FS_FindChild(ByVal parentId As String, ByVal nm As String) As String
    Dim ids() As String, names() As String, types() As String, stamps() As String
    Dim n As Long, i As Long
    n = FS_Children(parentId, ids, names, types, stamps)
    For i = 1 To n
        If LCase$(names(i)) = LCase$(nm) Then FS_FindChild = ids(i): Exit Function
    Next i
    FS_FindChild = ""
End Function

Public Function FS_PathOf(ByVal id As String) As String
    Dim p As String, cur As String, guard As Long
    cur = id
    Do While cur <> "" And cur <> "root"
        If guard > 40 Then Exit Do
        p = "/" & FS_Name(cur) & p
        cur = FS_Parent(cur)
        guard = guard + 1
    Loop
    If p = "" Then p = "/"
    FS_PathOf = p
End Function

Public Function FS_Resolve(ByVal path As String, Optional ByVal cwd As String = "") As String
    Dim parts() As String, i As Long, cur As String, seg As String
    If path = "/" Or path = "" Then FS_Resolve = "root": Exit Function
    If LCase$(path) = "/trash" Or LCase$(path) = "trash" Then FS_Resolve = "trash": Exit Function
    If Left$(path, 1) = "/" Then
        cur = "root"
    ElseIf path = "~" Or Left$(path, 2) = "~/" Then
        cur = "root"
        If Len(path) > 2 Then path = Mid$(path, 3) Else path = ""
    Else
        cur = cwd
        If cur = "" Then cur = "root"
    End If
    If path = "" Then FS_Resolve = cur: Exit Function
    parts = Split(path, "/")
    For i = LBound(parts) To UBound(parts)
        seg = parts(i)
        If seg <> "" And seg <> "." Then
            If seg = ".." Then
                cur = FS_Parent(cur)
                If cur = "" Then cur = "root"
            Else
                Dim found As String
                found = FS_FindChild(cur, seg)
                If found = "" Then FS_Resolve = "": Exit Function
                cur = found
            End If
        End If
    Next i
    FS_Resolve = cur
End Function