Attribute VB_Name = "NotesApp"
Option Explicit

Private gSelNote As String

Public Sub NotesOpen()
    If gSelNote = "" Then gSelNote = "n_1"
    OpenWindow "notes", "Notes", 210, 110, 820, 540, gSelNote
End Sub

Public Sub NotesNew()
    NotesAction "notes:new"
End Sub

Public Sub NotesRender(ByRef w As WinRec)
    Dim y0 As Single, y1 As Single, sx As Single, cx As Single, cw As Single
    Dim ids() As String, names() As String, types() As String, st() As String
    Dim n As Long, i As Long, ry As Single, sel As String
    sel = w.Meta
    If sel = "" Then sel = gSelNote

    y0 = w.Y + 37
    y1 = w.Y + 74
    AddBox SName("ntool"), w.X + 1, y0, w.W - 2, 37, TToolbar(), TToolbar(), 0, False, 0
    AddButton w.X + 10, y0 + 6, 66, 24, "New Note", "notes:new", , , 11
    AddButton w.X + 82, y0 + 6, 56, 24, "Edit", "notes:edit", , , 11
    AddButton w.X + 144, y0 + 6, 56, 24, "Delete", "notes:delete", , , 11
    AddText SName("ntitle"), w.X + 220, y0 + 6, w.W - 240, 24, "Notes", 14, TText(), True, -4108

    sx = w.X + 1
    AddBox SName("nside"), sx, y1, 220, w.Y + w.H - y1 - 1, TSidebar(), TSidebar(), 0, False, 0
    AddText SName("nsh"), sx + 14, y1 + 10, 180, 18, "iCloud / Notes", 10.5, TText3(), True
    n = FS_Children("d_notes", ids, names, types, st)
    For i = 1 To n
        ry = y1 + 36 + (i - 1) * 50
        If ids(i) = sel Then AddBox SName("nsel"), sx + 6, ry, 208, 46, AccentColor(), AccentColor(), 0.7, True, 0.3, 0.1
        AddClickText SName("nitem"), sx + 14, ry + 4, 190, 20, names(i), 12, _
                     IIf(ids(i) = sel, RGB(255, 255, 255), TText()), "notes:select:" & ids(i), True
        AddClickText SName("nprev"), sx + 14, ry + 23, 190, 18, Left$(Replace(FS_Read(ids(i)), vbCrLf, " "), 30), 10, _
                     IIf(ids(i) = sel, RGB(235, 235, 245), TText2()), "notes:select:" & ids(i)
    Next i

    cx = sx + 221
    cw = w.X + w.W - cx - 1
    AddBox SName("ncontent"), cx, y1, cw, w.Y + w.H - y1 - 1, TWindow(), TWindow(), 0, False, 0
    If sel <> "" And FS_Row(sel) > 0 Then
        AddText SName("nhead"), cx + 24, y1 + 18, cw - 48, 26, FS_Name(sel), 18, TText(), True
        AddText SName("ndate"), cx + 24, y1 + 46, cw - 48, 18, st(1), 10, TText3()
        AddSep cx + 24, y1 + 70, cw - 48
        AddText SName("nbody"), cx + 24, y1 + 84, cw - 48, w.Y + w.H - y1 - 100, _
                FS_Read(sel), 12.5, TText(), False, -4131, "Segoe UI", 1
    Else
        AddText SName("nnone"), cx + 30, y1 + 80, cw - 60, 40, "Select or create a note", 13, TText2(), False, -4108
    End If
End Sub

Public Sub NotesAction(ByVal action As String)
    Dim t() As String, id As String, s As String, wid As String
    t = Split(action, ":")
    Select Case Arg(t, 1)
        Case "select"
            id = Arg(t, 2)
            gSelNote = id
            wid = FindWinByApp("notes")
            If wid <> "" Then SetWinMeta wid, id
            RenderAll
        Case "new"
            s = AskText("Note title:", "New Note", "New Note", False)
            If s <> "" Then
                id = FS_Create("d_notes", s, False)
                FS_Write id, ""
                gSelNote = id
                wid = FindWinByApp("notes")
                If wid <> "" Then SetWinMeta wid, id
                SaveWorkbookQuiet
                NotesEdit
            End If
        Case "edit": NotesEdit
        Case "delete"
            If gSelNote <> "" Then
                If MsgBox("Delete this note?", vbQuestion + vbYesNo, "Notes") = vbYes Then
                    FS_Delete gSelNote
                    gSelNote = "n_1"
                    wid = FindWinByApp("notes")
                    If wid <> "" Then SetWinMeta wid, gSelNote
                    SaveWorkbookQuiet
                    RenderAll
                End If
            End If
    End Select
End Sub

Public Sub NotesEdit()
    Dim s As String
    If gSelNote = "" Or FS_Row(gSelNote) = 0 Then Exit Sub
    s = AskText("Edit note content:", FS_Name(gSelNote), FS_Read(gSelNote), True, 220)
    If s <> "" Or Len(FS_Read(gSelNote)) = 0 Then
        FS_Write gSelNote, s
        SaveWorkbookQuiet
        RenderAll
    End If
End Sub

Public Sub NotesRenameSelected(ByVal nm As String)
    If gSelNote <> "" Then FS_Rename gSelNote, nm: SaveWorkbookQuiet: RenderAll
End Sub