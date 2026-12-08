Attribute VB_Name = "TextEditApp"
Option Explicit

Private gFileId As String

Public Sub TextEditOpen(ByVal fileId As String)
    If fileId = "" Then Exit Sub
    gFileId = fileId
    OpenWindow "textedit", FS_Name(fileId), 330, 140, 620, 460, fileId
End Sub

Public Sub TextEditRender(ByRef w As WinRec)
    Dim y0 As Single, id As String
    id = w.Meta
    If id = "" Then id = gFileId
    y0 = w.Y + 37
    AddBox SName("etool"), w.X + 1, y0, w.W - 2, 36, TToolbar(), TToolbar(), 0, False, 0
    AddText SName("etitle"), w.X + 16, y0 + 5, 300, 24, FS_Name(id), 12.5, TText(), True
    AddButton w.X + w.W - 154, y0 + 5, 68, 25, "Edit", "textedit:edit", AccentColor(), RGB(255, 255, 255), 11
    AddButton w.X + w.W - 80, y0 + 5, 68, 25, "Rename", "textedit:rename", , , 11
    AddBox SName("epage"), w.X + 30, y0 + 54, w.W - 60, w.Y + w.H - y0 - 68, RGB(255, 255, 255), TSeparator(), 0, False, 0.6
    AddText SName("ebody"), w.X + 52, y0 + 70, w.W - 104, w.Y + w.H - y0 - 100, _
            FS_Read(id), 12.5, RGB(35, 35, 40), False, -4131, "Segoe UI", 1
End Sub

Public Sub TextEditAction(ByVal action As String)
    Dim t() As String, id As String, s As String
    t = Split(action, ":")
    id = GetWinMeta(FindWinByApp("textedit"))
    If id = "" Then id = gFileId
    If id = "" Then Exit Sub
    Select Case Arg(t, 1)
        Case "edit"
            s = AskText("Edit " & FS_Name(id) & ":", "Text Editor", FS_Read(id), True, 240)
            If s <> "" Or Len(FS_Read(id)) = 0 Then
                FS_Write id, s
                SaveWorkbookQuiet
                RenderAll
            End If
        Case "rename"
            s = AskText("New name:", "Text Editor", FS_Name(id), False)
            If s <> "" Then
                FS_Rename id, s
                SaveWorkbookQuiet
                RenderAll
            End If
    End Select
End Sub