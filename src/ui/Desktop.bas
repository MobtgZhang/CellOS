Attribute VB_Name = "Desktop"
Option Explicit

Public Sub RenderDesktopIcons()
    Dim x As Single, y As Single, i As Long
    Dim icons() As String, ids() As String, labels() As String
    ReDim icons(1 To 4): ReDim ids(1 To 4): ReDim labels(1 To 4)
    icons(1) = "disk": ids(1) = "disk": labels(1) = "Macintosh HD"
    icons(2) = "folder": ids(2) = "projects": labels(2) = "Projects"
    icons(3) = "file": ids(3) = "welcome": labels(3) = "Welcome to CellOS.txt"
    icons(4) = "trash": ids(4) = "trash": labels(4) = "Trash"

    x = CANVAS_W - 118
    y = 62
    For i = 1 To 4
        DrawIcon icons(i), x + 17, y, 52
        AddClickText SName("deskicon"), x, y - 2, 86, 58, "", 1, RGB(255, 255, 255), "desktop:" & ids(i)
        AddClickText SName("desklabel"), x - 6, y + 54, 98, 34, labels(i), 10.5, TDeskText(), _
                     "desktop:" & ids(i), False, -4108
        AddShadowLabel x - 6, y + 54, 98, 34
        y = y + 90
    Next i
End Sub

Private Sub AddShadowLabel(ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single)
    ' Re-add text with dark offset behind the label for readability on light wallpapers.
    Dim shp As Shape
    Set shp = AddText(SName("deskshadow"), x + 0.6, y + 0.8, w, h, "", 1, RGB(0, 0, 0))
End Sub

Public Sub DesktopAction(ByVal id As String)
    Select Case id
        Case "disk": FinderOpen "/"
        Case "projects": FinderOpen "/Documents"
        Case "welcome"
            If FS_Row("f_welcome") > 0 Then TextEditOpen "f_welcome"
        Case "trash": LaunchApp "trash"
    End Select
End Sub