Attribute VB_Name = "Dock"
Option Explicit

Public Sub RenderDock()
    Dim ids() As String, n As Long
    Dim sz As Single, gap As Single, total As Single
    Dim x As Single, y As Single
    Dim i As Long, wid As String, ds As Single
    ids = Split("finder,launchpad,safari,notes,calculator,terminal,settings,photos,appstore,siri,trash", ",")
    n = UBound(ids) - LBound(ids) + 1
    ds = DockScale()
    sz = 44 * ds
    gap = 9 * ds
    total = n * (sz + gap) + 14 * ds + 16
    x = (CANVAS_W - total) / 2
    y = CANVAS_H - DOCK_H + 8

    AddGlass x, y, total, DOCK_H - 12, 0.22, True
    x = x + 8

    For i = 0 To n - 1
        If ids(i) = "trash" Then x = x + 14 * ds
        DrawIcon ids(i), x, y + 4, sz
        AddClickText SName("dockhit"), x - 2, y + 2, sz + 4, sz + 5, "", 1, TGlass(), "dock:" & ids(i)
        wid = FindWinByApp(ids(i))
        If wid <> "" Then
            If gWins(FindWinIndex(wid)).Minimized Then
                AddDot x + sz / 2 - 2, y + sz + 7, TText3(), 3.5
            Else
                AddDot x + sz / 2 - 2, y + sz + 7, AccentColor(), 3.5
            End If
        End If
        x = x + sz + gap
    Next i
End Sub