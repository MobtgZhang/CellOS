Attribute VB_Name = "PhotosApp"
Option Explicit

Private gPhoto As Long

Public Sub PhotosOpen()
    OpenWindow "photos", "Photos", 240, 100, 760, 520
End Sub

Public Sub PhotosRender(ByRef w As WinRec)
    Dim y0 As Single, i As Long, cols As Long, sz As Single
    Dim x As Single, y As Single, c() As Long
    ReDim c(1 To 12)
    For i = 1 To 12
        c(i) = RGB(30 + (i * 37) Mod 200, 60 + (i * 53) Mod 180, 90 + (i * 71) Mod 160)
    Next i
    y0 = w.Y + 37
    AddBox SName("ptool"), w.X + 1, y0, w.W - 2, 36, TToolbar(), TToolbar(), 0, False, 0
    AddText SName("ptitle"), w.X + 16, y0 + 5, 200, 26, "Photos", 14, TText(), True
    AddButton w.X + w.W - 100, y0 + 5, 80, 26, "All Photos", "photos:all", , , 11

    cols = 4
    sz = (w.W - 60) / cols - 10
    For i = 1 To 12
        x = w.X + 20 + ((i - 1) Mod cols) * (sz + 10)
        y = y0 + 52 + ((i - 1) \ cols) * (sz + 10)
        AddBox SName("ptile"), x, y, sz, sz, c(i), ShiftColor(c(i), -30), 0, True, 0.5, 0.06
        AddOval SName("psun"), x + sz * 0.55, y + sz * 0.12, sz * 0.2, sz * 0.2, RGB(255, 226, 150), RGB(255, 226, 150), 0.2, 0.5
        AddBox SName("phill"), x, y + sz * 0.55, sz, sz * 0.45, MixColor(c(i), RGB(255, 255, 255), 0.18), MixColor(c(i), RGB(255, 255, 255), 0.18), 0, False, 0
        AddClickText SName("phit"), x, y, sz, sz, "", 1, c(i), "photos:open:" & CStr(i)
    Next i
    If gPhoto > 0 Then
        AddGlass w.X + w.W - 190, y0 + 48, 170, 130, 0.05, True
        AddBox SName("pbig"), w.X + w.W - 180, y0 + 58, 150, 96, c(gPhoto), ShiftColor(c(gPhoto), -30), 0, True, 0.5, 0.05
        AddText SName("pnum"), w.X + w.W - 180, y0 + 156, 150, 18, "Photo " & gPhoto, 10.5, RGB(255, 255, 255), False, -4108
        AddClickText SName("pclose"), w.X + w.W - 36, y0 + 50, 20, 20, "x", 12, TText(), "photos:close", False, -4108
    End If
End Sub

Public Sub PhotosAction(ByVal action As String)
    Dim t() As String
    t = Split(action, ":")
    Select Case Arg(t, 1)
        Case "open": gPhoto = CLng(Val(Arg(t, 2))): RenderAll
        Case "close": gPhoto = 0: RenderAll
        Case "all": gPhoto = 0: RenderAll
    End Select
End Sub