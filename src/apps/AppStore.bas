Attribute VB_Name = "AppStoreApp"
Option Explicit

Public Sub AppStoreOpen()
    OpenWindow "appstore", "App Store", 250, 90, 820, 560
End Sub

Public Sub AppStoreRender(ByRef w As WinRec)
    Dim y0 As Single, i As Long, x As Single, y As Single, sy As Single
    Dim ids() As String, cat As String
    y0 = w.Y + 37
    AddBox SName("atool"), w.X + 1, y0, w.W - 2, 42, TToolbar(), TToolbar(), 0, False, 0
    AddText SName("atitle"), w.X + 18, y0 + 8, 300, 26, "App Store", 16, TText(), True
    AddBox SName("asearch"), w.X + w.W - 240, y0 + 7, 200, 26, TField(), TSeparator(), 0, True, 0.6, 0.4
    AddClickText SName("asearcht"), w.X + w.W - 234, y0 + 8, 190, 24, "Q  App name", 11, TText2(), "appstore:search"

    y = y0 + 54
    AddText SName("afeat"), w.X + 20, y, 400, 24, "Featured This Week", 16, TText(), True
    AddGlass w.X + 20, y + 30, w.W - 40, 110, 0.04, False
    DrawIcon "about", w.X + 36, y + 42, 80
    AddText SName("afname"), w.X + 130, y + 46, 400, 26, "CellOS 27 Golden Gate", 17, TText(), True
    AddText SName("afdesc"), w.X + 130, y + 74, w.W - 190, 50, "A tiny desktop inside Excel. Open it, explore it, write your own apps.", 12, TText2(), False, -4131, "Segoe UI", 1

    y = y + 156
    AddText SName("alist"), w.X + 20, y, 400, 24, "Installed Apps", 16, TText(), True
    ids = Split("finder,notes,calculator,terminal,safari,photos,calendar,music,messages,siri,settings,about", ",")
    For i = 0 To UBound(ids)
        If i <= 11 Then
            sy = y + 34 + (i \ 3) * 66
            x = w.X + 20 + (i Mod 3) * ((w.W - 60) / 3)
            DrawIcon ids(i), x, sy, 44
            AddClickText SName("aname"), x + 52, sy + 2, (w.W - 60) / 3 - 60, 22, AppTitle(ids(i)), 11.5, TText(), "appstore:open:" & ids(i), True
            AddText SName("acat"), x + 52, sy + 24, 100, 18, AppById(ids(i)).Category, 10, TText2()
            AddButton x + 52, sy + 42, 70, 20, "Open", "appstore:open:" & ids(i), AccentColor(), RGB(255, 255, 255), 10
        End If
    Next i
End Sub

Public Sub AppStoreAction(ByVal action As String)
    Dim t() As String, q As String, i As Long
    t = Split(action, ":")
    Select Case Arg(t, 1)
        Case "open": LaunchApp Arg(t, 2)
        Case "search"
            q = AskText("Search apps:", "App Store", "", False)
            If q <> "" Then
                For i = 1 To gAppCount
                    If InStr(1, LCase$(gApps(i).Title), LCase$(q)) > 0 Then LaunchApp gApps(i).Id: Exit Sub
                Next i
                Notice "App Store", "App not found: " & q
            End If
    End Select
End Sub