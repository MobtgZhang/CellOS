Attribute VB_Name = "AboutMac"
Option Explicit

Public Sub AboutOpen()
    OpenWindow "about", "About This Mac", 380, 150, 540, 430
End Sub

Public Sub AboutRender(ByRef w As WinRec)
    Dim y0 As Single
    y0 = w.Y + 44
    DrawIcon "about", w.X + 28, y0 + 10, 74
    AddText SName("aboutname"), w.X + 118, y0 + 12, 380, 30, "macOS 27", 25, TText(), True
    AddText SName("aboutcode"), w.X + 118, y0 + 44, 380, 22, "Golden Gate", 14, TText2()
    AddText SName("aboutver"), w.X + 118, y0 + 68, 380, 18, "Version 27.2 (Build 27D219)", 11, TText2()
    AddSep w.X + 28, y0 + 104, w.W - 56

    AddText SName("aboutspec"), w.X + 36, y0 + 120, w.W - 72, 150, _
            "Chip:        Apple M5 Pro (simulated)" & vbCrLf & _
            "Memory:    36 GB Unified" & vbCrLf & _
            "Startup:   Macintosh HD" & vbCrLf & _
            "Serial:    C0ELL0S0001" & vbCrLf & _
            "Runtime:   Microsoft Excel " & Application.Version & " / VBA", _
            12, TText(), False, -4131, "Consolas", 1
    AddSep w.X + 28, y0 + 276, w.W - 56
    AddButton w.X + 28, y0 + 292, 200, 32, "More Info...", "about:more", , , 12
    AddButton w.X + 244, y0 + 292, 200, 32, "Software Update...", "about:update", , , 12
    AddText SName("aboutfoot"), w.X + 28, y0 + 336, w.W - 56, 30, _
            "Think outside the cell.", 11, TText2(), False, -4108
End Sub

Public Sub AboutAction(ByVal cmd As String)
    Select Case cmd
        Case "more"
            Notice "More Info", "CellOS is a desktop environment simulator inside Excel." & vbCrLf & _
                   "It is not a real OS and does not access the real file system."
        Case "update"
            Notice "Software Update", "Your CellOS is up to date: 27.2 Golden Gate."
    End Select
End Sub