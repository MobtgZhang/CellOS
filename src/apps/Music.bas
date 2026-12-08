Attribute VB_Name = "MusicApp"
Option Explicit

Public Sub MusicOpen()
    OpenWindow "music", "Music", 260, 110, 780, 520
End Sub

Public Sub MusicRender(ByRef w As WinRec)
    Dim y0 As Single, y1 As Single, sx As Single, cx As Single, cw As Single
    Dim i As Long, ry As Single, x As Single, y As Single, c As Long
    Dim playing As Boolean, plabel As String
    Dim pos As Double, ln As Double, frac As Single
    Dim px As Single, pw As Single, bx As Single, py As Single

    y0 = w.Y + 37
    AddBox SName("mtool"), w.X + 1, y0, w.W - 2, 37, TToolbar(), TToolbar(), 0, False, 0
    AddText SName("mtitle"), w.X + 16, y0 + 5, 300, 26, "Music", 14, TText(), True
    sx = w.X + 1
    y1 = y0 + 37

    ' Library sidebar with selectable tracks.
    AddBox SName("mside"), sx, y1, 170, w.Y + w.H - y1 - 78, TSidebar(), TSidebar(), 0, False, 0
    AddText SName("msh"), sx + 14, y1 + 10, 140, 20, "Library", 11, TText3(), True
    For i = 1 To 4
        ry = y1 + 40 + (i - 1) * 36
        If i = AudioTrackIndex() Then
            AddBox SName("msel"), sx + 8, ry, 154, 30, AccentColor(), AccentColor(), 0.72, True, 0.3, 0.1
        End If
        AddClickText SName("mtrk"), sx + 18, ry + 4, 140, 22, AudioTrackNameAt(i), 11.5, _
                     IIf(i = AudioTrackIndex(), RGB(255, 255, 255), TText()), "music:track:" & CStr(i), i = AudioTrackIndex()
    Next i

    ' Cover art and now playing info.
    cx = sx + 171
    cw = w.X + w.W - cx - 1
    AddBox SName("mcontent"), cx, y1, cw, w.Y + w.H - y1 - 78, TWindow(), TWindow(), 0, False, 0
    c = RGB(40 + AudioTrackIndex() * 38, 90 + (AudioTrackIndex() * 47) Mod 120, 140 + (AudioTrackIndex() * 61) Mod 100)
    x = cx + (cw - 190) / 2
    y = y1 + 24
    AddBox SName("mcover"), x, y, 190, 190, c, ShiftColor(c, -30), 0, True, 0.5, 0.03
    AddOval SName("mvinyl"), x + 55, y + 55, 80, 80, RGB(28, 28, 32), RGB(18, 18, 22), 0, 0
    AddOval SName("mvinyl2"), x + 88, y + 88, 14, 14, RGB(240, 240, 245), RGB(240, 240, 245), 0, 0
    AddText SName("mcovt"), cx + 20, y + 222, cw - 40, 26, AudioTrackName(), 17, TText(), True, -4108
    AddText SName("mcovs"), cx + 20, y + 252, cw - 40, 20, "CellOS 27  -  Generated loop", 10.5, TText2(), False, -4108

    ' Player bar.
    py = w.Y + w.H - 76
    AddBox SName("mplayer"), w.X + 1, py, w.W - 2, 75, TToolbar(), TSeparator(), 0, False, 0
    playing = AudioIsPlaying()
    If playing Then plabel = "||" Else plabel = ">"
    AddText SName("mnow"), w.X + 16, py + 6, 120, 16, "NOW PLAYING", 9, TText3(), True
    AddText SName("mtrack"), w.X + 16, py + 24, 230, 22, AudioTrackName(), 12.5, TText(), True
    If playing Then
        AddText SName("mstatus"), w.X + 16, py + 48, 230, 16, "Playing", 10, TAccent()
    Else
        AddText SName("mstatus"), w.X + 16, py + 48, 230, 16, "Paused / Stopped", 10, TText2()
    End If

    pos = AudioPosition()
    ln = AudioLength()
    If ln > 0 Then frac = CSng(pos / ln) Else frac = 0
    If frac < 0 Then frac = 0
    If frac > 1 Then frac = 1
    px = w.X + 260
    pw = w.W - 280
    AddBox SName("mprog"), px, py + 30, pw, 10, TField(), TSeparator(), 0, True, 0.4, 0.5
    If pw * frac > 1 Then AddBox SName("mprogfill"), px, py + 30, pw * frac, 10, AccentColor(), AccentColor(), 0, True, 0.4, 0.5

    bx = w.X + 260
    AddButton bx, py + 50, 50, 20, "|<", "music:prev", , , 10
    AddButton bx + 58, py + 46, 62, 28, plabel, "music:play", AccentColor(), RGB(255, 255, 255), 12
    AddButton bx + 126, py + 50, 50, 20, ">|", "music:next", , , 10
    AddButton bx + 184, py + 50, 50, 20, "[]", "music:stop", , , 10
    AddButton bx + 242, py + 50, 44, 20, "V-", "music:vol:-", , , 10
    AddText SName("mvol"), bx + 290, py + 50, 40, 20, CStr(AudioVolume()) & "%", 10, TText(), False, -4108
    AddButton bx + 334, py + 50, 44, 20, "V+", "music:vol:+", , , 10
End Sub

Public Sub MusicAction(ByVal action As String)
    Dim t() As String, cmd As String, v As String
    t = Split(action, ":")
    cmd = LCase$(Arg(t, 1))
    v = Arg(t, 2)
    Select Case cmd
        Case "play": AudioTogglePlay
        Case "pause": AudioPause
        Case "stop": AudioStop
        Case "next": AudioNext
        Case "prev": AudioPrev
        Case "track": AudioPlayIdx CLng(Val(v))
        Case "vol"
            If v = "+" Then
                AudioVolumeDelta 10
            Else
                AudioVolumeDelta -10
            End If
    End Select
    RenderAll
End Sub
