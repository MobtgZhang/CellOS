Attribute VB_Name = "CalendarApp"
Option Explicit

Private gSelDay As Long

Public Sub CalendarOpen()
    gSelDay = Day(Date)
    OpenWindow "calendar", "Calendar", 300, 90, 760, 540
End Sub

Public Sub CalendarRender(ByRef w As WinRec)
    Dim y0 As Single, x As Single, y As Single, cw As Single, ch As Single
    Dim firstDow As Long, days As Long, i As Long, d As Long, col As Long, row As Long
    Dim key As String, ev As String
    y0 = w.Y + 37
    AddBox SName("ctool"), w.X + 1, y0, w.W - 2, 48, TToolbar(), TToolbar(), 0, False, 0
    AddText SName("ctitle"), w.X + 18, y0 + 8, 300, 30, Format$(Date, "yyyy, mmmm"), 17, TText(), True
    AddButton w.X + w.W - 190, y0 + 10, 80, 26, "Today", "calendar:today", , , 11
    AddButton w.X + w.W - 100, y0 + 10, 80, 26, "Add Event", "calendar:add", , , 11

    x = w.X + 20
    y = y0 + 62
    cw = (w.W - 40) / 7
    ch = 48
    Dim hdr() As String
    hdr = Split("Sun,Mon,Tue,Wed,Thu,Fri,Sat", ",")
    For i = 0 To 6
        AddText SName("chdr"), x + i * cw, y, cw, 22, hdr(i), 11, TText2(), False, -4108
    Next i
    y = y + 26
    firstDow = WeekDay(DateSerial(Year(Date), Month(Date), 1), vbSunday) - 1
    days = Day(DateSerial(Year(Date), Month(Date) + 1, 0))
    For i = 1 To days
        d = i + firstDow
        col = (d - 1) Mod 7
        row = (d - 1) \ 7
        If i = gSelDay Then AddBox SName("csel"), x + col * cw + 2, y + row * ch, cw - 4, ch - 3, AccentColor(), AccentColor(), 0.75, True, 0.3, 0.1
        If i = Day(Date) Then AddOval SName("ctoday"), x + col * cw + cw / 2 - 11, y + row * ch + 5, 22, 22, AccentColor(), AccentColor(), 0, 0.5
        AddClickText SName("cday"), x + col * cw, y + row * ch + 3, cw, 22, CStr(i), 12, _
                     IIf(i = gSelDay Or i = Day(Date), RGB(255, 255, 255), TText()), "calendar:day:" & CStr(i), i = Day(Date), -4108
        key = "EV_" & Format$(Date, "yyyymm") & Pad2(i)
        ev = GetSetting(key, "")
        If ev <> "" Then AddText SName("cev"), x + col * cw + 4, y + row * ch + 27, cw - 8, 16, Left$(ev, 10), 9, TText2(), False, -4108
    Next i
    key = "EV_" & Format$(Date, "yyyymm") & Pad2(gSelDay)
    ev = GetSetting(key, "")
    AddSep w.X + 20, w.Y + w.H - 78, w.W - 40
    AddText SName("cevd"), w.X + 24, w.Y + w.H - 70, w.W - 48, 22, _
            Format$(Date, "yyyy-mm") & Pad2(gSelDay) & " day", 12, TText(), True
    AddText SName("cevtext"), w.X + 24, w.Y + w.H - 46, w.W - 48, 30, IIf(ev = "", "No events", ev), 12, TText2()
End Sub

Public Sub CalendarAction(ByVal action As String)
    Dim t() As String, key As String, s As String
    t = Split(action, ":")
    Select Case Arg(t, 1)
        Case "day": gSelDay = CLng(Val(Arg(t, 2))): RenderAll
        Case "today": gSelDay = Day(Date): RenderAll
        Case "add"
            key = "EV_" & Format$(Date, "yyyymm") & Pad2(gSelDay)
            s = AskText("Event title:", "Add Event", GetSetting(key, ""), False)
            If s <> "" Then SetSetting key, s: SaveWorkbookQuiet: RenderAll
    End Select
End Sub