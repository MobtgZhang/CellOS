Attribute VB_Name = "MessagesApp"
Option Explicit

Private gChat As String
Private gChats As String

Public Sub MessagesOpen()
    If gChat = "" Then gChat = "CellOS Team"
    gChats = "CellOS Team,Apple Support,Friend"
    OpenWindow "messages", "Messages", 280, 120, 760, 500
End Sub

Public Sub MessagesRender(ByRef w As WinRec)
    Dim y0 As Single, y1 As Single, sx As Single, cx As Single, cw As Single
    Dim chats() As String, i As Long, sy As Single, key As String, msg As String
    y0 = w.Y + 37
    AddBox SName("gtool"), w.X + 1, y0, w.W - 2, 37, TToolbar(), TToolbar(), 0, False, 0
    AddText SName("gtitle"), w.X + 16, y0 + 5, 300, 26, "Messages", 14, TText(), True
    sx = w.X + 1
    y1 = y0 + 37
    AddBox SName("gside"), sx, y1, 200, w.Y + w.H - y1 - 1, TSidebar(), TSidebar(), 0, False, 0
    chats = Split(gChats, ",")
    For i = 0 To UBound(chats)
        sy = y1 + 10 + i * 52
        If chats(i) = gChat Then AddBox SName("gsel"), sx + 6, sy, 188, 48, AccentColor(), AccentColor(), 0.7, True, 0.3, 0.1
        AddOval SName("gav"), sx + 12, sy + 8, 30, 30, AppColor(IIf(i = 0, "messages", IIf(i = 1, "safari", "photos"))), AppColor("messages"), 0, 0
        AddClickText SName("gchat"), sx + 50, sy + 8, 140, 34, chats(i), 12, _
                     IIf(chats(i) = gChat, RGB(255, 255, 255), TText()), "messages:chat:" & chats(i), chats(i) = gChat
    Next i

    cx = sx + 201
    cw = w.X + w.W - cx - 1
    AddBox SName("gcontent"), cx, y1, cw, w.Y + w.H - y1 - 1, TWindow(), TWindow(), 0, False, 0
    AddText SName("ghead"), cx + 16, y1 + 10, cw - 32, 24, gChat, 14, TText(), True, -4108
    AddSep cx + 10, y1 + 38, cw - 20
    key = "CHAT_" & gChat
    msg = GetSetting(key, "Hello! Welcome to CellOS 27.")
    AddBox SName("gbub1"), cx + 24, y1 + 60, 260, 52, RGB(220, 220, 226), RGB(210, 210, 218), 0, True, 0.4, 0.12
    AddText SName("gbub1t"), cx + 36, y1 + 66, 236, 40, msg, 11.5, TText(), False, -4131, "Segoe UI", 1
    If GetSetting(key & "_ME", "") <> "" Then
        AddBox SName("gbub2"), cx + cw - 284, y1 + 124, 260, 52, AccentColor(), AccentColor(), 0, True, 0.4, 0.12
        AddText SName("gbub2t"), cx + cw - 272, y1 + 130, 236, 40, GetSetting(key & "_ME", ""), 11.5, RGB(255, 255, 255), False, -4131, "Segoe UI", 1
    End If
    AddButton cx + cw - 170, w.Y + w.H - 52, 150, 34, "Send a new message...", "messages:send", AccentColor(), RGB(255, 255, 255), 12
End Sub

Public Sub MessagesAction(ByVal action As String)
    Dim t() As String, key As String, s As String
    t = Split(action, ":")
    Select Case Arg(t, 1)
        Case "chat": gChat = Arg(t, 2): RenderAll
        Case "send"
            s = AskText("Send to " & gChat & ":", "Messages", "", False)
            If s <> "" Then
                key = "CHAT_" & gChat & "_ME"
                SetSetting key, s
                SaveWorkbookQuiet
                RenderAll
            End If
    End Select
End Sub