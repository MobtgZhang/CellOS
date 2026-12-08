Attribute VB_Name = "SafariApp"
Option Explicit

Private gPage As String
Private gHistory As String

Public Sub SafariOpen()
    If gPage = "" Then gPage = "start"
    OpenWindow "safari", "Safari Browser", 190, 80, 900, 590
End Sub

Public Sub SafariRender(ByRef w As WinRec)
    Dim y0 As Single, y1 As Single, x As Single
    y0 = w.Y + 37
    AddBox SName("stool"), w.X + 1, y0, w.W - 2, 70, TToolbar(), TToolbar(), 0, False, 0
    AddButton w.X + 12, y0 + 8, 30, 24, "<", "safari:back", , , 17
    AddButton w.X + 44, y0 + 8, 30, 24, ">", "safari:forward", , , 17
    AddBox SName("saddr"), w.X + 88, y0 + 6, w.W - 180, 28, TField(), TSeparator(), 0, True, 0.6, 0.4
    AddClickText SName("saddrt"), w.X + 102, y0 + 8, w.W - 208, 24, PageUrl(), 11.5, TText2(), "safari:address"
    AddButton w.X + w.W - 82, y0 + 6, 28, 28, "R", "safari:reload", , , 14
    AddButton w.X + w.W - 48, y0 + 6, 34, 28, "+", "safari:newtab", , , 16

    AddBox SName("stab"), w.X + 88, y0 + 40, 150, 24, TWindow(), TSeparator(), 0, True, 0.4, 0.15
    AddText SName("stabt"), w.X + 96, y0 + 42, 136, 20, PageTitle(), 10.5, TText(), False, -4108
    AddBox SName("stab2"), w.X + 246, y0 + 40, 150, 24, TToolbar(), TToolbar(), 0, True, 0.4, 0.15
    AddText SName("stab2t"), w.X + 254, y0 + 42, 136, 20, "New Tab", 10.5, TText2(), False, -4108

    y1 = y0 + 70
    AddBox SName("scontent"), w.X + 1, y1, w.W - 2, w.Y + w.H - y1 - 1, TWindow(), TWindow(), 0, False, 0
    If gPage = "start" Then
        RenderStart w.X + 40, y1 + 24, w.W - 80
    Else
        RenderPage w.X + 40, y1 + 24, w.W - 80
    End If
End Sub

Private Sub RenderStart(ByVal x As Single, ByVal y As Single, ByVal w As Single)
    AddText SName("swel"), x, y, w, 40, "Favorites", 18, TText(), True
    Dim ids() As String, labs() As String
    ids = Split("apple,news,support,siri", ",")
    labs = Split("Apple,News,Support,Siri AI", ",")
    Dim i As Long, sz As Single, cx As Single
    sz = 58
    For i = 0 To UBound(ids)
        cx = x + i * 110
        AddBox SName("sfav"), cx + 4, y + 56, sz, sz, TField(), TSeparator(), 0, True, 0.6, 0.22
        AddText SName("sfavt"), cx + 4, y + 60, sz, sz - 8, UCase$(Left$(labs(i), 1)), 22, AccentColor(), True, -4108
        AddClickText SName("sfavh"), cx, y + 52, sz + 12, sz + 12, "", 1, TField(), "safari:go:" & ids(i)
        AddClickText SName("sfavl"), cx - 6, y + 118, sz + 24, 22, labs(i), 11, TText(), "safari:go:" & ids(i), False, -4108
    Next i

    AddSep x, y + 166, w
    AddText SName("spri"), x, y + 182, 240, 24, "Privacy Report", 15, TText(), True
    AddGlass x, y + 214, w, 96, 0.04, False
    AddText SName("spriv"), x + 20, y + 228, w - 40, 68, _
            "Safari blocked 12 cross-site trackers." & vbCrLf & _
            "This site privacy report has been updated.", 12, TText2(), False, -4131, "Segoe UI", 1
End Sub

Private Sub RenderPage(ByVal x As Single, ByVal y As Single, ByVal w As Single)
    AddGlass x, y, w, 300, 0.03, False
    AddText SName("spageh"), x + 24, y + 22, w - 48, 34, PageTitle(), 24, TText(), True
    AddSep x + 24, y + 64, w - 48
    Dim body As String
    Select Case gPage
        Case "apple": body = "Apple introduces macOS 27 Golden Gate." & vbCrLf & vbCrLf & _
                    "All-new Siri AI, refined Liquid Glass, and smarter app experiences." & vbCrLf & _
                    "This is an offline simulated page inside CellOS."
        Case "news": body = "Top Stories" & vbCrLf & vbCrLf & _
                    "- macOS 27 Golden Gate is released" & vbCrLf & _
                    "- Liquid Glass gains a transparency slider" & vbCrLf & _
                    "- Siri AI supports continuous conversations"
        Case "support": body = "CellOS Support" & vbCrLf & vbCrLf & _
                    "FAQ: enable macros, then open the workbook to start the desktop." & vbCrLf & _
                    "Data lives in hidden sheets, so remember to save the workbook."
        Case Else: body = "Siri AI" & vbCrLf & vbCrLf & _
                    "Ask anything, or use Spotlight to quickly open apps."
    End Select
    AddText SName("spageb"), x + 24, y + 80, w - 48, 190, body, 13, TText(), False, -4131, "Segoe UI", 1
End Sub

Private Function PageTitle() As String
    Select Case gPage
        Case "apple": PageTitle = "Apple"
        Case "news": PageTitle = "News"
        Case "support": PageTitle = "Support"
        Case "siri": PageTitle = "Siri AI"
        Case Else: PageTitle = "New Tab"
    End Select
End Function

Private Function PageUrl() As String
    Select Case gPage
        Case "start": PageUrl = "Search or enter website address"
        Case "apple": PageUrl = "apple.com.cn/macos"
        Case "news": PageUrl = "news.apple.com.cn"
        Case "support": PageUrl = "support.apple.com/zh-cn"
        Case Else: PageUrl = "siri.apple.com"
    End Select
End Function

Public Sub SafariAction(ByVal action As String)
    Dim t() As String
    t = Split(action, ":")
    Select Case Arg(t, 1)
        Case "go"
            gHistory = gPage
            gPage = Arg(t, 2)
            RenderAll
        Case "back"
            If gHistory <> "" Then gPage = gHistory: gHistory = "": RenderAll
        Case "forward"
        Case "home"
            gPage = "start": RenderAll
        Case "reload"
            RenderAll
        Case "newtab"
            gPage = "start": RenderAll
        Case "address"
            Dim s As String
            s = AskText("Enter a URL (offline demo):", "Safari Browser", "apple.com.cn/macos", False)
            If InStr(s, "apple") > 0 Then
                gPage = "apple"
            ElseIf InStr(s, "news") > 0 Then
                gPage = "news"
            ElseIf InStr(s, "siri") > 0 Then
                gPage = "siri"
            Else
                gPage = "support"
            End If
            RenderAll
    End Select
End Sub