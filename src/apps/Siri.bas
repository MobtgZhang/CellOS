Attribute VB_Name = "SiriApp"
Option Explicit

Private gPrompt As String
Private gReply As String

Public Sub SiriOpen()
    gPrompt = "How can I help?"
    gReply = "I can open apps, answer questions, or find things in your virtual files."
    OpenWindow "siri", "Siri AI", 420, 150, 480, 460
End Sub

Public Sub SiriRender(ByRef w As WinRec)
    Dim y0 As Single
    y0 = w.Y + 42
    AddOval SName("sorb1"), w.X + (w.W - 170) / 2, y0 + 10, 170, 170, RGB(88, 86, 214), RGB(88, 86, 214), 0, 0
    AddOval SName("sorb2"), w.X + (w.W - 130) / 2, y0 + 30, 130, 130, RGB(255, 45, 138), RGB(255, 45, 138), 0.1, 0
    AddOval SName("sorb3"), w.X + (w.W - 86) / 2, y0 + 52, 86, 86, RGB(255, 214, 56), RGB(255, 214, 56), 0.2, 0
    AddOval SName("sorb4"), w.X + (w.W - 38) / 2, y0 + 76, 38, 38, RGB(255, 255, 255), RGB(255, 255, 255), 0.25, 0
    AddText SName("stitle"), w.X + 20, y0 + 196, w.W - 40, 26, gPrompt, 17, TText(), True, -4108
    AddGlass w.X + 24, y0 + 234, w.W - 48, 74, 0.05, False
    AddText SName("sreply"), w.X + 38, y0 + 242, w.W - 76, 58, gReply, 12, TText2(), False, -4131, "Segoe UI", 1
    AddButton w.X + (w.W - 200) / 2, y0 + 330, 200, 36, "Ask Siri...", "siri:ask", AccentColor(), RGB(255, 255, 255), 13
End Sub

Public Sub SiriAction(ByVal action As String)
    Dim t() As String, q As String, a As String
    t = Split(action, ":")
    If Arg(t, 1) <> "ask" Then Exit Sub
    q = AskText("Ask Siri:", "Siri AI", "What time is it?", False)
    If q = "" Then Exit Sub
    gPrompt = q
    a = LCase$(q)
    If InStr(a, "time") > 0 Or InStr(a, "time") > 0 Then
        gReply = "It is now " & Format$(Now, "yyyy-mm-dd hh:mm") & "."
    ElseIf InStr(a, "Open") > 0 Or InStr(a, "open") > 0 Then
        If InStr(a, "Calculator") > 0 Or InStr(a, "calculator") > 0 Then
            LaunchApp "calculator": gReply = "I opened Calculator for you."
        ElseIf InStr(a, "Notes") > 0 Or InStr(a, "notes") > 0 Then
            LaunchApp "notes": gReply = "Notes opened."
        ElseIf InStr(a, "Terminal") > 0 Or InStr(a, "terminal") > 0 Then
            LaunchApp "terminal": gReply = "Terminal launched."
        Else
            gReply = "I can open Calculator, Notes, or Terminal. Try ""open calculator""."
        End If
    ElseIf InStr(a, "weather") > 0 Then
        gReply = "CellOS is offline, so live weather is unavailable."
    ElseIf InStr(a, "File") > 0 Or InStr(a, "find") > 0 Then
        gReply = "Browse virtual files in Finder or use ls in Terminal."
    Else
        gReply = "I understood your question: "" & q & "". This is an offline simulated reply; real Siri AI on macOS 27 can use Apple Intelligence."
    End If
    RenderAll
End Sub