Attribute VB_Name = "Icons"
Option Explicit

' Vector-style app icons built from Excel shapes (no external assets).

Public Sub DrawIcon(ByVal id As String, ByVal x As Single, ByVal y As Single, ByVal sz As Single)
    Dim u As Single
    u = sz / 64
    Select Case LCase$(id)
        Case "finder"
            AddBox SName("ic"), x, y, sz, sz, RGB(24, 152, 240), RGB(12, 108, 184), 0, True, 0.5, 0.22
            AddBox SName("ic"), x, y, sz / 2, sz, RGB(86, 190, 250), RGB(86, 190, 250), 0, True, 0.2, 0.22
            AddBox SName("ic"), x + sz / 2 - 0.5, y, 1.2, sz, RGB(255, 255, 255), RGB(255, 255, 255), 0.35, False, 0
            AddOval SName("ic"), x + sz * 0.26, y + sz * 0.36, sz * 0.055, sz * 0.075, RGB(20, 40, 60), RGB(20, 40, 60)
            AddOval SName("ic"), x + sz * 0.72, y + sz * 0.36, sz * 0.055, sz * 0.075, RGB(20, 40, 60), RGB(20, 40, 60)
            AddOval SName("ic"), x + sz * 0.28, y + sz * 0.56, sz * 0.44, sz * 0.22, RGB(255, 255, 255), RGB(255, 255, 255), 1, 0.5
            AddOval SName("ic"), x + sz * 0.30, y + sz * 0.50, sz * 0.40, sz * 0.22, RGB(24, 152, 240), RGB(24, 152, 240), 0, 0.5

        Case "launchpad"
            AddBox SName("ic"), x, y, sz, sz, RGB(238, 238, 242), RGB(200, 200, 208), 0, True, 0.5, 0.22
            AddOval SName("ic"), x + sz * 0.36, y + sz * 0.24, sz * 0.28, sz * 0.36, RGB(255, 255, 255), RGB(190, 190, 198), 0, 0.6
            AddOval SName("ic"), x + sz * 0.43, y + sz * 0.30, sz * 0.14, sz * 0.14, RGB(10, 132, 255), RGB(10, 132, 255), 0, 0.5
            AddBox SName("ic"), x + sz * 0.26, y + sz * 0.50, sz * 0.13, sz * 0.18, RGB(255, 59, 48), RGB(255, 59, 48), 0, True, 0.3, 0.4
            AddBox SName("ic"), x + sz * 0.61, y + sz * 0.50, sz * 0.13, sz * 0.18, RGB(255, 59, 48), RGB(255, 59, 48), 0, True, 0.3, 0.4
            AddOval SName("ic"), x + sz * 0.45, y + sz * 0.60, sz * 0.10, sz * 0.16, RGB(255, 149, 10), RGB(255, 149, 10), 0, 0.5

        Case "safari"
            AddOval SName("ic"), x, y, sz, sz, RGB(18, 136, 240), RGB(10, 98, 188), 0, 0.6
            AddOval SName("ic"), x + sz * 0.08, y + sz * 0.08, sz * 0.84, sz * 0.84, RGB(250, 250, 252), RGB(210, 220, 235), 0, 0.5
            Dim ln1 As Shape, ln2 As Shape
            Set ln1 = AddBox(SName("ic"), x + sz * 0.485, y + sz * 0.16, sz * 0.03, sz * 0.68, RGB(255, 59, 48), RGB(255, 59, 48), 0, False, 0)
            ln1.Rotation = 45
            Set ln2 = AddBox(SName("ic"), x + sz * 0.485, y + sz * 0.16, sz * 0.03, sz * 0.68, RGB(150, 150, 156), RGB(150, 150, 156), 0, False, 0)
            ln2.Rotation = -135
            AddOval SName("ic"), x + sz * 0.455, y + sz * 0.455, sz * 0.09, sz * 0.09, RGB(255, 255, 255), RGB(255, 59, 48), 0, 1

        Case "notes"
            AddBox SName("ic"), x, y, sz, sz, RGB(255, 255, 255), RGB(214, 214, 220), 0, True, 0.5, 0.18
            AddBox SName("ic"), x, y, sz, sz * 0.22, RGB(255, 214, 56), RGB(255, 214, 56), 0, True, 0.3, 0.18
            AddBox SName("ic"), x, y + sz * 0.19, sz, sz * 0.04, RGB(246, 246, 248), RGB(246, 246, 248), 0, False, 0
            AddText SName("ic"), x + sz * 0.08, y + sz * 0.24, sz * 0.84, sz * 0.70, "=", 22 * u, RGB(160, 160, 168), False, -4108, "Segoe UI Symbol"

        Case "calculator"
            AddBox SName("ic"), x, y, sz, sz, RGB(48, 48, 52), RGB(38, 38, 42), 0, True, 0.5, 0.22
            AddBox SName("ic"), x + sz * 0.08, y + sz * 0.07, sz * 0.84, sz * 0.18, RGB(32, 32, 34), RGB(32, 32, 34), 0, True, 0.3, 0.1
            AddText SName("ic"), x + sz * 0.52, y + sz * 0.08, sz * 0.38, sz * 0.16, "0", 11 * u, RGB(255, 255, 255), False, -4152
            Dim r As Long, c As Long, bx As Single, by As Single
            For r = 0 To 3
                For c = 0 To 2
                    bx = x + sz * (0.08 + c * 0.29)
                    by = y + sz * (0.31 + r * 0.15)
                    If c = 2 Then
                        AddBox SName("ic"), bx, by, sz * 0.25, sz * 0.11, RGB(255, 149, 10), RGB(255, 149, 10), 0, True, 0.3, 0.25
                    Else
                        AddBox SName("ic"), bx, by, sz * 0.25, sz * 0.11, RGB(92, 92, 98), RGB(80, 80, 86), 0, True, 0.3, 0.25
                    End If
                Next c
            Next r

        Case "terminal"
            AddBox SName("ic"), x, y, sz, sz, RGB(28, 28, 32), RGB(18, 18, 22), 0, True, 0.5, 0.2
            AddText SName("ic"), x + sz * 0.10, y + sz * 0.20, sz * 0.8, sz * 0.6, ">_", 27 * u, RGB(255, 255, 255), True, -4108, "Consolas"

        Case "settings"
            AddBox SName("ic"), x, y, sz, sz, RGB(142, 142, 148), RGB(118, 118, 126), 0, True, 0.5, 0.22
            AddOval SName("ic"), x + sz * 0.28, y + sz * 0.28, sz * 0.44, sz * 0.44, RGB(248, 248, 250), RGB(248, 248, 250), 0, 0.5
            AddOval SName("ic"), x + sz * 0.42, y + sz * 0.42, sz * 0.16, sz * 0.16, RGB(142, 142, 148), RGB(142, 142, 148), 0, 0.5
            Dim a As Long
            For a = 0 To 7
                Dim tooth As Shape
                Set tooth = AddBox(SName("ic"), x + sz * 0.475, y + sz * 0.22, sz * 0.05, sz * 0.13, RGB(248, 248, 250), RGB(248, 248, 250), 0, True, 0.2, 0.3)
                tooth.Rotation = a * 45
            Next a

        Case "photos"
            AddBox SName("ic"), x, y, sz, sz, RGB(255, 255, 255), RGB(224, 224, 230), 0, True, 0.5, 0.22
            Dim cols(1 To 8) As Long, k As Long
            cols(1) = RGB(255, 59, 48): cols(2) = RGB(255, 149, 10): cols(3) = RGB(255, 214, 56)
            cols(4) = RGB(40, 200, 64): cols(5) = RGB(10, 132, 255): cols(6) = RGB(88, 86, 214)
            cols(7) = RGB(191, 90, 242): cols(8) = RGB(255, 45, 138)
            For k = 1 To 8
                Dim petal As Shape
                Set petal = AddOval(SName("ic"), x + sz * 0.455, y + sz * 0.10, sz * 0.09, sz * 0.30, cols(k), cols(k), 0, 0.3)
                petal.Rotation = (k - 1) * 45
            Next k

        Case "calendar"
            AddBox SName("ic"), x, y, sz, sz, RGB(255, 255, 255), RGB(216, 216, 222), 0, True, 0.5, 0.18
            AddBox SName("ic"), x, y, sz, sz * 0.24, RGB(255, 59, 48), RGB(255, 59, 48), 0, True, 0.3, 0.18
            AddText SName("ic"), x, y + sz * 0.01, sz, sz * 0.20, "Mon", 8 * u, RGB(255, 255, 255), True, -4108
            AddText SName("ic"), x, y + sz * 0.24, sz, sz * 0.68, CStr(Day(Date)), 34 * u, RGB(40, 40, 44), True, -4108

        Case "music"
            AddBox SName("ic"), x, y, sz, sz, RGB(250, 55, 100), RGB(232, 30, 80), 0, True, 0.5, 0.22
            AddText SName("ic"), x, y + sz * 0.12, sz, sz * 0.76, "M", 40 * u, RGB(255, 255, 255), True, -4108

        Case "messages"
            AddBox SName("ic"), x, y, sz, sz, RGB(40, 210, 96), RGB(24, 180, 76), 0, True, 0.5, 0.22
            AddOval SName("ic"), x + sz * 0.14, y + sz * 0.20, sz * 0.72, sz * 0.56, RGB(255, 255, 255), RGB(255, 255, 255), 0, 0.5
            AddBox SName("ic"), x + sz * 0.26, y + sz * 0.68, sz * 0.18, sz * 0.13, RGB(255, 255, 255), RGB(255, 255, 255), 0, True, 0.2, 0.2

        Case "appstore"
            AddBox SName("ic"), x, y, sz, sz, RGB(18, 132, 250), RGB(8, 104, 210), 0, True, 0.5, 0.22
            AddText SName("ic"), x, y + sz * 0.10, sz, sz * 0.8, "A", 40 * u, RGB(255, 255, 255), True, -4108

        Case "siri"
            AddOval SName("ic"), x, y, sz, sz, RGB(20, 20, 28), RGB(10, 10, 16), 0, 0.5
            AddOval SName("ic"), x + sz * 0.12, y + sz * 0.12, sz * 0.76, sz * 0.76, RGB(88, 86, 214), RGB(88, 86, 214), 0, 0.5
            AddOval SName("ic"), x + sz * 0.24, y + sz * 0.24, sz * 0.52, sz * 0.52, RGB(255, 45, 138), RGB(255, 45, 138), 0, 0.5
            AddOval SName("ic"), x + sz * 0.36, y + sz * 0.36, sz * 0.28, sz * 0.28, RGB(255, 214, 56), RGB(255, 214, 56), 0, 0.5

        Case "about"
            AddBox SName("ic"), x, y, sz, sz, RGB(90, 90, 96), RGB(70, 70, 76), 0, True, 0.5, 0.22
            AddOval SName("ic"), x + sz * 0.28, y + sz * 0.24, sz * 0.44, sz * 0.40, RGB(255, 255, 255), RGB(255, 255, 255), 0, 0.5
            AddOval SName("ic"), x + sz * 0.18, y + sz * 0.32, sz * 0.24, sz * 0.26, RGB(255, 255, 255), RGB(255, 255, 255), 0, 0.5
            AddOval SName("ic"), x + sz * 0.58, y + sz * 0.32, sz * 0.24, sz * 0.26, RGB(255, 255, 255), RGB(255, 255, 255), 0, 0.5
            AddOval SName("ic"), x + sz * 0.43, y + sz * 0.20, sz * 0.12, sz * 0.10, RGB(255, 255, 255), RGB(255, 255, 255), 0, 0.5
            AddBox SName("ic"), x + sz * 0.46, y + sz * 0.15, sz * 0.10, sz * 0.10, RGB(255, 255, 255), RGB(255, 255, 255), 0, True, 0.2, 0.3

        Case "folder"
            AddBox SName("ic"), x, y + sz * 0.20, sz, sz * 0.68, RGB(255, 198, 64), RGB(228, 164, 34), 0, True, 0.5, 0.12
            AddBox SName("ic"), x, y + sz * 0.15, sz * 0.46, sz * 0.28, RGB(255, 214, 96), RGB(255, 214, 96), 0, True, 0.3, 0.18

        Case "file"
            AddBox SName("ic"), x + sz * 0.08, y, sz * 0.84, sz, RGB(255, 255, 255), RGB(200, 200, 208), 0, True, 0.5, 0.08
            AddBox SName("ic"), x + sz * 0.54, y, sz * 0.38, sz * 0.24, RGB(232, 232, 238), RGB(200, 200, 208), 0, False, 0.4
            Dim q As Long
            For q = 0 To 2
                AddBox SName("ic"), x + sz * 0.18, y + sz * (0.42 + q * 0.14), sz * 0.64, 1.4, RGB(180, 180, 190), RGB(180, 180, 190), 0, False, 0
            Next q

        Case "disk"
            AddOval SName("ic"), x, y, sz, sz, RGB(230, 230, 236), RGB(188, 188, 198), 0, 0.5
            AddOval SName("ic"), x + sz * 0.12, y + sz * 0.12, sz * 0.76, sz * 0.76, RGB(248, 248, 250), RGB(210, 210, 218), 0, 0.5
            AddBox SName("ic"), x + sz * 0.26, y + sz * 0.44, sz * 0.48, sz * 0.14, RGB(120, 200, 230), RGB(120, 200, 230), 0, True, 0.3, 0.25
            AddText SName("ic"), x + sz * 0.20, y + sz * 0.20, sz * 0.60, sz * 0.22, "Macintosh HD", 6 * u, RGB(70, 70, 78), True, -4108

        Case "trash"
            AddBox SName("ic"), x + sz * 0.12, y + sz * 0.26, sz * 0.76, sz * 0.66, RGB(214, 218, 226), RGB(168, 174, 186), 0, True, 0.5, 0.12
            AddBox SName("ic"), x + sz * 0.08, y + sz * 0.18, sz * 0.84, sz * 0.12, RGB(236, 238, 244), RGB(170, 176, 188), 0, True, 0.4, 0.3
            AddBox SName("ic"), x + sz * 0.44, y + sz * 0.10, sz * 0.12, sz * 0.10, RGB(236, 238, 244), RGB(170, 176, 188), 0, True, 0.3, 0.3
            Dim t As Long
            For t = 1 To 3
                AddBox SName("ic"), x + sz * (0.28 + t * 0.14), y + sz * 0.36, 1.5, sz * 0.46, RGB(168, 174, 186), RGB(168, 174, 186), 0, False, 0
            Next t

        Case "textedit"
            AddBox SName("ic"), x, y, sz, sz, RGB(255, 255, 255), RGB(212, 212, 220), 0, True, 0.5, 0.10
            AddText SName("ic"), x, y, sz, sz, "T", 34 * u, RGB(60, 100, 180), True, -4108
            AddBox SName("ic"), x + sz * 0.60, y + sz * 0.58, sz * 0.30, sz * 0.10, RGB(255, 149, 10), RGB(255, 149, 10), 0, True, 0.2, 0.3

        Case Else
            AddBox SName("ic"), x, y, sz, sz, RGB(150, 150, 158), RGB(120, 120, 128), 0, True, 0.5, 0.22
            AddText SName("ic"), x, y, sz, sz, UCase$(Left$(id, 1)), 26 * u, RGB(255, 255, 255), True, -4108
    End Select
End Sub