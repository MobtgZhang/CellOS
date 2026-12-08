Attribute VB_Name = "Theme"
Option Explicit

' macOS 27 Liquid Glass inspired palette.

Public Function TText() As Long
    If IsDark() Then TText = RGB(244, 244, 248) Else TText = RGB(28, 28, 30)
End Function

Public Function TText2() As Long
    If IsDark() Then TText2 = RGB(154, 154, 164) Else TText2 = RGB(108, 108, 116)
End Function

Public Function TText3() As Long
    If IsDark() Then TText3 = RGB(110, 110, 120) Else TText3 = RGB(158, 158, 164)
End Function

Public Function TWindow() As Long
    If IsDark() Then TWindow = RGB(42, 42, 46) Else TWindow = RGB(250, 250, 252)
End Function

Public Function TSidebar() As Long
    If IsDark() Then TSidebar = RGB(34, 34, 38) Else TSidebar = RGB(238, 238, 242)
End Function

Public Function TToolbar() As Long
    If IsDark() Then TToolbar = RGB(50, 50, 54) Else TToolbar = RGB(245, 245, 248)
End Function

Public Function TSeparator() As Long
    If IsDark() Then TSeparator = RGB(74, 74, 80) Else TSeparator = RGB(216, 216, 222)
End Function

Public Function TGlass() As Long
    If IsDark() Then TGlass = RGB(52, 52, 58) Else TGlass = RGB(252, 252, 254)
End Function

Public Function TMenuText() As Long
    If IsDark() Then TMenuText = RGB(242, 242, 247) Else TMenuText = RGB(32, 32, 36)
End Function

Public Function TDeskText() As Long
    TDeskText = RGB(255, 255, 255)
End Function

Public Function TField() As Long
    If IsDark() Then TField = RGB(62, 62, 68) Else TField = RGB(255, 255, 255)
End Function

Public Function TAccent() As Long
    TAccent = AccentColor()
End Function

Public Function TRed() As Long
    TRed = RGB(255, 59, 48)
End Function

Public Function TYellow() As Long
    TYellow = RGB(255, 204, 0)
End Function

Public Function TGreen() As Long
    TGreen = RGB(40, 200, 64)
End Function

Public Function TOrange() As Long
    TOrange = RGB(255, 149, 10)
End Function

Public Function TPurple() As Long
    TPurple = RGB(191, 90, 242)
End Function

Public Function TBlue() As Long
    TBlue = RGB(10, 132, 255)
End Function

Public Function GlassTransparency() As Single
    GlassTransparency = 0.56 - (GlassValue() / 100) * 0.44
End Function

Public Function MixColor(ByVal a As Long, ByVal b As Long, ByVal p As Single) As Long
    Dim ar As Long, ag As Long, ab As Long
    Dim br As Long, bg As Long, bb As Long
    ar = a And 255: ag = (a \ 256) And 255: ab = (a \ 65536) And 255
    br = b And 255: bg = (b \ 256) And 255: bb = (b \ 65536) And 255
    MixColor = RGB(ar + (br - ar) * p, ag + (bg - ag) * p, ab + (bb - ab) * p)
End Function

Public Function ShiftColor(ByVal c As Long, ByVal delta As Long) As Long
    Dim r As Long, g As Long, b As Long
    r = (c And 255) + delta
    g = ((c \ 256) And 255) + delta
    b = ((c \ 65536) And 255) + delta
    If r < 0 Then r = 0
    If r > 255 Then r = 255
    If g < 0 Then g = 0
    If g > 255 Then g = 255
    If b < 0 Then b = 0
    If b > 255 Then b = 255
    ShiftColor = RGB(r, g, b)
End Function