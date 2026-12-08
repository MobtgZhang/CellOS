Attribute VB_Name = "Calculator"
Option Explicit

Private gDisp As String
Private gAcc As Double
Private gPending As String
Private gNew As Boolean

Public Sub CalculatorOpen()
    ResetCalc
    OpenWindow "calculator", "Calculator", 430, 150, 286, 410
End Sub

Private Sub ResetCalc()
    gDisp = "0"
    gAcc = 0
    gPending = ""
    gNew = True
End Sub

Public Sub CalculatorRender(ByRef w As WinRec)
    Dim y0 As Single, x As Single, y As Single
    Dim bw As Single, bh As Single, gap As Single
    Dim keys() As String, i As Long, c As Long, r As Long
    Dim f As Long, fg As Long, label As String

    y0 = w.Y + 37
    AddBox SName("cdispbg"), w.X + 8, y0 + 10, w.W - 16, 62, RGB(38, 38, 42), RGB(38, 38, 42), 0, True, 0.4, 0.08
    AddText SName("cdisp"), w.X + 18, y0 + 16, w.W - 36, 50, gDisp, 30, RGB(255, 255, 255), False, -4152, "Segoe UI"

    keys = Split("AC,+/-,%,/,7,8,9,x,4,5,6,-,1,2,3,+,0,.,=", ",")
    bw = (w.W - 28) / 4 - 6
    bh = 44
    gap = 6
    x = w.X + 14
    y = y0 + 84
    For i = 0 To UBound(keys)
        c = i Mod 4
        r = i \ 4
        label = keys(i)
        If r = 0 Then
            If c = 3 Then f = TOrange: fg = RGB(255, 255, 255) Else f = RGB(165, 165, 170): fg = RGB(20, 20, 24)
        ElseIf c = 3 Then
            f = TOrange: fg = RGB(255, 255, 255)
        Else
            f = RGB(68, 68, 74): fg = RGB(255, 255, 255)
        End If
        AddButton x + c * (bw + gap), y + r * (bh + gap), bw, bh, label, "calc:" & label, f, fg, 17, True, False
    Next i
End Sub

Public Sub CalculatorAction(ByVal key As String)
    Dim d As Double
    If IsNumeric(gDisp) Then d = CDbl(gDisp) Else d = 0
    Select Case key
        Case "0", "1", "2", "3", "4", "5", "6", "7", "8", "9"
            If gNew Or gDisp = "0" Or gDisp = "Error" Then gDisp = key Else gDisp = gDisp & key
            gNew = False
        Case "."
            If gNew Or gDisp = "Error" Then gDisp = "0."
            If InStr(gDisp, ".") = 0 Then gDisp = gDisp & "."
            gNew = False
        Case "AC"
            ResetCalc
        Case "+/-"
            If Left$(gDisp, 1) = "-" Then gDisp = Mid$(gDisp, 2) Else gDisp = "-" & gDisp
        Case "%"
            gDisp = CStr(d / 100)
            gNew = True
        Case "+", "-", "x", "/"
            If gPending <> "" And Not gNew Then DoCalc
            gAcc = d
            gPending = key
            gNew = True
        Case "="
            If gPending <> "" Then
                DoCalc
                gPending = ""
            End If
            gNew = True
    End Select
    RenderAll
End Sub

Private Sub DoCalc()
    Dim d As Double
    If IsNumeric(gDisp) Then d = CDbl(gDisp) Else d = 0
    Select Case gPending
        Case "+": gDisp = NumStr(gAcc + d)
        Case "-": gDisp = NumStr(gAcc - d)
        Case "x": gDisp = NumStr(gAcc * d)
        Case "/"
            If Abs(d) < 0.0000000001 Then gDisp = "Error" Else gDisp = NumStr(gAcc / d)
    End Select
    gNew = True
End Sub

Private Function NumStr(ByVal v As Double) As String
    If Abs(v - Int(v)) < 0.000000001 Then
        NumStr = CStr(CLng(v))
    Else
        NumStr = CStr(v)
    End If
End Function