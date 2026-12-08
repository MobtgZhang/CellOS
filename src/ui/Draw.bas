Attribute VB_Name = "Draw"
Option Explicit

' Shape drawing primitives. All CellOS shapes are named COS_* and rebuilt on render.

Public Function DS() As Worksheet
    Set DS = ThisWorkbook.Worksheets("Desktop")
End Function

Public Sub ClearUI()
    Dim ws As Worksheet
    Dim i As Long
    Set ws = DS()
    For i = ws.Shapes.Count To 1 Step -1
        If Left$(ws.Shapes(i).Name, 4) = "COS_" Then ws.Shapes(i).Delete
    Next i
    gSeq = 0
End Sub

Public Function SName(ByVal prefix As String) As String
    SName = "COS_" & prefix & "_" & NextSeq()
End Function

Public Function AddBox(ByVal nm As String, ByVal x As Single, ByVal y As Single, _
                       ByVal w As Single, ByVal h As Single, ByVal fill As Long, _
                       ByVal line As Long, Optional ByVal trans As Single = 0, _
                       Optional ByVal rounded As Boolean = True, _
                       Optional ByVal lw As Single = 1, _
                       Optional ByVal corner As Single = 0.16) As Shape
    Dim shp As Shape
    Dim typ As Long
    If rounded Then typ = msoShapeRoundedRectangle Else typ = msoShapeRectangle
    Set shp = DS().Shapes.AddShape(typ, x, y, w, h)
    With shp
        .Name = nm
        .Fill.Visible = msoTrue
        .Fill.ForeColor.RGB = fill
        .Fill.Transparency = trans
        .Line.Visible = msoTrue
        .Line.ForeColor.RGB = line
        .Line.Transparency = 0
        .Line.Weight = lw
        If rounded Then
            On Error Resume Next
            .Adjustments.Item(1) = corner
            On Error GoTo 0
        End If
    End With
    Set AddBox = shp
End Function

Public Function AddOval(ByVal nm As String, ByVal x As Single, ByVal y As Single, _
                        ByVal w As Single, ByVal h As Single, ByVal fill As Long, _
                        ByVal line As Long, Optional ByVal trans As Single = 0, _
                        Optional ByVal lw As Single = 1) As Shape
    Dim shp As Shape
    Set shp = DS().Shapes.AddShape(msoShapeOval, x, y, w, h)
    With shp
        .Name = nm
        .Fill.Visible = msoTrue
        .Fill.ForeColor.RGB = fill
        .Fill.Transparency = trans
        .Line.Visible = msoTrue
        .Line.ForeColor.RGB = line
        .Line.Transparency = 0
        .Line.Weight = lw
    End With
    Set AddOval = shp
End Function

Public Function AddText(ByVal nm As String, ByVal x As Single, ByVal y As Single, _
                        ByVal w As Single, ByVal h As Single, ByVal txt As String, _
                        ByVal sz As Single, ByVal clr As Long, _
                        Optional ByVal bold As Boolean = False, _
                        Optional ByVal align As Long = -4131, _
                        Optional ByVal fontName As String = "Segoe UI", _
                        Optional ByVal valign As Long = 3, _
                        Optional ByVal wrap As Boolean = True) As Shape
    Dim shp As Shape
    Set shp = DS().Shapes.AddTextbox(msoTextOrientationHorizontal, x, y, w, h)
    With shp
        .Name = nm
        .Fill.Visible = msoFalse
        .Line.Visible = msoFalse
        With .TextFrame2
            .WordWrap = wrap
            .MarginLeft = 0
            .MarginRight = 0
            .MarginTop = 0
            .MarginBottom = 0
            .VerticalAnchor = valign
            With .TextRange
                On Error Resume Next
                If txt = "" Then .Text = " " Else .Text = txt
                .Font.Name = fontName
                .Font.Size = Application.Max(6, Application.Min(400, sz))
                .Font.Bold = IIf(bold, msoTrue, msoFalse)
                .Font.Fill.ForeColor.RGB = clr
                If align = -4131 Or align = -4108 Or align = -4152 Then .ParagraphFormat.Alignment = align
                On Error GoTo 0
            End With
        End With
    End With
    Set AddText = shp
End Function

Public Sub SetClick(ByVal shp As Shape, ByVal action As String)
    If shp Is Nothing Then Exit Sub
    shp.OnAction = MacroTag() & "COS_Click"
    shp.AlternativeText = "COS|" & action
End Sub

Public Function AddClickText(ByVal nm As String, ByVal x As Single, ByVal y As Single, _
                             ByVal w As Single, ByVal h As Single, ByVal txt As String, _
                             ByVal sz As Single, ByVal clr As Long, ByVal action As String, _
                             Optional ByVal bold As Boolean = False, _
                             Optional ByVal align As Long = -4131, _
                             Optional ByVal fontName As String = "Segoe UI") As Shape
    Dim shp As Shape
    If txt = "" Then
        Set shp = AddBox(nm, x, y, w, h, RGB(255, 255, 255), RGB(255, 255, 255), 0.999, False, 0)
        On Error Resume Next
        shp.Line.Visible = msoFalse
        On Error GoTo 0
    Else
        Set shp = AddText(nm, x, y, w, h, txt, sz, clr, bold, align, fontName)
    End If
    SetClick shp, action
    Set AddClickText = shp
End Function

Public Function AddButton(ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                          ByVal label As String, ByVal action As String, _
                          Optional ByVal fill As Long = -1, Optional ByVal fg As Long = -1, _
                          Optional ByVal sz As Single = 12, Optional ByVal rounded As Boolean = True, _
                          Optional ByVal bold As Boolean = False) As Shape
    Dim shp As Shape
    Dim f As Long, c As Long
    If fill = -1 Then
        If IsDark() Then f = RGB(72, 72, 78) Else f = RGB(232, 232, 236)
    Else
        f = fill
    End If
    If fg = -1 Then c = TText() Else c = fg
    Set shp = AddBox(SName("btn"), x, y, w, h, f, ShiftColor(f, -12), 0, rounded, 0.75, 0.22)
    With shp.TextFrame2
        On Error Resume Next
        .VerticalAnchor = 3
        .MarginLeft = 4
        .MarginRight = 4
        With .TextRange
            .Text = label
            .Font.Name = "Segoe UI"
            .Font.Size = sz
            .Font.Bold = IIf(bold, msoTrue, msoFalse)
            .Font.Fill.ForeColor.RGB = c
            .ParagraphFormat.Alignment = -4108
        End With
        On Error GoTo 0
    End With
    SetClick shp, action
    Set AddButton = shp
End Function

Public Function AddGlass(ByVal x As Single, ByVal y As Single, ByVal w As Single, ByVal h As Single, _
                         Optional ByVal corner As Single = 0.06, _
                         Optional ByVal shadow As Boolean = True) As Shape
    Dim shp As Shape
    Set shp = AddBox(SName("glass"), x, y, w, h, TGlass(), TSeparator(), _
                     GlassTransparency(), True, 0.75, corner)
    If shadow Then AddShadow shp, 14, 0.72, 8
    Set AddGlass = shp
End Function

Public Sub AddShadow(ByVal shp As Shape, Optional ByVal blur As Single = 12, _
                     Optional ByVal trans As Single = 0.65, Optional ByVal offY As Single = 5)
    On Error Resume Next
    With shp.Shadow
        .Visible = msoTrue
        .Type = 1
        .Blur = blur
        .Transparency = trans
        .OffsetX = 0
        .OffsetY = offY
        .ForeColor.RGB = RGB(0, 0, 0)
    End With
    On Error GoTo 0
End Sub

Public Sub AddSep(ByVal x As Single, ByVal y As Single, ByVal w As Single)
    Dim shp As Shape
    Set shp = AddBox(SName("sep"), x, y, w, 0.8, TSeparator(), TSeparator(), 0, False, 0.5)
    shp.Line.Visible = msoFalse
End Sub

Public Sub AddTraffic(ByVal x As Single, ByVal y As Single, ByVal winId As String)
    Dim cols(1 To 3) As Long
    Dim i As Long
    cols(1) = TRed(): cols(2) = TYellow(): cols(3) = TGreen()
    For i = 1 To 3
        AddOval SName("light"), x + (i - 1) * 15, y, 11, 11, cols(i), ShiftColor(cols(i), -35), 0, 0.5
        AddClickText SName("lighthit"), x + (i - 1) * 15 - 1, y - 2, 14, 15, "", 1, cols(i), _
                     "win:" & Choose(i, "close", "min", "zoom") & ":" & winId
    Next i
End Sub

Public Sub AddDot(ByVal x As Single, ByVal y As Single, ByVal clr As Long, ByVal d As Single)
    AddOval SName("dot"), x, y, d, d, clr, clr, 0, 0.4
End Sub

Public Sub EnsureDesktopSheet()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Desktop")
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(1))
        ws.Name = "Desktop"
    End If
    ws.Visible = xlSheetVisible
End Sub

Public Sub EnsureWallpaper()
    Dim ws As Worksheet
    Dim shp As Shape
    Dim img As String
    Set ws = DS()
    On Error Resume Next
    Set shp = ws.Shapes("WALLPAPER_CELLOS")
    On Error GoTo 0
    If shp Is Nothing Then
        img = ThisWorkbook.Path & Application.PathSeparator & "assets" & Application.PathSeparator & "wallpaper.png"
        If Dir(img) = "" Then img = ThisWorkbook.Path & Application.PathSeparator & "wallpaper.png"
        If Dir(img) <> "" Then
            Set shp = ws.Shapes.AddPicture(img, msoFalse, msoTrue, 0, 0, CANVAS_W, CANVAS_H)
            shp.Name = "WALLPAPER_CELLOS"
            shp.LockAspectRatio = msoFalse
        Else
            Set shp = AddBox("WALLPAPER_CELLOS", 0, 0, CANVAS_W, CANVAS_H, RGB(16, 26, 48), RGB(16, 26, 48), 0, False)
        End If
    End If
    shp.Left = 0
    shp.Top = 0
    If gWallW > CANVAS_W Then
        shp.Width = gWallW
    Else
        shp.Width = CANVAS_W
    End If
    If gWallH > CANVAS_H Then
        shp.Height = gWallH
    Else
        shp.Height = CANVAS_H
    End If
End Sub

Public Sub RenderWallpaperTint()
    Dim c As Long, i As Long
    Dim idx As Long
    idx = WallpaperIndex()
    If idx = 1 Then Exit Sub
    Select Case idx
        Case 2: c = RGB(24, 52, 92)
        Case 3: c = RGB(66, 24, 82)
        Case 4: c = RGB(18, 68, 62)
        Case Else: c = RGB(88, 38, 30)
    End Select
    For i = 0 To 9
        AddBox SName("wp"), 0, i * CANVAS_H / 10, CANVAS_W, CANVAS_H / 10 + 1, _
               MixColor(c, RGB(0, 0, 0), i * 0.045), c, 0.35 - i * 0.025, False, 0
    Next i
End Sub