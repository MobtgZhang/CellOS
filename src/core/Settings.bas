Attribute VB_Name = "Settings"
Option Explicit

' Persistent key/value store on the hidden _Settings worksheet.

Private mDark As Boolean
Private mAccent As Long
Private mWallpaper As Long
Private mGlass As Long
Private mDockScale As Single
Private mShowIcons As Boolean
Private mClock24 As Boolean

Public Sub Settings_Init()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("_Settings")
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = "_Settings"
        ws.Range("A1").Value = "Key"
        ws.Range("B1").Value = "Value"
        ws.Range("A1:B1").Font.Bold = True
    End If
    ws.Visible = xlSheetVeryHidden

    If GetSetting("Appearance", "") = "" Then SetSetting "Appearance", "Light"
    If GetSetting("Accent", "") = "" Then SetSetting "Accent", "0A84FF"
    If GetSetting("Wallpaper", "") = "" Then SetSetting "Wallpaper", "1"
    If GetSetting("Glass", "") = "" Then SetSetting "Glass", "55"
    If GetSetting("DockSize", "") = "" Then SetSetting "DockSize", "1"
    If GetSetting("ShowDesktopIcons", "") = "" Then SetSetting "ShowDesktopIcons", "1"
    If GetSetting("Clock24", "") = "" Then SetSetting "Clock24", "1"
    If GetSetting("WiFi", "") = "" Then SetSetting "WiFi", "1"
    If GetSetting("Bluetooth", "") = "" Then SetSetting "Bluetooth", "1"
    If GetSetting("AirDrop", "") = "" Then SetSetting "AirDrop", "1"
    If GetSetting("Notifications", "") = "" Then SetSetting "Notifications", "1"
    ApplyThemeCache
End Sub

Public Function GetSetting(ByVal key As String, Optional ByVal def As String = "") As String
    Dim ws As Worksheet
    Dim r As Long
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("_Settings")
    On Error GoTo 0
    If ws Is Nothing Then GetSetting = def: Exit Function
    r = 2
    Do While Len(CStr(ws.Cells(r, 1).Value)) > 0
        If CStr(ws.Cells(r, 1).Value) = key Then
            GetSetting = CStr(ws.Cells(r, 2).Value)
            Exit Function
        End If
        r = r + 1
        If r > 5000 Then Exit Do
    Loop
    GetSetting = def
End Function

Public Sub SetSetting(ByVal key As String, ByVal value As String)
    Dim ws As Worksheet
    Dim r As Long
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("_Settings")
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    r = 2
    Do While Len(CStr(ws.Cells(r, 1).Value)) > 0
        If CStr(ws.Cells(r, 1).Value) = key Then
            If CStr(ws.Cells(r, 2).Value) <> value Then
                ws.Cells(r, 2).Value = value
                gDirty = True
            End If
            ApplyThemeCache
            Exit Sub
        End If
        r = r + 1
        If r > 5000 Then Exit Do
    Loop
    ws.Cells(r, 1).Value = key
    ws.Cells(r, 2).Value = value
    gDirty = True
    ApplyThemeCache
End Sub

Public Sub ApplyThemeCache()
    mDark = (GetSetting("Appearance", "Light") = "Dark")
    mAccent = HexToRGB(GetSetting("Accent", "0A84FF"))
    mWallpaper = CLng(Val(GetSetting("Wallpaper", "1")))
    mGlass = CLng(Val(GetSetting("Glass", "55")))
    Select Case GetSetting("DockSize", "1")
        Case "0": mDockScale = 0.82
        Case "2": mDockScale = 1.18
        Case Else: mDockScale = 1
    End Select
    mShowIcons = (GetSetting("ShowDesktopIcons", "1") = "1")
    mClock24 = (GetSetting("Clock24", "1") = "1")
End Sub

Public Function IsDark() As Boolean
    IsDark = mDark
End Function

Public Function AccentColor() As Long
    AccentColor = mAccent
End Function

Public Function WallpaperIndex() As Long
    WallpaperIndex = mWallpaper
End Function

Public Function GlassValue() As Long
    GlassValue = mGlass
End Function

Public Function DockScale() As Single
    DockScale = mDockScale
End Function

Public Function ShowDesktopIcons() As Boolean
    ShowDesktopIcons = mShowIcons
End Function

Public Function Clock24() As Boolean
    Clock24 = mClock24
End Function

Public Function HexToRGB(ByVal hexStr As String) As Long
    Dim s As String
    s = Replace(hexStr, "#", "")
    If Len(s) <> 6 Then HexToRGB = RGB(10, 132, 255): Exit Function
    On Error GoTo bad
    HexToRGB = RGB(CLng("&H" & Mid$(s, 1, 2)), CLng("&H" & Mid$(s, 3, 2)), CLng("&H" & Mid$(s, 5, 2)))
    Exit Function
bad:
    HexToRGB = RGB(10, 132, 255)
End Function

Public Function RGBToHex(ByVal c As Long) As String
    RGBToHex = UCase$(Right$("0" & Hex$(c And &HFF&), 2) & _
                       Right$("0" & Hex$((c \ 256) And &HFF&), 2) & _
                       Right$("0" & Hex$((c \ 65536) And &HFF&), 2))
End Function

Public Sub ToggleSetting(ByVal key As String)
    If GetSetting(key, "0") = "1" Then
        SetSetting key, "0"
    Else
        SetSetting key, "1"
    End If
End Sub