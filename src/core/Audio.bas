Attribute VB_Name = "Audio"
Option Explicit

' Real audio playback for CellOS Music.
' Generates small PCM WAV loops on first use and plays them with Windows Media Player.

Private Const AUDIO_TRACKS As Long = 4
Private Const AUDIO_SR As Long = 11025
Private Const NOTE_MS As Long = 300

Private gPlayer As Object
Private gTrackIdx As Long
Private gReady As Boolean
Private gTrackNames(1 To AUDIO_TRACKS) As String
Private gTrackFiles(1 To AUDIO_TRACKS) As String

Private Sub TrackNamesInit()
    gTrackNames(1) = "Golden Gate"
    gTrackNames(2) = "Liquid Glass"
    gTrackNames(3) = "Neon Drive"
    gTrackNames(4) = "Morning Light"
End Sub

Private Function MusicFolder() As String
    Dim p As String
    p = Environ$("APPDATA")
    If p = "" Then p = Environ$("USERPROFILE") & "\AppData\Roaming"
    MusicFolder = p & "\CellOS\Music"
End Function

Public Sub AudioEnsureTracks()
    Dim folder As String, i As Long, notes() As Long
    If gReady Then Exit Sub
    TrackNamesInit
    folder = MusicFolder()
    Dim parent As String
    parent = Left$(folder, InStrRev(folder, "\") - 1)
    On Error Resume Next
    If Dir(parent, vbDirectory) = "" Then MkDir parent
    If Dir(folder, vbDirectory) = "" Then MkDir folder
    On Error GoTo 0
    For i = 1 To AUDIO_TRACKS
        gTrackFiles(i) = folder & "\track" & CStr(i) & ".wav"
        If Dir(gTrackFiles(i)) = "" Then
            TrackNotes i, notes
            SynthWav gTrackFiles(i), notes, i Mod 2
        End If
    Next i
    If gTrackIdx = 0 Then gTrackIdx = 1
    gReady = True
End Sub

Private Sub TrackNotes(ByVal idx As Long, ByRef notes() As Long)
    Select Case idx
        Case 1
            notes = SplitNotes("60,64,67,72,71,67,64,59,60,64,67,72,76,72,67,64,57,60,64,69,67,64,60,57,60,64,67,72,79,76,72,67")
        Case 2
            notes = SplitNotes("57,60,64,69,67,64,60,57,59,62,67,71,69,67,62,59,55,59,62,67,64,62,59,55,57,60,64,69,72,69,64,60")
        Case 3
            notes = SplitNotes("57,60,64,67,64,60,59,62,55,59,62,65,62,59,57,60,53,57,60,64,60,57,55,58,57,60,64,67,69,67,64,60")
        Case Else
            notes = SplitNotes("60,62,64,65,67,69,71,72,71,69,67,65,64,62,60,59,57,59,60,62,64,65,67,64,62,60,59,57,60,64,67,72")
    End Select
End Sub

Private Function SplitNotes(ByVal s As String) As Long()
    Dim parts() As String, out() As Long, i As Long
    parts = Split(s, ",")
    ReDim out(LBound(parts) To UBound(parts))
    For i = LBound(parts) To UBound(parts)
        out(i) = CLng(Val(parts(i)))
    Next i
    SplitNotes = out
End Function

Private Sub SynthWav(ByVal path As String, ByRef notes() As Long, ByVal waveType As Long)
    Dim nNotes As Long, noteLen As Long, total As Long, i As Long, j As Long, k As Long
    Dim data() As Byte, fq As Double, t As Double, env As Double, s As Double
    Dim dur As Double, f As Long, tmp As Long, i16 As Integer
    Const PI2 As Double = 6.28318530717959

    nNotes = UBound(notes) - LBound(notes) + 1
    noteLen = CLng(AUDIO_SR * NOTE_MS / 1000)
    total = nNotes * noteLen
    ReDim data(0 To total - 1)
    dur = NOTE_MS / 1000

    For i = 0 To nNotes - 1
        fq = 440# * (2 ^ ((notes(LBound(notes) + i) - 69) / 12))
        For j = 0 To noteLen - 1
            t = j / AUDIO_SR
            env = 1
            If t < 0.012 Then env = t / 0.012
            If t > dur - 0.06 Then env = (dur - t) / 0.06
            If env < 0 Then env = 0
            s = Sin(PI2 * fq * t)
            If waveType = 1 Then
                s = s * 0.7 + Sin(PI2 * fq * 2 * t) * 0.2 + Sin(PI2 * fq * 3 * t) * 0.1
            Else
                s = s * 0.85 + Sin(PI2 * fq * 1.5 * t) * 0.15
            End If
            s = s * env * 0.78
            k = i * noteLen + j
            data(k) = CByte(Application.Max(0, Application.Min(255, 128 + s * 120)))
        Next j
    Next i

    f = FreeFile
    Open path For Binary As #f
    Put #f, 1, "RIFF"
    tmp = 36 + total
    Put #f, , tmp
    Put #f, , "WAVE"
    Put #f, , "fmt "
    tmp = 16
    Put #f, , tmp
    i16 = 1
    Put #f, , i16
    i16 = 1
    Put #f, , i16
    tmp = AUDIO_SR
    Put #f, , tmp
    Put #f, , tmp
    i16 = 1
    Put #f, , i16
    i16 = 8
    Put #f, , i16
    Put #f, , "data"
    tmp = total
    Put #f, , tmp
    Put #f, , data
    Close #f
End Sub

Private Sub AudioEnsurePlayer()
    If Not gPlayer Is Nothing Then Exit Sub
    On Error Resume Next
    Set gPlayer = CreateObject("WMPlayer.OCX")
    On Error GoTo 0
End Sub

Public Sub AudioPlayIdx(ByVal idx As Long)
    If idx < 1 Or idx > AUDIO_TRACKS Then Exit Sub
    gTrackIdx = idx
    AudioEnsureTracks
    If gBuildMode Then Exit Sub
    AudioEnsurePlayer
    If gPlayer Is Nothing Then Exit Sub
    On Error Resume Next
    gPlayer.settings.setMode "loop", True
    gPlayer.URL = gTrackFiles(gTrackIdx)
    gPlayer.settings.volume = CLng(Val(GetSetting("Volume", "60")))
    gPlayer.controls.play
    On Error GoTo 0
End Sub

Public Sub AudioTogglePlay()
    AudioEnsureTracks
    If gBuildMode Then Exit Sub
    AudioEnsurePlayer
    If gPlayer Is Nothing Then
        AudioPlayIdx gTrackIdx
        Exit Sub
    End If
    On Error Resume Next
    If gPlayer.playState = 3 Then
        gPlayer.controls.pause
    ElseIf gPlayer.playState = 2 Then
        gPlayer.controls.play
    Else
        gPlayer.URL = gTrackFiles(gTrackIdx)
        gPlayer.controls.play
    End If
    On Error GoTo 0
End Sub

Public Sub AudioPause()
    If gPlayer Is Nothing Then Exit Sub
    On Error Resume Next
    If gPlayer.playState = 3 Then gPlayer.controls.pause
    On Error GoTo 0
End Sub

Public Sub AudioStop()
    If gPlayer Is Nothing Then Exit Sub
    On Error Resume Next
    gPlayer.controls.stop
    On Error GoTo 0
End Sub

Public Sub AudioNext()
    AudioPlayIdx IIf(gTrackIdx >= AUDIO_TRACKS, 1, gTrackIdx + 1)
End Sub

Public Sub AudioPrev()
    AudioPlayIdx IIf(gTrackIdx <= 1, AUDIO_TRACKS, gTrackIdx - 1)
End Sub

Public Function AudioTrackName() As String
    AudioEnsureTracks
    AudioTrackName = gTrackNames(gTrackIdx)
End Function

Public Function AudioTrackNameAt(ByVal idx As Long) As String
    TrackNamesInit
    If idx < 1 Or idx > AUDIO_TRACKS Then Exit Function
    AudioTrackNameAt = gTrackNames(idx)
End Function

Public Function AudioTrackIndex() As Long
    AudioEnsureTracks
    AudioTrackIndex = gTrackIdx
End Function

Public Function AudioIsPlaying() As Boolean
    If gPlayer Is Nothing Then Exit Function
    On Error Resume Next
    AudioIsPlaying = (gPlayer.playState = 3)
    On Error GoTo 0
End Function

Public Function AudioPosition() As Double
    If gPlayer Is Nothing Then Exit Function
    On Error Resume Next
    AudioPosition = CDbl(gPlayer.controls.currentPosition)
    On Error GoTo 0
End Function

Public Function AudioLength() As Double
    If gPlayer Is Nothing Then Exit Function
    On Error Resume Next
    AudioLength = CDbl(gPlayer.currentMedia.duration)
    On Error GoTo 0
End Function

Public Sub AudioVolumeDelta(ByVal delta As Long)
    Dim v As Long
    v = CLng(Val(GetSetting("Volume", "60"))) + delta
    If v < 0 Then v = 0
    If v > 100 Then v = 100
    SetSetting "Volume", CStr(v)
    If Not gPlayer Is Nothing Then
        On Error Resume Next
        gPlayer.settings.volume = v
        On Error GoTo 0
    End If
End Sub

Public Function AudioVolume() As Long
    AudioVolume = CLng(Val(GetSetting("Volume", "60")))
End Function

Public Sub AudioShutdown()
    On Error Resume Next
    If Not gPlayer Is Nothing Then
        gPlayer.controls.stop
        Set gPlayer = Nothing
    End If
    On Error GoTo 0
End Sub
