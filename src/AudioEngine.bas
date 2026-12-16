Option Explicit

' BGM and SE through MCI (docs/v2段階5計画.md section 3). Every file opens as type mpegvideo:
' waveaudio cannot repeat. SE play under their own alias ee_se_<AudioID>, so different ones
' overlap; the BGM has the single alias ee_bgm. Every alias opened is listed here and in the
' user's VBA settings, so one left open by a VBA reset is closed at the next open or Play.
' "close all" is never sent: it would close other MCI users in Excel too.
Private Const BgmAlias As String = "ee_bgm"
Private opened As Object           ' alias -> True while open
Private enabled As Boolean
Private bgmNow As String           ' AudioID asked of ee_bgm, "" for none, even if it failed to open
Private bgmPaused As Boolean

Private Function Mci(ByVal command As String, Optional ByRef reply As String) As Long
    Dim buffer As String
    buffer = String$(256, vbNullChar)
    Mci = mciSendStringW(StrPtr(command), StrPtr(buffer), 256, 0)
    reply = Left$(buffer, InStr(buffer, vbNullChar) - 1)
End Function

Private Function SeAlias(ByVal audioID As String) As String
    SeAlias = "ee_se_" & audioID
End Function

' Called by BeginRun after the rules are reset. A LoadScene into a scene with the same BGM
' keeps it playing (or restarts it if it ended); everything else starts it from the top.
Public Sub PrepareAudio(ByVal sceneID As String, ByVal keepMusic As Boolean)
    Dim key As Variant, row As Variant, wanted As String, alias As Variant, tried As Object
    If opened Is Nothing Then Set opened = Dict()
    ' SE of the last scene are closed; this scene opens its own.
    For Each alias In opened.Keys
        If alias <> BgmAlias Then CloseAlias CStr(alias)
    Next
    enabled = Scenes(sceneID)("AudioEnabled")
    If enabled Then wanted = CStr(Scenes(sceneID)("BGM"))
    If keepMusic And wanted = bgmNow Then
        ' Still the same BGM: PlayMusic only starts it again if it played to its end.
        If Len(wanted) > 0 Then PlayMusic wanted
    Else
        StopMusic
        If Len(wanted) > 0 Then PlayMusic wanted
    End If
    If Not enabled Then Exit Sub
    ' Each SE is tried once, however many rules play it.
    Set tried = Dict()
    For Each key In Rules.Keys
        For Each row In Rules(key)
            If row("SceneID") = sceneID And row("Action") = "PlaySE" Then
                If Not tried.Exists(row("Target")) Then
                    tried.Add row("Target"), True
                    OpenAlias SeAlias(row("Target")), CStr(row("Target"))
                End If
            End If
        Next
    Next
End Sub

' Open the file of an AudioID under an alias. A file that cannot be opened stays silent
' and is reported once, when the alias is asked for.
Private Function OpenAlias(ByVal alias As String, ByVal audioID As String) As Boolean
    Dim path As String, clip As Object
    Set clip = AudioClips(audioID)
    path = AssetPath(CStr(clip("FilePath")))
    If Mci("open """ & path & """ type mpegvideo alias " & alias) <> 0 Then
        ShowStatus "警告：音声を開けないので鳴らしません（" & audioID & ", " & path & "）"
        Exit Function
    End If
    opened(alias) = True
    RememberAliases
    Mci "setaudio " & alias & " volume to " & CLng(clip("Volume")) * 10
    OpenAlias = True
End Function

Private Sub CloseAlias(ByVal alias As String)
    Mci "close " & alias
    If opened.Exists(alias) Then opened.Remove alias
    RememberAliases
End Sub

' Plays from the top; the same SE playing again restarts.
Public Sub PlaySoundEffect(ByVal audioID As String)
    If Not enabled Then Exit Sub
    If opened.Exists(SeAlias(audioID)) Then Mci "play " & SeAlias(audioID) & " from 0"
End Sub

' The BGM already playing keeps playing; one that played to its end starts again. A file
' that failed to open is not tried again, so its warning is not repeated.
Public Sub PlayMusic(ByVal audioID As String)
    Dim mode As String
    If Not enabled Then Exit Sub
    If audioID = bgmNow Then
        If Not opened.Exists(BgmAlias) Then Exit Sub
        Mci "status " & BgmAlias & " mode", mode
        If mode = "stopped" Then StartMusic audioID, " from 0"
        Exit Sub
    End If
    StopMusic
    bgmNow = audioID
    If OpenAlias(BgmAlias, audioID) Then StartMusic audioID, ""
End Sub

Private Sub StartMusic(ByVal audioID As String, ByVal from As String)
    If AudioClips(audioID)("Loop") Then Mci "play " & BgmAlias & from & " repeat" Else Mci "play " & BgmAlias & from
End Sub

Public Sub StopMusic()
    If opened Is Nothing Then Set opened = Dict()
    If opened.Exists(BgmAlias) Then CloseAlias BgmAlias
    bgmNow = ""
    bgmPaused = False
End Sub

' Another workbook in front pauses the BGM; coming back resumes it where it was.
Public Sub PauseAudio()
    Dim mode As String
    If opened Is Nothing Then Exit Sub
    If Not opened.Exists(BgmAlias) Then Exit Sub
    Mci "status " & BgmAlias & " mode", mode
    If mode = "playing" Then
        Mci "pause " & BgmAlias
        bgmPaused = True
    End If
End Sub

Public Sub ResumeAudio()
    If Not bgmPaused Then Exit Sub
    bgmPaused = False
    If opened.Exists(BgmAlias) Then Mci "resume " & BgmAlias
End Sub

' Stop, Retry, errors, leaving Game and closing the workbook.
Public Sub CloseAudio()
    Dim alias As Variant
    On Error Resume Next
    If Not opened Is Nothing Then
        For Each alias In opened.Keys
            Mci "close " & alias
        Next
    End If
    Set opened = Dict()
    bgmNow = ""
    bgmPaused = False
    CloseRememberedAudio
End Sub

' The aliases a VBA reset forgot: kept in the user's settings, like the switched-off keys.
Public Sub CloseRememberedAudio()
    Dim names As Variant, i As Long
    On Error Resume Next
    names = Split(GetSetting("ExcelEngine", "Audio", SettingName(), ""), vbTab)
    For i = 0 To UBound(names)
        If Len(names(i)) > 0 Then
            If opened Is Nothing Then
                Mci "close " & names(i)
            ElseIf Not opened.Exists(names(i)) Then
                Mci "close " & names(i)
            End If
        End If
    Next
    RememberAliases
End Sub

Private Sub RememberAliases()
    Dim list As String, alias As Variant
    On Error Resume Next
    If Not opened Is Nothing Then
        For Each alias In opened.Keys
            list = list & IIf(Len(list) > 0, vbTab, "") & alias
        Next
    End If
    If Len(list) > 0 Then
        SaveSetting "ExcelEngine", "Audio", SettingName(), list
    Else
        DeleteSetting "ExcelEngine", "Audio", SettingName()
    End If
End Sub

' Aliases belong to one Excel process, so each process keeps its own list: another Excel
' opening the engine must not forget this one's.
Private Function SettingName() As String
    SettingName = "Opened" & GetCurrentProcessId()
End Function

' --- Test hooks -------------------------------------------------------------------------------

' MCI's mode of an alias (playing, paused, stopped ...), or "" if it is not open.
Public Function AudioState(ByVal alias As String) As String
    AudioState = AudioStatus(alias, "mode")
End Function

' Any MCI status item of an alias, such as position in milliseconds; "" if it is not open.
Public Function AudioStatus(ByVal alias As String, ByVal item As String) As String
    Dim reply As String
    If Mci("status " & alias & " " & item, reply) = 0 Then AudioStatus = reply
End Function

Public Function OpenAudioAliases() As String
    Dim alias As Variant
    If opened Is Nothing Then Exit Function
    For Each alias In opened.Keys
        OpenAudioAliases = OpenAudioAliases & IIf(Len(OpenAudioAliases) > 0, "|", "") & alias
    Next
End Function

Public Function RememberedAudio() As String
    RememberedAudio = Replace(GetSetting("ExcelEngine", "Audio", SettingName(), ""), vbTab, "|")
End Function
