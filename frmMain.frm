VERSION 5.00
Begin VB.Form frmMain 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Google Cloud Text-to-Speech v2"
   ClientHeight    =   8400
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   11400
   BeginProperty Font 
      Name            =   "Segoe UI"
      Size            =   9
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   8400
   ScaleWidth      =   11400
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer tmrTokenRefresh 
      Interval        =   60000
      Left            =   10800
      Top             =   120
   End
   Begin VB.Timer tmrPlayCheck 
      Enabled         =   0   'False
      Interval        =   200
      Left            =   10320
      Top             =   120
   End
   Begin VB.Frame fraCreds 
      Caption         =   "Credentials & Access"
      Height          =   1560
      Left            =   240
      TabIndex        =   0
      Top             =   960
      Width           =   10920
      Begin VB.CommandButton cmdRefreshToken 
         Caption         =   "Refresh Token"
         Height          =   345
         Left            =   9420
         TabIndex        =   7
         Top             =   750
         Width           =   1320
      End
      Begin VB.TextBox txtToken 
         BackColor       =   &H8000000F&
         Height          =   315
         Left            =   1320
         Locked          =   -1  'True
         TabIndex        =   6
         Top             =   765
         Width           =   7980
      End
      Begin VB.CommandButton cmdFetchVoices 
         Caption         =   "Fetch Voices"
         Height          =   345
         Left            =   9420
         TabIndex        =   5
         Top             =   285
         Width           =   1320
      End
      Begin VB.TextBox txtProjectId 
         Height          =   315
         Left            =   7140
         TabIndex        =   4
         Top             =   300
         Width           =   2160
      End
      Begin VB.TextBox txtApiKey 
         Height          =   315
         Left            =   1320
         TabIndex        =   2
         Top             =   300
         Width           =   4200
      End
      Begin VB.Label lblCredHint 
         Caption         =   "API Key fetches the voice list. OAuth token uses application_default_credentials.json + gcloud CLI."
         ForeColor       =   &H80000011&
         Height          =   240
         Left            =   180
         TabIndex        =   8
         Top             =   1170
         Width           =   10560
      End
      Begin VB.Label lblToken 
         Caption         =   "Access Token:"
         Height          =   240
         Left            =   180
         TabIndex        =   29
         Top             =   810
         Width           =   1080
      End
      Begin VB.Label lblProjectId 
         Caption         =   "Project ID (opt):"
         Height          =   240
         Left            =   5700
         TabIndex        =   3
         Top             =   345
         Width           =   1380
      End
      Begin VB.Label lblApiKey 
         Caption         =   "API Key:"
         Height          =   240
         Left            =   180
         TabIndex        =   1
         Top             =   345
         Width           =   1080
      End
   End
   Begin VB.TextBox txtInput 
      Height          =   1440
      Left            =   240
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   11
      Text            =   "frmMain.frx":0000
      Top             =   2910
      Width           =   10920
   End
   Begin VB.Frame fraFormat 
      Caption         =   "Audio Format"
      Height          =   615
      Left            =   240
      TabIndex        =   12
      Top             =   4440
      Width           =   5640
      Begin VB.OptionButton optFormat 
         Caption         =   "OGG Opus (Save only)"
         Height          =   255
         Index           =   2
         Left            =   3420
         TabIndex        =   15
         Top             =   240
         Width           =   2100
      End
      Begin VB.OptionButton optFormat 
         Caption         =   "MP3"
         Height          =   255
         Index           =   1
         Left            =   2040
         TabIndex        =   14
         Top             =   240
         Width           =   1200
      End
      Begin VB.OptionButton optFormat 
         Caption         =   "WAV (LINEAR16)"
         Height          =   255
         Index           =   0
         Left            =   180
         TabIndex        =   13
         Top             =   240
         Value           =   -1  'True
         Width           =   1680
      End
   End
   Begin VB.CommandButton cmdSample 
      Caption         =   "Sample"
      Height          =   435
      Left            =   6000
      TabIndex        =   16
      Top             =   4560
      Width           =   1170
   End
   Begin VB.CommandButton cmdReadMe 
      Caption         =   "Read README"
      Height          =   435
      Left            =   7260
      TabIndex        =   41
      Top             =   4560
      Width           =   1230
   End
   Begin VB.CommandButton cmdSaveAudio 
      Caption         =   "Save Audio..."
      Height          =   435
      Left            =   8580
      TabIndex        =   17
      Top             =   4560
      Width           =   1260
   End
   Begin VB.CommandButton cmdSpeak 
      Caption         =   "Speak"
      Default         =   -1  'True
      Height          =   435
      Left            =   9930
      TabIndex        =   18
      Top             =   4560
      Width           =   1230
   End
   Begin VB.Frame fraVoice 
      Caption         =   "Voice & Audio Configuration"
      Height          =   1380
      Left            =   240
      TabIndex        =   19
      Top             =   5160
      Width           =   10920
      Begin VB.CommandButton cmdResetSliders 
         Caption         =   "Reset Audio"
         Height          =   315
         Left            =   9360
         TabIndex        =   26
         Top             =   915
         Width           =   1440
      End
      Begin VB.HScrollBar hsbGain 
         Height          =   270
         LargeChange     =   2
         Left            =   9360
         Max             =   10
         Min             =   -10
         TabIndex        =   25
         Top             =   540
         Width           =   1440
      End
      Begin VB.HScrollBar hsbPitch 
         Height          =   270
         LargeChange     =   4
         Left            =   7680
         Max             =   20
         Min             =   -20
         TabIndex        =   24
         Top             =   540
         Width           =   1500
      End
      Begin VB.HScrollBar hsbSpeed 
         Height          =   270
         LargeChange     =   2
         Left            =   6000
         Max             =   16
         Min             =   1
         TabIndex        =   23
         Top             =   540
         Value           =   4
         Width           =   1500
      End
      Begin VB.ComboBox cboVoice 
         Height          =   345
         Left            =   3420
         Style           =   2  'Dropdown List
         TabIndex        =   22
         Top             =   525
         Width           =   2400
      End
      Begin VB.ComboBox cboGender 
         Height          =   345
         Left            =   1860
         Style           =   2  'Dropdown List
         TabIndex        =   21
         Top             =   525
         Width           =   1440
      End
      Begin VB.ComboBox cboLang 
         Height          =   345
         Left            =   180
         Style           =   2  'Dropdown List
         TabIndex        =   20
         Top             =   525
         Width           =   1560
      End
      Begin VB.Label lblVoiceInfo 
         ForeColor       =   &H80000011&
         Height          =   240
         Left            =   180
         TabIndex        =   36
         Top             =   960
         Width           =   8880
      End
      Begin VB.Label lblGain 
         Caption         =   "Gain: 0 dB"
         Height          =   225
         Left            =   9360
         TabIndex        =   35
         Top             =   270
         Width           =   1440
      End
      Begin VB.Label lblPitch 
         Caption         =   "Pitch: 0 st"
         Height          =   225
         Left            =   7680
         TabIndex        =   34
         Top             =   270
         Width           =   1500
      End
      Begin VB.Label lblSpeed 
         Caption         =   "Speed: 1.00x"
         Height          =   225
         Left            =   6000
         TabIndex        =   33
         Top             =   270
         Width           =   1500
      End
      Begin VB.Label lblVoice 
         Caption         =   "3. Voice Name"
         Height          =   225
         Left            =   3420
         TabIndex        =   32
         Top             =   270
         Width           =   2400
      End
      Begin VB.Label lblGender 
         Caption         =   "2. Gender"
         Height          =   225
         Left            =   1860
         TabIndex        =   31
         Top             =   270
         Width           =   1440
      End
      Begin VB.Label lblLang 
         Caption         =   "1. Locale / Lang"
         Height          =   225
         Left            =   180
         TabIndex        =   30
         Top             =   270
         Width           =   1560
      End
   End
   Begin VB.CheckBox chkShowJson 
      Caption         =   "Show Raw Response"
      Height          =   255
      Left            =   240
      TabIndex        =   27
      Top             =   6660
      Width           =   2160
   End
   Begin VB.CheckBox chkPrettyJson 
      Caption         =   "Pretty Print JSON"
      Height          =   255
      Left            =   2520
      TabIndex        =   28
      Top             =   6660
      Value           =   1  'Checked
      Width           =   1920
   End
   Begin VB.TextBox txtDebug 
      BackColor       =   &H8000000F&
      BeginProperty Font 
         Name            =   "Consolas"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1020
      Left            =   240
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   37
      Top             =   6960
      Width           =   10920
   End
   Begin VB.Label lblStatus 
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Ready"
      Height          =   270
      Left            =   240
      TabIndex        =   38
      Top             =   8055
      Width           =   10920
   End
   Begin VB.Label lblCharCount 
      Alignment       =   1  'Right Justify
      Caption         =   "0 / 5000 chars"
      Height          =   240
      Left            =   8760
      TabIndex        =   10
      Top             =   2640
      Width           =   2400
   End
   Begin VB.Label lblInput 
      Caption         =   "Text to Synthesize:"
      Height          =   240
      Left            =   240
      TabIndex        =   9
      Top             =   2640
      Width           =   2400
   End
   Begin VB.Label lblSubTitle 
      Caption         =   "VB6 Example - WinHTTP + JSonFast / JSonWrite + WinMM (No OCX Dependencies)"
      ForeColor       =   &H80000011&
      Height          =   255
      Left            =   240
      TabIndex        =   40
      Top             =   585
      Width           =   7800
   End
   Begin VB.Label lblTitle 
      Caption         =   "Google Cloud Text-to-Speech"
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00804000&
      Height          =   465
      Left            =   240
      TabIndex        =   39
      Top             =   120
      Width           =   6500
   End
End
Attribute VB_Name = "frmMain"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private WithEvents m_TTS As cGoogleTTS
Attribute m_TTS.VB_VarHelpID = -1
Private m_Player As cAudioPlayer

Private m_CurrentVoiceIndex As Long
Private m_CurrentLangIndex As Long

Private m_LastAudio() As Byte
Private m_HasAudio As Boolean
Private m_LastExt As String
Private m_AudioDirty As Boolean
Private m_SaveAfterSynth As Boolean
Private m_TempAudioPath As String
Private m_MinuteCount As Long

Private Sub Form_Load()
    m_CurrentVoiceIndex = -1
    m_CurrentLangIndex = -1

    Set m_TTS = New cGoogleTTS
    Set m_Player = New cAudioPlayer

    txtApiKey.Text = GetSetting(APP_REG_NAME, "Settings", "ApiKey", vbNullString)
    txtProjectId.Text = GetSetting(APP_REG_NAME, "Settings", "ProjectId", vbNullString)

    m_TTS.ApiKey = txtApiKey.Text
    m_TTS.ProjectId = txtProjectId.Text

    UpdateAudioLabels
    txtInput_Change

    If m_TTS.RefreshAccessToken() Then
        txtToken.Text = m_TTS.AccessToken
    End If

    m_TTS.LoadVoices False
End Sub

Private Sub Form_Unload(Cancel As Integer)
    tmrPlayCheck.Enabled = False
    tmrTokenRefresh.Enabled = False

    If Not (m_TTS Is Nothing) Then m_TTS.Cancel
    If Not (m_Player Is Nothing) Then m_Player.CloseAudio
    DeleteTempAudioFile

    SaveSetting APP_REG_NAME, "Settings", "ApiKey", Trim$(txtApiKey.Text)
    SaveSetting APP_REG_NAME, "Settings", "ProjectId", Trim$(txtProjectId.Text)

    Set m_Player = Nothing
    Set m_TTS = Nothing
End Sub

Private Sub cmdFetchVoices_Click()
    SaveSetting APP_REG_NAME, "Settings", "ApiKey", Trim$(txtApiKey.Text)
    m_TTS.ApiKey = txtApiKey.Text
    m_TTS.ProjectId = txtProjectId.Text

    If LenB(m_TTS.ApiKey) = 0 Then
        MsgBox "Enter a Google Cloud API Key first to fetch the voice list.", vbExclamation
        txtApiKey.SetFocus
        Exit Sub
    End If

    m_TTS.LoadVoices True
End Sub

Private Sub cmdRefreshToken_Click()
    If m_TTS.RefreshAccessToken() Then
        txtToken.Text = m_TTS.AccessToken
    Else
        MsgBox m_TTS.LastError, vbExclamation, "Access Token"
    End If
End Sub

Private Sub cmdSample_Click()
    txtInput.Text = "Google Cloud Text-to-Speech converts text into natural-sounding speech " & _
                    "across multiple languages and voices. This updated VB6 example uses " & _
                    "JSonFast, JSonWrite, WinHTTP, and WinMM with no external OCX dependencies."
End Sub

Private Sub cmdReadMe_Click()
    Dim sPath As String
    Dim F As Integer
    Dim sText As String

    On Error GoTo ErrHandler

    sPath = App.Path & "\README.txt"
    If LenB(Dir$(sPath)) = 0 Then
        MsgBox "README.txt not found in application directory.", vbExclamation
        Exit Sub
    End If

    F = FreeFile
    Open sPath For Input As #F
    sText = Input$(LOF(F), #F)
    Close #F
    F = 0

    If Len(sText) > 5000 Then
        sText = Left$(sText, 5000)
    End If

    txtInput.Text = sText

    If m_TTS.IsBusy Then m_TTS.Cancel
    If m_Player.IsPlaying Then
        m_Player.StopAudio
        tmrPlayCheck.Enabled = False
    End If

    m_SaveAfterSynth = optFormat(2).value
    StartSynthesis True
    Exit Sub

ErrHandler:
    If F <> 0 Then
        On Error Resume Next
        Close #F
    End If
    MsgBox "Failed to read README.txt: " & Err.Description, vbExclamation
End Sub

Private Sub cmdSpeak_Click()
    If m_TTS.IsBusy Then
        m_TTS.Cancel
        m_SaveAfterSynth = False
        cmdSpeak.Caption = "Speak"
        SetStatus "Synthesis cancelled."
        Exit Sub
    End If

    If m_Player.IsPlaying Then
        m_Player.StopAudio
        tmrPlayCheck.Enabled = False
        cmdSpeak.Caption = "Speak"
        SetStatus "Playback stopped."
        Exit Sub
    End If

    m_SaveAfterSynth = optFormat(2).value
    StartSynthesis
End Sub

Private Sub cmdSaveAudio_Click()
    Dim sSavePath As String

    If m_TTS.IsBusy Then Exit Sub

    If m_HasAudio And Not m_AudioDirty Then
        sSavePath = PromptSavePath(m_LastExt)
        If LenB(sSavePath) > 0 Then
            If WriteBytesToFile(sSavePath, m_LastAudio) Then
                SetStatus "Saved " & FormatBytes(UBound(m_LastAudio) + 1) & " to " & sSavePath
            Else
                MsgBox "Failed to save audio file: " & sSavePath, vbCritical
            End If
        End If
    Else
        m_SaveAfterSynth = True
        StartSynthesis
    End If
End Sub

Private Sub StartSynthesis(Optional ByVal SkipLengthPrompt As Boolean = False)
    Dim eFormat As TTSAudioFormat
    Dim dblRate As Double
    Dim dblPitch As Double
    Dim dblGain As Double

    m_TTS.ApiKey = txtApiKey.Text
    m_TTS.ProjectId = txtProjectId.Text

    If m_TTS.VoiceCount = 0 Or m_CurrentVoiceIndex < 0 Then
        MsgBox "No voices loaded. Fetch voices first.", vbExclamation
        Exit Sub
    End If

    If Not SkipLengthPrompt Then
        If Len(txtInput.Text) > 1024 And Len(txtInput.Text) <= 5000 Then
            If MsgBox("Text is " & CStr(Len(txtInput.Text)) & " characters. Large requests take longer to synthesize. Continue?", vbQuestion + vbYesNo) = vbNo Then
                m_SaveAfterSynth = False
                Exit Sub
            End If
        End If
    End If

    eFormat = SelectedFormat()
    dblRate = CDbl(hsbSpeed.value) * 0.25
    dblPitch = CDbl(hsbPitch.value)
    dblGain = CDbl(hsbGain.value)

    If m_TTS.SynthesizeAsync(txtInput.Text, m_CurrentVoiceIndex, m_CurrentLangIndex, eFormat, dblRate, dblPitch, dblGain) Then
        cmdSpeak.Caption = "Cancel"
    Else
        m_SaveAfterSynth = False
    End If
End Sub

Private Sub cboLang_Click()
    Dim i As Long
    Dim j As Long
    Dim sLang As String
    Dim sGender As String

    If cboLang.ListIndex < 0 Then Exit Sub
    sLang = cboLang.List(cboLang.ListIndex)

    cboGender.Clear
    For i = 0 To m_TTS.VoiceCount - 1
        For j = 0 To m_TTS.GetVoiceLangCount(i) - 1
            If StrComp(m_TTS.GetVoiceLangCode(i, j), sLang, vbTextCompare) = 0 Then
                sGender = m_TTS.GetVoiceGender(i)
                If Not ListHasItem(cboGender, sGender) Then
                    cboGender.AddItem sGender
                End If
                Exit For
            End If
        Next j
    Next i

    If cboGender.ListCount > 0 Then cboGender.ListIndex = 0
End Sub

Private Sub cboGender_Click()
    Dim i As Long
    Dim j As Long
    Dim sLang As String
    Dim sGender As String
    Dim sName As String

    If cboLang.ListIndex < 0 Or cboGender.ListIndex < 0 Then Exit Sub
    sLang = cboLang.List(cboLang.ListIndex)
    sGender = cboGender.List(cboGender.ListIndex)

    cboVoice.Clear
    For i = 0 To m_TTS.VoiceCount - 1
        If StrComp(m_TTS.GetVoiceGender(i), sGender, vbTextCompare) = 0 Then
            For j = 0 To m_TTS.GetVoiceLangCount(i) - 1
                If StrComp(m_TTS.GetVoiceLangCode(i, j), sLang, vbTextCompare) = 0 Then
                    sName = m_TTS.GetVoiceName(i)
                    If Not ListHasItem(cboVoice, sName) Then
                        cboVoice.AddItem sName
                    End If
                    Exit For
                End If
            Next j
        End If
    Next i

    If cboVoice.ListCount > 0 Then
        i = FindComboSubstring(cboVoice, "Neural2")
        If i < 0 Then i = FindComboSubstring(cboVoice, "Wavenet")
        If i < 0 Then i = FindComboSubstring(cboVoice, "Chirp3-HD")
        If i < 0 Then i = 0
        cboVoice.ListIndex = i
    End If
End Sub

Private Function FindComboSubstring(ByVal ctl As ComboBox, ByVal sPattern As String) As Long
    Dim i As Long
    FindComboSubstring = -1
    For i = 0 To ctl.ListCount - 1
        If InStr(1, ctl.List(i), sPattern, vbTextCompare) > 0 Then
            FindComboSubstring = i
            Exit Function
        End If
    Next i
End Function

Private Sub cboVoice_Click()
    Dim sLang As String
    Dim sGender As String
    Dim sName As String
    Dim lLangIdx As Long
    Dim sModel As String

    If cboLang.ListIndex < 0 Or cboGender.ListIndex < 0 Or cboVoice.ListIndex < 0 Then Exit Sub

    sLang = cboLang.List(cboLang.ListIndex)
    sGender = cboGender.List(cboGender.ListIndex)
    sName = cboVoice.List(cboVoice.ListIndex)

    m_CurrentVoiceIndex = m_TTS.FindVoiceIndex(sLang, sGender, sName, lLangIdx)
    m_CurrentLangIndex = lLangIdx
    m_AudioDirty = True

    If m_CurrentVoiceIndex >= 0 Then
        sModel = m_TTS.GetVoiceModelName(m_CurrentVoiceIndex)
        lblVoiceInfo.Caption = "Sample Rate: " & CStr(m_TTS.GetVoiceSampleRate(m_CurrentVoiceIndex)) & " Hz" & _
                               IIf(LenB(sModel) > 0, "  |  Model: " & sModel & " (Gemini LLM - slower)", vbNullString)
    Else
        lblVoiceInfo.Caption = vbNullString
    End If
End Sub

Private Sub cmdResetSliders_Click()
    hsbSpeed.value = 4
    hsbPitch.value = 0
    hsbGain.value = 0
    UpdateAudioLabels
    m_AudioDirty = True
End Sub

Private Sub hsbSpeed_Change()
    UpdateAudioLabels
    m_AudioDirty = True
End Sub

Private Sub hsbSpeed_Scroll()
    UpdateAudioLabels
End Sub

Private Sub hsbPitch_Change()
    UpdateAudioLabels
    m_AudioDirty = True
End Sub

Private Sub hsbPitch_Scroll()
    UpdateAudioLabels
End Sub

Private Sub hsbGain_Change()
    UpdateAudioLabels
    m_AudioDirty = True
End Sub

Private Sub hsbGain_Scroll()
    UpdateAudioLabels
End Sub

Private Sub optFormat_Click(Index As Integer)
    m_AudioDirty = True
End Sub

Private Sub txtInput_Change()
    lblCharCount.Caption = CStr(Len(txtInput.Text)) & " / 5000 chars"
    m_AudioDirty = True
End Sub

Private Sub tmrPlayCheck_Timer()
    If Not m_Player.IsPlaying Then
        tmrPlayCheck.Enabled = False
        m_Player.CloseAudio
        cmdSpeak.Caption = "Speak"
        SetStatus "Ready"
    End If
End Sub

Private Sub tmrTokenRefresh_Timer()
    m_MinuteCount = m_MinuteCount + 1
    If m_MinuteCount >= 50 Then
        m_MinuteCount = 0
        If m_TTS.RefreshAccessToken() Then
            txtToken.Text = m_TTS.AccessToken
        End If
    End If
End Sub

Private Sub m_TTS_VoicesLoaded(ByVal VoiceCount As Long)
    Dim i As Long
    Dim j As Long
    Dim sLang As String

    cboLang.Clear
    cboGender.Clear
    cboVoice.Clear
    m_CurrentVoiceIndex = -1
    m_CurrentLangIndex = -1

    For i = 0 To VoiceCount - 1
        For j = 0 To m_TTS.GetVoiceLangCount(i) - 1
            sLang = m_TTS.GetVoiceLangCode(i, j)
            If Not ListHasItem(cboLang, sLang) Then
                cboLang.AddItem sLang
            End If
        Next j
    Next i

    If cboLang.ListCount > 0 Then
        For i = 0 To cboLang.ListCount - 1
            If UCase$(cboLang.List(i)) = "EN-US" Then
                cboLang.ListIndex = i
                Exit Sub
            End If
        Next i
        cboLang.ListIndex = 0
    End If
End Sub

Private Sub m_TTS_AudioReady(ByRef AudioBytes() As Byte, ByVal FormatExt As String, ByVal ElapsedMs As Long)
    Dim sSavePath As String
    Dim lSize As Long

    m_LastAudio = AudioBytes
    m_LastExt = FormatExt
    m_HasAudio = True
    m_AudioDirty = False
    lSize = UBound(m_LastAudio) - LBound(m_LastAudio) + 1

    txtToken.Text = m_TTS.AccessToken

    If m_SaveAfterSynth Then
        m_SaveAfterSynth = False
        cmdSpeak.Caption = "Speak"
        sSavePath = PromptSavePath(FormatExt)
        If LenB(sSavePath) > 0 Then
            If WriteBytesToFile(sSavePath, m_LastAudio) Then
                SetStatus "Saved " & FormatBytes(lSize) & " (" & CStr(ElapsedMs) & " ms) -> " & sSavePath
            Else
                MsgBox "Failed to save audio file: " & sSavePath, vbCritical
            End If
        Else
            SetStatus "Synthesized " & FormatBytes(lSize) & " (" & CStr(ElapsedMs) & " ms)."
        End If
        Exit Sub
    End If

    m_Player.StopAudio
    DeleteTempAudioFile

    m_TempAudioPath = GetTempFolder() & "gctts_preview." & FormatExt
    If Not WriteBytesToFile(m_TempAudioPath, m_LastAudio) Then
        cmdSpeak.Caption = "Speak"
        MsgBox "Unable to write temp audio file: " & m_TempAudioPath, vbCritical
        Exit Sub
    End If

    If m_Player.PlayFile(m_TempAudioPath) Then
        cmdSpeak.Caption = "Stop"
        tmrPlayCheck.Enabled = True
        SetStatus "Playing " & UCase$(FormatExt) & " (" & FormatBytes(lSize) & ", " & CStr(ElapsedMs) & " ms)"
    Else
        cmdSpeak.Caption = "Speak"
        MsgBox "Playback failed: " & m_Player.LastError, vbExclamation
        SetStatus "Playback failed."
    End If
End Sub

Private Sub m_TTS_RequestError(ByVal ErrorMessage As String)
    m_SaveAfterSynth = False
    cmdSpeak.Caption = "Speak"
    SetStatus "Error: " & Replace$(ErrorMessage, vbCrLf, " ")
    MsgBox ErrorMessage, vbExclamation, "Google Cloud TTS"
End Sub

Private Sub m_TTS_StatusChanged(ByVal StatusText As String)
    SetStatus StatusText
End Sub

Private Sub m_TTS_RawResponse(ByVal Headers As String, ByVal Body As String)
    Dim oFmt As JSonFast
    Dim sDisplay As String

    If chkShowJson.value = vbUnchecked Then Exit Sub

    If chkPrettyJson.value = vbChecked And LenB(Body) > 0 Then
        On Error Resume Next
        Set oFmt = New JSonFast
        sDisplay = oFmt.PrettyPrint(Body, 2)
        On Error GoTo 0
        If LenB(sDisplay) = 0 Then sDisplay = Body
    Else
        sDisplay = Body
    End If

    If Len(sDisplay) > 32000 Then
        sDisplay = Left$(sDisplay, 32000) & vbCrLf & "... (truncated for display)"
    End If

    txtDebug.Text = Headers & vbCrLf & sDisplay
End Sub

Private Sub UpdateAudioLabels()
    lblSpeed.Caption = "Speed: " & Format$(hsbSpeed.value * 0.25, "0.00") & "x"
    lblPitch.Caption = "Pitch: " & CStr(hsbPitch.value) & " st"
    lblGain.Caption = "Gain: " & CStr(hsbGain.value) & " dB"
End Sub

Private Function SelectedFormat() As TTSAudioFormat
    If optFormat(0).value Then
        SelectedFormat = TTS_FORMAT_WAV
    ElseIf optFormat(1).value Then
        SelectedFormat = TTS_FORMAT_MP3
    Else
        SelectedFormat = TTS_FORMAT_OGG
    End If
End Function

Private Function PromptSavePath(ByVal sExt As String) As String
    Dim sFilter As String
    Select Case LCase$(sExt)
        Case "wav"
            sFilter = "WAV Audio (*.wav)|*.wav|All Files (*.*)|*.*"
        Case "mp3"
            sFilter = "MP3 Audio (*.mp3)|*.mp3|All Files (*.*)|*.*"
        Case Else
            sFilter = "OGG Opus Audio (*.ogg)|*.ogg|All Files (*.*)|*.*"
    End Select
    PromptSavePath = GetSaveFilePath(Me.hWnd, "speech." & sExt, sFilter, sExt)
End Function

Private Function ListHasItem(ByVal ctl As ComboBox, ByVal sText As String) As Boolean
    Dim i As Long
    For i = 0 To ctl.ListCount - 1
        If StrComp(ctl.List(i), sText, vbTextCompare) = 0 Then
            ListHasItem = True
            Exit Function
        End If
    Next i
End Function

Private Function GetTempFolder() As String
    Dim sDir As String
    sDir = Trim$(Environ$("TEMP"))
    If LenB(sDir) = 0 Then sDir = Trim$(Environ$("TMP"))
    If LenB(sDir) = 0 Then sDir = App.path
    If Right$(sDir, 1) <> "\" Then sDir = sDir & "\"
    GetTempFolder = sDir
End Function

Private Sub DeleteTempAudioFile()
    If LenB(m_TempAudioPath) = 0 Then Exit Sub
    On Error Resume Next
    If LenB(Dir$(m_TempAudioPath)) > 0 Then
        Kill m_TempAudioPath
    End If
    m_TempAudioPath = vbNullString
End Sub

Private Sub SetStatus(ByVal sText As String)
    lblStatus.Caption = sText
End Sub
