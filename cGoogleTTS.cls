VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cGoogleTTS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Enum TTSAudioFormat
    TTS_FORMAT_WAV = 0
    TTS_FORMAT_MP3 = 1
    TTS_FORMAT_OGG = 2
End Enum

Private Type TTSVoiceRec
    LangCount   As Long
    LangCodes() As String
    Name        As String
    Gender      As String
    SampleRate  As Long
    ModelName   As String
End Type

Private Declare Function SetEnvironmentVariableW Lib "kernel32" ( _
    ByVal lpName As Long, _
    ByVal lpValue As Long) As Long

Private Declare Sub RtlMoveMemory Lib "kernel32" ( _
    ByRef Destination As Any, _
    ByRef Source As Any, _
    ByVal Length As Long)

Private Declare Function GetTickCount Lib "kernel32" () As Long

Private Declare Function MultiByteToWideChar Lib "kernel32" ( _
    ByVal CodePage As Long, _
    ByVal dwFlags As Long, _
    ByVal lpMultiByteStr As Long, _
    ByVal cbMultiByte As Long, _
    ByVal lpWideCharStr As Long, _
    ByVal cchWideChar As Long) As Long

Private Declare Function CryptStringToBinaryW Lib "crypt32.dll" ( _
    ByVal pszString As Long, _
    ByVal cchString As Long, _
    ByVal dwFlags As Long, _
    ByVal pbBinary As Long, _
    ByRef pcbBinary As Long, _
    ByVal pdwSkip As Long, _
    ByVal pdwFlags As Long) As Long

Private Const CP_UTF8 As Long = 65001&
Private Const CRYPT_STRING_BASE64 As Long = &H1&
Private Const DEFAULT_GEMINI_MODEL As String = "gemini-2.5-flash-tts"

Public Event VoicesLoaded(ByVal VoiceCount As Long)
Public Event AudioReady(ByRef AudioBytes() As Byte, ByVal FormatExt As String, ByVal ElapsedMs As Long)
Public Event RequestError(ByVal ErrorMessage As String)
Public Event StatusChanged(ByVal StatusText As String)
Public Event RawResponse(ByVal Headers As String, ByVal Body As String)

Private WithEvents m_HttpTTS As WinHttpRequest

Private m_TtsBytes() As Byte
Private m_TtsCap As Long
Private m_TtsLen As Long
Private m_HttpStatus As Long
Private m_StartTick As Long

Private m_Voices() As TTSVoiceRec
Private m_VoiceCount As Long

Private m_ApiKey As String
Private m_ProjectId As String
Private m_AccessToken As String
Private m_VoicesCachePath As String
Private m_LastError As String

Private m_PendingPayload() As Byte
Private m_PendingFormat As TTSAudioFormat
Private m_PendingModelName As String
Private m_RetryCount As Long
Private m_IsBusy As Boolean

Private Sub Class_Initialize()
    m_VoicesCachePath = App.Path & "\voices.dat"
End Sub

Private Sub Class_Terminate()
    Cancel
End Sub

Public Property Get ApiKey() As String
    ApiKey = m_ApiKey
End Property

Public Property Let ApiKey(ByVal sValue As String)
    m_ApiKey = Trim$(sValue)
End Property

Public Property Get ProjectId() As String
    ProjectId = m_ProjectId
End Property

Public Property Let ProjectId(ByVal sValue As String)
    m_ProjectId = Trim$(sValue)
End Property

Public Property Get AccessToken() As String
    AccessToken = m_AccessToken
End Property

Public Property Let AccessToken(ByVal sValue As String)
    m_AccessToken = Trim$(sValue)
End Property

Public Property Get VoicesCachePath() As String
    VoicesCachePath = m_VoicesCachePath
End Property

Public Property Let VoicesCachePath(ByVal sValue As String)
    m_VoicesCachePath = Trim$(sValue)
End Property

Public Property Get VoiceCount() As Long
    VoiceCount = m_VoiceCount
End Property

Public Property Get IsBusy() As Boolean
    IsBusy = m_IsBusy
End Property

Public Property Get LastError() As String
    LastError = m_LastError
End Property

Public Function GetVoiceName(ByVal VoiceIndex As Long) As String
    If VoiceIndex < 0 Or VoiceIndex >= m_VoiceCount Then Exit Function
    GetVoiceName = m_Voices(VoiceIndex).Name
End Function

Public Function GetVoiceGender(ByVal VoiceIndex As Long) As String
    If VoiceIndex < 0 Or VoiceIndex >= m_VoiceCount Then Exit Function
    GetVoiceGender = m_Voices(VoiceIndex).Gender
End Function

Public Function GetVoiceSampleRate(ByVal VoiceIndex As Long) As Long
    If VoiceIndex < 0 Or VoiceIndex >= m_VoiceCount Then Exit Function
    GetVoiceSampleRate = m_Voices(VoiceIndex).SampleRate
End Function

Public Function GetVoiceModelName(ByVal VoiceIndex As Long) As String
    If VoiceIndex < 0 Or VoiceIndex >= m_VoiceCount Then Exit Function
    GetVoiceModelName = m_Voices(VoiceIndex).ModelName
End Function

Public Function GetVoiceLangCount(ByVal VoiceIndex As Long) As Long
    If VoiceIndex < 0 Or VoiceIndex >= m_VoiceCount Then Exit Function
    GetVoiceLangCount = m_Voices(VoiceIndex).LangCount
End Function

Public Function GetVoiceLangCode(ByVal VoiceIndex As Long, ByVal LangIndex As Long) As String
    If VoiceIndex < 0 Or VoiceIndex >= m_VoiceCount Then Exit Function
    With m_Voices(VoiceIndex)
        If LangIndex < 0 Or LangIndex >= .LangCount Then Exit Function
        GetVoiceLangCode = .LangCodes(LangIndex)
    End With
End Function

Public Function FindVoiceIndex( _
    ByVal sLangCode As String, _
    ByVal sGender As String, _
    ByVal sVoiceName As String, _
    Optional ByRef OutLangIndex As Long = 0) As Long

    Dim i As Long
    Dim j As Long

    FindVoiceIndex = -1
    OutLangIndex = -1

    For i = 0 To m_VoiceCount - 1
        With m_Voices(i)
            If StrComp(.Name, sVoiceName, vbTextCompare) = 0 And _
               StrComp(.Gender, sGender, vbTextCompare) = 0 Then
                For j = 0 To .LangCount - 1
                    If StrComp(.LangCodes(j), sLangCode, vbTextCompare) = 0 Then
                        FindVoiceIndex = i
                        OutLangIndex = j
                        Exit Function
                    End If
                Next j
            End If
        End With
    Next i
End Function

Public Function RefreshAccessToken(Optional ByVal AuthFilePath As String = vbNullString) As Boolean
    Dim sPath As String
    Dim sOut As String
    Dim lExitCode As Long
    Dim lPos As Long

    On Error GoTo ErrHandler

    m_LastError = vbNullString
    sPath = Trim$(AuthFilePath)
    If LenB(sPath) = 0 Then
        sPath = App.Path & "\application_default_credentials.json"
    End If

    If LenB(Dir$(sPath)) = 0 Then
        m_LastError = "Credential file not found: " & sPath
        RaiseEvent StatusChanged(m_LastError)
        Exit Function
    End If

    If SetEnvironmentVariableW(StrPtr("GOOGLE_APPLICATION_CREDENTIALS"), StrPtr(sPath)) = 0 Then
        m_LastError = "Failed to set GOOGLE_APPLICATION_CREDENTIALS environment variable."
        RaiseEvent StatusChanged(m_LastError)
        Exit Function
    End If

    RaiseEvent StatusChanged("Generating access token via gcloud...")
    sOut = Pipe_RunSync("gcloud auth print-access-token", True, True, PIPE_ENC_AUTO, 15000, True, vbNullString, lExitCode)

    If LenB(sOut) = 0 Then
        m_LastError = "Empty output from gcloud auth print-access-token."
        RaiseEvent StatusChanged(m_LastError)
        Exit Function
    End If

    If InStr(1, sOut, "is not recognized", vbTextCompare) > 0 Then
        m_LastError = "Google Cloud SDK (gcloud) is not installed or not on PATH."
        RaiseEvent StatusChanged(m_LastError)
        Exit Function
    End If

    lPos = InStr(sOut, vbCrLf)
    If lPos > 0 Then sOut = Left$(sOut, lPos - 1)
    lPos = InStr(sOut, vbLf)
    If lPos > 0 Then sOut = Left$(sOut, lPos - 1)
    lPos = InStr(sOut, "....")
    If lPos > 0 Then sOut = Left$(sOut, lPos - 1)
    sOut = Trim$(sOut)

    If lExitCode <> 0 Or UCase$(Left$(sOut, 6)) = "ERROR:" Or LenB(sOut) = 0 Then
        m_LastError = "gcloud failed (exit " & CStr(lExitCode) & "): " & sOut
        RaiseEvent StatusChanged(m_LastError)
        Exit Function
    End If

    m_AccessToken = sOut
    RaiseEvent StatusChanged("Access token ready.")
    RefreshAccessToken = True
    Exit Function

ErrHandler:
    m_LastError = "Token refresh failed: " & Err.Description
    RaiseEvent StatusChanged(m_LastError)
End Function

Public Function LoadVoices(Optional ByVal ForceRefresh As Boolean = False) As Boolean
    Dim oHttp As WinHttpRequest
    Dim bytResp() As Byte
    Dim sLastUpdated As String
    Dim bNeedFetch As Boolean
    Dim bFetched As Boolean

    On Error GoTo ErrHandler

    m_LastError = vbNullString
    If LenB(m_VoicesCachePath) = 0 Then
        m_VoicesCachePath = App.Path & "\voices.dat"
    End If

    If ForceRefresh Then
        bNeedFetch = True
    ElseIf LenB(Dir$(m_VoicesCachePath)) = 0 Then
        bNeedFetch = True
    ElseIf FileLen(m_VoicesCachePath) < 1000 Then
        bNeedFetch = True
    Else
        sLastUpdated = GetSetting(APP_REG_NAME, "Settings", "VoicesUpdated", vbNullString)
        If sLastUpdated <> Format$(Date, "yyyy-mm-dd") Then
            bNeedFetch = True
        End If
    End If

    If bNeedFetch And LenB(m_ApiKey) > 0 Then
        RaiseEvent StatusChanged("Fetching voice list from Google Cloud...")
        Set oHttp = New WinHttpRequest
        oHttp.SetTimeouts 5000, 10000, 15000, 30000
        oHttp.Open "GET", VOICES_URL & "?key=" & m_ApiKey, False
        oHttp.Send

        bytResp = oHttp.ResponseBody
        If oHttp.Status = 200 Then
            WriteBytesToFile m_VoicesCachePath, bytResp
            SaveSetting APP_REG_NAME, "Settings", "VoicesUpdated", Format$(Date, "yyyy-mm-dd")
            If ParseVoicesBytes(bytResp) Then
                bFetched = True
                LoadVoices = True
                RaiseEvent StatusChanged("Loaded " & CStr(m_VoiceCount) & " voices from API.")
                Exit Function
            End If
        Else
            m_LastError = FormatApiError(bytResp, oHttp.Status, oHttp.StatusText)
            RaiseEvent RequestError(m_LastError)
        End If
    End If

    If Not bFetched Then
        If ReadBytesFromFile(m_VoicesCachePath, bytResp) Then
            If ParseVoicesBytes(bytResp) Then
                LoadVoices = True
                RaiseEvent StatusChanged("Loaded " & CStr(m_VoiceCount) & " cached voices.")
                Exit Function
            End If
        End If
    End If

    ' Fallback default voice if API and cache are unavailable
    If ParseVoicesBytes(GetFallbackVoicesBytes()) Then
        LoadVoices = True
        RaiseEvent StatusChanged("Loaded default fallback voice (no API key or cache).")
    End If
    Exit Function

ErrHandler:
    m_LastError = "Error loading voices: " & Err.Description
    RaiseEvent StatusChanged(m_LastError)

    If ReadBytesFromFile(m_VoicesCachePath, bytResp) Then
        If ParseVoicesBytes(bytResp) Then
            LoadVoices = True
            Exit Function
        End If
    End If
    If ParseVoicesBytes(GetFallbackVoicesBytes()) Then
        LoadVoices = True
    End If
End Function

Public Function ParseVoicesBytes(ByRef bytJson() As Byte) As Boolean
    Dim oJson As JSonFast
    Dim lTotal As Long
    Dim lIdx As Long
    Dim itemIdx As Long
    Dim nameIdx As Long
    Dim genderIdx As Long
    Dim rateIdx As Long
    Dim langsIdx As Long
    Dim langChild As Long
    Dim lLangCap As Long

    On Error GoTo ErrHandler

    Set oJson = New JSonFast
    oJson.ParseBytes bytJson

    If Not oJson.Exists("voices") Then
        m_LastError = "Voice response missing 'voices' array."
        Exit Function
    End If

    lTotal = oJson.GetArrayCount("voices")
    If lTotal <= 0 Then
        m_LastError = "No voices returned in response."
        Exit Function
    End If

    ReDim m_Voices(0 To lTotal - 1) As TTSVoiceRec
    m_VoiceCount = 0

    itemIdx = oJson.EnumerateArray("voices")
    Do While itemIdx <> -1
        With m_Voices(m_VoiceCount)
            nameIdx = oJson.GetObjectValue(itemIdx, "name")
            If nameIdx <> -1 Then .Name = oJson.GetValueString(nameIdx)

            genderIdx = oJson.GetObjectValue(itemIdx, "ssmlGender")
            If genderIdx <> -1 Then .Gender = oJson.GetValueString(genderIdx)

            rateIdx = oJson.GetObjectValue(itemIdx, "naturalSampleRateHertz")
            If rateIdx <> -1 Then .SampleRate = CLng(Val(oJson.GetValueString(rateIdx)))

            .LangCount = 0
            lLangCap = 2
            ReDim .LangCodes(0 To lLangCap - 1) As String

            langsIdx = oJson.GetObjectValue(itemIdx, "languageCodes")
            If langsIdx <> -1 Then
                langChild = oJson.GetFirstChild(langsIdx)
                Do While langChild <> -1
                    If .LangCount >= lLangCap Then
                        lLangCap = lLangCap * 2
                        ReDim Preserve .LangCodes(0 To lLangCap - 1) As String
                    End If
                    .LangCodes(.LangCount) = oJson.GetValueString(langChild)
                    .LangCount = .LangCount + 1
                    langChild = oJson.GetNextSibling(langChild)
                Loop
            End If

            If .LangCount > 0 Then
                ReDim Preserve .LangCodes(0 To .LangCount - 1) As String
            Else
                ReDim .LangCodes(0 To 0) As String
                .LangCodes(0) = "en-US"
                .LangCount = 1
            End If

            ' Bare voice names (no "-") belong to Gemini / Chirp models
            If InStr(1, .Name, "-", vbBinaryCompare) = 0 And LenB(.Name) > 0 Then
                .ModelName = DEFAULT_GEMINI_MODEL
            End If
        End With

        m_VoiceCount = m_VoiceCount + 1
        itemIdx = oJson.GetNextSibling(itemIdx)
    Loop

    If m_VoiceCount > 0 Then
        If m_VoiceCount < lTotal Then
            ReDim Preserve m_Voices(0 To m_VoiceCount - 1) As TTSVoiceRec
        End If
        ParseVoicesBytes = True
        RaiseEvent VoicesLoaded(m_VoiceCount)
    End If
    Exit Function

ErrHandler:
    m_LastError = "Failed to parse voice list: " & Err.Description
End Function

Public Function SynthesizeAsync( _
    ByVal sText As String, _
    ByVal VoiceIndex As Long, _
    ByVal LangIndex As Long, _
    ByVal eFormat As TTSAudioFormat, _
    ByVal dblRate As Double, _
    ByVal dblPitch As Double, _
    ByVal dblGain As Double) As Boolean

    Dim oWriter As JSonWrite
    Dim sLangCode As String
    Dim sVoiceName As String
    Dim sGender As String
    Dim sModel As String
    Dim lSampleRate As Long
    Dim sEncoding As String

    On Error GoTo ErrHandler

    m_LastError = vbNullString

    If m_IsBusy Then
        m_LastError = "A synthesis request is already in progress."
        RaiseEvent RequestError(m_LastError)
        Exit Function
    End If

    If LenB(Trim$(sText)) = 0 Then
        m_LastError = "Please enter text to synthesize."
        RaiseEvent RequestError(m_LastError)
        Exit Function
    End If

    If Len(sText) > 5000 Then
        m_LastError = "Input exceeds the 5,000-character limit."
        RaiseEvent RequestError(m_LastError)
        Exit Function
    End If

    If VoiceIndex < 0 Or VoiceIndex >= m_VoiceCount Then
        m_LastError = "No valid voice is selected."
        RaiseEvent RequestError(m_LastError)
        Exit Function
    End If

    If LenB(m_AccessToken) = 0 Then
        If Not RefreshAccessToken() Then
            m_LastError = "No access token available. Check application_default_credentials.json and gcloud."
            RaiseEvent RequestError(m_LastError)
            Exit Function
        End If
    End If

    With m_Voices(VoiceIndex)
        If LangIndex < 0 Or LangIndex >= .LangCount Then LangIndex = 0
        sLangCode = .LangCodes(LangIndex)
        sVoiceName = .Name
        sGender = .Gender
        lSampleRate = .SampleRate
        sModel = .ModelName
    End With

    Select Case eFormat
        Case TTS_FORMAT_WAV
            sEncoding = "LINEAR16"
        Case TTS_FORMAT_MP3
            sEncoding = "MP3"
        Case Else
            sEncoding = "OGG_OPUS"
    End Select

    Set oWriter = New JSonWrite
    oWriter.BeginObject
        oWriter.WriteKey "input"
        oWriter.BeginObject
            oWriter.AddString "text", sText
        oWriter.EndObject

        oWriter.WriteKey "voice"
        oWriter.BeginObject
            oWriter.AddString "languageCode", sLangCode
            oWriter.AddString "name", sVoiceName
            oWriter.AddString "ssmlGender", sGender
            If LenB(sModel) > 0 Then
                oWriter.AddString "modelName", sModel
            End If
        oWriter.EndObject

        oWriter.WriteKey "audioConfig"
        oWriter.BeginObject
            oWriter.AddString "audioEncoding", sEncoding
            oWriter.Add "speakingRate", dblRate
            oWriter.Add "pitch", dblPitch
            oWriter.Add "volumeGainDb", dblGain
            If lSampleRate > 0 Then
                oWriter.AddLong "sampleRateHertz", lSampleRate
            End If
        oWriter.EndObject
    oWriter.EndObject

    m_PendingPayload = oWriter.ToUtf8Bytes()
    m_PendingFormat = eFormat
    m_PendingModelName = sModel
    m_RetryCount = 0

    SynthesizeAsync = SendPendingRequest()
    Exit Function

ErrHandler:
    m_IsBusy = False
    m_LastError = "Failed to start TTS request: " & Err.Description
    RaiseEvent RequestError(m_LastError)
End Function

Public Sub Cancel()
    On Error Resume Next
    If m_IsBusy And Not (m_HttpTTS Is Nothing) Then
        m_HttpTTS.Abort
    End If
    Set m_HttpTTS = Nothing
    m_IsBusy = False
End Sub

Private Function SendPendingRequest() As Boolean
    On Error GoTo ErrHandler

    If m_HttpTTS Is Nothing Then
        Set m_HttpTTS = New WinHttpRequest
    End If
    m_HttpTTS.SetProxy 1
    m_HttpTTS.SetTimeouts 5000, 10000, 15000, IIf(LenB(m_PendingModelName) > 0, 60000, 30000)
    m_HttpTTS.Open "POST", SPEECH_URL, True
    m_HttpTTS.SetRequestHeader "Content-Type", "application/json; charset=utf-8"
    m_HttpTTS.SetRequestHeader "Authorization", "Bearer " & m_AccessToken
    If LenB(m_PendingModelName) > 0 And LenB(m_ProjectId) > 0 Then
        m_HttpTTS.SetRequestHeader "x-goog-user-project", m_ProjectId
    End If

    m_TtsLen = 0
    m_HttpStatus = 0
    m_StartTick = GetTickCount()
    m_IsBusy = True

    RaiseEvent StatusChanged("Sending synthesis request...")
    m_HttpTTS.Send m_PendingPayload
    SendPendingRequest = True
    Exit Function

ErrHandler:
    m_IsBusy = False
    m_LastError = "HTTP send error: " & Err.Description
    RaiseEvent RequestError(m_LastError)
End Function

Private Sub m_HttpTTS_OnResponseStart(ByVal Status As Long, ByVal ContentType As String)
    m_HttpStatus = Status
    m_TtsLen = 0
    m_TtsCap = 65536
    ReDim m_TtsBytes(0 To m_TtsCap - 1) As Byte
End Sub

Private Sub m_HttpTTS_OnResponseDataAvailable(Data() As Byte)
    Dim lChunkLen As Long
    Dim lNewCap As Long

    lChunkLen = UBound(Data) - LBound(Data) + 1
    If lChunkLen <= 0 Then Exit Sub

    If m_TtsLen + lChunkLen > m_TtsCap Then
        lNewCap = IIf(m_TtsCap > 0, m_TtsCap, 65536)
        Do While lNewCap < m_TtsLen + lChunkLen
            lNewCap = lNewCap * 2&
        Loop
        ReDim Preserve m_TtsBytes(0 To lNewCap - 1) As Byte
        m_TtsCap = lNewCap
    End If

    RtlMoveMemory m_TtsBytes(m_TtsLen), Data(LBound(Data)), lChunkLen
    m_TtsLen = m_TtsLen + lChunkLen
End Sub

Private Sub m_HttpTTS_OnResponseFinished()
    Dim oJson As JSonFast
    Dim sHeaders As String
    Dim sBody As String
    Dim sB64 As String
    Dim bytAudio() As Byte
    Dim sExt As String
    Dim lElapsed As Long

    On Error GoTo ErrHandler

    lElapsed = GetTickCount() - m_StartTick
    m_IsBusy = False

    On Error Resume Next
    If Not (m_HttpTTS Is Nothing) Then
        sHeaders = m_HttpTTS.GetAllResponseHeaders()
    End If
    On Error GoTo ErrHandler

    If m_TtsLen <= 0 Then
        m_LastError = "Empty response from Google TTS API (HTTP " & CStr(m_HttpStatus) & ")."
        RaiseEvent RequestError(m_LastError)
        Exit Sub
    End If

    ReDim Preserve m_TtsBytes(0 To m_TtsLen - 1) As Byte

    ' Automatic single retry when access token has expired (HTTP 401)
    If m_HttpStatus = 401 And m_RetryCount = 0 Then
        m_RetryCount = 1
        RaiseEvent StatusChanged("Access token rejected (401). Refreshing token and retrying...")
        If RefreshAccessToken() Then
            SendPendingRequest
            Exit Sub
        End If
    End If

    sBody = Utf8BytesToString(m_TtsBytes, m_TtsLen)
    RaiseEvent RawResponse(sHeaders, sBody)

    Set oJson = New JSonFast
    oJson.ParseBytes m_TtsBytes

    If m_HttpStatus <> 200 Or oJson.Exists("error") Then
        m_LastError = FormatApiErrorFromParser(oJson, m_HttpStatus, "Synthesis failed")
        RaiseEvent RequestError(m_LastError)
        Exit Sub
    End If

    If Not oJson.Exists("audioContent") Then
        m_LastError = "Response did not contain 'audioContent'."
        RaiseEvent RequestError(m_LastError)
        Exit Sub
    End If

    sB64 = oJson("audioContent")
    If Not DecodeBase64ToBytes(sB64, bytAudio) Then
        m_LastError = "Failed to decode Base64 audio payload."
        RaiseEvent RequestError(m_LastError)
        Exit Sub
    End If

    Select Case m_PendingFormat
        Case TTS_FORMAT_WAV
            sExt = "wav"
        Case TTS_FORMAT_MP3
            sExt = "mp3"
        Case Else
            sExt = "ogg"
    End Select

    RaiseEvent AudioReady(bytAudio, sExt, lElapsed)
    Exit Sub

ErrHandler:
    m_IsBusy = False
    m_LastError = "Error processing TTS response: " & Err.Description
    RaiseEvent RequestError(m_LastError)
End Sub

Private Sub m_HttpTTS_OnError(ByVal ErrorNumber As Long, ByVal ErrorDescription As String)
    m_IsBusy = False
    m_LastError = "HTTP Error [" & CStr(ErrorNumber) & "] " & ErrorDescription
    RaiseEvent RequestError(m_LastError)
End Sub

Private Function DecodeBase64ToBytes(ByVal sBase64 As String, ByRef bytOut() As Byte) As Boolean
    Dim lLen As Long
    Dim lOutLen As Long

    lLen = Len(sBase64)
    If lLen = 0 Then Exit Function

    If CryptStringToBinaryW(StrPtr(sBase64), lLen, CRYPT_STRING_BASE64, 0&, lOutLen, 0&, 0&) = 0 Then
        Exit Function
    End If
    If lOutLen <= 0 Then Exit Function

    ReDim bytOut(0 To lOutLen - 1) As Byte
    If CryptStringToBinaryW(StrPtr(sBase64), lLen, CRYPT_STRING_BASE64, VarPtr(bytOut(0)), lOutLen, 0&, 0&) = 0 Then
        Exit Function
    End If

    If lOutLen > 0 Then
        ReDim Preserve bytOut(0 To lOutLen - 1) As Byte
        DecodeBase64ToBytes = True
    End If
End Function

Private Function FormatApiError(ByRef bytResp() As Byte, ByVal lStatus As Long, ByVal sStatusText As String) As String
    Dim oJson As JSonFast

    On Error GoTo Fallback
    Set oJson = New JSonFast
    oJson.ParseBytes bytResp
    FormatApiError = FormatApiErrorFromParser(oJson, lStatus, sStatusText)
    Exit Function

Fallback:
    FormatApiError = "HTTP Error [" & CStr(lStatus) & "] " & sStatusText
End Function

Private Function FormatApiErrorFromParser(ByVal oJson As JSonFast, ByVal lStatus As Long, ByVal sFallback As String) As String
    Dim sCode As String
    Dim sStatus As String
    Dim sMsg As String

    If oJson.Exists("error") Then
        sCode = oJson("error/code")
        sStatus = oJson("error/status")
        sMsg = oJson("error/message")
        If LenB(sCode) = 0 Then sCode = CStr(lStatus)
        FormatApiErrorFromParser = "Error [" & sCode & "] " & sStatus & vbCrLf & sMsg
    Else
        FormatApiErrorFromParser = "HTTP Error [" & CStr(lStatus) & "] " & sFallback
    End If
End Function

Private Function Utf8BytesToString(ByRef bytData() As Byte, ByVal lCount As Long) As String
    Dim lChars As Long
    Dim sOut As String

    If lCount <= 0 Then Exit Function
    lChars = MultiByteToWideChar(CP_UTF8, 0&, VarPtr(bytData(0)), lCount, 0&, 0&)
    If lChars > 0 Then
        sOut = String$(lChars, vbNullChar)
        If MultiByteToWideChar(CP_UTF8, 0&, VarPtr(bytData(0)), lCount, StrPtr(sOut), lChars) > 0 Then
            Utf8BytesToString = sOut
        End If
    End If
End Function

Private Function GetFallbackVoicesBytes() As Byte()
    Dim sFallback As String
    sFallback = "{""voices"":[{""languageCodes"":[""en-US""],""name"":""en-US-Wavenet-D"",""ssmlGender"":""MALE"",""naturalSampleRateHertz"":24000}]}"
    GetFallbackVoicesBytes = StrConv(sFallback, vbFromUnicode)
End Function
