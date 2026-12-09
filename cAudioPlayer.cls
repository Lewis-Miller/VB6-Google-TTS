VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "cAudioPlayer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Declare Function mciSendStringW Lib "winmm.dll" ( _
    ByVal lpszCommand As Long, _
    ByVal lpszReturnString As Long, _
    ByVal cchReturn As Long, _
    ByVal hwndCallback As Long) As Long

Private Declare Function mciGetErrorStringW Lib "winmm.dll" ( _
    ByVal dwError As Long, _
    ByVal lpstrBuffer As Long, _
    ByVal uLength As Long) As Long

Private Const MCI_ALIAS As String = "gctts_audio"

Private m_IsOpen As Boolean
Private m_CurrentFile As String
Private m_LastError As String

Public Property Get LastError() As String
    LastError = m_LastError
End Property

Public Property Get CurrentFile() As String
    CurrentFile = m_CurrentFile
End Property

Public Function PlayFile(ByVal sFilePath As String) As Boolean
    Dim sCmd As String
    Dim lErr As Long

    CloseAudio
    m_LastError = vbNullString

    If LenB(sFilePath) = 0 Then
        m_LastError = "No audio file path specified."
        Exit Function
    End If

    sCmd = "open """ & sFilePath & """ type mpegvideo alias " & MCI_ALIAS
    lErr = mciSendStringW(StrPtr(sCmd), 0&, 0&, 0&)

    If lErr <> 0 And LCase$(Right$(sFilePath, 4)) = ".wav" Then
        sCmd = "open """ & sFilePath & """ type waveaudio alias " & MCI_ALIAS
        lErr = mciSendStringW(StrPtr(sCmd), 0&, 0&, 0&)
    End If

    If lErr <> 0 Then
        m_LastError = GetMciErrorText(lErr)
        Exit Function
    End If

    m_IsOpen = True
    m_CurrentFile = sFilePath

    sCmd = "play " & MCI_ALIAS
    lErr = mciSendStringW(StrPtr(sCmd), 0&, 0&, 0&)
    If lErr <> 0 Then
        m_LastError = GetMciErrorText(lErr)
        CloseAudio
        Exit Function
    End If

    PlayFile = True
End Function

Public Sub StopAudio()
    Dim sCmd As String

    If Not m_IsOpen Then Exit Sub

    sCmd = "stop " & MCI_ALIAS
    mciSendStringW StrPtr(sCmd), 0&, 0&, 0&
    CloseAudio
End Sub

Public Sub CloseAudio()
    Dim sCmd As String

    If Not m_IsOpen Then Exit Sub

    sCmd = "close " & MCI_ALIAS
    mciSendStringW StrPtr(sCmd), 0&, 0&, 0&
    m_IsOpen = False
    m_CurrentFile = vbNullString
End Sub

Public Function IsPlaying() As Boolean
    Dim sCmd As String
    Dim sBuf As String
    Dim lErr As Long
    Dim lNullPos As Long

    If Not m_IsOpen Then Exit Function

    sCmd = "status " & MCI_ALIAS & " mode"
    sBuf = String$(64, vbNullChar)
    lErr = mciSendStringW(StrPtr(sCmd), StrPtr(sBuf), 64&, 0&)
    If lErr <> 0 Then Exit Function

    lNullPos = InStr(sBuf, vbNullChar)
    If lNullPos > 0 Then
        sBuf = Left$(sBuf, lNullPos - 1)
    End If

    IsPlaying = (LCase$(Trim$(sBuf)) = "playing")
End Function

Private Function GetMciErrorText(ByVal lErrCode As Long) As String
    Dim sBuf As String
    Dim lNullPos As Long

    sBuf = String$(256, vbNullChar)
    If mciGetErrorStringW(lErrCode, StrPtr(sBuf), 256&) <> 0 Then
        lNullPos = InStr(sBuf, vbNullChar)
        If lNullPos > 0 Then sBuf = Left$(sBuf, lNullPos - 1)
        GetMciErrorText = Trim$(sBuf)
    End If

    If LenB(GetMciErrorText) = 0 Then
        GetMciErrorText = "MCI error " & CStr(lErrCode)
    End If
End Function

Private Sub Class_Terminate()
    CloseAudio
End Sub
