Attribute VB_Name = "modMain"
Option Explicit

Public Const APP_REG_NAME As String = "GoogleCloudTTS_v2"
Public Const VOICES_URL As String = "https://texttospeech.googleapis.com/v1/voices"
Public Const SPEECH_URL As String = "https://texttospeech.googleapis.com/v1/text:synthesize"

Private Const OFN_HIDEREADONLY As Long = &H4&
Private Const OFN_OVERWRITEPROMPT As Long = &H2&
Private Const OFN_PATHMUSTEXIST As Long = &H800&

Private Type OPENFILENAMEW
    lStructSize       As Long
    hwndOwner         As Long
    hInstance         As Long
    lpstrFilter       As Long
    lpstrCustomFilter As Long
    nMaxCustFilter    As Long
    nFilterIndex      As Long
    lpstrFile         As Long
    nMaxFile          As Long
    lpstrFileTitle    As Long
    nMaxFileTitle     As Long
    lpstrInitialDir   As Long
    lpstrTitle        As Long
    Flags             As Long
    nFileOffset       As Integer
    nFileExtension    As Integer
    lpstrDefExt       As Long
    lCustData         As Long
    lpfnHook          As Long
    lpTemplateName    As Long
End Type

Private Declare Function GetSaveFileNameW Lib "comdlg32.dll" (ByRef pOpenfilename As OPENFILENAMEW) As Long

Public InIDE As Boolean

Public Sub Main()
    If App.PrevInstance Then Exit Sub
    Randomize Timer

    Debug.Assert (SetRuntimeMode = False)

    Load frmMain
    frmMain.Show
End Sub

Private Function SetRuntimeMode() As Boolean
    InIDE = True
End Function

Public Function FormatBytes(ByVal dblByteCount As Double) As String
    If dblByteCount >= 1099511627776# Then
        FormatBytes = Format$(dblByteCount / 1099511627776#, "#,##0.00") & " TB"
    ElseIf dblByteCount >= 1073741824# Then
        FormatBytes = Format$(dblByteCount / 1073741824#, "#,##0.00") & " GB"
    ElseIf dblByteCount >= 1048576# Then
        FormatBytes = Format$(dblByteCount / 1048576#, "#,##0.00") & " MB"
    ElseIf dblByteCount >= 1024# Then
        FormatBytes = Format$(dblByteCount / 1024#, "0.00") & " KB"
    Else
        FormatBytes = CStr(dblByteCount) & " Bytes"
    End If
End Function

Public Function WriteBytesToFile(ByVal sFilePath As String, ByRef bytData() As Byte) As Boolean
    Dim F As Integer
    Dim lLower As Long
    Dim lUpper As Long

    On Error GoTo ErrHandler

    lLower = LBound(bytData)
    lUpper = UBound(bytData)
    If lUpper < lLower Then Exit Function

    On Error Resume Next
    Kill sFilePath
    Err.Clear
    On Error GoTo ErrHandler

    F = FreeFile
    Open sFilePath For Binary Access Write As #F
    Put #F, , bytData
    Close #F

    WriteBytesToFile = True
    Exit Function

ErrHandler:
    If F <> 0 Then
        On Error Resume Next
        Close #F
    End If
End Function

Public Function ReadBytesFromFile(ByVal sFilePath As String, ByRef bytOut() As Byte) As Boolean
    Dim F As Integer
    Dim lSize As Long

    On Error GoTo ErrHandler

    If LenB(sFilePath) = 0 Then Exit Function
    If LenB(Dir$(sFilePath)) = 0 Then Exit Function

    F = FreeFile
    Open sFilePath For Binary Access Read As #F
    lSize = LOF(F)
    If lSize <= 0 Then
        Close #F
        Exit Function
    End If

    ReDim bytOut(0 To lSize - 1) As Byte
    Get #F, , bytOut
    Close #F

    ReadBytesFromFile = True
    Exit Function

ErrHandler:
    If F <> 0 Then
        On Error Resume Next
        Close #F
    End If
End Function

' sFilter uses "|" separators, e.g. "WAV Audio (*.wav)|*.wav|All Files (*.*)|*.*"
Public Function GetSaveFilePath( _
    ByVal hWndOwner As Long, _
    ByVal sDefaultFile As String, _
    ByVal sFilter As String, _
    ByVal sDefaultExt As String, _
    Optional ByVal sTitle As String = "Save Audio As") As String

    Dim ofn As OPENFILENAMEW
    Dim sFileBuf As String
    Dim sFilterBuf As String
    Dim sExtBuf As String
    Dim sTitleBuf As String
    Dim lNullPos As Long

    sFileBuf = sDefaultFile & String$(512 - Len(sDefaultFile), vbNullChar)
    If Len(sFileBuf) < 512 Then sFileBuf = sDefaultFile & String$(512, vbNullChar)

    sFilterBuf = Replace$(sFilter, "|", vbNullChar) & vbNullChar & vbNullChar
    sExtBuf = sDefaultExt & vbNullChar
    sTitleBuf = sTitle & vbNullChar

    With ofn
        .lStructSize = LenB(ofn)
        .hwndOwner = hWndOwner
        .hInstance = App.hInstance
        .lpstrFilter = StrPtr(sFilterBuf)
        .nFilterIndex = 1
        .lpstrFile = StrPtr(sFileBuf)
        .nMaxFile = Len(sFileBuf)
        .lpstrTitle = StrPtr(sTitleBuf)
        .lpstrDefExt = StrPtr(sExtBuf)
        .Flags = OFN_OVERWRITEPROMPT Or OFN_PATHMUSTEXIST Or OFN_HIDEREADONLY
    End With

    If GetSaveFileNameW(ofn) <> 0 Then
        lNullPos = InStr(sFileBuf, vbNullChar)
        If lNullPos > 1 Then
            GetSaveFilePath = Left$(sFileBuf, lNullPos - 1)
        End If
    End If
End Function
