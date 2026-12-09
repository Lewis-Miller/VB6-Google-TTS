Attribute VB_Name = "modCommandPipe"
Option Explicit

Public Enum PIPE_ENCODING
    PIPE_ENC_AUTO = 0
    PIPE_ENC_UTF8 = 1
    PIPE_ENC_OEM = 2
    PIPE_ENC_ANSI = 3
End Enum

Private Const STARTF_USESHOWWINDOW As Long = &H1&
Private Const STARTF_USESTDHANDLES As Long = &H100&
Private Const CREATE_NO_WINDOW As Long = &H8000000&
Private Const SW_HIDE As Integer = 0
Private Const DUPLICATE_CLOSE_SOURCE As Long = &H1&
Private Const DUPLICATE_SAME_ACCESS As Long = &H2&
Private Const ERROR_BROKEN_PIPE As Long = 109&
Private Const STILL_ACTIVE As Long = &H103&
Private Const CP_ACP As Long = 0&
Private Const CP_OEMCP As Long = 1&
Private Const CP_UTF8 As Long = 65001&
Private Const MB_ERR_INVALID_CHARS As Long = &H8&

Private Type SECURITY_ATTRIBUTES
    nLength              As Long
    lpSecurityDescriptor As Long
    bInheritHandle       As Long
End Type

Private Type STARTUPINFOW
    cb              As Long
    lpReserved      As Long
    lpDesktop       As Long
    lpTitle         As Long
    dwX             As Long
    dwY             As Long
    dwXSize         As Long
    dwYSize         As Long
    dwXCountChars   As Long
    dwYCountChars   As Long
    dwFillAttribute As Long
    dwFlags         As Long
    wShowWindow     As Integer
    cbReserved2     As Integer
    lpReserved2     As Long
    hStdInput       As Long
    hStdOutput      As Long
    hStdError       As Long
End Type

Private Type PROCESS_INFORMATION
    hProcess    As Long
    hThread     As Long
    dwProcessId As Long
    dwThreadId  As Long
End Type

Private Declare Function CreatePipe Lib "kernel32" (ByRef phReadPipe As Long, ByRef phWritePipe As Long, ByRef lpPipeAttributes As SECURITY_ATTRIBUTES, ByVal nSize As Long) As Long
Private Declare Function ReadFile Lib "kernel32" (ByVal hFile As Long, ByRef lpBuffer As Any, ByVal nNumberOfBytesToRead As Long, ByRef lpNumberOfBytesRead As Long, ByVal lpOverlapped As Long) As Long
Private Declare Function CreateProcessW Lib "kernel32" (ByVal lpApplicationName As Long, ByVal lpCommandLine As Long, ByVal lpProcessAttributes As Long, ByVal lpThreadAttributes As Long, ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, ByVal lpEnvironment As Long, ByVal lpCurrentDirectory As Long, ByRef lpStartupInfo As STARTUPINFOW, ByRef lpProcessInformation As PROCESS_INFORMATION) As Long
Private Declare Function TerminateProcess Lib "kernel32" (ByVal hProcess As Long, ByVal uExitCode As Long) As Long
Private Declare Function GetCurrentProcess Lib "kernel32" () As Long
Private Declare Function DuplicateHandle Lib "kernel32" (ByVal hSourceProcessHandle As Long, ByVal hSourceHandle As Long, ByVal hTargetProcessHandle As Long, ByRef lpTargetHandle As Long, ByVal dwDesiredAccess As Long, ByVal bInheritHandle As Long, ByVal dwOptions As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
Private Declare Function PeekNamedPipe Lib "kernel32" (ByVal hNamedPipe As Long, ByVal lpBuffer As Long, ByVal nBufferSize As Long, ByVal lpBytesRead As Long, ByRef lpTotalBytesAvail As Long, ByRef lpBytesLeftThisMessage As Long) As Long
Private Declare Function GetExitCodeProcess Lib "kernel32" (ByVal hProcess As Long, ByRef lpExitCode As Long) As Long
Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As Long, ByVal dwMilliseconds As Long) As Long
Private Declare Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, ByVal dwFlags As Long, ByVal lpMultiByteStr As Long, ByVal cbMultiByte As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long) As Long

Private m_BufferSize As Long
Public m_Cancelled As Boolean

Public Sub Pipe_SetBufferSize(ByVal lngNewSize As Long)
    If lngNewSize < 1024 Then lngNewSize = 4096
    m_BufferSize = lngNewSize
End Sub

Public Function Pipe_GetBufferSize() As Long
    If m_BufferSize < 1024 Then m_BufferSize = 4096
    Pipe_GetBufferSize = m_BufferSize
End Function

Public Sub Pipe_Cancel()
    m_Cancelled = True
End Sub

' Executes a console command synchronously and returns captured output.
Public Function Pipe_RunSync( _
    ByVal sCommandLine As String, _
    Optional ByVal fStdOut As Boolean = True, _
    Optional ByVal fStdErr As Boolean = True, _
    Optional ByVal eEncoding As PIPE_ENCODING = PIPE_ENC_AUTO, _
    Optional ByVal lngIdleTimeoutMS As Long = 30000, _
    Optional ByVal bWrapWithShell As Boolean = False, _
    Optional ByVal strWorkDir As String = vbNullString, _
    Optional ByRef lngExitCodeOut As Long = 0) As String

    RunPipeCore sCommandLine, fStdOut, fStdErr, eEncoding, lngIdleTimeoutMS, bWrapWithShell, strWorkDir, Pipe_RunSync, lngExitCodeOut
End Function

' Compatibility wrapper matching Pipe_ReadConsole signature.
Public Function Pipe_ReadConsole( _
    ByVal sCommandLine As String, _
    Optional ByVal fStdOut As Boolean = True, _
    Optional ByVal fStdErr As Boolean = False, _
    Optional ByVal fOEMConvert As Boolean = True, _
    Optional ByVal lngIdleTimeoutMS As Long = 30000, _
    Optional ByVal bWrapWithShell As Boolean = False) As String

    Dim eEnc As PIPE_ENCODING
    Dim lngExit As Long
    eEnc = IIf(fOEMConvert, PIPE_ENC_AUTO, PIPE_ENC_ANSI)
    Pipe_ReadConsole = Pipe_RunSync(sCommandLine, fStdOut, fStdErr, eEnc, lngIdleTimeoutMS, bWrapWithShell, vbNullString, lngExit)
End Function

Private Function RunPipeCore( _
    ByVal sCommandLine As String, _
    ByVal fStdOut As Boolean, _
    ByVal fStdErr As Boolean, _
    ByVal eEncoding As PIPE_ENCODING, _
    ByVal lngIdleTimeoutMS As Long, _
    ByVal bWrapWithShell As Boolean, _
    ByVal strWorkDir As String, _
    ByRef strOutResult As String, _
    ByRef lngExitCodeOut As Long) As Boolean

    Const SLEEP_MS As Long = 5

    Dim hPipeRead As Long
    Dim hPipeWrite1 As Long
    Dim hPipeWrite2 As Long
    Dim hCurProcess As Long
    Dim sa As SECURITY_ATTRIBUTES
    Dim si As STARTUPINFOW
    Dim pi As PROCESS_INFORMATION
    Dim baOutput() As Byte
    Dim lBufSize As Long
    Dim sFullCmd As String
    Dim sWorkDirBuf As String
    Dim pWorkDir As Long
    Dim fTwoHandles As Boolean
    Dim lBytesRead As Long
    Dim lBytesAvail As Long
    Dim lBytesMsg As Long
    Dim lRet As Long
    Dim lExitCode As Long
    Dim lLastErr As Long
    Dim lIdleCount As Long
    Dim lMaxIdleLoops As Long
    Dim sChunk As String
    Dim sBuf As String
    Dim lPos As Long

    Dim bProcessOpen As Boolean
    Dim bThreadOpen As Boolean
    Dim bReadOpen As Boolean
    Dim bWrite1Open As Boolean
    Dim bWrite2Open As Boolean
    Dim bAborted As Boolean

    On Error GoTo CleanUp

    lngExitCodeOut = -1
    strOutResult = vbNullString
    m_Cancelled = False

    lBufSize = Pipe_GetBufferSize()
    If (Not fStdOut) And (Not fStdErr) Then
        Err.Raise 5&, "modCommandPipe", "At least one of fStdOut or fStdErr must be True."
    End If

    If lngIdleTimeoutMS > 0 Then
        lMaxIdleLoops = lngIdleTimeoutMS \ SLEEP_MS
        If lMaxIdleLoops < 1 Then lMaxIdleLoops = 1
    End If

    If bWrapWithShell Then
        sFullCmd = Trim$(Environ$("ComSpec"))
        If LenB(sFullCmd) = 0 Then sFullCmd = "cmd.exe"
        sFullCmd = sFullCmd & " /c " & sCommandLine
    Else
        sFullCmd = sCommandLine
    End If
    sFullCmd = sFullCmd & vbNullChar

    If LenB(Trim$(strWorkDir)) > 0 Then
        sWorkDirBuf = Trim$(strWorkDir) & vbNullChar
        pWorkDir = StrPtr(sWorkDirBuf)
    End If

    fTwoHandles = (fStdOut And fStdErr)
    ReDim baOutput(0 To lBufSize - 1) As Byte
    sBuf = Space$(lBufSize)

    sa.nLength = LenB(sa)
    sa.bInheritHandle = 1

    If CreatePipe(hPipeRead, hPipeWrite1, sa, lBufSize) = 0 Then
        lLastErr = Err.LastDllError
        Err.Raise vbObjectError + 1000, "modCommandPipe", "CreatePipe failed. (Error " & CStr(lLastErr) & ")"
    End If
    bReadOpen = True
    bWrite1Open = True

    hCurProcess = GetCurrentProcess()
    If DuplicateHandle(hCurProcess, hPipeRead, hCurProcess, hPipeRead, 0&, 0&, DUPLICATE_SAME_ACCESS Or DUPLICATE_CLOSE_SOURCE) = 0 Then
        lLastErr = Err.LastDllError
        Err.Raise vbObjectError + 1001, "modCommandPipe", "DuplicateHandle for read pipe failed. (Error " & CStr(lLastErr) & ")"
    End If

    If fTwoHandles Then
        If DuplicateHandle(hCurProcess, hPipeWrite1, hCurProcess, hPipeWrite2, 0&, 1&, DUPLICATE_SAME_ACCESS) = 0 Then
            lLastErr = Err.LastDllError
            Err.Raise vbObjectError + 1002, "modCommandPipe", "DuplicateHandle for stderr pipe failed. (Error " & CStr(lLastErr) & ")"
        End If
        bWrite2Open = True
    End If

    With si
        .cb = LenB(si)
        .dwFlags = STARTF_USESHOWWINDOW Or STARTF_USESTDHANDLES
        .wShowWindow = SW_HIDE
        If fTwoHandles Then
            .hStdOutput = hPipeWrite1
            .hStdError = hPipeWrite2
        ElseIf fStdOut Then
            .hStdOutput = hPipeWrite1
        Else
            .hStdError = hPipeWrite1
        End If
    End With

    If CreateProcessW(0&, StrPtr(sFullCmd), 0&, 0&, 1&, CREATE_NO_WINDOW, 0&, pWorkDir, si, pi) = 0 Then
        lLastErr = Err.LastDllError
        Err.Raise vbObjectError + 1003, "modCommandPipe", "CreateProcessW failed for: " & sCommandLine & " (Error " & CStr(lLastErr) & ")"
    End If
    bProcessOpen = True
    bThreadOpen = True

    CloseHandle pi.hThread
    bThreadOpen = False
    CloseHandle hPipeWrite1
    bWrite1Open = False
    If bWrite2Open Then
        CloseHandle hPipeWrite2
        bWrite2Open = False
    End If

    Do
        If m_Cancelled Then
            bAborted = True
            If GetExitCodeProcess(pi.hProcess, lExitCode) <> 0 Then
                If lExitCode = STILL_ACTIVE Then TerminateProcess pi.hProcess, 1&
            End If
            Exit Do
        End If

        lRet = PeekNamedPipe(hPipeRead, 0&, 0&, 0&, lBytesAvail, lBytesMsg)
        If lRet = 0 Then
            lLastErr = Err.LastDllError
            If lLastErr <> ERROR_BROKEN_PIPE And lLastErr <> 0 Then
                Err.Raise vbObjectError + 1005, "modCommandPipe", "PeekNamedPipe failed. (Error " & CStr(lLastErr) & ")"
            End If

            ' Drain any remaining bytes buffered in the broken pipe
            Do While lBytesAvail > 0
                If ReadFile(hPipeRead, baOutput(0), lBufSize, lBytesRead, 0&) = 0 Or lBytesRead <= 0 Then Exit Do
                sChunk = DecodeConsoleBytes(baOutput, lBytesRead, eEncoding)
                AppendDoubling sBuf, lPos, sChunk
                lBytesAvail = lBytesAvail - lBytesRead
            Loop
            Exit Do
        End If

        If lBytesAvail > 0 Then
            lIdleCount = 0
            lRet = ReadFile(hPipeRead, baOutput(0), lBufSize, lBytesRead, 0&)
            If lRet = 0 Then
                lLastErr = Err.LastDllError
                If lLastErr = ERROR_BROKEN_PIPE Then
                    Exit Do
                Else
                    Err.Raise vbObjectError + 1006, "modCommandPipe", "ReadFile failed. (Error " & CStr(lLastErr) & ")"
                End If
            End If
            If lBytesRead > 0 Then
                sChunk = DecodeConsoleBytes(baOutput, lBytesRead, eEncoding)
                AppendDoubling sBuf, lPos, sChunk
                DoEvents
            End If
        Else
            If GetExitCodeProcess(pi.hProcess, lExitCode) = 0 Then
                lLastErr = Err.LastDllError
                Err.Raise vbObjectError + 1004, "modCommandPipe", "GetExitCodeProcess failed. (Error " & CStr(lLastErr) & ")"
            End If

            If lExitCode <> STILL_ACTIVE Then
                ' Process exited; check once more for data written just before exit
                If PeekNamedPipe(hPipeRead, 0&, 0&, 0&, lBytesAvail, lBytesMsg) <> 0 And lBytesAvail > 0 Then
                    Do While lBytesAvail > 0
                        If ReadFile(hPipeRead, baOutput(0), lBufSize, lBytesRead, 0&) = 0 Or lBytesRead <= 0 Then Exit Do
                        sChunk = DecodeConsoleBytes(baOutput, lBytesRead, eEncoding)
                        AppendDoubling sBuf, lPos, sChunk
                        lBytesAvail = lBytesAvail - lBytesRead
                    Loop
                End If
                Exit Do
            End If

            If lMaxIdleLoops > 0 Then
                lIdleCount = lIdleCount + 1
                If lIdleCount >= lMaxIdleLoops Then
                    bAborted = True
                    TerminateProcess pi.hProcess, 1&
                    Err.Raise vbObjectError + 1007, "modCommandPipe", "Command timed out after " & CStr(lngIdleTimeoutMS) & " ms."
                End If
            End If

            WaitForSingleObject pi.hProcess, SLEEP_MS
            If (lIdleCount Mod 20) = 0 Then DoEvents
        End If
    Loop

    If GetExitCodeProcess(pi.hProcess, lExitCode) <> 0 Then
        lngExitCodeOut = lExitCode
    End If

    If lPos > 0 Then strOutResult = Left$(sBuf, lPos)
    RunPipeCore = Not bAborted

CleanUp:
    Dim lErrNum As Long
    Dim sErrDesc As String
    Dim lCleanExit As Long

    If Err.Number <> 0 Then
        lErrNum = Err.Number
        sErrDesc = Err.Description
        Err.Clear
    End If

    If bProcessOpen Then
        If GetExitCodeProcess(pi.hProcess, lCleanExit) <> 0 Then
            If lCleanExit = STILL_ACTIVE Then TerminateProcess pi.hProcess, 1&
        End If
    End If

    If bThreadOpen Then CloseHandle pi.hThread
    If bWrite1Open Then CloseHandle hPipeWrite1
    If bWrite2Open Then CloseHandle hPipeWrite2
    If bReadOpen Then CloseHandle hPipeRead
    If bProcessOpen Then CloseHandle pi.hProcess

    If lErrNum <> 0 Then
        Err.Raise lErrNum, "modCommandPipe", sErrDesc
    End If
End Function

Private Sub AppendDoubling(ByRef strBuffer As String, ByRef lngPos As Long, ByVal strChunk As String)
    Dim lLenBuf As Long
    Dim lNumChars As Long
    Dim lNeeded As Long
    Dim lNewCap As Long

    lNumChars = Len(strChunk)
    If lNumChars = 0 Then Exit Sub

    lLenBuf = Len(strBuffer)
    lNeeded = lngPos + lNumChars
    If lNeeded > lLenBuf Then
        lNewCap = IIf(lLenBuf > 0, lLenBuf, 4096&)
        Do While lNewCap < lNeeded
            lNewCap = lNewCap * 2&
        Loop
        strBuffer = strBuffer & Space$(lNewCap - lLenBuf)
    End If

    Mid$(strBuffer, lngPos + 1, lNumChars) = strChunk
    lngPos = lNeeded
End Sub

Private Function DecodeConsoleBytes(ByRef ba() As Byte, ByVal lCount As Long, ByVal eEncoding As PIPE_ENCODING) As String
    Dim lCodePage As Long
    Dim lChars As Long
    Dim sOut As String

    If lCount <= 0 Then Exit Function

    Select Case eEncoding
        Case PIPE_ENC_UTF8
            lCodePage = CP_UTF8
        Case PIPE_ENC_OEM
            lCodePage = CP_OEMCP
        Case PIPE_ENC_ANSI
            lCodePage = CP_ACP
        Case Else
            ' Auto: try strict UTF-8 first, fall back to OEM code page
            lChars = MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS, VarPtr(ba(0)), lCount, 0&, 0&)
            If lChars > 0 Then
                sOut = String$(lChars, vbNullChar)
                If MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS, VarPtr(ba(0)), lCount, StrPtr(sOut), lChars) > 0 Then
                    DecodeConsoleBytes = sOut
                    Exit Function
                End If
            End If
            lCodePage = CP_OEMCP
    End Select

    lChars = MultiByteToWideChar(lCodePage, 0&, VarPtr(ba(0)), lCount, 0&, 0&)
    If lChars > 0 Then
        sOut = String$(lChars, vbNullChar)
        If MultiByteToWideChar(lCodePage, 0&, VarPtr(ba(0)), lCount, StrPtr(sOut), lChars) > 0 Then
            DecodeConsoleBytes = sOut
            Exit Function
        End If
    End If
End Function
