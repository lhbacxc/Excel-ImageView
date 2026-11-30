Attribute VB_Name = "modUtil"
Option Explicit
' 通用工具：设置、日志、临时目录、文件、图片尺寸解析

Private Const APP_KEY As String = "ExcelImageView"

' 跟踪日志开关（由 StartAddIn 从设置读取，避免高频读取注册表）
Public gTrace As Boolean

' ---------------- 设置 ----------------
Public Function CfgStr(ByVal key As String, ByVal def As String) As String
    On Error Resume Next
    Dim v As String
    v = GetSetting(APP_KEY, "Settings", key, "")
    If Err.Number <> 0 Then Err.Clear
    If Len(v) = 0 Then v = def
    CfgStr = v
End Function

Public Sub CfgPutStr(ByVal key As String, ByVal value As String)
    On Error Resume Next
    SaveSetting APP_KEY, "Settings", key, value
End Sub

Public Function CfgBool(ByVal key As String, ByVal def As Boolean) As Boolean
    Dim v As String
    v = CfgStr(key, IIf(def, "1", "0"))
    CfgBool = (v = "1")
End Function

Public Sub CfgPutBool(ByVal key As String, ByVal value As Boolean)
    CfgPutStr key, IIf(value, "1", "0")
End Sub

Public Function CfgLong(ByVal key As String, ByVal def As Long) As Long
    Dim v As String, n As Long
    v = CfgStr(key, CStr(def))
    On Error Resume Next
    n = CLng(v)
    If Err.Number <> 0 Then Err.Clear: n = def
    CfgLong = n
End Function

' ---------------- 目录与文件 ----------------
Public Function DataDir() As String
    Dim base As String
    base = Environ$("LOCALAPPDATA")
    If Len(base) = 0 Then base = Environ$("APPDATA")
    If Len(base) = 0 Then base = Environ$("TEMP")
    DataDir = base & "\ExcelImageView"
    EnsureFolder DataDir
End Function

Public Function TempDir() As String
    Dim d As String
    d = DataDir() & "\tmp"
    EnsureFolder d
    TempDir = d
End Function

Public Sub EnsureFolder(ByVal path As String)
    On Error Resume Next
    Dim fso As Object
    If Len(path) = 0 Then Exit Sub
    Set fso = CreateObject("Scripting.FileSystemObject")
    If Not fso.FolderExists(path) Then fso.CreateFolder path
End Sub

' 清理上次运行留下的解包目录（每次启动调用一次）
Public Sub CleanTempPkgs()
    Dim d As String, f As String
    On Error Resume Next
    d = DataDir() & "\tmp"
    f = Dir$(d & "\pkg*", vbDirectory)
    Do While Len(f) > 0
        If f <> "." And f <> ".." Then DeleteFolder d & "\" & f
        f = Dir$
    Loop
End Sub

Public Sub DeleteFolder(ByVal path As String)
    On Error Resume Next
    Dim fso As Object
    If Len(path) = 0 Then Exit Sub
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso.FolderExists(path) Then fso.DeleteFolder path, True
End Sub

Public Function FolderExists(ByVal path As String) As Boolean
    On Error Resume Next
    Dim fso As Object
    If Len(path) = 0 Then Exit Function
    Set fso = CreateObject("Scripting.FileSystemObject")
    If fso Is Nothing Then Exit Function
    FolderExists = fso.FolderExists(path)
End Function

Public Function FileExists(ByVal path As String) As Boolean
    On Error Resume Next
    If Len(path) = 0 Then Exit Function
    FileExists = (Len(Dir$(path, vbNormal Or vbHidden Or vbSystem)) > 0)
End Function

Public Function FileSizeOf(ByVal path As String) As Double
    On Error Resume Next
    FileSizeOf = FileLen(path)
End Function

Public Function ExtOf(ByVal path As String) As String
    Dim i As Long
    i = InStrRev(path, ".")
    If i > 0 Then ExtOf = LCase$(Mid$(path, i))
End Function

Public Function StripExt(ByVal name As String) As String
    Dim i As Long
    i = InStrRev(name, ".")
    If i > 1 Then StripExt = Left$(name, i - 1) Else StripExt = name
End Function

Public Function FileNameOf(ByVal path As String) As String
    Dim i As Long
    i = InStrRev(path, "\")
    If i > 0 Then FileNameOf = Mid$(path, i + 1) Else FileNameOf = path
End Function

' 目录最后一段名字，用于 toast 文案（D:\Downloads -> Downloads）
Public Function LeafName(ByVal path As String) As String
    Dim p As String
    p = Trim$(path)
    Do While Len(p) > 3 And Right$(p, 1) = "\"
        p = Left$(p, Len(p) - 1)
    Loop
    LeafName = FileNameOf(p)
    If Len(LeafName) = 0 Then LeafName = p
End Function

' 运行命令并等待结束（窗口隐藏），返回退出码
Public Function ShellRunWait(ByVal cmdLine As String) As Long
    Dim sh As Object, rc As Long
    On Error Resume Next
    Set sh = CreateObject("WScript.Shell")
    rc = sh.Run(cmdLine, 0, True)
    If Err.Number <> 0 Then Err.Clear: rc = -1
    ShellRunWait = rc
End Function

' ---------------- 打断保护 ----------------
' 悬停轮询/保存这些短宏执行期间，把 Ctrl+Break、Esc、以及「宏运行中收到 OnKey 按键」
' 造成的打断关掉，避免弹出「代码执行被中断」并把 Excel 卡在调试态。
Public Sub CancelKeyOff()
    On Error Resume Next
    Application.EnableCancelKey = 0        ' xlDisabled
End Sub

Public Sub CancelKeyOn()
    On Error Resume Next
    Application.EnableCancelKey = 2        ' xlInterrupt
End Sub

' ---------------- 日志 ----------------
Public Sub LogLine(ByVal msg As String)
    On Error Resume Next
    Dim ff As Integer, p As String
    p = DataDir() & "\addin.log"
    If FileSizeOf(p) > 262144 Then Kill p
    ff = FreeFile
    Open p For Append As #ff
    Print #ff, Format$(Now, "yyyy-mm-dd hh:nn:ss") & "  " & msg
    Close #ff
End Sub

Public Sub LogErr(ByVal where As String, Optional ByVal detail As String = "")
    LogLine "ERR " & where & " | " & detail & " | " & Err.Number & " " & Err.Description
End Sub

' ---------------- 图片尺寸 ----------------
' 返回格式名（jpg/png/gif/bmp/webp/unknown），并通过参数返回像素尺寸
Public Function ImageSize(ByVal path As String, ByRef w As Long, ByRef h As Long) As String
    Dim ff As Integer, buf() As Byte, n As Long, i As Long, m As Long, segLen As Long
    w = 0: h = 0
    On Error GoTo fail
    If Not FileExists(path) Then Exit Function
    ff = FreeFile
    Open path For Binary Access Read As #ff
    n = LOF(ff)
    If n > 262144 Then n = 262144
    If n < 32 Then Close #ff: Exit Function
    ReDim buf(0 To n - 1)
    Get #ff, 1, buf
    Close #ff

    ' PNG
    If buf(0) = &H89 And buf(1) = &H50 And buf(2) = &H4E And buf(3) = &H47 Then
        w = BE32(buf, 16): h = BE32(buf, 20)
        ImageSize = "png": Exit Function
    End If
    ' JPEG
    If buf(0) = &HFF And buf(1) = &HD8 Then
        i = 2
        Do While i < n - 9
            If buf(i) <> &HFF Then i = i + 1: GoTo cont
            Do While i < n - 1 And buf(i + 1) = &HFF: i = i + 1: Loop
            m = buf(i + 1)
            If m = &HD8 Or m = &HD9 Or (m >= &HD0 And m <= &HD7) Or m = &H1 Then
                i = i + 2
            Else
                segLen = BE16(buf, i + 2)
                If segLen < 2 Then Exit Do
                If (m >= &HC0 And m <= &HCF) And m <> &HC4 And m <> &HC8 And m <> &HCC Then
                    h = BE16(buf, i + 5)
                    w = BE16(buf, i + 7)
                    ImageSize = "jpg": Exit Function
                End If
                i = i + 2 + segLen
            End If
cont:
        Loop
        ImageSize = "jpg": Exit Function
    End If
    ' GIF
    If buf(0) = &H47 And buf(1) = &H49 And buf(2) = &H46 Then
        w = LE16(buf, 6): h = LE16(buf, 8)
        ImageSize = "gif": Exit Function
    End If
    ' BMP
    If buf(0) = &H42 And buf(1) = &H4D Then
        w = LE32(buf, 18): h = Abs(LE32(buf, 22))
        ImageSize = "bmp": Exit Function
    End If
    ' WEBP（仅识别 RIFF/WEBP，尺寸交给系统解码）
    If buf(0) = &H52 And buf(1) = &H49 And buf(2) = &H46 And buf(3) = &H46 Then
        ImageSize = "webp": Exit Function
    End If
    ImageSize = "unknown"
    Exit Function
fail:
    On Error Resume Next
    If ff > 0 Then Close #ff
    ImageSize = "unknown"
End Function

Private Function BE16(ByRef b() As Byte, ByVal i As Long) As Long
    BE16 = CLng(b(i)) * 256& + CLng(b(i + 1))
End Function

Private Function BE32(ByRef b() As Byte, ByVal i As Long) As Long
    BE32 = CLng(b(i)) * 16777216# + CLng(b(i + 1)) * 65536# + CLng(b(i + 2)) * 256& + CLng(b(i + 3))
End Function

Private Function LE16(ByRef b() As Byte, ByVal i As Long) As Long
    LE16 = CLng(b(i)) + CLng(b(i + 1)) * 256&
End Function

Private Function LE32(ByRef b() As Byte, ByVal i As Long) As Long
    LE32 = CLng(b(i)) + CLng(b(i + 1)) * 256& + CLng(b(i + 2)) * 65536# + CLng(b(i + 3)) * 16777216#
End Function
