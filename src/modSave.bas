Attribute VB_Name = "modSave"
Option Explicit
' 快速保存：预览可见时按 S 键，把「当前正在预览的那张图」直接存进默认保存目录
'
' 键盘接管的边界：
'   * 只在预览窗可见期间注册 s 键（Application.OnKey），预览隐藏立刻归还；
'   * 只认单个 s 键，Ctrl+S / Shift+S 等组合键完全不受影响；
'   * 悬停定时器每 110ms 做一次自愈检查，异常路径留下的接管也会被清掉。

Private Const FLASH_SECS As Long = 3

Private mKeyOn As Boolean
Private mHintShown As Boolean
Private mLastSaved As String
' 输入法状态（接管期间临时切英文）
Private mImeSwitched As Boolean
Private mImeHwnd As LongPtr
Private mImeCtx As LongPtr
Private mOldConv As Long
Private mOldSent As Long

' ---------------- 键盘接管（仅预览可见期间） ----------------
' 按键由预览窗体自己处理（frmPreview.UserForm_KeyDown），不依赖 Application.OnKey
' —— 实测某些 Excel 环境里 OnKey 完全不派发（连 F8/F9 都不触发）。
' 这里只负责把输入法临时切到英文，保证 s 不会被 IME 组成候选串。
Public Sub SaveKeyHookOn()
    On Error Resume Next
    If mKeyOn Then Exit Sub
    mKeyOn = True
    ImeForceAlnum
    LogLine "KEY armed ime=" & mImeSwitched & " (form keydown)"
End Sub

Public Sub SaveKeyHookOff()
    On Error Resume Next
    If Not mKeyOn Then Exit Sub
    mKeyOn = False
    ImeRestore
    LogLine "KEY released"
End Sub

Public Function SaveKeyHookActive() As Boolean
    SaveKeyHookActive = mKeyOn
End Function

Public Function SaveKeyMode() As String
    If Not mKeyOn Then Exit Function
    If mImeSwitched Then
        SaveKeyMode = "form+ime"
    Else
        SaveKeyMode = "form"
    End If
End Function

' ---------------- 输入法状态 ----------------
' 接管期间把输入法切到英文（IME_CMODE_ALPHANUMERIC），让 s 作为普通按键交给 Excel；
' 预览隐藏时恢复用户原来的中/英状态。
Private Sub ImeForceAlnum()
    Dim hFoc As LongPtr, himc As LongPtr
    On Error Resume Next
    If mImeSwitched Then Exit Sub
    hFoc = GetFocus()
    If hFoc = 0 Then hFoc = Application.Hwnd
    himc = ImmGetContext(hFoc)
    If himc = 0 Then Exit Sub
    ImmGetConversionStatus himc, mOldConv, mOldSent
    If ImmSetConversionStatus(himc, IME_CMODE_ALPHANUMERIC, mOldSent) = 0 Then
        ImmReleaseContext hFoc, himc
        Exit Sub
    End If
    mImeHwnd = hFoc
    mImeCtx = himc
    mImeSwitched = True
End Sub

' 预览期间每 110ms 检查一次输入法：用户中途按 Ctrl+Space 切回中文时把它扳回英文。
' 返回 True 表示这一轮确实改动过（调用方需要顺带补注册 OnKey）。
Public Function ImeEnsureAlnum() As Boolean
    Dim conv As Long, sent As Long
    On Error Resume Next
    If Not mImeSwitched Then Exit Function
    If mImeCtx = 0 Then
        ReacquireIme
        ImeEnsureAlnum = True
        Exit Function
    End If
    conv = 0
    sent = 0
    If ImmGetConversionStatus(mImeCtx, conv, sent) = 0 Then
        ReacquireIme
        ImeEnsureAlnum = True
        Exit Function
    End If
    If (conv And IME_CMODE_NATIVE) <> 0 Then
        ImmSetConversionStatus mImeCtx, IME_CMODE_ALPHANUMERIC, sent
        ImeEnsureAlnum = True
    End If
End Function

' 预览期间每 110ms 检查输入法：被切回中文就扳回英文，保证按键不被 IME 吃掉。
Public Sub SaveKeyKeepAlive()
    On Error Resume Next
    If Not mKeyOn Then Exit Sub
    ImeEnsureAlnum
End Sub

' 切换输入法会重建 IME 上下文：重新取一个，别覆盖待还原的原始状态
Private Sub ReacquireIme()
    Dim hFoc As LongPtr, himc As LongPtr
    On Error Resume Next
    If mImeCtx <> 0 Then ImmReleaseContext mImeHwnd, mImeCtx
    mImeCtx = 0
    hFoc = GetFocus()
    If hFoc = 0 Then hFoc = Application.Hwnd
    himc = ImmGetContext(hFoc)
    If himc = 0 Then Exit Sub
    mImeHwnd = hFoc
    mImeCtx = himc
    ImmSetConversionStatus mImeCtx, IME_CMODE_ALPHANUMERIC, mOldSent
End Sub

Private Sub ImeRestore()
    On Error Resume Next
    If Not mImeSwitched Then Exit Sub
    mImeSwitched = False
    If mImeCtx <> 0 Then
        ImmSetConversionStatus mImeCtx, mOldConv, mOldSent
        ImmReleaseContext mImeHwnd, mImeCtx
        mImeCtx = 0
    End If
End Sub

' 诊断：输入法接管状态
Public Function DebugImeState() As String
    Dim hFoc As LongPtr, himc As LongPtr
    Dim conv As Long, sent As Long, freshConv As Long, ctxConv As Long
    On Error Resume Next
    hFoc = GetFocus()
    himc = ImmGetContext(hFoc)
    If himc <> 0 Then
        ImmGetConversionStatus himc, conv, sent
        freshConv = conv
        ImmReleaseContext hFoc, himc
    End If
    If mImeCtx <> 0 Then ImmGetConversionStatus mImeCtx, ctxConv, sent
    DebugImeState = "switched=" & mImeSwitched & _
                    "; ctx=" & CLng(mImeCtx) & _
                    "; ctxConv=" & ctxConv & _
                    "; freshConv=" & freshConv & _
                    "; oldConv=" & mOldConv & _
                    "; armed=" & mKeyOn
End Function


' ---------------- 默认保存目录 ----------------
' 用户设置优先；没设置过就用系统「下载」目录（可能是被重定向过的路径）
Public Function DefaultSaveDir() As String
    Dim d As String
    On Error Resume Next
    d = Trim$(CfgStr("SaveDir", ""))
    If Len(d) > 0 Then
        If FolderExists(d) Then
            DefaultSaveDir = d
            Exit Function
        End If
    End If
    d = DownloadsDir()
    If Len(d) = 0 Then d = DataDir()
    DefaultSaveDir = d
End Function

Private Function DownloadsDir() As String
    Dim sh As Object, v As String
    On Error Resume Next
    Set sh = CreateObject("WScript.Shell")
    If sh Is Nothing Then Exit Function
    v = ""
    ' 下载文件夹的 KnownFolder GUID；值可能带 %USERPROFILE% 等环境变量
    v = CStr(sh.RegRead("HKCU\Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders\{374DE290-123F-4565-9164-39C4925E467B}"))
    If Err.Number <> 0 Then
        Err.Clear
        v = ""
    End If
    If Len(v) > 0 Then
        v = CStr(sh.ExpandEnvironmentStrings(v))
        If FolderExists(v) Then
            DownloadsDir = v
            Exit Function
        End If
    End If
    v = Environ$("USERPROFILE")
    If Len(v) > 0 Then
        v = v & "\Downloads"
        If FolderExists(v) Then DownloadsDir = v
    End If
End Function

' 右键菜单「设置保存目录…」
Public Sub ChooseSaveDir()
    Dim cur As String, d As String
    On Error GoTo failed
    cur = DefaultSaveDir()
    d = PickFolder(cur)
    If Len(d) = 0 Then Exit Sub
    CfgPutStr "SaveDir", d
    Flash "默认保存目录已改为：" & d
    Exit Sub
failed:
    LogErr "ChooseSaveDir"
End Sub

Private Function PickFolder(ByVal initial As String) As String
    Dim fd As Object
    On Error Resume Next
    Set fd = Application.FileDialog(4)      ' 4 = msoFileDialogFolderPicker
    If fd Is Nothing Then Exit Function
    fd.Title = "选择默认保存目录"
    fd.AllowMultiSelect = False
    If Len(initial) > 0 Then fd.InitialFileName = initial
    If fd.Show = -1 Then PickFolder = CStr(fd.SelectedItems(1))
End Function

' ---------------- 保存 ----------------
' s 键 / 无界面调用：存当前预览的图到默认目录，返回落地路径
Public Function SaveCurrentImageTo(ByVal dir As String) As String
    Dim src As String
    On Error Resume Next
    src = PreviewMediaPath()
    If Len(src) = 0 Then Exit Function
    SaveCurrentImageTo = CopyImageTo(src, dir, PreviewSaveBaseName())
    mLastSaved = SaveCurrentImageTo
End Function

Public Function LastSavedPath() As String
    LastSavedPath = mLastSaved
End Function

' OnKey 回调 & 右键菜单「保存到默认目录」
Public Sub SavePreviewImage()
    Dim dir As String, dst As String
    On Error Resume Next
    LogLine "KEY fired vis=" & PreviewVisible() & " media=" & PreviewMediaPath()
    If Not PreviewVisible() Then Exit Sub
    ' 保存期间不许被打断：连按两下 s 时，第二下会打断第一下正在进行的文件复制
    CancelKeyOff
    dir = DefaultSaveDir()
    dst = CopyImageTo(PreviewMediaPath(), dir, PreviewSaveBaseName())
    mLastSaved = dst
    If Len(dst) = 0 Then
        Flash "保存失败：图片不可读或目录不可写（" & dir & "）"
        LogLine "SavePreviewImage FAILED dir=[" & dir & "]"
        CancelKeyOn
        Exit Sub
    End If
    If gTrace Then LogLine "SavePreviewImage -> " & dst
    ToastShow "已保存到 " & LeafName(dir), FileNameOf(dst)
    Flash dst
    CancelKeyOn
End Sub

' 菜单：把当前选中单元格的图片存到默认目录（不需要预览窗可见）
Public Sub SaveSelectedToDefaultDir()
    Dim rng As Range, path As String, dir As String, dst As String
    Dim w As Long, h As Long
    On Error GoTo failed
    If TypeName(Selection) <> "Range" Then Exit Sub
    Set rng = Selection.Cells(1, 1)
    path = IndexMedia(CStr(rng.Worksheet.Name), CStr(rng.Address(False, False)), w, h)
    If Len(path) = 0 Then
        MsgBox "当前单元格没有可导出的内嵌图片。", vbInformation, APP_TITLE
        Exit Sub
    End If
    dir = DefaultSaveDir()
    dst = CopyImageTo(path, dir, StripExt(CStr(ActiveWorkbook.Name)) & "_" & CStr(rng.Address(False, False)))
    mLastSaved = dst
    If Len(dst) = 0 Then
        MsgBox "保存失败：目标目录不可写。" & vbCrLf & dir, vbExclamation, APP_TITLE
        Exit Sub
    End If
    ToastShow "已保存到 " & LeafName(dir), FileNameOf(dst)
    Flash dst
    Exit Sub
failed:
    LogErr "SaveSelectedToDefaultDir"
End Sub

' 复制源图到 dir，重名自动加 (2)(3)，返回最终路径；失败返回空串
Private Function CopyImageTo(ByVal src As String, ByVal dir As String, ByVal baseName As String) As String
    Dim ext As String, dst As String
    On Error GoTo failed
    If Len(src) = 0 Then Exit Function
    If Not FileExists(src) Then Exit Function
    dir = Trim$(dir)
    If Len(dir) = 0 Then dir = DefaultSaveDir()
    EnsureFolder dir
    If Not FolderExists(dir) Then Exit Function
    ext = ExtOf(src)
    If Len(ext) = 0 Then ext = ".png"
    baseName = SanitizeName(baseName)
    If Len(baseName) = 0 Then baseName = "image"
    dst = UniquePath(dir, baseName, ext)
    If FileExists(dst) Then Kill dst
    FileCopy src, dst
    CopyImageTo = dst
    Exit Function
failed:
    LogErr "CopyImageTo"
End Function

' 不覆盖已有文件：xxx.jpeg / xxx (2).jpeg / ...
Private Function UniquePath(ByVal dir As String, ByVal baseName As String, ByVal ext As String) As String
    Dim p As String, i As Long
    p = dir & "\" & baseName & ext
    If Not FileExists(p) Then
        UniquePath = p
        Exit Function
    End If
    For i = 2 To 999
        p = dir & "\" & baseName & " (" & i & ")" & ext
        If Not FileExists(p) Then
            UniquePath = p
            Exit Function
        End If
    Next i
    UniquePath = dir & "\" & baseName & "_" & Format$(Now, "hhmmss") & ext
End Function

' 文件名里不能出现的字符统一换成下划线
Private Function SanitizeName(ByVal s As String) As String
    Dim bad As Variant, i As Long, ch As String
    bad = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For i = LBound(bad) To UBound(bad)
        s = Replace(s, CStr(bad(i)), "_")
    Next i
    SanitizeName = Trim$(s)
End Function

' ---------------- 提示 ----------------
' 每个 Excel 会话只在首次弹出预览时提示一次「按 S 保存」，避免反复刷状态栏
Public Sub SaveHintOnce()
    On Error Resume Next
    If mHintShown Then Exit Sub
    mHintShown = True
    Application.OnTime Now, "'" & ThisWorkbook.Name & "'!ShowSaveHint"
End Sub

Public Sub ShowSaveHint()
    Flash "提示：光标停在图片上按 S 可直接保存到 " & DefaultSaveDir()
End Sub

Private Sub Flash(ByVal msg As String)
    On Error Resume Next
    Application.StatusBar = msg
    Application.OnTime Now + TimeSerial(0, 0, FLASH_SECS), "ClearStatus"
End Sub
