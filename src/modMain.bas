Attribute VB_Name = "modMain"
Option Explicit
' 加载项生命周期、右键菜单、下载原图

Public Const APP_TITLE As String = "图片预览助手"
Private Const CAP_DOWNLOAD As String = "下载原图"
Private Const CAP_SAVE As String = "保存到默认目录"
Private Const CAP_DIR As String = "设置保存目录…"
Private Const CAP_TURN_OFF As String = "关闭悬停预览"
Private Const CAP_TURN_ON As String = "开启悬停预览"

Public gStartAt As Date

Private mStarted As Boolean
Private mBtnDownload As Object
Private mBtnSave As Object
Private mBtnDir As Object
Private mBtnToggle As Object
Private mAppEvents As clsAppEvents

' ---------------- 生命周期 ----------------
Public Sub Auto_Open()
    StartAddIn
End Sub

Public Sub Auto_Close()
    StopAddIn
End Sub

Public Sub StartAddIn()
    On Error Resume Next
    If mStarted Then Exit Sub
    mStarted = True
    LogLine "StartAddIn begin"
    LoadSettings
    CleanTempPkgs
    InstallCellMenu
    HoverStart
    LogLine "StartAddIn done hover=" & gHoverEnabled
End Sub

Public Sub StopAddIn()
    On Error Resume Next
    ' 取消尚未执行的延迟启动，避免关闭 Excel 后又被唤醒
    If gStartAt > 0 Then
        Application.OnTime gStartAt, "StartAddIn", , False
        gStartAt = 0
    End If
    mStarted = False
    HoverStop
    RemoveCellMenu
    SaveKeyHookOff
    ToastTerminate
    PreviewTerminate
    Set mAppEvents = Nothing
    LogLine "StopAddIn"
End Sub

Private Sub LoadSettings()
    On Error Resume Next
    gHoverEnabled = CfgBool("HoverEnabled", True)
    gTrace = CfgBool("Trace", False)
    Set mAppEvents = New clsAppEvents
    Set mAppEvents.App = Application
End Sub

' ---------------- 右键菜单 ----------------
Public Sub InstallCellMenu()
    Dim cb As Object, c As Object, s As Object, d As Object, t As Object
    On Error Resume Next
    Set cb = Application.CommandBars("Cell")
    If cb Is Nothing Then Exit Sub
    RemoveCellMenu
    ' Controls.Add(Type, Id, Parameter, Before, Temporary)；全晚绑定以兼容各版本类型库
    Set c = cb.Controls.Add(1, , , , True)
    If c Is Nothing Then
        LogErr "InstallCellMenu"
        Exit Sub
    End If
    c.Caption = CAP_DOWNLOAD
    c.Tag = "EIV_DL"
    c.BeginGroup = True
    c.OnAction = "DownloadOriginalImage"
    c.Visible = False
    Set mBtnDownload = c

    Set s = cb.Controls.Add(1, , , , True)
    If s Is Nothing Then Exit Sub
    s.Caption = CAP_SAVE
    s.Tag = "EIV_SAVE"
    s.OnAction = "SaveSelectedToDefaultDir"
    s.Visible = False
    Set mBtnSave = s

    Set d = cb.Controls.Add(1, , , , True)
    If d Is Nothing Then Exit Sub
    d.Caption = CAP_DIR
    d.Tag = "EIV_DIR"
    d.OnAction = "ChooseSaveDir"
    Set mBtnDir = d

    Set t = cb.Controls.Add(1, , , , True)
    If t Is Nothing Then Exit Sub
    t.Caption = CAP_TURN_OFF
    t.Tag = "EIV_TG"
    t.BeginGroup = True
    t.OnAction = "ToggleHoverPreview"
    Set mBtnToggle = t
End Sub

Public Sub RemoveCellMenu()
    Dim cb As Object, i As Long, ctl As Object, tg As String
    On Error Resume Next
    Set cb = Application.CommandBars("Cell")
    If Not cb Is Nothing Then
        For i = cb.Controls.Count To 1 Step -1
            Set ctl = cb.Controls(i)
            If Not ctl Is Nothing Then
                tg = ""
                tg = CStr(ctl.Tag)
                If tg = "EIV_DL" Or tg = "EIV_SAVE" Or tg = "EIV_DIR" Or tg = "EIV_TG" Then ctl.Delete
            End If
        Next i
    End If
    Set mBtnDownload = Nothing
    Set mBtnSave = Nothing
    Set mBtnDir = Nothing
    Set mBtnToggle = Nothing
End Sub

' 按 Tag 实时查找菜单项（Excel 会重建 CommandBar 控件，缓存引用会失效）
Private Function FindCtl(ByVal tag As String) As Object
    Dim cb As Object, i As Long, ctl As Object, tg As String
    On Error Resume Next
    Set cb = Application.CommandBars("Cell")
    If cb Is Nothing Then Exit Function
    For i = 1 To cb.Controls.Count
        Set ctl = cb.Controls(i)
        If Not ctl Is Nothing Then
            tg = ""
            tg = CStr(ctl.Tag)
            If tg = tag Then
                Set FindCtl = ctl
                Exit Function
            End If
        End If
    Next i
End Function

' 由选择变化事件调用（右键会先改变选择）
Public Sub MenuOnUpdate()
    Dim c As Object, want As String, has As Boolean
    On Error Resume Next
    has = SelectionHasInCellImage()
    Set c = FindCtl("EIV_DL")
    If Not c Is Nothing Then c.Visible = has
    Set c = FindCtl("EIV_SAVE")
    If Not c Is Nothing Then c.Visible = has
    Set c = FindCtl("EIV_TG")
    want = IIf(gHoverEnabled, CAP_TURN_OFF, CAP_TURN_ON)
    If CStr(c.Caption) <> want Then c.Caption = want
End Sub

Private Function SelectionHasInCellImage() As Boolean
    Dim s As Object
    On Error Resume Next
    Set s = Application.Selection
    If s Is Nothing Then Exit Function
    If TypeName(s) <> "Range" Then Exit Function
    If s.Cells.CountLarge <> 1 Then Exit Function
    SelectionHasInCellImage = s.HasRichDataType
End Function

' ---------------- 功能：开关 ----------------
Public Sub ToggleHoverPreview()
    On Error Resume Next
    gHoverEnabled = Not gHoverEnabled
    CfgPutBool "HoverEnabled", gHoverEnabled
    If Not gHoverEnabled Then HoverReset
    Application.StatusBar = IIf(gHoverEnabled, "悬停预览：已开启", "悬停预览：已关闭")
    Application.OnTime Now + TimeSerial(0, 0, 3), "ClearStatus"
End Sub

Public Sub ClearStatus()
    On Error Resume Next
    Application.StatusBar = False
End Sub

' 诊断：把光标移到指定单元格中心（在 Excel 的 DPI 上下文中换算，供自动化测试）
Public Function DebugPointCell(ByVal addr As String) As String
    Dim r As Range, x As Long, y As Long
    On Error Resume Next
    Set r = Range(addr)
    x = Application.ActiveWindow.PointsToScreenPixelsX(r.Left + r.Width / 2)
    y = Application.ActiveWindow.PointsToScreenPixelsY(r.Top + r.Height / 2)
    SetCursorPos x, y
    DebugPointCell = CStr(x) & "," & CStr(y)
End Function

' 无界面导出（供脚本/测试调用），返回保存路径
Public Function ExportOriginalTo(ByVal destPath As String) As String
    Dim rng As Range, path As String, w As Long, h As Long
    On Error GoTo failed
    If TypeName(Selection) <> "Range" Then Exit Function
    Set rng = Selection.Cells(1, 1)
    path = IndexMedia(CStr(rng.Worksheet.Name), CStr(rng.Address(False, False)), w, h)
    If Len(path) = 0 Then Exit Function
    If FileExists(destPath) Then Kill destPath
    FileCopy path, destPath
    ExportOriginalTo = destPath
    Exit Function
failed:
    LogErr "ExportOriginalTo"
End Function

' 注册为 Excel 加载项（等价于「文件→选项→加载项→浏览」）
Public Function InstallSelf() As String
    Dim ai As Object, p As String, n As Long, d As String, found As Boolean
    On Error GoTo failed
    p = ThisWorkbook.FullName
    ' 文件位于 Excel 的 AddIns 目录时，已被自动枚举，直接置为已安装即可
    For Each ai In Application.AddIns
        If LCase$(ai.FullName) = LCase$(p) Then
            ai.Installed = True
            found = True
            InstallSelf = "installed=" & ai.Installed & " name=" & ai.Name
            Exit Function
        End If
    Next ai
    If Not found Then
        Set ai = Application.AddIns.Add(p, False)
        If ai Is Nothing Then
            InstallSelf = "ADD-NULL path=" & p
            Exit Function
        End If
        ai.Installed = True
        InstallSelf = "installed(new)=" & ai.Installed & " name=" & ai.Name
    End If
    Exit Function
failed:
    n = Err.Number: d = Err.Description
    LogLine "InstallSelf ERR " & n & " " & d
    InstallSelf = "ERR " & n & " " & d
End Function

' 取消注册
Public Function UninstallSelf() As String
    Dim ai As Object
    On Error GoTo failed
    For Each ai In Application.AddIns
        If LCase$(ai.FullName) = LCase$(ThisWorkbook.FullName) Then
            ai.Installed = False
            UninstallSelf = "uninstalled=" & ai.Name
            Exit Function
        End If
    Next ai
    UninstallSelf = "not-found"
    Exit Function
failed:
    UninstallSelf = "ERR " & Err.Number & " " & Err.Description
End Function

' 诊断信息（构建自检用）
Public Function DebugState() As String
    Dim s As String
    On Error Resume Next
    s = "started=" & mStarted & _
        "; hoverOn=" & gHoverEnabled & _
        "; timer=" & HoverRunning() & _
        "; menu=" & (Not (mBtnDownload Is Nothing)) & _
        "; index=" & IndexCount() & _
        "; preview=" & PreviewVisible() & _
        "; sKey=" & SaveKeyHookActive() & _
        "; toast=" & ToastVisible()
    DebugState = s
End Function

' 诊断：保存功能状态
Public Function DebugSaveInfo() As String
    DebugSaveInfo = "sKey=" & SaveKeyHookActive() & _
                    "; sMode=" & SaveKeyMode() & _
                    "; preview=" & PreviewVisible() & _
                    "; media=" & PreviewMediaPath() & _
                    "; dir=" & DefaultSaveDir() & _
                    "; last=" & LastSavedPath() & _
                    "; toast=[" & ToastWindowInfo() & "]"
End Function

' 诊断：右键菜单项状态
Public Function DebugMenu() As String
    Dim s As String, c As Object
    On Error Resume Next
    s = "appEvents=" & (Not (mAppEvents Is Nothing)) & "; selImage=" & SelectionHasInCellImage()
    Set c = FindCtl("EIV_DL")
    If c Is Nothing Then
        s = s & "; btn=Nothing"
    Else
        s = s & "; btnVis=" & c.Visible
    End If
    Set c = FindCtl("EIV_TG")
    If c Is Nothing Then
        s = s & "; tog=Nothing"
    Else
        s = s & "; togCap=" & c.Caption
    End If
    DebugMenu = s
End Function

' ---------------- 功能：下载原图 ----------------
Public Sub DownloadOriginalImage()
    Dim rng As Range, sheetName As String, addr As String, path As String
    Dim w As Long, h As Long, suggested As String, dst As Variant, ext As String
    On Error GoTo failed
    If TypeName(Selection) <> "Range" Then
        MsgBox "请先选中包含图片的单元格。", vbInformation, APP_TITLE
        Exit Sub
    End If
    Set rng = Selection.Cells(1, 1)
    sheetName = CStr(rng.Worksheet.Name)
    addr = CStr(rng.Address(False, False))
    path = IndexMedia(sheetName, addr, w, h)
    If Len(path) = 0 Then
        MsgBox "当前单元格没有可导出的内嵌图片。" & vbCrLf & vbCrLf & _
               "本功能针对 Excel 365「放置在单元格中」的图片；" & vbCrLf & _
               "IMAGE 函数引用的网页图片、浮动图片暂不支持。", _
               vbInformation, APP_TITLE
        Exit Sub
    End If
    ext = ExtOf(path)
    If Len(ext) = 0 Then ext = ".png"
    suggested = StripExt(CStr(ActiveWorkbook.Name)) & "_" & Replace(addr, "$", "") & ext
    dst = Application.GetSaveAsFilename(InitialFileName:=suggested, _
            FileFilter:="图片文件 (*" & ext & "),*" & ext & ",所有文件 (*.*),*.*", _
            Title:="保存原图")
    If VarType(dst) = vbBoolean Then Exit Sub
    If Len(CStr(dst)) = 0 Then Exit Sub
    If FileExists(CStr(dst)) Then Kill CStr(dst)
    FileCopy path, CStr(dst)
    MsgBox "原图已保存：" & vbCrLf & CStr(dst), vbInformation, APP_TITLE
    Exit Sub
failed:
    LogErr "DownloadOriginalImage"
    MsgBox "导出失败：" & Err.Description, vbExclamation, APP_TITLE
End Sub
