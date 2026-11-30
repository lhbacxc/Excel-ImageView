Attribute VB_Name = "modHover"
Option Explicit
' 悬停检测：定时轮询光标，命中「单元格内图片」后延迟弹出预览

Public gHoverEnabled As Boolean

Private Const TICK_MS As Long = 110
Private Const HOVER_DELAY As Long = 220
Private Const SEP As String = vbTab

Private gTimerId As LongPtr
Private gInTick As Boolean
Private gLastX As Long
Private gLastY As Long
Private gPendingKey As String
Private gPendingTick As Long
Private gShownKey As String
Private mTicks As Long

Public Sub HoverStart()
    On Error Resume Next
    If gTimerId <> 0 Then Exit Sub
    gInTick = False
    gLastX = -1
    gLastY = -1
    gPendingKey = ""
    gShownKey = ""
    gTimerId = SetTimer(0, 0, TICK_MS, AddressOf HoverTimerProc)
    If gTimerId = 0 Then LogLine "HoverStart: SetTimer 失败"
End Sub

Public Sub HoverStop()
    On Error Resume Next
    If gTimerId <> 0 Then KillTimer 0, gTimerId
    gTimerId = 0
    gPendingKey = ""
    gShownKey = ""
    PreviewHide
End Sub

Public Sub HoverReset()
    On Error Resume Next
    gPendingKey = ""
    gShownKey = ""
    PreviewHide
End Sub

Public Function HoverRunning() As Boolean
    HoverRunning = (gTimerId <> 0)
End Function

' 供 Win32 回调
Public Sub HoverTimerProc(ByVal hWnd As LongPtr, ByVal uMsg As Long, ByVal idEvent As LongPtr, ByVal dwTime As Long)
    If gInTick Then Exit Sub
    gInTick = True
    ' 轮询体内不允许被打断：否则宏运行期间按 s（OnKey 绑定键）或按 Esc，
    ' Excel 会打断当前宏并弹出「代码执行被中断」，把 Excel 卡进调试态。
    CancelKeyOff
    On Error GoTo done
    mTicks = mTicks + 1
    If mTicks = 1 And gTrace Then LogLine "HoverTick: first tick"
    ToastTick
    HoverTick
done:
    If Err.Number <> 0 Then LogErr "HoverTick"
    CancelKeyOn
    gInTick = False
End Sub

Private Sub HoverTick()
    Dim p As POINTAPI, key As String
    On Error Resume Next
    ' 保险：预览不可见时确保 s 键已归还（避免异常路径把按键留在接管状态）
    If Not PreviewVisible() Then SaveKeyHookOff
    ' 预览期间保持输入法英文状态，否则 ONKEY 收不到 s
    SaveKeyKeepAlive
    If Not gHoverEnabled Then
        If Len(gShownKey) > 0 Then
            gShownKey = ""
            PreviewHide
        End If
        Exit Sub
    End If
    If GetCursorPos(p) = 0 Then Exit Sub

    ' 光标未移动：只检查延迟是否到点
    If p.x = gLastX And p.y = gLastY Then
        If Len(gPendingKey) > 0 And gPendingKey <> gShownKey Then
            If (GetTickCount() - gPendingTick) >= HOVER_DELAY Then ShowPending
        End If
        Exit Sub
    End If
    gLastX = p.x
    gLastY = p.y

    key = CellKeyAt(p.x, p.y)
    If gTrace Then LogLine "Tick " & p.x & "," & p.y & " key=[" & key & "] shown=[" & gShownKey & "]"
    If Len(key) = 0 Then
        gPendingKey = ""
        If Len(gShownKey) > 0 Then
            gShownKey = ""
            PreviewHide
        End If
        Exit Sub
    End If
    If key = gShownKey Then Exit Sub
    ' 已在显示别的图片：立即切换内容，避免来回闪烁
    If Len(gShownKey) > 0 Then
        gPendingKey = key
        ShowPending
        Exit Sub
    End If
    ' 首次出现：延迟，避免鼠标扫过时频繁弹窗
    If key <> gPendingKey Then
        gPendingKey = key
        gPendingTick = GetTickCount()
        Exit Sub
    End If
    If (GetTickCount() - gPendingTick) >= HOVER_DELAY Then ShowPending
End Sub

' 光标下的「工作表!地址」，不是内嵌图则返回空串
Private Function CellKeyAt(ByVal x As Long, ByVal y As Long) As String
    Dim hit As Object, shName As String, addr As String
    On Error Resume Next
    If Not Application.Visible Then Exit Function
    If Application.WindowState = xlMinimized Then Exit Function
    If Application.Workbooks.Count = 0 Then Exit Function
    Set hit = Application.ActiveWindow.RangeFromPoint(x, y)
    If hit Is Nothing Then Exit Function
    If TypeName(hit) <> "Range" Then Exit Function
    If gTrace Then LogLine "  hit=" & TypeName(hit) & " addr=" & CStr(hit.Address(False, False)) & " rich=" & hit.HasRichDataType
    If Not hit.HasRichDataType Then Exit Function
    shName = CStr(hit.Worksheet.Name)
    addr = CStr(hit.Address(False, False))
    If Len(shName) = 0 Or Len(addr) = 0 Then Exit Function
    If Not IndexHas(shName, addr) Then Exit Function
    CellKeyAt = shName & SEP & addr
End Function

Private Sub ShowPending()
    Dim path As String, w As Long, h As Long, pos As POINTAPI
    Dim i As Long, sheetName As String, addr As String, label As String
    On Error Resume Next
    If Len(gPendingKey) = 0 Then Exit Sub
    i = InStr(gPendingKey, SEP)
    If i = 0 Then Exit Sub
    sheetName = Left$(gPendingKey, i - 1)
    addr = Mid$(gPendingKey, i + 1)
    path = IndexMedia(sheetName, addr, w, h)
    If gTrace Then LogLine "ShowPending [" & sheetName & "!" & addr & "] path=[" & path & "] " & w & "x" & h
    If Len(path) = 0 Then
        gPendingKey = ""
        Exit Sub
    End If
    If GetCursorPos(pos) = 0 Then Exit Sub
    ' 保存文件名主干：工作簿名_单元格
    label = StripExt(CStr(ActiveWorkbook.Name)) & "_" & Replace(addr, "$", "")
    PreviewShow path, w, h, pos.x, pos.y, label
    If PreviewVisible() Then
        gShownKey = gPendingKey
    Else
        gPendingKey = ""
    End If
End Sub
