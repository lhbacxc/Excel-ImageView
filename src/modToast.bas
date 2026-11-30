Attribute VB_Name = "modToast"
Option Explicit
' 保存成功提示卡：白底圆角卡 + 图标方块 + 两行文案 + 底部倒计时细线
' 动效：淡入上浮 170ms → 停留 1400ms（倒计时线走完）→ 淡出上移 230ms
'
' 关键取舍：
'   * 淡入淡出走分层窗口整窗 alpha（WS_EX_LAYERED + SetLayeredWindowAttributes），
'     不逐像素绘制、不引 GDI+，也不破坏鼠标穿透；
'   * 动画由独立 22ms 定时器驱动；悬停定时器每 110ms 也会调一次 ToastStep 兜底，
'     万一 SetTimer 起不来，提示仍能出现并收起（只是不丝滑）；
'   * 依旧不抢焦点（WS_EX_NOACTIVATE）、鼠标穿透（WS_EX_TRANSPARENT）；
'   * 宽度按文案自适应：用 Label.AutoSize 量出文字宽度再决定窗体宽度；
'   * 每次显示都重建圆角区域——宽度是变的，不能像以前那样只做一次。

Private Const CAP_TOAST As String = "ExcelImageViewToast"
Private Const TOAST_H_PT As Single = 56
Private Const TOAST_MIN_W_PT As Single = 215
Private Const TOAST_MAX_W_PT As Single = 320
Private Const TEXT_LEFT_PT As Single = 45
Private Const TEXT_RIGHT_PT As Single = 15
Private Const TOAST_GAP As Long = 10

Private Const ANIM_IN_MS As Long = 170
Private Const HOLD_MS As Long = 1400
Private Const ANIM_OUT_MS As Long = 230
Private Const RISE_PX As Long = 10
Private Const LIFT_PX As Long = 6
Private Const TIMER_MS As Long = 22

Private Const PHASE_IN As Long = 1
Private Const PHASE_HOLD As Long = 2
Private Const PHASE_OUT As Long = 3

Private mHwnd As LongPtr
Private mReady As Boolean
Private mShown As Boolean
Private mPxPerPt As Single
Private mW As Long
Private mH As Long
Private mX As Long
Private mY As Long
Private mPhase As Long
Private mPhaseAt As Double
Private mTimerId As LongPtr
Private mInTick As Boolean
Private mFrameDone As Boolean

Public Sub ToastInit()
    Dim r As RECTAPI
    On Error Resume Next
    If mReady And mHwnd <> 0 Then Exit Sub
    Load frmToast
    frmToast.Width = 100
    frmToast.Height = TOAST_H_PT
    frmToast.Left = -4000
    frmToast.Top = -4000
    ' 用唯一标题拿到自己的句柄：此时 frmPreview 可能已存在，按标题找才不会认错窗口
    frmToast.Caption = CAP_TOAST
    frmToast.Show vbModeless
    mHwnd = FindWindow("ThunderDFrame", CAP_TOAST)
    If mHwnd = 0 Then
        LogLine "ToastInit: 未找到 toast 窗体"
        Exit Sub
    End If
    SetOverlayStyles mHwnd
    ' 这里不剥边框：MSForms 在 Show 返回后还会异步重画一次，先前剥掉的会回来。
    ' 推迟到第一次真正显示 toast 时再剥（见 ToastShow）。
    MakeLayered mHwnd
    SetWindowAlpha mHwnd, 0
    ' 去掉外框之后再量像素/点比例：此时窗口宽度就是纯客户区宽度
    If WindowRect(mHwnd, r) Then
        If frmToast.Width > 0 Then mPxPerPt = (r.Right - r.Left) / frmToast.Width
    End If
    If mPxPerPt <= 0 Then mPxPerPt = 4 / 3
    frmToast.Caption = ""
    HideWindow mHwnd
    ' 首次创建窗体会抢焦点：只在预览没持焦点时还给 Excel，
    ' 否则会把焦点从预览窗抢走，接下来的按键就进不了窗体了
    If Not gPreviewHoldsFocus Then SetForegroundWindow Application.Hwnd
    mShown = False
    mPhase = 0
    mReady = True
End Sub

Public Function ToastVisible() As Boolean
    ToastVisible = mShown
End Function

' 诊断：toast 窗口是否真的显示在屏幕上（区域裁剪失误会导致窗口看不见但仍然"显示"）
Public Function ToastWindowInfo() As String
    Dim r As RECTAPI
    On Error Resume Next
    If mHwnd = 0 Then
        ToastWindowInfo = "hwnd=0"
        Exit Function
    End If
    WindowRect mHwnd, r
    ToastWindowInfo = "hwnd=" & CLng(mHwnd) & _
                      "; visible=" & (IsWindowVisible(mHwnd) <> 0) & _
                      "; phase=" & mPhase & _
                      "; rect=" & r.Left & "," & r.Top & "," & r.Right & "," & r.Bottom & _
                      "; size=" & (r.Right - r.Left) & "x" & (r.Bottom - r.Top) & _
                      "; screen=" & ScreenW() & "x" & ScreenH()
End Function

Public Sub ToastShow(ByVal title As String, ByVal detail As String)
    Dim pr As RECTAPI, x As Long, y As Long
    Dim wpt As Single, tw As Single
    Dim w As Long, h As Long
    On Error Resume Next
    If Not mReady Then ToastInit
    If mHwnd = 0 Then Exit Sub

    title = Shorten(title, 30)
    detail = Shorten(detail, 44)
    tw = frmToast.TextW(title, detail)
    wpt = TEXT_LEFT_PT + tw + TEXT_RIGHT_PT
    If wpt < TOAST_MIN_W_PT Then wpt = TOAST_MIN_W_PT
    If wpt > TOAST_MAX_W_PT Then wpt = TOAST_MAX_W_PT

    ' 改尺寸会触发 MSForms 重建窗口样式，去掉标题栏依赖这一步
    frmToast.Width = wpt
    frmToast.Height = TOAST_H_PT
    frmToast.Layout title, detail, wpt

    w = CLng(wpt * mPxPerPt)
    h = CLng(TOAST_H_PT * mPxPerPt)
    If w < 80 Or h < 24 Then Exit Sub

    ' 优先贴在预览窗正下方；下方放不下就翻到上方
    x = CursorX() + 18
    y = CursorY() + 18
    If PreviewRect(pr) Then
        x = pr.Left
        y = pr.Bottom + TOAST_GAP
        If y + h > ScreenH() - 8 Then y = pr.Top - h - TOAST_GAP
    End If
    If x + w > ScreenW() - 8 Then x = ScreenW() - w - 8
    If y + h > ScreenH() - 8 Then y = ScreenH() - h - 8
    If x < 8 Then x = 8
    If y < 8 Then y = 8

    mW = w
    mH = h
    mX = x
    mY = y
    mShown = True

    ' 先设 alpha=0 再显示，否则会闪一帧完全不透明
    frmToast.SetProgress 1
    SetWindowAlpha mHwnd, 0
    SetWindowPos mHwnd, HWND_TOPMOST, x, y + RISE_PX, w, h, SWP_NOACTIVATE Or SWP_SHOWWINDOW
    ' 注意：这里不能再调 RemoveCaption —— 它的 SetWindowPos(SWP_FRAMECHANGED)
    ' 没带 SWP_NOACTIVATE，会把焦点从预览窗抢走，接下来按 s 就漏进单元格。
    ' 样式在 ToastInit 里一次剥干净即可。
    RoundCorners mHwnd, w, h

    mPhase = PHASE_IN
    mPhaseAt = CDbl(GetTickCount())
    If Not StartAnimTimer() Then
        ' 定时器起不来：直接落到最终状态，收起交给悬停定时器的 ToastTick
        SetWindowAlpha mHwnd, 255
        MoveToast mY
        mPhase = PHASE_HOLD
        mPhaseAt = CDbl(GetTickCount())
    End If
    ' 第一次真正显示时剥边框：此时 MSForms 的异步重画已经结束
    If Not mFrameDone Then
        StripFrameToPopup mHwnd
        mFrameDone = True
        RoundCorners mHwnd, w, h
    End If
    ' 显示 toast 后立刻把焦点还给预览窗
    If PreviewVisible() Then PreviewFocus
End Sub

' 由悬停定时器每 110ms 调用：既兜底动画推进，也兜底收起
Public Sub ToastTick()
    On Error Resume Next
    If Not mShown Then Exit Sub
    ToastStep
End Sub

Public Sub ToastHide()
    On Error Resume Next
    StopAnimTimer
    If mHwnd <> 0 Then
        SetWindowAlpha mHwnd, 0
        HideWindow mHwnd
    End If
    mShown = False
    mPhase = 0
End Sub

Public Sub ToastTerminate()
    On Error Resume Next
    StopAnimTimer
    If mHwnd <> 0 Then
        HideWindow mHwnd
        If mReady Then frmToast.Hide
        Unload frmToast
    End If
    mShown = False
    mPhase = 0
    mHwnd = 0
    mReady = False
End Sub

' ---------------- 动画 ----------------

' 供 Win32 回调
Public Sub ToastTimerProc(ByVal hWnd As LongPtr, ByVal uMsg As Long, ByVal idEvent As LongPtr, ByVal dwTime As Long)
    If mInTick Then Exit Sub
    mInTick = True
    ' 与悬停定时器一致：体内不允许被 Ctrl+Break 打断，否则 Excel 会进调试态
    CancelKeyOff
    On Error GoTo done
    ToastStep
done:
    If Err.Number <> 0 Then LogErr "ToastStep"
    CancelKeyOn
    mInTick = False
End Sub

Private Sub ToastStep()
    Dim t As Double, p As Single
    On Error Resume Next
    If mPhase = 0 Or mHwnd = 0 Then Exit Sub
    t = CDbl(GetTickCount()) - mPhaseAt
    If t < 0 Then t = 0

    Select Case mPhase
    Case PHASE_IN
        p = CSng(t / ANIM_IN_MS)
        If p > 1 Then p = 1
        SetWindowAlpha mHwnd, CLng(255 * p)
        MoveToast mY + CLng(RISE_PX * (1 - p))
        If p >= 1 Then
            mPhase = PHASE_HOLD
            mPhaseAt = CDbl(GetTickCount())
        End If
    Case PHASE_HOLD
        p = CSng(t / HOLD_MS)
        If p > 1 Then p = 1
        frmToast.SetProgress 1 - p
        If p >= 1 Then
            mPhase = PHASE_OUT
            mPhaseAt = CDbl(GetTickCount())
        End If
    Case PHASE_OUT
        p = CSng(t / ANIM_OUT_MS)
        If p > 1 Then p = 1
        SetWindowAlpha mHwnd, CLng(255 * (1 - p))
        MoveToast mY - CLng(LIFT_PX * p)
        If p >= 1 Then ToastFinish
    End Select
End Sub

Private Sub ToastFinish()
    On Error Resume Next
    StopAnimTimer
    If mHwnd <> 0 Then
        SetWindowAlpha mHwnd, 0
        HideWindow mHwnd
    End If
    mShown = False
    mPhase = 0
    ' 隐藏时 Windows 可能把激活权交给 Excel，这里主动还回预览窗
    If PreviewVisible() Then PreviewFocus
End Sub

Private Sub MoveToast(ByVal y As Long)
    On Error Resume Next
    If mHwnd = 0 Then Exit Sub
    SetWindowPos mHwnd, HWND_TOPMOST, mX, y, 0, 0, SWP_NOSIZE Or SWP_NOACTIVATE
End Sub

Private Function StartAnimTimer() As Boolean
    On Error Resume Next
    If mTimerId = 0 Then mTimerId = SetTimer(0, 0, TIMER_MS, AddressOf ToastTimerProc)
    StartAnimTimer = (mTimerId <> 0)
End Function

Private Sub StopAnimTimer()
    On Error Resume Next
    If mTimerId <> 0 Then KillTimer 0, mTimerId
    mTimerId = 0
End Sub

Private Sub RoundCorners(ByVal hWnd As LongPtr, ByVal w As Long, ByVal h As Long)
    Dim hr As LongPtr, rad As Long
    On Error Resume Next
    rad = CLng(9 * mPxPerPt)          ' 约 12px @96dpi
    If rad < 6 Then rad = 6
    hr = CreateRoundRectRgn(0, 0, w + 1, h + 1, rad, rad)
    If hr = 0 Then Exit Sub
    SetWindowRgn hWnd, hr, True
    ' 注：本机分层窗口上 SetWindowRgn 返回成功但画面仍是直角（实测），
    ' 所以这里只是尽力而为；白卡靠浅灰描边立住，不依赖圆角。
End Sub

' 过长文本：保留头部 + 尾部（尾部往往才是序号/扩展名这类关键信息）
Private Function Shorten(ByVal s As String, ByVal maxLen As Long) As String
    On Error Resume Next
    If Len(s) <= maxLen Then
        Shorten = s
        Exit Function
    End If
    Shorten = Left$(s, maxLen - 15) & "..." & Right$(s, 12)
End Function
