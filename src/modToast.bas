Attribute VB_Name = "modToast"
Option Explicit
' 轻量 toast：保存成功后浮出一块深色提示条，约 1.5 秒自动消失
'
' 关键取舍：
'   * 不抢焦点（WS_EX_NOACTIVATE + SWP_NOACTIVATE），不影响用户继续操作单元格；
'   * 鼠标穿透（WS_EX_TRANSPARENT），提示条盖住的区域点下去仍然落到 Excel 上；
'   * 关闭由已有的悬停定时器（110ms）驱动收尾，不额外起计时器；
'   * 窗口尺寸按窗体自身的 pt→px 比例换算，避免高分屏下文字被裁掉。

Private Const CAP_TOAST As String = "ExcelImageViewToast"
Private Const TOAST_PT_W As Single = 276
Private Const TOAST_PT_H As Single = 50
Private Const TOAST_LIFE_MS As Long = 1500
Private Const TOAST_GAP As Long = 10

Private mHwnd As LongPtr
Private mReady As Boolean
Private mShown As Boolean
Private mUntil As Double
Private mPxPerPt As Single
Private mRegionDone As Boolean

Public Sub ToastInit()
    Dim r As RECTAPI
    On Error Resume Next
    If mReady And mHwnd <> 0 Then Exit Sub
    Load frmToast
    frmToast.Width = 40
    frmToast.Height = 26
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
    If WindowRect(mHwnd, r) Then
        If frmToast.Width > 0 Then mPxPerPt = (r.Right - r.Left) / frmToast.Width
    End If
    If mPxPerPt <= 0 Then mPxPerPt = 4 / 3
    SetOverlayStyles mHwnd
    RemoveCaption mHwnd
    frmToast.Caption = ""
    HideWindow mHwnd
    ' 首次创建窗体会抢焦点：只在预览没持焦点时还给 Excel，
    ' 否则会把焦点从预览窗抢走，接下来的按键就进不了窗体了
    If Not gPreviewHoldsFocus Then SetForegroundWindow Application.Hwnd
    mShown = False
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
                      "; rect=" & r.Left & "," & r.Top & "," & r.Right & "," & r.Bottom & _
                      "; size=" & (r.Right - r.Left) & "x" & (r.Bottom - r.Top) & _
                      "; screen=" & ScreenW() & "x" & ScreenH()
End Function

Public Sub ToastShow(ByVal title As String, ByVal detail As String)
    Dim r As RECTAPI, pr As RECTAPI, x As Long, y As Long
    Dim w As Long, h As Long
    On Error Resume Next
    If Not mReady Then ToastInit
    If mHwnd = 0 Then Exit Sub
    frmToast.ApplyText Shorten(title, 34), Shorten(detail, 46)
    w = CLng(TOAST_PT_W * mPxPerPt)
    h = CLng(TOAST_PT_H * mPxPerPt)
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

    SetWindowPos mHwnd, HWND_TOPMOST, x, y, w, h, SWP_NOACTIVATE Or SWP_SHOWWINDOW
    If Not mRegionDone Then
        RoundCorners mHwnd, w, h
        mRegionDone = True
    End If
    mUntil = CDbl(GetTickCount()) + TOAST_LIFE_MS
    mShown = True
End Sub

' 由悬停定时器每 110ms 调用
Public Sub ToastTick()
    On Error Resume Next
    If Not mShown Then Exit Sub
    If CDbl(GetTickCount()) < mUntil Then Exit Sub
    ToastHide
End Sub

Public Sub ToastHide()
    On Error Resume Next
    If mHwnd <> 0 Then HideWindow mHwnd
    mShown = False
End Sub

Public Sub ToastTerminate()
    On Error Resume Next
    If mHwnd <> 0 Then
        HideWindow mHwnd
        If mReady Then frmToast.Hide
        Unload frmToast
    End If
    mShown = False
    mHwnd = 0
    mReady = False
End Sub

Private Sub RoundCorners(ByVal hWnd As LongPtr, ByVal w As Long, ByVal h As Long)
    Dim hr As LongPtr
    On Error Resume Next
    hr = CreateRoundRectRgn(0, 0, w + 1, h + 1, 14, 14)
    If hr = 0 Then Exit Sub
    SetWindowRgn hWnd, hr, True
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
