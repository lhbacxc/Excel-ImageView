Attribute VB_Name = "modPreview"
Option Explicit
' 预览窗口：显示/隐藏、像素级定位与缩放

Private Const FORM_CAPTION As String = "ExcelImageViewPreview"

Private mHwnd As LongPtr
Private mReady As Boolean
Private mVisible As Boolean
' 当前正在预览的内容：供「按 S 保存」使用
Private mCurPath As String
Private mCurLabel As String
' 预览窗此刻是否持有键盘焦点（决定 App_WindowDeactivate 要不要把预览收掉）
Public gPreviewHoldsFocus As Boolean

Public Sub PreviewInit()
    On Error Resume Next
    If mReady And mHwnd <> 0 Then Exit Sub
    Load frmPreview                    ' 触发 Initialize
    frmPreview.Width = 40              ' 先缩到最小、移出屏幕，避免闪屏
    frmPreview.Height = 30
    frmPreview.Left = -4000
    frmPreview.Top = -4000
    ' 用唯一标题定位句柄：机器上可能还有别的 ThunderDFrame（比如 toast 窗体）
    frmPreview.Caption = FORM_CAPTION
    frmPreview.Show vbModeless
    mHwnd = FindWindow("ThunderDFrame", FORM_CAPTION)
    If mHwnd = 0 Then mHwnd = FindWindow("ThunderDFrame", vbNullString)
    If mHwnd = 0 Then
        LogLine "PreviewInit: 未找到预览窗体"
        Exit Sub
    End If
    SetToolWindowStyles mHwnd
    RemoveCaption mHwnd
    ' 已拿到句柄，清空标题，避免 MSForms 在客户区顶部绘制标题条
    frmPreview.Caption = ""
    HideWindow mHwnd
    ' 隐藏后把焦点还给 Excel（首次创建窗体时曾抢焦点）
    SetForegroundWindow Application.Hwnd
    mVisible = False
    mReady = True
End Sub

Public Function PreviewVisible() As Boolean
    PreviewVisible = mVisible
End Function

' 当前预览的媒体文件绝对路径（无预览时为空串）
Public Function PreviewMediaPath() As String
    PreviewMediaPath = mCurPath
End Function

' 保存时用的文件名主干，形如「工作簿名_A1」
Public Function PreviewSaveBaseName() As String
    PreviewSaveBaseName = mCurLabel
End Function

' 预览窗在屏幕上的矩形（供 toast 定位）
' 把键盘焦点还给预览窗。toast 显示/收起后调用：
' toast 是无边框弹出窗，Windows 可能在它隐藏时把激活权交给 Excel，
' 那样后续按 s 就漏进单元格了。
Public Sub PreviewFocus()
    On Error Resume Next
    If mReady And mHwnd <> 0 Then SetForegroundWindow mHwnd
End Sub

Public Function PreviewRect(ByRef r As RECTAPI) As Boolean
    On Error Resume Next
    If mHwnd = 0 Then Exit Function
    PreviewRect = WindowRect(mHwnd, r)
End Function

' 诊断：窗体窗口样式与矩形
Public Function DebugForm() As String
    Dim st As Long, ex As Long, r As RECTAPI
    On Error Resume Next
    If mHwnd = 0 Then
        DebugForm = "hwnd=0"
        Exit Function
    End If
    st = CLng(GetWindowLongPtr(mHwnd, GWL_STYLE))
    ex = CLng(GetWindowLongPtr(mHwnd, GWL_EXSTYLE))
    WindowRect mHwnd, r
    Dim cr As RECTAPI
    GetClientRect mHwnd, cr
    DebugForm = "hwnd=" & CLng(mHwnd) & " style=" & st & " hasCaption=" & ((st And WS_CAPTION) <> 0) & _
                " ex=" & ex & " border=" & frmPreview.BorderStyle & _
                " rect=" & r.Left & "," & r.Top & "," & r.Right & "," & r.Bottom & _
                " client=" & (cr.Right - cr.Left) & "x" & (cr.Bottom - cr.Top)
End Function

Public Sub PreviewHide()
    On Error Resume Next
    If mHwnd <> 0 Then HideWindow mHwnd
    If mVisible Then LogLine "PREVIEW hide"
    mVisible = False
    mCurPath = ""
    mCurLabel = ""
    ' 焦点还给 Excel，并把 IME 状态还原
    gPreviewHoldsFocus = False
    If Application.Visible Then SetForegroundWindow Application.Hwnd
    SaveKeyHookOff
End Sub

Public Sub PreviewShow(ByVal mediaPath As String, ByVal imgW As Long, ByVal imgH As Long, _
                       ByVal cursorX As Long, ByVal cursorY As Long, _
                       ByVal sourceLabel As String)
    Dim maxW As Long, maxH As Long, dw As Long, dh As Long
    Dim exR As RECTAPI, leftPx As Long, topPx As Long, ok As Boolean
    Dim hTop As LongPtr
    On Error Resume Next
    If Not mReady Or mHwnd = 0 Then PreviewInit
    If mHwnd = 0 Then Exit Sub
    If Len(mediaPath) = 0 Then Exit Sub
    hTop = HWND_TOPMOST

    maxW = CfgLong("PreviewMaxW", 560)
    maxH = CfgLong("PreviewMaxH", 560)
    FitSize imgW, imgH, maxW, maxH, dw, dh
    If dw < 60 Or dh < 40 Then Exit Sub

    If Not frmPreview.LoadPictureFrom(mediaPath) Then
        LogLine "PreviewShow: 图片加载失败 " & mediaPath
        Exit Sub
    End If

    ' 先按目标尺寸调整窗口（不显示），让内部控件尺寸同步
    SetWindowPos mHwnd, hTop, 0, 0, dw, dh, SWP_NOMOVE Or SWP_NOACTIVATE
    RemoveCaption mHwnd
    frmPreview.FitImage

    ' 位置：优先显示在光标右下，越界则翻转到左上，并夹在屏幕/Excel 窗口范围内
    Dim limL As Long, limT As Long, limR As Long, limB As Long
    limL = 4
    limT = 4
    limR = ScreenW() - 8
    limB = ScreenH() - 8
    ok = WindowRect(Application.Hwnd, exR)
    If ok Then
        If exR.Left + 4 > limL Then limL = exR.Left + 4
        If exR.Top + 4 > limT Then limT = exR.Top + 4
        If exR.Right - 6 < limR Then limR = exR.Right - 6
        If exR.Bottom - 6 < limB Then limB = exR.Bottom - 6
    End If
    leftPx = cursorX + 18
    topPx = cursorY + 18
    If leftPx + dw > limR Then leftPx = cursorX - dw - 16
    If topPx + dh > limB Then topPx = cursorY - dh - 16
    If leftPx < limL Then leftPx = limL
    If topPx < limT Then topPx = limT

    SetWindowPos mHwnd, hTop, leftPx, topPx, dw, dh, SWP_NOACTIVATE Or SWP_SHOWWINDOW
    frmPreview.FitImage
    mVisible = True
    mCurPath = mediaPath
    mCurLabel = sourceLabel
    SaveKeyHookOn          ' 切输入法 + 让窗体接管键盘
    LogLine "PREVIEW show " & dw & "x" & dh
    ' 关键：把焦点交给预览窗自己。这样按 s 由 UserForm_KeyDown 处理，
    ' 不依赖 Excel 的 Application.OnKey（某些环境下它完全不派发）。
    gPreviewHoldsFocus = True
    SetForegroundWindow mHwnd
    SaveHintOnce
    If gTrace Then
        LogLine "PreviewShow " & dw & "x" & dh & " @" & leftPx & "," & topPx & _
                " lim=" & limL & "," & limT & "," & limR & "," & limB & _
                " scr=" & ScreenW() & "x" & ScreenH() & " rectOK=" & ok
    End If
End Sub

' 等比缩放到 maxW x maxH 之内
Private Sub FitSize(ByVal iw As Long, ByVal ih As Long, ByVal maxW As Long, ByVal maxH As Long, _
                    ByRef dw As Long, ByRef dh As Long)
    Dim r As Double
    If iw <= 0 Or ih <= 0 Then
        dw = 420: dh = 300
        Exit Sub
    End If
    If maxW < 160 Then maxW = 160
    If maxH < 120 Then maxH = 120
    r = iw / ih
    dw = iw: dh = ih
    If dw > maxW Then dw = maxW: dh = CLng(dw / r)
    If dh > maxH Then dh = maxH: dw = CLng(dh * r)
    ' 太小的图适当放大，保证可读
    If dw < 200 And dh < 200 Then
        dw = 200: dh = CLng(dw / r)
        If dh > maxH Then dh = maxH: dw = CLng(dh * r)
    End If
End Sub

Public Sub PreviewTerminate()
    On Error Resume Next
    If mHwnd <> 0 Then
        HideWindow mHwnd
        ' 先让 MSForms 状态与窗口一致，再卸载，避免残留窗体阻塞 Excel 退出
        If mReady Then frmPreview.Hide
        Unload frmPreview
    End If
    mVisible = False
    mCurPath = ""
    mCurLabel = ""
    SaveKeyHookOff
    mHwnd = 0
    mReady = False
End Sub
