Attribute VB_Name = "modWin32"
Option Explicit
' Win32 声明与窗口操作封装

Public Type POINTAPI
    x As Long
    y As Long
End Type

Public Type RECTAPI
    Left As Long
    Top As Long
    Right As Long
    Bottom As Long
End Type

' 低层键盘钩子回调收到的结构
Public Type KBDLLHOOKSTRUCT
    vkCode As Long
    scanCode As Long
    flags As Long
    time As Long
    dwExtraInfo As LongPtr
End Type

Public Const GWL_EXSTYLE As Long = -20
Public Const GWL_HWNDPARENT As Long = -8
Public Const GWL_STYLE As Long = -16
Public Const WS_CAPTION As Long = &HC00000
Public Const WS_BORDER As Long = &H800000
Public Const WS_DLGFRAME As Long = &H400000
Public Const WS_THICKFRAME As Long = &H40000
Public Const WS_POPUP As Long = &H80000000
Public Const WS_VISIBLE As Long = &H10000000
Public Const WS_CLIPCHILDREN As Long = &H2000000
Public Const WS_CLIPSIBLINGS As Long = &H4000000
Public Const LWA_ALPHA As Long = &H2
' 输入法（IME）控制
Public Const IME_CMODE_ALPHANUMERIC As Long = &H0
Public Const IME_CMODE_NATIVE As Long = &H1
Public Const SWP_FRAMECHANGED As Long = &H20
Public Const WS_EX_NOACTIVATE As Long = &H8000000
Public Const WS_EX_TOOLWINDOW As Long = &H80
Public Const WS_EX_TRANSPARENT As Long = &H20
Public Const WS_EX_LAYERED As Long = &H80000
Public Const SW_HIDE As Long = 0
Public Const SW_SHOWNOACTIVATE As Long = 4
Public Const HWND_TOPMOST As Long = -1
Public Const SWP_NOSIZE As Long = &H1
Public Const SWP_NOMOVE As Long = &H2
Public Const SWP_NOZORDER As Long = &H4
Public Const SWP_NOACTIVATE As Long = &H10
Public Const SWP_SHOWWINDOW As Long = &H40

#If VBA7 Then
    Public Declare PtrSafe Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
    Public Declare PtrSafe Function SetTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr, ByVal uElapse As Long, ByVal lpTimerFunc As LongPtr) As LongPtr
    Public Declare PtrSafe Function KillTimer Lib "user32" (ByVal hWnd As LongPtr, ByVal nIDEvent As LongPtr) As Long
    Public Declare PtrSafe Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
    Public Declare PtrSafe Function GetWindowRect Lib "user32" (ByVal hWnd As LongPtr, lpRect As RECTAPI) As Long
    Public Declare PtrSafe Function SetWindowPos Lib "user32" (ByVal hWnd As LongPtr, ByVal hWndInsertAfter As LongPtr, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal uFlags As Long) As Long
    Public Declare PtrSafe Function ShowWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal nCmdShow As Long) As Long
    Public Declare PtrSafe Function IsWindowVisible Lib "user32" (ByVal hWnd As LongPtr) As Long
    Public Declare PtrSafe Function GetForegroundWindow Lib "user32" () As LongPtr
    Public Declare PtrSafe Function SetForegroundWindow Lib "user32" (ByVal hWnd As LongPtr) As Long
    Public Declare PtrSafe Function GetTickCount Lib "kernel32" () As Long
    Public Declare PtrSafe Function SetCursorPos Lib "user32" (ByVal x As Long, ByVal y As Long) As Long
    Public Declare PtrSafe Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
    Public Declare PtrSafe Function GetClientRect Lib "user32" (ByVal hWnd As LongPtr, lpRect As RECTAPI) As Long
    Public Declare PtrSafe Function CreateRoundRectRgn Lib "gdi32" (ByVal x1 As Long, ByVal y1 As Long, ByVal x2 As Long, ByVal y2 As Long, ByVal w As Long, ByVal h As Long) As LongPtr
    Public Declare PtrSafe Function SetWindowRgn Lib "user32" (ByVal hWnd As LongPtr, ByVal hRgn As LongPtr, ByVal bRedraw As Long) As Long
    Public Declare PtrSafe Function SetLayeredWindowAttributes Lib "user32" (ByVal hWnd As LongPtr, ByVal crKey As Long, ByVal bAlpha As Byte, ByVal dwFlags As Long) As Long
    Public Declare PtrSafe Function GetFocus Lib "user32" () As LongPtr
    Public Declare PtrSafe Function ImmGetContext Lib "imm32" (ByVal hWnd As LongPtr) As LongPtr
    Public Declare PtrSafe Function ImmReleaseContext Lib "imm32" (ByVal hWnd As LongPtr, ByVal hIMC As LongPtr) As Long
    Public Declare PtrSafe Function ImmGetConversionStatus Lib "imm32" (ByVal hIMC As LongPtr, lpfdwConversion As Long, lpfdwSentence As Long) As Long
    Public Declare PtrSafe Function ImmSetConversionStatus Lib "imm32" (ByVal hIMC As LongPtr, ByVal fdwConversion As Long, ByVal fdwSentence As Long) As Long
    #If Win64 Then
    Public Declare PtrSafe Function GetWindowLongPtr Lib "user32" Alias "GetWindowLongPtrA" (ByVal hWnd As LongPtr, ByVal nIndex As Long) As LongPtr
    Public Declare PtrSafe Function SetWindowLongPtr Lib "user32" Alias "SetWindowLongPtrA" (ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
    Public Declare PtrSafe Function SetWindowLongA Lib "user32" (ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
    #Else
        Public Declare PtrSafe Function GetWindowLongPtr Lib "user32" Alias "GetWindowLongA" (ByVal hWnd As LongPtr, ByVal nIndex As Long) As LongPtr
        Public Declare PtrSafe Function SetWindowLongPtr Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As LongPtr, ByVal nIndex As Long, ByVal dwNewLong As LongPtr) As LongPtr
    #End If
#Else
    Public Declare Function GetCursorPos Lib "user32" (lpPoint As POINTAPI) As Long
    Public Declare Function SetTimer Lib "user32" (ByVal hWnd As Long, ByVal nIDEvent As Long, ByVal uElapse As Long, ByVal lpTimerFunc As Long) As Long
    Public Declare Function KillTimer Lib "user32" (ByVal hWnd As Long, ByVal nIDEvent As Long) As Long
    Public Declare Function FindWindow Lib "user32" Alias "FindWindowA" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
    Public Declare Function GetWindowRect Lib "user32" (ByVal hWnd As Long, lpRect As RECTAPI) As Long
    Public Declare Function SetWindowPos Lib "user32" (ByVal hWnd As Long, ByVal hWndInsertAfter As Long, ByVal x As Long, ByVal y As Long, ByVal cx As Long, ByVal cy As Long, ByVal uFlags As Long) As Long
    Public Declare Function ShowWindow Lib "user32" (ByVal hWnd As Long, ByVal nCmdShow As Long) As Long
    Public Declare Function IsWindowVisible Lib "user32" (ByVal hWnd As Long) As Long
    Public Declare Function GetForegroundWindow Lib "user32" () As Long
    Public Declare Function SetForegroundWindow Lib "user32" (ByVal hWnd As Long) As Long
    Public Declare Function GetTickCount Lib "kernel32" () As Long
    Public Declare Function SetCursorPos Lib "user32" (ByVal x As Long, ByVal y As Long) As Long
    Public Declare Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
    Public Declare Function GetClientRect Lib "user32" (ByVal hWnd As Long, lpRect As RECTAPI) As Long
    Public Declare Function CreateRoundRectRgn Lib "gdi32" (ByVal x1 As Long, ByVal y1 As Long, ByVal x2 As Long, ByVal y2 As Long, ByVal w As Long, ByVal h As Long) As Long
    Public Declare Function SetWindowRgn Lib "user32" (ByVal hWnd As Long, ByVal hRgn As Long, ByVal bRedraw As Long) As Long
    Public Declare Function SetLayeredWindowAttributes Lib "user32" (ByVal hWnd As Long, ByVal crKey As Long, ByVal bAlpha As Byte, ByVal dwFlags As Long) As Long
    Public Declare Function GetFocus Lib "user32" () As Long
    Public Declare Function ImmGetContext Lib "imm32" (ByVal hWnd As Long) As Long
    Public Declare Function ImmReleaseContext Lib "imm32" (ByVal hWnd As Long, ByVal hIMC As Long) As Long
    Public Declare Function ImmGetConversionStatus Lib "imm32" (ByVal hIMC As Long, lpfdwConversion As Long, lpfdwSentence As Long) As Long
    Public Declare Function ImmSetConversionStatus Lib "imm32" (ByVal hIMC As Long, ByVal fdwConversion As Long, ByVal fdwSentence As Long) As Long
    Public Declare Function GetWindowLongPtr Lib "user32" Alias "GetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long) As Long
    Public Declare Function SetWindowLongPtr Lib "user32" Alias "SetWindowLongA" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
    Public Declare Function SetWindowLongA Lib "user32" (ByVal hWnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
#End If

' 取光标位置（屏幕像素）
Public Function CursorX() As Long
    Dim p As POINTAPI
    If GetCursorPos(p) <> 0 Then CursorX = p.x
End Function

Public Function CursorY() As Long
    Dim p As POINTAPI
    If GetCursorPos(p) <> 0 Then CursorY = p.y
End Function

' 指定窗口在屏幕上的矩形
Public Function WindowRect(ByVal hWnd As LongPtr, ByRef r As RECTAPI) As Boolean
    If hWnd = 0 Then Exit Function
    WindowRect = (GetWindowRect(hWnd, r) <> 0)
End Function

' 以像素移动/缩放窗口，不激活
Public Sub MoveWindowPx(ByVal hWnd As LongPtr, ByVal LeftPx As Long, ByVal TopPx As Long, _
                        ByVal WidthPx As Long, ByVal HeightPx As Long)
    If hWnd = 0 Then Exit Sub
    SetWindowPos hWnd, HWND_TOPMOST, LeftPx, TopPx, WidthPx, HeightPx, SWP_NOACTIVATE Or SWP_SHOWWINDOW
End Sub

Public Sub ShowWindowNoActivate(ByVal hWnd As LongPtr)
    If hWnd = 0 Then Exit Sub
    ShowWindow hWnd, SW_SHOWNOACTIVATE
End Sub

Public Sub HideWindow(ByVal hWnd As LongPtr)
    If hWnd = 0 Then Exit Sub
    ShowWindow hWnd, SW_HIDE
End Sub

' 设为工具窗口（避免出现在任务栏/Alt-Tab）。位运算在 Long 上完成，避免 LongPtr 差异
' 注意：不再加 WS_EX_NOACTIVATE —— 预览窗需要能被激活，才能自己接收按键
Public Sub SetToolWindowStyles(ByVal hWnd As LongPtr)
    Dim ex As Long
    On Error Resume Next
    If hWnd = 0 Then Exit Sub
    ex = CLng(GetWindowLongPtr(hWnd, GWL_EXSTYLE))
    ex = ex Or WS_EX_TOOLWINDOW
    ex = ex And Not WS_EX_NOACTIVATE
#If VBA7 Then
    SetWindowLongPtr hWnd, GWL_EXSTYLE, CLngPtr(ex)
#Else
    SetWindowLongPtr hWnd, GWL_EXSTYLE, ex
#End If
End Sub

' 提示条专用：工具窗口 + 不激活 + 鼠标穿透（点击落到下面的 Excel 上）
Public Sub SetOverlayStyles(ByVal hWnd As LongPtr)
    Dim ex As Long
    On Error Resume Next
    If hWnd = 0 Then Exit Sub
    ex = CLng(GetWindowLongPtr(hWnd, GWL_EXSTYLE))
    ex = ex Or WS_EX_NOACTIVATE Or WS_EX_TOOLWINDOW Or WS_EX_TRANSPARENT
#If VBA7 Then
    SetWindowLongPtr hWnd, GWL_EXSTYLE, CLngPtr(ex)
#Else
    SetWindowLongPtr hWnd, GWL_EXSTYLE, ex
#End If
End Sub

' 预览窗专用：只清 WS_CAPTION。不要动其它样式位——预览窗要靠这些位收键盘。
' 历史上这里的 SetWindowPos 没带 SWP_NOACTIVATE，已经补上。
Public Sub RemoveCaption(ByVal hWnd As LongPtr)
    Dim st As Long
    On Error Resume Next
    If hWnd = 0 Then Exit Sub
    st = CLng(GetWindowLongPtr(hWnd, GWL_STYLE))
    st = st And Not WS_CAPTION
#If VBA7 Then
    SetWindowLongPtr hWnd, GWL_STYLE, CLngPtr(st)
#Else
    SetWindowLongPtr hWnd, GWL_STYLE, st
#End If
    SetWindowPos hWnd, 0, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE Or SWP_NOZORDER Or SWP_NOACTIVATE Or SWP_FRAMECHANGED
End Sub

' toast 专用：本机 GetWindowLongPtr(GWL_STYLE) 在 toast 上读回 0，读-改-写会把样式清空，
' 标题栏反而留在屏幕上；所以直接写死一组最小样式。绝不能用在预览窗上。
Public Sub StripFrameToPopup(ByVal hWnd As LongPtr)
    Dim st As Long
    On Error Resume Next
    If hWnd = 0 Then Exit Sub
    st = WS_POPUP Or WS_VISIBLE Or WS_CLIPCHILDREN Or WS_CLIPSIBLINGS
    SetWindowLongA hWnd, GWL_STYLE, st
    ' 这里不能带 SWP_NOACTIVATE：实测带上之后 MSForms 会把标题栏重新画回来
    SetWindowPos hWnd, 0, 0, 0, 0, 0, SWP_NOMOVE Or SWP_NOSIZE Or SWP_NOZORDER Or SWP_FRAMECHANGED
End Sub

' 整窗半透明：加 WS_EX_LAYERED 后由 SetLayeredWindowAttributes 控制 alpha（0~255）
Public Sub MakeLayered(ByVal hWnd As LongPtr)
    Dim ex As Long
    On Error Resume Next
    If hWnd = 0 Then Exit Sub
    ex = CLng(GetWindowLongPtr(hWnd, GWL_EXSTYLE))
    If (ex And WS_EX_LAYERED) = 0 Then
        ex = ex Or WS_EX_LAYERED
#If VBA7 Then
        SetWindowLongPtr hWnd, GWL_EXSTYLE, CLngPtr(ex)
#Else
        SetWindowLongPtr hWnd, GWL_EXSTYLE, ex
#End If
    End If
End Sub

Public Sub SetWindowAlpha(ByVal hWnd As LongPtr, ByVal alpha As Long)
    On Error Resume Next
    If hWnd = 0 Then Exit Sub
    If alpha < 0 Then alpha = 0
    If alpha > 255 Then alpha = 255
    SetLayeredWindowAttributes hWnd, 0, CByte(alpha), LWA_ALPHA
End Sub

Public Function ScreenW() As Long
    ScreenW = GetSystemMetrics(0)
End Function

Public Function ScreenH() As Long
    ScreenH = GetSystemMetrics(1)
End Function
