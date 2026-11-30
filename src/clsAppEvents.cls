VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsAppEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
' Excel 应用级事件（全部吞掉异常，避免打断用户操作）

Public WithEvents App As Application

Private Sub App_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    On Error Resume Next
    ' 结构可能变化，仅置脏；下次悬停命中失败时再重建索引
    IndexMarkDirty
End Sub

' 右键会先改变选择，这里同步菜单项可见性（比 CommandBars.OnUpdate 更稳妥）
Private Sub App_SheetSelectionChange(ByVal Sh As Object, ByVal Target As Range)
    On Error Resume Next
    MenuOnUpdate
End Sub

Private Sub App_WorkbookActivate(ByVal Wb As Workbook)
    On Error Resume Next
    IndexMarkDirty
    HoverReset
    MenuOnUpdate
End Sub

Private Sub App_WindowActivate(ByVal Wb As Workbook, ByVal Wn As Window)
    On Error Resume Next
    ' 预览显示期间用户点回 Excel：预览虽然还挂着，但焦点已经不在它身上、收不到按键，
    ' 直接收掉。这里不清 gShownKey，光标不动时它就不会立刻再弹回来和点击抢焦点。
    If PreviewVisible() Then
        LogLine "PREVIEW hide (excel activated)"
        PreviewHide
    End If
End Sub

Private Sub App_WindowDeactivate(ByVal Wb As Workbook, ByVal Wn As Window)
    On Error Resume Next
    ' 预览窗自己持有焦点时会触发 Excel 窗口失活，这不是用户离开，别把预览收掉
    If gPreviewHoldsFocus Then Exit Sub
    HoverReset
End Sub

Private Sub App_WindowResize(ByVal Wb As Workbook, ByVal Wn As Window)
    On Error Resume Next
    HoverReset
End Sub

Private Sub App_WorkbookBeforeClose(ByVal Wb As Workbook, Cancel As Boolean)
    On Error Resume Next
    HoverReset
End Sub
