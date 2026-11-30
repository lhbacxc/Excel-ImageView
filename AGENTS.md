# AGENTS.md

给在本仓库工作的 Agent 的执行说明。项目事实与用户手册见 `README.md`。

## 项目是什么

Excel 加载项（VBA `.xlam`），实现「单元格内图片悬停放大预览」与「右键下载原图」。交付物在 `./dist`，源码在 `./src`，构建脚本 `./build/build.ps1`；`./preview` 只放视觉方案与截图，不参与构建。

## 硬约束（踩过的坑）

1. **不要用 C#/COM/VSTO 方案**：本机安全策略禁止运行 `csc.exe`、`Add-Type` 等运行时编译；加载项必须用 VBA 生成 `.xlam`。
2. **生成 `.xlam` 只能走 VBIDE 注入**：需要临时把 `HKCU\Software\Microsoft\Office\16.0\Excel\Security\AccessVBOM` 置 1，构建结束必须恢复为原值（本机原始状态为"不存在"）。
3. **VBA 源码编码**：`./src/*.bas|*.cls` 一律 UTF-8 保存；导入前必须转 GBK(936) + CRLF，否则中文与注释会乱码甚至语法错误。
4. **凡在 `.ps1` 里写中文，文件必须带 UTF-8 BOM**，否则 Windows PowerShell 5.1 会按 ANSI 解析导致字符串不闭合。
5. **VBA 语法边界**：没有 `IsNot`、没有 `?.`；`Dim` 可以写在过程中间；`And/Or` 不短路。改完代码先自查这几点——历史上 `IsNot`、未声明的 `SWP_NOZORDER`、被合并到 `Sub` 同行的 `Dim` 都造成过编译错误，而编译错误会以**模态对话框**形式卡死自动化脚本。
6. **不要在 Excel 启动阶段创建无模式窗体**：会让 Excel 启动即崩（`Workbooks.Open` 返回 `0x800706BE`）。预览窗体改为首次悬停时惰性创建。
7. **构建前关闭所有 Excel 窗口**：`.xlam` 被占用时 `SaveAs` 失败。
8. **Excel 会把崩溃过的加载项加入禁用项**：`HKCU\Software\Microsoft\Office\16.0\Excel\Resiliency\DisabledItems`。表现为 `Workbooks.Open` 报「不能取得类 Workbooks 的 Open 属性」。`./dist/uninstall.ps1` 会清理它。
9. **自动化实例（`New-Object -ComObject Excel.Application`）不会加载已安装的加载项**，因此无法用它验证"开机自动加载"；验证功能请用 `Workbooks.Open` 直接打开 `.xlam` 后调用 `StartAddIn`。补充实测：`Start-Process EXCEL.EXE` + `GetActiveObject` 也不行——`AddIns` 里显示 `Installed=True`、但 `Workbooks` 里没有 `IsAddin` 项（把 `Installed` 反复置 True/False 也加载不出来）。**结论：「已安装加载项」这个上下文只能由用户手工验证，别在自动化里假装能复现。**
10. **不要用键盘钩子实现按键功能**：本机实测 `WH_KEYBOARD_LL` 能装上（返回句柄）但回调一次都不派发；`WH_KEYBOARD`（线程级）一按键就把 Excel 崩掉（`0x800706BE`）。
11. **不要用 `Application.OnKey` 做这个功能**：本机某 Excel 环境里 `OnKey` 注册成功（无异常）但**完全不派发**——裸宏名、`'加载项名'!宏` 限定名、甚至 `F8`/`F9` 都不触发；日志里只有 `KEY armed` 没有 `KEY fired`。在“把 .xlam 当工作簿打开”的自动化上下文里它又是好的，很容易被误导。
   现在的做法：**让预览窗自己持有键盘焦点**（去掉 `WS_EX_NOACTIVATE`，显示后 `SetForegroundWindow(mHwnd)`），由 `frmPreview.UserForm_KeyDown` 处理 `s`/`Esc`；隐藏时 `SetForegroundWindow(Application.Hwnd)` 把焦点还回去。配套四处细节缺一不可：
    - `clsAppEvents.App_WindowActivate`：预览显示期间用户点回 Excel 时，预览还挂着但已收不到按键 → 直接 `PreviewHide`（且**不清 `gShownKey`**，这样光标不动时它不会立刻再弹回来跟点击抢焦点）；
    - `clsAppEvents.App_WindowDeactivate`：`gPreviewHoldsFocus` 为真时直接 `Exit Sub`，否则预览被自己“抢焦点”的行为立刻收掉；
    - `modToast.ToastInit`：首次创建 toast 窗体会抢焦点，只在 `Not gPreviewHoldsFocus` 时才把前台还给 Excel；
    - 输入法仍要 `ImmSetConversionStatus(IME_CMODE_ALPHANUMERIC)`，并每 110ms 复检一次（用户按 `Ctrl+Space` 切回中文时要扳回），否则字母被 IME 组成候选串。
12. **VBA 编译错误会以 VBE 模态窗口卡死自动化**：症状是 Excel 对 COM 调用返回 `0x800ADF09`、进程还在且 `Responding=True`、主窗口标题变成 `Microsoft Visual Basic for Applications - xxx [正在运行]`。排查手段：截屏看 VBE 高亮行。所以 `build.ps1` 加了两道静态检查（注释吞掉过程声明、`m*`/`g*` 变量未声明），改代码后先构建。
13. **`frmToast` 由 `build.ps1` 生成**：白色通知卡 + 6 个 Label（`lblTile` 浅绿底块、`lblCheck` Segoe MDL2 勾、`lblTitle`、`lblDetail`、`lblTrack`、`lblFill` 倒计时线）。**PowerShell 晚绑定拿不到控件 `Font` 对象**（`$lbl.Font` 为 null，赋值报 NullReferenceException），字体/颜色要在 `frmToast.code.txt` 的 `UserForm_Initialize` 里设。注意 OLE_COLOR 是 **BGR**：`#E7F8EE` 要写 `&HEEF8E7`，写反会变成浅蓝。窗口尺寸按窗体自身 pt→px 比例换算，否则高分屏下文字被裁；宽度用 `Label.AutoSize` 量文案后自适应（215~320pt）。
14. **测试 Excel 时别用 `taskkill` 杀带加载项的进程**：Excel 会把它记进 `Resiliency\DisabledItems`，之后 `Workbooks.Open` 报「不能取得类 Workbooks 的 Open 属性」，连构建自检都会失败。`build.ps1` 现在会在开头自动清掉指向本加载项的条目（只清自己的，不动别的）；测试脚本里若自行强杀过 Excel，也要照下面清理：

    ```powershell
    $di = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Resiliency\DisabledItems'
    if (Test-Path $di) { (Get-Item $di).Property | ForEach-Object { Remove-ItemProperty -Path $di -Name $_ -Force } }
    ```
15. **`S` 键只能靠真实按键验证**：`$xl.Run` 调用的是宏本身，绕过了按键链路。`tests/keysave.ps1` 用 `WScript.Shell.SendKeys` 发按键，并通过「工作簿是否变脏」确认 `s` 被吞掉、没有漏进单元格。**注意：该测试不能先 `AppActivate(Excel)`** —— 现在按键由预览窗体接收，抢焦点的动作会把按键送回 Excel 导致失败。
16. **卸载必须从外部做**：绝不能让加载项在自身宏里把 `Application.AddIns(...).Installed` 置 `False`——Excel 会卸载正在执行的 VBA 工程并当场崩溃（`0x800706BE`），后续清理全部失效（历史上 `UninstallSelf` 就是这么坏的，已删除）。`dist/uninstall.ps1` 的做法是起一个隐藏 Excel、从 `AddIns` 集合里关掉它，再等进程退出后删文件（带重试）。
17. **给用户的双击入口用 `.cmd` 而不是 `.ps1`**：`.ps1` 的双击行为取决于文件关联与执行策略，且窗口结束即关闭、看不到失败原因。`dist/install.cmd`、`dist/uninstall.cmd` 只是包一层 `powershell -NoProfile -ExecutionPolicy Bypass -File`，末尾 `pause` 并回显退出码。`.cmd` 必须**纯 ASCII + CRLF + 无 BOM**。
18. **toast 去标题栏必须在第一次真正显示时做**：`frmToast.Show vbModeless` 返回后 MSForms 还会异步重画一次边框；在 `ToastInit` 里剥掉的样式会被画回来。所以 `StripFrameToPopup` 放到 `ToastShow` 首次执行时调用（`mFrameDone` 只做一次）。另外本机 `GetWindowLongPtr(GWL_STYLE)` 在 toast 上读回 0，读-改-写的 `RemoveCaption` 对它无效，只能硬写样式；但这个硬写会让 Windows 在 toast 隐藏时把激活权交给 Excel，后续按 `s` 漏进单元格 —— **必须在 `ToastShow` / `ToastFinish` 末尾调 `PreviewFocus()` 把焦点还给预览窗**（`keysave.ps1` 第 5、6 项能抓住这个回归）。
19. **本机分层窗口上圆角画不出来**：`CreateRoundRectRgn` + `SetWindowRgn` 返回成功（`SetWindowRgn=1`），但画面始终是直角，每帧重设也无效。白卡靠 1px 浅灰描边立住，别为圆角继续加代码。淡入淡出用 `WS_EX_LAYERED` + `SetLayeredWindowAttributes` 是好的，独立 22ms 定时器驱动后按键测试仍全绿。

## 常用命令

```powershell
# 构建 + 自检（输出会打印 SELFTEST 状态行）
powershell -ExecutionPolicy Bypass -File .\build\build.ps1

# 冒烟测试（悬停预览 / 移开消失 / 菜单可见性 / 导出原图 / 开关 / 退出）
powershell -ExecutionPolicy Bypass -File .\tests\smoke.ps1

# S 键保存 + toast（真实按键，覆盖中/英输入法切换）
powershell -ExecutionPolicy Bypass -File .\tests\keysave.ps1

# 安装 / 卸载到当前用户（.cmd 是给用户双击的入口，内部调同名 .ps1）
powershell -ExecutionPolicy Bypass -File .\dist\install.ps1
powershell -ExecutionPolicy Bypass -File .\dist\uninstall.ps1

# 刷新代码索引（改了 ./src 之后跑）
powershell -ExecutionPolicy Bypass -File .\build\codegraph.ps1
```

## 代码索引（CodeGraph）

CodeGraph 没有 VBA 语法，直接索引 `./src` 会得到 0 个符号（`.bas/.cls/.ps1` 全都不支持）。现在的做法：

`./build/codegraph.ps1` 把 `./src` 镜像到 `./.cgraph-src/`，把每个文件的首行 VBA 导出头**原地替换**成 `Public Module|Class <名>`（`.cls` 的 `VERSION/BEGIN/END/Attribute` 块与类内 `Option Explicit` 就地置空/注释，`.bas` 无头行时直接报错拒绝处理），再对镜像建索引。全过程不插入行，所以**索引里的行号与 `./src` 一一对应**，可直接按行号定位真实源码。

- **`.cgraph-src/` 是生成物，只读**：改它对 `.xlam` 没有任何影响，真正要改的永远是 `./src`。首行那句 `'mirror of src/<文件名>` 是唯一能识别镜像的标记。
- 配置在 `./codegraph.json`：扩展名映射（`.bas/.cls/.txt` → `vbnet`）+ `exclude` 掉 `src/build/dist/tests`，避免真源码被重复索引成一堆裸变量。
- 镜像目录名**不能以 `.codegraph` 开头**——CodeGraph 会跳过这个前缀（它自己的数据目录命名空间），踩过。
- 调用边只有部分：`Foo()` 带括号的、`Declare` 的 Win32 函数能连上；VBA 里无括号的 `HoverStart`、`LogLine "x"` 连不上，别指望 `callers/impact` 结果完整。
- 查询用 `codegraph explore "<符号或问题>"` 或 MCP 的 `codegraph_explore`；本机 MCP 的 `projectPath` 是必填参数，传本仓库根目录绝对路径。
  - 原因：`~/.workbuddy/mcp.json` 里 codegraph 以 `serve --mcp` 启动、不带项目路径，服务端启动目录没有 `.codegraph/` → 无默认项目 → 工具 schema 把 `projectPath` 标为必填。
  - **这是刻意保留的「项目无关」模式，不要给它加 `-p` 绑定本项目**：这台机器上还有别的项目，默认项目固定后容易拿错索引去回答别处的问题。
- 已有一个存活的 MCP 会话时，CLI 的 `codegraph index` 会因写锁失败；该会话会自动同步文件变更，`build/codegraph.ps1` 已按此降级处理（打印提示并返回 0）。

## 代码入口

- `./src/modMain.bas`：`StartAddIn` / `StopAddIn`、右键菜单、`DownloadOriginalImage`、诊断 `DebugState/DebugMenu/DebugToast`（`DebugToast` 直接弹提示卡，不写文件，用于截图/联调）
- `./src/modIndex.bas`：`IndexHas` / `IndexMedia`，richData → `xl/media` 的解析与解包（依赖系统 `tar.exe`）
- `./src/modHover.bas`：`SetTimer` 轮询 + `RangeFromPoint` 命中判定 + 悬停延迟状态机
- `./src/modPreview.bas`：窗体惰性创建、像素级定位（`SetWindowPos`）、去标题栏（`RemoveCaption`）、预览期间接管键盘焦点（`gPreviewHoldsFocus`）、`PreviewFocus()` 把焦点从 toast 还回预览窗、记录"当前正在预览的图"（`PreviewMediaPath` / `PreviewSaveBaseName`）
- `./src/modSave.bas`：`S` 键的业务逻辑（`SaveCurrentImageTo` / `SavePreviewImage`）、输入法切英文、默认保存目录（`SaveDir` 设置或系统「下载」目录）、重名自动加序号。按键本身由 `frmPreview.UserForm_KeyDown` 转入。
- `./src/modToast.bas`：保存成功白卡（`frmToast`）。自适应宽度 → 淡入上浮 170ms → 停留 1400ms（底部进度线走完）→ 淡出上移 230ms；22ms 独立定时器驱动，悬停定时器兜底。`WS_EX_TRANSPARENT` 鼠标穿透，`WS_EX_LAYERED` 整窗 alpha；首次显示时剥边框，显示/收起后 `PreviewFocus()` 归还焦点
- `./src/clsAppEvents.cls`：Application 级事件。**任何会改动预览可见性的改动都要过一遍这里**：`WindowActivate` 收掉失焦的预览、`WindowDeactivate` 在预览持焦点时跳过、`WindowResize`/`WorkbookActivate`/`WorkbookBeforeClose` 走 `HoverReset`
- `./build/build.ps1`：静态检查 → 转码 → 导入模块 → 建 `frmPreview` / `frmToast` 与控件 → 注入 `ThisWorkbook` → 存 `.xlam` → 独立实例自检

## 修改后的验收标准

1. `build.ps1` 输出 `BUILD OK` 且 `SELFTEST` 中 `timer=True; menu=True`。
2. `tests/smoke.ps1` 八项全部符合预期（含导出字节数等于包内 `xl/media` 原图大小）。
3. `tests/keysave.ps1` 八项全部符合预期（`s` 保存 + toast + 不污染单元格 + 重名加序号 + 切输入法后仍可用 + 移开后按键归还）。
4. 改动涉及窗体或启动逻辑时，额外确认打开 `.xlam` 不会让 Excel 崩溃、`Quit` 能正常退出。
5. **「已安装加载项」上下文必须人工验证**（自动化复现不了，见硬约束 9）：关闭所有 Excel → `.\dist\install.ps1` → 打开 Excel 实测「悬停出预览 → 物理按 `s` 出 toast」。
