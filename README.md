# ExcelImageView · Excel 单元格内图片预览加载项

给 Excel 加两个能力：

1. **悬停放大预览** —— 鼠标停在「放置在单元格中」的图片上，自动弹出等比放大的预览窗口，移开即消失。
2. **右键下载原图** —— 在图片单元格上右键，菜单里多出「下载原图」，导出的是工作簿包内的**原始图片字节**（不是截图、不是缩放后的位图）。

无需管理员权限，不修改注册表以外的东西，不改变你的工作簿。

---

## 安装

### 方式一：双击安装（最省事）

双击 `dist\install.cmd`，等窗口里打出 `[OK] Installed.` 后按任意键关闭，再重启 Excel。

它会依次：复制文件 → 加入受信任位置 → 通过 Excel 接口登记为"已安装" → 清理禁用记录。
全程不需要管理员权限。

### 方式二：命令行安装

```
powershell -ExecutionPolicy Bypass -File .\dist\install.ps1
```

> **为什么不直接双击 `.ps1`**：Windows 对 `.ps1` 的默认动作通常是"用记事本打开"，能不能执行取决于文件关联和执行策略；即使执行，窗口也会在结束时立刻关闭，失败信息一闪而过。`.cmd` 是双击一定能运行、且会停住让你看结果的入口。

### 方式三：手动安装

1. 把 `dist\ExcelImageView.xlam` 放到 `%APPDATA%\Microsoft\AddIns\`
2. Excel → 文件 → 选项 → 加载项 → 管理「Excel 加载项」→ 转到 → 浏览 → 选中该文件 → 确定
3. 若提示"宏已被禁用"：文件 → 选项 → 信任中心 → 信任中心设置 → 受信任位置 → 添加新位置 → 选择 `%APPDATA%\Microsoft\AddIns`

安装完**重启 Excel** 生效。

### 卸载

双击 `dist\uninstall.cmd`（或 `powershell -ExecutionPolicy Bypass -File .\dist\uninstall.ps1`）。

会取消注册、移除启动项、清除禁用记录与受信任位置、删除文件；文件被占用时会重试并提示先关 Excel。

---

## 使用

| 操作 | 效果 |
| --- | --- |
| 鼠标悬停在图片单元格（停留约 0.25 秒） | 弹出一个无边框预览窗，显示原图 |
| 鼠标移开 | 预览立即消失 |
| **预览窗显示时按 `S`** | 把**当前正在预览的那张图**直接存进默认保存目录（默认是系统「下载」文件夹），预览下方浮出白色通知卡（文件名 + 倒计时条），约 1.8 秒淡出 |
| 在图片单元格上右键 | 菜单中出现「下载原图」（可选任意目录，默认文件名 `工作簿名_单元格.jpeg`）、「保存到默认目录」、「设置保存目录…」 |
| 在任意单元格右键 | 「关闭悬停预览 / 开启悬停预览」，设置会被记住 |

关于 `S` 键的几点：

- 只在预览窗**正在显示**时生效；预览一消失，`S` 立刻还给 Excel（不会影响平时打字）。
- 按下后这个 `s` 不会落进单元格，也不会进输入法候选框。
- **中文输入法状态下同样可用**：预览期间加载项会把输入法临时切到英文，中途你按 `Ctrl+Space` 切回中文，它每秒检测一次并自动扳回；预览消失后恢复你原来的中/英状态。
- 预览显示期间预览窗持有键盘焦点（Excel 标题栏会变灰），此时键入的其它字符不会进入单元格；移开鼠标即恢复。
- 如果预览显示期间你用鼠标点回了 Excel（比如去选别的单元格），预览会自动收起——需要时重新把鼠标停到图片上即可。这样做是为了避免出现「预览还挂在屏幕上、按键却已经进不到它」的假死状态。
- `Ctrl+S`、`Shift+S` 等组合键完全不受影响。
- 同名文件不覆盖，自动加序号：`报表_A1.jpeg` → `报表_A1 (2).jpeg`。

预览最大边长默认 560 像素，等比缩放，靠近光标右下角显示；贴近屏幕或窗口边缘时自动翻转到另一侧。

---

## 支持范围

- **支持**：Excel for Microsoft 365 / Excel 2024 的「插入 → 图片 → 放置在单元格中」（`Place in Cell`）图片，即单元格内的嵌入式图片；`.xlsx` / `.xlsm` 工作簿。
- **不支持**：
  - `=IMAGE("https://…")` 引用的网页图片（不落在工作簿包里）
  - 传统的"浮在单元格上"的图片对象（不是单元格值）
  - `.xlsb` / `.xls`（二进制格式，无法定位 richData）
- 预览与导出都来自工作簿内部的 `xl/media/*`，所以**是原始画质**；如果原图被 Excel 压缩过，拿到的就是压缩后的版本。

---

## 原理（简述）

Excel 365 的单元格内图片不是图片对象，而是"富值"（rich value）。映射链路是：

```
单元格 @vm  →  xl/metadata.xml 的 valueMetadata
            →  futureMetadata 的 rvb@i
            →  xl/richData/rdrichvalue.xml 的 <rv><v>
            →  xl/richData/richValueRel.xml 的 <rel r:id>
            →  _rels/richValueRel.xml.rels 的 Target
            →  xl/media/imageN.*
```

加载项在首次需要时用 `tar.exe` 解包工作簿的一份副本（工作簿未保存改动时通过 `SaveCopyAs` 生成），建立"工作表!单元格 → 媒体文件"的字典并缓存；悬停时只做字典查询，命中后把该媒体文件解到临时目录再交给预览窗。整个过程不碰剪贴板，不会覆盖你复制的内容。

---

## 设置与日志

设置存在注册表 `HKCU\Software\VB and VBA Program Settings\ExcelImageView\Settings`：

| 键 | 默认 | 说明 |
| --- | --- | --- |
| `HoverEnabled` | `1` | 悬停预览开关（右键菜单也能切换） |
| `PreviewMaxW` / `PreviewMaxH` | `560` | 预览最大宽/高（像素） |
| `SaveDir` | 空（= 系统「下载」目录） | `S` 键与「保存到默认目录」的落地位置；右键「设置保存目录…」会写入这项 |
| `Trace` | 关闭 | 设为 `1` 后写入详细跟踪日志，排障用 |

日志：`%LOCALAPPDATA%\ExcelImageView\addin.log`（超过 256 KB 自动重建）

---

## 故障排查

| 现象 | 处理 |
| --- | --- |
| 装完后右键没有新菜单项 | 重启 Excel；检查 文件 → 选项 → 加载项 里 `ExcelImageView` 是否勾选 |
| 右键有菜单但「下载原图」一直灰色（不出现） | 该单元格不是内嵌图片，或不支持的类型（见"支持范围"） |
| 提示"宏已被禁用" | 把 `%APPDATA%\Microsoft\AddIns` 加入受信任位置 |
| 曾被 Excel 崩溃后"禁用" | 运行 `uninstall.ps1` 再 `install.ps1`（脚本会清理 `Resiliency\DisabledItems`） |
| 悬停没反应、日志里 `BuildIndex … 0 个` | 工作簿可能还没保存过图片改动，或格式不支持；保存一次再试 |
| 预览能出来，但按 `S` 没反应 | 先确认预览还显示着（点回 Excel 或移开鼠标后预览会收起，按键自然就失效了）。若刚按过 `Ctrl+Space` 切输入法，等 0.1 秒让它扳回英文即可。仍不行就用右键「保存到默认目录」 |
| `S` 提示保存失败 | 默认目录被删或不可写；右键「设置保存目录…」换一个目录 |

---

## 开发

```
src/                VBA 源码（UTF-8 保存；构建时转 GBK/CRLF 后导入）
  modWin32.bas      Win32 声明与窗口操作
  modUtil.bas       设置、日志、临时目录、图片尺寸解析
  modIndex.bas      工作簿包解析（richData → media）
  modPreview.bas    预览窗的创建/定位/显示
  modHover.bas      光标轮询与悬停状态机
  modSave.bas       S 键接管、保存到默认目录、默认目录设置
  modToast.bas      保存成功的白色通知卡（自适应宽度 + 淡入上浮 + 倒计时条 + 淡出）
  modMain.bas       生命周期、右键菜单、下载原图、诊断
  clsAppEvents.cls  Application 事件
  frmPreview.code.txt / frmToast.code.txt / ThisWorkbook.code.txt  注入窗体与 ThisWorkbook 的代码
preview/            视觉方案对比页（toast-options.html）与成品截图（toast-final.png），不参与构建
build/build.ps1     构建：静态检查 → 转码 → 导入 → 建窗体 → 存为 .xlam → 自检
dist/               产物与安装/卸载脚本
  ExcelImageView.xlam   构建产物（入库，克隆即可安装）
  install.cmd / uninstall.cmd   双击入口（内部调同名 .ps1，并停住显示结果）
  install.ps1 / uninstall.ps1   实际逻辑
tests/              自动化测试（需要本机 Excel）
  smoke.ps1         悬停/消失/菜单/导出/开关/退出
  keysave.ps1       S 键保存 + toast（真实按键，覆盖中英输入法）
```

构建：

```powershell
# 先关闭所有 Excel 窗口（脚本会临时开启 AccessVBOM，结束后恢复）
powershell -ExecutionPolicy Bypass -File .\build\build.ps1
```

要点：

- 加载项是 **VBA 写的 `.xlam`**（不是 COM/VSTO），所以不需要安装运行时、不需要管理员权限；代价是受宏安全策略约束。
- `build.ps1` 会做三项静态检查：Win32 常量必须已声明、过程声明不能落进注释、模块级变量（`m*`/`g*`）必须先声明；随后用 Excel 的 VBIDE 生成窗体并自检 `DebugState`。
- 悬停用 `SetTimer` + `GetCursorPos` + `ActiveWindow.RangeFromPoint` 轮询实现；`ToolWindow` 风格 + `SW_SHOWNOACTIVATE` 保证预览窗不抢焦点。
- `S` 键的实现：**预览窗自己接管键盘焦点**（`SetForegroundWindow`），由 `frmPreview.UserForm_KeyDown` 直接处理按键，同时用 `ImmSetConversionStatus` 把输入法临时切到英文（否则字母会被 IME 组成候选串），隐藏时还原。
  这条路的代价与收益：悬停出现预览的那一刻 Excel 会短暂失去焦点（标题栏变灰），移开鼠标后自动还给 Excel；换来的是**不依赖 Excel 的 `Application.OnKey`**——实测本机某环境下 `OnKey` 完全不派发（连绑定的 `F8`/`F9` 都不触发），系统级键盘钩子也不可用（`WH_KEYBOARD_LL` 装了不派发、`WH_KEYBOARD` 一按键就把 Excel 崩掉）。
- 预览窗在**首次悬停时惰性创建**：在 Excel 启动阶段创建无模式窗体会导致 Excel 崩溃。
- 保存提示是白色通知卡：用 `Label.AutoSize` 量文案决定宽度，分层窗口整窗 alpha 做淡入淡出，22ms 定时器推进倒计时条。几个不直观的约束（去标题栏时机、焦点归还、圆角无效）记在 `AGENTS.md` 硬约束 18、19。
