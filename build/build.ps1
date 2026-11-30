$ErrorActionPreference = 'Stop'
$OutputEncoding = [Console]::InputEncoding = [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding
$PSDefaultParameterValues['*:Encoding'] = 'UTF8'

# 打包 Excel 加载项：src/*.bas|*.cls -> dist/ExcelImageView.xlam
# 构建前请关闭所有 Excel 窗口（脚本会新建隐藏实例，结束后恢复 AccessVBOM）

$root = Split-Path -Parent $PSScriptRoot
$srcDir = Join-Path $root 'src'
$distDir = Join-Path $root 'dist'
$workDir = Join-Path $root 'build\.work'
$outFile = Join-Path $distDir 'ExcelImageView.xlam'

foreach ($d in @($distDir, $workDir)) {
    if (-not (Test-Path $d)) { New-Item -ItemType Directory -Path $d -Force | Out-Null }
}

$modules = @('modWin32.bas', 'modUtil.bas', 'modIndex.bas', 'modPreview.bas', 'modHover.bas', 'modSave.bas', 'modToast.bas', 'modMain.bas', 'clsAppEvents.cls')

# 0) 清掉 Excel「禁用项」中指向本加载项的记录。
#    测试脚本强杀过 Excel 后会被记进去，之后 Workbooks.Open 只报
#    「不能取得类 Workbooks 的 Open 属性」，连自检都打不开。只清自己的条目。
$disabledKey = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Resiliency\DisabledItems'
if (Test-Path $disabledKey) {
    foreach ($name in (Get-Item $disabledKey).Property) {
        $raw = (Get-ItemProperty -Path $disabledKey -Name $name).$name
        $text = -join ($raw | ForEach-Object { if ($_ -ge 32 -and $_ -lt 127) { [char]$_ } else { '?' } })
        if ($text -like '*ExcelImageView*') {
            Remove-ItemProperty -Path $disabledKey -Name $name -Force
            Write-Output '  已清理禁用项: 本加载项'
        }
    }
}

# 1) 静态检查：Win32 常量必须有声明（VBA 带 Option Explicit，未声明即编译错误）
$declared = @()
$used = @()
foreach ($m in $modules) {
    $code = [System.IO.File]::ReadAllText((Join-Path $srcDir $m), [System.Text.Encoding]::UTF8)
    $declared += [regex]::Matches($code, 'Const\s+(SWP_[A-Z0-9_]+|WS_[A-Z0-9_]+|GWL_[A-Z0-9_]+|SW_[A-Z0-9_]+|HWND_[A-Z0-9_]+)') | ForEach-Object { $_.Groups[1].Value }
    $used += [regex]::Matches($code, '\b(SWP_[A-Z0-9_]+|WS_[A-Z0-9_]+|GWL_[A-Z0-9_]+|SW_[A-Z0-9_]+|HWND_[A-Z0-9_]+)\b') | ForEach-Object { $_.Groups[1].Value }
}
$declared = $declared | Sort-Object -Unique
$missing = $used | Sort-Object -Unique | Where-Object { $declared -notcontains $_ }
if ($missing) { throw ("未声明的 Win32 常量: " + ($missing -join ', ')) }
Write-Output '  常量检查通过'

# 1b) 静态检查：注释行里不该出现过程声明（历史上一次误编辑把 `Public Sub RemoveCaption`
#     连进了注释，导致该过程「未定义」，VBA 要到首次调用才报「子过程或函数未定义」并卡住 Excel）
foreach ($m in $modules) {
    $lines = [System.IO.File]::ReadAllLines((Join-Path $srcDir $m), [System.Text.Encoding]::UTF8)
    for ($i = 0; $i -lt $lines.Count; $i++) {
        if ($lines[$i] -match "^\s*'.*\b(Public|Private)\s+(Sub|Function)\b") {
            throw ("$m 第 " + ($i + 1) + " 行的过程声明被注释掉了: " + $lines[$i].Trim())
        }
    }
}
Write-Output '  声明检查通过'

# 1c) 静态检查：模块级变量（m*/g*）必须都有声明。
#     历史上重写模块时删掉了 Public mHookMod，但调用方仍在用，VBA 直到运行到那一行
#     才报「变量未定义」并弹 VBE 卡住 Excel。这里提前拦住。
$declNames = @()
$usedNames = @()
foreach ($m in $modules) {
    $code = [System.IO.File]::ReadAllText((Join-Path $srcDir $m), [System.Text.Encoding]::UTF8)
    $declNames += [regex]::Matches($code, '(?m)^\s*(?:Public|Private|Dim|Const)\s+([mg][A-Z][A-Za-z0-9_]*)') | ForEach-Object { $_.Groups[1].Value }
    $usedNames += [regex]::Matches($code, '\b([mg][A-Z][A-Za-z0-9_]*)\b') | ForEach-Object { $_.Groups[1].Value }
}
$declNames = $declNames | Sort-Object -Unique
$undecl = $usedNames | Sort-Object -Unique | Where-Object { $declNames -notcontains $_ }
if ($undecl) { throw ("模块级变量未声明: " + ($undecl -join ', ')) }
Write-Output '  变量声明检查通过'

# 2) 源码转 ANSI(GBK) + CRLF（VBA 导入器只认系统代码页）
function Convert-ToAnsi([string]$src, [string]$dst) {
    $txt = [System.IO.File]::ReadAllText($src, [System.Text.Encoding]::UTF8)
    $txt = $txt.Replace("`r`n", "`n").Replace("`r", "`n").Replace("`n", "`r`n")
    [System.IO.File]::WriteAllText($dst, $txt, [System.Text.Encoding]::GetEncoding(936))
}
foreach ($m in $modules) {
    Convert-ToAnsi (Join-Path $srcDir $m) (Join-Path $workDir $m)
    Write-Output "  converted $m"
}

function Read-Code([string]$name) {
    $t = [System.IO.File]::ReadAllText((Join-Path $srcDir $name), [System.Text.Encoding]::UTF8)
    return $t.Replace("`r`n", "`n").Replace("`r", "`n").Replace("`n", "`r`n")
}
$formCode = Read-Code 'frmPreview.code.txt'
$toastCode = Read-Code 'frmToast.code.txt'
$twCode = Read-Code 'ThisWorkbook.code.txt'

# 3) 临时开启 VBProject 访问权限
$sec = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Security'
if (-not (Test-Path $sec)) { New-Item -Path $sec -Force | Out-Null }
$oldVBOM = (Get-ItemProperty $sec -Name AccessVBOM -ErrorAction SilentlyContinue).AccessVBOM
New-ItemProperty -Path $sec -Name AccessVBOM -Value 1 -PropertyType DWord -Force | Out-Null

function New-Excel {
    $app = New-Object -ComObject Excel.Application
    $app.Visible = $false
    $app.DisplayAlerts = $false
    $app.EnableEvents = $false
    return $app
}

$xl = $null
$xl2 = $null
try {
    # ---- 阶段一：生成 ----
    $xl = New-Excel
    $wb = $xl.Workbooks.Add()
    $vb = $wb.VBProject
    if ($vb.VBComponents.Count -lt 1) { throw 'VBProject 不可访问（AccessVBOM 未生效）' }

    foreach ($m in $modules) {
        $comp = $vb.VBComponents.Import((Join-Path $workDir $m))
        Write-Output ("  imported " + $comp.Name)
    }

    $form = $vb.VBComponents.Add(3)     # vbext_ct_MSForm
    $form.Name = 'frmPreview'
    $dz = $form.Designer
    $dz.Caption = ''
    $dz.BackColor = 3877176
    $dz.KeepScrollBarsVisible = 0
    $img = $dz.Controls.Add('Forms.Image.1', 'imgPreview', $true)
    if (-not $img) { throw '无法创建 Image 控件' }
    $img.Left = 1
    $img.Top = 1
    $img.Width = 400
    $img.Height = 300
    $img.PictureSizeMode = 3
    $img.BorderStyle = 0
    $img.BackColor = 3877176
    $img.PictureAlignment = 0
    try { $dz.BorderStyle = 0 } catch { Write-Output ('  BorderStyle 设置失败: ' + $_.Exception.Message) }
    $form.CodeModule.AddFromString($formCode)
    Write-Output '  form frmPreview ready'

    # 保存成功的 toast：白色圆角卡 + 浅绿图标方块 + 两行文案 + 底部倒计时线
    # 动效由 modToast 用分层窗口 alpha 做，这里只负责静态外观
    $toast = $vb.VBComponents.Add(3)
    $toast.Name = 'frmToast'
    $tz = $toast.Designer
    $tz.Caption = ''
    $tz.BackColor = 16777215         # &HFFFFFF
    $tz.KeepScrollBarsVisible = 0
    # Designer 没有 Width/Height 属性，实际尺寸由 modToast 每次显示时按文案宽度设置
    # BorderStyle 必须是 0（None）。设成 1（Single）会让 MSForms 画回系统标题栏，
    # 标题栏一回来客户区被压缩，第二行文案和进度线都会被裁掉。
    try { $tz.BorderStyle = 0 } catch { Write-Output ('  toast BorderStyle 设置失败: ' + $_.Exception.Message) }
    try { $tz.SpecialEffect = 0 } catch { }

    $tile = $tz.Controls.Add('Forms.Label.1', 'lblTile', $true)
    if (-not $tile) { throw '无法创建 toast 图标底块' }
    $tile.Left = 12; $tile.Top = 16; $tile.Width = 24; $tile.Height = 24
    $tile.BackColor = 15661287        # #E7F8EE
    $tile.BorderStyle = 0
    $tile.Caption = ''

    $chk = $tz.Controls.Add('Forms.Label.1', 'lblCheck', $true)
    if (-not $chk) { throw '无法创建 toast 图标控件' }
    $chk.Left = 12; $chk.Top = 21; $chk.Width = 24; $chk.Height = 14
    $chk.BackStyle = 0                # 透明，透出浅绿底块
    $chk.BorderStyle = 0
    $chk.ForeColor = 5941535          # #1FA95A
    $chk.Caption = ''

    $lbl1 = $tz.Controls.Add('Forms.Label.1', 'lblTitle', $true)
    if (-not $lbl1) { throw '无法创建 toast 标题控件' }
    $lbl1.Left = 45; $lbl1.Top = 13; $lbl1.Width = 155; $lbl1.Height = 14
    $lbl1.BackStyle = 0
    $lbl1.ForeColor = 1972503         # #17191E
    $lbl1.BorderStyle = 0
    $lbl1.Caption = ''

    $lbl2 = $tz.Controls.Add('Forms.Label.1', 'lblDetail', $true)
    if (-not $lbl2) { throw '无法创建 toast 明细控件' }
    $lbl2.Left = 45; $lbl2.Top = 29; $lbl2.Width = 155; $lbl2.Height = 12
    $lbl2.BackStyle = 0
    $lbl2.ForeColor = 8221550         # #6E737D
    $lbl2.BorderStyle = 0
    $lbl2.Caption = ''

    $trk = $tz.Controls.Add('Forms.Label.1', 'lblTrack', $true)
    if (-not $trk) { throw '无法创建 toast 进度条底槽' }
    $trk.Left = 12; $trk.Top = 51; $trk.Width = 191; $trk.Height = 1.5
    $trk.BackColor = 16052719         # #EFF1F4
    $trk.BorderStyle = 0
    $trk.Caption = ''

    $fil = $tz.Controls.Add('Forms.Label.1', 'lblFill', $true)
    if (-not $fil) { throw '无法创建 toast 进度条' }
    $fil.Left = 12; $fil.Top = 51; $fil.Width = 191; $fil.Height = 1.5
    $fil.BackColor = 8179761          # #31D07C
    $fil.BorderStyle = 0
    $fil.Caption = ''

    $toast.CodeModule.AddFromString($toastCode)
    Write-Output '  form frmToast ready'

    $tw = $vb.VBComponents.Item('ThisWorkbook')
    if ($tw.CodeModule.CountOfLines -le 1) { $tw.CodeModule.AddFromString($twCode) }
    Write-Output '  ThisWorkbook code ready'

    $wb.IsAddin = $true
    $wb.SaveAs($outFile, 55)          # xlOpenXMLAddIn
    Write-Output ("  saved: " + $outFile + "  (" + (Get-Item $outFile).Length + " bytes)")
    $wb.Close($false)
    $xl.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
    $xl = $null
    [GC]::Collect()
    Start-Sleep -Milliseconds 800

    # ---- 阶段二：独立实例自检 ----
    $xl2 = New-Excel
    $addin = $null
    for ($i = 1; $i -le 5 -and -not $addin; $i++) {
        try { $addin = $xl2.Workbooks.Open($outFile) }
        catch {
            Write-Output ("  自检打开失败(第 " + $i + " 次): " + $_.Exception.Message)
            Start-Sleep -Milliseconds 900
        }
    }
    if (-not $addin) { throw '自检：无法打开生成的加载项' }
    Start-Sleep -Milliseconds 300
    $name = $addin.Name
    $xl2.Run("'" + $name + "'!StartAddIn")
    Start-Sleep -Milliseconds 400
    $state = $xl2.Run("'" + $name + "'!DebugState")
    Write-Output ('  SELFTEST: ' + $state)
    $xl2.Run("'" + $name + "'!StopAddIn")
    $addin.Close($false)
    $xl2.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl2) | Out-Null
    $xl2 = $null
    [GC]::Collect()
}
finally {
    if ($xl -ne $null) { try { $xl.Quit() } catch {} }
    if ($xl2 -ne $null) { try { $xl2.Quit() } catch {} }
    [GC]::Collect()
    if ($null -eq $oldVBOM) {
        Remove-ItemProperty -Path $sec -Name AccessVBOM -Force -ErrorAction SilentlyContinue
        Write-Output '  AccessVBOM restored (removed)'
    }
    else {
        New-ItemProperty -Path $sec -Name AccessVBOM -Value $oldVBOM -PropertyType DWord -Force | Out-Null
        Write-Output "  AccessVBOM restored to $oldVBOM"
    }
}
Write-Output 'BUILD OK'
