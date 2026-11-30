# 安装 ExcelImageView 加载项到当前用户（无需管理员权限）
# 用法：右键"使用 PowerShell 运行"，或  powershell -ExecutionPolicy Bypass -File .\install.ps1

$ErrorActionPreference = 'Stop'
$name = 'ExcelImageView'
$src = Join-Path $PSScriptRoot ($name + '.xlam')
if (-not (Test-Path $src)) { throw "未找到 $src，请将本脚本与 $name.xlam 放在同一目录。" }

$targetDir = Join-Path $env:APPDATA 'Microsoft\AddIns'
if (-not (Test-Path $targetDir)) { New-Item -ItemType Directory -Path $targetDir -Force | Out-Null }
$target = Join-Path $targetDir ($name + '.xlam')

if ($src -ne $target) {
    Copy-Item -LiteralPath $src -Destination $target -Force
    Write-Output ("已复制到: " + $target)
}

# 1) 加入受信任位置：否则 Excel 按「禁用宏」处理，加载项不会生效
$tlRoot = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Security\Trusted Locations'
if (-not (Test-Path $tlRoot)) { New-Item -Path $tlRoot -Force | Out-Null }
$trustPath = $targetDir.TrimEnd('\') + '\'
$trusted = $false
foreach ($sub in (Get-ChildItem $tlRoot -ErrorAction SilentlyContinue)) {
    $p = (Get-ItemProperty $sub.PSPath -Name Path -ErrorAction SilentlyContinue).Path
    if ($p -eq $trustPath) { $trusted = $true }
}
if (-not $trusted) {
    $idx = 1
    while (Test-Path (Join-Path $tlRoot ('Location' + $idx))) { $idx++ }
    $key = Join-Path $tlRoot ('Location' + $idx)
    New-Item -Path $key -Force | Out-Null
    New-ItemProperty -Path $key -Name Path -Value $trustPath -PropertyType String -Force | Out-Null
    New-ItemProperty -Path $key -Name Description -Value 'ExcelImageView 加载项目录' -PropertyType String -Force | Out-Null
    New-ItemProperty -Path $key -Name AllowSubfolders -Value 0 -PropertyType DWord -Force | Out-Null
    Write-Output ("已加入受信任位置: " + $trustPath)
}
else {
    Write-Output ("受信任位置已存在: " + $trustPath)
}

# 2) 清除可能存在的"禁用项"记录
$dk = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Resiliency\DisabledItems'
if (Test-Path $dk) {
    foreach ($n in (Get-Item $dk).Property) {
        $b = (Get-ItemProperty $dk -Name $n).$n
        if ($b -is [byte[]]) {
            $txt = [System.Text.Encoding]::Unicode.GetString($b)
            if ($txt.ToLower().Contains($name.ToLower())) {
                Remove-ItemProperty -Path $dk -Name $n -Force
                Write-Output ("已清除禁用记录: " + $n)
            }
        }
    }
}

# 3) 打开加载项，由它自己完成注册（等价于在"加载项"对话框中勾选）
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false
$xl.DisplayAlerts = $false
try {
    $addin = $xl.Workbooks.Open($target)
    Start-Sleep -Milliseconds 600
    $res = $xl.Run("'" + $addin.Name + "'!InstallSelf")
    Write-Output ("注册结果: " + $res)
    $addin.Close($false)
}
finally {
    $xl.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
    [GC]::Collect()
}

Write-Output ''
Write-Output '安装完成。重启 Excel 后：'
Write-Output '  · 鼠标悬停在「放置在单元格中」的图片上 → 自动放大预览'
Write-Output '  · 右键图片单元格 → 「下载原图」'
Write-Output '  · 右键任意单元格 → 「关闭/开启悬停预览」'
Write-Output ''
Write-Output '若重启后未生效，请手动确认：文件 → 选项 → 加载项 → 管理「Excel 加载项」→ 转到'
Write-Output ('  列表中的 ExcelImageView 应为勾选状态（未出现则点「浏览」选择 ' + $target + '）')
Write-Output '卸载：运行同目录下的 uninstall.ps1'
