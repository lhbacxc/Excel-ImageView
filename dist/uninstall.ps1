# 卸载 ExcelImageView 加载项（当前用户）
# 用法：双击同目录的 uninstall.cmd，或 powershell -ExecutionPolicy Bypass -File .\uninstall.ps1
#
# 注意：绝不能让加载项在自身宏里把自己 Installed=False —— 那会让 Excel 卸载正在执行的工程
# 并直接崩溃（0x800706BE），后面的清理全部失效。所以这里一律"从外部"操作。

$ErrorActionPreference = 'Continue'
$name = 'ExcelImageView'
$targetDir = Join-Path $env:APPDATA 'Microsoft\AddIns'
$target = Join-Path $targetDir ($name + '.xlam')
$ok = $true

# 1) 取消注册：起一个隐藏 Excel（会自动加载已安装的加载项），从 AddIns 集合里关掉它
try {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    try {
        foreach ($ai in $xl.AddIns) {
            if ($ai.Name -like ($name + '*')) {
                $ai.Installed = $false
                Write-Output ("已取消注册: " + $ai.Name)
            }
        }
    }
    catch { Write-Output ("取消注册时出错（继续清理）: " + $_.Exception.Message) }
    try { $xl.Quit() } catch { }
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
catch { Write-Output ("无法启动 Excel（继续清理文件与注册表）: " + $_.Exception.Message) }
# 等 Excel 真正退出，否则文件仍被占用
for ($i = 0; $i -lt 20; $i++) {
    if (-not (Get-Process EXCEL -ErrorAction SilentlyContinue)) { break }
    Start-Sleep -Milliseconds 300
}

# 2) 移除启动加载注册（老版本可能写入过 OPEN 值）
$opt = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Options'
if (Test-Path $opt) {
    foreach ($n in (Get-Item $opt).Property) {
        if ($n -match '^OPEN\d*$') {
            $v = (Get-ItemProperty $opt -Name $n).$n
            if ($v -eq $target -or $v -like ('*' + $name + '*')) {
                Remove-ItemProperty -Path $opt -Name $n -Force
                Write-Output ("已移除注册项: " + $n)
            }
        }
    }
}

# 3) 移除"禁用项"记录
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

# 4) 移除受信任位置（仅当它是本加载项添加的那个）
$tlRoot = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Security\Trusted Locations'
if (Test-Path $tlRoot) {
    foreach ($sub in (Get-ChildItem $tlRoot -ErrorAction SilentlyContinue)) {
        $desc = (Get-ItemProperty $sub.PSPath -Name Description -ErrorAction SilentlyContinue).Description
        if ($desc -eq 'ExcelImageView 加载项目录') {
            Remove-Item -LiteralPath $sub.PSPath -Recurse -Force
            Write-Output ("已移除受信任位置: " + $sub.PSChildName)
        }
    }
}

# 5) 删除文件（重试几次，避开退出瞬间的占用）
if (Test-Path $target) {
    for ($i = 0; $i -lt 10; $i++) {
        try {
            Remove-Item -LiteralPath $target -Force -ErrorAction Stop
            break
        }
        catch { Start-Sleep -Milliseconds 300 }
    }
    if (Test-Path $target) {
        Write-Output ("[警告] 文件仍被占用，未能删除: " + $target)
        Write-Output "        请关闭所有 Excel 窗口后重新运行本脚本。"
        $ok = $false
    }
    else { Write-Output ("已删除: " + $target) }
}

Write-Output ''
if ($ok) { Write-Output '卸载完成。' } else { Write-Output '卸载未完全成功，见上方警告。' }
if (-not $ok) { exit 1 }
