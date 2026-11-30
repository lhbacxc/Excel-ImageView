# 卸载 ExcelImageView 加载项
# 用法：powershell -ExecutionPolicy Bypass -File .\uninstall.ps1

$ErrorActionPreference = 'Stop'
$name = 'ExcelImageView'
$targetDir = Join-Path $env:APPDATA 'Microsoft\AddIns'
$target = Join-Path $targetDir ($name + '.xlam')

# 1) 取消注册（若文件还在，让加载项自己注销）
if (Test-Path $target) {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    try {
        $addin = $xl.Workbooks.Open($target)
        Start-Sleep -Milliseconds 400
        Write-Output ("注销结果: " + $xl.Run("'" + $addin.Name + "'!UninstallSelf"))
        $addin.Close($false)
    }
    catch { Write-Output ("注销失败（可忽略）: " + $_.Exception.Message) }
    finally {
        $xl.Quit()
        [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null
        [GC]::Collect()
    }
}

# 2) 移除启动加载注册（历史版本可能写入）
$opt = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Options'
if (Test-Path $opt) {
    foreach ($n in (Get-Item $opt).Property) {
        if ($n -match '^OPEN\d*$') {
            $v = (Get-ItemProperty $opt -Name $n).$n
            if ($v -eq $target) {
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

# 5) 删除文件
if (Test-Path $target) {
    Remove-Item -LiteralPath $target -Force
    Write-Output ("已删除: " + $target)
}
Write-Output '卸载完成。'
