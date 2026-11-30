# 冒烟测试：悬停预览 / 移开消失 / 右键菜单 / 导出原图 / 开关 / 退出
# 用法：powershell -ExecutionPolicy Bypass -File .\tests\smoke.ps1

$ErrorActionPreference = 'Continue'
$root = Split-Path -Parent $PSScriptRoot
$dist = Join-Path $root 'dist\ExcelImageView.xlam'
$book = (Get-ChildItem -LiteralPath (Join-Path $root 'tests') -Filter '*.xlsx' | Select-Object -First 1)
if (-not $book) { $book = Get-ChildItem -LiteralPath $root -Filter '*.xlsx' | Where-Object { $_.Name -notlike '~$*' } | Select-Object -First 1 }
if (-not $book) { throw '未找到测试工作簿（含单元格内图片的 .xlsx）' }
$bookPath = $book.FullName

$t0 = Get-Date
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $true
$xl.DisplayAlerts = $false
$addin = $xl.Workbooks.Open($dist)
Start-Sleep -Milliseconds 700
try { $xl.Run("'" + $addin.Name + "'!StartAddIn") } catch {}
$wb = $xl.Workbooks.Open($bookPath)
$ws = $wb.Worksheets.Item(1)
$ws.Activate()
$xl.WindowState = -4137
Start-Sleep -Milliseconds 900
$A = $addin.Name

function Pt($addr) { return $xl.Run("'" + $A + "'!DebugPointCell", $addr) }
function State { return $xl.Run("'" + $A + "'!DebugState") }

Write-Output '=== 1) 悬停出预览 ==='
Pt 'H20' | Out-Null; Start-Sleep -Milliseconds 350
Pt 'A1' | Out-Null; Start-Sleep -Milliseconds 1600
$s = State
Write-Output ('  ' + $s)
if ($s -notmatch 'preview=True') { Write-Output '  [FAIL] 预览未出现' } else { Write-Output '  [OK]' }

Write-Output '=== 2) 移开自动消失 ==='
Pt 'H20' | Out-Null; Start-Sleep -Milliseconds 900
$s = State
Write-Output ('  ' + $s)
if ($s -notmatch 'preview=False') { Write-Output '  [FAIL] 预览未消失' } else { Write-Output '  [OK]' }

Write-Output '=== 3) 右键菜单可见性 ==='
$cb = $xl.CommandBars.Item('Cell')
function MenuVis {
    foreach ($c in $cb.Controls) {
        $t = ''
        try { $t = $c.Tag } catch {}
        if ($t -eq 'EIV_DL') { return [bool]$c.Visible }
    }
    return $null
}
$ws.Range('A1').Select(); Start-Sleep -Milliseconds 400
$v1 = MenuVis
$ws.Range('H20').Select(); Start-Sleep -Milliseconds 400
$v2 = MenuVis
Write-Output ("  图片单元格={0} 空白单元格={1}" -f $v1, $v2)
if ($v1 -eq $true -and $v2 -eq $false) { Write-Output '  [OK]' } else { Write-Output '  [FAIL] 可见性不符预期' }

Write-Output '=== 4) 导出原图 ==='
$ws.Range('A1').Select()
$out = Join-Path $env:TEMP 'eiv_export_test.bin'
if (Test-Path $out) { Remove-Item $out -Force }
$res = $xl.Run("'" + $A + "'!ExportOriginalTo", $out)
Write-Output ('  返回=' + $res)
if ((Test-Path $out) -and (Get-Item $out).Length -gt 1000) {
    Write-Output ('  大小=' + (Get-Item $out).Length + '  [OK]')
}
else { Write-Output '  [FAIL] 未导出有效文件' }

Write-Output '=== 5) 按 S 保存当前预览的那张 ==='
Pt 'H20' | Out-Null; Start-Sleep -Milliseconds 400
Pt 'A1' | Out-Null; Start-Sleep -Milliseconds 1500
$info = $xl.Run("'" + $A + "'!DebugSaveInfo")
Write-Output ('  ' + $info)
$dir = Join-Path $env:TEMP 'eiv_save_test'
if (Test-Path $dir) { Remove-Item $dir -Recurse -Force }
New-Item -ItemType Directory -Path $dir -Force | Out-Null
$p1 = [string]$xl.Run("'" + $A + "'!SaveCurrentImageTo", $dir)
$p2 = [string]$xl.Run("'" + $A + "'!SaveCurrentImageTo", $dir)
$ok1 = (Test-Path $p1) -and ((Get-Item $p1).Length -gt 1000)
$ok2 = (Test-Path $p2) -and ($p2 -ne $p1) -and ((Get-Item $p2).Length -eq (Get-Item $p1).Length)
Write-Output ("  第1次={0} ({1} 字节)" -f $p1, (Get-Item $p1 -ErrorAction SilentlyContinue).Length)
Write-Output ("  第2次={0}" -f $p2)
if ($info -match 'sKey=True' -and $ok1 -and $ok2) { Write-Output '  [OK] 预览期间接管 s 键，重名自动加序号' } else { Write-Output '  [FAIL]' }

Write-Output '=== 6) 移开后归还 s 键 ==='
Pt 'H20' | Out-Null; Start-Sleep -Milliseconds 900
$after = $xl.Run("'" + $A + "'!DebugSaveInfo")
Write-Output ('  ' + $after)
if ($after -match 'sKey=False') { Write-Output '  [OK]' } else { Write-Output '  [FAIL] s 键未归还' }

Write-Output '=== 7) 悬停开关 ==='
$xl.Run("'" + $A + "'!ToggleHoverPreview")
Pt 'H20' | Out-Null; Start-Sleep -Milliseconds 300
Pt 'A1' | Out-Null; Start-Sleep -Milliseconds 1200
$s1 = State
$xl.Run("'" + $A + "'!ToggleHoverPreview")
Pt 'H20' | Out-Null; Start-Sleep -Milliseconds 300
Pt 'A1' | Out-Null; Start-Sleep -Milliseconds 1400
$s2 = State
Write-Output ('  关闭时: ' + $s1)
Write-Output ('  开启时: ' + $s2)
if ($s1 -match 'preview=False' -and $s2 -match 'preview=True') { Write-Output '  [OK]' } else { Write-Output '  [FAIL]' }

Write-Output '=== 8) 退出 Excel ==='
$xl.Quit()
foreach ($o in @($cb, $ws, $wb, $addin)) { if ($o) { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($o) | Out-Null } catch {} } }
try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null } catch {}
[GC]::Collect(); [GC]::WaitForPendingFinalizers(); [GC]::Collect()
Start-Sleep -Seconds 4
$left = Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $_.StartTime -ge $t0 }
if ($left) {
    Write-Output ('  [FAIL] 仍有进程: ' + (($left | ForEach-Object { $_.Id }) -join ','))
    $left | ForEach-Object { try { Stop-Process -Id $_.Id -Force } catch {} }
}
else { Write-Output '  [OK] 已正常退出' }
Write-Output 'DONE'
