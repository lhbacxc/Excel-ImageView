# 验证「悬停预览时按 S 保存 + toast 提示」的真实按键链路（Application.OnKey 接管 s 键）
# 用法：powershell -ExecutionPolicy Bypass -File .\tests\keysave.ps1
# 会把默认保存目录临时指向 %TEMP%\eiv_keysave，测完恢复原设置

$ErrorActionPreference = 'Continue'
$root = Split-Path -Parent $PSScriptRoot
$dist = Join-Path $root 'dist\ExcelImageView.xlam'
$book = (Get-ChildItem -LiteralPath (Join-Path $root 'tests') -Filter '*.xlsx' | Select-Object -First 1)
if (-not $book) { $book = Get-ChildItem -LiteralPath $root -Filter '*.xlsx' | Where-Object { $_.Name -notlike '~$*' } | Select-Object -First 1 }
if (-not $book) { throw '未找到测试工作簿（含单元格内图片的 .xlsx）' }
$bookPath = $book.FullName

$dir = Join-Path $env:TEMP 'eiv_keysave'
if (Test-Path $dir) { Remove-Item $dir -Recurse -Force }
New-Item -ItemType Directory -Path $dir -Force | Out-Null

# 临时指定默认保存目录（测完还原：原来没有该项就删掉）
$reg = 'HKCU:\Software\VB and VBA Program Settings\ExcelImageView\Settings'
if (-not (Test-Path $reg)) { New-Item -Path $reg -Force | Out-Null }
$oldVal = (Get-ItemProperty -Path $reg -Name SaveDir -ErrorAction SilentlyContinue).SaveDir
Set-ItemProperty -Path $reg -Name SaveDir -Value $dir -Type String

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

Write-Output '=== 1) 悬停到图片上，确认接管 ==='
Pt 'H20' | Out-Null; Start-Sleep -Milliseconds 400
Pt 'A1' | Out-Null; Start-Sleep -Milliseconds 1600
$st = $xl.Run("'" + $A + "'!DebugSaveInfo")
Write-Output ('  ' + $st)
if ($st -notmatch 'sKey=True') { Write-Output '  [FAIL] 预览出现但未接管 s 键' } else { Write-Output '  [OK]' }

Write-Output '=== 2) 真实按一下 S（含 toast） ==='
$sh = New-Object -ComObject WScript.Shell
# 不要再 AppActivate(Excel)：现在按键由预览窗体自己接收，抢焦点会把按键送回 Excel
Start-Sleep -Milliseconds 300
$sh.SendKeys('s')
Start-Sleep -Milliseconds 400
$stToast = $xl.Run("'" + $A + "'!DebugState")
Write-Output ('  按键后立刻: ' + $stToast)
if ($stToast -match 'toast=True') { Write-Output '  [OK] toast 已浮出' } else { Write-Output '  [FAIL] 没看到 toast' }
$last = [string]$xl.Run("'" + $A + "'!LastSavedPath")
$files = @(Get-ChildItem -LiteralPath $dir -File -ErrorAction SilentlyContinue)
Write-Output ("  保存路径={0}  目录文件数={1}" -f $last, $files.Count)
if ($files.Count -ge 1 -and (Test-Path $last)) { Write-Output '  [OK] 按键触发了保存' } else { Write-Output '  [FAIL] 按键没有保存任何文件' }

Write-Output '=== 3) toast 自动消失 ==='
Start-Sleep -Milliseconds 1800
$st2 = $xl.Run("'" + $A + "'!DebugState")
Write-Output ('  ' + $st2)
if ($st2 -match 'toast=False' -and $st2 -match 'preview=True') { Write-Output '  [OK] toast 收掉了，预览仍在' } else { Write-Output '  [FAIL]' }

Write-Output '=== 4) 按键被吞掉，没有污染单元格 ==='
$dirty = -not [bool]$wb.Saved
Write-Output ('  工作簿已修改=' + $dirty)
if ($dirty) { Write-Output '  [FAIL] s 键漏进了单元格（工作簿变脏）' } else { Write-Output '  [OK]' }

Write-Output '=== 5) 再按一次，自动加序号 ==='
$sh.SendKeys('s')
Start-Sleep -Milliseconds 1200
$files = @(Get-ChildItem -LiteralPath $dir -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime)
Write-Output ('  文件名: ' + (($files | ForEach-Object { $_.Name }) -join ' | '))
if ($files.Count -ge 2) { Write-Output '  [OK] 未覆盖已有文件' } else { Write-Output '  [FAIL] 第二次按键没有新文件' }

Write-Output '=== 6) Ctrl+Space 切输入法后仍可用 ==='
$sh.SendKeys('^ ')
Start-Sleep -Milliseconds 700
$sh.SendKeys('s')
Start-Sleep -Milliseconds 1200
$files = @(Get-ChildItem -LiteralPath $dir -File -ErrorAction SilentlyContinue)
$st4 = $xl.Run("'" + $A + "'!DebugSaveInfo")
Write-Output ('  ' + $st4)
Write-Output ('  文件数=' + $files.Count + ' 工作簿已修改=' + (-not [bool]$wb.Saved))
if ($files.Count -ge 3 -and [bool]$wb.Saved) { Write-Output '  [OK] 切换输入法后依然保存成功且没污染单元格' } else { Write-Output '  [FAIL]' }
$sh.SendKeys('^ ')
Start-Sleep -Milliseconds 300

Write-Output '=== 7) 移开后 s 键归还 ==='
Pt 'H20' | Out-Null; Start-Sleep -Milliseconds 900
$st3 = $xl.Run("'" + $A + "'!DebugSaveInfo")
Write-Output ('  ' + $st3)
if ($st3 -match 'sKey=False') { Write-Output '  [OK]' } else { Write-Output '  [FAIL]' }

Write-Output '=== 8) 退出 Excel ==='
$xl.Quit()
foreach ($o in @($ws, $wb, $addin)) { if ($o) { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($o) | Out-Null } catch {} } }
try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null } catch {}
[GC]::Collect(); [GC]::WaitForPendingFinalizers(); [GC]::Collect()
Start-Sleep -Seconds 4
$left = Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $_.StartTime -ge $t0 }
if ($left) {
    Write-Output ('  [FAIL] 仍有进程: ' + (($left | ForEach-Object { $_.Id }) -join ','))
    $left | ForEach-Object { try { Stop-Process -Id $_.Id -Force } catch {} }
}
else { Write-Output '  [OK] 已正常退出' }

if ($null -eq $oldVal -or $oldVal -eq '') {
    Remove-ItemProperty -Path $reg -Name SaveDir -ErrorAction SilentlyContinue
    Write-Output '  默认保存目录设置已还原（删除）'
}
else {
    Set-ItemProperty -Path $reg -Name SaveDir -Value $oldVal -Type String
    Write-Output ('  默认保存目录设置已还原: ' + $oldVal)
}
Write-Output 'DONE'
