$ErrorActionPreference = 'Continue'
$root = 'D:\Desktop\0\Excel-ImageView'
$dist = Join-Path $root 'dist\ExcelImageView.xlam'
$book = (Get-ChildItem -LiteralPath $root -Filter '*.xlsx' | Where-Object { $_.Name -notlike '~$*' } | Select-Object -First 1).FullName
[Reflection.Assembly]::LoadFile("$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\System.Drawing.dll") | Out-Null
[Reflection.Assembly]::LoadFile("$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\System.Windows.Forms.dll") | Out-Null
$t0 = Get-Date
$xl = New-Object -ComObject Excel.Application
$xl.Visible = $true
$xl.DisplayAlerts = $false
$addin = $xl.Workbooks.Open($dist)
Start-Sleep -Milliseconds 700
try { $xl.Run("'" + $addin.Name + "'!StartAddIn") } catch {}
$wb = $xl.Workbooks.Open($book)
$ws = $wb.Worksheets.Item(1)
$ws.Activate()
$xl.WindowState = -4137
Start-Sleep -Milliseconds 900
$xl.Run("'" + $addin.Name + "'!DebugPointCell", 'H20') | Out-Null
Start-Sleep -Milliseconds 300
$xl.Run("'" + $addin.Name + "'!DebugPointCell", 'A1') | Out-Null
Start-Sleep -Milliseconds 1800

# 截取预览窗附近区域（物理像素）
$bmp = New-Object System.Drawing.Bitmap 760, 760
$g = [System.Drawing.Graphics]::FromImage($bmp)
$g.CopyFromScreen(40, 380, 0, 0, $bmp.Size)
$out = Join-Path $root 'dist\preview-demo.png'
$bmp.Save($out, [System.Drawing.Imaging.ImageFormat]::Png)
$g.Dispose(); $bmp.Dispose()
Write-Output ('saved ' + $out)

$xl.Quit()
foreach ($o in @($ws, $wb, $addin)) { if ($o) { try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($o) | Out-Null } catch {} } }
try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($xl) | Out-Null } catch {}
[GC]::Collect(); [GC]::WaitForPendingFinalizers(); [GC]::Collect()
Start-Sleep -Seconds 3
Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $_.StartTime -ge $t0 } | ForEach-Object { try { Stop-Process -Id $_.Id -Force } catch {} }
Write-Output 'DONE'
