# Excel で開いて計算し直し、保存し直す（openpyxl で作ったファイルが Excel で開けるか・計算の値を確かめる）。
# 使い方: powershell -File excel_check.ps1 <入力.xlsx> <保存先.xlsx> [シート名] [行数]
#   保存先が入力と同じでもよい。シート名を付けると、そのシートの値（表示どおり）を行数分だけ書き出す。
param([string]$src, [string]$dst, [string]$sheet = "", [int]$rows = 0)
$x = New-Object -ComObject Excel.Application
$x.DisplayAlerts = $false; $x.Visible = $false
try {
  $wb = $x.Workbooks.Open((Resolve-Path $src).Path, 0, $false)
  $x.CalculateFull()
  "開けた: " + (($wb.Worksheets | ForEach-Object { $_.Name }) -join ",")
  $err = 0
  foreach ($ws in $wb.Worksheets) {
    $ur = $ws.UsedRange
    foreach ($c in $ur.Cells) { if ($c.Text -like "#*") { $err++; if ($err -le 20) { "エラーの値: " + $ws.Name + "!" + $c.Address(0,0) + " " + $c.Text } } }
  }
  "エラーの値: $err 件"
  if ($sheet -ne "") {
    $ws = $wb.Worksheets.Item($sheet)
    foreach ($r in 1..$rows) { $line = @(); foreach ($c in 1..12) { $line += [string]$ws.Cells.Item($r,$c).Text }; if (($line -join "").Trim() -ne "") { "$r : " + ($line -join " | ") } }
  }
  # 一時ファイルに保存してから保存先へ移す（開いているファイルに上書き保存できないため）
  $full = [System.IO.Path]::GetFullPath($dst)
  $tmp = Join-Path $env:TEMP ("excel_check_" + [guid]::NewGuid().ToString("N") + ".xlsx")
  $wb.SaveAs($tmp, 51)
  $wb.Close($false)
  Move-Item -Force $tmp $full
  "保存: $full"
} catch { "エラー: " + $_.Exception.Message; exit 1 } finally { $x.Quit() }
