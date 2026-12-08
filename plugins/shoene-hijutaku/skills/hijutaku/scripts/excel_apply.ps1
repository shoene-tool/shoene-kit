# 様式の写しを Excel（COM）で開き、手順ファイル（JSON）のとおりに値を書いて保存する。
# openpyxl で保存すると条件付き書式・外部参照などが壊れるので、様式に書くときはこれを使う（2026-12-04）。
# 使い方: powershell -File excel_apply.ps1 <様式.xlsx> <手順.json> <出力.xlsx>
# 手順 JSON: {"ops":[ {"op":"delete_sheet","sheet":".."},
#                     {"op":"clear","sheet":"..","range":"A3:H93"},          値だけ消す（書式・条件付き書式は残る）
#                     {"op":"copy_sheet","src":"..","name":"..","after":".."},
#                     {"op":"rename","sheet":"..","name":".."},
#                     {"op":"add_sheet","name":"..","after":".."},
#                     {"op":"print_area","sheet":"..","range":"$A$1:$H$22"},   印刷範囲（入力した一番下の行に合わせる）
#                     {"op":"set","sheet":"..","cell":"A3","v":値か"=式"},
#                     {"op":"col_width","sheet":"..","col":"B","w":16.5},  列の幅（xlsx_fit_cells.py --plan が作る。文字が切れないように）
#                     {"op":"row_height","sheet":"..","row":10,"h":53},    行の高さ
#                     {"op":"font_size","sheet":"..","cell":"B2","pt":9.5},  文字の大きさ（下限 7pt）
#                     {"op":"wrap","sheet":"..","cell":"B2"} ] }              折り返し
param([string]$tmpl, [string]$plan, [string]$out)
$ErrorActionPreference = "Stop"
$full = [System.IO.Path]::GetFullPath($out)
if (Test-Path $full) { "保存先が既にある（上書きしない）: $full"; exit 1 }
$work = Join-Path $env:TEMP ("excel_apply_" + [guid]::NewGuid().ToString("N") + ".xlsx")
Copy-Item -LiteralPath $tmpl -Destination $work
$p = Get-Content -LiteralPath $plan -Raw -Encoding UTF8 | ConvertFrom-Json
$x = New-Object -ComObject Excel.Application
$x.DisplayAlerts = $false; $x.Visible = $false; $x.ScreenUpdating = $false
try {
  $wb = $x.Workbooks.Open($work, 0, $false)
  $x.Calculation = -4135  # 手動（書き込み中の再計算を止める）
  $n = 0
  $i = 0
  foreach ($o in $p.ops) {
    $i++; $cur = ($o | ConvertTo-Json -Compress)
    switch ($o.op) {
      "delete_sheet" { $wb.Worksheets.Item($o.sheet).Delete() }
      "clear"        { $r = $wb.Worksheets.Item($o.sheet).Range($o.range); if ($r.Count -eq 1) { $r = $r.MergeArea }; $r.ClearContents() | Out-Null }
      "copy_sheet"   { $before = @($wb.Worksheets | ForEach-Object { $_.Name }); $src = $wb.Worksheets.Item($o.src); $src.Copy([Type]::Missing, $wb.Worksheets.Item($o.after))
                       $new = $wb.Worksheets | Where-Object { $before -notcontains $_.Name } | Select-Object -First 1; $new.Name = $o.name }
      "rename"       { $wb.Worksheets.Item($o.sheet).Name = $o.name }
      "add_sheet"    { $s = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($o.after)); $s.Name = $o.name }
      "print_area"   { $wb.Worksheets.Item($o.sheet).PageSetup.PrintArea = [string]$o.range }
      "set" {
        $c = $wb.Worksheets.Item($o.sheet).Range($o.cell)
        $v = $o.v
        if ($v -is [string]) {
          if ($v.StartsWith("=")) { $c.Formula = [string]$v } else { $c.NumberFormatLocal = $c.NumberFormatLocal; $c.Value2 = [string]$v }
        } elseif ($v -is [bool]) { $c.Value2 = [bool]$v
        } else { $c.Value2 = [double]$v }
        $n++
      }
      "col_width"    { $wb.Worksheets.Item($o.sheet).Columns.Item([string]$o.col).ColumnWidth = [double]$o.w }
      "row_height"   { $wb.Worksheets.Item($o.sheet).Rows.Item([int]$o.row).RowHeight = [double]$o.h }
      "font_size"    { $wb.Worksheets.Item($o.sheet).Range([string]$o.cell).Font.Size = [double]$o.pt }
      "wrap"         { $wb.Worksheets.Item($o.sheet).Range([string]$o.cell).WrapText = $true }
      default { throw "知らない op: $($o.op)" }
    }
  }
  $x.Calculation = -4105  # 自動に戻す
  $x.CalculateFull()
  $err = 0
  foreach ($ws in $wb.Worksheets) {
    foreach ($c in $ws.UsedRange.Cells) { if ($c.Text -like "#*") { $err++; if ($err -le 20) { "エラーの値: " + $ws.Name + "!" + $c.Address(0,0) + " " + $c.Text } } }
  }
  "書いたセル: $n / エラーの値: $err 件"
  $wb.Worksheets.Item(1).Activate()
  $wb.Save(); $wb.Close($false)
  Move-Item -LiteralPath $work -Destination $full
  "保存: $full"
} catch { "エラー: " + $_.Exception.Message + " （手順 $i 件目: $cur）"; exit 1 } finally { $x.Quit(); [System.Runtime.InteropServices.Marshal]::ReleaseComObject($x) | Out-Null }
