# 外皮計算書（gaihi_keisansho.py が作った Excel）を印刷した形の PDF にする。gaihi_keisansho.py pdf から呼ぶ。
# Excel で計算し直し、使ったシート・使った行だけを、表紙から並びの順に1つの PDF にする。
# 紙：住戸ごとの計算書（計算書_*）は A3 横、ほかは A4 縦。横は1頁の幅に合わせる。
# 使い方・係数・使わない部位リストは出さない。作る人向けの注・入力の列・開口部リストの何も入れていない列は出さない。ブックは保存しない。
# -Json に住戸ごとの UA・ηAC・ηAH・判定を書く。
param([string]$In, [string]$Out, [string]$Json)
$ErrorActionPreference = "Stop"
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$x = New-Object -ComObject Excel.Application
$x.AutomationSecurity = 3; $x.DisplayAlerts = $false; $x.Visible = $false
function Fit-Rows($s, $addr) {
  # 列を 88% に狭めて行の高さを合わせ、列の幅を戻す（Excel の見積もりより PDF の字が広く、末尾が切れるのを防ぐ）
  $rg = $s.Range($addr); $ws0 = @{}
  $c0 = [int]$rg.Column; $c1 = $c0 + [int]$rg.Columns.Count - 1
  for ($k = $c0; $k -le $c1; $k++) { $w = [double]$s.Columns.Item($k).ColumnWidth; $ws0[$k] = $w; $s.Columns.Item($k).ColumnWidth = [Math]::Max(1.0, $w * 0.88) }
  $rg.Rows.AutoFit() | Out-Null
  # 折り返した行は上下に少し余白を足す（パソコンの字の違いで上下が切れるのを防ぐ）
  foreach ($row in $rg.Rows) { $h = [double]$row.RowHeight; if ($h -gt 20 -and $h -lt 400) { $row.RowHeight = $h + 4 } }
  for ($k = $c0; $k -le $c1; $k++) { $s.Columns.Item($k).ColumnWidth = [double]$ws0[$k] }
}
function Last-Row($s, $col, $r0, $r1) {
  $last = 0
  for ($r = $r0; $r -le $r1; $r++) { if ([string]$s.Range("$col$r").Text -ne "") { $last = $r } }
  return $last
}
try {
  $wb = $x.Workbooks.Open($In, 0, $true)
  $x.CalculateFull()
  $keep = @{}
  # 1頁目：結果一覧の頁（上に表紙の中身）。表紙のシートは入れる所で出さない
  $n = Last-Row $wb.Worksheets.Item("結果一覧") "B" 15 114
  $keep["結果一覧"] = "`$A`$1:`$O`$" + [Math]::Max($n, 15)
  # 部位別の熱貫流率：熱橋の場所・補強・形状No.・参照元も同じ表に出す（熱橋リストのシートは入力用で出さない）
  $su = $wb.Worksheets.Item("部位別の熱貫流率")
  $un = 5
  while ([string]$su.Range("A" + ($un + 1)).Text -ne "") { $un++ }
  $hasT = $false
  for ($r = 6; $r -le $un; $r++) { if (([string]$su.Range("D$r").Text).StartsWith("熱橋")) { $hasT = $true } }
  if ($un -gt 5) { $keep["部位別の熱貫流率"] = "`$A`$1:`$J`$$un" }
  # 部位リスト：使った部位まで。層の表は使った行だけ（空の層の行は隠し、参考図はその部位の表の中に収める）
  foreach ($d in @(@("部位リスト_RC造", 21, "H", 3, "B", "B"), @("部位リスト_鉄骨造", 21, "H", 3, "B", "B"), @("部位リスト_木造", 23, "K", 4, "B", "F"))) {
    $s = $wb.Worksheets.Item($d[0]); $k = 0
    for ($i = 1; $i -le 20; $i++) { $v = 5 + ($i - 1) * $d[1] + 1; if ([string]$s.Range("B$v").Text -ne "") { $k = $i } }
    if ($k -gt 0) {
      $keep[$d[0]] = "`$A`$1:`$" + $d[2] + "`$" + (4 + $k * $d[1] - 1)
      for ($i = 1; $i -le $k; $i++) {
        $b = 5 + ($i - 1) * $d[1]; $l0 = $b + $d[3]; $l1 = $l0 + 9
        for ($r = $l0; $r -le $l1; $r++) { if ([string]$s.Range($d[4] + "$r").Text -eq "" -and [string]$s.Range($d[5] + "$r").Text -eq "") { $s.Rows($r).Hidden = $true } }
      }
      foreach ($sh in $s.Shapes) {
        $r0 = $sh.TopLeftCell.Row; $i = [Math]::Floor(($r0 - 5) / $d[1]); $last = 5 + $i * $d[1] + $d[3] + 9 + 7
        $room = $s.Range("A$last").Top + $s.Range("A$last").Height - $sh.Top - 2
        if ($sh.Height -gt $room -and $room -gt 20) { $sh.LockAspectRatio = -1; $sh.Height = $room }
      }
    }
  }
  foreach ($d in @(@("部位リスト_基礎", "N", 45, "B"), @("開口部リスト", "U", 105, "A"))) {
    $s = $wb.Worksheets.Item($d[0])
    $n = Last-Row $s $d[3] 6 $d[2]
    if ($n -gt 0) {
      $keep[$d[0]] = "`$A`$1:`$" + $d[1] + "`$$n"; Fit-Rows $s ("A6:" + $d[1] + "$n")
      if ($d[0] -eq "部位リスト_基礎") { for ($r = 6; $r -le $n; $r++) { if ($s.Rows($r).RowHeight -lt 76) { $s.Rows($r).RowHeight = 76 } } }   # イメージ図の高さ
    }
  }
  if ($un -gt 5) { Fit-Rows $su "A6:J$un" }
  # 部位リスト_基礎：この部位で使わない列（基礎の形・RC造の部位番号）は、全部の行で空なら出さず、その幅を参照元に足す
  if ($keep.ContainsKey("部位リスト_基礎")) {
    $s = $wb.Worksheets.Item("部位リスト_基礎"); $n = Last-Row $s "B" 6 45
    foreach ($c in @("D", "I")) {
      $used = $false
      for ($r = 6; $r -le $n; $r++) { if ([string]$s.Range("$c$r").Text -ne "") { $used = $true; break } }
      if (-not $used) { $s.Columns($c).Hidden = $true }
    }
    $sum = 0
    for ($k = 1; $k -le 14; $k++) { if (-not $s.Columns($k).Hidden) { $sum += $s.Columns($k).ColumnWidth } }
    if ($sum -lt 100) { $s.Columns("M").ColumnWidth = $s.Columns("M").ColumnWidth + 100 - $sum }   # ほかのシートと同じ幅まで参照元を広げる
    Fit-Rows $s ("A6:N$n")
    for ($r = 6; $r -le $n; $r++) { if ($s.Rows($r).RowHeight -lt 76) { $s.Rows($r).RowHeight = 76 } }
  }
  # 熱橋一覧（元の様式のまま）は、熱橋があるときに部位別の熱貫流率のうしろに出す
  if ($hasT) { $keep["熱橋一覧"] = "`$A`$1:`$I`$27" }
  # 仕様基準（外皮ルートが仕様の住戸）：使っていない部位・開口部・構造熱橋部の行は出さない
  $spec = @()
  $hasSk = $false
  foreach ($s in $wb.Worksheets) { if ($s.Name -eq "仕様基準") { $hasSk = $true } }
  if ($hasSk) {
    $s = $wb.Worksheets.Item("仕様基準")
    $n = Last-Row $s "A" 5 3000
    if ($n -gt 0) {
      $keep["仕様基準"] = "`$A`$1:`$N`$$n"
      for ($r = 5; $r -le $n; $r++) {
        $q = [string]$s.Range("Q$r").Text
        if (($q -eq "部" -and [string]$s.Range("C$r").Text -eq "") -or ($q -eq "開" -and [string]$s.Range("B$r").Text -eq "")) { $s.Rows($r).Hidden = $true }
        if ($q -eq "熱" -and [string]$s.Range("C$r").Text -eq "") { $s.Rows($r).Hidden = $true; $s.Rows($r - 1).Hidden = $true }
        if ([string]$s.Range("A$r").Text -eq "住戸名") {
          $spec += [ordered]@{ "シート" = "仕様基準"; "住戸" = [string]$s.Range("C$r").Text; "ルート" = [string]$s.Range("H$r").Text; "判定" = [string]$s.Range("L$r").Text }
        }
      }
    }
  }
  $calc = @()
  foreach ($s in $wb.Worksheets) {
    if ($s.Name -like "計算書_*") {
      $n = Last-Row $s "A" 10 409
      if ($n -gt 0) {
        $keep[$s.Name] = "`$A`$1:`$AI`$$n"; $calc += $s
        # 何も入れていない列（数・勾配）は出さず、その幅を参照元に足す（fa・fsh は上の欄の「地域の区分」の下なので残す）
        $add = 0
        foreach ($c in @("M", "N")) {
          $used = $false
          for ($r = 10; $r -le $n; $r++) { if ([string]$s.Range("$c$r").Text -ne "") { $used = $true; break } }
          if (-not $used) { $add += $s.Columns($c).ColumnWidth; $s.Columns($c).Hidden = $true }
        }
        $s.Columns("AH").ColumnWidth = $s.Columns("AH").ColumnWidth + $add
        # 列を隠すと、その列にあった上の枠の縦線も消える。隠した列のすぐ右の欄の左に線を引き直す（罫線が切れて見えないように）
        for ($r = 3; $r -le 6; $r++) {
          for ($k = 2; $k -le 28; $k++) {
            if ($s.Columns($k).Hidden -or -not $s.Columns($k - 1).Hidden) { continue }
            $ma = $s.Cells($r, $k).MergeArea
            if ([int]$ma.Column -eq $k) { $ma.Borders.Item(7).LineStyle = 1; $ma.Borders.Item(7).Color = 0x808080 }
          }
        }
        Fit-Rows $s "A10:AI$n"
      }
    }
  }
  # 開口部リスト：何も入れていない列（F〜U のうち入力の列）を隠す
  if ($keep.ContainsKey("開口部リスト")) {
    $s = $wb.Worksheets.Item("開口部リスト")
    $n = Last-Row $s "A" 6 105
    foreach ($c in @("F", "G", "I", "J", "M", "N", "O", "P", "Q", "R")) {
      $used = $false
      for ($r = 6; $r -le $n; $r++) { if ([string]$s.Range("$c$r").Text -ne "") { $used = $true; break } }
      if (-not $used) { $s.Columns($c).Hidden = $true }
    }
    $s.Columns("K").Hidden = $true
    $sum = 0
    for ($k = 1; $k -le 20; $k++) { if (-not $s.Columns($k).Hidden) { $sum += $s.Columns($k).ColumnWidth } }
    if ($sum + $s.Columns("U").ColumnWidth -lt 100) { $s.Columns("U").ColumnWidth = 100 - $sum }   # 隠した幅を参照元に足して、ほかのシートと同じ幅にそろえる
  }
  # 作る人向けの注（「（作る人へ）」で始まる行）と、入力の列（値は右の「採用」の列に出る）は出さない（gaihi_hinagata.py の MAKER・HIDE_*）
  $hideCols = @{ "仕様基準" = @("O", "P", "Q"); "熱橋リスト" = @("G"); "結果一覧" = @("B", "M"); "部位別の熱貫流率" = @("J"); "開口部リスト" = @("K"); "部位リスト_基礎" = @("H", "J") }
  foreach ($s in $wb.Worksheets) {
    if (-not $keep.ContainsKey($s.Name)) { continue }
    for ($r = 2; $r -le 13; $r++) { if (([string]$s.Range("A$r").Text).StartsWith("（作る人へ）")) { $s.Rows($r).Hidden = $true } }
    $cols = $hideCols[$s.Name]
    if ($s.Name -like "計算書_*") { $cols = @("G", "K", "U", "AI") }
    foreach ($c in $cols) { $s.Columns($c).Hidden = $true }
  }
  foreach ($s in $wb.Worksheets) {
    if ($keep.ContainsKey($s.Name)) {
      $ps = $s.PageSetup
      $ps.PrintArea = $keep[$s.Name]
      if ($s.Name -like "計算書_*") { $ps.PaperSize = 8; $ps.Orientation = 2 } else { $ps.PaperSize = 9; $ps.Orientation = 1 }
      $ps.Zoom = $false; $ps.FitToPagesWide = 1; $ps.FitToPagesTall = $false
      $ps.CenterHorizontally = $true
      $ps.CenterFooter = "&""游ゴシック,標準""&P / &N"
      "印刷する " + $s.Name + " " + $keep[$s.Name]
    } else { $s.Visible = 0; "出さない " + $s.Name }
  }
  $vals = @()
  foreach ($e in $spec) { $vals += $e }
  foreach ($s in $calc) {
    $vals += [ordered]@{ "シート" = $s.Name; "住戸" = [string]$s.Range("L3").Text; "UA" = [string]$s.Range("C5").Text; "ηAC" = [string]$s.Range("C6").Text;
      "ηAH" = [string]$s.Range("Q6").Text; "UA判定" = [string]$s.Range("L5").Text; "ηAC判定" = [string]$s.Range("L6").Text; "確認" = [string]$s.Range("V4").Text;
      "ΣA" = [string]$s.Range("C4").Text; "Σq" = [string]$s.Range("H4").Text }
  }
  # 計算書の上の枠の「引き当てできない行」は、0 なら字を出さない（値が無い行があるときだけ見える。枠の線は残して四角の枠にする）
  foreach ($s in $calc) {
    if ([string]$s.Range("V4").Text -eq "0") {
      $g = $s.Range("S4:W4"); $s.Range("S4").MergeArea.ClearContents() | Out-Null; $s.Range("V4").MergeArea.ClearContents() | Out-Null; $g.Interior.ColorIndex = -4142; $g.FormatConditions.Delete() | Out-Null; $g2 = $s.Range("S4:AB4"); $g2.UnMerge(); $g2.Merge(); $g2.Borders.LineStyle = 1; $g2.Borders.Color = 0x808080
    }
  }
  $wb.ExportAsFixedFormat(0, $Out)
  $wb.Close($false)
  if ($Json) { ConvertTo-Json @($vals) | Out-File -Encoding utf8 $Json }
} finally { $x.Quit(); [System.Runtime.InteropServices.Marshal]::ReleaseComObject($x) | Out-Null }
"saved $Out"
