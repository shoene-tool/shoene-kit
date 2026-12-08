# 床暖房の上面放熱率の簡易計算ツール（国土交通省・建築研究所 https://upwhfrate.app.lowenergy.mlit.go.jp/）で計算し、
# 画面を印刷した PDF を保存する（上面放熱率の根拠の PDF。計算した値を計算に入れる）。
# Edge を画面を出さずに開き、DevTools（CDP）で入力して Page.printToPDF で印刷する。
# 【使う前に】このツールには使用許諾の画面がある。担当の方にツールのページを開いて使用許諾を読んでもらい、
#   同意すると言われたときだけ -Agree を付けて動かす（-Agree が無ければ止まる。同意を AI が代わりに決めない）。
# 使い方: powershell -NoProfile -ExecutionPolicy Bypass -File upwhfrate_pdf.ps1 -Agree -Region 6 -FloorType 1 -U 0.84 -Adjacent 1 -Out <保存先.pdf>
#   FloorType: 1=床の下側に空間を持つ床 2=土間床（U・Adjacent は使わない）
#   Adjacent : 1=外気・外気に通じる空間 2=外気に通じていない空間・外気に通じる床裏 3=住戸及び住戸と同様の熱的環境の空間・外気に通じていない床裏
param([switch]$Agree, [int]$Region = 6, [int]$FloorType = 1, [double]$U = 0, [int]$Adjacent = 1, [Parameter(Mandatory = $true)][string]$Out)
$ErrorActionPreference = "Stop"
if (-not $Agree) { "止めた：使用許諾への担当の方の同意が確かめられていない（担当の方に許諾を読んでもらい、同意のときだけ -Agree を付ける）"; exit 1 }
$full = [System.IO.Path]::GetFullPath($Out)
if (Test-Path -LiteralPath $full) { "保存先が既にある（上書きしない）: $full"; exit 1 }
$edge = @("${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe", "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe") | Where-Object { Test-Path $_ } | Select-Object -First 1
$port = 9333
$prof = Join-Path $env:TEMP ("upwhf_" + [guid]::NewGuid().ToString("N"))
$p = Start-Process -FilePath $edge -ArgumentList @("--headless=new", "--remote-debugging-port=$port", "--user-data-dir=$prof", "--window-size=1100,900", "https://upwhfrate.app.lowenergy.mlit.go.jp/") -PassThru
try {
  $ws = $null
  for ($k = 0; $k -lt 40 -and -not $ws; $k++) {
    Start-Sleep -Milliseconds 500
    try { $lst = Invoke-RestMethod "http://127.0.0.1:$port/json"; $ws = [string](@($lst | ForEach-Object { $_ }) | Where-Object { $_.type -eq "page" -and $_.url -like "*upwhfrate*" } | Select-Object -First 1).webSocketDebuggerUrl } catch {}
  }
  if (-not $ws) { throw "Edge の DevTools に つながらない" }
  $c = New-Object System.Net.WebSockets.ClientWebSocket
  $c.ConnectAsync([Uri]$ws, [Threading.CancellationToken]::None).Wait()
  $script:id = 0
  function Send-Cdp([string]$method, $params) {
    $script:id++
    $msg = @{ id = $script:id; method = $method; params = $params } | ConvertTo-Json -Depth 10 -Compress
    $b = [Text.Encoding]::UTF8.GetBytes($msg)
    $c.SendAsync([ArraySegment[byte]]$b, [Net.WebSockets.WebSocketMessageType]::Text, $true, [Threading.CancellationToken]::None).Wait()
    while ($true) {
      $ms = New-Object IO.MemoryStream
      do {
        $buf = New-Object byte[] 1048576
        $r = $c.ReceiveAsync([ArraySegment[byte]]$buf, [Threading.CancellationToken]::None).Result
        $ms.Write($buf, 0, $r.Count)
      } while (-not $r.EndOfMessage)
      $o = [Text.Encoding]::UTF8.GetString($ms.ToArray()) | ConvertFrom-Json
      if ($o.id -eq $script:id) { return $o }
    }
  }
  function Invoke-Js([string]$js) { (Send-Cdp "Runtime.evaluate" @{ expression = $js; returnByValue = $true; awaitPromise = $true }).result.result.value }
  # 使用許諾の画面 →「入力する」（担当の方の同意 -Agree があるときだけここに来る）
  for ($k = 0; $k -lt 30; $k++) { Start-Sleep -Milliseconds 500; if ((Invoke-Js "document.body ? document.body.innerText : ''") -match "入力する") { break } }
  Invoke-Js "(()=>{const e=[...document.querySelectorAll('button,a,div,span')].find(x=>x.innerText&&x.innerText.trim()==='入力する'); if(e){e.click(); return 1} return 0})()" | Out-Null
  for ($k = 0; $k -lt 30; $k++) { Start-Sleep -Milliseconds 500; if ((Invoke-Js "location.hash") -match "calculator") { break } }
  Start-Sleep -Milliseconds 800
  $click = "(t)=>{const l=[...document.querySelectorAll('label')].find(x=>x.innerText.trim()===t); if(!l) throw new Error('無い: '+t); l.click();}"
  $regionLabel = "$Region" + "地域"
  $floorLabel = @{ 1 = "床の下側に空間を持つ床"; 2 = "床の下側に空間を持たない床(土間床)" }[$FloorType]
  $adjLabel = @{ 1 = "外気、外気に通じる空間"; 2 = "外気に通じていない空間、外気に通じる床裏"; 3 = "住戸及び住戸と同様の熱的環境の空間、外気に通じていない床裏" }[$Adjacent]
  Invoke-Js "(()=>{const c=$click; c('$regionLabel'); c('$floorLabel'); return 1})()" | Out-Null
  Start-Sleep -Milliseconds 500
  if ($FloorType -eq 1) {
    $js = "(()=>{const c=$click; const i=document.querySelector('input[type=number]'); const s=Object.getOwnPropertyDescriptor(HTMLInputElement.prototype,'value').set; s.call(i,'$U'); i.dispatchEvent(new Event('input',{bubbles:true})); i.dispatchEvent(new Event('change',{bubbles:true})); c('$adjLabel'); return 1})()"
    Invoke-Js $js | Out-Null
  }
  Start-Sleep -Milliseconds 1000
  $txt = Invoke-Js "document.body.innerText"
  $m = [regex]::Match($txt, "床暖房の上面放熱率\s*([0-9.]+)\s*%")
  $res = (Send-Cdp "Page.printToPDF" @{ printBackground = $true; paperWidth = 8.27; paperHeight = 11.69; marginTop = 0.4; marginBottom = 0.4; marginLeft = 0.4; marginRight = 0.4; displayHeaderFooter = $true; headerTemplate = "<span></span>"; footerTemplate = "<div style='font-size:8px;width:100%;padding:0 20px'><span class='url'></span>　<span class='date'></span></div>" }).result
  [IO.File]::WriteAllBytes($full, [Convert]::FromBase64String($res.data))
  "上面放熱率: " + $m.Groups[1].Value + " %"
  "保存: $full"
} finally {
  try { $c.Dispose() } catch {}
  Stop-Process -Id $p.Id -ErrorAction SilentlyContinue
  Get-CimInstance Win32_Process -Filter "Name='msedge.exe'" | Where-Object { $_.CommandLine -like "*$prof*" } | ForEach-Object { Stop-Process -Id $_.ProcessId -ErrorAction SilentlyContinue }
  Start-Sleep -Milliseconds 500
  Remove-Item -LiteralPath $prof -Recurse -Force -ErrorAction SilentlyContinue
}
