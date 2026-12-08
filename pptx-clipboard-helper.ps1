# Pipeline Drawer: PPTX clipboard helper
#
# Lets the "PPTX をクリップボードにコピー" button put the figure on the clipboard as native PowerPoint
# shapes (the "Pipeline" group). A browser cannot write PowerPoint's clipboard formats, so the page
# sends the exported .pptx here; this script opens it in PowerPoint without a window, copies the
# slide's shapes and closes it. Needs Windows with PowerPoint installed.
#
# Start it with pptx-clipboard-helper.cmd (keep the window open while you use the button).
# It listens only on this PC (localhost) and accepts requests only from pages opened as local files.

$ErrorActionPreference = "Stop"
$Port = 47615
$MaxBytes = 20MB

if ([Threading.Thread]::CurrentThread.ApartmentState -ne "STA") {
  Write-Host "STA モードで起動してください（pptx-clipboard-helper.cmd から起動すると自動でそうなります）"
  exit 1
}
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem

function Copy-PptxToClipboard([byte[]]$bytes) {
  if ($bytes.Length -lt 4 -or $bytes[0] -ne 0x50 -or $bytes[1] -ne 0x4B) { throw "PPTX ファイルではありません" }
  $tmp = Join-Path $env:TEMP ("pipeline-drawer-clip-" + [guid]::NewGuid().ToString("N") + ".pptx")
  [IO.File]::WriteAllBytes($tmp, $bytes)
  try {
    # refuse anything beyond plain shapes (macros, embedded objects, ActiveX)
    $zip = [IO.Compression.ZipFile]::OpenRead($tmp)
    try {
      foreach ($e in $zip.Entries) {
        if ($e.FullName -match "(?i)vbaProject|embeddings/|activeX|oleObject") { throw "想定外の内容を含むファイルです: $($e.FullName)" }
      }
    } finally { $zip.Dispose() }

    # reuse a PowerPoint the user already has open (and leave it open); quit only one we started
    $wasRunning = [bool](Get-Process POWERPNT -ErrorAction SilentlyContinue)
    $app = New-Object -ComObject PowerPoint.Application
    $pres = $null
    try {
      # ReadOnly, Untitled, no window: the user's windows are not touched
      $pres = $app.Presentations.Open($tmp, -1, -1, 0)
      $shapes = $pres.Slides.Item(1).Shapes
      if ($shapes.Count -eq 0) { throw "スライドに図形がありません" }
      $shapes.Range().Copy()
    } finally {
      if ($pres) { $pres.Close() }
      if (-not $wasRunning -and $app.Presentations.Count -eq 0) { $app.Quit() }
      $shapes = $null; $pres = $null; $app = $null
    }
  } finally {
    Remove-Item $tmp -ErrorAction SilentlyContinue
  }
}

function Send-Json($ctx, [int]$status, $obj) {
  $res = $ctx.Response
  $res.StatusCode = $status
  $res.ContentType = "application/json; charset=utf-8"
  $buf = [Text.Encoding]::UTF8.GetBytes(($obj | ConvertTo-Json -Compress))
  $res.ContentLength64 = $buf.Length
  $res.OutputStream.Write($buf, 0, $buf.Length)
  $res.Close()
}

$listener = New-Object Net.HttpListener
$listener.Prefixes.Add("http://localhost:$Port/")
try { $listener.Start() } catch {
  Write-Host "ポート $Port を開けませんでした。補助スクリプトがすでに起動していないか確認してください。"
  Write-Host $_.Exception.Message
  Read-Host "Enter で終了"
  exit 1
}
Write-Host "Pipeline Drawer の PPTX コピー用補助スクリプトを起動しました（http://localhost:$Port）"
Write-Host "このウィンドウを開いたまま、ブラウザで「PPTX の図形をクリップボードにコピー」を使ってください。閉じると終了します。"

while ($listener.IsListening) {
  $ctx = $listener.GetContext()
  $req = $ctx.Request
  $origin = $req.Headers["Origin"]
  # pages opened from a local file send "Origin: null"; refuse web sites
  if ($origin -and $origin -ne "null" -and $origin -notlike "file://*") {
    Send-Json $ctx 403 @{ ok = $false; error = "このページからは使えません（$origin）" }
    continue
  }
  $res = $ctx.Response
  if ($origin) { $res.AddHeader("Access-Control-Allow-Origin", $origin) }
  $res.AddHeader("Access-Control-Allow-Private-Network", "true")
  try {
    if ($req.HttpMethod -eq "OPTIONS") {
      $res.AddHeader("Access-Control-Allow-Methods", "GET, POST")
      $res.AddHeader("Access-Control-Allow-Headers", "Content-Type")
      $res.StatusCode = 204; $res.Close()
    } elseif ($req.HttpMethod -eq "GET" -and $req.Url.AbsolutePath -eq "/ping") {
      Send-Json $ctx 200 @{ ok = $true; app = "pipeline-drawer-pptx-clipboard" }
    } elseif ($req.HttpMethod -eq "POST" -and $req.Url.AbsolutePath -eq "/copy") {
      if ($req.ContentLength64 -gt $MaxBytes) { throw "ファイルが大きすぎます" }
      $ms = New-Object IO.MemoryStream
      $req.InputStream.CopyTo($ms)
      if ($ms.Length -gt $MaxBytes) { throw "ファイルが大きすぎます" }
      try { Copy-PptxToClipboard $ms.ToArray() }
      finally {
        # this script keeps running: drop every COM reference now, or PowerPoint cannot exit after Quit()
        [GC]::Collect(); [GC]::WaitForPendingFinalizers(); [GC]::Collect(); [GC]::WaitForPendingFinalizers()
      }
      Write-Host ("{0:HH:mm:ss} クリップボードにコピーしました" -f (Get-Date))
      Send-Json $ctx 200 @{ ok = $true }
    } else {
      Send-Json $ctx 404 @{ ok = $false; error = "not found" }
    }
  } catch {
    $msg = $_.Exception.Message
    Write-Host ("{0:HH:mm:ss} エラー: {1}" -f (Get-Date), $msg)
    try { Send-Json $ctx 500 @{ ok = $false; error = $msg } } catch { }
  }
}
