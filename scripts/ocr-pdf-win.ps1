param(
  [Parameter(Mandatory = $true)][string]$RequestFile,
  [Parameter(Mandatory = $true)][string]$ResponseFile
)
$ErrorActionPreference = 'Stop'
$utf8 = New-Object System.Text.UTF8Encoding($false)

function Write-Response($obj) {
  $json = $obj | ConvertTo-Json -Depth 8 -Compress
  [System.IO.File]::WriteAllText($ResponseFile, $json, $utf8)
}

try {
  $req = Get-Content -LiteralPath $RequestFile -Raw -Encoding UTF8 | ConvertFrom-Json
  $pdf = [string]$req.pdf
  $pages = @($req.pages | ForEach-Object { [int]$_ })
  $requestedLang = if ($req.lang) { [string]$req.lang } else { 'zh-Hans-CN' }
  if (-not (Test-Path -LiteralPath $pdf)) { throw "PDF 不存在: $pdf" }
  if ($pages.Count -eq 0) { Write-Response @{ ok = $true; engine = 'windows-ocr'; language = $requestedLang; pages = @() }; exit 0 }

  Add-Type -AssemblyName System.Runtime.WindowsRuntime
  $asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'
  })[0]
  $asTaskAction = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {
    $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction'
  })[0]
  if ($null -eq $asTaskGeneric -or $null -eq $asTaskAction) { throw '无法初始化 WinRT 异步桥（需要 Windows PowerShell 5.1）' }

  function Await-Result($op, [Type]$type) {
    $task = $asTaskGeneric.MakeGenericMethod($type).Invoke($null, @($op))
    $task.Wait(-1) | Out-Null
    return $task.Result
  }
  function Await-Action($op) {
    $task = $asTaskAction.Invoke($null, @($op))
    $task.Wait(-1) | Out-Null
  }

  $null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime]
  $null = [Windows.Data.Pdf.PdfPageRenderOptions, Windows.Data.Pdf, ContentType = WindowsRuntime]
  $null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]
  $null = [Windows.Globalization.Language, Windows.Globalization, ContentType = WindowsRuntime]
  $null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
  $null = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime]
  $null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType = WindowsRuntime]

  $engine = $null
  try {
    $langObj = [Windows.Globalization.Language]::new([string]$requestedLang)
    $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($langObj)
  } catch { $engine = $null }
  if ($null -eq $engine) {
    $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages()
  }
  if ($null -eq $engine) {
    $available = @([Windows.Media.Ocr.OcrEngine]::AvailableRecognizerLanguages | ForEach-Object { $_.LanguageTag }) -join ', '
    throw "Windows OCR 无法创建识别引擎（请求语言: $requestedLang；可用语言: $($available -replace '^$','无')）。请安装对应语言的 OCR 语言包。"
  }
  $actualLang = $engine.RecognizerLanguage.LanguageTag

  $file = Await-Result ([Windows.Storage.StorageFile]::GetFileFromPathAsync($pdf)) ([Windows.Storage.StorageFile])
  $doc = Await-Result ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($file)) ([Windows.Data.Pdf.PdfDocument])
  $pageCount = [int]$doc.PageCount
  $outPages = @()

  foreach ($p in $pages) {
    $idx = $p - 1
    if ($idx -lt 0 -or $idx -ge $pageCount) {
      $outPages += @{ page = $p; lines = @(); error = '页码超出范围' }
      continue
    }
    $page = $null; $stream = $null; $decoder = $null; $bitmap = $null
    try {
      $page = $doc.GetPage([uint32]$idx)
      $stream = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
      # Render at higher resolution for small text; cap width to keep OCR memory reasonable.
      $pageW = [double]$page.Size.Width
      $pageH = [double]$page.Size.Height
      $maxDim = [double][Windows.Media.Ocr.OcrEngine]::MaxImageDimension
      $targetW = 0.0
      $targetH = 0.0
      if ($pageW -gt 0 -and $pageH -gt 0) {
        $targetW = [double][Math]::Min(2600, [Math]::Max(1800, [Math]::Round($pageW * 2.5)))
        $targetH = [double][Math]::Max(1, [Math]::Round($targetW * ($pageH / $pageW)))
        if ($maxDim -gt 0) {
          $scale = [Math]::Min(1.0, [Math]::Min($maxDim / $targetW, $maxDim / $targetH))
          if ($scale -lt 1.0) {
            $targetW = [Math]::Max(1, [Math]::Floor($targetW * $scale))
            $targetH = [Math]::Max(1, [Math]::Floor($targetH * $scale))
          }
        }
      }
      # Windows.Data.Pdf may apply the system DPI scale (e.g. 1.5x) to the requested
      # size. Decode, check the real pixel dimensions, and shrink/re-render if needed.
      for ($attempt = 0; $attempt -lt 4; $attempt++) {
        if ($attempt -gt 0) {
          if ($null -ne $bitmap) { try { $bitmap.Dispose() } catch {}; $bitmap = $null }
          if ($null -ne $stream) { try { $stream.Dispose() } catch {}; $stream = $null }
          $stream = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
        }
        if ($targetW -le 0 -or $targetH -le 0) {
          Await-Action ($page.RenderToStreamAsync($stream))
        } else {
          $renderOptions = New-Object Windows.Data.Pdf.PdfPageRenderOptions
          $renderOptions.DestinationWidth = [uint32][Math]::Max(1, [Math]::Round($targetW))
          $renderOptions.DestinationHeight = [uint32][Math]::Max(1, [Math]::Round($targetH))
          Await-Action ($page.RenderToStreamAsync($stream, $renderOptions))
        }
        $stream.Seek(0)
        $decoder = Await-Result ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
        $bitmap = Await-Result ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
        $pixelW = [double]$bitmap.PixelWidth
        $pixelH = [double]$bitmap.PixelHeight
        if ($maxDim -le 0 -or ($pixelW -le $maxDim -and $pixelH -le $maxDim)) { break }
        if ($targetW -le 0 -or $targetH -le 0) { break }
        $shrink = [Math]::Min(($maxDim * 0.98) / $pixelW, ($maxDim * 0.98) / $pixelH)
        $targetW = [Math]::Max(1, [Math]::Floor($targetW * $shrink))
        $targetH = [Math]::Max(1, [Math]::Floor($targetH * $shrink))
      }
      if ($maxDim -gt 0 -and ([double]$bitmap.PixelWidth -gt $maxDim -or [double]$bitmap.PixelHeight -gt $maxDim)) {
        throw "页面图像超过 Windows OCR 最大尺寸（$($bitmap.PixelWidth)x$($bitmap.PixelHeight) > $maxDim）"
      }
      $ocr = Await-Result ($engine.RecognizeAsync($bitmap)) ([Windows.Media.Ocr.OcrResult])
      $lines = @()
      foreach ($line in $ocr.Lines) {
        $t = [string]$line.Text
        if ($null -eq $t) { continue }
        $t = $t.Trim()
        if ($t.Length -eq 0) { continue }
        $t = [regex]::Replace($t, '(?<=[\u4e00-\u9fff])\s+(?=[\u4e00-\u9fff])', '')
        $lines += $t
      }
      $outPages += @{ page = $p; lines = $lines }
    } catch {
      $outPages += @{ page = $p; lines = @(); error = $_.Exception.Message }
    } finally {
      if ($null -ne $bitmap) { try { $bitmap.Dispose() } catch {} }
      if ($null -ne $stream) { try { $stream.Dispose() } catch {} }
      if ($null -ne $page) { try { $page.Dispose() } catch {} }
    }
  }
  if ($null -ne $doc) { try { $doc.Dispose() } catch {} }
  Write-Response @{ ok = $true; engine = 'windows-ocr'; language = $actualLang; pages = @($outPages) }
} catch {
  try { Write-Response @{ ok = $false; error = $_.Exception.Message } } catch {}
  exit 1
}
