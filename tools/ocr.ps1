# OCR com o motor nativo do Windows (Windows.Media.Ocr), sem instalar nada.
# Imagens: reconhece direto. PDF: renderiza cada página (Windows.Data.Pdf) e reconhece.
# Uso: powershell -File ocr.ps1 -In arquivo -Out resultado.json [-Lang pt-BR] [-MaxPages 20] [-Dpi 200]
# Saída (JSON UTF-8 em -Out): {"lang":"pt-BR","pages":[{"n":1,"text":"...","ms":850}],"page_count":3}
param(
  [Parameter(Mandatory = $true)][string]$In,
  [Parameter(Mandatory = $true)][string]$Out,
  [string]$Lang = 'pt-BR',
  [int]$MaxPages = 20,
  [int]$Dpi = 200,
  [int]$MaxEdge = 4000
)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
$null = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime]
$null = [Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics, ContentType = WindowsRuntime]
$null = [Windows.Media.Ocr.OcrEngine, Windows.Foundation, ContentType = WindowsRuntime]
$null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime]
$null = [Windows.Globalization.Language, Windows.Globalization, ContentType = WindowsRuntime]

# WinRT assíncrono → Task do .NET (PowerShell 5.1 não tem await)
$methods = [System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 }
$asTaskOp = $methods | Where-Object { $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' } | Select-Object -First 1
$asTaskAction = $methods | Where-Object { $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction' } | Select-Object -First 1
function Wait-Op($op, [type]$type) { $t = $asTaskOp.MakeGenericMethod($type).Invoke($null, @($op)); $t.Wait(-1) | Out-Null; $t.Result }
function Wait-Action($a) { $t = $asTaskAction.Invoke($null, @($a)); $t.Wait(-1) | Out-Null }

function Save-Json($obj) {
  $json = $obj | ConvertTo-Json -Depth 5 -Compress
  [IO.File]::WriteAllText($Out, $json, (New-Object Text.UTF8Encoding $false))
}

try {
  $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage([Windows.Globalization.Language]::new($Lang))
  if (-not $engine) { $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages() }
  if (-not $engine) { throw "nenhum idioma de OCR instalado no Windows (Configurações > Hora e idioma > Idioma)" }

  function Read-Bitmap($stream) {
    $dec = Wait-Op ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
    $w = $dec.PixelWidth; $h = $dec.PixelHeight
    $scale = [Math]::Min(1.0, $MaxEdge / [double][Math]::Max($w, $h))
    $tr = New-Object Windows.Graphics.Imaging.BitmapTransform
    $tr.ScaledWidth = [uint32][Math]::Max(1, [Math]::Floor($w * $scale)); $tr.ScaledHeight = [uint32][Math]::Max(1, [Math]::Floor($h * $scale))
    $tr.InterpolationMode = [Windows.Graphics.Imaging.BitmapInterpolationMode]::Fant
    Wait-Op ($dec.GetSoftwareBitmapAsync([Windows.Graphics.Imaging.BitmapPixelFormat]::Bgra8, [Windows.Graphics.Imaging.BitmapAlphaMode]::Premultiplied,
      $tr, [Windows.Graphics.Imaging.ExifOrientationMode]::RespectExifOrientation, [Windows.Graphics.Imaging.ColorManagementMode]::DoNotColorManage)) ([Windows.Graphics.Imaging.SoftwareBitmap])
  }
  function Read-Text($bmp) {
    $r = Wait-Op ($engine.RecognizeAsync($bmp)) ([Windows.Media.Ocr.OcrResult])
    ($r.Lines | ForEach-Object { $_.Text }) -join "`n"
  }

  $full = (Resolve-Path -LiteralPath $In).Path
  $file = Wait-Op ([Windows.Storage.StorageFile]::GetFileFromPathAsync($full)) ([Windows.Storage.StorageFile])
  $pages = @(); $count = 1
  if ([IO.Path]::GetExtension($full).ToLower() -eq '.pdf') {
    $pdf = Wait-Op ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($file)) ([Windows.Data.Pdf.PdfDocument])
    $count = [int]$pdf.PageCount
    for ($i = 0; $i -lt [Math]::Min($count, $MaxPages); $i++) {
      $sw = [Diagnostics.Stopwatch]::StartNew()
      $page = $pdf.GetPage([uint32]$i)
      $opt = New-Object Windows.Data.Pdf.PdfPageRenderOptions
      $w = $page.Size.Width * $Dpi / 96.0; $h = $page.Size.Height * $Dpi / 96.0
      $k = [Math]::Min(1.0, $MaxEdge / [Math]::Max($w, $h))
      $opt.DestinationWidth = [uint32]($w * $k); $opt.DestinationHeight = [uint32]($h * $k)
      $ms = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
      Wait-Action ($page.RenderToStreamAsync($ms, $opt))
      $text = Read-Text (Read-Bitmap $ms)
      $pages += [ordered]@{ n = $i + 1; text = $text; ms = $sw.ElapsedMilliseconds }
      $ms.Dispose(); $page.Dispose()
    }
  } else {
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $stream = Wait-Op ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
    $text = Read-Text (Read-Bitmap $stream)
    $pages += [ordered]@{ n = 1; text = $text; ms = $sw.ElapsedMilliseconds }
    $stream.Dispose()
  }
  Save-Json ([ordered]@{ lang = $engine.RecognizerLanguage.LanguageTag; page_count = $count; pages = $pages })
} catch {
  Save-Json ([ordered]@{ error = $_.Exception.Message })
}
