# Reduz uma imagem para leitura pelo agente (menos tokens): lado maior <= MaxEdge, JPEG qualidade 85.
# Uso: powershell -NoProfile -ExecutionPolicy Bypass -File resize_image.ps1 -In <arquivo> -Out <saida.jpg> [-MaxEdge 1568]
# Saída (stdout, JSON): {"width":..,"height":..,"out_width":..,"out_height":..,"bytes":..}
param([Parameter(Mandatory = $true)][string]$In, [Parameter(Mandatory = $true)][string]$Out, [int]$MaxEdge = 1568)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$img = [System.Drawing.Image]::FromFile($In)
try {
  $w = $img.Width; $h = $img.Height
  $scale = [Math]::Min(1.0, $MaxEdge / [double][Math]::Max($w, $h))
  $nw = [Math]::Max(1, [int][Math]::Round($w * $scale)); $nh = [Math]::Max(1, [int][Math]::Round($h * $scale))
  $bmp = New-Object System.Drawing.Bitmap $nw, $nh
  try {
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.Clear([System.Drawing.Color]::White)   # fundo branco para PNG com transparência
    $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $g.DrawImage($img, 0, 0, $nw, $nh)
    $g.Dispose()
    $codec = [System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' }
    $ep = New-Object System.Drawing.Imaging.EncoderParameters 1
    $ep.Param[0] = New-Object System.Drawing.Imaging.EncoderParameter ([System.Drawing.Imaging.Encoder]::Quality), 85L
    $bmp.Save($Out, $codec, $ep)
  } finally { $bmp.Dispose() }
  $size = (Get-Item -LiteralPath $Out).Length
  Write-Output ("{{""width"":{0},""height"":{1},""out_width"":{2},""out_height"":{3},""bytes"":{4}}}" -f $w, $h, $nw, $nh, $size)
} finally { $img.Dispose() }
