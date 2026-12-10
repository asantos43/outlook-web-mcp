param([string]$OutDir)
Add-Type -AssemblyName System.Drawing
function RoundRect($x, $y, $w, $h, $r) {
  $p = New-Object System.Drawing.Drawing2D.GraphicsPath
  $p.AddArc($x, $y, $r, $r, 180, 90); $p.AddArc($x + $w - $r, $y, $r, $r, 270, 90)
  $p.AddArc($x + $w - $r, $y + $h - $r, $r, $r, 0, 90); $p.AddArc($x, $y + $h - $r, $r, $r, 90, 90); $p.CloseFigure(); $p
}
function Draw([int]$size) {
  $S = 512
  $b = New-Object System.Drawing.Bitmap $S, $S
  $g = [System.Drawing.Graphics]::FromImage($b)
  $g.SmoothingMode = 'AntiAlias'; $g.Clear([System.Drawing.Color]::Transparent)
  $small = $size -le 16
  # fundo: azul com degradê
  $bg = RoundRect 8 8 496 496 120
  $br = New-Object System.Drawing.Drawing2D.LinearGradientBrush (New-Object System.Drawing.Point 0, 0), (New-Object System.Drawing.Point 512, 512), ([System.Drawing.Color]::FromArgb(255, 24, 128, 216)), ([System.Drawing.Color]::FromArgb(255, 10, 74, 150))
  $g.FillPath($br, $bg)
  # envelope
  $ex = 76; $ey = 120; $ew = 300; $eh = 210
  if ($small) { $ex = 70; $ey = 120; $ew = 372; $eh = 270 }
  $white = New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::White)
  $env = RoundRect $ex $ey $ew $eh 36
  $g.FillPath($white, $env)
  $pen = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(255, 16, 100, 190)), ($(if ($small) { 34 } else { 22 }))
  $pen.LineJoin = 'Round'; $pen.StartCap = 'Round'; $pen.EndCap = 'Round'
  $g.DrawLines($pen, [System.Drawing.Point[]]@((New-Object System.Drawing.Point ($ex + 34), ($ey + 40)), (New-Object System.Drawing.Point ($ex + $ew / 2), ($ey + $eh * 0.58)), (New-Object System.Drawing.Point ($ex + $ew - 34), ($ey + 40))))
  # conector (dois nós ligados) em laranja, canto inferior direito
  $orange = [System.Drawing.Color]::FromArgb(255, 255, 153, 0)
  $ob = New-Object System.Drawing.SolidBrush $orange
  if ($small) {
    $g.FillEllipse($ob, 330, 330, 160, 160)
    $g.FillEllipse((New-Object System.Drawing.SolidBrush ([System.Drawing.Color]::FromArgb(255, 10, 74, 150))), 380, 380, 60, 60)
  } else {
    $op = New-Object System.Drawing.Pen $orange, 30; $op.StartCap = 'Round'; $op.EndCap = 'Round'
    $ring = New-Object System.Drawing.Pen ([System.Drawing.Color]::FromArgb(255, 10, 74, 150)), 18
    $g.DrawLine($op, 300, 395, 420, 300)
    foreach ($c in @(@(300, 395, 54), @(420, 300, 54))) {
      $g.FillEllipse($ob, $c[0] - $c[2], $c[1] - $c[2], 2 * $c[2], 2 * $c[2])
      $g.DrawEllipse($ring, $c[0] - $c[2], $c[1] - $c[2], 2 * $c[2], 2 * $c[2])
      $g.FillEllipse($white, $c[0] - 20, $c[1] - 20, 40, 40)
    }
  }
  $g.Dispose()
  $o = New-Object System.Drawing.Bitmap $size, $size
  $g2 = [System.Drawing.Graphics]::FromImage($o)
  $g2.InterpolationMode = 'HighQualityBicubic'; $g2.SmoothingMode = 'AntiAlias'; $g2.PixelOffsetMode = 'HighQuality'
  $g2.DrawImage($b, 0, 0, $size, $size); $g2.Dispose()
  $o.Save((Join-Path $OutDir "icon-$size.png"), [System.Drawing.Imaging.ImageFormat]::Png)
}
foreach ($s in 16, 32, 48, 128) { Draw $s }
