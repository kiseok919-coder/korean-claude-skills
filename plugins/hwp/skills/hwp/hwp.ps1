param(
  [Parameter(Mandatory)][ValidateSet('text','hml','hwpx','hwp','png','pdf','fill','fields','compare')][string]$Action,
  # A file, or a folder: every .hwp/.hwpx/.hml in it is processed in one Hangul session.
  [Parameter(Mandatory)][string]$In,
  [string]$Out,
  [string]$Map,
  # compare: the result file to compare against -In (the original).
  [string]$With,
  # fill: also write a before/after comparison image.
  [switch]$Compare,
  [int]$Dpi = 100
)
# Hangul COM wrapper. All open/save happens in an ASCII temp dir: Hangul SaveAs hangs on Korean paths.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$fmtOf  = @{ '.hwp'='HWP'; '.hwpx'='HWPX'; '.hml'='HWPML2X' }
$suffix = @{ text='.txt'; hml='.hml'; hwpx='.hwpx'; hwp='.hwp'; png='_pages'; pdf='.pdf'
             fill='_filled.hwp'; fields='_fields.json'; compare='_compare.png' }

$In = (Resolve-Path -LiteralPath $In).Path
$isDir = Test-Path -LiteralPath $In -PathType Container
if ($isDir) {
  if ($Action -eq 'compare') { throw 'compare takes two files (-In original -With result), not a folder' }
  if ($Out) { throw '-Out cannot be used with a folder: outputs go beside each file' }
  $files = @(Get-ChildItem -LiteralPath $In -File | Where-Object { $fmtOf.ContainsKey($_.Extension.ToLower()) } | ForEach-Object FullName)
  if (-not $files) { throw "no .hwp/.hwpx/.hml files in: $In" }
} else {
  if (-not $fmtOf.ContainsKey([IO.Path]::GetExtension($In).ToLower())) { throw "unsupported input: $In" }
  $files = @($In)
}
if ($Action -eq 'compare') {
  if (-not $With) { throw 'compare needs -With <result file>' }
  $With = (Resolve-Path -LiteralPath $With).Path
}
if ($Action -eq 'fill') {
  if (-not $Map) { throw 'fill needs -Map json' }
  $m = Get-Content -LiteralPath $Map -Raw -Encoding UTF8 | ConvertFrom-Json
}
# Comparison images are wide (two pages side by side), so default to a lower resolution.
$cmpDpi = if ($PSBoundParameters.ContainsKey('Dpi')) { $Dpi } else { 60 }

function Get-OutPath([string]$file) {
  if ($Out) { return $Out }
  $base = if ($Action -eq 'compare') { $With } else { $file }
  [IO.Path]::Combine([IO.Path]::GetDirectoryName($base), [IO.Path]::GetFileNameWithoutExtension($base) + $suffix[$Action])
}
function New-TmpName([string]$prefix, [string]$ext) { Join-Path $tmp ($prefix + [guid]::NewGuid().ToString('N').Substring(0,6) + $ext) }

function Open-Doc([string]$path) {
  $null = $h.Clear(1)
  $ext = [IO.Path]::GetExtension($path).ToLower()
  $src = New-TmpName 'in' $ext
  Copy-Item -LiteralPath $path $src
  if (-not $h.Open($src, $fmtOf[$ext], 'forceopen:true')) { throw "Hangul could not open: $path" }
  $h.PageCount
}
function Save-Doc([string]$outPath, [string]$fmt) {
  $dst = New-TmpName 'out' ([IO.Path]::GetExtension($outPath))
  if (-not $h.SaveAs($dst, $fmt, '')) { return $false }
  Copy-Item -LiteralPath $dst -Destination $outPath -Force
  $true
}
function Save-Pdf([string]$outPath) {
  $dst = New-TmpName 'out' '.pdf'
  $ok = $false
  try { $ok = $h.SaveAs($dst, 'PDF', '') } catch {}
  if (-not ($ok -and (Test-Path $dst))) {
    $ps = $h.HParameterSet.HFileOpenSave
    $null = $h.HAction.GetDefault('FileSaveAsPdf', $ps.HSet)
    $ps.filename = $dst; $ps.Format = 'PDF'
    $ok = $h.HAction.Execute('FileSaveAsPdf', $ps.HSet)
  }
  if (-not ($ok -and (Test-Path $dst))) { throw 'PDF save failed (both SaveAs PDF and FileSaveAsPdf)' }
  Copy-Item -LiteralPath $dst -Destination $outPath -Force
}
# Renders every page of the open document; returns the PNG paths (in the temp dir).
function Get-PageImages([int]$dpi) {
  $list = New-Object System.Collections.ArrayList
  for ($i = 0; $i -lt $h.PageCount; $i++) {
    $bp = New-TmpName 'r' '.bmp'
    $null = $h.CreatePageImage($bp, $i, $dpi, 24, 'bmp')
    $pp = [IO.Path]::ChangeExtension($bp, '.png')
    $b = [Drawing.Image]::FromFile($bp); $b.Save($pp, [Drawing.Imaging.ImageFormat]::Png); $b.Dispose()
    $null = $list.Add($pp)
  }
  ,$list.ToArray()
}

# True when two page images differ by more than a few pixels (compared on small thumbnails).
function Test-PageChanged($a, $b) {
  $tw = 120; $th = 170
  $ta = New-Object Drawing.Bitmap $a, $tw, $th
  $tb = New-Object Drawing.Bitmap $b, $tw, $th
  $diff = 0
  for ($y = 0; $y -lt $th; $y += 2) { for ($x = 0; $x -lt $tw; $x += 2) {
    $p = $ta.GetPixel($x, $y); $q = $tb.GetPixel($x, $y)
    if ([math]::Abs($p.R - $q.R) + [math]::Abs($p.G - $q.G) + [math]::Abs($p.B - $q.B) -gt 60) { $diff++ }
  } }
  $ta.Dispose(); $tb.Dispose()
  $diff -gt 3
}

# Side-by-side before/after sheet: one row per page, page-count banner on top, changed pages outlined.
function New-CompareSheet([string[]]$pagesA, [string[]]$pagesB, [string]$nameA, [string]$nameB, [string]$outPath) {
  $families = (New-Object Drawing.Text.InstalledFontCollection).Families | ForEach-Object Name
  $fontName = if ($families -contains 'Gmarket Sans TTF Medium') { 'Gmarket Sans TTF Medium' } else { 'Malgun Gothic' }
  $fBig = New-Object Drawing.Font $fontName, 22; $fMid = New-Object Drawing.Font $fontName, 14
  $imgA = @($pagesA | ForEach-Object { [Drawing.Image]::FromFile($_) })
  $imgB = @($pagesB | ForEach-Object { [Drawing.Image]::FromFile($_) })
  $all = $imgA + $imgB
  $pw = ($all | Measure-Object Width -Maximum).Maximum; $ph = ($all | Measure-Object Height -Maximum).Maximum
  $n = [math]::Max($imgA.Count, $imgB.Count)
  $gap = 28; $head = 120; $rowHead = 30
  $W = [int]($pw * 2 + $gap * 3); $H = [int]($head + $n * ($ph + $rowHead + $gap) + $gap)
  $sheet = New-Object Drawing.Bitmap $W, $H
  $g = [Drawing.Graphics]::FromImage($sheet)
  $g.Clear([Drawing.Color]::White); $g.TextRenderingHint = 'AntiAlias'; $g.InterpolationMode = 'HighQualityBicubic'

  $same = $imgA.Count -eq $imgB.Count
  $bannerColor = if ($same) { [Drawing.Color]::FromArgb(27,127,59) } else { [Drawing.Color]::FromArgb(200,30,30) }
  $bannerText = if ($same) { "쪽수 같음: $($imgA.Count)쪽" } else { "쪽수 바뀜: 원본 $($imgA.Count)쪽 → 결과 $($imgB.Count)쪽" }
  $g.FillRectangle((New-Object Drawing.SolidBrush $bannerColor), 0, 0, $W, 56)
  $g.DrawString($bannerText, $fBig, [Drawing.Brushes]::White, $gap, 12)
  $g.DrawString("원본: $nameA", $fMid, [Drawing.Brushes]::Black, $gap, 74)
  $g.DrawString("결과: $nameB", $fMid, [Drawing.Brushes]::Black, $gap * 2 + $pw, 74)

  $changed = New-Object System.Collections.ArrayList
  $orange = New-Object Drawing.Pen ([Drawing.Color]::FromArgb(240,120,0)), 6
  $grayPen = New-Object Drawing.Pen ([Drawing.Color]::FromArgb(200,200,200)), 1
  for ($i = 0; $i -lt $n; $i++) {
    $y = $head + $i * ($ph + $rowHead + $gap)
    $a = if ($i -lt $imgA.Count) { $imgA[$i] } else { $null }
    $b = if ($i -lt $imgB.Count) { $imgB[$i] } else { $null }
    $isChanged = -not ($a -and $b) -or (Test-PageChanged $a $b)
    $label = "p$($i + 1)"; if ($isChanged) { $label += "  바뀜"; $null = $changed.Add($i + 1) }
    $labelBrush = if ($isChanged) { New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(240,120,0)) } else { [Drawing.Brushes]::Gray }
    $g.DrawString($label, $fMid, $labelBrush, $gap, $y)
    $cols = @(@{ img = $a; x = $gap }, @{ img = $b; x = $gap * 2 + $pw })
    foreach ($c in $cols) {
      $py = $y + $rowHead
      if ($c.img) { $g.DrawImage($c.img, [int]$c.x, [int]$py, $c.img.Width, $c.img.Height); $g.DrawRectangle($grayPen, [int]$c.x, [int]$py, $c.img.Width, $c.img.Height) }
      else { $g.FillRectangle((New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(235,235,235))), [int]$c.x, [int]$py, $pw, $ph); $g.DrawString('없음', $fBig, [Drawing.Brushes]::Gray, $c.x + $pw / 2 - 30, $py + $ph / 2) }
      if ($isChanged) { $g.DrawRectangle($orange, [int]$c.x - 3, [int]$py - 3, $pw + 6, $ph + 6) }
    }
  }
  $g.Dispose(); $all | ForEach-Object { $_.Dispose() }
  $sheet.Save($outPath, [Drawing.Imaging.ImageFormat]::Png); $sheet.Dispose()
  "compare: pages $($imgA.Count) -> $($imgB.Count), changed pages: " + $(if ($changed.Count) { $changed -join ',' } else { 'none' })
  "compare saved: $outPath"
}

function Invoke-Fill {
  if ($m.text) { foreach ($p in @($m.text.PSObject.Properties)) {
    # AllReplace's return value is unreliable, so check that the text exists first.
    $null = $h.MovePos(2, 0, 0)
    $ps = $h.HParameterSet.HFindReplace
    $null = $h.HAction.GetDefault('RepeatFind', $ps.HSet)
    $ps.FindString = $p.Name; $ps.IgnoreMessage = 1; $ps.Direction = 0
    if (-not $h.HAction.Execute('RepeatFind', $ps.HSet)) { "text $($p.Name): NOT FOUND"; continue }
    $ps = $h.HParameterSet.HFindReplace
    $null = $h.HAction.GetDefault('AllReplace', $ps.HSet)
    $ps.FindString = $p.Name; $ps.ReplaceString = [string]$p.Value; $ps.IgnoreMessage = 1; $ps.Direction = 2; $ps.ReplaceMode = 1
    $null = $h.HAction.Execute('AllReplace', $ps.HSet)
    "text $($p.Name): replaced"
  } }
  if ($m.fields) { foreach ($p in @($m.fields.PSObject.Properties)) {
    if ($h.FieldExist($p.Name)) { $null = $h.PutFieldText($p.Name, [string]$p.Value); "field $($p.Name): filled" }
    else { "field $($p.Name): NOT FOUND" }
  } }
  if ($m.images) { foreach ($p in @($m.images.PSObject.Properties)) {
    $img = New-TmpName 'img_' ([IO.Path]::GetExtension($p.Value.path))
    Copy-Item -LiteralPath $p.Value.path $img
    $bmp = [Drawing.Image]::FromFile($img); $ratio = $bmp.Height / $bmp.Width; $bmp.Dispose()
    $w = if ($p.Value.width) { [double]$p.Value.width } else { 100 }
    $null = $h.MovePos(2, 0, 0)
    $ps = $h.HParameterSet.HFindReplace
    $null = $h.HAction.GetDefault('RepeatFind', $ps.HSet)
    $ps.FindString = $p.Name; $ps.IgnoreMessage = 1; $ps.Direction = 0
    if ($h.HAction.Execute('RepeatFind', $ps.HSet)) {
      $null = $h.HAction.Run('Delete')
      $null = $h.InsertPicture($img, $true, 1, $false, $false, 0, $w, [math]::Round($w * $ratio, 1))
      "image $($p.Name): inserted"
    } else { "image $($p.Name): NOT FOUND" }
  } }
  "pages after fill: $($h.PageCount)"
}

$tmp = Join-Path (Join-Path $env:PUBLIC 'hwptmp') ([guid]::NewGuid().ToString('N').Substring(0,8))
New-Item -ItemType Directory -Force $tmp | Out-Null

# Never close the user's own Hangul window: only Quit if COM started a new process.
$before = @(Get-Process Hwp -ErrorAction SilentlyContinue | ForEach-Object Id)
$h = New-Object -ComObject HWPFrame.HwpObject
$ownProc = @(Get-Process Hwp -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id }).Count -gt 0
$h.XHwpWindows.Item(0).Visible = $true  # hidden window makes SaveAs hang
$null = $h.SetMessageBoxMode(0x2FFF1)
"security module: " + $h.RegisterModule('FilePathCheckDLL', 'FilePathCheckerModuleExample')
$failed = 0
try {
  foreach ($f in $files) {
    $o = Get-OutPath $f
    if ($Action -ne 'png' -and (Test-Path -LiteralPath $o)) {
      if ($isDir) { "skip (output exists): $o"; continue }
      throw "output exists (make a new version name): $o"
    }
    "== $([IO.Path]::GetFileName($f))"
    try {
      "pages: $(Open-Doc $f)"
      switch ($Action) {
        'text' { [IO.File]::WriteAllText($o, $h.GetTextFile('UNICODE', ''), [Text.Encoding]::UTF8) }
        'png' {
          New-Item -ItemType Directory -Force $o | Out-Null
          $imgs = Get-PageImages $Dpi
          for ($i = 0; $i -lt $imgs.Count; $i++) { Copy-Item $imgs[$i] (Join-Path $o ('p{0:D2}.png' -f ($i + 1))) -Force }
        }
        'pdf' { Save-Pdf $o }
        'fields' {
          $names = @(([string]$h.GetFieldList(0, 0)).Split([char]2) | Where-Object { $_ } | Select-Object -Unique)
          $obj = [ordered]@{}
          foreach ($nm in $names) { $obj[$nm] = [string]$h.GetFieldText($nm) }
          "fields: $($names.Count)"
          foreach ($nm in $names) { "  $nm = $($obj[$nm])" }
          $json = (New-Object PSObject -Property @{ fields = $obj }) | ConvertTo-Json -Depth 4
          [IO.File]::WriteAllText($o, $json, (New-Object Text.UTF8Encoding $false))
        }
        'compare' {
          $ra = Get-PageImages $cmpDpi
          $null = Open-Doc $With
          $rb = Get-PageImages $cmpDpi
          New-CompareSheet $ra $rb ([IO.Path]::GetFileName($f)) ([IO.Path]::GetFileName($With)) $o
        }
        'fill' {
          Invoke-Fill
          if (-not (Save-Doc $o 'HWP')) { throw 'SaveAs failed' }
          if ($Compare) {
            $cmpOut = [IO.Path]::Combine([IO.Path]::GetDirectoryName($o), [IO.Path]::GetFileNameWithoutExtension($o) + '_compare.png')
            $null = Open-Doc $f;  $ra = Get-PageImages $cmpDpi
            $null = Open-Doc $o;  $rb = Get-PageImages $cmpDpi
            New-CompareSheet $ra $rb ([IO.Path]::GetFileName($f)) ([IO.Path]::GetFileName($o)) $cmpOut
          }
        }
        default {
          $fmtOut = @{ hml='HWPML2X'; hwpx='HWPX'; hwp='HWP' }[$Action]
          if (-not (Save-Doc $o $fmtOut)) { throw 'SaveAs failed' }
        }
      }
      "saved: $o"
    } catch {
      if (-not $isDir) { throw }
      $failed++; "FAILED: $f :: $($_.Exception.Message)"
    }
  }
  if ($isDir) { "done: $($files.Count) files, failed: $failed" }
} finally {
  $null = $h.Clear(1)
  if ($ownProc) { $h.Quit() }
  Remove-Item -Recurse -Force $tmp -ErrorAction SilentlyContinue
}
