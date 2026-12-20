<#
把当前 PowerPoint 演示文稿的一页导出为 SVG（Windows）。

用法：
  powershell -ExecutionPolicy Bypass -File export_svg.ps1 -OutPath "D:\figs\fig1.svg" [-SlideIndex 1]

顺序尝试三条路线，成功即停：
  1. PowerPoint 自带 SVG 导出（Microsoft 365 版 PowerPoint 支持；文字保留为可编辑 <text>）
  2. PowerPoint 先存 PDF 副本，再用 Inkscape 转 SVG（文字保留为 <text>，需要装 Inkscape 1.x）
  3. LibreOffice 直接把 PPTX 副本转 SVG（文字保留；由 LibreOffice 重新渲染，字体可能略有差异）
  4. PowerPoint 先存 PDF 副本，再用 pdftocairo 转 SVG（文字变成轮廓路径，仍是纯矢量）
不修改、不另存当前 PPT 本身（只用 SaveCopyAs 生成临时 PDF）。
#>
param(
  [Parameter(Mandatory = $true)][string]$OutPath,
  [int]$SlideIndex = 1
)
$ErrorActionPreference = "Stop"
$OutPath = [System.IO.Path]::GetFullPath($OutPath)
New-Item -ItemType Directory -Force -Path (Split-Path $OutPath) | Out-Null

function Test-Svg($p) { (Test-Path $p) -and ((Get-Item $p).Length -gt 200) -and ((Get-Content $p -TotalCount 5 -Raw) -match "<svg|<\?xml") }

$app = [Runtime.InteropServices.Marshal]::GetActiveObject("PowerPoint.Application")
$pres = $app.ActivePresentation
$slide = $pres.Slides.Item($SlideIndex)

# 路线 1
try {
  $slide.Export($OutPath, "SVG")
  if (Test-Svg $OutPath) { Write-Output "route=powerpoint-native-svg path=$OutPath"; exit 0 }
} catch { Write-Output "route1 failed: $($_.Exception.Message)" }

# 路线 2/3 需要 PDF
$pdf = Join-Path $env:TEMP ("sci_fig_" + [guid]::NewGuid().ToString("N") + ".pdf")
$pres.SaveCopyAs($pdf, 32)   # 32 = ppSaveAsPDF
if (-not (Test-Path $pdf)) { throw "PDF 副本导出失败" }

$inkscape = (Get-Command inkscape -ErrorAction SilentlyContinue).Source
if (-not $inkscape) {
  foreach ($c in @("$env:ProgramFiles\Inkscape\bin\inkscape.exe", "${env:ProgramFiles(x86)}\Inkscape\bin\inkscape.exe")) { if (Test-Path $c) { $inkscape = $c; break } }
}
if ($inkscape) {
  & $inkscape "--pdf-page=$SlideIndex" "--export-type=svg" "--export-plain-svg" "--export-filename=$OutPath" $pdf 2>$null
  if (Test-Svg $OutPath) { Remove-Item $pdf; Write-Output "route=pdf-inkscape path=$OutPath"; exit 0 }
  Write-Output "route2 failed"
}

$soffice = (Get-Command soffice -ErrorAction SilentlyContinue).Source
if (-not $soffice) { $c = "$env:ProgramFiles\LibreOffice\program\soffice.exe"; if (Test-Path $c) { $soffice = $c } }
if ($soffice) {
  $tmpDir = Join-Path $env:TEMP ("sci_fig_lo_" + [guid]::NewGuid().ToString("N")); New-Item -ItemType Directory $tmpDir | Out-Null
  $one = Join-Path $tmpDir "slide.pptx"
  $pres.SaveCopyAs($one)
  $copy = $app.Presentations.Open($one, $false, $false, $false)
  for ($k = $copy.Slides.Count; $k -ge 1; $k--) { if ($k -ne $SlideIndex) { $copy.Slides.Item($k).Delete() } }
  $copy.Save(); $copy.Close()
  & $soffice --headless --convert-to svg --outdir $tmpDir $one | Out-Null
  $loSvg = Join-Path $tmpDir "slide.svg"
  if (Test-Svg $loSvg) { Move-Item -Force $loSvg $OutPath; Remove-Item $pdf; Write-Output "route=libreoffice-svg path=$OutPath"; exit 0 }
  Write-Output "route3 failed"
}

$pdftocairo = (Get-Command pdftocairo -ErrorAction SilentlyContinue).Source
if ($pdftocairo) {
  & $pdftocairo -svg -f $SlideIndex -l $SlideIndex $pdf $OutPath
  if (Test-Svg $OutPath) { Remove-Item $pdf; Write-Output "route=pdf-pdftocairo(text-outlined) path=$OutPath"; exit 0 }
}
Write-Output "all routes failed; PDF kept at $pdf. 请安装 Inkscape (https://inkscape.org) 后重试。"
exit 1
