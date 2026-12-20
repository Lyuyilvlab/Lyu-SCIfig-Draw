<#
PowerPoint 小工具（Windows COM，操作当前打开的演示文稿）。补齐绘图插件没有的三件事。

  设置幻灯片尺寸（单位 pt，来自 ref_probe.py 的 suggested_slide_pt）：
    powershell -ExecutionPolicy Bypass -File ppt_helper.ps1 -Action set-size -Width 960 -Height 540

  放描图底图：把参考图铺满第 N 页、冲蚀变浅、置于最底层，命名为 __TRACE__：
    powershell -ExecutionPolicy Bypass -File ppt_helper.ps1 -Action trace-on -Image "D:\ref.png" [-SlideIndex 1]

  去掉描图底图（导出 PNG 比对、导出 SVG、保存成品前必须执行）：
    powershell -ExecutionPolicy Bypass -File ppt_helper.ps1 -Action trace-off [-SlideIndex 1]

  检查有没有会变成位图的效果（阴影、发光、柔化边缘、渐变、图片）：
    powershell -ExecutionPolicy Bypass -File ppt_helper.ps1 -Action lint [-SlideIndex 1]
#>
param(
  [Parameter(Mandatory = $true)][ValidateSet("set-size", "trace-on", "trace-off", "lint")][string]$Action,
  [double]$Width, [double]$Height,
  [string]$Image, [int]$SlideIndex = 1
)
$ErrorActionPreference = "Stop"
$app = [Runtime.InteropServices.Marshal]::GetActiveObject("PowerPoint.Application")
$pres = $app.ActivePresentation
$slide = $pres.Slides.Item($SlideIndex)
$TRACE = "__TRACE__"

switch ($Action) {
  "set-size" {
    if (-not $Width -or -not $Height) { throw "需要 -Width 和 -Height（pt）" }
    $pres.PageSetup.SlideWidth = $Width
    $pres.PageSetup.SlideHeight = $Height
    Write-Output ("slide_size_pt={0}x{1}" -f $pres.PageSetup.SlideWidth, $pres.PageSetup.SlideHeight)
  }
  "trace-on" {
    if (-not (Test-Path $Image)) { throw "找不到参考图 $Image" }
    foreach ($s in @($slide.Shapes)) { if ($s.Name -eq $TRACE) { $s.Delete() } }
    $w = $pres.PageSetup.SlideWidth; $h = $pres.PageSetup.SlideHeight
    $pic = $slide.Shapes.AddPicture((Resolve-Path $Image).Path, 0, -1, 0, 0, $w, $h)
    $pic.Name = $TRACE
    $pic.LockAspectRatio = 0
    $pic.Width = $w; $pic.Height = $h; $pic.Left = 0; $pic.Top = 0
    # 用"冲蚀"效果让底图变浅（msoPictureWatermark = 4）
    try { $pic.PictureFormat.ColorType = 4 } catch {}
    $pic.ZOrder(1)   # msoSendToBack
    try { $pic.Locked = -1 } catch {}
    Write-Output "trace_layer=on name=$TRACE size=${w}x${h}"
  }
  "trace-off" {
    $n = 0
    foreach ($s in @($slide.Shapes)) { if ($s.Name -eq $TRACE) { try { $s.Locked = 0 } catch {}; $s.Delete(); $n++ } }
    Write-Output "trace_layer=off removed=$n"
  }
  "lint" {
    $issues = @()
    foreach ($s in @($slide.Shapes)) {
      $name = $s.Name
      if ($name -eq $TRACE) { $issues += "$name : 描图底图还在，导出前请 trace-off"; continue }
      if ($s.Type -eq 13) { $issues += "$name : 图片对象，SVG 里会是位图" }
      try { if ($s.Shadow.Visible -eq -1) { $issues += "$name : 有阴影" } } catch {}
      try { if ($s.Glow.Radius -gt 0) { $issues += "$name : 有发光" } } catch {}
      try { if ($s.SoftEdge.Type -gt 0) { $issues += "$name : 有柔化边缘" } } catch {}
      try { if ($s.Fill.Visible -eq -1 -and $s.Fill.Type -eq 3) { $issues += "$name : 渐变填充" } } catch {}
      try { if ($s.ThreeD.Visible -eq -1) { $issues += "$name : 有三维效果" } } catch {}
    }
    if ($issues.Count -eq 0) { Write-Output "lint=OK shapes=$($slide.Shapes.Count)" } else { $issues | ForEach-Object { Write-Output $_ }; exit 1 }
  }
}
