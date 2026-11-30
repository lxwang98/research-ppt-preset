# render_pptx.ps1 — 用本机 PowerPoint（COM）把 .pptx 导出为逐页 PNG + PDF
#
# 用法：
#   pwsh -File render_pptx.ps1 -Pptx out\demo.pptx -OutDir out\render [-Width 1920]
#
# 输出：<OutDir>\slide-01.png … ；<OutDir>\deck.pdf
# 说明：不依赖 LibreOffice；PowerPoint 必须是已激活的桌面版。字体与母版按本机渲染，
#       所以"渲染出来什么样 = 现场放映什么样"，这是视觉 QA 的唯一可信口径。
param(
    [Parameter(Mandatory = $true)][string]$Pptx,
    [string]$OutDir = "",
    [int]$Width = 1920
)
$ErrorActionPreference = "Stop"
$Pptx = (Resolve-Path -LiteralPath $Pptx).Path
if ([string]::IsNullOrWhiteSpace($OutDir)) {
    $OutDir = Join-Path (Split-Path -Parent $Pptx) "render"
}
New-Item -ItemType Directory -Force -Path $OutDir | Out-Null
$OutDir = (Resolve-Path -LiteralPath $OutDir).Path

$app = $null
$pres = $null
try {
    $app = New-Object -ComObject PowerPoint.Application
    $app.DisplayAlerts = 0
    # Open(FileName, ReadOnly, Untitled, WithWindow)
    $pres = $app.Presentations.Open($Pptx, $true, $false, $false)
    $n = $pres.Slides.Count
    for ($i = 1; $i -le $n; $i++) {
        $file = Join-Path $OutDir ("slide-{0:d2}.png" -f $i)
        $slide = $pres.Slides.Item($i)
        $slide.Export($file, "PNG", $Width, [int]($Width * 9 / 16))
    }
    $pdf = Join-Path $OutDir "deck.pdf"
    if (Test-Path -LiteralPath $pdf) { Remove-Item -LiteralPath $pdf -Force }
    $pres.SaveAs($pdf, 32) | Out-Null      # ppSaveAsPDF = 32
    Write-Output "rendered $n slides -> $OutDir"
}
finally {
    if ($pres) { $pres.Close() | Out-Null; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($pres) }
    if ($app) { $app.Quit() | Out-Null; [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app) }
    [GC]::Collect()
}
