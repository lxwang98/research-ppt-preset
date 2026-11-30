# 「科研PPT制作」预设安装后的环境自检（可选，不阻止安装）
# 用法：pwsh -NoProfile -File install-extra.ps1
#
# 预设本身不依赖这些包就能加载；但真正生成 .pptx / 出图 / 渲染质检需要它们。

$ErrorActionPreference = "Continue"
Write-Host "== 科研PPT制作 环境自检 ==" -ForegroundColor Cyan

$py = (Get-Command python -ErrorAction SilentlyContinue)
if (-not $py) {
    Write-Host "[缺] 找不到 python。生成 pptx 与出图都需要 Python 3.10+。" -ForegroundColor Yellow
    exit 0
}
Write-Host "[ok] python: $((& python -c 'import sys;print(sys.version.split()[0], sys.executable)'))"

$mods = @("pptx", "matplotlib", "numpy", "PIL")
foreach ($m in $mods) {
    & python -c "import $m" 2>$null
    if ($LASTEXITCODE -eq 0) {
        $v = & python -c "import $m;print(getattr($m,'__version__',''))" 2>$null
        Write-Host "[ok] $m $v"
    } else {
        Write-Host "[缺] $m —— 运行: python -m pip install $m" -ForegroundColor Yellow
    }
}

# PowerPoint COM：渲染每页 PNG 用于视觉质检
$ppt = New-Object -ComObject PowerPoint.Application -ErrorAction SilentlyContinue
if ($ppt) {
    Write-Host "[ok] PowerPoint COM 可用：可导出每页 PNG/PDF"
    $ppt.Quit()
} else {
    Write-Host "[缺] 未检测到 PowerPoint。质检可退化为 soffice --convert-to pdf + pdftoppm（中文可能走样）。" -ForegroundColor Yellow
}

$soffice = @(
    "C:\Program Files\LibreOffice\program\soffice.exe",
    "C:\Program Files (x86)\LibreOffice\program\soffice.exe"
) | Where-Object { Test-Path $_ }
if ($soffice) { Write-Host "[ok] LibreOffice: $($soffice[0])" } else { Write-Host "[信息] 未安装 LibreOffice（可选）" }

Write-Host ""
Write-Host "自检完成。首次使用建议在 bundle 的 presets\research-ppt\assets\demo 下跑：" -ForegroundColor Cyan
Write-Host "  python build_demo.py"
Write-Host "  pwsh -File ..\..\skills\slide-visual-qa\scripts\render_pptx.ps1 -Pptx out\demo.pptx -OutDir out\render"
Write-Host "  python ..\..\skills\slide-visual-qa\scripts\deck_audit.py out\demo.pptx --expect 6"
