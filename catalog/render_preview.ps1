param(
    [Parameter(Mandatory=$true)]
    [string]$PptPath,

    [Parameter(Mandatory=$true)]
    [string]$OutputDir,

    [Parameter(Mandatory=$false)]
    [int[]]$SlideIndexes = @(1),

    [int]$Width = 1920,
    [int]$Height = 1080
)

# PowerPoint COM 자동화로 슬라이드를 PNG로 export
# 사용: .\render_preview.ps1 -PptPath "..." -OutputDir "..." -SlideIndexes 1,4

if (-not (Test-Path $OutputDir)) {
    New-Item -ItemType Directory -Path $OutputDir -Force | Out-Null
}

$absPptPath = (Resolve-Path -LiteralPath $PptPath).Path
$absOutputDir = (Resolve-Path -LiteralPath $OutputDir).Path

Write-Output "Opening: $absPptPath"

$ppt = New-Object -ComObject PowerPoint.Application
try {
    # PowerPoint COM은 Window 표시 필요 (백그라운드 가능)
    # WithWindow=$false 로 백그라운드 실행
    $presentation = $ppt.Presentations.Open($absPptPath, $true, $false, $false)
    Write-Output "Total slides in deck: $($presentation.Slides.Count)"

    $exportedFiles = @()
    foreach ($idx in $SlideIndexes) {
        if ($idx -lt 1 -or $idx -gt $presentation.Slides.Count) {
            Write-Warning "Slide $idx out of range (1..$($presentation.Slides.Count)), skipping"
            continue
        }
        $slide = $presentation.Slides.Item($idx)
        $layoutName = $slide.CustomLayout.Name
        $outFile = Join-Path $absOutputDir "slide_$($idx.ToString().PadLeft(3, '0'))_$($layoutName -replace '[^\w가-힣]', '_').png"
        $slide.Export($outFile, "PNG", $Width, $Height)
        Write-Output "  Exported slide $idx [$layoutName] -> $outFile"
        $exportedFiles += $outFile
    }

    $presentation.Close()
    Write-Output ""
    Write-Output "Exported $($exportedFiles.Count) image(s):"
    $exportedFiles | ForEach-Object { Write-Output "  $_" }
}
finally {
    $ppt.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) | Out-Null
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}
