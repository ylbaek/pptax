$pptPath = "c:\Users\ylbae\OneDrive\Desktop\PPT\ppt 템플릿_16_9_light_b2c.pptx"

$expectedMapping = @{}
$expectedMapping[5]  = "COVER"
15..19 | ForEach-Object { $expectedMapping[$_] = "ROADMAP" }
26..28 | ForEach-Object { $expectedMapping[$_] = "LIST_2" }
29..32 | ForEach-Object { $expectedMapping[$_] = "LIST_3" }
33..39 | ForEach-Object { $expectedMapping[$_] = "LIST_4" }
40..41 | ForEach-Object { $expectedMapping[$_] = "LIST_5" }
42..51 | ForEach-Object { $expectedMapping[$_] = "FLOW_CONNECT" }
52..54 | ForEach-Object { $expectedMapping[$_] = "COMPARE_2" }
55..56 | ForEach-Object { $expectedMapping[$_] = "COMPARE_3" }
57..62 | ForEach-Object { $expectedMapping[$_] = "TABLE_SIMPLE" }
63..65 | ForEach-Object { $expectedMapping[$_] = "TABLE_DETAIL" }

$tempDir = "$env:TEMP\b2c_v2"
if (-not (Test-Path "$tempDir\ext\ppt\slideLayouts")) {
    if (Test-Path $tempDir) { Remove-Item $tempDir -Recurse -Force }
    New-Item -ItemType Directory -Path $tempDir -Force | Out-Null
    $zipPath = Join-Path $tempDir "file.zip"
    Copy-Item -LiteralPath $pptPath -Destination $zipPath -Force
    Expand-Archive -LiteralPath $zipPath -DestinationPath "$tempDir\ext" -Force
}

function Get-Role($text) {
    $t = $text.Trim()
    if ($t -eq "TITLE") { return "title_main" }
    if ($t -match "^0[0-9]$" -or $t -match "^10$") { return "step_number" }
    if ($t -match "비교\s*[ABC]" -or $t -match "비교사항") { return "compare_label" }
    if ($t -match "내용을 입력") { return "body_content" }
    if ($t -match "주제를 입력") { return "title_section" }
    if ($t -eq "주제") { return "item_label" }
    if ($t -match "^[ABCD]$") { return "table_header" }
    if ($t -eq "O" -or $t -eq "X") { return "marker" }
    return "unknown"
}

function Predict-Category($lid) {
    $layoutFile = "$tempDir\ext\ppt\slideLayouts\slideLayout$lid.xml"
    $xml = [xml](Get-Content $layoutFile -Encoding UTF8)
    $name = $xml.sldLayout.cSld.name
    $sps = $xml.sldLayout.cSld.spTree.sp | Where-Object { $_.nvSpPr.nvPr.ph -ne $null }

    $cnt = @{ title_main=0; title_section=0; body_content=0; step_number=0; item_label=0; compare_label=0; table_header=0; marker=0; unknown=0 }
    $hasPic = $false
    $hasChart = $false

    foreach ($sp in $sps) {
        $type = $sp.nvSpPr.nvPr.ph.type
        if ($type -eq "pic") { $hasPic = $true }
        if ($type -eq "chart") { $hasChart = $true }
        $allText = @()
        foreach ($p in $sp.txBody.p) {
            foreach ($r in $p.r) { if ($r.t) { $allText += $r.t } }
        }
        $txt = ($allText -join " ").Trim()
        $role = Get-Role $txt
        $cnt[$role]++
    }

    $total = $sps.Count
    $predicted = "UNKNOWN"
    $score = 0

    # 우선순위 순으로 매칭
    if ($total -eq 1 -and $cnt.title_section -eq 1) {
        $predicted = "COVER"; $score = 90
    }
    elseif ($cnt.compare_label -ge 2) {
        $predicted = "COMPARE_2"; $score = 85
    }
    elseif ($cnt.step_number -ge 3) {
        $predicted = "ROADMAP"; $score = 95
    }
    elseif ($cnt.item_label -eq 3 -and $cnt.body_content -eq 3) {
        $predicted = "COMPARE_3"; $score = 70
    }
    elseif ($total -ge 10 -and $cnt.title_section -ge 4 -and $cnt.body_content -ge 4 -and $cnt.step_number -eq 0 -and -not $hasPic) {
        # ROADMAP freeform (L19) 또는 큰 LIST/FLOW
        if ($total -le 14) { $predicted = "ROADMAP"; $score = 50 }
    }

    if ($predicted -eq "UNKNOWN") {
        # TABLE_SIMPLE: 작고 단순
        if ($total -le 8 -and $cnt.title_main -ge 1 -and $cnt.body_content -le 3 -and $cnt.step_number -eq 0 -and $cnt.compare_label -eq 0 -and $cnt.item_label -eq 0 -and -not $hasPic) {
            if ($total -ge 2) { $predicted = "TABLE_SIMPLE"; $score = 60 }
        }
        # TABLE_DETAIL
        elseif ($total -ge 9 -and $total -le 15 -and $cnt.title_section -ge 3 -and $cnt.body_content -ge 4 -and $cnt.step_number -eq 0 -and $cnt.item_label -eq 0 -and -not $hasPic) {
            $predicted = "TABLE_DETAIL"; $score = 60
        }
    }

    if ($predicted -eq "UNKNOWN") {
        # FLOW_CONNECT: body 다수
        if ($cnt.body_content -ge 6 -and $cnt.step_number -le 2 -and $total -ge 8) {
            $predicted = "FLOW_CONNECT"; $score = 55
        }
        # LIST_N
        else {
            $itemCount = $cnt.item_label
            if ($itemCount -eq 0) { $itemCount = $cnt.body_content }
            if ($itemCount -eq 2) { $predicted = "LIST_2"; $score = 50 }
            elseif ($itemCount -eq 3) { $predicted = "LIST_3"; $score = 50 }
            elseif ($itemCount -eq 4) { $predicted = "LIST_4"; $score = 50 }
            elseif ($itemCount -ge 5) { $predicted = "LIST_5"; $score = 45 }
        }
    }

    $roleStr = ""
    foreach ($k in $cnt.Keys) {
        if ($cnt[$k] -gt 0) { $roleStr += "$($k):$($cnt[$k]) " }
    }

    return [PSCustomObject]@{
        LID = $lid
        Name = $name
        TotalPH = $total
        Predicted = $predicted
        Score = $score
        Roles = $roleStr.Trim()
    }
}

Write-Output "======================================================================"
Write-Output "  b2c_light 템플릿 자동 매핑 검증 (category_rules.json v1)"
Write-Output "======================================================================"
$correct = 0
$wrong = 0
$wrongList = @()

foreach ($lid in ($expectedMapping.Keys | Sort-Object)) {
    $result = Predict-Category $lid
    $expected = $expectedMapping[$lid]
    if ($result.Predicted -eq $expected) {
        $status = "OK  "
        $correct++
    } else {
        $status = "MISS"
        $wrong++
        $wrongList += "L$($result.LID) [$($result.Name)] expected=$expected got=$($result.Predicted) | $($result.Roles)"
    }
    $lidStr = "L$($result.LID)".PadRight(4)
    $nameStr = $result.Name.PadRight(22)
    $phStr = "PH=$($result.TotalPH)".PadRight(6)
    $expStr = $expected.PadRight(14)
    $predStr = $result.Predicted.PadRight(14)
    Write-Output "[$status] $lidStr $nameStr $phStr | expected=$expStr | got=$predStr (s:$($result.Score))"
}

Write-Output "----------------------------------------------------------------------"
$total = $correct + $wrong
$accuracy = [math]::Round(($correct / $total) * 100, 1)
Write-Output "  결과: OK=$correct / MISS=$wrong / 총=$total / 정확도=$accuracy%"
Write-Output "======================================================================"

if ($wrong -gt 0) {
    Write-Output ""
    Write-Output "MISS 상세:"
    $wrongList | ForEach-Object { Write-Output "  $_" }
}

# 임시 폴더 유지 (재실행 시 캐시 활용)
