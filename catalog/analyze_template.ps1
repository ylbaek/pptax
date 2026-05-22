param(
    [Parameter(Mandatory=$true)]
    [string]$TemplatePath,

    [Parameter(Mandatory=$true)]
    [string]$OutputPath,

    [string]$TemplateId = $null
)

# ============================================================
# 분석기: 사용자 템플릿을 분석하여 카테고리 후보 제안
# 출력: 사람이 검토할 review JSON 파일
# ============================================================

if (-not $TemplateId) {
    $TemplateId = [System.IO.Path]::GetFileNameWithoutExtension($TemplatePath) -replace '\s+', '_'
}

Write-Output "Analyzing template: $TemplatePath"
Write-Output "Template ID: $TemplateId"

# 1) PPTX 압축 해제
$tempDir = "$env:TEMP\analyze_$([guid]::NewGuid().ToString().Substring(0,8))"
New-Item -ItemType Directory -Path $tempDir -Force | Out-Null
$zipPath = Join-Path $tempDir "file.zip"
Copy-Item -LiteralPath $TemplatePath -Destination $zipPath -Force
Expand-Archive -LiteralPath $zipPath -DestinationPath "$tempDir\ext" -Force

$layoutDir = "$tempDir\ext\ppt\slideLayouts"
$layoutFiles = Get-ChildItem $layoutDir -Filter "slideLayout*.xml" |
    Sort-Object { [int]($_.BaseName -replace 'slideLayout','') }

Write-Output "Found $($layoutFiles.Count) layouts"

# 2) 11개 카테고리 정의 (category_rules.json과 동기화)
$validCategories = @("COVER", "LIST_2", "LIST_3", "LIST_4", "LIST_5",
                     "COMPARE_2", "COMPARE_3", "ROADMAP", "FLOW_CONNECT",
                     "TABLE_SIMPLE", "TABLE_DETAIL")

# 3) 이름 패턴 매칭 룰 (한국어 PPT 디자이너 관습)
function Score-ByName($name) {
    $scores = @{}
    $n = $name.ToLower()

    # 표지
    if ($name -match "표지" -or $n -match "cover|title slide") { $scores["COVER"] = 90 }

    # 로드맵
    if ($name -match "로드맵|roadmap|timeline|타임라인") { $scores["ROADMAP"] = 90 }

    # 연결유형
    if ($name -match "연결유형|연결|flow|diagram|다이어그램") { $scores["FLOW_CONNECT"] = 90 }

    # 비교유형 (2개 또는 3개는 placeholder로 추정)
    if ($name -match "비교유형|비교|compare|vs") {
        $scores["COMPARE_2"] = 80
        $scores["COMPARE_3"] = 60
    }

    # 표유형
    if ($name -match "표유형|table|표\s*$") {
        $scores["TABLE_SIMPLE"] = 70
        $scores["TABLE_DETAIL"] = 60
    }

    # 단(2단/3단/4단/5단~)
    if ($name -match "5단|5\s*단~|다단") { $scores["LIST_5"] = 85 }
    elseif ($name -match "4단") { $scores["LIST_4"] = 85 }
    elseif ($name -match "3단") { $scores["LIST_3"] = 85 }
    elseif ($name -match "2단") { $scores["LIST_2"] = 85 }

    return $scores
}

# 4) Placeholder hint 매칭 룰
function Get-Role($text) {
    $t = $text.Trim()
    if ($t -eq "TITLE") { return "title_main" }
    if ($t -match "^0[0-9]$" -or $t -eq "10") { return "step_number" }
    if ($t -match "비교\s*[ABCD]" -or $t -match "비교사항") { return "compare_label" }
    if ($t -match "내용을 입력") { return "body_content" }
    if ($t -match "주제를 입력") { return "title_section" }
    if ($t -eq "주제") { return "item_label" }
    if ($t -match "^[ABCD]$") { return "table_header" }
    if ($t -eq "O" -or $t -eq "X") { return "marker" }
    return "unknown"
}

function Score-ByPlaceholder($cnt, $total, $hasPic, $hasChart) {
    $scores = @{}

    if ($hasChart) { return $scores }  # CHART는 제외

    # COVER
    if ($total -le 4 -and $cnt.body_content -le 1 -and $cnt.step_number -eq 0 -and $cnt.compare_label -eq 0) {
        $scores["COVER"] = 60
    }

    # COMPARE_2 (명시적 라벨)
    if ($cnt.compare_label -ge 2) { $scores["COMPARE_2"] = 75 }

    # COMPARE_3
    if ($cnt.item_label -eq 3 -and $cnt.body_content -eq 3 -and $total -ge 7 -and $total -le 10) {
        $scores["COMPARE_3"] = 60
    }

    # ROADMAP
    if ($cnt.step_number -ge 3) { $scores["ROADMAP"] = 80 }

    # TABLE
    if ($total -le 8 -and $cnt.body_content -le 4 -and $cnt.step_number -eq 0 -and -not $hasPic) {
        if ($total -ge 2 -and $cnt.title_main -ge 1) { $scores["TABLE_SIMPLE"] = 50 }
    }
    if ($total -ge 9 -and $total -le 15 -and $cnt.table_header -ge 3) {
        $scores["TABLE_DETAIL"] = 65
    }

    # FLOW_CONNECT
    if ($cnt.body_content -ge 6 -and $total -ge 8 -and -not $hasPic) {
        $scores["FLOW_CONNECT"] = 50
    }

    # LIST_N
    $itemCount = $cnt.item_label
    if ($itemCount -eq 0) { $itemCount = $cnt.body_content }
    if ($itemCount -eq 2) { $scores["LIST_2"] = 45 }
    if ($itemCount -eq 3) { $scores["LIST_3"] = 45 }
    if ($itemCount -eq 4) { $scores["LIST_4"] = 45 }
    if ($itemCount -ge 5) { $scores["LIST_5"] = 40 }

    return $scores
}

# 5) 각 레이아웃 분석
$results = @()

foreach ($layoutFile in $layoutFiles) {
    $lid = [int]($layoutFile.BaseName -replace 'slideLayout','')
    $xml = [xml](Get-Content $layoutFile.FullName -Encoding UTF8)
    $name = $xml.sldLayout.cSld.name
    $sps = @($xml.sldLayout.cSld.spTree.sp | Where-Object { $_.nvSpPr.nvPr.ph -ne $null })

    # placeholder 역할 카운트
    $cnt = @{
        title_main = 0; title_section = 0; body_content = 0
        step_number = 0; item_label = 0; compare_label = 0
        table_header = 0; marker = 0; unknown = 0
    }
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

    # 점수 계산 (이름 + placeholder)
    $nameScores = Score-ByName $name
    $phScores = Score-ByPlaceholder $cnt $total $hasPic $hasChart

    # 합산
    $combined = @{}
    foreach ($k in $nameScores.Keys) { $combined[$k] = $nameScores[$k] }
    foreach ($k in $phScores.Keys) {
        if ($combined.ContainsKey($k)) {
            $combined[$k] = $combined[$k] + $phScores[$k]
        } else {
            $combined[$k] = $phScores[$k]
        }
    }

    # 상위 3개 후보
    $candidates = $combined.GetEnumerator() | Sort-Object Value -Descending | Select-Object -First 3
    $candidateList = @()
    foreach ($c in $candidates) {
        $reason = @()
        if ($nameScores.ContainsKey($c.Key)) { $reason += "이름매칭(+$($nameScores[$c.Key]))" }
        if ($phScores.ContainsKey($c.Key)) { $reason += "PH패턴(+$($phScores[$c.Key]))" }
        $candidateList += [PSCustomObject]@{
            category = $c.Key
            score = $c.Value
            reason = ($reason -join " ")
        }
    }

    # 기본 선택값: 최고점 후보
    $defaultCategory = $null
    $use = $true
    if ($candidateList.Count -gt 0) {
        $defaultCategory = $candidateList[0].category
    } else {
        $use = $false  # 후보 없음 → 제외 권장
    }

    # 차트/이미지 있는 레이아웃은 제외 (사용자 요청에 따라)
    if ($hasChart) { $use = $false; $defaultCategory = "EXCLUDED_CHART" }
    if ($hasPic) { $use = $false; $defaultCategory = "EXCLUDED_IMAGE" }

    # PH=0 (가이드/빈페이지)는 사용 불가
    if ($total -eq 0) { $use = $false; $defaultCategory = "EXCLUDED_NO_PLACEHOLDER" }

    # 가이드/메타 페이지로 보이는 이름은 자동 제외 제안
    if ($name -match "가이드|guide|폰트|컬러|아이콘|빈페이지|본문 내지|^00_|01_02|01_03|01_04|01_05|01_07|2_06|2_07") {
        $use = $false
        if ($defaultCategory -notmatch "^EXCLUDED_") { $defaultCategory = "EXCLUDED_GUIDE" }
    }

    # 사용자 결정으로 제외할 카테고리 (단일 메시지, 챕터, 인물 등)
    if ($name -match "텍스트 1단|^04_|파트|^03_|인물|^02_01|^02_02") {
        $use = $false
        if ($defaultCategory -notmatch "^EXCLUDED_") { $defaultCategory = "EXCLUDED_OUT_OF_SCOPE" }
    }

    # roles 요약
    $rolesActive = @{}
    foreach ($k in $cnt.Keys) { if ($cnt[$k] -gt 0) { $rolesActive[$k] = $cnt[$k] } }

    $results += [PSCustomObject]@{
        layout_id = $lid
        name = $name
        placeholder_count = $total
        has_pic = $hasPic
        has_chart = $hasChart
        roles = $rolesActive
        candidates = $candidateList
        category = $defaultCategory
        use = $use
    }
}

# 6) JSON 출력
$review = [PSCustomObject]@{
    template_id = $TemplateId
    template_path = $TemplatePath
    generated_at = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
    valid_categories = $validCategories
    instructions = @(
        "이 파일은 자동 분석 결과입니다. 검토 후 필요시 수정하세요.",
        "1. 'category' 필드: 카테고리 코드 (valid_categories 중 하나) 또는 'EXCLUDED_*' (제외)",
        "2. 'use' 필드: true (사용) / false (사용 안 함)",
        "3. 'candidates': 시스템이 제안한 상위 3개 후보 (점수 높은 순)",
        "4. 확정되면 이 파일이 그대로 빌드 엔진의 매핑 파일로 사용됩니다."
    )
    total_layouts = $results.Count
    layouts = $results
}

$json = $review | ConvertTo-Json -Depth 10
# UTF-8 BOM으로 저장
$utf8Bom = New-Object System.Text.UTF8Encoding $true
[System.IO.File]::WriteAllText($OutputPath, $json, $utf8Bom)

Write-Output ""
Write-Output "Review file generated: $OutputPath"
Write-Output ""

# 7) 요약 통계
$total = $results.Count
$useTrue = ($results | Where-Object { $_.use -eq $true }).Count
$excluded = ($results | Where-Object { $_.use -eq $false }).Count

Write-Output "==============================================="
Write-Output "  Summary"
Write-Output "==============================================="
Write-Output "  Total layouts: $total"
Write-Output "  Use=true (auto-mapped): $useTrue"
Write-Output "  Use=false (excluded): $excluded"
Write-Output ""

$byCategory = $results | Where-Object { $_.use -eq $true } | Group-Object category | Sort-Object Name
Write-Output "  By category:"
foreach ($g in $byCategory) {
    Write-Output ("    {0,-15} {1,3} layouts" -f $g.Name, $g.Count)
}

# 임시 폴더 정리
Remove-Item $tempDir -Recurse -Force
