<#
  안동 일일시세표 사과 시세 수집기
  - wr_id 를 StartId 부터 1씩 줄여가며 게시글을 조회
  - 휴장/공지 등 일일시세표가 아닌 글, 삭제된 글은 건너뜀
  - 원본 HTML 은 data\raw\<게시판>\wr_<id>.html 에 캐시 (-Refresh 로 재다운로드, 실제 게시글만 캐시)
  - 결과는 data\andong_apple_history.json 에 날짜순으로 누적(같은 날짜는 wr_id 가 큰 정정본으로 갱신)
  - 새 날짜가 추가되거나 정정본으로 바뀐 경우에만 JSON 을 다시 씀(-Force 로 강제 저장)
    -> 실행 후 $global:AndongCollectChanged / $global:AndongCollectNewDates 로 결과 확인 가능

  사용 예)
    powershell -ExecutionPolicy Bypass -File scripts\Collect-AndongApple.ps1                       # 백필
    powershell -ExecutionPolicy Bypass -File scripts\Collect-AndongApple.ps1 -StartId 300 -Days 35
    powershell -ExecutionPolicy Bypass -File scripts\Collect-AndongApple.ps1 -StartId 300 -Days 10 -StopAtKnown   # 증분
#>
param(
    [int]$StartId = 293,
    [ValidateRange(1, 200)][int]$Days = 30,      # 수집할 시세일 수(요구: 20~35)
    [int]$MaxConsecutiveMiss = 15,               # 연속으로 시세글이 아니면 중단
    [int]$DelayMs = 600,
    [string]$Board = 'price_2026',
    [string]$OutName = 'andong_apple_history.json',   # 작년 비교용: andong_apple_lastyear.json
    [switch]$Refresh,
    [switch]$StopAtKnown,                        # 이미 저장된 시세글(같은 날짜·같은/이전 wr_id)을 만나면 중단
    [switch]$Force
)
$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$root = Split-Path -Parent $PSScriptRoot
Import-Module (Join-Path $PSScriptRoot 'AndongParser.psm1') -Force

$dataDir = Join-Path $root 'data'
$rawDir = Join-Path (Join-Path $dataDir 'raw') $Board
New-Item -ItemType Directory -Force $rawDir | Out-Null
$global:AndongCollectChanged = $false
$global:AndongCollectNewDates = @()
$outFile = Join-Path $dataDir $OutName
$utf8 = New-Object System.Text.UTF8Encoding($false)

# 품종명 통일: 시세표가 같은 품종을 날마다 다르게 적는 경우가 있어(예: '케이원(K1)' / '케이원') 괄호·공백을 뺀 이름으로 저장
function Get-CanonVariety([string]$n) { if (-not $n) { return $n }; return ($n -replace '\(.*?\)', '' -replace '\s', '') }
function Get-CanonMap($obj) {
    # 품종명을 키로 쓰는 객체(boxes_by_table_variety, rows_by_variety)의 키를 통일하고 같은 품종 값은 합산
    $m = [ordered]@{}; $changed = $false
    if ($null -eq $obj) { return @{ map = $obj; changed = $false } }
    $pairs = if ($obj -is [System.Collections.IDictionary]) { $obj.GetEnumerator() | ForEach-Object { @($_.Key, $_.Value) } } else { $obj.PSObject.Properties | ForEach-Object { @($_.Name, $_.Value) } }
    for ($i = 0; $i -lt $pairs.Count; $i += 2) {
        $k = Get-CanonVariety $pairs[$i]; $v = $pairs[$i + 1]
        if ($k -ne $pairs[$i]) { $changed = $true }
        if ($m.Contains($k)) { $m[$k] = $m[$k] + $v; $changed = $true } else { $m[$k] = $v }
    }
    return @{ map = $m; changed = $changed }
}

function Get-PostHtml([int]$id) {
    $cache = Join-Path $rawDir "wr_$id.html"
    if ((Test-Path $cache) -and -not $Refresh) { return [IO.File]::ReadAllText($cache, $utf8) }
    $url = "https://www.andongff.com/bbs/board.php?bo_table=$Board&wr_id=$id"
    try {
        $r = Invoke-WebRequest -UseBasicParsing -Uri $url -UserAgent 'Mozilla/5.0 (price-history collector)' -TimeoutSec 30
    } catch {
        Write-Warning "wr_id=$id 요청 실패: $($_.Exception.Message)"; return $null
    } finally { Start-Sleep -Milliseconds $DelayMs }
    $html = $utf8.GetString($r.RawContentStream.ToArray())
    # 아직 올라오지 않은/삭제된 글(alert 페이지)은 캐시하지 않음 -> 다음 실행 때 다시 조회
    if ($html.Contains('id="bo_v_con"')) { [IO.File]::WriteAllText($cache, $html, $utf8) }
    return $html
}

function ConvertFrom-PricePost([int]$id, [string]$html) {
    $titleM = [regex]::Match($html, '(?s)<span class="bo_v_tit">(.*?)</span>')
    $title = if ($titleM.Success) { ConvertFrom-HtmlText $titleM.Groups[1].Value } else { '' }
    # 게시 시각(KST): <strong class="if_date">... 26-12-11 10:06</strong>
    $pm = [regex]::Match($html, '(?s)class="if_date".*?(\d{2})-(\d{2})-(\d{2})\s+(\d{2}):(\d{2})')
    $postedAt = if ($pm.Success) { '20{0}-{1}-{2}T{3}:{4}:00+09:00' -f $pm.Groups[1].Value, $pm.Groups[2].Value, $pm.Groups[3].Value, $pm.Groups[4].Value, $pm.Groups[5].Value } else { $null }
    $s = $html.IndexOf('id="bo_v_con"')
    if ($s -lt 0) { return @{ skip = "본문 없음(삭제/미존재)"; title = $title } }
    $e = $html.IndexOf('</section>', $s); if ($e -lt 0) { $e = $html.Length }
    $con = $html.Substring($s, $e - $s)
    $tableM = [regex]::Match($con, '(?is)<table\b.*?</table>')
    if (-not $tableM.Success) { return @{ skip = "시세표 없음"; title = $title } }

    $grid = ConvertTo-TableGrid $tableM.Value
    $flat = ($grid | ForEach-Object { $_ -join ' ' }) -join ' '
    if (($flat -replace '\s', '') -notmatch '일일시세표') { return @{ skip = "일일시세표 아님"; title = $title } }

    # 날짜: 제목 -> 표 안의 날짜 순으로 시도
    $dm = [regex]::Match("$title $flat", '(20\d\d)\s*년\s*(\d{1,2})\s*월\s*(\d{1,2})\s*일')
    if (-not $dm.Success) { return @{ skip = "날짜 없음"; title = $title } }
    $date = '{0}-{1:D2}-{2:D2}' -f [int]$dm.Groups[1].Value, [int]$dm.Groups[2].Value, [int]$dm.Groups[3].Value

    # 헤더 행으로 열 위치를 찾음(열 순서가 바뀌어도 대응)
    $hIdx = -1
    for ($i = 0; $i -lt $grid.Count; $i++) { if ((($grid[$i] -join '|') -replace '\s', '') -match '최고가') { $hIdx = $i; break } }
    if ($hIdx -lt 0) { return @{ skip = "헤더 없음"; title = $title } }
    $col = @{}
    $hdr = $grid[$hIdx] | ForEach-Object { $_ -replace '\s', '' }
    for ($c = 0; $c -lt $hdr.Count; $c++) {
        switch -regex ($hdr[$c]) {
            '^품목' { if (-not $col.ContainsKey('item')) { $col.item = $c } }
            '^품종' { if (-not $col.ContainsKey('variety')) { $col.variety = $c } }
            '^(중량|단위)' { if (-not $col.ContainsKey('spec')) { $col.spec = $c } }
            '^등급' { if (-not $col.ContainsKey('grade')) { $col.grade = $c } }
            '^과중' { if (-not $col.ContainsKey('weight')) { $col.weight = $c } }
            '^최고가' { $col.max = $c }
            '^최저가' { $col.min = $c }
            '^평균' { $col.avg = $c }
            '^등락' { $col.trend = $c }
        }
    }
    foreach ($k in 'item', 'variety', 'grade', 'max', 'min', 'avg') {
        if (-not $col.ContainsKey($k)) { return @{ skip = "필수 열 누락: $k"; title = $title } }
    }

    $rows = New-Object System.Collections.ArrayList
    $issues = New-Object System.Collections.ArrayList
    for ($i = $hIdx + 1; $i -lt $grid.Count; $i++) {
        $g = $grid[$i]
        if ($g.Count -le $col.avg) { continue }
        if (($g[$col.item] -replace '\s', '') -ne '사과') { continue }
        if ((($g -join '') -replace '\s', '') -match '최고가|품종') { continue }   # 2단 헤더 행
        $get = { param($k) if ($col.ContainsKey($k) -and $g.Count -gt $col[$k]) { $g[$col[$k]] } else { '' } }
        $grade = & $get 'grade'; $wt = & $get 'weight'
        $wg = $null; if ($wt -match '(\d+)\s*g') { $wg = [int]$Matches[1] }
        $row = [ordered]@{
            variety        = (& $get 'variety')
            spec           = (& $get 'spec')
            grade          = $grade
            fruit_weight_g = $wg
            max            = ConvertTo-Number (& $get 'max')
            min            = ConvertTo-Number (& $get 'min')
            avg            = ConvertTo-Number (& $get 'avg')
            trend          = (& $get 'trend')
        }
        if (-not $row.variety -or -not $row.grade) { [void]$issues.Add("행$i 품종/등급 비어있음") }
        if ($null -eq $row.avg -or $null -eq $row.max -or $null -eq $row.min) { [void]$issues.Add("행$i $($row.variety) $grade 단가 누락") }
        elseif (-not ($row.min -le $row.avg -and $row.avg -le $row.max)) { [void]$issues.Add("행$i $($row.variety) $grade 최저<=평균<=최고 위배") }
        [void]$rows.Add($row)
    }
    if ($rows.Count -eq 0) { return @{ skip = "사과 행 없음"; title = $title } }

    # 품종 칸 보정: 시세표가 품종명을 그룹 둘째 행에 rowspan 으로 넣고 첫 행 품종 칸을 공백으로 두는 경우가 있음
    # (예: 12/15~17 엠부 3단) -> 다음 행 품종(없으면 이전 행)으로 채움
    for ($i = 0; $i -lt $rows.Count; $i++) {
        if ($rows[$i].variety) { continue }
        $fill = $null
        if ($i + 1 -lt $rows.Count -and $rows[$i + 1].variety) { $fill = $rows[$i + 1].variety }
        elseif ($i -gt 0 -and $rows[$i - 1].variety) { $fill = $rows[$i - 1].variety }
        if ($fill) {
            $rows[$i].variety = $fill
            $issues.Remove(@($issues | Where-Object { $_ -like '*품종/등급 비어있음' })[0])
        }
    }
    foreach ($r in $rows) { $r.variety = Get-CanonVariety $r.variety }

    # 반입 상자 수(본문 텍스트)
    $text = ConvertFrom-HtmlText ([regex]::Replace($con, '(?is)<table\b.*?</table>', ' '))
    $text = $text -replace '[​﻿]', ''
    $tot = [regex]::Match($text, '사과\s*반입량은?\s*([\d,]+)\s*상자')
    $total = if ($tot.Success) { ConvertTo-Number $tot.Groups[1].Value } else { $null }
    $vb = [ordered]@{}
    foreach ($m in [regex]::Matches($text, '[★☆\*]\s*([^\s:★☆※]+(?:\s[^\s:★☆※]+)?)\s*:\s*([\d,]+)\s*상자')) {
        $vb[$m.Groups[1].Value.Trim()] = ConvertTo-Number $m.Groups[2].Value
    }

    # 검증
    $sum = 0; foreach ($v in $vb.Values) { $sum += $v }
    $tableVarieties = @($rows | ForEach-Object { $_.variety } | Where-Object { $_ } | Select-Object -Unique)
    # 표의 품종명과 본문 품종명이 다를 수 있음(예: 표 '케이원(K1)' / 본문 '케이원') -> 괄호 제거 후 매칭
    $norm = { param($n) ($n -replace '\(.*?\)', '' -replace '\s', '') }
    $boxByVariety = [ordered]@{}
    foreach ($v in $tableVarieties) {
        if ($vb.Contains($v)) { $boxByVariety[$v] = $vb[$v]; continue }
        foreach ($k in $vb.Keys) { if ((& $norm $k) -eq (& $norm $v)) { $boxByVariety[$v] = $vb[$k]; break } }
    }
    $noBox = @($tableVarieties | Where-Object { -not $boxByVariety.Contains($_) })
    $rowCount = [ordered]@{}; foreach ($v in $tableVarieties) { $rowCount[$v] = @($rows | Where-Object { $_.variety -eq $v }).Count }
    if ($null -eq $total) { [void]$issues.Add('총 반입량 문구 없음') }
    elseif ($vb.Count -gt 0 -and $sum -ne $total) { [void]$issues.Add("품종별 합계 $sum ≠ 총 반입 $total") }
    if ($noBox.Count) { [void]$issues.Add("반입량 미기재 품종: $($noBox -join ',')") }

    $commentM = [regex]::Match($text, '※\s*금일\s*시세는(.*)$')
    return [ordered]@{
        date           = $date
        weekday        = ([datetime]$date).ToString('ddd', [Globalization.CultureInfo]'ko-KR')
        wr_id          = $id
        posted_at      = $postedAt
        url          = "https://www.andongff.com/bbs/board.php?bo_table=$Board&wr_id=$id"
        title          = $title
        total_boxes    = $total
        variety_boxes  = $vb              # 본문 표기 그대로(기타 포함)
        boxes_by_table_variety = $boxByVariety   # 표 품종명 기준 반입상자
        market_comment = if ($commentM.Success) { $commentM.Groups[1].Value.Trim() } else { $null }
        rows           = $rows
        validation     = [ordered]@{
            row_count         = $rows.Count
            rows_by_variety   = $rowCount
            variety_box_sum   = $sum
            box_sum_matches   = ($null -ne $total -and $sum -eq $total)
            varieties_no_box  = $noBox
            issues            = $issues
            ok                = ($issues.Count -eq 0)
        }
    }
}

# ---------- 기존 누적 데이터 로드 ----------
$byDate = @{}
if (Test-Path $outFile) {
    # 예전 버전이 빈 품종명("")을 키로 저장한 경우 PS 5.1 ConvertFrom-Json 이 실패하므로 먼저 치환
    $raw = [IO.File]::ReadAllText($outFile, $utf8) -replace '""\s*:', '"_blank":'
    $old = $raw | ConvertFrom-Json
    $dropped = @()
    foreach ($d in $old.days) {
        # 품종이 비어 있는 행이 있는 날은 버리고 다시 수집(파서 보정 적용)
        if (@($d.rows | Where-Object { -not $_.variety }).Count) { $dropped += $d.date; continue }
        # 예전에 저장된 품종명도 통일(케이원(K1) -> 케이원)
        $renamed = $false
        foreach ($r in $d.rows) { $c = Get-CanonVariety $r.variety; if ($c -ne $r.variety) { $r.variety = $c; $renamed = $true } }
        $bx = Get-CanonMap $d.boxes_by_table_variety
        if ($bx.changed) { $d.boxes_by_table_variety = $bx.map; $renamed = $true }
        if ($d.validation) {
            $rc = Get-CanonMap $d.validation.rows_by_variety
            if ($rc.changed) { $d.validation.rows_by_variety = $rc.map; $renamed = $true }
        }
        if ($renamed) { $global:AndongCollectChanged = $true }
        $byDate[$d.date] = $d
    }
    Write-Host "기존 누적 데이터 $($byDate.Count)일 로드"
    if ($dropped.Count) { Write-Host "품종 누락 행이 있는 날 재수집 예정: $($dropped -join ', ')" -ForegroundColor Yellow; $global:AndongCollectChanged = $true }
}

# ---------- 역순 수집 ----------
$collected = 0; $miss = 0; $id = $StartId
$log = New-Object System.Collections.ArrayList
$seen = @{}
while ($collected -lt $Days -and $id -gt 0 -and $miss -lt $MaxConsecutiveMiss) {
    $html = Get-PostHtml $id
    if ($null -eq $html) { $miss++; $id--; continue }
    $p = ConvertFrom-PricePost $id $html
    if ($p.Contains('skip')) {
        Write-Host ("wr_id={0,4}  건너뜀  [{1}] {2}" -f $id, $p.skip, $p.title) -ForegroundColor DarkGray
        $miss++
    } else {
        $miss = 0
        $known = $byDate[$p.date]
        if ($StopAtKnown -and $known -and -not $seen.ContainsKey($p.date) -and [int]$id -le [int]$known.wr_id) {
            Write-Host ("wr_id={0,4}  {1} 는 이미 저장됨(wr_id={2}) - 증분 수집 종료" -f $id, $p.date, $known.wr_id) -ForegroundColor DarkCyan
            break
        }
        if ($seen.ContainsKey($p.date)) {
            # 같은 날짜가 두 번 게시된 경우 wr_id 가 큰(나중에 올린 정정본) 글을 유지
            Write-Host ("wr_id={0,4}  {1} 중복 게시(wr_id={2} 정정본 유지) - 건너뜀" -f $id, $p.date, $seen[$p.date]) -ForegroundColor DarkYellow
        } else {
            $seen[$p.date] = $id
            if (-not $known) { $global:AndongCollectChanged = $true; $global:AndongCollectNewDates += $p.date }
            elseif ([int]$known.wr_id -ne $id) { $global:AndongCollectChanged = $true }
            $byDate[$p.date] = $p
            $collected++
            [void]$log.Add($p)
            Write-Host ("wr_id={0,4}  {1}({2})  사과 {3}행  반입 {4}상자  {5}" -f $id, $p.date, $p.weekday, $p.validation.row_count, $p.total_boxes, $(if ($p.validation.ok) { 'OK' } else { '검증경고' })) -ForegroundColor $(if ($p.validation.ok) { 'Green' } else { 'Yellow' })
        }
    }
    $id--
}
if ($miss -ge $MaxConsecutiveMiss) { Write-Warning "연속 $miss 건 시세글이 아니어서 중단 (마지막 wr_id=$($id+1))" }

# ---------- 저장 (날짜 오름차순) ----------
$dayList = @($byDate.Keys | Sort-Object | ForEach-Object { $byDate[$_] })
$doc = [ordered]@{
    source     = "https://www.andongff.com/bbs/board.php?bo_table=$Board"
    item       = '사과'
    unit       = '원/상자, 상자'
    updated_at = [DateTime]::UtcNow.AddHours(9).ToString('yyyy-MM-ddTHH:mm:ss') + '+09:00'   # KST (GitHub 러너는 UTC)
    day_count  = $dayList.Count
    days       = $dayList
}
if ($Force -and $collected -gt 0) { $global:AndongCollectChanged = $true }
if ($global:AndongCollectChanged -or -not (Test-Path $outFile)) {
    [IO.File]::WriteAllText($outFile, ($doc | ConvertTo-Json -Depth 12), $utf8)
    $global:AndongCollectChanged = $true
    Write-Host "저장: $outFile (신규 날짜: $(if ($global:AndongCollectNewDates.Count) { $global:AndongCollectNewDates -join ', ' } else { '없음, 정정본 갱신' }))" -ForegroundColor Cyan
} else {
    Write-Host "변경 없음 - JSON 을 다시 쓰지 않음" -ForegroundColor DarkCyan
}

# ---------- 검증 리포트 ----------
Write-Host ''
Write-Host "=== 수집 검증 결과 (이번 실행 $collected 일 / 누적 $($dayList.Count) 일) ===" -ForegroundColor Cyan
'{0,-11} {1,-3} {2,5} {3,6} {4,8} {5,8} {6,-6} {7}' -f '날짜', '요일', 'wr_id', '사과행', '총반입', '품종합', '일치', '품종별 행수 / 경고'
foreach ($d in ($log | Sort-Object { $_.date })) {
    $v = $d.validation
    $per = ($v.rows_by_variety.GetEnumerator() | ForEach-Object { "$($_.Key)$($_.Value)" }) -join ' '
    $warn = if ($v.issues.Count) { '  ! ' + ($v.issues -join '; ') } else { '' }
    '{0,-11} {1,-3} {2,5} {3,6} {4,8:N0} {5,8:N0} {6,-6} {7}{8}' -f $d.date, $d.weekday, $d.wr_id, $v.row_count, $d.total_boxes, $v.variety_box_sum, $(if ($v.box_sum_matches) { 'O' } else { 'X' }), $per, $warn
}
$bad = @($log | Where-Object { -not $_.validation.ok }).Count
Write-Host ("검증 통과 {0}일 / 경고 {1}일 -> {2}" -f ($log.Count - $bad), $bad, $outFile) -ForegroundColor Cyan
