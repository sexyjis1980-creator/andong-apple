<#
  안동 사과 출하 신호 분석기 (data\andong_apple_history.json 기반)

  품종별로 계산:
   1) 직전 거래일 대비 평균단가 증감액·증감률 (두 날짜에 공통으로 있는 규격·등급만 비교)
   2) 기간 내 밴드 위치(%)
        - 평균단가 밴드 : (현재 평균단가 - 기간 최저 평균단가) / (기간 최고 - 기간 최저) * 100
        - 최고/최저가 밴드: (현재 평균단가 - 기간 최저가) / (기간 최고가 - 기간 최저가) * 100
   3) 최근 3일 반입량 대비 가격 탄력성 = Σ(ΔlnP·ΔlnQ)/Σ(ΔlnQ²), 최근 3번의 거래일 변화 기준
        P = 공통 등급 기하평균 비율로 연결한 품종 가격지수, Q = 품종 반입상자
   4) 등급 간 스프레드 : 대과(과중 300g 이상: 2~4단) 평균 / 소과(과중 220g 미만: 6~8단) 평균 - 1,
                         '상' 대비 '보통' 가격비
  점수화 후 출하 신호: 적기 / 관망 / 주의

  사용 예)  powershell -ExecutionPolicy Bypass -File scripts\Analyze-AndongApple.ps1 [-Variety 미얀마]
#>
param(
    [string]$Variety,                 # 특정 품종만
    [int]$MinDays = 5                 # 밴드·신호를 내기 위한 최소 거래일 수
)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$utf8 = New-Object System.Text.UTF8Encoding($false)
$inFile = Join-Path $root 'data\andong_apple_history.json'
$outFile = Join-Path $root 'data\andong_apple_signals.json'
if (-not (Test-Path $inFile)) { throw "누적 데이터가 없습니다. 먼저 Collect-AndongApple.ps1 을 실행하세요." }
$hist = [IO.File]::ReadAllText($inFile, $utf8) | ConvertFrom-Json
$days = @($hist.days | Sort-Object date)
$latestDate = $days[-1].date

function Get-Mean($xs) { $a = @($xs | Where-Object { $null -ne $_ }); if ($a.Count -eq 0) { return $null }; ($a | Measure-Object -Average).Average }
function Get-Median($xs) {
    $a = @($xs | Where-Object { $null -ne $_ } | Sort-Object); if ($a.Count -eq 0) { return $null }
    if ($a.Count % 2) { $a[[int][math]::Floor($a.Count / 2)] } else { ($a[$a.Count / 2 - 1] + $a[$a.Count / 2]) / 2 }
}
function Get-Prop($obj, $name) { $p = $obj.PSObject.Properties[$name]; if ($p) { $p.Value } else { $null } }
function Get-Fmt($v, $f = 'N0') { if ($null -eq $v) { '-' } else { $v.ToString($f) } }
function Get-Signed($v, $f = 'N0', $suffix = '') { if ($null -eq $v) { '-' } else { ('{0}{1}{2}' -f $(if ($v -gt 0) { '+' } else { '' }), $v.ToString($f), $suffix) } }

# 품종별 날짜 시계열 구성: series[variety] = list of @{date; boxes; grades = @{key -> row}; trend}
$series = [ordered]@{}
foreach ($d in $days) {
    $byV = @{}
    foreach ($r in $d.rows) {
        if ($null -eq $r.avg) { continue }
        if (-not $byV.ContainsKey($r.variety)) { $byV[$r.variety] = @{} }
        $byV[$r.variety]["$($r.spec)|$($r.grade)"] = $r
    }
    foreach ($v in $byV.Keys) {
        if (-not $series.Contains($v)) { $series[$v] = New-Object System.Collections.ArrayList }
        $first = @($byV[$v].Values)[0]
        [void]$series[$v].Add([pscustomobject]@{
            date = $d.date; boxes = (Get-Prop $d.boxes_by_table_variety $v); grades = $byV[$v]; trend = $first.trend
        })
    }
}

# 두 날짜 공통 등급 비교 -> 증감액(평균), 증감률(평균), 가격비(기하평균)
function Compare-Day($a, $b) {
    $amt = @(); $pct = @(); $lr = @()
    foreach ($k in $b.grades.Keys) {
        if (-not $a.grades.ContainsKey($k)) { continue }
        $pa = [double]$a.grades[$k].avg; $pb = [double]$b.grades[$k].avg
        if ($pa -le 0 -or $pb -le 0) { continue }
        $amt += ($pb - $pa); $pct += (($pb / $pa) - 1) * 100; $lr += [math]::Log($pb / $pa)
    }
    if ($lr.Count -eq 0) { return $null }
    [pscustomobject]@{ n = $lr.Count; amount = (Get-Mean $amt); pct = (Get-Mean $pct); logratio = (Get-Mean $lr) }
}

$results = New-Object System.Collections.ArrayList
$names = if ($Variety) { @($Variety) } else { @($series.Keys) }
foreach ($v in $names) {
    if (-not $series.Contains($v)) { Write-Warning "품종 '$v' 데이터 없음"; continue }
    $s = $series[$v]; $n = $s.Count
    $last = $s[$n - 1]
    $notes = New-Object System.Collections.ArrayList
    if ($last.date -ne $latestDate) { [void]$notes.Add("최신일($latestDate) 미거래, 마지막 거래 $($last.date)") }

    # 1) 직전 거래일 대비
    $chg = $null; $prevDate = $null
    if ($n -ge 2) { $chg = Compare-Day $s[$n - 2] $last; $prevDate = $s[$n - 2].date }

    # 가격지수(연쇄) 및 반입량 시계열
    $idx = @(100.0)
    for ($i = 1; $i -lt $n; $i++) {
        $c = Compare-Day $s[$i - 1] $s[$i]
        $idx += $(if ($c) { $idx[-1] * [math]::Exp($c.logratio) } else { $idx[-1] })
    }

    # 2) 밴드 위치 (등급별 계산 후 중앙값)
    $bandAvg = @(); $bandHL = @(); $gradeDetail = @()
    foreach ($k in $last.grades.Keys) {
        $obs = @($s | Where-Object { $_.grades.ContainsKey($k) } | ForEach-Object { $_.grades[$k] })
        $cur = [double]$last.grades[$k].avg
        $lo = ($obs | Measure-Object avg -Minimum).Minimum; $hi = ($obs | Measure-Object avg -Maximum).Maximum
        $lo2 = ($obs | Where-Object { $_.min } | Measure-Object min -Minimum).Minimum; $hi2 = ($obs | Measure-Object max -Maximum).Maximum
        $bA = if ($hi -gt $lo) { ($cur - $lo) / ($hi - $lo) * 100 } else { $null }
        $bH = if ($hi2 -gt $lo2) { ($cur - $lo2) / ($hi2 - $lo2) * 100 } else { $null }
        if ($obs.Count -ge $MinDays) { $bandAvg += $bA; $bandHL += $bH }
        $gradeDetail += [pscustomobject]@{ key = $k; grade = $last.grades[$k].grade; avg = $cur; obs = $obs.Count; period_avg_low = $lo; period_avg_high = $hi; band_avg_pct = $bA; period_min = $lo2; period_max = $hi2; band_hilo_pct = $bH }
    }
    $band = Get-Median $bandAvg; $bandHilo = Get-Median $bandHL

    # 3) 최근 3일 탄력성 (최근 4개 거래일 사이의 3번 변화)
    $elast = $null; $eUsed = 0
    if ($n -ge 2) {
        $num = 0.0; $den = 0.0
        for ($i = [math]::Max(1, $n - 3); $i -lt $n; $i++) {
            $q0 = $s[$i - 1].boxes; $q1 = $s[$i].boxes
            if (-not $q0 -or -not $q1) { continue }
            $dq = [math]::Log([double]$q1 / $q0); $dp = [math]::Log($idx[$i] / $idx[$i - 1])
            if ([math]::Abs($dq) -lt 0.02) { continue }   # 반입량 변화가 거의 없으면 제외
            $num += $dp * $dq; $den += $dq * $dq; $eUsed++
        }
        if ($den -gt 0) { $elast = $num / $den }
    }
    $boxesAll = @($s | Where-Object { $_.boxes } | ForEach-Object { [double]$_.boxes })
    $boxes3 = @($s | Select-Object -Last 3 | Where-Object { $_.boxes } | ForEach-Object { [double]$_.boxes })
    $volRatio = if ($boxesAll.Count -ge 3 -and $boxes3.Count) { (Get-Mean $boxes3) / (Get-Mean $boxesAll) } else { $null }

    # 4) 등급 스프레드
    $spreadOf = {
        param($day)
        $big = @(); $small = @(); $sang = $null; $bot = $null
        foreach ($r in $day.grades.Values) {
            if ($r.fruit_weight_g -ge 300) { $big += [double]$r.avg }
            elseif ($r.fruit_weight_g -and $r.fruit_weight_g -lt 220) { $small += [double]$r.avg }
            elseif ($r.grade -eq '상') { $sang = [double]$r.avg }
            elseif ($r.grade -eq '보통') { $bot = [double]$r.avg }
        }
        [pscustomobject]@{
            big_small_pct  = $(if ($big.Count -and $small.Count) { ((Get-Mean $big) / (Get-Mean $small) - 1) * 100 } else { $null })
            sang_botong_x  = $(if ($sang -and $bot) { $sang / $bot } else { $null })
        }
    }
    $spNow = & $spreadOf $last
    $spHist = @($s | ForEach-Object { (& $spreadOf $_).big_small_pct } | Where-Object { $null -ne $_ })
    $spMean = Get-Mean $spHist

    # ---- 신호 점수 ----
    $score = 0.0; $why = New-Object System.Collections.ArrayList
    if ($chg) {
        if ($chg.pct -ge 3) { $score += 1; [void]$why.Add('전일比 상승') } elseif ($chg.pct -le -3) { $score -= 1; [void]$why.Add('전일比 하락') }
    }
    if ($null -ne $band) {
        if ($band -ge 70) { $score += 1; [void]$why.Add('기간 상단') } elseif ($band -le 30) { $score -= 1; [void]$why.Add('기간 하단') }
    }
    if ($null -ne $volRatio) {
        if ($volRatio -ge 1.15 -and ($null -eq $elast -or $elast -lt -0.2)) { $score -= 1; [void]$why.Add('반입 증가 압력') }
        elseif ($volRatio -le 0.85) { $score += 0.5; [void]$why.Add('반입 감소') }
    }
    if ($null -ne $elast -and $elast -lt -0.8) { [void]$why.Add('물량 민감(탄력성 큼)') }
    if ($last.trend -match '강보합|오름|상승') { $score += 0.5 } elseif ($last.trend -match '약보합|내림|하락|약세') { $score -= 0.5 }
    $signal = if ($n -lt $MinDays) { '관망'; [void]$notes.Add("거래일 $n 일 < $MinDays 일: 데이터 부족") }
              elseif ($last.date -ne $latestDate -and $score -gt 0) { '관망' }
              elseif ($score -ge 1.5) { '적기' } elseif ($score -le -1) { '주의' } else { '관망' }
    if ($null -ne $spNow.big_small_pct -and $spMean) {
        if ($spNow.big_small_pct -gt $spMean * 1.1) { [void]$notes.Add('대과 프리미엄 확대 → 대과 선별 출하 유리') }
        elseif ($spNow.big_small_pct -lt $spMean * 0.9) { [void]$notes.Add('대·소과 격차 축소 → 소과 출하 상대 유리') }
    }

    [void]$results.Add([pscustomobject][ordered]@{
        variety = $v; days = $n; last_date = $last.date; prev_date = $prevDate; boxes = $last.boxes
        avg_change_amount = $(if ($chg) { [math]::Round($chg.amount) } else { $null })
        avg_change_pct = $(if ($chg) { [math]::Round($chg.pct, 2) } else { $null })
        compared_grades = $(if ($chg) { $chg.n } else { 0 })
        band_avg_pct = $(if ($null -ne $band) { [math]::Round($band, 1) } else { $null })
        band_hilo_pct = $(if ($null -ne $bandHilo) { [math]::Round($bandHilo, 1) } else { $null })
        price_index = [math]::Round($idx[-1], 1)
        elasticity_3d = $(if ($null -ne $elast) { [math]::Round($elast, 2) } else { $null }); elasticity_points = $eUsed
        volume_3d_vs_period = $(if ($volRatio) { [math]::Round($volRatio, 2) } else { $null })
        spread_big_small_pct = $(if ($null -ne $spNow.big_small_pct) { [math]::Round($spNow.big_small_pct, 1) } else { $null })
        spread_big_small_period_mean_pct = $(if ($spMean) { [math]::Round($spMean, 1) } else { $null })
        spread_sang_botong_x = $(if ($spNow.sang_botong_x) { [math]::Round($spNow.sang_botong_x, 2) } else { $null })
        site_trend = $last.trend; score = $score; signal = $signal
        reasons = @($why); notes = @($notes); grades = $gradeDetail
    })
}

# ---------- 출력 ----------
$first = $days[0].date
Write-Host "=== 안동 사과 출하 신호  (기간 $first ~ $latestDate, $($days.Count) 거래일) ===" -ForegroundColor Cyan
$tot = @($days | Select-Object -Last 4)
$tq = ($tot | ForEach-Object { '{0} {1:N0}' -f $_.date.Substring(5), $_.total_boxes }) -join ' → '
Write-Host "전체 반입상자(최근 4일): $tq"
Write-Host ''
'{0,-8} {1,-6} {2,10} {3,8} {4,7} {5,7} {6,7} {7,6} {8,8} {9,6} {10}' -f '품종', '최종일', '전일比(원)', '증감률', '밴드%', 'HL밴드', '탄력성', '물량比', '대소스프', '신호', '근거/메모'
foreach ($r in ($results | Sort-Object { - [double]$(if ($_.boxes) { $_.boxes } else { 0 }) })) {
    $color = switch ($r.signal) { '적기' { 'Green' } '주의' { 'Red' } default { 'Yellow' } }
    $memo = (@($r.reasons) + @($r.notes)) -join ', '
    Write-Host ('{0,-8} {1,-6} {2,10} {3,8} {4,7} {5,7} {6,7} {7,6} {8,8} ' -f $r.variety, $r.last_date.Substring(5), (Get-Signed $r.avg_change_amount), (Get-Signed $r.avg_change_pct 'N1' '%'), (Get-Fmt $r.band_avg_pct 'N0'), (Get-Fmt $r.band_hilo_pct 'N0'), (Get-Fmt $r.elasticity_3d 'N2'), (Get-Fmt $r.volume_3d_vs_period 'N2'), (Get-Signed $r.spread_big_small_pct 'N0' '%')) -NoNewline
    Write-Host ('{0,-4}' -f $r.signal) -ForegroundColor $color -NoNewline
    Write-Host "  $memo"
}
Write-Host ''
Write-Host '설명: 밴드%=기간 평균단가 범위 내 위치(등급 중앙값), HL밴드=기간 최저가~최고가 범위 내 위치, 탄력성=최근3일 ΔlnP/ΔlnQ(음수=물량↑ 가격↓),' -ForegroundColor DarkGray
Write-Host '      물량比=최근3거래일 반입/기간평균, 대소스프=대과(≥300g) 평균÷소과(<220g) 평균-1. 신호는 참고용이며 출하 결정은 현장 판단과 함께 하세요.' -ForegroundColor DarkGray

$doc = [ordered]@{ generated_at = (Get-Date).ToString('yyyy-MM-ddTHH:mm:ss'); period = @($first, $latestDate); trading_days = $days.Count; varieties = $results }
[IO.File]::WriteAllText($outFile, ($doc | ConvertTo-Json -Depth 8), $utf8)
Write-Host "상세 결과(등급별 밴드 포함): $outFile" -ForegroundColor Cyan
