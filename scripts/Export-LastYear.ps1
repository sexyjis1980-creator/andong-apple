<#
  작년 같은 시기 비교용 데이터(화면용 경량 파일) 만들기
  1) 작년 시세 수집(원본은 data\raw 에 둠 - .gitignore 대상, 재실행 시 캐시 사용)
     powershell -ExecutionPolicy Bypass -File scripts\Collect-AndongApple.ps1 -Board price_2025 -StartId 312 -Days 70 -OutName raw\andong_apple_lastyear_full.json -MaxConsecutiveMiss 25
     powershell -ExecutionPolicy Bypass -File scripts\Collect-AndongApple.ps1 -Board price_2026 -StartId 72  -Days 75 -OutName raw\andong_apple_lastyear_full.json -MaxConsecutiveMiss 25
  2) 이 스크립트 실행 -> data\andong_apple_lastyear.json
     powershell -ExecutionPolicy Bypass -File scripts\Export-LastYear.ps1

  형식: days[] = { d: 날짜, w: 요일, t: 총반입, b: {품종: 반입}, r: [[품종, 등급, 평균, 최고, 최저], ...] }
#>
param(
    [string]$In = 'raw\andong_apple_lastyear_full.json',
    [string]$Out = 'andong_apple_lastyear.json'
)
$ErrorActionPreference = 'Stop'
$dataDir = Join-Path (Split-Path -Parent $PSScriptRoot) 'data'
$utf8 = New-Object System.Text.UTF8Encoding($false)
$src = [IO.File]::ReadAllText((Join-Path $dataDir $In), $utf8) | ConvertFrom-Json

# 시세표 오타·표기 차이 통일
$alias = @{ '미안마' = '미얀마'; '챔피온부사' = '챔피언부사' }
function Get-Name([string]$n) { if ($alias.ContainsKey($n)) { $alias[$n] } else { $n } }

$days = foreach ($d in ($src.days | Sort-Object date)) {
    $b = [ordered]@{}
    if ($d.boxes_by_table_variety) {
        foreach ($p in $d.boxes_by_table_variety.PSObject.Properties) {
            $k = Get-Name $p.Name
            if ($b.Contains($k)) { $b[$k] += [long]$p.Value } else { $b[$k] = [long]$p.Value }
        }
    }
    $rows = @(foreach ($r in $d.rows) {
        if ($null -eq $r.avg) { continue }
        , @((Get-Name $r.variety), $r.grade, $r.avg, $r.max, $r.min)
    })
    [ordered]@{ d = $d.date; w = $d.weekday; t = $d.total_boxes; b = $b; r = $rows }
}
$doc = [ordered]@{
    source = 'https://www.andongff.com (price_2025, price_2026 일일시세표)'
    note   = '작년 같은 시기 비교용. 단위 원/상자(20kg P박스), 상자'
    days   = @($days)
}
$path = Join-Path $dataDir $Out
[IO.File]::WriteAllText($path, ($doc | ConvertTo-Json -Depth 6 -Compress), $utf8)
Write-Host ("저장: {0} ({1}일, {2:N0} bytes)" -f $path, @($days).Count, (Get-Item $path).Length) -ForegroundColor Cyan
