# 수집 -> 분석 한 번에 실행
param([int]$StartId = 293, [int]$Days = 30)
& (Join-Path $PSScriptRoot 'Collect-AndongApple.ps1') -StartId $StartId -Days $Days
if ($?) {
    & (Join-Path $PSScriptRoot 'Export-DashboardData.ps1')
    & (Join-Path $PSScriptRoot 'Analyze-AndongApple.ps1')
}
