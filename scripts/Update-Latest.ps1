<#
  일일 증분 업데이트 진입점 (GitHub Actions / 작업 스케줄러용)

  1) 한국시간 기준 연도의 시세 게시판(price_YYYY) 목록에서 가장 큰 wr_id 를 찾음
     - 새해 초 아직 게시판이 없으면 전년도 게시판으로 대체
  2) Collect-AndongApple.ps1 -StopAtKnown 으로 최신 글부터 내려가며 저장 안 된 날짜만 추가
     (며칠 실패했어도 다음 실행에서 MaxDays 범위 안이면 자동으로 따라잡음)
  3) 새 데이터가 있을 때만 대시보드 데이터(.js)와 분석 결과(signals.json) 갱신

  새 시세표가 없거나, 휴무일이거나, 사이트 접속이 일시적으로 안 되면 경고만 남기고 exit 0 으로 끝남.
  그 밖의 수집·파싱·데이터 오류는 exit 1 (GitHub Actions 실행이 실패로 표시되고 메일 알림이 감).
  (-FailOnError 를 주면 사이트 접속 실패도 exit 1)

  사용 예)  powershell -ExecutionPolicy Bypass -File scripts\Update-Latest.ps1 [-MaxDays 10]
#>
param(
    [ValidateRange(1, 60)][int]$MaxDays = 10,
    [string]$Board,                   # 지정하지 않으면 price_<KST 연도> 자동
    [switch]$FailOnError
)
$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$utf8 = New-Object System.Text.UTF8Encoding($false)

function Write-Summary([string]$text) {
    Write-Host $text
    if ($env:GITHUB_STEP_SUMMARY) { [IO.File]::AppendAllText($env:GITHUB_STEP_SUMMARY, "$text`n", $utf8) }
}
function Get-LatestWrId([string]$board) {
    $url = "https://www.andongff.com/bbs/board.php?bo_table=$board"
    $r = Invoke-WebRequest -UseBasicParsing -Uri $url -UserAgent 'Mozilla/5.0 (price-history collector)' -TimeoutSec 30
    $html = $utf8.GetString($r.RawContentStream.ToArray())
    $ids = @([regex]::Matches($html, "bo_table=$board&(?:amp;)?wr_id=(\d+)") | ForEach-Object { [int]$_.Groups[1].Value })
    if ($ids.Count -eq 0) { return $null }
    return ($ids | Measure-Object -Maximum).Maximum
}

$kstNow = [TimeZoneInfo]::ConvertTimeBySystemTimeZoneId([DateTime]::UtcNow, 'Korea Standard Time')
Write-Summary "### 안동 사과 시세 업데이트 ($($kstNow.ToString('yyyy-MM-dd HH:mm')) KST)"

try {
    $boards = if ($Board) { @($Board) } else { @("price_$($kstNow.Year)", "price_$($kstNow.Year - 1)") }
    $latest = $null
    foreach ($b in $boards) {
        $latest = Get-LatestWrId $b
        if ($latest) { $Board = $b; break }
        Write-Host "게시판 $b 에 글이 없거나 존재하지 않음 - 다음 후보 확인"
    }
    if (-not $latest) { Write-Summary "- 시세 게시판을 찾지 못함(${boards}) - 변경 없이 종료"; exit 0 }
    Write-Summary "- 게시판 ``$Board`` 최신 wr_id = $latest"

    & (Join-Path $PSScriptRoot 'Collect-AndongApple.ps1') -Board $Board -StartId $latest -Days $MaxDays -StopAtKnown | Out-Host

    if ($global:AndongCollectChanged) {
        & (Join-Path $PSScriptRoot 'Export-DashboardData.ps1') | Out-Host
        & (Join-Path $PSScriptRoot 'Analyze-AndongApple.ps1') | Out-Host
        $added = $global:AndongCollectNewDates
        Write-Summary "- 추가된 시세일: $(if ($added.Count) { ($added | Sort-Object) -join ', ' } else { '없음(정정본 갱신)' })"
    } else {
        Write-Summary "- 새 시세표 없음(휴무일이거나 아직 미게시) - 데이터 변경 없음"
    }
    exit 0
} catch {
    $ex = $_.Exception
    $msg = $ex.Message
    # 사이트 일시 접속 장애(타임아웃·연결 실패·5xx)는 다음 실행에서 자동으로 따라잡으므로 경고만 남김.
    # 그 밖의 오류(파싱·데이터 파일 손상 등)는 저절로 낫지 않으므로 실행을 실패로 표시해 GitHub 가 메일로 알리게 함.
    $net = $false
    for ($e = $ex; $e; $e = $e.InnerException) {
        if ($e -is [System.Net.WebException] -or $e -is [System.Net.Sockets.SocketException] -or $e -is [System.TimeoutException]) { $net = $true }
    }
    if ($net -and -not $FailOnError) {
        if ($env:GITHUB_ACTIONS) { Write-Host "::warning title=안동청과 사이트 접속 실패(다음 실행에서 재시도)::$msg" }
        Write-Summary "- 사이트 접속 실패(일시 장애로 보고 다음 실행에서 재시도): $msg"
        exit 0
    }
    $where = if ($_.InvocationInfo) { " (위치: $($_.InvocationInfo.ScriptName | Split-Path -Leaf):$($_.InvocationInfo.ScriptLineNumber))" } else { '' }
    if ($env:GITHUB_ACTIONS) { Write-Host "::error title=안동 시세 수집 오류::$msg$where" }
    Write-Summary "- ❌ 수집 중 오류: $msg$where"
    exit 1
}
