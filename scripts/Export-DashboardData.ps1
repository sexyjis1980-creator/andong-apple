# data\andong_apple_history.json -> data\andong_apple_history.js (대시보드용, 파일을 더블클릭해 열 때도 동작하도록)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$utf8 = New-Object System.Text.UTF8Encoding($false)
$src = Join-Path $root 'data\andong_apple_history.json'
$dst = Join-Path $root 'data\andong_apple_history.js'
$h = [IO.File]::ReadAllText($src, $utf8) | ConvertFrom-Json
$json = $h | ConvertTo-Json -Depth 12 -Compress
[IO.File]::WriteAllText($dst, "window.APPLE_HISTORY = $json;`n", $utf8)
Write-Host ("대시보드 데이터 갱신: {0} ({1:N0} KB)" -f $dst, ((Get-Item $dst).Length / 1KB))
