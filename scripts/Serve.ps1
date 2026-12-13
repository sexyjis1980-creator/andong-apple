<#
  Python 이 없을 때 쓰는 간단한 로컬 웹서버 (python -m http.server 8000 대용)
  사용: powershell -ExecutionPolicy Bypass -File scripts\Serve.ps1   ->  http://localhost:8000/
  종료: Ctrl+C
#>
param([int]$Port = 8000)
$root = Split-Path -Parent $PSScriptRoot
$types = @{ '.html' = 'text/html; charset=utf-8'; '.js' = 'text/javascript; charset=utf-8'; '.json' = 'application/json; charset=utf-8'; '.css' = 'text/css; charset=utf-8'; '.png' = 'image/png'; '.svg' = 'image/svg+xml'; '.ico' = 'image/x-icon' }
$listener = New-Object System.Net.HttpListener
$listener.Prefixes.Add("http://localhost:$Port/")
$listener.Start()
Write-Host "서빙 중: http://localhost:$Port/  (폴더: $root)  -  종료는 Ctrl+C"
try {
    while ($listener.IsListening) {
        $ctx = $listener.GetContext()
        $rel = [Uri]::UnescapeDataString($ctx.Request.Url.AbsolutePath).TrimStart('/')
        if ($rel -eq '') { $rel = 'index.html' }
        $full = [IO.Path]::GetFullPath((Join-Path $root $rel))
        $res = $ctx.Response
        if ($full.StartsWith($root, [StringComparison]::OrdinalIgnoreCase) -and (Test-Path $full -PathType Leaf)) {
            $bytes = [IO.File]::ReadAllBytes($full)
            $ext = [IO.Path]::GetExtension($full).ToLower()
            $res.ContentType = if ($types.ContainsKey($ext)) { $types[$ext] } else { 'application/octet-stream' }
            $res.Headers.Add('Cache-Control', 'no-cache')
            $res.ContentLength64 = $bytes.Length
            $res.OutputStream.Write($bytes, 0, $bytes.Length)
            $code = 200
        } else { $res.StatusCode = 404; $code = 404 }
        $res.Close()
        Write-Host ("{0} {1} /{2}" -f (Get-Date -Format 'HH:mm:ss'), $code, $rel)
    }
} finally { $listener.Stop() }
