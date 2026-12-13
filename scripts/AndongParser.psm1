# 안동농협/안동청과 일일시세표 HTML 파서 (PowerShell 5.1, 외부 의존성 없음)
Set-StrictMode -Version 2

function ConvertFrom-HtmlText([string]$s) {
    if ($null -eq $s) { return '' }
    $s = [regex]::Replace($s, '(?i)<br\s*/?>', ' ')
    $s = [regex]::Replace($s, '(?s)<[^>]+>', '')
    $s = [System.Net.WebUtility]::HtmlDecode($s)
    $s = $s -replace [char]0xA0, ' '
    return ([regex]::Replace($s, '\s+', ' ')).Trim()
}

function Get-AttrInt([string]$attrs, [string]$name) {
    $m = [regex]::Match($attrs, "(?i)\b$name\s*=\s*[""']?(\d+)")
    if ($m.Success) { return [int]$m.Groups[1].Value } else { return 1 }
}

# HTML <table> -> 2차원 격자(rowspan/colspan 을 펼쳐 모든 칸을 채움)
function ConvertTo-TableGrid([string]$tableHtml) {
    $grid = New-Object 'System.Collections.Generic.List[object]'
    $pending = @{}   # "r,c" -> text  (rowspan 으로 아래 행에 이어지는 칸)
    $rows = [regex]::Matches($tableHtml, '(?is)<tr\b[^>]*>(.*?)</tr>')
    $r = 0
    foreach ($tr in $rows) {
        $row = New-Object 'System.Collections.Generic.List[string]'
        $c = 0
        $cells = [regex]::Matches($tr.Groups[1].Value, '(?is)<t([dh])\b([^>]*)>(.*?)</t\1>')
        foreach ($td in $cells) {
            while ($pending.ContainsKey("$r,$c")) { $row.Add($pending["$r,$c"]); $pending.Remove("$r,$c"); $c++ }
            $attrs = $td.Groups[2].Value
            $text = ConvertFrom-HtmlText $td.Groups[3].Value
            $rs = Get-AttrInt $attrs 'rowspan'; $cs = Get-AttrInt $attrs 'colspan'
            for ($j = 0; $j -lt $cs; $j++) {
                $row.Add($text)
                for ($i = 1; $i -lt $rs; $i++) { $pending["$($r+$i),$($c+$j)"] = $text }
            }
            $c += $cs
        }
        while ($pending.ContainsKey("$r,$c")) { $row.Add($pending["$r,$c"]); $pending.Remove("$r,$c"); $c++ }
        $grid.Add($row.ToArray())
        $r++
    }
    return ,$grid
}

function ConvertTo-Number([string]$s) {
    $t = ($s -replace '[^\d\.\-]', '')
    if ($t -eq '' -or $t -eq '-' -or $t -eq '.') { return $null }
    $v = 0.0
    if ([double]::TryParse($t, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$v)) {
        if ($v -eq [math]::Floor($v)) { return [long]$v } else { return $v }
    }
    return $null
}

Export-ModuleMember -Function ConvertFrom-HtmlText, ConvertTo-TableGrid, ConvertTo-Number
