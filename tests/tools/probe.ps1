# Development tool: for each .docx, prints every non-empty paragraph's start page and vertical position (points),
# as Word lays it out.  Used to compare formatter/pagecount.py with Word:
#   powershell -File probe.ps1 -Paths a.docx,b.docx -OutFile probe.tsv
param([Parameter(Mandatory = $true)][string[]]$Paths, [Parameter(Mandatory = $true)][string]$OutFile)
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$lines = New-Object System.Collections.Generic.List[string]
try {
    foreach ($p in $Paths) {
        $full = (Resolve-Path -LiteralPath $p).Path
        $doc = $word.Documents.Open($full, $false, $true, $false, "", "", $false, "", "", 0, 0, $false, $false)
        $doc.Repaginate()
        $lines.Add("#FILE`t" + [System.IO.Path]::GetFileName($full) + "`t" + $doc.ComputeStatistics(2))
        foreach ($para in $doc.Paragraphs) {
            $r = $para.Range
            $t = $r.Text -replace "[\r\a\f\v]", ""
            if ($t.Trim().Length -eq 0) { continue }
            $s = $doc.Range($r.Start, $r.Start)
            $e = $doc.Range([Math]::Max($r.End - 1, $r.Start), [Math]::Max($r.End - 1, $r.Start))
            $key = if ($t.Length -gt 24) { $t.Substring(0, 24) } else { $t }
            $lines.Add(("{0}`t{1}`t{2}`t{3}`t{4}`t{5}" -f $s.Information(3), $s.Information(6), $e.Information(3), $e.Information(6), [int][bool]$s.Information(12), $key))
        }
        $doc.Close($false)
    }
} finally {
    $word.Quit()
    [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
}
[System.IO.File]::WriteAllLines($OutFile, $lines, (New-Object System.Text.UTF8Encoding($false)))
