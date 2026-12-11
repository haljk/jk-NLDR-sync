param(
    [Parameter(Mandatory = $true)][string]$ListFile
)
# Convert legacy Word 97-2003 .doc to .docx using locally installed Word (COM).
# The official law database still serves 49 items as .doc, which python-docx cannot read.
# Input: a UTF-8 text file, one "sourceAbsolutePath|targetAbsolutePath" per line.
# Word COM on this machine is fragile (RPC failures), so the app is recreated on error
# and each file is retried up to 3 times.
$ErrorActionPreference = 'Continue'
$lines = Get-Content -LiteralPath $ListFile -Encoding UTF8 | Where-Object { $_.Trim() -ne '' }
if ($lines.Count -eq 0) { Write-Output "empty list"; exit 0 }

function New-WordApp {
    $w = New-Object -ComObject Word.Application
    $w.Visible = $false
    $w.DisplayAlerts = 0
    return $w
}

$word = $null
$ok = 0
$fail = 0
try {
    $word = New-WordApp
    foreach ($line in $lines) {
        $parts = $line.Split('|')
        if ($parts.Count -ne 2) { continue }
        $src = $parts[0]
        $dst = $parts[1]
        if (Test-Path -LiteralPath $dst) { $ok++; continue }
        $dir = Split-Path -Parent $dst
        if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }

        $done = $false
        for ($try = 1; $try -le 3; $try++) {
            try {
                $doc = $word.Documents.Open($src, $false, $true)
                $doc.SaveAs($dst, 12)
                $doc.Close(0)
                $done = $true
                break
            }
            catch {
                Write-Output ("retry " + $try + ": " + (Split-Path -Leaf $src) + " :: " + $_.Exception.Message)
                try { $word.Quit() } catch {}
                Start-Sleep -Milliseconds 700
                try { $word = New-WordApp } catch { Start-Sleep -Seconds 2; $word = New-WordApp }
            }
        }
        if ($done) { $ok++ } else { $fail++ }
    }
}
finally {
    if ($word) {
        try { $word.Quit() } catch {}
        try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) } catch {}
    }
}
Write-Output ("convert done: ok " + $ok + " fail " + $fail)
