param([Parameter(Mandatory=$true)][string]$Path)
$bytes = [System.IO.File]::ReadAllBytes($Path)
$lfOnly = 0
$crlf = 0
for ($i = 0; $i -lt $bytes.Length; $i++) {
    if ($bytes[$i] -eq 10) {
        if ($i -gt 0 -and $bytes[$i-1] -eq 13) { $crlf++ } else { $lfOnly++ }
    }
}
Write-Host "CRLF: $crlf  LF-only: $lfOnly  Size: $($bytes.Length)"
