# check_bas_encoding.ps1
# Verifica encoding-ul si line-endings pentru un fisier .bas (VBA modul).
# VBA editor cere strict CRLF si nu accepta UTF-8 BOM la import.
#
# Utilizare:
#   powershell -ExecutionPolicy Bypass -File .\check_bas_encoding.ps1 -Path "cale\fisier.bas"
#
# Afiseaza: total bytes, numar LF, numar CR, prezenta BOM, primele caractere.

param(
    [Parameter(Mandatory = $true)]
    [string]$Path
)

if (-not (Test-Path -LiteralPath $Path)) {
    Write-Host "EROARE: fisierul nu exista: $Path" -ForegroundColor Red
    exit 1
}

$bytes = [System.IO.File]::ReadAllBytes($Path)
$total = $bytes.Length
$lf = 0
$cr = 0
for ($i = 0; $i -lt $bytes.Length; $i++) {
    if ($bytes[$i] -eq 10) { $lf++ }
    if ($bytes[$i] -eq 13) { $cr++ }
}

Write-Host ""
Write-Host "Fisier: $Path" -ForegroundColor Cyan
Write-Host ("Total bytes : {0}" -f $total)
Write-Host ("LF (10)     : {0}" -f $lf)
Write-Host ("CR (13)     : {0}" -f $cr)

if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
    Write-Host "BOM UTF-8   : DA (trebuie eliminat pentru import VBA)" -ForegroundColor Yellow
    $hasBom = $true
} else {
    Write-Host "BOM UTF-8   : NU (OK)"
    $hasBom = $false
}

Write-Host ""
Write-Host "Diagnostic:" -ForegroundColor Cyan
if ($cr -eq 0 -and $lf -gt 0) {
    Write-Host "  [PROBLEMA] Line-endings Unix (LF). VBA va arunca Syntax error la import." -ForegroundColor Red
    Write-Host "  Ruleaza fix_bas_crlf.ps1 pentru a converti la CRLF." -ForegroundColor Yellow
} elseif ($cr -gt 0 -and $cr -eq $lf) {
    Write-Host "  [OK] Line-endings Windows (CRLF). Fisierul este valid pentru VBA." -ForegroundColor Green
} elseif ($cr -gt 0 -and $lf -eq 0) {
    Write-Host "  [PROBLEMA] Line-endings Mac clasic (doar CR). Ruleaza fix_bas_crlf.ps1." -ForegroundColor Red
} elseif ($cr -ne $lf) {
    Write-Host "  [PROBLEMA] Line-endings mixte (LF: $lf, CR: $cr). Ruleaza fix_bas_crlf.ps1." -ForegroundColor Red
} else {
    Write-Host "  Fisier fara linii noi (neobisnuit)." -ForegroundColor Yellow
}

if ($hasBom) {
    Write-Host "  [PROBLEMA] BOM UTF-8 prezent. VBA nu il accepta. Ruleaza fix_bas_crlf.ps1." -ForegroundColor Red
}

Write-Host ""
