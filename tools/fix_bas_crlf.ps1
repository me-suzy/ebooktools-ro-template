# fix_bas_crlf.ps1
# Converteste un fisier .bas (VBA modul) la formatul acceptat de VBA editor:
#   - line-endings Windows (CRLF)
#   - UTF-8 fara BOM
#
# VBA editor arunca "Compile error: Syntax error" aleator la import daca
# fisierul are line-endings Unix (LF) sau BOM. Acest script repara ambele.
#
# Utilizare:
#   powershell -ExecutionPolicy Bypass -File .\fix_bas_crlf.ps1 -Path "cale\fisier.bas"
#
# Parametri:
#   -Path     cale catre fisierul .bas care trebuie normalizat
#   -NoBackup daca este specificat, nu se creaza backup .bak

param(
    [Parameter(Mandatory = $true)]
    [string]$Path,

    [switch]$NoBackup
)

if (-not (Test-Path -LiteralPath $Path)) {
    Write-Host "EROARE: fisierul nu exista: $Path" -ForegroundColor Red
    exit 1
}

$bytes = [System.IO.File]::ReadAllBytes($Path)

$lfBefore = 0
$crBefore = 0
for ($i = 0; $i -lt $bytes.Length; $i++) {
    if ($bytes[$i] -eq 10) { $lfBefore++ }
    if ($bytes[$i] -eq 13) { $crBefore++ }
}
Write-Host ("INAINTE: " + $Path) -ForegroundColor Cyan
Write-Host ("  LF=" + $lfBefore + "  CR=" + $crBefore)

if (-not $NoBackup) {
    $bak = $Path + ".bak"
    [System.IO.File]::WriteAllBytes($bak, $bytes)
    Write-Host ("Backup: " + $bak) -ForegroundColor DarkGray
}

$txt = [System.Text.Encoding]::UTF8.GetString($bytes)

if ($bytes.Length -ge 3 -and $bytes[0] -eq 0xEF -and $bytes[1] -eq 0xBB -and $bytes[2] -eq 0xBF) {
    $txt = $txt.Substring(1)
    Write-Host "BOM UTF-8 eliminat." -ForegroundColor Yellow
}

$txt = $txt -replace "`r`n", "`n"
$txt = $txt -replace "`r", "`n"
$txt = $txt -replace "`n", "`r`n"

$enc = New-Object System.Text.UTF8Encoding($false)
[System.IO.File]::WriteAllBytes($Path, $enc.GetBytes($txt))

$bytes = [System.IO.File]::ReadAllBytes($Path)
$lfAfter = 0
$crAfter = 0
for ($i = 0; $i -lt $bytes.Length; $i++) {
    if ($bytes[$i] -eq 10) { $lfAfter++ }
    if ($bytes[$i] -eq 13) { $crAfter++ }
}
Write-Host ("DUPA: " + $Path) -ForegroundColor Cyan
Write-Host ("  LF=" + $lfAfter + "  CR=" + $crAfter)

if ($crAfter -eq $lfAfter -and $crAfter -gt 0) {
    Write-Host "OK: fisier normalizat la CRLF, gata de import in VBA." -ForegroundColor Green
} else {
    Write-Host "ATENTIE: conversia pare incompleta." -ForegroundColor Red
}
