# fix_all_bas.ps1
# Ruleaza fix_bas_crlf.ps1 pe toate fisierele .bas din folderul parinte.
# Utilitate: o singura comanda repara toate installerele deodata.
#
# Utilizare:
#   powershell -ExecutionPolicy Bypass -File .\fix_all_bas.ps1
#
# Optional:
#   -NoBackup pentru a nu crea fisiere .bak

param([switch]$NoBackup)

$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
$parentDir = Split-Path -Parent $scriptDir
$fixScript = Join-Path $scriptDir "fix_bas_crlf.ps1"

if (-not (Test-Path -LiteralPath $fixScript)) {
    Write-Host "EROARE: nu gasesc fix_bas_crlf.ps1 in $scriptDir" -ForegroundColor Red
    exit 1
}

$basFiles = Get-ChildItem -LiteralPath $parentDir -Filter "*.bas" -File
if ($basFiles.Count -eq 0) {
    Write-Host "Nu exista fisiere .bas in $parentDir" -ForegroundColor Yellow
    exit 0
}

Write-Host ("Procesez " + $basFiles.Count + " fisier(e) .bas din: " + $parentDir) -ForegroundColor Cyan
Write-Host ""

foreach ($f in $basFiles) {
    if ($NoBackup) {
        & $fixScript -Path $f.FullName -NoBackup
    } else {
        & $fixScript -Path $f.FullName
    }
    Write-Host ""
}

Write-Host "Gata." -ForegroundColor Green
