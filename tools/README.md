# Utilitare pentru fisierele .bas (VBA)

Scripturi PowerShell care diagnostifica si repara probleme tipice la fisierele `.bas` inainte de import in VBA editor (Word / Excel).

## De ce exista?

VBA editor este strict:

- Cere **line-endings Windows (CRLF)**. Daca fisierul `.bas` are `LF` (Unix) sau `CR` (Mac clasic), parser-ul se dereglează si arunca erori aleatorii de tipul `Compile error: Syntax error` pe linii aparent corecte (de exemplu pe un `Dim`).
- **NU accepta UTF-8 BOM**. Daca fisierul incepe cu bytes `EF BB BF`, import-ul esueaza sau ajung caractere stricate la inceput.

## Scripturi

### `check_bas_encoding.ps1`

Verifica un fisier si afiseaza diagnosticul. Nu modifica nimic.

```powershell
powershell -ExecutionPolicy Bypass -File .\check_bas_encoding.ps1 -Path "..\SetupEbookTools_v3.bas"
```

### `fix_bas_crlf.ps1`

Converteste un fisier la CRLF + UTF-8 fara BOM. Creeaza `.bak` langa fisier (poate fi dezactivat cu `-NoBackup`).

```powershell
powershell -ExecutionPolicy Bypass -File .\fix_bas_crlf.ps1 -Path "..\SetupEbookTools_v3.bas"
```

### `fix_all_bas.ps1`

Ruleaza `fix_bas_crlf.ps1` pe toate fisierele `.bas` din folderul parinte (folderul care contine `tools\`).

```powershell
powershell -ExecutionPolicy Bypass -File .\fix_all_bas.ps1
```

Sau, fara backup-uri:

```powershell
powershell -ExecutionPolicy Bypass -File .\fix_all_bas.ps1 -NoBackup
```

## Flux tipic

1. Editezi `SetupEbookTools_vX.bas` in Cursor / VS Code (care salveaza adesea cu LF).
2. Rulezi `fix_all_bas.ps1`.
3. Importi fisierul in VBA editor (`File -> Import File...`).
4. Rulezi sub-ul `Install` sau `Install_2` cu F5.
