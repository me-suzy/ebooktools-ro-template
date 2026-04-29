# EbookTools RO Template

EbookTools RO este un toolkit pentru Microsoft Word care accelereaza corectarea textelor OCR in limba romana. Proiectul livreaza un template `.dotm` cu interfata grafica, macro-uri VBA pentru curatare/finalizare document, integrare AI locala (Ollama/Qwen), plus scripturi auxiliare pentru instalare si mentenanta.

![EbookTools v7 template screenshot](Cover.png)

## Functionalitati principale

- Curatare artefacte OCR si caractere invizibile.
- Reparare paragrafe false si cuvinte rupte.
- Normalizare ligaturi tipografice.
- Corectare diacritice RO:
  - reguli de baza (sedila -> virgula, mapari OCR comune),
  - dictionar offline inclus,
  - dictionar custom editabil de utilizator.
- Corectare AI locala cu Ollama (Qwen), cu fallback LanguageTool.
- Buton de lucru rapid in Word si shortcut-uri dedicate.

## Fisiere cheie

- `SetupEbookTools_v5.bas` - installer VBA principal; genereaza si configureaza `EbookTools_v7.dotm`.
- `EbookTools_v7.dotm` - template-ul Word rezultat (interfata + macro-uri runtime).
- `custom_dictionary.txt` - dictionar custom (perechi `fara_diacritice=cu_diacritice`).
- `EbookTools_v4_installer.py` - installer alternativ (copy/Word COM).
- `tools/` - scripturi PowerShell pentru encoding CRLF/BOM si injectare Ribbon.
- fisiere `Testare fisier*` - exemple de output raport AI/LLM.

## Instalare rapida (varianta VBA)

1. Deschide Word si intra in VBA Editor (`Alt+F11`).
2. Importa `SetupEbookTools_v5.bas`.
3. Ruleaza macro-ul `Install_2`.
4. Deschide/activeaza `EbookTools_v7.dotm` din `Templates`.

## Cerinte

- Windows + Microsoft Word cu macro-uri active.
- `Trust access to the VBA project object model` activ in Trust Center.
- Optional pentru AI local: Ollama instalat si model Qwen (ex: `qwen2.5:7b-instruct`).
