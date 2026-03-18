# Excel Merge Studio (Windows návod pre začiatočníka)

Tento program ti umožní:
- načítať viac Excel súborov,
- vybrať tabuľky, stĺpce a riadky,
- vygenerovať výsledný merge do jedného Excelu.

Používa sa cez jednoduché grafické okno (`merge_ui.py`).

## 1) Čo potrebuješ

- Windows 10 alebo Windows 11
- internet (iba na prvú inštaláciu)
- Python 3.11+ (odporúčané 3.12)

## 2) Inštalácia Pythonu

1. Otvor stránku: https://www.python.org/downloads/windows/
2. Stiahni a nainštaluj Python.
3. Pri inštalácii **zaškrtni**: `Add python.exe to PATH`.

## 3) Otvorenie projektu

1. Rozbaľ projekt do priečinka (napr. `C:\excel-merge`).
2. Otvor tento priečinok vo Windows Exploreri.
3. Do panelu cesty hore napíš `powershell` a stlač Enter.

Otvorí sa PowerShell priamo v projekte.

## 4) Inštalácia knižníc (iba prvýkrát)

Do PowerShellu skopíruj:

```powershell
py -m pip install --upgrade pip
py -m pip install pandas openpyxl
```

## 5) Spustenie aplikácie

V PowerShelli spusti:

```powershell
py merge_ui.py
```

Otvorí sa okno **Excel Merge Studio**.

## 6) Ako to použiť

1. Klikni `Pridať súbory` a vyber svoje Excel súbory.
2. Klikni `Detegovať tabuľky`.
3. Vľavo v zozname tabuliek:
- dvojklikom prepínaš, či sa tabuľka použije (`[x]` / `[ ]`).
4. Vpravo:
- karta `Náhľad tabuľky` ukáže dáta podobne ako v Exceli,
- karta `Výber stĺpcov` určí, ktoré stĺpce idú do merge,
- karta `Výber riadkov` umožní filtrovať konkrétne riadky.
5. Dole nastav:
- `Súbor` (kam sa uloží výsledok),
- `Layout` (`panel`, `wide_det_year`, alebo `tidy`).
6. Klikni `Spustiť Merge`.

Výsledný Excel bude mať sheety:
- `output` (hlavný výsledok),
- `long_base` (medzikrok v dlhom tvare),
- `log` (informácie o spracovaní).

## 7) Kde vložiť vstupy a kde nájdeš výstup

- Vstupné súbory môžeš mať hocikde, najpraktickejšie v priečinku `input`.
- Výstup sa štandardne uloží do `output\merged_ui.xlsx`.

## 8) Najčastejšie problémy

`'py' is not recognized`
- Python nie je správne nainštalovaný v PATH.
- Reštartuj PC a skús znova, prípadne preinštaluj Python s voľbou `Add python.exe to PATH`.

`ModuleNotFoundError: No module named pandas`
- Spusť znova:
```powershell
py -m pip install pandas openpyxl
```

Okno sa nespustí po dvojkliku na `.py`
- Spúšťaj cez PowerShell príkazom:
```powershell
py merge_ui.py
```

## 9) Rýchly štart (minimum)

Ak už Python máš:

```powershell
py -m pip install pandas openpyxl
py merge_ui.py
```

