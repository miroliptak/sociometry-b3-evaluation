# Sociometry B-3 – local evaluation tool (prototype)

**Author:** Miroslav Lipták · GitHub: [@miroliptak](https://github.com/miroliptak)

A local Windows script that takes data from hand-filled B-3 sociometric questionnaires and
calculates all of their quantitative parts automatically: choice scores, orbits, mutual choices,
social impact (Σ), social preference (φ) and class averages. It writes the results into a ready-to-use
Excel evaluation sheet. The aim is to save the school psychologist time on the manual,
quantitative part of the evaluation.

- **Input:** answers transcribed from the paper questionnaires into an Excel template.
  Optionally they can be pre-filled from scans. The current prototype uses the Claude API for
  this step. It is experimental, and its output must always be reviewed by hand.
- **Privacy:** a local, rule-based script replaces pupils' names with codes (Pupil 01, 02…).
  The key that links codes to real names stays only on the user's computer, so the results can
  be shared anonymously and re-identified locally when needed. With optional scan
  transcription, the name field is blanked before upload and the class list is never sent.
- **Time saved (estimate per class):** manual evaluation of the quantitative parts takes about
  2.5 hours. With the tool, the calculation itself takes only a few seconds; the whole run
  (including the optional automatic transcription of scans) takes about 5 minutes, plus about
  20 minutes of checking. If the answers are transcribed by hand, that time comes on top.

## Quick start

1. Install Python 3.10 or newer from python.org.
2. Double-click `Instalovat knihovnu pro přepis.bat` (installs the required libraries), or run
   `py -m pip install -r requirements.txt`.
3. Double-click `Spustit.bat` to open the app.
4. Click **Nová prázdná šablona…** (new empty template), fill in the class list and the
   answers, save it.
5. Select the filled template and click **Vytvořit arch** (create sheet). Tick
   **Anonymizovat** to get codes instead of names plus a separate key file.

`ukazky/` contains a filled input template from a **fictional class** and the evaluation sheet
of a **real class**, anonymized down to the numbers needed for the calculation: names replaced
by codes in random order, no class name, date, gender or free-text notes.
The user interface and the detailed guide ([NÁVOD.txt](NÁVOD.txt)) are in Czech.

## What the calculation is based on

The calculation follows the procedure *Postup při vyhodnocování Dotazníku B-3* (the official
guide for evaluating the B-3 questionnaire). Where the guide is ambiguous, the tool uses these
rules:

- Q1 / Q2 (positive / negative choices): 1st place = 3 points, 2nd = 2, 3rd = 1. Several names
  in one slot each get the points of that slot; the same name in several slots gets the average.
- Q4: score 0–5 (the desirable answers are no–no–yes–yes–yes). "Non-empathetic" = row 1 "yes"
  and row 2 "no".
- Q5: the printed questionnaire uses a 1–6 scale, so the sum is 5–30 (the guide says 5–35 and
  1–7).
- "+" = points from Q1 + marks in the first column of Q6; "−" = points from Q2 + marks in the
  second column of Q6.
- Σ (social impact) = "+" plus "−"; φ (social preference) = "+" minus "−"; the preference rank
  is based on φ. (The official guide calls these "attraction" and "hierarchy".)

## What the tool does not do

- It does not draw the sociogram (it only prepares the indices for it).
- It does not do the qualitative analysis or interpret the results.
- It does not replace professional judgement: the school psychologist is always responsible
  for checking the data and for any conclusions drawn from them.
- Automatic transcription of handwriting can contain errors; every pre-filled template has to
  be checked against the original questionnaires.

## Verification

**Done so far**

- **Calculation:** the tool regenerated the sheets of all 12 previously evaluated classes. The
  new sheets were recalculated in LibreOffice and every computed cell on all sheets matched the
  values of the original sheets.
- **Independent check:** `kontrola.py` recomputes the main sheet in Python, independently of the
  Excel formulas. Its results matched the values in the original sheets for all 12 classes.
- **Name matching:** a choice counts only for an exact name from the class list (e.g. a vote for
  "Novák Jana" does not count for "Novák Jan"). On the 12 classes this gives the same results as
  before.
- **Anonymization:** tested on 9 classes; calculations are unchanged and an automated check
  found no remaining pupil names (including inflected forms and misspellings).
- **Automated tests:** `tests/` contains 12 tests on fictional data (calculation compared with
  hand-calculated values, formulas recalculated in LibreOffice when installed, anonymization,
  templates). Run them with `py -m unittest discover tests -v`.
- **Scan transcription:** tested only with simulated answers; not yet run on real scans.

**Proposed next verification steps**

1. **Calculation by hand:** compare 2–3 generated sheets with sheets evaluated fully by hand.
   To check any sheet: open it in Excel, save it, and run `py kontrola.py "<sheet>.xlsx"`.
2. **Transcription accuracy (evaluation standard):** build a reference set of classes
   transcribed and checked by hand and measure accuracy per field (names in Q1/Q2/Q6, Q3,
   Q4, Q5, Q7). Agree on a minimum accuracy before the transcription is used in practice.
3. **Anonymization:** run the automated name check on every anonymized sheet and review the
   free-text notes by hand before sharing.
4. **Independent review:** have a second psychologist check one class end to end.

## Next steps

- **Replace the Claude API with a local model** for scan transcription, so that all data,
  including the questionnaire images, stay on one machine and nothing leaves the school's
  computer.
- **Build an evaluation standard** (see Verification, step 2) before wider use.

---

# Sociometrie B-3 – vyhodnocovací arch (česky)

**Autor:** Miroslav Lipták · GitHub: [@miroliptak](https://github.com/miroliptak)

Lokální aplikace pro Windows, která z odpovědí sociometrického dotazníku B-3
vytvoří kompletní excelový **vyhodnocovací arch** (7 listů, vše jako vzorce):

| List | Obsah |
|---|---|
| Arch B-3 | hlavní arch: kladné pocity, sebehodnocení, pohled na třídu, kladné/záporné volby, orbity, vlastnosti z ot. 6, +, −, výraznost ve třídě (Σ), oblíbenost (φ), pořadí v oblíbenosti |
| Odpovědi | přepis dotazníků (jediný zdroj dat; oprava se promítne všude) |
| Volby ot1 / Volby ot2 | matice voleb, body, orbita, vzájemné volby |
| Souhrn třídy | průměry, ot. 4 a 5 po řádcích, ot. 3, indexy pro sociogram |
| Ot. 4, 5, 7 – procenta | četnosti a procenta |
| Nejistoty přepisu | sporná místa přepisu |

## Rychlé spuštění

1. Nainstalujte Python 3.10 nebo novější z python.org.
2. Dvakrát klikněte na `Instalovat knihovnu pro přepis.bat` (nainstaluje potřebné knihovny),
   nebo spusťte `py -m pip install -r requirements.txt`.
3. Dvakrát klikněte na `Spustit.bat` – otevře se aplikace.
4. Klikněte na **Nová prázdná šablona…**, vyplňte seznam žáků a odpovědi a uložte.
5. Vyberte vyplněnou šablonu a klikněte na **Vytvořit arch**. Se zaškrtnutým
   **Anonymizovat** budou v archu kódy místo jmen a vznikne samostatný klíč.

Podrobný postup: [NÁVOD.txt](NÁVOD.txt).

Příkazová řádka:

```
py sociometrie.py vstup.xlsx [-o vystup.xlsx] [--seradit] [--anonym]
py sociometrie.py --sablona prazdna_sablona.xlsx
py sociometrie.py --prepis slozka_s_pdf [--seznam seznam.xlsx] [--jmena]
```

## Funkce

- **Vstup:** vyplněná vstupní šablona (seznam žáků + odpovědi) nebo hotový arch.
- **Kontrola dat:** upozorní na jména mimo seznam, neplatné hodnoty, volbu sebe sama…
- **Anonymizace:** kódy *Žák 01, 02…* místo jmen + samostatný převodní klíč;
  šablonu lze vyplňovat rovnou kódy.
- **Automatický přepis skenů (volitelné, experimentální):** naskenované PDF dotazníky přečte
  model Claude přes API a předvyplní šablonu ke kontrole. Kolonka se jménem se před
  odesláním zabělí, seznam třídy se neodesílá, jména se přiřazují lokálně.

## Z čeho výpočet vychází

Výpočet se řídí *Postupem při vyhodnocování Dotazníku B-3*. Kde Postup není jednoznačný,
platí tato pravidla:

- Ot. 1 / 2: 1. místo 3 b., 2. místo 2 b., 3. místo 1 b.; víc jmen na jednom místě
  = každé dostane body; stejné jméno na více místech = průměr bodů.
- Ot. 4: zisk 0–5 (ne-ne-ano-ano-ano). Neempatický = ř. 1 „ano“ a ř. 2 „ne“.
- Ot. 5: dotazník má škálu 1–6, součet je tedy 5–30 (Postup uvádí 5–35 a 1–7).
- „+“ = body z ot. 1 + čárky z 1. sloupce ot. 6; „−“ = body z ot. 2 + čárky z 2. sloupce ot. 6.
- Σ (výraznost ve třídě) = „+“ plus „−“; φ (oblíbenost) = „+“ minus „−“; pořadí v oblíbenosti
  podle φ. (V Postupu se tyto hodnoty jmenují „atraktivita“ a „hierarchie“.)

## Co nástroj nedělá

- Nekreslí sociogram (připraví jen indexy pro něj).
- Nedělá kvalitativní rozbor ani interpretaci výsledků.
- Nenahrazuje odborný úsudek: za kontrolu dat i za závěry vždy odpovídá školní psycholog.
- Automatický přepis rukopisu může obsahovat chyby; každou předvyplněnou šablonu je nutné
  zkontrolovat podle originálů.

## Ověření

**Hotovo**

- **Výpočet:** nástroj znovu vytvořil archy všech 12 dříve vyhodnocených tříd. Nové archy
  byly přepočítány v LibreOffice a všechny vypočtené buňky na všech listech se shodovaly
  s hodnotami v původních arších.
- **Nezávislá kontrola:** `kontrola.py` spočítá hlavní arch v Pythonu, nezávisle na vzorcích
  v Excelu. Výsledky souhlasily s původními archy u všech 12 tříd.
- **Porovnání jmen:** volba se započítá jen přesnému jménu ze seznamu (hlas pro „Novák Jana“
  se nezapočítá žákovi „Novák Jan“). U 12 tříd to dává stejné výsledky jako dřív.
- **Anonymizace:** vyzkoušena na 9 třídách; výpočty beze změny, automatická kontrola nenašla
  žádné jméno žáka (ani ve skloňovaných tvarech a s překlepy).
- **Automatické testy:** složka `tests/` obsahuje 12 testů na vymyšlených datech (výpočet proti
  ručně spočítaným hodnotám, přepočet vzorců v LibreOffice, je-li nainstalovaný, anonymizace,
  šablony). Spuštění: `py -m unittest discover tests -v`.
- **Přepis skenů:** vyzkoušen jen se simulovanými odpověďmi, na skutečných skenech zatím ne.

**Návrh dalšího ověření**

1. **Výpočet proti ručnímu vyhodnocení:** porovnat 2–3 vytvořené archy s archy vyhodnocenými
   zcela ručně. Libovolný arch zkontrolujete takto: otevřít v Excelu, uložit a spustit
   `py kontrola.py "<arch>.xlsx"`.
2. **Přesnost přepisu (evaluační standard):** sestavit referenční sadu ručně přepsaných
   a zkontrolovaných tříd a měřit přesnost po polích (jména v ot. 1/2/6, ot. 3, 4, 5, 7).
   Před použitím v praxi stanovit minimální přijatelnou přesnost.
3. **Anonymizace:** u každého anonymizovaného archu spustit automatickou kontrolu jmen
   a před sdílením ručně projít volné poznámky.
4. **Nezávislá kontrola:** jednu třídu nechat celou zkontrolovat druhým psychologem.

## Ukázky (`ukazky/`)

- `Prázdný dotazník B-3.pdf` – dotazník, ke kterému aplikace patří
- `Vstupní šablona B-3 (prázdná).xlsx`
- `Ukázka – vyplněná vstupní šablona (fiktivní třída).xlsx` – formát vstupu na **vymyšlené**
  třídě (vytvoří ji `vytvor_fiktivni_tridu.py`)
- `Ukázka – vyhodnocovací arch B-3 (skutečná třída, anonymizovaný).xlsx` – arch skutečně
  vyhodnocené třídy, ze kterého je odstraněno vše kromě čísel potřebných k výpočtu: jména jsou
  nahrazena kódy v náhodném pořadí, chybí název třídy, datum, pohlaví i všechny volné poznámky.

## Ochrana osobních údajů

Skeny, archy a klíče k anonymizaci do repozitáře **nepatří** – `.gitignore`
je vylučuje (kromě složky `ukazky/`). API klíč se ukládá do
`%APPDATA%\Sociometrie\nastaveni.json`, mimo repozitář.
Přepis přes Claude API odesílá obrázky dotazníků (bez kolonky se jménem);
jména spolužáků napsaná v odpovědích jsou obsahem dat a model je vidí.

## Plán

- Nahradit Claude API lokálním modelem, aby všechna data včetně skenů zůstala na jednom
  počítači.
- Vytvořit evaluační standard (viz Ověření, bod 2) před širším nasazením.
