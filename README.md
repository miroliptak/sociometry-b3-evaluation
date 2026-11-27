# Sociometry B-3 – local evaluation tool (prototype)

**Author:** Miroslav Lipták · GitHub: [@miroliptak](https://github.com/miroliptak)

A local Windows script that takes data from hand-filled B-3 sociometric questionnaires and
calculates all of their quantitative parts automatically: choice scores, orbits, mutual choices,
social impact (Σ), social preference (φ) and class averages. It writes the results into a
ready-to-use Excel evaluation sheet. The aim is to save the school psychologist time on the
manual, quantitative part of the evaluation.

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

> The tool is used in Czech schools, so its user interface, the Excel sheets and the detailed
> user guide ([NÁVOD.txt](NÁVOD.txt)) are in Czech. This README explains everything in English.

## Output: the evaluation sheet

One Excel file per class with 7 sheets. All results are Excel formulas, so correcting a single
answer recalculates the whole file.

| Sheet | Contents |
|---|---|
| Arch B-3 | Main sheet: positive feelings (Q5), self-assessment (Q3), view of the class (Q4), positive and negative choices, orbits, trait mentions (Q6), "+", "−", social impact (Σ), social preference (φ), preference rank |
| Odpovědi | Transcribed answers – the only data source |
| Volby ot1 / Volby ot2 | Matrices of positive / negative choices, points, orbits, mutual choices |
| Souhrn třídy | Class summary: averages, Q4 and Q5 by row, Q3, indices for the sociogram |
| Ot. 4, 5, 7 – procenta | Frequencies and percentages for Q4, Q5 and Q7 |
| Nejistoty přepisu | Unclear places in the transcription |

## Features

- **Input:** a filled input template (class list + answers) or an existing evaluation sheet
  (to regenerate it after corrections).
- **Data checks:** warns about names that are not on the class list, invalid values, pupils
  choosing themselves, etc.
- **Anonymization:** codes *Žák 01, 02…* ("Pupil 01, 02…") instead of names, with a separate key
  file. The template can also be filled with codes from the start, so names never enter the data.
- **Scan transcription (optional, experimental):** scanned PDF questionnaires are read by the
  Claude model via the API and pre-fill the template for review. Before sending, the name field
  is blanked and a preview is shown for confirmation; the class list is not sent and names are
  matched locally. PDFs that are not scanned questionnaires are skipped.
- **Independent check:** `kontrola.py` recomputes the main sheet in Python and compares it with
  the values calculated by Excel.

## Quick start

1. Install Python 3.10 or newer from python.org.
2. Double-click `Instalovat knihovnu pro přepis.bat` ("install libraries"), or run
   `py -m pip install -r requirements.txt`. Only `openpyxl` is needed to create sheets.
3. Double-click `Spustit.bat` ("run") to open the app.
4. Click **Nová prázdná šablona…** (new empty template), fill in the class list and the
   answers, and save it.
5. Select the filled template and click **Vytvořit arch** (create sheet). Tick
   **Anonymizovat** (anonymize) to get codes instead of names plus a separate key file.

Command line:

```
py sociometrie.py input.xlsx [-o output.xlsx] [--seradit] [--anonym]
py sociometrie.py --sablona empty_template.xlsx
py sociometrie.py --prepis folder_with_pdfs [--seznam class_list.xlsx] [--jmena]
py kontrola.py "evaluation_sheet.xlsx"
```

`--seradit` sorts the class list (boys, then girls, alphabetically), `--anonym` anonymizes the
output, `--jmena` keeps names in the pre-filled template from scan transcription.

### Scan transcription

1. Create an API key at console.anthropic.com and add credit.
2. In the app, choose the folder with the PDF questionnaires and paste the key (it is stored in
   `%APPDATA%\Sociometrie\nastaveni.json`, outside the project folder).
3. Optionally select a file with the official class list at the top. It stays on the computer.
4. Click **Přepsat skeny** (transcribe scans), check the preview of the blanked name fields and
   confirm. Cost: roughly USD 0.05–0.15 per questionnaire.
5. Review the highlighted (yellow) rows against the originals, then create the sheet as usual.

## What the calculation is based on

The calculation follows the procedure *Postup při vyhodnocování Dotazníku B-3* (the official
guide for evaluating the B-3 questionnaire). Where the guide is ambiguous, the tool uses these
rules:

- Q1 / Q2 (positive / negative choices): 1st place = 3 points, 2nd = 2, 3rd = 1. Several names
  in one slot each get the points of that slot; the same name in several slots gets the average.
- A choice counts only for an exact name from the class list. Several names in one answer are
  separated by a semicolon.
- Q4: score 0–5 (the desirable answers are no–no–yes–yes–yes). "Non-empathetic" = row 1 "yes"
  and row 2 "no".
- Q5: the printed questionnaire uses a 1–6 scale, so the sum is 5–30 (the guide says 5–35 and
  1–7). Two circled numbers are recorded as their average (e.g. 3.5).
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

## Examples (`ukazky/`)

- `Prázdný dotazník B-3.pdf` – the blank B-3 questionnaire the tool is built for.
- `Vstupní šablona B-3 (prázdná).xlsx` – the empty input template.
- `Ukázka – vyplněná vstupní šablona (fiktivní třída).xlsx` – a filled input template for a
  **fictional** class (created by `vytvor_fiktivni_tridu.py`).
- `Ukázka – vyhodnocovací arch B-3 (skutečná třída, anonymizovaný).xlsx` – the evaluation sheet
  of a **real** class, reduced to the numbers needed for the calculation: names replaced by codes
  in random order; no class name, date, gender or free-text notes.

## Privacy

Scans, evaluation sheets and anonymization keys do **not** belong in the repository.
`.gitignore` excludes all PDF and Excel files except the `ukazky/` folder. The API key is stored
in `%APPDATA%\Sociometrie\nastaveni.json`, outside the repository. Scan transcription sends
images of the questionnaires (with the name field blanked); classmates' names written in the
answers are part of the data and the model sees them.

## Project structure

| File | Purpose |
|---|---|
| `sociometrie.py` | The app: GUI, input reading, data checks, anonymization, sheet generation |
| `prepis.py` | Optional scan transcription via the Claude API |
| `kontrola.py` | Independent recalculation and comparison with Excel values |
| `tests/` | Automated tests on fictional data |
| `ukazky/` | Examples (see above) |
| `NÁVOD.txt` | Detailed user guide (Czech) |
| `Spustit.bat`, `Instalovat knihovnu pro přepis.bat` | Windows launchers |

## Next steps

- **Replace the Claude API with a local model** for scan transcription, so that all data,
  including the questionnaire images, stay on one machine and nothing leaves the school's
  computer.
- **Build an evaluation standard** (see Verification, step 2) before wider use.
