# -*- coding: utf-8 -*-
"""
Sociometrie B-3 – generátor vyhodnocovacího archu.

Ze vstupní šablony (seznam žáků + přepsané odpovědi z dotazníků) vytvoří
kompletní excelový arch se 7 listy:
  Arch B-3, Odpovědi, Volby ot1, Volby ot2, Souhrn třídy,
  Ot. 4, 5, 7 – procenta, Nejistoty přepisu.

Všechny výsledky jsou v archu jako vzorce, takže oprava přepisu v listu
„Odpovědi“ přepočítá celý arch.

Spuštění:
  py sociometrie.py                       -> okno aplikace
  py sociometrie.py vstup.xlsx [-o out]   -> příkazová řádka
  py sociometrie.py --sablona cesta.xlsx  -> prázdná vstupní šablona
Jako vstup lze použít i hotový arch (např. pro opravu nebo přegenerování).
"""
import math
import os
import re
import sys
import unicodedata

try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter as L
except ImportError:  # pragma: no cover
    print("Chybí knihovna openpyxl. Nainstalujte ji příkazem:  py -m pip install openpyxl")
    raise

VERZE = "1.0"

# ---------------------------------------------------------------------------
# Texty
# ---------------------------------------------------------------------------
OT4_VYROKY = [
    ("Ve třídě je nejméně jeden žák, který je nešťastný", "ne"),
    ("Ve třídě je někdo, komu ostatní občas ubližují", "ne"),
    ("Stává se, že se do školy těším", "ano"),
    ("Většinou se najde někdo, kdo mi pomůže s problémem", "ano"),
    ("Společné problémy řešíme většinou v klidu", "ano"),
]
OT5_RADKY = [
    "pocit bezpečí – pocit ohrožení",
    "pocit přátelství – pocit nepřátelství",
    "atmosféra spolupráce – atmosféra lhostejnosti",
    "pocit důvěry – pocit nedůvěry",
    "tolerance – netolerance",
]
OT3_MOZNOSTI = [
    ("a", "a) jsem vždy v centru dění"),
    ("b", "b) občas se účastním, jsem informován"),
    ("c", "c) párkrát jsem se účastnil, nebývám informován"),
    ("d", "d) o mou účast třída příliš nestojí"),
    ("e", "e) o dění ve třídě nejevím zájem"),
]
OT7_MOZNOSTI = [
    "a) třídním učitelem",
    "b) výchovným poradcem",
    "c) metodikem prevence",
    "d) školním psychologem",
    "e) někým jiným",
]
OT6_KLADNE = ["spravedlivý", "spolehlivý", "zábavný", "vždy v centru dění", "se všemi zadobře"]
OT6_ZAPORNE = ["protivný", "nespravedlivý", "nevděčný", "nespolehlivý", "osamocený"]

ODP_HLAVICKA = (
    ["č.", "Jméno (příjmení jméno)",
     "Ot.1 – 1.", "Ot.1 – 2.", "Ot.1 – 3.",
     "Ot.2 – 1.", "Ot.2 – 2.", "Ot.2 – 3.",
     "Ot.3",
     "Ot.4 ř.1 nešťastný žák", "Ot.4 ř.2 někomu ubližují", "Ot.4 ř.3 těším se do školy",
     "Ot.4 ř.4 pomoc s problémem", "Ot.4 ř.5 problémy v klidu",
     "Ot.5 bezpečí", "Ot.5 přátelství", "Ot.5 spolupráce", "Ot.5 důvěra", "Ot.5 tolerance"]
    + OT6_KLADNE + OT6_ZAPORNE
    + ["Ot.7", "Poznámka k přepisu",
       "Ot.5 součet (Kladné pocity)", "Ot.4 zisk (Pohled na třídu)", "Neempatický",
       "Ot.7 a) třídní učitel", "Ot.7 b) výchovný poradce", "Ot.7 c) metodik prevence",
       "Ot.7 d) školní psycholog", "Ot.7 e) někdo jiný", "Ot.7 počet zvolených (a–e)"]
)

VYCHOZI_POZNAMKY_TRIDA = [
    "Ot.5 počítána na škále 1–6 (rozsah 5–30). Postup uvádí 5–35 a průměr 1–7, dotazník má ale škálu 1–6.",
    "Kolonka „výraznost ve třídě“ = Σ (součet + a −), „oblíbenost“ = φ (rozdíl + a −) dle Postupu. "
    "Vzorový vyplněný arch dává do kolonky Σ rozdíl.",
    "List „Ot. 4, 5, 7 – procenta“: procenta u ot.4 a ot.5 jsou z platných odpovědí v řádku (prázdné = bez "
    "odpovědi, uvedeno zvlášť). Ot.7: lze zakroužkovat více možností – kódováno do sl. AI–AM listu Odpovědi "
    "(1 = zvoleno). Počítá se zakroužkovaná možnost; zakroužkovaná a přeškrtnutá se nepočítá; u e) se počítá "
    "i nezakroužkovaná, je-li dopsáno, za kým by žák šel; „nikdo“ / „za nikým“ = bez volby a–e. Pořadí (1., 2.) "
    "se nebere v úvahu.",
    "Pravidla pro případy, které Postup neřeší: víc jmen v jedné kolonce = každé dostane body/čárku; volba nad "
    "limit tří = nezapočtena; jméno, které nelze přiřadit, = nezapočteno; jen křestní jméno nebo jen příjmení, "
    "které ve třídě nosí jediný žák = přiřazeno (uvedeno u žáka); volba sebe sama („já“) = nezapočtena; dvě "
    "zakroužkovaná čísla v ot.5 = průměr.",
]

# ---------------------------------------------------------------------------
# Styly
# ---------------------------------------------------------------------------
THIN = Side(style="thin")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
FILL_HEAD = PatternFill("solid", fgColor="FFE8E8E8")
FILL_GREY = PatternFill("solid", fgColor="FFF4F4F4")
BLUE = "FF0000FF"
NUM0 = '0;\\-0;""'


def font(sz=10, b=False, i=False, color=None):
    return Font(name="Calibri", sz=sz, b=b, i=i, color=color)


def put(ws, ref, value=None, sz=10, b=False, i=False, color=None, fill=None, fmt=None,
        h=None, v=None, wrap=None, rot=None, border=True):
    c = ws[ref]
    if value is not None:
        c.value = value
    c.font = font(sz, b, i, color)
    if fill is not None:
        c.fill = fill
    if fmt is not None:
        c.number_format = fmt
    if h or v or wrap or rot:
        c.alignment = Alignment(horizontal=h, vertical=v, wrap_text=wrap, text_rotation=rot or 0)
    if border:
        c.border = BORDER
    return c


# ---------------------------------------------------------------------------
# Pomocné funkce
# ---------------------------------------------------------------------------
_CZ_ORDER = "aábcčdďeéěfghiíjklmnňoópqrřsštťuúůvwxyýzž"
_CZ_PRIMARY = {
    "á": "a", "ď": "d", "é": "e", "ě": "e", "í": "i", "ň": "n", "ó": "o",
    "ť": "t", "ú": "u", "ů": "u", "ý": "y",
}
_CZ_ALPHA = ["a", "b", "c", "č", "d", "e", "f", "g", "h", "ch", "i", "j", "k", "l", "m", "n", "o",
             "p", "q", "r", "ř", "s", "š", "t", "u", "v", "w", "x", "y", "z", "ž"]
_CZ_RANK = {ch: i for i, ch in enumerate(_CZ_ALPHA)}


def cz_key(text):
    """Klíč pro české abecední řazení (ch za h, č/ř/š/ž samostatná písmena)."""
    s = (text or "").lower()
    prim, sec = [], []
    i = 0
    while i < len(s):
        ch = s[i]
        if ch == "c" and i + 1 < len(s) and s[i + 1] == "h":
            prim.append(_CZ_RANK["ch"])
            sec.append(0)
            i += 2
            continue
        base = _CZ_PRIMARY.get(ch, ch)
        if base in _CZ_RANK:
            prim.append(_CZ_RANK[base])
        else:
            prim.append(100 + ord(base))
        sec.append(_CZ_ORDER.find(ch) + 1)
        i += 1
    return (prim, sec)


def clean(v):
    """Ořízne text, prázdné -> None."""
    if v is None:
        return None
    if isinstance(v, str):
        v = re.sub(r"\s+", " ", v.replace(" ", " ")).strip()
        return v or None
    return v


def as_number(v):
    v = clean(v)
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return int(v) if float(v).is_integer() else float(v)
    try:
        f = float(str(v).replace(",", "."))
        return int(f) if f.is_integer() else f
    except ValueError:
        return v  # ponecháme – validace ohlásí


def ot7_z_textu(text):
    """Z popisu ot.7 (např. 'a, d, e (ředitel)') odvodí zvolené možnosti a–e."""
    if not text:
        return [None] * 5
    t = re.sub(r"\([^)]*\)", " ", str(text).lower())
    tokens = re.split(r"[\s,;/+]+", t)
    chosen = set()
    for tok in tokens:
        tok = tok.strip().rstrip(")").rstrip(".")
        if tok in ("a", "b", "c", "d", "e"):
            chosen.add(tok)
    return [1 if x in chosen else None for x in "abcde"]


def kod_cislo(v):
    """'Žák 05', 'žák 5', 'Ž5', '5' -> 5; jinak None."""
    if v is None:
        return None
    if isinstance(v, (int, float)) and float(v).is_integer():
        return int(v) if v > 0 else None
    m = re.fullmatch(r"\s*(?:žák|žačka|zak|ž)?\s*0*(\d{1,3})\s*", str(v), flags=re.I)
    return int(m.group(1)) if m and int(m.group(1)) > 0 else None


def kod_text(n):
    return f"Žák {n:02d}"


def _bez_diakritiky(s):
    s = unicodedata.normalize("NFD", s or "")
    return "".join(c for c in s if unicodedata.category(c) != "Mn").lower()


def prirad_jmeno(text, seznam):
    """Přiřadí ručně psané jméno ke jménu ze seznamu (lokálně, bez odesílání seznamu).
    Vrací (jméno ze seznamu nebo None, poznámka nebo None)."""
    import difflib
    tok = [w for w in re.split(r"[^\w]+", _bez_diakritiky(text)) if len(w) > 1]
    if not tok:
        return None, None
    cand = []
    for jm in seznam:
        casti = [w for w in re.split(r"[^\w]+", _bez_diakritiky(jm)) if w]
        cand.append((jm, casti[0] if casti else "", casti[1:] if len(casti) > 1 else []))
    # 1) příjmení i jméno
    full = [jm for jm, p, k in cand if p in tok and any(x in tok for x in k)]
    if len(full) == 1:
        return full[0], None
    # 2) jen příjmení / jen křestní jméno, které nosí jediný žák
    for label, test in (("jen příjmení", lambda p, k: p in tok), ("jen křestní jméno", lambda p, k: any(x in tok for x in k))):
        hit = [jm for jm, p, k in cand if test(p, k)]
        if len(hit) == 1:
            return hit[0], f"„{text}“ – {label}, přiřazeno ({hit[0]})"
    # 3) podobnost (chyba čtení / pravopisu)
    best = []
    for jm, p, k in cand:
        s = max([difflib.SequenceMatcher(None, t_, p).ratio() for t_ in tok] + [0])
        if k:
            s2 = max(difflib.SequenceMatcher(None, " ".join(tok), " ".join([p] + k)).ratio(),
                     difflib.SequenceMatcher(None, " ".join(tok), " ".join(k + [p])).ratio())
            s = max(s, s2)
        best.append((s, jm))
    best.sort(reverse=True)
    if best and best[0][0] >= 0.8 and (len(best) == 1 or best[0][0] - best[1][0] >= 0.1):
        return best[0][1], f"„{text}“ – čteno nejistě, přiřazeno ({best[0][1]})"
    return None, f"„{text}“ – nepřiřazeno"


def split_names(v):
    if not v or not isinstance(v, str):
        return []
    return [p.strip() for p in v.split(";") if p.strip()]


# ---------------------------------------------------------------------------
# Datový model
# ---------------------------------------------------------------------------
class Zak:
    def __init__(self, jmeno, pohlavi=None):
        self.jmeno = jmeno
        self.pohlavi = pohlavi  # "ch" / "d" / None


class Dotaznik:
    """Jeden přepsaný dotazník = jeden řádek listu Odpovědi."""

    def __init__(self):
        self.jmeno = None
        self.ot1 = [None] * 3
        self.ot2 = [None] * 3
        self.ot3 = None
        self.ot4 = [None] * 5
        self.ot5 = [None] * 5
        self.ot6k = [None] * 5
        self.ot6z = [None] * 5
        self.ot7 = None
        self.poznamka = None
        self.ot7kod = [None] * 5


class Trida:
    def __init__(self):
        self.nazev = ""
        self.datum = ""
        self.celkem = None
        self.zaci = []          # list[Zak] v pořadí seznamu
        self.dotazniky = []     # list[Dotaznik]
        self.poznamky = []      # obecné poznámky (Celá třída)
        self.nejistoty = None   # převzatý list Nejistoty přepisu (vstup = hotový arch)
        self.text_ot4 = None    # převzatá poznámka Souhrn!A15
        self.text_poradi = None  # převzatá poznámka o šedých řádcích / pořadí


# ---------------------------------------------------------------------------
# Načtení vstupu
# ---------------------------------------------------------------------------
def _find_sheet(wb, *names):
    low = {ws.title.strip().lower(): ws for ws in wb.worksheets}
    for n in names:
        if n.lower() in low:
            return low[n.lower()]
    return None


def _read_answers_row(row, ot7_cols, odvodit_ot7=True):
    """row = seznam hodnot od sloupce A; ot7_cols = indexy (0-based) pro a–e."""
    def g(i):
        return clean(row[i]) if i < len(row) else None

    d = Dotaznik()
    d.jmeno = g(1)
    d.ot1 = [g(2), g(3), g(4)]
    d.ot2 = [g(5), g(6), g(7)]
    ot3 = g(8)
    d.ot3 = ot3.lower() if isinstance(ot3, str) else ot3
    d.ot4 = [(g(i).lower() if isinstance(g(i), str) else g(i)) for i in range(9, 14)]
    d.ot5 = [as_number(g(i)) for i in range(14, 19)]
    d.ot6k = [g(i) for i in range(19, 24)]
    d.ot6z = [g(i) for i in range(24, 29)]
    d.ot7 = g(29)
    d.poznamka = g(30)
    kod = []
    for i in ot7_cols:
        v = as_number(g(i))
        kod.append(1 if v not in (None, 0, "") else None)
    if odvodit_ot7 and not any(kod) and d.ot7:
        kod = ot7_z_textu(d.ot7)
    d.ot7kod = kod
    return d


def nacti_vstup(path):
    wb = openpyxl.load_workbook(path, data_only=False)
    t = Trida()
    arch = _find_sheet(wb, "Arch B-3")
    if arch is not None:
        # Hotový arch jako vstup
        t.nazev = clean(arch["E2"].value) or ""
        t.datum = clean(arch["E3"].value) or ""
        p2 = arch["P2"].value
        t.celkem = p2 if isinstance(p2, int) else None
        r = 7
        while True:
            name = clean(arch.cell(r, 12).value)
            if not name or arch.cell(r, 11).value is None:
                break
            t.zaci.append(Zak(name))
            r += 1
        odp = _find_sheet(wb, "Odpovědi")
        for row in odp.iter_rows(min_row=2, values_only=True):
            if not clean(row[1]) or clean(row[1]) == "Legenda":
                break
            # sloupce AI–AM = indexy 34–38
            t.dotazniky.append(_read_answers_row(list(row), [34, 35, 36, 37, 38], odvodit_ot7=False))
        # Texty specifické pro třídu převezmeme beze změny
        nej = _find_sheet(wb, "Nejistoty přepisu")
        if nej is not None:
            t.nejistoty = [(clean(r[0]), clean(r[1])) for r in nej.iter_rows(min_row=2, values_only=True)
                           if clean(r[0]) or clean(r[1])]
        sou = _find_sheet(wb, "Souhrn třídy")
        if sou is not None and isinstance(sou["A15"].value, str):
            t.text_ot4 = sou["A15"].value
        for r in range(7 + len(t.zaci), arch.max_row + 1):
            v = arch.cell(r, 1).value
            if isinstance(v, str) and v.startswith("Šed"):
                t.text_poradi = v
        return t

    # Vstupní šablona
    info = _find_sheet(wb, "Třída")
    sez = _find_sheet(wb, "Seznam")
    odp = _find_sheet(wb, "Odpovědi")
    if sez is None or odp is None:
        raise ValueError("Vstupní soubor musí obsahovat listy „Seznam“ a „Odpovědi“ "
                         "(použijte vstupní šablonu), nebo být hotovým archem B-3.")
    if info is not None:
        t.nazev = str(clean(info["B1"].value) or "")
        dv = info["B2"].value
        if hasattr(dv, "strftime"):
            t.datum = f"{dv.day}. {dv.month}. {dv.year}"
        else:
            t.datum = str(clean(dv) or "")
        c = as_number(info["B3"].value)
        t.celkem = c if isinstance(c, int) else None
    radky_odp = [list(r) for r in odp.iter_rows(min_row=2, values_only=True) if len(r) >= 2 and clean(r[1])]
    # Kódy použité v Odpovědích (anonymní vstup: „Žák 05“ nebo jen „5“)
    pouzite = set()
    for row in radky_odp:
        for i in [1] + list(range(2, 8)) + list(range(19, 29)):
            if i < len(row) and row[i] is not None:
                for part in split_names(str(row[i])):
                    n = kod_cislo(part)
                    if n:
                        pouzite.add(n)
    kody = {}
    for idx, row in enumerate(sez.iter_rows(min_row=2, values_only=True), start=1):
        row = list(row) + [None] * 3
        name = clean(row[1])
        cislo = kod_cislo(clean(row[0])) or idx
        if not name and not (cislo in pouzite or (t.celkem and cislo <= t.celkem)):
            continue
        poh = clean(row[2])
        if isinstance(poh, str):
            p = poh.lower()
            poh = "d" if p.startswith("d") or p.startswith("ž") else ("ch" if p.startswith("ch") or p.startswith("c") or p.startswith("m") else None)
        jm = str(name) if name else kod_text(cislo)
        kody[cislo] = jm
        t.zaci.append(Zak(jm, poh))

    def preloz(v):
        if not isinstance(v, (str, int)) or v is None:
            return v
        parts = split_names(str(v))
        if parts and all(kod_cislo(p) in kody for p in parts):
            return "; ".join(kody[kod_cislo(p)] for p in parts)
        return v

    for row in radky_odp:
        for i in [1] + list(range(2, 8)) + list(range(19, 29)):
            if i < len(row):
                row[i] = preloz(row[i])
        # šablona: AF–AJ = indexy 31–35
        t.dotazniky.append(_read_answers_row(row, [31, 32, 33, 34, 35]))
    poz = _find_sheet(wb, "Poznámky")
    if poz is not None:
        for row in poz.iter_rows(min_row=2, values_only=True):
            if row and clean(row[0]):
                t.poznamky.append(str(clean(row[0])))
    return t


# ---------------------------------------------------------------------------
# Kontrola dat
# ---------------------------------------------------------------------------
def zkontroluj(t):
    """Vrací (chyby, varovani). Chyby brání vytvoření archu."""
    chyby, var = [], []
    jmena = [z.jmeno for z in t.zaci]
    if not jmena:
        chyby.append("Seznam žáků je prázdný.")
    dup = sorted({j for j in jmena if jmena.count(j) > 1})
    for j in dup:
        chyby.append(f"Žák „{j}“ je v seznamu vícekrát.")
    sset = set(jmena)
    resp = [d.jmeno for d in t.dotazniky]
    for j in sorted({j for j in resp if resp.count(j) > 1}):
        chyby.append(f"Dotazník žáka „{j}“ je v Odpovědích vícekrát.")
    for d in t.dotazniky:
        if d.jmeno not in sset:
            chyby.append(f"Odpovědi: žák „{d.jmeno}“ není v seznamu žáků (jméno musí být stejné jako v seznamu).")
    for j in jmena:
        if ";" in j:
            chyby.append(f"Jméno „{j}“ obsahuje středník – středník slouží k oddělení více jmen.")
    low = set(j.lower() for j in jmena)
    for d in t.dotazniky:
        who = d.jmeno
        cells = ([("Ot.1", x) for x in d.ot1] + [("Ot.2", x) for x in d.ot2]
                 + [(f"Ot.6 {OT6_KLADNE[i]}", x) for i, x in enumerate(d.ot6k)]
                 + [(f"Ot.6 {OT6_ZAPORNE[i]}", x) for i, x in enumerate(d.ot6z)])
        for lab, v in cells:
            if v is None:
                continue
            for part in split_names(str(v)):
                if part.lower() not in low:
                    var.append(f"{who}: {lab} „{part}“ neodpovídá přesně žádnému jménu ze seznamu – nezapočte se.")
                elif who and who.lower() == part.lower():
                    var.append(f"{who}: {lab} – žák volí sám sebe.")
        if d.ot3 is not None and not (isinstance(d.ot3, str) and re.fullmatch(r"[a-e](/[a-e])?", d.ot3)):
            var.append(f"{who}: Ot.3 „{d.ot3}“ – očekáváno písmeno a–e.")
        for i, v in enumerate(d.ot4):
            if v is not None and v not in ("ano", "ne"):
                var.append(f"{who}: Ot.4 ř.{i+1} „{v}“ – očekáváno „ano“ nebo „ne“.")
        for i, v in enumerate(d.ot5):
            if v is not None and not (isinstance(v, (int, float)) and 1 <= v <= 6):
                var.append(f"{who}: Ot.5 ř.{i+1} „{v}“ – očekáváno číslo 1–6.")
    if t.celkem is not None and t.celkem != len(jmena):
        var.append(f"Celkový počet žáků ({t.celkem}) se liší od počtu jmen v seznamu ({len(jmena)}).")
    return chyby, var


# ---------------------------------------------------------------------------
# Vytvoření archu
# ---------------------------------------------------------------------------
def presna_shoda(jmeno_ref, bunka_ref):
    """Excel výraz: je jméno uvedeno v buňce jako celá položka (položky oddělené středníkem)?
    Na rozdíl od hledání části textu nezapočte „Novák Jan“ žákovi „Novák Ja“ ani „Novák Jan (někdy)“."""
    norm = f'SUBSTITUTE(SUBSTITUTE(TRIM({bunka_ref})," ;",";"),"; ",";")'
    return f'ISNUMBER(SEARCH(";"&{jmeno_ref}&";",";"&{norm}&";"))'


def _row_height(text, chars_per_line):
    lines = max(1, math.ceil(len(text or "") / chars_per_line))
    return 15.0 if lines == 1 else round(1.45 + 11.2 * lines, 2)


def _poradi_text(t):
    n = len(t.zaci)
    poh = [z.pohlavi for z in t.zaci]
    if poh and all(p == "ch" for p in poh):
        return f"Ve třídě jsou jen chlapci (č. 1–{n})."
    if poh and all(p == "d" for p in poh):
        return f"Ve třídě jsou jen dívky (č. 1–{n})."
    if poh and all(p in ("ch", "d") for p in poh):
        ch = [i + 1 for i, p in enumerate(poh) if p == "ch"]
        d = [i + 1 for i, p in enumerate(poh) if p == "d"]
        if ch and d and max(ch) < min(d):
            return f"Chlapci č. {min(ch)}–{max(ch)}, dívky č. {min(d)}–{max(d)}."
    return "Pořadí a čísla podle seznamu žáků ve vstupu."


def vytvor_arch(t, out_path):
    N = len(t.zaci)
    jmena = [z.jmeno for z in t.zaci]
    poradi = {j: i for i, j in enumerate(jmena)}
    dots = sorted(t.dotazniky, key=lambda d: poradi[d.jmeno])
    R = len(dots)
    resp_set = {d.jmeno for d in dots}
    last = R + 1                       # poslední řádek dat v Odpovědích
    vcol_last = L(2 + N)               # poslední sloupec voleb
    trida = t.nazev or "?"

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ws_arch = wb.create_sheet("Arch B-3")
    ws_odp = wb.create_sheet("Odpovědi")
    ws_v1 = wb.create_sheet("Volby ot1")
    ws_v2 = wb.create_sheet("Volby ot2")
    ws_sou = wb.create_sheet("Souhrn třídy")
    ws_pr = wb.create_sheet("Ot. 4, 5, 7 – procenta")
    ws_nej = wb.create_sheet("Nejistoty přepisu")

    # ------------------------------------------------------------- Odpovědi
    ws = ws_odp
    for ci, hd in enumerate(ODP_HLAVICKA, start=1):
        put(ws, f"{L(ci)}1", hd, b=True, fill=FILL_HEAD, h="center", v="center", wrap=True)
    for ri, d in enumerate(dots, start=2):
        vals = ([poradi[d.jmeno] + 1, d.jmeno] + d.ot1 + d.ot2 + [d.ot3] + d.ot4 + d.ot5
                + d.ot6k + d.ot6z + [d.ot7, d.poznamka])
        for ci, val in enumerate(vals, start=1):
            ref = f"{L(ci)}{ri}"
            if ci <= 2:
                put(ws, ref, val, h="general", v="bottom", wrap=False)
            elif 9 <= ci <= 19:
                put(ws, ref, val, color=BLUE, h="center", v="center", wrap=False)
            else:
                put(ws, ref, val, color=BLUE, h="general", v="bottom", wrap=False)
        put(ws, f"AF{ri}", f'=IF(COUNT(O{ri}:S{ri})=0,"",SUM(O{ri}:S{ri}))', h="center", v="center", wrap=False)
        put(ws, f"AG{ri}", f'=(J{ri}="ne")+(K{ri}="ne")+(L{ri}="ano")+(M{ri}="ano")+(N{ri}="ano")',
            h="center", v="center", wrap=False)
        put(ws, f"AH{ri}", f'=IF(AND(J{ri}="ano",K{ri}="ne"),"ano","")', h="center", v="center", wrap=False)
        for k, col in enumerate(["AI", "AJ", "AK", "AL", "AM"]):
            put(ws, f"{col}{ri}", d.ot7kod[k], color=BLUE, h="center", v="bottom", wrap=False)
        put(ws, f"AN{ri}", f'=IF(AND(AD{ri}="",COUNT(AI{ri}:AM{ri})=0),"",SUM(AI{ri}:AM{ri}))',
            h="center", v="center", wrap=False)
    lg = last + 2
    put(ws, f"B{lg}", "Legenda", b=True, h="general", v="bottom", wrap=False, border=False)
    for k, txt in enumerate([
        "Modrý text = přepis z dotazníku; opravou se přepočítá celý arch. Černě = vzorce.",
        "Jména zapisujte přesně jako ve sloupci L listu Arch B-3 (Příjmení Jméno); více jmen v jedné kolonce oddělte středníkem.",
        "Prázdná buňka = bez odpovědi. Započítá se jen přesné jméno ze seznamu; jiný text nebo dovětek (např. jen příjmení, „… (někdy)“) nikomu body nepřidá – poznámky patří do sloupce Poznámka k přepisu. Ot.4: „ano“/„ne“. Ot.5: číslo 1–6.",
        "Ot.7: sl. AD = co žák zakroužkoval/dopsal (popis); sl. AI–AM = kódování pro výpočet (1 = možnost zvolena, prázdné = nezvolena). Při opravě ot.7 opravte i sl. AI–AM.",
    ], start=1):
        put(ws, f"B{lg + k}", txt, h="general", v="bottom", wrap=False, border=False)
    ws.freeze_panes = "C2"
    for col, w in {"A": 5.0, "B": 20.0, "C": 16.0, "I": 10.0, "T": 16.0, "AD": 10.0,
                   "AE": 60.0, "AF": 10.0, "AI": 11.0}.items():
        ws.column_dimensions[col].width = w
    ws.row_dimensions[1].height = 60.0
    for r in list(range(2, last + 1)) + list(range(lg, lg + 5)):
        ws.row_dimensions[r].height = 15.0

    # ------------------------------------------------------------- Volby
    def volby(ws, prvni_col, popis):
        put(ws, "A1", "č.", b=True, h="general", v="bottom", wrap=False, border=False)
        put(ws, "B1", popis, b=True, h="general", v="bottom", wrap=False, border=False)
        for j, name in enumerate(jmena):
            put(ws, f"{L(3 + j)}1", name, b=True, fill=FILL_HEAD, h="center", v="bottom", wrap=True, rot=90)
        c1, c2, c3 = prvni_col
        for r in range(2, last + 1):
            put(ws, f"A{r}", f"=Odpovědi!A{r}", h="general", v="bottom", wrap=False, border=False)
            put(ws, f"B{r}", f"=Odpovědi!B{r}", h="general", v="bottom", wrap=False, border=False)
            for j in range(N):
                c = L(3 + j)
                # Je-li žák uveden na více místech téže otázky, dostane průměr bodů těchto míst.
                s = [presna_shoda(f"{c}$1", f"Odpovědi!${cc}{r}") for cc in (c1, c2, c3)]
                cnt = f"(IF({s[0]},1,0)+IF({s[1]},1,0)+IF({s[2]},1,0))"
                pts = f"(IF({s[0]},3,0)+IF({s[1]},2,0)+IF({s[2]},1,0))"
                f = f"=IF({cnt}=0,0,{pts}/{cnt})"
                put(ws, f"{c}{r}", f, fmt='[=0]"";General', h="center", v="center", wrap=False)
        rb = last + 2  # Body celkem
        put(ws, f"B{rb}", "Body celkem", b=True, h="general", v="bottom", wrap=False, border=False)
        put(ws, f"B{rb+1}", "Orbita (kolikrát zvolen)", b=True, h="general", v="bottom", wrap=False, border=False)
        put(ws, f"B{rb+2}", "pomocný řetězec", b=True, h="general", v="bottom", wrap=False, border=False)
        put(ws, f"B{rb+3}", "Body postupně (do archu)", b=True, h="general", v="bottom", wrap=False, border=False)
        for j in range(N):
            c = L(3 + j)
            put(ws, f"{c}{rb}", f"=SUM({c}2:{c}{last})", b=True, fmt='[=0]"";General', h="center", v="center",
                wrap=False, border=False)
            put(ws, f"{c}{rb+1}", f'=COUNTIF({c}2:{c}{last},">0")', h="center", v="center", wrap=False, border=False)
            chain = "&".join(f'IF({c}{r}>0,{c}{r}&",","")' for r in range(2, last + 1))
            put(ws, f"{c}{rb+2}", "=" + chain if chain else '=""', sz=8, color="FF999999",
                h="general", v="bottom", wrap=False, border=False)
            put(ws, f"{c}{rb+3}", f'=IF({c}{rb+2}="","",LEFT({c}{rb+2},LEN({c}{rb+2})-1))',
                h="center", v="center", wrap=False, border=False)
        # vzájemné volby
        rt = rb + 5
        put(ws, f"B{rt}", "Vzájemné volby (1 = oba se zvolili navzájem; jen mezi respondenty)", b=True,
            h="general", v="bottom", wrap=False, border=False)
        rh = rt + 1
        rnames = [d.jmeno for d in dots]
        for k, name in enumerate(rnames):
            put(ws, f"{L(3 + k)}{rh}", name, b=True, fill=FILL_HEAD, h="center", v="bottom", wrap=True,
                rot=90, border=False)
        for i, a in enumerate(rnames):
            r = rh + 1 + i
            put(ws, f"B{r}", a, h="general", v="bottom", wrap=False, border=False)
            ra = 2 + i
            ca = L(3 + poradi[a])
            for k, b_ in enumerate(rnames):
                cell = f"{L(3 + k)}{r}"
                if k == i:
                    put(ws, cell, 0, fmt=NUM0, h="center", v="center", wrap=False, border=False)
                else:
                    cb = L(3 + poradi[b_])
                    rb_ = 2 + k
                    put(ws, cell, f"=IF(AND({cb}{ra}>0,{ca}{rb_}>0),1,0)", fmt=NUM0, h="center", v="center",
                        wrap=False, border=False)
        rlast = rh + R
        rc = rlast + 2
        put(ws, f"B{rc}", "Počet vzájemných dvojic", b=True, h="general", v="bottom", wrap=False, border=False)
        put(ws, f"C{rc}", f"=SUM(C{rh+1}:{L(2 + R)}{rlast})/2" if R else 0, b=True,
            h="general", v="bottom", wrap=False, border=False)
        put(ws, f"B{rc+1}", "Body: 1. místo 3, 2. místo 2, 3. místo 1. Více jmen na jednom místě = každé jméno "
            "dostane body toho místa. Je-li stejné jméno u jednoho žáka na více místech, dostane průměr bodů "
            "těchto míst.", sz=8, i=True, h="general", v="bottom", wrap=False, border=False)
        ws.row_dimensions[rc + 1].height = 15.0
        ws.freeze_panes = "C2"
        ws.column_dimensions["A"].width = 4.0
        ws.column_dimensions["B"].width = 26.0
        ws.column_dimensions["C"].width = 5.5
        ws.row_dimensions[1].height = 109.5
        ws.row_dimensions[rh].height = 109.5
        for r in list(range(2, last + 1)) + list(range(rb, rb + 4)) + [rt] + list(range(rh + 1, rlast + 1)) + [rc]:
            ws.row_dimensions[r].height = 15.0
        return rc

    rc1 = volby(ws_v1, ("C", "D", "E"), "Volí ↓ / volen → (ot.1 kladné; 1.=3 b., 2.=2 b., 3.=1 b.)")
    rc2 = volby(ws_v2, ("F", "G", "H"), "Volí ↓ / volen → (ot.2 záporné; 1.=3 b., 2.=2 b., 3.=1 b.)")

    # ------------------------------------------------------------- Arch B-3
    ws = ws_arch
    put(ws, "A1", "Vyhodnocovací arch B-3", sz=14, b=True, h="general", v="bottom", wrap=False, border=False)
    put(ws, "A2", "Třída:", b=True, h="general", v="bottom", wrap=False, border=False)
    put(ws, "E2", trida, h="general", v="bottom", wrap=False, border=False)
    put(ws, "M2", "Celkový počet žáků:", b=True, h="general", v="bottom", wrap=False, border=False)
    put(ws, "P2", t.celkem if t.celkem is not None else N, color=BLUE, h="general", v="bottom", wrap=False,
        border=False)
    put(ws, "A3", "Datum administrace:", b=True, h="general", v="bottom", wrap=False, border=False)
    put(ws, "E3", t.datum, h="general", v="bottom", wrap=False, border=False)
    put(ws, "M3", "Přítomno (vyplnilo):", b=True, h="general", v="bottom", wrap=False, border=False)
    put(ws, "P3", f"=COUNTA(Odpovědi!B2:B{last})", h="general", v="bottom", wrap=False, border=False)
    put(ws, "Q3", "=P3/P2", fmt="0%", h="general", v="bottom", wrap=False, border=False)
    heads = (["Kladné pocity", "Sebehodnocení", "Pohled na třídu", "Kladné volby", "orbita"] + OT6_KLADNE
             + ["č.", "Seznam žáků třídy", "Záporné volby", "orbita"] + OT6_ZAPORNE
             + ["+", "−", "výraznost ve třídě (Σ)", "oblíbenost (φ)", "pořadí v oblíbenosti", "poznámka"])
    horiz = {"D", "K", "L", "M", "T", "U", "Y"}
    for ci, hd in enumerate(heads, start=1):
        c = L(ci)
        if c in horiz:
            put(ws, f"{c}5", hd, b=True, fill=FILL_HEAD, h="center", v="center", wrap=True)
        else:
            put(ws, f"{c}5", hd, b=True, fill=FILL_HEAD, h="center", v="bottom", wrap=True, rot=90)
    sub = {"A": "5", "B": "3", "C": "4", "D": "otázka 1", "E": "1", "F": "otázka 6 – první sloupec",
           "M": "otázka 2", "N": "2", "O": "otázka 6 – druhý sloupec"}
    for ci in range(1, 26):
        c = L(ci)
        put(ws, f"{c}6", sub.get(c), sz=8, fill=FILL_HEAD, h="center", v="center", wrap=False)
    ws.merge_cells("F6:J6")
    ws.merge_cells("O6:S6")
    OB = f"Odpovědi!$B$2:$B${last}"
    V1 = "'Volby ot1'"
    V2 = "'Volby ot2'"
    rbody, rorb, rpost = last + 2, last + 3, last + 5
    hdr = f"$C$1:${vcol_last}$1"
    first, lastA = 7, 6 + N
    for i, z in enumerate(t.zaci):
        r = 7 + i
        fill = FILL_GREY if z.jmeno not in resp_set else None
        M = f"MATCH($L{r},{OB},0)"
        cells = {
            "A": f'=IFERROR(INDEX(Odpovědi!$AF$2:$AF${last},{M}),"")',
            "B": f'=IFERROR(INDEX(Odpovědi!$I$2:$I${last},{M})&"","")',
            "C": f'=IFERROR(INDEX(Odpovědi!$AG$2:$AG${last},{M}),"")',
            "D": f"=INDEX({V1}!$C${rpost}:${vcol_last}${rpost},MATCH($L{r},{V1}!{hdr},0))",
            "E": f"=INDEX({V1}!$C${rorb}:${vcol_last}${rorb},MATCH($L{r},{V1}!{hdr},0))",
            "K": i + 1,
            "L": z.jmeno,
            "M": f"=INDEX({V2}!$C${rpost}:${vcol_last}${rpost},MATCH($L{r},{V2}!{hdr},0))",
            "N": f"=INDEX({V2}!$C${rorb}:${vcol_last}${rorb},MATCH($L{r},{V2}!{hdr},0))",
            "T": f"=INDEX({V1}!$C${rbody}:${vcol_last}${rbody},MATCH($L{r},{V1}!{hdr},0))+SUM(F{r}:J{r})",
            "U": f"=INDEX({V2}!$C${rbody}:${vcol_last}${rbody},MATCH($L{r},{V2}!{hdr},0))+SUM(O{r}:S{r})",
            "V": f"=T{r}+U{r}",
            "W": f"=T{r}-U{r}",
            "X": f"=RANK(W{r},$W${first}:$W${lastA})",
            "Y": (f'=IF(ISNA({M}),"dotazník nevyplnil",IF(INDEX(Odpovědi!$AH$2:$AH${last},{M})="ano",'
                  f'"neempatický",""))'),
        }
        for k, col in enumerate(["F", "G", "H", "I", "J"]):
            src = ["T", "U", "V", "W", "X"][k]
            cells[col] = f"=SUMPRODUCT(--{presna_shoda(f'$L{r}', f'Odpovědi!${src}$2:${src}${last}')})"
        for k, col in enumerate(["O", "P", "Q", "R", "S"]):
            src = ["Y", "Z", "AA", "AB", "AC"][k]
            cells[col] = f"=SUMPRODUCT(--{presna_shoda(f'$L{r}', f'Odpovědi!${src}$2:${src}${last}')})"
        for ci in range(1, 26):
            c = L(ci)
            val = cells.get(c)
            if c in ("L", "Y"):
                put(ws, f"{c}{r}", val, fill=fill, h="left", v="center", wrap=False)
            elif c in ("T", "U", "V", "W"):
                put(ws, f"{c}{r}", val, b=True, fill=fill, h="center", v="center", wrap=False)
            elif c in ("A", "B", "C", "D", "K", "M", "X"):
                put(ws, f"{c}{r}", val, fill=fill, h="center", v="center", wrap=False)
            else:
                put(ws, f"{c}{r}", val, fill=fill, fmt=NUM0, h="center", v="center", wrap=False)
    rs = lastA + 2
    put(ws, f"A{rs}", f"=SUM(A{first}:A{lastA})", b=True, h="general", v="bottom", wrap=False, border=False)
    put(ws, f"C{rs}", f"=SUM(C{first}:C{lastA})", b=True, h="general", v="bottom", wrap=False, border=False)
    put(ws, f"D{rs}", "← součet", sz=8, h="general", v="bottom", wrap=False, border=False)
    put(ws, f"A{rs+1}", f"=ROUND(AVERAGE(A{first}:A{lastA}),2)", b=True, h="general", v="bottom", wrap=False,
        border=False)
    put(ws, f"C{rs+1}", f"=ROUND(AVERAGE(C{first}:C{lastA}),2)", b=True, h="general", v="bottom", wrap=False,
        border=False)
    put(ws, f"D{rs+1}", "← průměr třídy (z vyplněných)", sz=8, h="general", v="bottom", wrap=False, border=False)
    rp = rs + 3
    put(ws, f"A{rp}", "Poznámky:", b=True, h="general", v="bottom", wrap=False, border=False)
    notes = [
        "Kladné pocity = součet 5 řádků ot.5 (škála 1–6, rozsah 5–30; nižší = lepší pocit). Pohled na třídu = počet „cenných“ odpovědí v ot.4 (ne-ne-ano-ano-ano), 0–5.",
        "Kladné/Záporné volby = body od jednotlivých spolužáků (1. místo 3 b., 2. místo 2 b., 3. místo 1 b.) v pořadí seznamu; orbita = kolikrát byl žák zvolen.",
        "Sloupce ot.6 = počet čárek (kolikrát byl žák u vlastnosti uveden). + = body z ot.1 + čárky z 1. sloupce ot.6; − = body z ot.2 + čárky z 2. sloupce ot.6.",
        "Σ a φ podle Postupu: Σ (výraznost ve třídě) = + a − sečtené; φ (oblíbenost) = + minus −; pořadí v oblíbenosti podle φ. Pozor: vzorový vyplněný arch má v kolonce Σ rozdíl, ne součet.",
        t.text_poradi or ("Šedý řádek = žák dotazník nevyplnil. " + _poradi_text(t)),
        "Neempatický = v ot.4 odpověděl v 1. řádku „ano“ a ve 2. řádku „ne“ (dle Postupu). Sporná místa přepisu: list „Nejistoty přepisu“.",
    ]
    for k, txt in enumerate(notes, start=1):
        put(ws, f"A{rp+k}", txt, sz=9, h="general", v="bottom", wrap=False, border=False)
    ws.freeze_panes = "M7"
    for col, w in {"A": 6.0, "D": 16.0, "E": 4.0, "F": 4.2, "K": 4.0, "L": 20.0, "M": 21.0, "N": 4.0,
                   "O": 4.2, "T": 6.0, "V": 8.0, "X": 6.0, "Y": 20.0}.items():
        ws.column_dimensions[col].width = w
    ws.row_dimensions[1].height = 17.25
    ws.row_dimensions[5].height = 120.0
    for r in [2, 3, 6] + list(range(7, lastA + 1)) + [rs, rs + 1] + list(range(rp, rp + 7)):
        ws.row_dimensions[r].height = 15.0
    ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = 9
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    # ------------------------------------------------------------- Souhrn třídy
    ws = ws_sou
    O = lambda col: f"Odpovědi!{col}2:{col}{last}"
    nb = dict(h="general", v="bottom", wrap=False)
    put(ws, "A1", f"Souhrn třídy {trida} – dotazník B-3", sz=13, b=True, border=False, **nb)
    put(ws, "A3", "Počet respondentů", border=False, **nb)
    put(ws, "B3", f"=COUNTA({O('B')})", b=True, fmt="0", border=False, **nb)
    put(ws, "A4", "Průměr třídy – Kladné pocity (ot.5, 5–30, nižší = lepší)", border=False, **nb)
    put(ws, "B4", f"=AVERAGE({O('AF')})", b=True, fmt="0.00", border=False, **nb)
    put(ws, "A5", "Průměr třídy – Pohled na třídu (ot.4, 0–5)", border=False, **nb)
    put(ws, "B5", f"=AVERAGE({O('AG')})", b=True, fmt="0.00", border=False, **nb)
    put(ws, "A6", "Počet neempatických (ot.4: ř.1 ano, ř.2 ne)", border=False, **nb)
    put(ws, "B6", f'=COUNTIF({O("AH")},"ano")', b=True, fmt="0", border=False, **nb)
    put(ws, "A8", "Otázka 4 – podíl odpovědí „ano“ po řádcích", b=True, border=False, **nb)
    for c, hd in zip("ABCDE", ["Výrok", "žádoucí odpověď", "počet ano", "počet odpovědí", "% ano"]):
        put(ws, f"{c}9", hd, b=True, fill=FILL_HEAD, **nb)
    for k, (txt, zad) in enumerate(OT4_VYROKY):
        r = 10 + k
        col = "JKLMN"[k]
        put(ws, f"A{r}", txt, **nb)
        put(ws, f"B{r}", zad, **nb)
        put(ws, f"C{r}", f'=COUNTIF({O(col)},"ano")', **nb)
        put(ws, f"D{r}", f"=COUNTA({O(col)})", **nb)
        put(ws, f"E{r}", f"=C{r}/D{r}", fmt="0.0%", **nb)
    # text o prázdných odpovědích ot.4
    prazdne = []
    for d in dots:
        rows = [str(i + 1) for i, v in enumerate(d.ot4) if v is None]
        if rows:
            prijmeni = d.jmeno if kod_cislo(d.jmeno) else d.jmeno.split(" ")[0]
            prazdne.append(f"{prijmeni} ř.{', '.join(rows)}")
    txt15 = ("% počítáno z platných odpovědí v řádku (prázdné = bez odpovědi: " + "; ".join(prazdne) + ")."
             if prazdne else "% počítáno z platných odpovědí v řádku (všichni odpověděli ve všech řádcích).")
    put(ws, "A15", t.text_ot4 or txt15, sz=8, i=True, border=False, **nb)
    put(ws, "A17", "Otázka 5 – průměr třídy po řádcích (1 = kladný pól, 6 = záporný pól)", b=True, border=False, **nb)
    for c, hd in zip("ABC", ["Řádek", "průměr (1,00–6,00)", "počet odpovědí"]):
        put(ws, f"{c}18", hd, b=True, fill=FILL_HEAD, **nb)
    for k, txt in enumerate(OT5_RADKY):
        r = 19 + k
        col = "OPQRS"[k]
        put(ws, f"A{r}", txt, **nb)
        put(ws, f"B{r}", f"=AVERAGE({O(col)})", fmt="0.00", **nb)
        put(ws, f"C{r}", f"=COUNT({O(col)})", **nb)
    put(ws, "A25", "Otázka 3 – sebehodnocení (počet žáků)", b=True, border=False, **nb)
    for k, (pis, txt) in enumerate(OT3_MOZNOSTI):
        r = 26 + k
        put(ws, f"A{r}", txt, border=False, **nb)
        put(ws, f"B{r}", f'=COUNTIF({O("I")},"{pis}")', border=False, **nb)
    put(ws, "A32", "Indexy pro sociogram (počet voleb ÷ počet respondentů)", b=True, border=False, **nb)
    for c, hd in zip("ABC", ["Ukazatel", "počet", "index"]):
        put(ws, f"{c}33", hd, b=True, fill=FILL_HEAD, **nb)
    rows = [
        ("Kladné volby (ot.1) – všechny", f"=COUNTIF('Volby ot1'!C2:{vcol_last}{last},\">0\")"),
        ("Kladné volby – vzájemné dvojice", f"='Volby ot1'!C{rc1}"),
        ("Záporné volby (ot.2) – všechny", f"=COUNTIF('Volby ot2'!C2:{vcol_last}{last},\">0\")"),
        ("Záporné volby – vzájemné dvojice", f"='Volby ot2'!C{rc2}"),
    ]
    for k, (txt, f) in enumerate(rows):
        r = 34 + k
        put(ws, f"A{r}", txt, **nb)
        put(ws, f"B{r}", f, **nb)
        put(ws, f"C{r}", f"=B{r}/$B$3", b=True, fmt="0.00", **nb)
    put(ws, "A38", "Vzájemná volba = dvojice respondentů, kteří zvolili jeden druhého (počítána jednou za dvojici). "
        "Pokud příručka počítá každou vzájemnou volbu zvlášť, vynásobte 2.", sz=8, i=True, border=False, **nb)
    ws.column_dimensions["A"].width = 58.0
    ws.column_dimensions["B"].width = 16.0
    ws.row_dimensions[1].height = 15.75
    for r in [3, 4, 5, 6] + list(range(8, 16)) + list(range(17, 24)) + list(range(25, 31)) + list(range(32, 39)):
        ws.row_dimensions[r].height = 15.0

    # ------------------------------------------------------------- Procenta
    ws = ws_pr
    put(ws, "A1", f"Otázky 4, 5 a 7 – četnosti a procenta, třída {trida}", sz=13, b=True, border=False, **nb)
    put(ws, "A3", "Počet respondentů", border=False, **nb)
    put(ws, "B3", f"=COUNTA({O('B')})", b=True, h="center", v="bottom", wrap=False, border=False)
    cb = dict(h="center", v="bottom", wrap=False)
    put(ws, "A5", "Otázka 4 – počet odpovědí ano / ne a procenta po řádcích", b=True, border=False, **nb)
    put(ws, "A6", "Výrok", b=True, fill=FILL_HEAD, h="left", v="center", wrap=True)
    for c, hd in zip("BCDEFGH", ["žádoucí odpověď", "ano", "ne", "bez odpovědi", "platné odpovědi (ano + ne)",
                                 "% ano", "% ne"]):
        put(ws, f"{c}6", hd, b=True, fill=FILL_HEAD, h="center", v="center", wrap=True)
    for k, (txt, zad) in enumerate(OT4_VYROKY):
        r = 7 + k
        col = "JKLMN"[k]
        put(ws, f"A{r}", txt, **nb)
        put(ws, f"B{r}", zad, **cb)
        put(ws, f"C{r}", f'=COUNTIF({O(col)},"ano")', **cb)
        put(ws, f"D{r}", f'=COUNTIF({O(col)},"ne")', **cb)
        put(ws, f"E{r}", f"=$B$3-COUNTA({O(col)})", **cb)
        put(ws, f"F{r}", f"=C{r}+D{r}", **cb)
        put(ws, f"G{r}", f'=IF(F{r}>0,C{r}/F{r},"")', fmt="0.0%", **cb)
        put(ws, f"H{r}", f'=IF(F{r}>0,D{r}/F{r},"")', fmt="0.0%", **cb)
    put(ws, "A12", "% ano a % ne jsou z platných odpovědí v řádku (součet 100 %); „bez odpovědi“ = žák v řádku nic "
        "nezakroužkoval. Stejný základ jako „% ano“ v listu Souhrn třídy.", sz=8, i=True, h="general", v="top",
        wrap=True, border=False)
    ws.merge_cells("A12:H12")
    put(ws, "A14", "Otázka 5 – odpovědi 1–3 a 4–6 a procenta po řádcích (1 = kladný pól, 6 = záporný pól)", b=True,
        border=False, **nb)
    put(ws, "A15", "Řádek", b=True, fill=FILL_HEAD, h="left", v="center", wrap=True)
    for c, hd in zip("BCDEFGHI", ["1–3", "4–6", "3 i 4 (zapsáno 3,5)", "bez odpovědi", "platné odpovědi",
                                  "% 1–3", "% 4–6", "% 3 i 4"]):
        put(ws, f"{c}15", hd, b=True, fill=FILL_HEAD, h="center", v="center", wrap=True)
    for k in range(6):
        r = 16 + k
        if k < 5:
            rng = O("OPQRS"[k])
            label = OT5_RADKY[k]
            bez = f"=$B$3-COUNT({rng})"
            bold = False
        else:
            rng = f"Odpovědi!O2:S{last}"
            label = "Všech 5 řádků dohromady"
            bez = f"=5*$B$3-COUNT({rng})"
            bold = True
        put(ws, f"A{r}", label, b=bold, **nb)
        put(ws, f"B{r}", f'=COUNTIFS({rng},">=1",{rng},"<=3")', b=bold, **cb)
        put(ws, f"C{r}", f'=COUNTIFS({rng},">=4",{rng},"<=6")', b=bold, **cb)
        put(ws, f"D{r}", f'=COUNTIFS({rng},">3",{rng},"<4")', b=bold, **cb)
        put(ws, f"E{r}", bez, b=bold, **cb)
        put(ws, f"F{r}", f"=COUNT({rng})", b=bold, **cb)
        put(ws, f"G{r}", f'=IF(F{r}>0,B{r}/F{r},"")', b=bold, fmt="0.0%", **cb)
        put(ws, f"H{r}", f'=IF(F{r}>0,C{r}/F{r},"")', b=bold, fmt="0.0%", **cb)
        put(ws, f"I{r}", f'=IF(F{r}>0,D{r}/F{r},"")', b=bold, fmt="0.0%", **cb)
    put(ws, "A22", "% z platných odpovědí v řádku. „3 i 4“ = žák zakroužkoval 3 i 4 (v listu Odpovědi zapsán průměr "
        "3,5) – nepatří do 1–3 ani do 4–6, proto zvláštní sloupec. Jiná dvojí odpověď (např. 1,5 nebo 4,5) spadá "
        "celá do jedné skupiny a počítá se tam.", sz=8, i=True, h="general", v="top", wrap=True, border=False)
    ws.merge_cells("A22:I22")
    put(ws, "A24", "Otázka 7 – za kým by žák šel s problémem (lze zvolit více možností)", b=True, border=False, **nb)
    put(ws, "A25", "Možnost", b=True, fill=FILL_HEAD, h="left", v="center", wrap=True)
    for c, hd in zip("BCD", ["počet žáků", "% žáků (z počtu respondentů)", "% ze všech označení a–e"]):
        put(ws, f"{c}25", hd, b=True, fill=FILL_HEAD, h="center", v="center", wrap=True)
    for k, txt in enumerate(OT7_MOZNOSTI):
        r = 26 + k
        col = ["AI", "AJ", "AK", "AL", "AM"][k]
        put(ws, f"A{r}", txt, **nb)
        put(ws, f"B{r}", f"=COUNTIF({O(col)},1)", **cb)
        put(ws, f"C{r}", f"=B{r}/$B$3", fmt="0.0%", **cb)
        put(ws, f"D{r}", f'=IF($B$31>0,B{r}/$B$31,"")', fmt="0.0%", **cb)
    put(ws, "A31", "Celkem označení a–e", b=True, **nb)
    put(ws, "B31", "=SUM(B26:B30)", b=True, **cb)
    put(ws, "C31", None, b=True, fmt="0.0%", **cb)
    put(ws, "D31", "=SUM(D26:D30)", b=True, fmt="0.0%", **cb)
    for r, txt, f in [(32, "Žáci bez volby a–e (dopsali „nikdo“ / „za nikým“)", f"=COUNTIF({O('AN')},0)"),
                      (33, "Žáci bez odpovědi (ot.7 prázdná)", f"=$B$3-COUNT({O('AN')})"),
                      (34, "Žáci, kteří zvolili 2 a více možností", f'=COUNTIF({O("AN")},">1")')]:
        put(ws, f"A{r}", txt, **nb)
        put(ws, f"B{r}", f, **cb)
        put(ws, f"C{r}", f"=B{r}/$B$3", fmt="0.0%", **cb)
        put(ws, f"D{r}", None, fmt="0.0%", **cb)
    put(ws, "A35", "„% žáků“ = kolik procent respondentů danou možnost zakroužkovalo; protože šlo zvolit více "
        "možností, součet je přes 100 %. „% ze všech označení“ = podíl možnosti na všech zakroužkovaných "
        "možnostech (součet 100 %). Kódování podle sl. AI–AM listu Odpovědi; sporné případy v listu Nejistoty "
        "přepisu.", sz=8, i=True, h="general", v="top", wrap=True, border=False)
    ws.merge_cells("A35:I35")
    ws.column_dimensions["A"].width = 52.0
    ws.column_dimensions["B"].width = 13.0
    for r, hgt in {1: 18.0, 3: 15.0, 5: 15.0, 6: 35.05, 12: 25.5, 14: 15.0, 15: 23.85, 22: 25.5, 24: 15.0,
                   25: 35.05, 35: 36.75}.items():
        ws.row_dimensions[r].height = hgt
    for r in list(range(7, 12)) + list(range(16, 22)) + list(range(26, 35)):
        ws.row_dimensions[r].height = 15.0

    # ------------------------------------------------------------- Nejistoty přepisu
    ws = ws_nej
    put(ws, "A1", "Žák (dotazník)", b=True, fill=FILL_HEAD, **nb)
    put(ws, "B1", "Co je v dotazníku a jak bylo zapsáno", b=True, fill=FILL_HEAD, **nb)
    ws.row_dimensions[1].height = 15.0
    radky = [("Celá třída", p) for p in (t.poznamky or VYCHOZI_POZNAMKY_TRIDA)]
    nevyplnili = [z.jmeno for z in t.zaci if z.jmeno not in resp_set]
    if nevyplnili and not t.poznamky:
        radky.insert(0, ("Celá třída", "Dotazník nevyplnili (šedé řádky v archu): " + ", ".join(nevyplnili) + "."))
    radky += [(d.jmeno, d.poznamka) for d in dots if d.poznamka]
    if t.nejistoty is not None:
        radky = t.nejistoty
    for k, (a, b_) in enumerate(radky, start=2):
        put(ws, f"A{k}", a, h="general", v="top", wrap=False, border=False)
        put(ws, f"B{k}", b_, h="general", v="top", wrap=True, border=False)
        ws.row_dimensions[k].height = _row_height(b_, 135)
    ws.column_dimensions["A"].width = 22.0
    ws.column_dimensions["B"].width = 120.0

    for w in wb.worksheets:
        w.page_margins.left = w.page_margins.right = 0.75
    wb.calculation.fullCalcOnLoad = True
    wb.save(out_path)
    return out_path


# ---------------------------------------------------------------------------
# Vstupní šablona
# ---------------------------------------------------------------------------
SABLONA_ODP = (ODP_HLAVICKA[:31]
               + ["Ot.7 a) třídní učitel (1)", "Ot.7 b) výchovný poradce (1)", "Ot.7 c) metodik prevence (1)",
                  "Ot.7 d) školní psycholog (1)", "Ot.7 e) někdo jiný (1)"])


def uloz_do_sablony(t, path, zvyraznit=(), poznamky_seznam=None):
    """Zapíše data třídy do vstupní šablony. zvyraznit = jména respondentů se spornými místy."""
    from openpyxl.styles import PatternFill as _PF
    warn = _PF("solid", fgColor="FFFFF2CC")
    vytvor_sablonu(path, radku=max(35, len(t.dotazniky) + 5), seznam_radku=max(40, len(t.zaci)))
    wb = openpyxl.load_workbook(path)
    wb["Třída"]["B1"] = t.nazev or None
    wb["Třída"]["B2"] = t.datum or None
    wb["Třída"]["B3"] = t.celkem or len(t.zaci)
    sz = wb["Seznam"]
    for i, z in enumerate(t.zaci, start=2):
        if z.jmeno != kod_text(i - 1):
            sz.cell(i, 2, z.jmeno)
        sz.cell(i, 3, z.pohlavi)
        if poznamky_seznam and poznamky_seznam.get(z.jmeno):
            sz.cell(i, 2).fill = warn
            sz.cell(i, 4, poznamky_seznam[z.jmeno])
    od = wb["Odpovědi"]
    for r, d in enumerate(t.dotazniky, start=2):
        vals = ([None, d.jmeno] + d.ot1 + d.ot2 + [d.ot3] + d.ot4 + d.ot5 + d.ot6k + d.ot6z
                + [d.ot7, d.poznamka] + d.ot7kod)
        for c, v in enumerate(vals, start=1):
            od.cell(r, c, v)
            if d.jmeno in zvyraznit:
                od.cell(r, c).fill = warn
    poz = wb["Poznámky"]
    for i, p in enumerate(t.poznamky, start=2):
        poz.cell(i, 1, p)
    wb.save(path)
    return path


def vytvor_sablonu(path, radku=35, seznam_radku=40):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Návod"
    navod = [
        ("Vstupní šablona – sociometrie B-3", 14, True),
        ("", 10, False),
        ("1) List „Třída“: vyplňte název třídy, datum administrace a (nepovinně) celkový počet žáků.", 10, False),
        ("2) List „Seznam“: všichni žáci třídy, i ti, kteří dotazník nevyplnili. Formát „Příjmení Jméno“.", 10, False),
        ("    ANONYMNĚ: jména nevyplňujte a v Odpovědích používejte kódy (např. „Žák 05“ nebo jen „5“).", 10, False),
        ("    Pak vyplňte na listu Třída celkový počet žáků (určí, kolik kódů patří do třídy).", 10, False),
        ("    Pohlaví: ch / d (nepovinné; aplikace podle něj může seřadit chlapce a dívky).", 10, False),
        ("    Pořadí řádků = čísla žáků v archu (pokud v aplikaci nezvolíte automatické řazení).", 10, False),
        ("3) List „Odpovědi“: jeden řádek = jeden dotazník. Jméno přesně podle seznamu.", 10, False),
        ("    Ot.1, Ot.2, Ot.6: jména spolužáků přesně podle seznamu; víc jmen v jedné kolonce oddělte středníkem.", 10, False),
        ("    Ot.3: písmeno a–e. Ot.4: ano / ne. Ot.5: číslo 1–6 (zakroužkováno 3 i 4 = 3,5). Prázdné = bez odpovědi.", 10, False),
        ("    Ot.7: popis (např. „a, d, e (ředitel)“). Sloupce AF–AJ (1 = zvoleno) můžete nechat prázdné –", 10, False),
        ("    aplikace je pak odvodí z písmen a–e v popisu (text v závorce se ignoruje).", 10, False),
        ("    Poznámka k přepisu: sporná místa – přenesou se do listu „Nejistoty přepisu“.", 10, False),
        ("4) List „Poznámky“ (nepovinný): obecné poznámky ke třídě. Když je prázdný, použijí se výchozí.", 10, False),
        ("5) Uložte a spusťte aplikaci (Spustit.bat) – vyberte tento soubor a klikněte na „Vytvořit arch“.", 10, False),
    ]
    for i, (txt, sz, b) in enumerate(navod, start=1):
        ws.cell(i, 1, txt).font = font(sz, b)
    ws.column_dimensions["A"].width = 120

    ws = wb.create_sheet("Třída")
    for i, (lab, val) in enumerate([("Třída", ""), ("Datum administrace", ""), ("Celkový počet žáků", "")], 1):
        ws.cell(i, 1, lab).font = font(10, True)
        c = ws.cell(i, 2, val or None)
        c.font = font(10, color=BLUE)
        c.border = BORDER
    ws["C2"] = "např. 4. 11. 2026"
    ws["C3"] = "nepovinné – jinak počet jmen v seznamu"
    ws["C2"].font = ws["C3"].font = font(8, i=True)
    ws.column_dimensions["A"].width = 22
    ws.column_dimensions["B"].width = 20

    ws = wb.create_sheet("Seznam")
    for ci, hd in enumerate(["Kód", "Příjmení Jméno (pro anonymní vstup nechte prázdné)", "Pohlaví (ch/d)"], 1):
        put(ws, f"{L(ci)}1", hd, b=True, fill=FILL_HEAD, h="center", v="center", wrap=True)
    for r in range(2, seznam_radku + 2):
        ws.cell(r, 1, kod_text(r - 1)).border = BORDER
        for ci in (2, 3):
            c = ws.cell(r, ci)
            c.font = font(10, color=BLUE)
            c.border = BORDER
    ws.column_dimensions["B"].width = 28
    ws.column_dimensions["C"].width = 14
    ws.freeze_panes = "A2"

    ws = wb.create_sheet("Odpovědi")
    for ci, hd in enumerate(SABLONA_ODP, 1):
        put(ws, f"{L(ci)}1", hd, b=True, fill=FILL_HEAD, h="center", v="center", wrap=True)
    for r in range(2, radku + 2):
        for ci in range(1, len(SABLONA_ODP) + 1):
            c = ws.cell(r, ci)
            c.border = BORDER
            if ci >= 3:
                c.font = font(10, color=BLUE)
    for col, w in {"A": 5, "B": 22, "C": 16, "D": 16, "E": 16, "F": 16, "G": 16, "H": 16, "I": 6,
                   "AD": 16, "AE": 50}.items():
        ws.column_dimensions[col].width = w
    for ci in range(20, 30):
        ws.column_dimensions[L(ci)].width = 16
    ws.row_dimensions[1].height = 60
    ws.freeze_panes = "C2"
    from openpyxl.worksheet.datavalidation import DataValidation
    dv4 = DataValidation(type="list", formula1='"ano,ne"', allow_blank=True)
    dv3 = DataValidation(type="list", formula1='"a,b,c,d,e"', allow_blank=True, showErrorMessage=False)
    dv5 = DataValidation(type="decimal", operator="between", formula1="1", formula2="6", allow_blank=True)
    for dv in (dv3, dv4, dv5):
        ws.add_data_validation(dv)
    dv3.add(f"I2:I{radku+1}")
    dv4.add(f"J2:N{radku+1}")
    dv5.add(f"O2:S{radku+1}")

    ws = wb.create_sheet("Poznámky")
    put(ws, "A1", "Obecné poznámky ke třídě (každá na vlastní řádek; nepovinné)", b=True, fill=FILL_HEAD, h="general",
        v="bottom", wrap=False)
    ws.column_dimensions["A"].width = 140
    wb.active = 1
    wb.save(path)
    return path


# ---------------------------------------------------------------------------
# Hlavní běh
# ---------------------------------------------------------------------------
def serad_seznam(t):
    """Chlapci, pak dívky (pokud je pohlaví vyplněno), uvnitř česky abecedně."""
    rank = {"ch": 0, "d": 1, None: 2}
    t.zaci.sort(key=lambda z: (rank.get(z.pohlavi, 2), cz_key(z.jmeno)))


def anonymizuj(t):
    """Nahradí jména žáků kódy „Žák 01“… ve všech datech třídy. Vrací [(kód, jméno)]."""
    sirka = max(2, len(str(len(t.zaci))))
    klic = [(f"Žák {i + 1:0{sirka}d}", z.jmeno) for i, z in enumerate(t.zaci)]
    nahrady = []
    for kod, jm in klic:
        casti = jm.split(" ")
        nahrady.append((jm, kod))
        if len(casti) >= 2:
            nahrady.append((" ".join(casti[1:]) + " " + casti[0], kod))  # Jméno Příjmení
    # samotná příjmení až po celých jménech; jen ta, která nosí jediný žák
    prijmeni = [jm.split(" ")[0] for _, jm in klic]
    for kod, jm in klic:
        p = jm.split(" ")[0]
        if prijmeni.count(p) == 1 and len(p) > 2:
            nahrady.append((p, kod))
    nahrady.sort(key=lambda x: -len(x[0]))
    # zbylé samostatné části jmen (křestní jména, příjmení sdílená více žáky) -> [jméno]
    zbytky = sorted({w for _, jm in klic for w in jm.split(" ") if len(w) > 1}, key=len, reverse=True)
    import difflib
    zbytky_nd = [_bez_diakritiky(w) for w in zbytky if len(w) >= 4 and not re.fullmatch(r"\d+", w)]

    def sub(v):
        if not isinstance(v, str):
            return v
        for co, cim in nahrady:
            v = re.sub(r"(?<![\wÀ-ž])" + re.escape(co) + r"(?![\wÀ-ž])", cim, v)
        for w in zbytky:
            v = re.sub(r"(?<![\wÀ-ž])" + re.escape(w) + r"(?![\wÀ-ž])", "[jméno]", v)
        # skloňované tvary (Halvovi, Lemfelda, Matějem…)
        for w in zbytky:
            stem = w[:-1] if w[-1].lower() in "aáeéěiíoóuúůyý" else w
            if len(stem) >= 4:
                v = re.sub(r"(?<![\wÀ-ž])" + re.escape(stem) + r"[a-zá-ž]{1,4}(?![\wÀ-ž])", "[jméno]", v)
        # varianty a překlepy (Sklenar, Horvát, Sebastinan…): slovo s velkým písmenem podobné jménu
        def fuzzy(m):
            if not m.group(0)[0].isupper():
                return m.group(0)
            w = _bez_diakritiky(m.group(0))
            for z in zbytky_nd:
                if abs(len(w) - len(z)) <= 3 and (
                        difflib.SequenceMatcher(None, w, z).ratio() >= 0.8
                        or (len(z) >= 5 and w.startswith(z[:-1]))):
                    return "[jméno]"
            return m.group(0)
        return re.sub(r"(?<![\wÀ-ž])[A-ZÀ-Ž][\wÀ-ž]{3,}", fuzzy, v)

    mapa = dict((jm, kod) for kod, jm in klic)
    for z in t.zaci:
        z.jmeno = mapa[z.jmeno]
    for d in t.dotazniky:
        d.jmeno = mapa.get(d.jmeno, sub(d.jmeno))
        d.ot1 = [sub(x) for x in d.ot1]
        d.ot2 = [sub(x) for x in d.ot2]
        d.ot6k = [sub(x) for x in d.ot6k]
        d.ot6z = [sub(x) for x in d.ot6z]
        d.ot7 = sub(d.ot7)
        d.poznamka = sub(d.poznamka)
    t.poznamky = [sub(p) for p in t.poznamky]
    if t.nejistoty is not None:
        t.nejistoty = [(sub(a), sub(b)) for a, b in t.nejistoty]
    t.text_ot4 = sub(t.text_ot4)
    t.text_poradi = sub(t.text_poradi)
    return klic


def uloz_klic_anonymizace(klic, path, trida):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Klíč"
    put(ws, "A1", f"Převodní klíč – třída {trida} (NESDÍLET, uchovávat odděleně od archu)", b=True, border=False)
    put(ws, "A3", "Kód", b=True, fill=FILL_HEAD)
    put(ws, "B3", "Jméno žáka", b=True, fill=FILL_HEAD)
    for i, (kod, jm) in enumerate(klic, start=4):
        put(ws, f"A{i}", kod)
        put(ws, f"B{i}", jm)
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 30
    wb.save(path)


def vystup_cesta(t, vstup, slozka=None):
    nazev = re.sub(r'[\\/:*?"<>|]', "-", t.nazev or os.path.splitext(os.path.basename(vstup))[0])
    slozka = slozka or os.path.dirname(os.path.abspath(vstup))
    return os.path.join(slozka, f"Vyhodnocovací arch B-3 – {nazev}.xlsx")


def zpracuj(vstup, vystup=None, seradit=False, log=print, anonym=False):
    t = nacti_vstup(vstup)
    if seradit:
        serad_seznam(t)
    chyby, var = zkontroluj(t)
    klic = None
    if anonym and not chyby:
        klic = anonymizuj(t)
    log(f"Třída: {t.nazev or '?'}   žáků v seznamu: {len(t.zaci)}   vyplněných dotazníků: {len(t.dotazniky)}")
    for v in var:
        log("UPOZORNĚNÍ: " + v)
    if chyby:
        for c in chyby:
            log("CHYBA: " + c)
        log("Arch nebyl vytvořen – opravte chyby ve vstupu.")
        return None
    out = vystup or vystup_cesta(t, vstup)
    if klic and not vystup:
        base, ext = os.path.splitext(out)
        out = base + " (anonym)" + ext
    if os.path.abspath(out) == os.path.abspath(vstup):
        base, ext = os.path.splitext(out)
        out = base + " (nový)" + ext
    vytvor_arch(t, out)
    log(f"Hotovo: {out}")
    if klic:
        kp = os.path.join(os.path.dirname(out), f"Klíč k anonymizaci – {t.nazev or 'třída'}.xlsx")
        uloz_klic_anonymizace(klic, kp, t.nazev)
        log(f"Převodní klíč (uchovejte odděleně, nesdílejte): {kp}")
        log("Volné texty (poznámky, ot.7) zkontrolujte – mohou obsahovat křestní jména nebo jména mimo třídu.")
    return out


def gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox, scrolledtext

    root = tk.Tk()
    root.title(f"Sociometrie B-3 – vyhodnocovací arch (v{VERZE})")
    root.geometry("760x480")
    path_var = tk.StringVar()
    sort_var = tk.BooleanVar(value=False)

    frm = tk.Frame(root, padx=12, pady=10)
    frm.pack(fill="both", expand=True)
    tk.Label(frm, text="Vstupní soubor (vyplněná šablona nebo hotový arch):").grid(row=0, column=0, sticky="w")
    tk.Entry(frm, textvariable=path_var, width=80).grid(row=1, column=0, sticky="we")

    def vyber():
        p = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")])
        if p:
            path_var.set(p)

    tk.Button(frm, text="Vybrat…", command=vyber).grid(row=1, column=1, padx=6)
    anon_var = tk.BooleanVar(value=False)
    chf = tk.Frame(frm)
    chf.grid(row=2, column=0, sticky="w", pady=6)
    tk.Checkbutton(chf, text="Seřadit seznam: chlapci, pak dívky, uvnitř abecedně", variable=sort_var).pack(side="left")
    tk.Checkbutton(chf, text="Anonymizovat (kódy místo jmen + samostatný klíč)", variable=anon_var).pack(
        side="left", padx=12)
    out = scrolledtext.ScrolledText(frm, height=18, wrap="word")
    out.grid(row=4, column=0, columnspan=2, sticky="nsew", pady=6)
    frm.columnconfigure(0, weight=1)
    frm.rowconfigure(4, weight=1)

    def log(msg):
        out.insert("end", msg + "\n")
        out.see("end")
        root.update_idletasks()

    def spust():
        p = path_var.get().strip()
        if not p or not os.path.exists(p):
            messagebox.showwarning("Sociometrie", "Vyberte vstupní soubor.")
            return
        out.delete("1.0", "end")
        try:
            res = zpracuj(p, seradit=sort_var.get(), log=log, anonym=anon_var.get())
        except PermissionError:
            log("CHYBA: Výstupní soubor je otevřený v Excelu – zavřete ho a zkuste znovu.")
            return
        except Exception as e:  # noqa
            log(f"CHYBA: {e}")
            return
        if res and messagebox.askyesno("Hotovo", "Arch byl vytvořen. Otevřít ho?"):
            os.startfile(res)

    def sablona():
        p = filedialog.asksaveasfilename(defaultextension=".xlsx", initialfile="Vstup B-3 – třída.xlsx",
                                         filetypes=[("Excel", "*.xlsx")])
        if p:
            vytvor_sablonu(p)
            log(f"Prázdná šablona uložena: {p}")
            path_var.set(p)
            if messagebox.askyesno("Šablona", "Šablona vytvořena. Otevřít ji pro vyplnění?"):
                os.startfile(p)

    bf = tk.Frame(frm)
    bf.grid(row=3, column=0, columnspan=2, sticky="w")
    tk.Button(bf, text="Vytvořit arch", command=spust, width=18, bg="#d8ecd8").pack(side="left")
    tk.Button(bf, text="Nová prázdná šablona…", command=sablona, width=22).pack(side="left", padx=8)

    # ---- Nadstavba: přepis skenů přes Claude API
    import threading
    lf = tk.LabelFrame(frm, text="Automatický přepis naskenovaných dotazníků (Claude API)", padx=8, pady=6)
    lf.grid(row=5, column=0, columnspan=2, sticky="we", pady=(4, 0))
    pdf_var = tk.StringVar()
    try:
        import prepis as P
        key_var = tk.StringVar(value=P.nacti_klic())
    except Exception:  # noqa
        P = None
        key_var = tk.StringVar()
    tk.Label(lf, text="Složka s PDF dotazníky:").grid(row=0, column=0, sticky="w")
    tk.Entry(lf, textvariable=pdf_var, width=60).grid(row=0, column=1, sticky="we")
    tk.Button(lf, text="Vybrat…", command=lambda: pdf_var.set(filedialog.askdirectory() or pdf_var.get())).grid(
        row=0, column=2, padx=6)
    tk.Label(lf, text="API klíč:").grid(row=1, column=0, sticky="w")
    tk.Entry(lf, textvariable=key_var, width=60, show="•").grid(row=1, column=1, sticky="we")
    tk.Label(lf, text="Seznam žáků se vezme z vybraného vstupního souboru výše (nepovinné, neodesílá se).",
             font=("Segoe UI", 8)).grid(row=2, column=1, sticky="w")
    anon_p_var = tk.BooleanVar(value=True)
    tk.Checkbutton(lf, text="Výsledek anonymně (kódy + samostatný klíč)", variable=anon_p_var).grid(
        row=3, column=1, sticky="e")
    lf.columnconfigure(1, weight=1)

    def log_ts(msg):
        root.after(0, log, msg)

    def prepsat():
        if P is None:
            messagebox.showerror("Přepis", "Chybí soubor prepis.py vedle aplikace.")
            return
        slozka = pdf_var.get().strip()
        if not slozka or not os.path.isdir(slozka):
            messagebox.showwarning("Přepis", "Vyberte složku s PDF dotazníky.")
            return
        klic = key_var.get().strip()
        if not klic:
            messagebox.showwarning("Přepis", "Zadejte API klíč (console.anthropic.com → API Keys).")
            return
        P.uloz_klic(klic)
        seznam = path_var.get().strip() or None
        if seznam and not os.path.exists(seznam):
            seznam = None
        n = len([f for f in os.listdir(slozka) if f.lower().endswith(".pdf")])
        nahled = os.path.join(slozka, "Náhled zakrytí jmen.png")
        try:
            P.nahled_zakryti(slozka, nahled)
            os.startfile(nahled)
        except Exception as e:  # noqa
            messagebox.showerror("Přepis", f"Náhled se nepodařilo vytvořit: {e}")
            return
        if not messagebox.askyesno("Kontrola zakrytí", "Otevřel se náhled horní části dotazníků tak, jak se odešlou.\n\n"
                                   "Je u všech zakryté jméno žáka a zároveň vidět odpovědi otázky 1?"):
            log("Přepis zrušen. Pokud zakrytí nesedí, dejte vědět – oblast se dá upravit (MASKA v prepis.py).")
            return
        if not messagebox.askyesno("Přepis", f"Odeslat {n} dotazníků k přepisu do Claude API?\n"
                                             f"Cena je přibližně 0,05–0,15 USD za dotazník."):
            return
        vystup = os.path.join(slozka, f"Vstup B-3 – {os.path.basename(os.path.normpath(slozka))} (předvyplněno).xlsx")
        out.delete("1.0", "end")

        def run():
            try:
                P.prepis_slozky(slozka, vystup, seznam_xlsx=seznam, api_key=klic, log=log_ts,
                                anonym=anon_p_var.get())
                root.after(0, lambda: (path_var.set(vystup),
                                       messagebox.askyesno("Hotovo", "Předvyplněná šablona je hotová. Otevřít ji ke kontrole?")
                                       and os.startfile(vystup)))
            except Exception as e:  # noqa
                log_ts(f"CHYBA: {e}")

        threading.Thread(target=run, daemon=True).start()

    tk.Button(lf, text="Přepsat skeny", command=prepsat, width=18, bg="#dde6f5").grid(row=3, column=1, sticky="w",
                                                                                   pady=4)
    root.geometry("800x640")
    root.mainloop()


def main(argv):
    if not argv:
        gui()
        return 0
    if argv[0] in ("-h", "--help"):
        print(__doc__)
        return 0
    if argv[0] == "--prepis":
        import prepis as P
        slozka = argv[1]
        seznam = argv[argv.index("--seznam") + 1] if "--seznam" in argv else None
        out = (argv[argv.index("-o") + 1] if "-o" in argv else
               os.path.join(slozka, f"Vstup B-3 – {os.path.basename(os.path.normpath(slozka))} (předvyplněno).xlsx"))
        nahled = P.nahled_zakryti(slozka, os.path.join(slozka, "Náhled zakrytí jmen.png"))
        print(f"Náhled zakrytí jmen: {nahled}")
        if "--ano" not in argv and input("Je u všech zakryté jméno a vidět odpovědi ot.1? [a/n] ").strip().lower() != "a":
            print("Přepis zrušen.")
            return 1
        P.prepis_slozky(slozka, out, seznam_xlsx=seznam, api_key=P.nacti_klic(), anonym="--jmena" not in argv)
        return 0
    if argv[0] == "--sablona":
        p = argv[1] if len(argv) > 1 else "Vstup B-3 – šablona.xlsx"
        vytvor_sablonu(p)
        print("Šablona:", p)
        return 0
    vstup = argv[0]
    vystup = None
    seradit = "--seradit" in argv
    if "-o" in argv:
        vystup = argv[argv.index("-o") + 1]
    return 0 if zpracuj(vstup, vystup, seradit, anonym="--anonym" in argv) else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
