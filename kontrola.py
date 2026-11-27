# -*- coding: utf-8 -*-
"""
Nezávislá kontrola výsledků archu B-3.

Spočítá hlavní arch (Arch B-3) přímo v Pythonu – nezávisle na vzorcích v Excelu – a porovná
výsledek s hodnotami, které spočítal Excel. Postup:
  1. Vytvořte arch aplikací.
  2. Otevřete ho v Excelu a uložte (Excel tím uloží spočítané hodnoty).
  3. Spusťte:  py kontrola.py "Vyhodnocovací arch B-3 – třída.xlsx"
Jako hotový arch lze zkontrolovat i arch vytvořený dříve ručně nebo jinou verzí aplikace.
"""
import sys

import openpyxl

import sociometrie as S


def _tokens(v):
    return [p.strip().lower() for p in S.split_names(v)] if isinstance(v, str) else []


def obsahuje(v, jmeno, presne=True):
    """Je žák `jmeno` uveden v buňce `v`? presne=True: celé jméno (položka oddělená středníkem),
    presne=False: kdekoli jako část textu (původní chování vzorců)."""
    if not isinstance(v, str) or not v:
        return False
    if presne:
        return jmeno.lower() in _tokens(v)
    return jmeno.lower() in v.lower()


def prepocitej(t, presne=True):
    """Vrátí {jméno: {sloupec: hodnota}} pro list Arch B-3 (sloupce A–C, E–J, N–X)."""
    dots = {d.jmeno: d for d in t.dotazniky}
    poradi = [d.jmeno for d in sorted(t.dotazniky, key=lambda d: [z.jmeno for z in t.zaci].index(d.jmeno))]
    out = {}
    for z in t.zaci:
        n = z.jmeno
        r = {}
        d = dots.get(n)
        if d:
            nums = [x for x in d.ot5 if isinstance(x, (int, float))]
            r["A"] = sum(nums) if nums else ""
            r["B"] = d.ot3 or ""
            r["C"] = ((d.ot4[0] == "ne") + (d.ot4[1] == "ne") + (d.ot4[2] == "ano") + (d.ot4[3] == "ano")
                      + (d.ot4[4] == "ano"))
        else:
            r["A"] = r["B"] = r["C"] = ""
        for key, sloty, orb, body in (("kl", "ot1", "E", "T"), ("zap", "ot2", "N", "U")):
            pts = []
            for jm in poradi:
                q = dots[jm]
                hits = [w for w, v in zip((3, 2, 1), getattr(q, sloty)) if obsahuje(v, n, presne)]
                pts.append(sum(hits) / len(hits) if hits else 0)
            r[orb] = sum(1 for p in pts if p > 0)
            r["_" + key] = sum(pts)
        for cols, attr in (("FGHIJ", "ot6k"), ("OPQRS", "ot6z")):
            for k, c in enumerate(cols):
                r[c] = sum(1 for q in t.dotazniky if obsahuje(getattr(q, attr)[k], n, presne))
        r["T"] = r["_kl"] + sum(r[c] for c in "FGHIJ")
        r["U"] = r["_zap"] + sum(r[c] for c in "OPQRS")
        r["V"] = r["T"] + r["U"]
        r["W"] = r["T"] - r["U"]
        out[n] = r
    ws = sorted((r["W"] for r in out.values()), reverse=True)
    for r in out.values():
        r["X"] = ws.index(r["W"]) + 1
    return out


SLOUPCE = "ABCEFGHIJNOPQRSTUVWX"


def porovnej(arch_path, presne=True, log=print):
    """Porovná hodnoty uložené Excelem s nezávislým výpočtem. Vrací počet rozdílů,
    nebo None, pokud arch neobsahuje spočítané hodnoty."""
    t = S.nacti_vstup(arch_path)
    vypocet = prepocitej(t, presne)
    ws = openpyxl.load_workbook(arch_path, data_only=True)["Arch B-3"]
    if ws["T7"].value is None and ws["L7"].value:
        log("Arch neobsahuje spočítané hodnoty – otevřete ho v Excelu, uložte a spusťte kontrolu znovu.")
        return None
    rozdily = 0
    for i, z in enumerate(t.zaci):
        row = 7 + i
        for c in SLOUPCE:
            excel = ws[f"{c}{row}"].value
            ocek = vypocet[z.jmeno][c]
            e = "" if excel is None else excel
            same = (abs(float(e) - float(ocek)) < 1e-9) if isinstance(e, (int, float)) and isinstance(ocek, (int, float)) \
                else str(e).strip().lower() == str(ocek).strip().lower()
            if not same:
                rozdily += 1
                log(f"  Rozdíl {c}{row} ({z.jmeno}): Excel = {excel!r}, kontrolní výpočet = {ocek!r}")
    log(f"Zkontrolováno {len(t.zaci)} žáků × {len(SLOUPCE)} sloupců: "
        + ("vše souhlasí." if rozdily == 0 else f"{rozdily} rozdílů."))
    return rozdily


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)
    presne = "--cast-textu" not in sys.argv
    sys.exit(0 if porovnej(sys.argv[1], presne) == 0 else 1)
