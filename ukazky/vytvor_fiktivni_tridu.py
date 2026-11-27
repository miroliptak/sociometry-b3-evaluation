# -*- coding: utf-8 -*-
"""
Vytvoří ukázkové soubory z VYMYŠLENÉ třídy (žádná skutečná data):
  - Ukázka – vyplněná vstupní šablona (fiktivní třída).xlsx
  - Ukázka – vyhodnocovací arch B-3 (fiktivní třída).xlsx
  - Ukázka – vyhodnocovací arch B-3 (fiktivní třída, anonymizovaný).xlsx

Spuštění ze složky aplikace:  py ukazky/vytvor_fiktivni_tridu.py
"""
import os
import random
import sys

TU = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(TU))
import sociometrie as S  # noqa: E402

CHLAPCI = ["Adámek Filip", "Bartoš Lukáš", "Beneš Matyáš", "Cibulka Jonáš", "Dlouhý Vojtěch", "Fiala Kryštof",
           "Hájek Tobiáš", "Chalupa Šimon", "Jelínek Dominik", "Kovář Patrik", "Lukeš Václav", "Mareš Kristián",
           "Pokorný Radim", "Říha Bořek"]
DIVKY = ["Bartošová Ema", "Doležalová Karolína", "Hrubá Natálie", "Kolářová Sofie", "Malá Viktorie",
         "Navrátilová Rozálie", "Šimková Adéla", "Urbanová Lenka", "Vaňková Julie", "Zelenková Bára"]


def fiktivni_trida(seed=7):
    rnd = random.Random(seed)
    t = S.Trida()
    t.nazev, t.datum = "Ukázková třída 7.B", "15. 10. 2026"
    t.zaci = [S.Zak(j, "ch") for j in CHLAPCI] + [S.Zak(j, "d") for j in DIVKY]
    S.serad_seznam(t)
    jmena = [z.jmeno for z in t.zaci]
    nevyplnili = {"Lukeš Václav", "Malá Viktorie", "Říha Bořek"}
    # „oblíbení“ a „odmítaní“ žáci, aby výsledky vypadaly realisticky
    obl = ["Fiala Kryštof", "Kolářová Sofie", "Hájek Tobiáš", "Šimková Adéla"]
    odm = ["Kovář Patrik", "Mareš Kristián", "Zelenková Bára"]

    def vyber(kdo, preferovat, n=3):
        kandid = [j for j in jmena if j != kdo]
        vaha = [4 if j in preferovat else 1 for j in kandid]
        out = []
        while len(out) < n:
            j = rnd.choices(kandid, vaha)[0]
            if j not in out:
                out.append(j)
        return out

    for z in t.zaci:
        if z.jmeno in nevyplnili:
            continue
        d = S.Dotaznik()
        d.jmeno = z.jmeno
        stejne = [j for j in jmena if t.zaci[jmena.index(j)].pohlavi == z.pohlavi]
        d.ot1 = vyber(z.jmeno, obl + stejne)
        d.ot2 = vyber(z.jmeno, odm)
        if rnd.random() < 0.15:
            d.ot2[2] = None
        d.ot3 = rnd.choices("abcde", [2, 6, 3, 1, 1])[0]
        d.ot4 = [rnd.choices(["ano", "ne"], [3, 7])[0], rnd.choices(["ano", "ne"], [4, 6])[0],
                 rnd.choices(["ano", "ne"], [6, 4])[0], rnd.choices(["ano", "ne"], [8, 2])[0],
                 rnd.choices(["ano", "ne"], [6, 4])[0]]
        d.ot5 = [rnd.choices([1, 2, 3, 4, 5, 6], [5, 5, 3, 2, 1, 1])[0] for _ in range(5)]
        ostatni = [j for j in jmena if j != z.jmeno]
        d.ot6k = [rnd.choice(ostatni + [j for j in obl if j != z.jmeno] * 2) for _ in range(5)]
        d.ot6z = [rnd.choice([j for j in odm if j != z.jmeno] + [None, None]) for _ in range(5)]
        volby = sorted(rnd.sample("abcde", rnd.choice([1, 1, 2])))
        d.ot7 = ", ".join(volby) + (" (rodiče)" if "e" in volby else "")
        d.ot7kod = [1 if x in volby else None for x in "abcde"]
        t.dotazniky.append(d)
    # několik typických sporných míst
    d = t.dotazniky[2]
    d.ot5[3] = 3.5
    d.poznamka = "Ot.5 ř.4: zakroužkována 3 i 4 – zapsáno 3,5."
    d = t.dotazniky[5]
    d.ot4[0] = None
    d.poznamka = "Ot.4 ř.1: nic nezakroužkováno – bez odpovědi."
    d = t.dotazniky[9]
    d.ot1[2] = d.ot1[2] + "; " + next(j for j in obl if j not in d.ot1 and j != d.jmeno)
    d.poznamka = "Ot.1 3. místo: dvě jména – obě započtena 1 bodem."
    t.poznamky = ["Vymyšlená třída pro ukázku – jména ani odpovědi nepatří skutečným žákům."] + \
        list(S.VYCHOZI_POZNAMKY_TRIDA)
    return t


if __name__ == "__main__":
    t = fiktivni_trida()
    S.uloz_do_sablony(t, os.path.join(TU, "Ukázka – vyplněná vstupní šablona (fiktivní třída).xlsx"))
    S.vytvor_arch(fiktivni_trida(), os.path.join(TU, "Ukázka – vyhodnocovací arch B-3 (fiktivní třída).xlsx"))
    ta = fiktivni_trida()
    S.anonymizuj(ta)
    S.vytvor_arch(ta, os.path.join(TU, "Ukázka – vyhodnocovací arch B-3 (fiktivní třída, anonymizovaný).xlsx"))
    print("Hotovo:", len(t.zaci), "žáků,", len(t.dotazniky), "dotazníků")
