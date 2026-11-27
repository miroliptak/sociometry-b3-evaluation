# -*- coding: utf-8 -*-
"""
Automatické testy (jen vymyšlená data, žádné skutečné osobní údaje).

Spuštění ze složky aplikace:
    py -m unittest discover tests -v

Test výpočtu v tabulkovém procesoru se spustí, pokud je nainstalovaný LibreOffice
(arch se v něm přepočítá a výsledky se porovnají s ručně spočítanými hodnotami).
"""
import glob
import os
import shutil
import subprocess
import sys
import tempfile
import unittest

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import openpyxl  # noqa: E402

import kontrola as K  # noqa: E402
import sociometrie as S  # noqa: E402

JMENA = ["Novák Jan", "Novák Jana", "Dvořáková Eva", "Malý Petr", "Chládek Ondřej"]


def ukazkova_trida():
    """Malá vymyšlená třída se záludnostmi: jméno obsažené v jiném jméně, stejné jméno na dvou
    místech, víc jmen v jedné kolonce, text navíc u jména, žák bez dotazníku, dvojí odpověď v ot.5."""
    t = S.Trida()
    t.nazev, t.datum = "TEST", "1. 9. 2026"
    t.zaci = [S.Zak(j) for j in JMENA]

    def dot(jmeno, ot1=(None,) * 3, ot2=(None,) * 3, ot3=None, ot4=(None,) * 5, ot5=(None,) * 5,
            ot6k=(None,) * 5, ot6z=(None,) * 5, ot7=None, kod=(None,) * 5):
        d = S.Dotaznik()
        d.jmeno, d.ot1, d.ot2, d.ot3 = jmeno, list(ot1), list(ot2), ot3
        d.ot4, d.ot5, d.ot6k, d.ot6z, d.ot7, d.ot7kod = list(ot4), list(ot5), list(ot6k), list(ot6z), ot7, list(kod)
        return d

    t.dotazniky = [
        dot("Novák Jan", ot1=("Novák Jana", "Malý Petr", None), ot2=("Chládek Ondřej", None, None), ot3="b",
            ot4=("ne", "ne", "ano", "ano", "ano"), ot5=(1, 2, 3, 2, 1),
            ot6k=("Novák Jana; Malý Petr", None, None, None, None), ot6z=("Chládek Ondřej", None, None, None, None),
            ot7="a", kod=(1, None, None, None, None)),
        dot("Novák Jana", ot1=("Novák Jan", "Novák Jan", "Dvořáková Eva"), ot3="a",
            ot4=("ano", "ne", "ano", "ne", "ano"), ot5=(3.5, 3, 3, 3, 3)),
        dot("Dvořáková Eva", ot1=("Novák Jana", None, None), ot2=("Novák Jan", "Chládek Ondřej", None)),
        dot("Malý Petr", ot1=("Novák Jan; Chládek Ondřej", "Dvořáková Eva", "Novák Jana (někdy)"),
            ot4=("ne", "ano", "ano", "ano", "ne"), ot5=(2, 2, 2, 2, 2),
            ot6k=(None, None, "Novák Jan", None, None)),
    ]
    return t


# Ručně spočítané výsledky listu Arch B-3 pro ukazkova_trida()
OCEKAVANO = {
    #                 A      C  E  N  T    U  V    W    X
    "Novák Jan":      (9,    5, 2, 1, 6.5, 3, 9.5, 3.5, 2),
    "Novák Jana":     (15.5, 3, 2, 0, 7,   0, 7,   7,   1),
    "Dvořáková Eva":  ("",   0, 2, 0, 3,   0, 3,   3,   3),
    "Malý Petr":      (10,   3, 1, 0, 3,   0, 3,   3,   3),
    "Chládek Ondřej": ("",   "", 1, 2, 3,   6, 9,  -3,   5),
}
SL = "ACENTUVWX"


def najdi_libreoffice():
    for p in [os.environ.get("SOFFICE", ""), shutil.which("soffice") or "",
              r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
              "/usr/bin/soffice", "/Applications/LibreOffice.app/Contents/MacOS/soffice"]:
        if p and os.path.exists(p):
            return p
    return None


class TestVypocet(unittest.TestCase):
    def test_kontrolni_vypocet_odpovida_rucnimu(self):
        v = K.prepocitej(ukazkova_trida(), presne=True)
        for jm, hodnoty in OCEKAVANO.items():
            for c, h in zip(SL, hodnoty):
                self.assertEqual(v[jm][c], h, f"{jm} sloupec {c}")

    def test_presne_porovnani_jmen(self):
        # „Novák Jan“ nesmí dostat body za volbu „Novák Jana“ (a naopak)
        self.assertFalse(K.obsahuje("Novák Jana", "Novák Jan"))
        self.assertTrue(K.obsahuje("Malý Petr; Novák Jan", "Novák Jan"))
        self.assertFalse(K.obsahuje("Novák Jana (někdy)", "Novák Jana"))
        # původní hledání části textu by chybně započetlo
        self.assertTrue(K.obsahuje("Novák Jana", "Novák Jan", presne=False))

    def test_vzorce_pouzivaji_presne_porovnani(self):
        with tempfile.TemporaryDirectory() as d:
            p = S.vytvor_arch(ukazkova_trida(), os.path.join(d, "a.xlsx"))
            wb = openpyxl.load_workbook(p)
            self.assertIn('";"&C$1&";"', wb["Volby ot1"]["C2"].value)
            self.assertTrue(wb["Arch B-3"]["F7"].value.startswith("=SUMPRODUCT("))
            self.assertEqual([ws.title for ws in wb.worksheets],
                             ["Arch B-3", "Odpovědi", "Volby ot1", "Volby ot2", "Souhrn třídy",
                              "Ot. 4, 5, 7 – procenta", "Nejistoty přepisu"])
            self.assertEqual(wb["Arch B-3"]["V5"].value, "výraznost ve třídě (Σ)")
            self.assertEqual(wb["Arch B-3"]["W5"].value, "oblíbenost (φ)")


@unittest.skipUnless(najdi_libreoffice(), "LibreOffice není nainstalovaný – přepočet vzorců se netestuje")
class TestVzorceVLibreOffice(unittest.TestCase):
    def test_vzorce_dají_rucne_spoctene_hodnoty(self):
        with tempfile.TemporaryDirectory() as d:
            src = S.vytvor_arch(ukazkova_trida(), os.path.join(d, "arch.xlsx"))
            out = os.path.join(d, "out")
            subprocess.run([najdi_libreoffice(), "--headless", "--norestore", "--convert-to", "xlsx",
                            "--outdir", out, src], check=True, capture_output=True, timeout=180)
            vysledek = glob.glob(os.path.join(out, "*.xlsx"))[0]
            ws = openpyxl.load_workbook(vysledek, data_only=True)["Arch B-3"]
            for i, jm in enumerate(JMENA):
                for c, h in zip(SL, OCEKAVANO[jm]):
                    v = ws[f"{c}{7 + i}"].value
                    v = "" if v is None else v
                    if isinstance(h, (int, float)) and h != "":
                        self.assertAlmostEqual(float(v), float(h), msg=f"{jm} {c}")
                    else:
                        self.assertEqual(v, h, f"{jm} {c}")
            self.assertEqual(ws["Y8"].value, "neempatický")          # Novák Jana: ř.1 ano, ř.2 ne
            self.assertEqual(ws["Y11"].value, "dotazník nevyplnil")  # Chládek Ondřej
            self.assertEqual(K.porovnej(vysledek, log=lambda m: None), 0)


class TestAnonymizace(unittest.TestCase):
    def test_zadne_jmeno_nezustane(self):
        t = ukazkova_trida()
        t.dotazniky[0].poznamka = "Ot.6: „Nováková“ přeškrtnuto, platí Malému; dopsáno Ondra Chládek."
        klic = S.anonymizuj(t)
        self.assertEqual(klic[0], ("Žák 01", "Novák Jan"))
        with tempfile.TemporaryDirectory() as d:
            p = S.vytvor_arch(t, os.path.join(d, "a.xlsx"))
            wb = openpyxl.load_workbook(p)
            casti = {w for j in JMENA for w in j.split()}
            for ws in wb.worksheets:
                for row in ws.iter_rows():
                    for c in row:
                        if isinstance(c.value, str):
                            for w in casti:
                                self.assertNotIn(w, c.value, f"{ws.title}!{c.coordinate}")

    def test_vysledky_se_anonymizaci_nemeni(self):
        t = ukazkova_trida()
        pred = K.prepocitej(t)
        klic = dict((jm, kod) for kod, jm in S.anonymizuj(t))
        po = K.prepocitej(t)
        for jm in JMENA:
            self.assertEqual({c: pred[jm][c] for c in SL}, {c: po[klic[jm]][c] for c in SL})


class TestSablona(unittest.TestCase):
    def test_anonymni_sablona_s_kody(self):
        with tempfile.TemporaryDirectory() as d:
            p = S.vytvor_sablonu(os.path.join(d, "s.xlsx"))
            wb = openpyxl.load_workbook(p)
            wb["Třída"]["B1"], wb["Třída"]["B3"] = "X", 4
            o = wb["Odpovědi"]
            o["B2"], o["C2"], o["D2"] = "Žák 01", "2", "žák 3"
            o["B3"], o["C3"] = "2", "Žák 01"
            wb.save(p)
            t = S.nacti_vstup(p)
            self.assertEqual([z.jmeno for z in t.zaci], ["Žák 01", "Žák 02", "Žák 03", "Žák 04"])
            self.assertEqual(t.dotazniky[0].ot1[:2], ["Žák 02", "Žák 03"])

    def test_sablona_tam_a_zpet(self):
        with tempfile.TemporaryDirectory() as d:
            t = ukazkova_trida()
            p = S.uloz_do_sablony(t, os.path.join(d, "s.xlsx"))
            t2 = S.nacti_vstup(p)
            self.assertEqual([z.jmeno for z in t2.zaci], JMENA)
            self.assertEqual(K.prepocitej(t2), K.prepocitej(ukazkova_trida()))


class TestPomocneFunkce(unittest.TestCase):
    def test_ot7_z_textu(self):
        self.assertEqual(S.ot7_z_textu("a, d, e (ředitel)"), [1, None, None, 1, 1])
        self.assertEqual(S.ot7_z_textu("f) nikdo (dopsáno)"), [None] * 5)
        self.assertEqual(S.ot7_z_textu("e (Matěj)"), [None, None, None, None, 1])

    def test_prirazeni_jmen(self):
        self.assertEqual(S.prirad_jmeno("Jan Novák", JMENA)[0], "Novák Jan")
        self.assertEqual(S.prirad_jmeno("Malý", JMENA)[0], "Malý Petr")
        self.assertEqual(S.prirad_jmeno("Dvorakova", JMENA)[0], "Dvořáková Eva")
        self.assertIsNone(S.prirad_jmeno("Novák", JMENA)[0])   # dva Novákové – nejednoznačné
        self.assertIsNone(S.prirad_jmeno("Svoboda", JMENA)[0])

    def test_kody(self):
        self.assertEqual(S.kod_cislo("Žák 05"), 5)
        self.assertEqual(S.kod_cislo("5"), 5)
        self.assertIsNone(S.kod_cislo("Novák Jan"))

    def test_ceske_razeni(self):
        self.assertEqual(sorted(["Chládek", "Horák", "Cibulka", "Čermák", "Šafář", "Svoboda"], key=S.cz_key),
                         ["Cibulka", "Čermák", "Horák", "Chládek", "Svoboda", "Šafář"])


if __name__ == "__main__":
    unittest.main()
