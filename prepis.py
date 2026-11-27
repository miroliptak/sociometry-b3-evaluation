# -*- coding: utf-8 -*-
"""
Nadstavba: automatický přepis naskenovaných dotazníků B-3 (PDF) přes Claude API.

Ochrana osobních údajů:
  - kolonka „Jméno“ v záhlaví 1. strany se před odesláním začerní (bílý obdélník),
  - seznam třídy ani názvy souborů se NEODESÍLAJÍ; model jen přečte, co je napsané,
    a přiřazení ke jménům ze seznamu proběhne lokálně na tomto počítači,
  - v anonymním režimu se výsledek uloží s kódy (Žák 01…) a převodní klíč zvlášť.
Jména spolužáků napsaná v odpovědích (ot.1, 2, 6) jsou obsahem dat – ta model vidět musí.

Výsledkem je PŘEDVYPLNĚNÁ vstupní šablona – sporná místa jsou žlutě, je nutné ji
zkontrolovat podle originálů a pak z ní vytvořit arch.
Vyžaduje knihovnu anthropic (py -m pip install anthropic) a API klíč.
"""
import base64
import concurrent.futures as cf
import io
import json
import os
import re

import sociometrie as S

MODEL = "claude-opus-5-5"
NASTAVENI = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "Sociometrie", "nastaveni.json")
# Oblast kolonky „Jméno“ na 1. straně (podíl šířky/výšky stránky) – ověřeno na skenech ze 4 tříd
MASKA = (0.0, 0.10, 0.56, 0.21)


# ---------------------------------------------------------------------------
# API klíč (jen na tomto počítači, v profilu uživatele)
# ---------------------------------------------------------------------------
def nacti_klic():
    if os.environ.get("ANTHROPIC_API_KEY"):
        return os.environ["ANTHROPIC_API_KEY"]
    try:
        with open(NASTAVENI, encoding="utf-8") as f:
            return json.load(f).get("api_key") or ""
    except (OSError, ValueError):
        return ""


def uloz_klic(klic):
    os.makedirs(os.path.dirname(NASTAVENI), exist_ok=True)
    with open(NASTAVENI, "w", encoding="utf-8") as f:
        json.dump({"api_key": klic}, f)


# ---------------------------------------------------------------------------
# Příprava obrázků (začernění jména)
# ---------------------------------------------------------------------------
def stranky_jpeg(pdf_path, maska=True):
    import pymupdf
    from PIL import Image, ImageDraw
    doc = pymupdf.open(pdf_path)
    out = []
    for i, page in enumerate(doc):
        zoom = 1568 / max(page.rect.width, page.rect.height)
        pix = page.get_pixmap(matrix=pymupdf.Matrix(zoom, zoom))
        im = Image.open(io.BytesIO(pix.tobytes("png"))).convert("RGB")
        if i == 0 and maska:
            w, h = im.size
            ImageDraw.Draw(im).rectangle([int(w * MASKA[0]), int(h * MASKA[1]), int(w * MASKA[2]),
                                          int(h * MASKA[3])], fill="white")
        buf = io.BytesIO()
        im.save(buf, "JPEG", quality=85)
        out.append(buf.getvalue())
    return out


def nahled_zakryti(slozka, out_png):
    """Uloží náhled horní části 1. strany všech dotazníků tak, jak se odešlou (se zabělenou
    kolonkou se jménem). Slouží ke kontrole, že jméno je zakryté a odpovědi ot.1 vidět."""
    from PIL import Image, ImageDraw
    pdfs = sorted(os.path.join(slozka, f) for f in os.listdir(slozka) if f.lower().endswith(".pdf"))
    pdfs = [p for p in pdfs if je_dotaznik(p)]
    dilky = []
    for i, p in enumerate(pdfs, 1):
        im = Image.open(io.BytesIO(stranky_jpeg(p, True)[0]))
        w, h = im.size
        im = im.crop((0, 0, w, int(h * 0.32))).resize((480, int(480 * h * 0.32 / w)))
        ImageDraw.Draw(im).text((6, 4), str(i), fill="red")
        dilky.append(im)
    if not dilky:
        return None
    sl = 3
    rad = (len(dilky) + sl - 1) // sl
    W, H = dilky[0].size
    out = Image.new("RGB", (sl * (W + 8), rad * (H + 8)), "white")
    for k, im in enumerate(dilky):
        out.paste(im, ((k % sl) * (W + 8), (k // sl) * (H + 8)))
    out.save(out_png)
    return out_png


def je_dotaznik(pdf_path):
    import pymupdf
    """Dotazník = sken o 2 stranách: obrázky a žádný (nebo téměř žádný) textový obsah.
    Jiné PDF (např. textové dokumenty omylem uložené do složky) se neodešlou."""
    try:
        doc = pymupdf.open(pdf_path)
        if len(doc) != 2:
            return False
        return all(len(p.get_images()) >= 1 and len(p.get_text().strip()) < 50 for p in doc)
    except Exception:  # noqa
        return False


# ---------------------------------------------------------------------------
# Schéma a pokyny
# ---------------------------------------------------------------------------
def _schema():
    props = {}
    for q in ("ot1", "ot2"):
        for i in (1, 2, 3):
            props[f"{q}_{i}"] = {"type": "string"}
    props["ot3"] = {"type": "string", "enum": ["", "a", "b", "c", "d", "e", "a/b", "b/c", "c/d", "d/e"]}
    for i in range(1, 6):
        props[f"ot4_{i}"] = {"type": "string", "enum": ["", "ano", "ne"]}
    for i in range(1, 6):
        props[f"ot5_{i}"] = {"type": "string"}
    for k in S.OT6_KLADNE + S.OT6_ZAPORNE:
        props["ot6_" + k] = {"type": "string"}
    props["ot7_popis"] = {"type": "string"}
    for p in "abcde":
        props["ot7_" + p] = {"type": "boolean"}
    props["nejistoty"] = {"type": "string"}
    return {"type": "object", "properties": props, "required": list(props), "additionalProperties": False}


SYSTEM = """Přepisuješ ručně vyplněný sociometrický dotazník B-3 (dva obrázky = 2 strany) do strukturované podoby. Přesnost je důležitější než úplnost: co nelze spolehlivě přečíst, nevymýšlej a uveď do pole „nejistoty“. Kolonka se jménem pisatele je záměrně zakrytá – neřeš ji.

Dotazník:
1. Mezi mé přátele v naší třídě patří: 1., 2., 3. (ot1_1–ot1_3)
2. Jako přítele/přítelkyni bych si nevybral/a: 1., 2., 3. (ot2_1–ot2_3)
3. Sebehodnocení – zakroužkované písmeno a–e (ot3)
4. Pět výroků ano/ne (ot4_1–ot4_5): nešťastný žák; někomu ubližují; těším se do školy; pomoc s problémem; problémy v klidu
5. Pět řádků se škálou 1–6 (ot5_1–ot5_5): bezpečí, přátelství, spolupráce, důvěra, tolerance
6. Vlastnosti – vlevo spravedlivý, spolehlivý, zábavný, vždy v centru dění, se všemi zadobře; vpravo protivný, nespravedlivý, nevděčný, nespolehlivý, osamocený
7. Za kým by šel s problémem: a) třídní učitel, b) výchovný poradce, c) metodik prevence, d) školní psycholog, e) někdo jiný (dopsat za kým). Lze víc možností.
(Otázku 8 nepřepisuj.)

Pravidla:
- Jména spolužáků (ot.1, ot.2, ot.6) přepiš tak, jak jsou napsaná (jen oprav zjevné chyby čtení písma), ve tvaru „Příjmení Jméno“, pokud jsou uvedena obě; jinak to, co je napsané (jen příjmení / jen křestní jméno). Víc jmen v jedné kolonce odděl středníkem.
- „já“, „nikdo“, „nevím“, „všichni“ a podobné nezapisuj (prázdné) a uveď do nejistot. Volbu nad limit tří nezapisuj, jen ji zmiň v nejistotách.
- Přeškrtnuté / začmárané se nepočítá; platí opravená hodnota.
- Ot.4: „ano“ / „ne“; nic nebo obojí zakroužkováno = prázdné.
- Ot.5: zakroužkované číslo. Dvě zakroužkovaná čísla = jejich průměr s desetinnou čárkou (3 a 4 → „3,5“). Bez odpovědi = prázdné.
- Ot.7: ot7_a–ot7_e = true pro zakroužkované možnosti; e) i nezakroužkované, pokud je dopsáno, za kým by šel. „nikdo“ = všechny false. ot7_popis = stručný popis, např. „a, e (maminka)“; prázdné, pokud žák neodpověděl.
- Nejistoty piš česky, stručně, např. „Ot.6 protivný: „někdy <příjmení>“ – zapsáno <příjmení>.“"""


# ---------------------------------------------------------------------------
# Volání API
# ---------------------------------------------------------------------------
def _client(api_key):
    try:
        import anthropic
    except ImportError:
        raise RuntimeError("Chybí knihovna anthropic – spusťte „Instalovat knihovnu pro přepis.bat“.")
    return anthropic.Anthropic(api_key=api_key or None, max_retries=4)


def prepis_pdf(client, pdf_path, maska=True):
    content = [{"type": "image", "source": {"type": "base64", "media_type": "image/jpeg",
                                            "data": base64.standard_b64encode(j).decode("ascii")}}
               for j in stranky_jpeg(pdf_path, maska)]
    content.append({"type": "text", "text": "Přepiš tento dotazník."})
    resp = client.beta.messages.create(
        model=MODEL,
        max_tokens=16000,
        system=SYSTEM,
        output_config={"effort": "high", "format": {"type": "json_schema", "schema": _schema()}},
        messages=[{"role": "user", "content": content}],
        betas=["server-side-fallback-2026-07-01"],
        fallbacks="default",  # při odmítnutí API samo zopakuje požadavek na záložním modelu
    )
    if resp.stop_reason == "refusal":
        raise RuntimeError("model požadavek odmítl")
    if resp.stop_reason == "max_tokens":
        raise RuntimeError("odpověď byla příliš dlouhá")
    text = next(b.text for b in resp.content if b.type == "text")
    return json.loads(text), resp.usage


def jmeno_ze_souboru(nazev):
    n = os.path.splitext(os.path.basename(nazev))[0]
    n = re.sub(r"\.pdf", "", n, flags=re.I)
    n = re.sub(r"-\d+$", "", n)
    return re.sub(r"\s+", " ", n).strip()


# ---------------------------------------------------------------------------
# Hlavní funkce
# ---------------------------------------------------------------------------
def prepis_slozky(slozka, vystup, seznam_xlsx=None, nazev_tridy="", datum="", api_key=None, log=print,
                  workers=4, client=None, anonym=True, maska=True):
    vse = sorted(os.path.join(slozka, f) for f in os.listdir(slozka) if f.lower().endswith(".pdf"))
    pdfs = [p for p in vse if je_dotaznik(p)]
    for p in sorted(set(vse) - set(pdfs)):
        log(f"Přeskakuji {os.path.basename(p)} – nemá 2 strany, nejspíš to není dotazník.")
    if not pdfs:
        raise RuntimeError("Ve složce nejsou žádné dotazníky (PDF o 2 stranách).")

    # Seznam třídy – zůstává jen na tomto počítači
    pohlavi = {}
    if seznam_xlsx:
        ts = S.nacti_vstup(seznam_xlsx)
        seznam = [z.jmeno for z in ts.zaci]
        pohlavi = {z.jmeno: z.pohlavi for z in ts.zaci}
        nazev_tridy = nazev_tridy or ts.nazev
        datum = datum or ts.datum
    else:
        seznam = []
    # Pisatel = podle názvu souboru (lokálně)
    pisatel, poz_seznam = {}, {}
    for p in pdfs:
        raw = jmeno_ze_souboru(p)
        if seznam:
            jm, _ = S.prirad_jmeno(raw, seznam)
            pisatel[p] = jm or raw
            if not jm:
                log(f"  Soubor {os.path.basename(p)}: pisatele nelze přiřadit k seznamu – použito „{raw}“.")
        else:
            casti = raw.split(" ")
            pisatel[p] = raw  # pořadí jména/příjmení se sjednotí níže
    if not seznam:
        seznam = list(dict.fromkeys(pisatel.values()))

    client = client or _client(api_key)
    log(f"Přepisuji {len(pdfs)} dotazníků ({MODEL}, souběžně {workers}). Kolonka se jménem se začerňuje, "
        f"seznam třídy se neodesílá.")
    vysledky, chyby = {}, []
    tok_in = tok_out = 0
    with cf.ThreadPoolExecutor(max_workers=workers) as ex:
        fut = {ex.submit(prepis_pdf, client, p, maska): p for p in pdfs}
        for i, f in enumerate(cf.as_completed(fut), 1):
            p = fut[f]
            try:
                d, usage = f.result()
                vysledky[p] = d
                tok_in += getattr(usage, "input_tokens", 0) or 0
                tok_out += getattr(usage, "output_tokens", 0) or 0
                log(f"  [{i}/{len(pdfs)}] hotovo" + ("  (sporná místa)" if d.get("nejistoty") else ""))
            except Exception as e:  # noqa
                chyby.append((p, str(e)))
                log(f"  [{i}/{len(pdfs)}] CHYBA: {e}")

    # Lokální přiřazení jmen
    t = S.Trida()
    t.nazev, t.datum = nazev_tridy or os.path.basename(os.path.normpath(slozka)), datum
    doplnena = {}
    sporni = set()

    def prirad(v, poznamky):
        if not v:
            return None
        vysl = []
        for part in S.split_names(v):
            jm, pozn = S.prirad_jmeno(part, seznam)
            if jm is None:
                # spolužák mimo seznam (bez dotazníku) – doplníme jako nového žáka
                jm = part
                if jm not in seznam:
                    seznam.append(jm)
                    doplnena[jm] = "doplněno z odpovědí spolužáků – zkontrolujte"
                pozn = f"„{part}“ – není v seznamu, doplněno jako nový žák"
            if pozn:
                poznamky.append(pozn)
            vysl.append(jm)
        return "; ".join(dict.fromkeys(vysl)) or None

    for p in pdfs:
        d = vysledky.get(p)
        if d is None:
            continue
        pozn = []
        q = S.Dotaznik()
        q.jmeno = pisatel[p]
        q.ot1 = [prirad(d.get(f"ot1_{i}"), pozn) for i in (1, 2, 3)]
        q.ot2 = [prirad(d.get(f"ot2_{i}"), pozn) for i in (1, 2, 3)]
        q.ot3 = d.get("ot3") or None
        q.ot4 = [d.get(f"ot4_{i}") or None for i in range(1, 6)]
        q.ot5 = [S.as_number(d.get(f"ot5_{i}")) if (d.get(f"ot5_{i}") or "").strip() else None for i in range(1, 6)]
        q.ot6k = [prirad(d.get("ot6_" + k), pozn) for k in S.OT6_KLADNE]
        q.ot6z = [prirad(d.get("ot6_" + k), pozn) for k in S.OT6_ZAPORNE]
        q.ot7 = d.get("ot7_popis") or None
        q.ot7kod = [1 if d.get("ot7_" + x) else None for x in "abcde"]
        texty = [x for x in [d.get("nejistoty")] + ["Jména: " + "; ".join(pozn)] * bool(pozn) if x]
        q.poznamka = " ".join(texty) or None
        if q.poznamka:
            sporni.add(q.jmeno)
        t.dotazniky.append(q)

    if not seznam_xlsx:
        seznam.sort(key=S.cz_key)
    t.zaci = [S.Zak(j, pohlavi.get(j)) for j in seznam]
    t.celkem = len(t.zaci)
    t.poznamky = [f"Předvyplněno automatickým přepisem ({MODEL}). Žlutě = sporná místa nebo doplněná jména – "
                  "zkontrolujte podle originálů."] + list(S.VYCHOZI_POZNAMKY_TRIDA)
    if not seznam_xlsx:
        t.poznamky.insert(1, "Seznam žáků sestaven z názvů souborů a z voleb spolužáků (oficiální seznam nezadán).")
    for p, e in chyby:
        t.poznamky.append(f"Nepřepsáno: {pisatel[p]} – {e}")
    poradi = {j: i for i, j in enumerate(seznam)}
    t.dotazniky.sort(key=lambda q: poradi.get(q.jmeno, 999))

    if anonym:
        klic = S.anonymizuj(t)
        sporni = {dict((jm, kod) for kod, jm in klic).get(j, j) for j in sporni}
        doplnena = {dict((jm, kod) for kod, jm in klic).get(j, j): v for j, v in doplnena.items()}
        kp = os.path.join(os.path.dirname(vystup), f"Klíč k anonymizaci – {t.nazev}.xlsx")
        S.uloz_klic_anonymizace(klic, kp, t.nazev)
        log(f"Převodní klíč (uchovejte odděleně, nesdílejte): {kp}")
    S.uloz_do_sablony(t, vystup, zvyraznit=sporni, poznamky_seznam=doplnena)

    cena = tok_in / 1e6 * 4 + tok_out / 1e6 * 20
    log(f"Hotovo: {len(vysledky)} přepsáno, {len(chyby)} chyb. Tokeny: vstup {tok_in}, výstup {tok_out} "
        f"(cca {cena:.2f} USD).")
    log(f"Předvyplněná šablona: {vystup}")
    log("Zkontrolujte žluté řádky podle originálů a pak z šablony vytvořte arch.")
    return vystup
