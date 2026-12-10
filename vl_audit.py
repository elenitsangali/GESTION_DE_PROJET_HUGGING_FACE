# /// script
# requires-python = ">=3.11"
# dependencies = ["pymupdf", "openpyxl"]
# ///
"""Audit de valeurs liquidatives (VL).

  prospectus.pdf ──► texte (PyMuPDF ; OCR si page scannée, optionnel)
                 ──► passages utiles (filtre mots-clés)
                 ──► règles : extraction REGEX (défaut, sans LLM)  ou  LLM local (--llm)  ──► rules.json
  donnees_du_fonds.xlsx + rules.json ──► moteur de calcul déterministe ──► VL recalculées
  fiche_vl_publiee.xlsx ──► comparaison ──► anomalies (terminal + CSV)

Structure attendue (un dossier par fonds) :
  cas_bastide/prospectus.pdf
  cas_bastide/donnees_du_fonds.xlsx   (feuilles « Registre des souscriptions », « Actif global »)
  cas_bastide/fiche_vl_publiee.xlsx   (feuille « Valeurs liquidatives »)

Usage :  python vl_audit.py cas_bastide
         --llm         extraction par LLM local (llama-server + Qwen3.5-9B) au lieu des regex
         --reextract   force la ré-extraction (sinon out/<cas>/rules.json en cache, éditable à la main)
         --no-think    (avec --llm) désactive le raisonnement
"""
import argparse, atexit, csv, difflib, glob, io, json, os, re, shutil, subprocess, sys, time, urllib.request
from collections import defaultdict
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP, ROUND_DOWN
from pathlib import Path

import openpyxl

LLM_URL = os.environ.get("VL_LLM_URL", "http://127.0.0.1:8080")
MODEL_GLOB = "~/.cache/huggingface/hub/models--unsloth--Qwen3.5-9B-GGUF/snapshots/*/Qwen3.5-9B-Q4_K_M.gguf"
OUT = Path("out")
TOL_AN = 1.0  # € : écart d'actif net toléré (arrondis)

# ───────────────────────── 1. Lecture du prospectus ─────────────────────────

def _ocr(page) -> str:
    """OCR optionnel pour pages scannées : ocrmac (macOS) puis pytesseract."""
    try:
        from PIL import Image
        img = Image.open(io.BytesIO(page.get_pixmap(dpi=200).tobytes("png")))
        try:
            from ocrmac import ocrmac
            return "\n".join(s for s, _, _ in ocrmac.OCR(img, language_preference=["fr-FR"]).recognize())
        except ImportError:
            import pytesseract
            return pytesseract.image_to_string(img, lang="fra")
    except ImportError:
        print("  ⚠ page scannée détectée mais aucun OCR installé (pip install pytesseract pillow, ou ocrmac sur Mac)")
        return ""


def pdf_text(pdf: Path) -> str:
    """Couche texte du PDF (PyMuPDF) ; repli sur pdftotext si PyMuPDF est absent."""
    if not pdf.read_bytes()[:5].startswith(b"%PDF"):  # fichier .pdf qui est en réalité du texte
        return pdf.read_text(encoding="utf-8", errors="replace")
    try:
        import pymupdf
    except ImportError:
        if shutil.which("pdftotext"):
            return subprocess.run(["pdftotext", "-layout", str(pdf), "-"], capture_output=True, text=True, check=True).stdout
        sys.exit("installer PyMuPDF : pip install pymupdf")
    pages = []
    for page in pymupdf.open(pdf):
        t = page.get_text()
        pages.append(t if len(t.strip()) >= 50 else _ocr(page))
    return "\n".join(pages)


def flat(s: str) -> str:
    return re.sub(r"\s+", " ", s.replace("-\n", "")).strip()


KEYWORDS = (r"frais|commission|rémunération|prorata|temporis|\b36[05]\b|trois cent|valeur liquidative|nominal"
            r"|arrondi|décimal|prime d.émission|hebdomadaire|mensuel|trimestriel|semestriel|quotidien|journalier"
            r"|jour (ouvré|de bourse)|bourse|actif net|assiette|base")


def split_sents(text: str) -> list[str]:
    return re.split(r"(?<=[.!?])\s+(?=[A-ZÀ-Ý«\d])", flat(text))


def passages(text: str, classes: list[str], limit=24000) -> str:
    """Ne garde que les phrases susceptibles de porter une règle de calcul de VL (±1 phrase de contexte)."""
    rx = re.compile(KEYWORDS + "|" + "|".join(map(re.escape, classes)), re.I)
    sents = split_sents(text)
    keep = {j for i, s in enumerate(sents) if rx.search(s) for j in (i - 1, i, i + 1)}
    return "\n".join(s for i, s in enumerate(sents) if i in keep)[:limit]

# ───────────────────────── 2a. Extraction des règles : REGEX (sans LLM) ─────────────────────────

NB = {"un": 1, "deux": 2, "trois": 3, "quatre": 4, "cinq": 5, "six": 6, "sept": 7, "huit": 8, "neuf": 9, "dix": 10}


def regex_extract(text: str, classes: list[str]) -> dict:
    """Extraction déterministe pour les prospectus « classiques ». Les cas non reconnus sont signalés dans
    `remarques` / par check_rules ; dans ce cas, éditer rules.json à la main ou utiliser --llm."""
    sents = split_sents(text)
    full = " ".join(sents)
    remarques = []

    m = re.search(r"valeur nominale[^.]*?(\d+(?:[.,]\d+)?)\s*euros?", full, re.I)
    nominal = float(m.group(1).replace(",", ".")) if m else None

    freq = "inconnue"
    for rx, f in [(r"quotidienn|journali", "quotidienne"), (r"hebdomadaire", "hebdomadaire"), (r"mensuel", "mensuelle"),
                  (r"trimestriel", "trimestrielle"), (r"semestriel", "semestrielle"), (r"annuel", "annuelle")]:
        s = next((s for s in sents if re.search(r"valeur liquidative", s, re.I) and re.search(rx, s, re.I)), None)
        if s:
            freq = f; cal = s; break
    else:
        cal = ""
    jour = "dernier_jour_ouvre_de_la_periode" if re.search(r"dernier jour (ouvré|de bourse)", cal, re.I) else \
           ("autre" if cal else "inconnu")

    frais = []
    for i, s in enumerate(sents):
        if not re.search(r"commission|frais", s, re.I):
            continue
        pm = re.search(r"(\d+(?:[.,]\d+)?)\s*%\s*(?:par an|l'an|annuel|/an)", s, re.I)
        if not pm:
            continue
        win = " ".join(sents[i:i + 2])  # la phrase + la suivante (base de jours, prorata…)
        if re.search(r"moyen", win, re.I):
            ass = "an_moyen"
        elif re.search(r"(dernière|précédente) valeur liquidative", win, re.I) or re.search(r"d.ouverture", win, re.I):
            ass = "an_precedent_plus_souscriptions" if re.search(r"major\w+ des souscriptions|souscriptions de la période", win, re.I) else "an_precedent"
        else:
            ass = "an_courant"
        base = "act/365" if re.search(r"\b365\b|trois cent soixante[- ]cinq", win, re.I) else \
               "act/360" if re.search(r"jours exacts[^.]*\b360\b|exact\w*[^.]*trois cent soixante\b", win, re.I) else \
               "30/360" if re.search(r"\b30\s*/\s*360\b|trente jours", win, re.I) else "non_precise"
        cats = sorted({c for c in classes if re.search(rf"\b{re.escape(c)}\b", s)})
        lib = "gestion" if re.search(r"gestion", s, re.I) else "administratif" if re.search(r"administrati", s, re.I) \
            else "dépositaire" if re.search(r"dépositaire", s, re.I) else "frais"
        frais.append({"libelle": lib, "taux_annuel_pct": float(pm.group(1).replace(",", ".")), "assiette": ass,
                      "base_jours": base, "categories": cats, "citation": s})
    if not frais:
        remarques.append("aucun frais détecté par regex : renseigner rules.json à la main ou utiliser --llm")

    m = re.search(r"arrondi\w*[^.]*?(\d+)\s*décimales?", full, re.I)
    dec = int(m.group(1)) if m else None
    mode = "non_precise"
    if m:
        mode = "troncature" if re.search(r"tronqu", m.group(0), re.I) else "arrondi"
    return {"valeur_nominale": nominal, "frequence_vl": freq, "jour_calcul_vl": jour, "citation_calendrier": cal,
            "frais": frais, "arrondi_vl_decimales": dec, "arrondi_mode": mode, "remarques": " ; ".join(remarques)}

# ───────────────────────── 2b. Extraction des règles : LLM local (optionnel) ─────────────────────────

def rules_schema(classes):
    s = lambda **kw: {"type": "string", **kw}
    return {"type": "object", "additionalProperties": False,
            "required": ["valeur_nominale", "frequence_vl", "jour_calcul_vl", "citation_calendrier", "frais",
                         "arrondi_vl_decimales", "arrondi_mode", "remarques"],
            "properties": {
                "valeur_nominale": {"type": ["number", "null"]},
                "frequence_vl": s(enum=["quotidienne", "hebdomadaire", "mensuelle", "trimestrielle", "semestrielle", "annuelle", "inconnue"]),
                "jour_calcul_vl": s(enum=["dernier_jour_ouvre_de_la_periode", "autre", "inconnu"]),
                "citation_calendrier": s(),
                "frais": {"type": "array", "items": {
                    "type": "object", "additionalProperties": False,
                    "required": ["libelle", "taux_annuel_pct", "assiette", "base_jours", "categories", "citation"],
                    "properties": {
                        "libelle": s(), "taux_annuel_pct": {"type": "number"},
                        "assiette": s(enum=["an_precedent", "an_precedent_plus_souscriptions", "an_moyen", "an_courant"]),
                        "base_jours": s(enum=["act/365", "act/360", "30/360", "non_precise"]),
                        "categories": {"type": "array", "items": s(enum=classes)},
                        "citation": s()}}},
                "arrondi_vl_decimales": {"type": ["integer", "null"]},
                "arrondi_mode": s(enum=["arrondi", "troncature", "non_precise"]),
                "remarques": s()}}


SYSTEM = """Tu es contrôleur de valorisation de fonds d'investissement. On te donne des extraits d'un prospectus.
Extrais UNIQUEMENT les règles qui changent le calcul de la valeur liquidative (VL) ; ignore stratégie, risques,
fiscalité, gouvernance, minima de souscription, ratios d'investissement.

Pour chaque frais prélevé sur l'actif (gestion, administratif, dépositaire, tenue de compte...), une entrée dans "frais" :
- taux_annuel_pct : taux annuel en pourcentage (« 0,72 % » -> 0.72).
- assiette :
  * an_precedent : actif net de la dernière VL (ex. « dernière VL × nombre de parts en circulation »)
  * an_precedent_plus_souscriptions : actif net de la dernière VL majoré des souscriptions de la période
  * an_moyen : actif net moyen de la période
  * an_courant : actif net à la date de calcul (ou « actif net » sans autre précision)
- base_jours : « jours exacts / 365 » -> act/365 ; « jours exacts / 360 » -> act/360 ; « trente jours sur trois cent
  soixante » -> 30/360 ; simple « prorata temporis » sans base -> non_precise.
- categories : [] si le frais s'applique à tout le fonds, sinon la liste des catégories qui le supportent SEULES.
- citation : la phrase EXACTE du prospectus, recopiée mot pour mot.
Calendrier : jour_calcul_vl = dernier_jour_ouvre_de_la_periode si la VL est établie le dernier jour ouvré / de bourse
de la semaine, du mois, etc. Arrondi : null / non_precise si le prospectus ne dit rien.
remarques : ambiguïtés ou hypothèses, en une ou deux phrases. N'invente rien : ce qui n'est pas écrit est inconnu."""


def llm_extract(extract: str, classes: list[str], think=True, trace: Path | None = None) -> dict:
    user = f"Catégories de parts du fonds : {', '.join(classes)}\n\nExtraits :\n{extract}"
    body = {"messages": [{"role": "system", "content": SYSTEM}, {"role": "user", "content": user}],
            "response_format": {"type": "json_schema", "json_schema": {"name": "regles_vl", "schema": rules_schema(classes)}},
            "temperature": 0.6, "top_p": 0.95, "seed": 42, "max_tokens": 8000,
            "chat_template_kwargs": {"enable_thinking": think}}
    req = urllib.request.Request(f"{LLM_URL}/v1/chat/completions", json.dumps(body).encode(), {"Content-Type": "application/json"})
    with urllib.request.urlopen(req, timeout=1800) as r:
        resp = json.load(r)
    msg = resp["choices"][0]["message"]
    if trace:
        trace.write_text(f"# Trace LLM\n\n{resp['usage']}\n\n## Prompt système\n\n{SYSTEM}\n\n## Entrée\n\n{user}\n\n"
                         f"## Raisonnement\n\n{msg.get('reasoning_content') or '(mode sans raisonnement)'}\n\n"
                         f"## Sortie\n\n```json\n{msg['content']}\n```\n")
    return json.loads(msg["content"])


def check_rules(rules: dict, source: str) -> list[str]:
    """Garde-fou anti-hallucination : chaque citation doit exister dans le prospectus et contenir le taux annoncé."""
    src, warns = flat(source).lower(), []

    def found(cit):
        c = flat(cit).lower()
        if not c:
            return False
        if c in src:                      # cas courant : citation exacte
            return True
        parts = re.split(r"(?<=[.!?])\s+", c)
        return all(difflib.SequenceMatcher(None, src, p, autojunk=False).find_longest_match(0, len(src), 0, len(p)).size >= 0.8 * len(p)
                   for p in parts)
    if not rules["frais"]:
        warns.append("AUCUN frais extrait : le recalcul se fera sans frais")
    for f in rules["frais"]:
        if not found(f["citation"]):
            warns.append(f"citation introuvable dans le prospectus : « {f['citation'][:80]} »")
        if f"{f['taux_annuel_pct']:g}".replace(".", ",") not in f["citation"]:
            warns.append(f"taux {f['taux_annuel_pct']} % absent de sa citation ({f['libelle']})")
        if f["base_jours"] == "non_precise":
            warns.append(f"base de jours non précisée pour « {f['libelle']} » : hypothèse act/365")
    if rules["arrondi_vl_decimales"] is None:
        warns.append("arrondi de la VL non précisé : hypothèse 2 décimales, arrondi au plus proche ou troncature acceptés")
    return warns

# ───────────────────────── 3. Données & moteur de calcul ─────────────────────────

def sheet(path, name):
    wb = openpyxl.load_workbook(path, data_only=True)
    if name not in wb.sheetnames:  # tolérance : feuille trouvée sans tenir compte de la casse / accents
        norm = lambda x: re.sub(r"\W", "", x.lower())
        name = next((n for n in wb.sheetnames if norm(n) == norm(name)), wb.sheetnames[0])
    rows = wb[name].iter_rows(min_row=2, values_only=True)
    return [tuple(c.date() if hasattr(c, "date") else c for c in r) for r in rows if any(c is not None for c in r)]


def year_frac(d0: date, d1: date, base: str) -> float:
    if base == "30/360":  # 30E/360
        return (360 * (d1.year - d0.year) + 30 * (d1.month - d0.month) + min(d1.day, 30) - min(d0.day, 30)) / 360
    return (d1 - d0).days / (360 if base == "act/360" else 365)


def step(prev_an: dict, subs: dict, total: float, d0, d1, rules, classes) -> dict:
    """Une période : l'actif global est réparti au prorata (AN précédent + souscriptions), puis chaque catégorie
    supporte ses frais. Premier calcul (d0=None) : pas de frais."""
    alloc = {c: prev_an.get(c, 0) + subs.get(c, 0) for c in classes}
    T = sum(alloc.values())
    gross = {c: total * alloc[c] / T if T else 0.0 for c in classes}
    an = {}
    for c in classes:
        fee = 0.0
        for f in rules["frais"] if d0 else []:
            if f["categories"] and c not in f["categories"]:
                continue
            base = {"an_precedent": prev_an.get(c, 0), "an_precedent_plus_souscriptions": alloc[c],
                    "an_moyen": (alloc[c] + gross[c]) / 2, "an_courant": gross[c]}[f["assiette"]]
            b = f["base_jours"] if f["base_jours"] != "non_precise" else "act/365"
            fee += base * f["taux_annuel_pct"] / 100 * year_frac(d0, d1, b)
        an[c] = gross[c] - fee
    return an


def rnd(x: float, rules, mode=None) -> float:
    dec = rules.get("arrondi_vl_decimales") or 2
    mode = ROUND_DOWN if (mode or rules.get("arrondi_mode")) == "troncature" else ROUND_HALF_UP
    return float(Decimal(repr(x)).quantize(Decimal(1).scaleb(-dec), rounding=mode))


def vl_match(x: float, published: float, rules) -> bool:
    """Arrondi non précisé au prospectus : arrondi et troncature sont tous deux conformes."""
    modes = [rules["arrondi_mode"]] if rules.get("arrondi_mode") in ("arrondi", "troncature") else ["arrondi", "troncature"]
    return any(rnd(x, rules, m) == published for m in modes)

# ───────────────────────── 4. Comparaison & anomalies ─────────────────────────

JOURS = ["lundi", "mardi", "mercredi", "jeudi", "vendredi", "samedi", "dimanche"]
PERIOD_DAYS = {"quotidienne": (1, 4), "hebdomadaire": (5, 9), "mensuelle": (27, 33), "trimestrielle": (88, 94),
               "semestrielle": (178, 186), "annuelle": (360, 370)}


def period_key(d: date, freq):
    return {"hebdomadaire": d.isocalendar()[:2], "mensuelle": (d.year, d.month), "trimestrielle": (d.year, (d.month - 1) // 3),
            "semestrielle": (d.year, d.month > 6), "annuelle": d.year}.get(freq)


def is_last_business_day(d: date, freq) -> bool:
    # ponytail: jours ouvrés = lun-ven, sans calendrier des fériés ; ajouter `holidays` si des fériés font faux positifs
    if d.weekday() >= 5:
        return False
    nxt = d + timedelta(days=1)
    while nxt.weekday() >= 5:
        nxt += timedelta(days=1)
    return period_key(nxt, freq) != period_key(d, freq)


def severity(ecart_pct: float) -> str:
    return "haute" if abs(ecart_pct) >= 0.5 else "moyenne" if abs(ecart_pct) >= 0.05 else "basse"


def audit(case: Path, rules: dict):
    subs = sheet(case / "donnees_du_fonds.xlsx", "Registre des souscriptions")  # date, cat, nb, prix, montant
    actif = sorted(sheet(case / "donnees_du_fonds.xlsx", "Actif global"))
    pub = sheet(case / "fiche_vl_publiee.xlsx", "Valeurs liquidatives")        # date, libellé, nb, AN, VL
    classes = sorted({s[1] for s in subs})
    code = lambda lbl: next((c for c in classes if re.search(rf"\b{re.escape(c)}\b", lbl)), None)
    P = defaultdict(dict)
    anomalies = [dict(date=d, categorie=lbl, type="LIBELLE_INCONNU", severite="moyenne", detail="libellé publié sans catégorie connue")
                 for d, lbl, *_ in pub if code(lbl) is None]
    for d, lbl, n, an, vl in pub:
        if code(lbl):
            P[d][code(lbl)] = (n, an, vl)
    pub_dates = sorted(P)

    rows, own, parts, prev_d, prev_pub = [], {}, defaultdict(int), None, {}
    for i, (d, total) in enumerate(actif):
        s, ns = defaultdict(float), defaultdict(int)
        for sd, c, n, _, m in subs:
            if (prev_d is None or sd > prev_d) and sd <= d:
                s[c] += m; ns[c] += n
        for c in classes:
            parts[c] += ns[c]
        own = step(own, s, total, prev_d, d, rules, classes)        # recalcul indépendant
        chk = step(prev_pub, s, total, prev_d, d, rules, classes)    # 1 pas depuis le publié : localise l'origine
        pd = min(pub_dates, key=lambda x: abs((x - d).days)) if pub_dates else None

        # dates
        if pd != d:
            sev, why = ("haute", "VL publiée AVANT la date d'arrêté") if pd < d else ("basse", "diffusion postérieure à l'arrêté")
            anomalies.append(dict(date=d, categorie="*", type="DATE_PUBLICATION", severite=sev, detail=f"publiée le {pd} : {why}"))
        if prev_d:
            lo, hi = PERIOD_DAYS.get(rules["frequence_vl"], (0, 10**6))
            if not lo <= (d - prev_d).days <= hi:
                anomalies.append(dict(date=d, categorie="*", type="PERIODICITE", severite="moyenne",
                                      detail=f"{(d - prev_d).days} j depuis l'arrêté précédent (VL {rules['frequence_vl']})"))
            if rules["jour_calcul_vl"] == "dernier_jour_ouvre_de_la_periode" and rules["frequence_vl"] in PERIOD_DAYS \
                    and not is_last_business_day(d, rules["frequence_vl"]):
                anomalies.append(dict(date=d, categorie="*", type="JOUR_NON_CONFORME", severite="basse",
                                      detail=f"{JOURS[d.weekday()]} {d:%d/%m/%Y} n'est pas le dernier jour ouvré de la période"))

        for c in classes:
            n_pub, an_pub, vl_pub = P.get(pd, {}).get(c, (0, 0, 0))
            vl = rnd(own[c] / parts[c], rules) if parts[c] else 0.0
            ok = lambda an: vl_match(an / parts[c], vl_pub, rules) if parts[c] else vl_pub == 0
            r = dict(date=d, date_pub=pd, categorie=c, parts_registre=parts[c], parts_pub=n_pub,
                     an_calc=round(own[c], 2), an_pub=an_pub, vl_calc=vl, vl_pub=vl_pub, ecart_vl=round(vl_pub - vl, 4),
                     ecart_pct=round((vl_pub - vl) / vl * 100, 4) if vl else 0.0, vl_conforme=ok(own[c]))
            rows.append(r)
            if n_pub != parts[c]:
                anomalies.append(dict(date=d, categorie=c, type="NB_PARTS", severite="haute",
                                      detail=f"{n_pub} publiées vs {parts[c]} au registre ({n_pub - parts[c]:+d})"))
            if n_pub and not vl_match(an_pub / n_pub, vl_pub, rules):
                anomalies.append(dict(date=d, categorie=c, type="VL_INCOHERENTE", severite="moyenne",
                                      detail=f"VL publiée {vl_pub} ≠ AN/parts publiés {an_pub / n_pub:.4f}"))
            if not ok(own[c]) or abs(an_pub - own[c]) > TOL_AN:
                origine = "introduite à cette date" if not ok(chk[c]) or abs(an_pub - chk[c]) > TOL_AN else "propagée"
                anomalies.append(dict(date=d, categorie=c, type="ECART_AN" if ok(own[c]) else "ECART_VL",
                                      severite=severity(r["ecart_pct"]),
                                      detail=(f"AN publié {an_pub:,.2f} vs {own[c]:,.2f} recalculé ({an_pub - own[c]:+.2f} €), "
                                              f"VL {vl_pub} conforme à l'arrondi près" if ok(own[c]) else
                                              f"VL {vl_pub} publiée vs {vl} recalculée ({r['ecart_pct']:+.3f} %), "
                                              f"AN {an_pub - own[c]:+.2f} €") + f" — {origine}"))
        prev_pub = {c: v[1] for c, v in P.get(pd, {}).items()}
        prev_d = d
    return rows, anomalies

# ───────────────────────── 5. Orchestration ─────────────────────────

def ensure_llm():
    try:
        urllib.request.urlopen(f"{LLM_URL}/health", timeout=2); return
    except OSError:
        pass
    model = next(iter(glob.glob(os.path.expanduser(MODEL_GLOB))), None)
    src = ["-m", model] if model else ["-hf", "unsloth/Qwen3.5-9B-GGUF:Q4_K_M"]
    print(f"» démarrage de llama-server ({model or 'téléchargement Hugging Face'})…", flush=True)
    proc = subprocess.Popen(["llama-server", *src, "-c", "16384", "-ngl", "99", "--port", LLM_URL.rsplit(":", 1)[1],
                             "--reasoning-budget", "4096"], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    atexit.register(proc.terminate)
    for _ in range(900):
        try:
            urllib.request.urlopen(f"{LLM_URL}/health", timeout=2); return
        except OSError:
            if proc.poll() is not None:
                sys.exit("llama-server s'est arrêté (installer llama.cpp : brew install llama.cpp)")
            time.sleep(1)
    sys.exit("llama-server ne répond pas")


def write_csv(path: Path, rows: list[dict]):
    if rows:
        with path.open("w", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, rows[0].keys(), delimiter=";")
            w.writeheader(); w.writerows(rows)


def run_case(case: Path, reextract: bool, use_llm: bool, think: bool) -> dict:
    out = OUT / case.name
    out.mkdir(parents=True, exist_ok=True)
    print(f"\n{'═' * 100}\n FONDS {case.name}\n{'═' * 100}")
    classes = sorted({s[1] for s in sheet(case / "donnees_du_fonds.xlsx", "Registre des souscriptions")})

    txt_path = out / "prospectus.txt"
    if not txt_path.exists():
        txt_path.write_text(pdf_text(case / "prospectus.pdf"), encoding="utf-8")
    text = txt_path.read_text(encoding="utf-8")
    rules_path = out / "rules.json"
    if reextract or not rules_path.exists():
        if use_llm:
            ext = passages(text, classes)
            (out / "passages.txt").write_text(ext, encoding="utf-8")
            print(f"» extraction LLM des règles ({len(ext)} car. retenus sur {len(text)})…", flush=True)
            t = time.time()
            rules = llm_extract(ext, classes, think, out / "llm_trace.md")
            print(f"  fait en {time.time() - t:.0f} s")
        else:
            print("» extraction des règles par regex…")
            rules = regex_extract(text, classes)
        rules_path.write_text(json.dumps(rules, indent=2, ensure_ascii=False), encoding="utf-8")
    else:
        print(f"» règles en cache : {rules_path} (--reextract pour relancer)")
        rules = json.loads(rules_path.read_text(encoding="utf-8"))

    print("\n RÈGLES RETENUES")
    print(f"  nominal {rules['valeur_nominale']} € · VL {rules['frequence_vl']} · jour : {rules['jour_calcul_vl']}"
          f" · arrondi {rules['arrondi_vl_decimales'] or 2} déc. ({rules['arrondi_mode']})")
    for f in rules["frais"]:
        print(f"  - {f['libelle']}: {f['taux_annuel_pct']} %/an · assiette {f['assiette']} · {f['base_jours']}"
              f" · {', '.join(f['categories']) or 'toutes catégories'}")
    if rules.get("remarques"):
        print(f"  remarques : {rules['remarques']}")
    for w in check_rules(rules, text):
        print(f"  ⚠ {w}")

    rows, anomalies = audit(case, rules)
    write_csv(out / "comparaison.csv", rows)
    write_csv(out / "anomalies.csv", anomalies)

    print(f"\n {'date':10} {'cat':4} {'parts reg/pub':>15} {'AN recalculé':>14} {'AN publié':>14} {'VL calc':>9} {'VL pub':>9} {'écart %':>8}")
    for r in rows:
        if r["parts_registre"] or r["parts_pub"]:
            flag = "  ◄" if not r["vl_conforme"] or r["parts_registre"] != r["parts_pub"] else ""
            print(f" {r['date']!s:10} {r['categorie']:4} {r['parts_registre']:>7}/{r['parts_pub']:<7} {r['an_calc']:>14,.2f} "
                  f"{r['an_pub']:>14,.2f} {r['vl_calc']:>9.2f} {r['vl_pub']:>9.2f} {r['ecart_pct']:>+8.3f}{flag}")

    order = {"haute": 0, "moyenne": 1, "basse": 2}
    print(f"\n ANOMALIES ({len(anomalies)})")
    for a in sorted(anomalies, key=lambda a: (order[a["severite"]], str(a["date"]))):
        print(f"  [{a['severite']:7}] {a['date']!s:10} {a['categorie']:4} {a['type']:17} {a['detail']}")
    print(f"\n  → {out}/rules.json · comparaison.csv · anomalies.csv")
    count = lambda s: sum(a["severite"] == s for a in anomalies)
    return dict(fonds=case.name, lignes=len(rows), anomalies=len(anomalies), haute=count("haute"),
                moyenne=count("moyenne"), basse=count("basse"), statut="ANOMALIES" if anomalies else "CONFORME")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("cases", nargs="+", type=Path, help="dossiers de fonds (prospectus.pdf, donnees_du_fonds.xlsx, fiche_vl_publiee.xlsx)")
    ap.add_argument("--llm", action="store_true", help="extraction par LLM local au lieu des regex")
    ap.add_argument("--reextract", action="store_true")
    ap.add_argument("--no-think", action="store_true")
    a = ap.parse_args()
    if a.llm and (a.reextract or any(not (OUT / c.name / "rules.json").exists() for c in a.cases)):
        ensure_llm()
    summary = [run_case(c, a.reextract, a.llm, not a.no_think) for c in a.cases]
    OUT.mkdir(exist_ok=True)
    write_csv(OUT / "synthese.csv", summary)
    print(f"\n{'═' * 100}\n SYNTHÈSE")
    for s in summary:
        print(f"  {s['fonds']:14} {s['statut']:10} {s['anomalies']:>3} anomalies (haute {s['haute']}, moyenne {s['moyenne']}, basse {s['basse']})")
    print(f"  → {OUT}/synthese.csv")


if __name__ == "__main__":
    main()
