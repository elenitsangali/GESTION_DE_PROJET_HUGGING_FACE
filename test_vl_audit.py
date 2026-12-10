"""Non-régression (sans LLM) sur cas_bastide : VL publiées sans erreur de calcul -> 0 écart de VL.
Lancer : python test_vl_audit.py   (depuis le dossier contenant vl_audit.py et cas_bastide/)"""
from datetime import date
from pathlib import Path
from vl_audit import audit, year_frac, rnd, is_last_business_day, regex_extract, pdf_text, sheet

case = Path("cas_bastide")
classes = sorted({s[1] for s in sheet(case / "donnees_du_fonds.xlsx", "Registre des souscriptions")})

# 1. extraction regex du prospectus == règles attendues
r = regex_extract(pdf_text(case / "prospectus.pdf"), classes)
f = r["frais"][0]
assert (f["taux_annuel_pct"], f["assiette"], f["base_jours"], f["categories"]) == (0.72, "an_precedent_plus_souscriptions", "act/365", [])
assert (r["frequence_vl"], r["jour_calcul_vl"], r["valeur_nominale"]) == ("mensuelle", "dernier_jour_ouvre_de_la_periode", 10.0)

# 2. utilitaires
assert year_frac(date(2016, 8, 1), date(2016, 8, 31), "30/360") == 29 / 360
assert rnd(109.5556, {"arrondi_mode": "troncature"}) == 109.55 and rnd(2.675, {}) == 2.68
assert is_last_business_day(date(2016, 12, 30), "mensuelle") and not is_last_business_day(date(2016, 10, 28), "mensuelle")

# 3. recalcul complet : 0 écart de VL
rows, anomalies = audit(case, r)
assert all(x["vl_conforme"] for x in rows), [x for x in rows if not x["vl_conforme"]]
assert {a["type"] for a in anomalies} == {"DATE_PUBLICATION", "JOUR_NON_CONFORME"}, anomalies
print("OK")
