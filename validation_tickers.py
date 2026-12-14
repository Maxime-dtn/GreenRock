#!/usr/bin/env python3
"""GreenRock — étape 2 : rapprochement OpenFIGI / Yahoo Finance.

Exécution depuis GreenRock : python validation_tickers.py --limit 10
Le test ne crée aucun fichier. Sans --limit : un seul security_master.csv.
Aucune modification des entrées, aucune requête OpenFIGI.

Sources des conventions de marché (les correspondances restent des hypothèses) :
https://www.openfigi.com/about/exchange-codes
https://help.yahoo.com/kb/account/SLN2310.html
https://ranaroussi.github.io/yfinance/reference/yfinance.stock.html
"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
import time
import unicodedata
from collections import Counter
from datetime import datetime, timezone
from difflib import SequenceMatcher
from pathlib import Path

import pandas as pd

ROOT = Path(__file__).resolve().parent
VERSION = "1.0"
# code OpenFIGI : suffixe Yahoo, pays de marché, codes Yahoo attendus, devises.
# Les codes composites ne sont pas des MIC ; aucun MIC n'est déduit du suffixe.
# Liste volontairement limitée aux marchés utiles ; les autres restent à examiner.
MARKETS = {
    "US": ("", "United States", "NMS NGM NCM NYQ ASE PCX BTS", "USD"),
    "FP": (".PA", "France", "PAR", "EUR"),
    "GR": (".DE", "Germany", "GER", "EUR"),
    "GY": (".DE", "Germany", "GER", "EUR"),
    "LN": (".L", "United Kingdom", "LSE", "GBP GBp GBX USD EUR"),
    "SW": (".SW", "Switzerland", "EBS", "CHF USD EUR"),
    "NA": (".AS", "Netherlands", "AMS", "EUR"),
    "SS": (".ST", "Sweden", "STO", "SEK"),
    "SM": (".MC", "Spain", "MCE", "EUR"),
    "DC": (".CO", "Denmark", "CPH", "DKK"),
    "IM": (".MI", "Italy", "MIL", "EUR"),
    "FH": (".HE", "Finland", "HEL", "EUR"),
    "BB": (".BR", "Belgium", "BRU", "EUR"),
    "ID": (".IR", "Ireland", "ISE", "EUR"),
    "GA": (".AT", "Greece", "ATH", "EUR"),
    "NO": (".OL", "Norway", "OSL", "NOK"),
    "PL": (".LS", "Portugal", "LIS", "EUR"),
    "AV": (".VI", "Austria", "VIE", "EUR"),
    "CP": (".PR", "Czechia", "PRA", "CZK"),
    "JP": (".T", "Japan", "JPX TYO", "JPY"),
    "AU": (".AX", "Australia", "ASX", "AUD"),
    "CN": (".TO", "Canada", "TOR", "CAD"),
    "CT": (".TO", "Canada", "TOR", "CAD"),
    "CV": (".V", "Canada", "VAN", "CAD"),
    "HK": (".HK", "Hong Kong", "HKG", "HKD"),
    "CG": (".SS", "China", "SHH", "CNY"),
    "CS": (".SZ", "China", "SHZ", "CNY"),
    "BZ": (".SA", "Brazil", "SAO", "BRL"),
    "TB": (".BK", "Thailand", "SET", "THB"),
    "IS": (".NS", "India", "NSI", "INR"),
    "IB": (".BO", "India", "BSE", "INR"),
    "IT": (".TA", "Israel", "TLV", "ILA ILS"),
    "SJ": (".JO", "South Africa", "JNB", "ZAc ZAC ZAR"),
}
# Alias d'émetteurs, seulement des aides au contrôle du nom ; jamais une preuve d'ISIN.
ALIASES = {
    "BMW": "Bayerische Motoren Werke", "BBVA": "Banco Bilbao Vizcaya Argentaria",
    "H&M": "Hennes Mauritz", "Zara (Inditex)": "Industria de Diseno Textil Inditex",
    "AB InBev": "Anheuser Busch InBev", "ACS": "Actividades de Construccion y Servicios",
    "Munich Re": "Muenchener Rueckversicherungs Gesellschaft",
    "Acciona Energía": "Corporacion Acciona Energias Renovables",
}
TYPES = {"Common Stock", "REIT", "Preference", "ADR"}
LEGAL = set("SA SE AG NV PLC LTD LIMITED INC CORP CORPORATION CO COMPANY GROUP HOLDINGS HOLDING AB ASA SPA OYJ REG REGISTERED SHS SHARES STOCK CLASS THE".split())
FIELDS = "Entreprise ISIN Pays Region Secteur StatutOpenFIGI ShareClassFIGI CompositeFIGI FIGI Ticker_OpenFIGI ExchangeCode_OpenFIGI Ticker_Yahoo Nom_OpenFIGI Nom_Yahoo Exchange ExchangeName MIC Currency SecurityType QuoteType ISIN_Fournisseur FirstPriceDate FirstPriceDateSource LastPriceDate AverageDailyVolume VolumeSessions VolumePeriod HistorySampleCount PrimaryListingConfirmed ValidationMethod Status ValidationComment ReadyForPriceCollection AlternativeTickers TestedTickers InputFingerprint CheckedAtUTC".split()


def clean(x):
    return "" if x is None or pd.isna(x) else str(x).strip()


def truth(x):
    return clean(x).lower() in {"true", "1", "yes", "oui"}


def tokens(x):
    s = unicodedata.normalize("NFKD", clean(x)).upper()
    s = "".join(c for c in s if not unicodedata.combining(c))
    s = re.sub(r"['’]", "", s)
    return [t for t in re.findall(r"[A-Z0-9]+", s) if t not in LEGAL]


def name_score(a, b):
    x, y = tokens(a), tokens(b)
    if not x or not y:
        return 0.0
    sa, sb = set(x), set(y)
    ratio = SequenceMatcher(None, " ".join(x), " ".join(y)).ratio()
    overlap = 2 * len(sa & sb) / (len(sa) + len(sb))
    # Une marque distinctive suivie du nom légal plus long peut être suffisante.
    contained = (sa <= sb or sb <= sa) and any(len(t) >= 5 for t in sa & sb)
    return max(ratio, overlap, .9 if contained else 0)


def issuer_score(a, b):
    return max(name_score(a, b), name_score(ALIASES.get(a, ""), b))


def ticker_symbol(ticker, suffix):
    t = clean(ticker).upper()
    if not t:
        return ""
    # Bloomberg : classe séparée par espace (ex. NOVO B, BRK/B).
    t = re.sub(r"[ /]+", "-", t)
    if suffix == ".HK" and t.isdigit():
        t = t.zfill(4)
    if not re.fullmatch(r"[A-Z0-9][A-Z0-9.-]*", t):
        return ""
    return t + suffix


def candidates_for(row, group):
    eligible = group[(group.marketSector == "Equity") & group.securityType.isin(TYPES)]
    classes = sorted(set(eligible.shareClassFIGI) - {""})
    types = sorted(set(eligible.securityType) - {""})
    if len(classes) != 1 or len(types) != 1:
        return [], classes, types
    eligible = eligible[(eligible.shareClassFIGI == classes[0]) & (eligible.mode_recherche != "incluant_non_cotes")]
    result = {}
    for r in eligible.to_dict("records"):
        code = r["exchCode"]
        if code not in MARKETS or not r["figi"]:
            continue
        suffix, market_country, exchanges, currencies = MARKETS[code]
        symbol = ticker_symbol(r["ticker"], suffix)
        if not symbol:
            continue
        # Le pays est seulement un indice de préférence. Pas de preuve de primaire.
        home = clean(row["pays"]) == market_country
        score = issuer_score(row["entreprise"], r["name"])
        # Priorité aux FIGI de place explicite lorsque disponibles, à nom égal.
        rank = (int(home), score, int(code in {"GY", "CT", "CV"}), int(truth(r.get("figi_composite"))))
        item = {**r, "symbol": symbol, "home": home, "name_score": score,
                "rank": rank, "expected_exchanges": exchanges.split(), "expected_currencies": currencies.split()}
        if symbol not in result or rank > result[symbol]["rank"]:
            result[symbol] = item
    return sorted(result.values(), key=lambda x: (x["rank"], x["symbol"]), reverse=True), classes, types


def read_inputs(directory):
    audit = pd.read_csv(directory / "audit_isin.csv", dtype=str, keep_default_na=False, encoding="utf-8-sig")
    candidates = pd.read_csv(directory / "candidats_openfigi.csv", dtype=str, keep_default_na=False, encoding="utf-8-sig")
    required_a = set("isin entreprise pays region secteur statut isin_valide isin_duplique nb_candidats".split())
    required_c = set("isin figi name ticker exchCode securityType marketSector shareClassFIGI compositeFIGI mode_recherche".split())
    for df, required, file in [(audit, required_a, "audit_isin.csv"), (candidates, required_c, "candidats_openfigi.csv")]:
        if required - set(df):
            raise ValueError(f"{file} : colonnes absentes {sorted(required - set(df))}")
    if audit.empty or audit["isin"].duplicated().any() or (audit["isin"] == "").any():
        raise ValueError("Audit vide, ISIN manquants ou doublons : corriger l'entrée.")
    counts = candidates.groupby("isin").size().to_dict()
    if set(counts) - set(audit["isin"]):
        raise ValueError("Des candidats appartiennent à des ISIN absents de l'audit.")
    for r in audit.to_dict("records"):
        if int(r["nb_candidats"] or 0) != counts.get(r["isin"], 0):
            raise ValueError(f"Fichiers incohérents pour {r['isin']} : ne pas mélanger deux exécutions.")
    return audit, candidates


def utc_now():
    return datetime.now(timezone.utc).isoformat()


def fingerprint(row, group, args):
    content = [VERSION, row, group.sort_values(list(group.columns)).to_dict("records"),
               args.max_candidates, args.min_sessions, args.max_stale_days, args.min_history_years]
    return hashlib.sha256(json.dumps(content, sort_keys=True, ensure_ascii=False).encode()).hexdigest()


def base_row(row, fp):
    out = dict.fromkeys(FIELDS, "")
    out.update(Entreprise=row["entreprise"], ISIN=row["isin"], Pays=row["pays"], Region=row["region"],
               Secteur=row["secteur"], StatutOpenFIGI=row["statut"], ReadyForPriceCollection=False,
               PrimaryListingConfirmed=False, InputFingerprint=fp, Status="NON_TRAITE")
    return out


def attach_candidate(out, c):
    out.update(ShareClassFIGI=c["shareClassFIGI"], CompositeFIGI=c["compositeFIGI"], FIGI=c["figi"],
               Ticker_OpenFIGI=c["ticker"], ExchangeCode_OpenFIGI=c["exchCode"], Ticker_Yahoo=c["symbol"],
               Nom_OpenFIGI=c["name"], SecurityType=c["securityType"])


def finish(out, status, comment):
    out.update(Status=status, ValidationComment=comment, ReadyForPriceCollection=status == "VALIDE", CheckedAtUTC=utc_now())
    return out


def inspect_yahoo(yf, c, row, args):
    """Historique récent + dates historiques indicatives, jamais sauvegardés ici."""
    t = yf.Ticker(c["symbol"])
    try:
        recent = t.history(period="3mo", interval="1d", auto_adjust=False, actions=False, timeout=20, raise_errors=True)
        meta = t.get_history_metadata() or {}
    except Exception as exc:
        # Une erreur transport ou réponse absente n'établit pas une radiation.
        return {"status": "ERREUR_API", "reason": f"{type(exc).__name__}: {exc}"[:350]}
    data = {"Nom_Yahoo": clean(meta.get("longName") or meta.get("shortName")),
            "Exchange": clean(meta.get("exchangeName")), "ExchangeName": clean(meta.get("fullExchangeName")),
            "Currency": clean(meta.get("currency")), "QuoteType": clean(meta.get("instrumentType")),
            "ISIN_Fournisseur": clean(meta.get("isin")).upper(), "VolumePeriod": "3mo"}
    if recent.empty or "Close" not in recent:
        return {"status": "DONNEES_INSUFFISANTES", "reason": "Aucun prix récent retourné ; disponibilité non confirmée", "data": data}
    recent = recent[pd.to_numeric(recent["Close"], errors="coerce").gt(0)].sort_index()
    if recent.empty:
        return {"status": "DONNEES_INSUFFISANTES", "reason": "Aucun cours de clôture positif", "data": data}
    last = pd.Timestamp(recent.index[-1]).date()
    data["LastPriceDate"] = str(last)
    volume = pd.to_numeric(recent.get("Volume", pd.Series(dtype=float)), errors="coerce").dropna()
    volume = volume[volume >= 0]
    data["VolumeSessions"] = len(volume)
    if len(volume):
        data["AverageDailyVolume"] = round(float(volume.mean()), 2)
    # Métadonnées chart : identité de symbole et marché, devise de cotation brute.
    if clean(meta.get("symbol")).upper() != c["symbol"]:
        return {"status": "IDENTITE_A_VERIFIER", "reason": "Symbole Yahoo absent ou différent", "data": data}
    if data["Exchange"] not in c["expected_exchanges"] or data["Currency"] not in c["expected_currencies"]:
        return {"status": "IDENTITE_A_VERIFIER", "reason": "Marché ou devise non concordant avec la correspondance proposée", "data": data}
    if data["QuoteType"].upper() != "EQUITY":
        return {"status": "IDENTITE_A_VERIFIER", "reason": "Type Yahoo non EQUITY ou absent", "data": data}
    if not data["Nom_Yahoo"]:
        # Certains marchés ne fournissent pas de nom dans les métadonnées chart.
        try:
            info = t.get_info() or {}
            data["Nom_Yahoo"] = clean(info.get("longName") or info.get("shortName"))
            data["ISIN_Fournisseur"] = data["ISIN_Fournisseur"] or clean(info.get("isin")).upper()
        except Exception as exc:
            return {"status": "ERREUR_API", "reason": f"Métadonnées complémentaires : {type(exc).__name__}: {exc}"[:350], "data": data}
    provider_isin = data["ISIN_Fournisseur"]
    if provider_isin in {"-", "N/A", "NONE"}:
        provider_isin = data["ISIN_Fournisseur"] = ""
    if provider_isin and provider_isin != row["isin"]:
        return {"status": "IDENTITE_A_VERIFIER", "reason": "ISIN déclaré par le fournisseur différent", "data": data}
    if c["name_score"] < .8 or name_score(c["name"], data["Nom_Yahoo"]) < .78 or issuer_score(row["entreprise"], data["Nom_Yahoo"]) < .78:
        return {"status": "IDENTITE_A_VERIFIER", "reason": "Noms initiaux / OpenFIGI / Yahoo insuffisamment concordants", "data": data}
    # Yahoo EQUITY ne distingue pas toujours ADR, préférentielles et REIT.
    # Sans ISIN fournisseur explicite, ces types restent soumis à contrôle humain.
    if c["securityType"] != "Common Stock" and not provider_isin:
        return {"status": "IDENTITE_A_VERIFIER", "reason": "Classe spéciale : confirmer exactement l'ADR, la préférentielle ou le REIT", "data": data}
    age = (datetime.now(timezone.utc).date() - last).days
    if len(recent) < args.min_sessions or age > args.max_stale_days or age < -1 or not len(volume) or volume.mean() <= 0:
        return {"status": "DONNEES_INSUFFISANTES", "reason": f"Historique récent ou volume insuffisant (séances={len(recent)}, âge={age} j)", "data": data}
    # Échantillon mensuel max : test de profondeur sans télécharger tous les prix journaliers.
    try:
        hist = t.history(period="max", interval="1mo", auto_adjust=False, actions=False, timeout=25, raise_errors=True)
    except Exception as exc:
        return {"status": "ERREUR_API", "reason": f"Historique mensuel : {type(exc).__name__}: {exc}"[:350], "data": data}
    if hist.empty or "Close" not in hist:
        return {"status": "DONNEES_INSUFFISANTES", "reason": "Historique mensuel indisponible", "data": data}
    hist = hist[pd.to_numeric(hist["Close"], errors="coerce").gt(0)].sort_index()
    if hist.empty:
        return {"status": "DONNEES_INSUFFISANTES", "reason": "Historique mensuel sans clôture positive", "data": data}
    first = pd.Timestamp(hist.index[0]).date()
    data.update(FirstPriceDate=str(first), FirstPriceDateSource="Premier mois avec clôture positive (approximation)", HistorySampleCount=len(hist))
    if len(hist) < args.min_history_years * 12 or (last-first).days < args.min_history_years * 365 - 31:
        return {"status": "DONNEES_INSUFFISANTES", "reason": f"Moins de {args.min_history_years} années de données mensuelles", "data": data}
    data["ValidationMethod"] = "ISIN explicite + concordance" if provider_isin else "OpenFIGI ISIN exact + ticker/marché/devise/noms Yahoo concordants (ISIN Yahoo absent)"
    return {"status": "VALIDE", "reason": "Concordance opérationnelle ; primaire non certifiée", "data": data}


def validate(row, group, out, args, yf):
    if not truth(row["isin_valide"]) or truth(row["isin_duplique"]) or row["statut"] in {"ISIN_INVALIDE", "DOUBLON", "A_VERIFIER_COTATION"}:
        return finish(out, "IDENTITE_A_VERIFIER", "Audit initial bloquant : " + row["statut"])
    if row["statut"] == "ERREUR_API":
        return finish(out, "ERREUR_API", "OpenFIGI : erreur lors de l'audit initial")
    candidates, classes, types = candidates_for(row, group)
    out["ShareClassFIGI"] = ";".join(classes)
    out["SecurityType"] = ";".join(types)
    out["AlternativeTickers"] = ";".join(c["symbol"] for c in candidates)
    if not candidates:
        return finish(out, "IDENTITE_A_VERIFIER", "Classe/type non unique ou absent, ou marché non couvert par les règles")
    home = [c for c in candidates if c["home"]]
    # Ne pas substituer automatiquement une place étrangère à une place domestique.
    pool = home or candidates
    chosen = pool[:args.max_candidates]
    attach_candidate(out, chosen[0])
    if args.offline:
        return finish(out, "IDENTITE_A_VERIFIER", "Mode hors ligne : proposition seulement, aucun contrôle Yahoo")
    observations = []
    for c in chosen:
        if args.delay:
            time.sleep(args.delay)
        result = inspect_yahoo(yf, c, row, args)
        observations.append((c, result))
        if result["status"] == "ERREUR_API" and any(s in result["reason"].lower() for s in ("rate limit", "ratelimit", "too many requests", "429")):
            break
    out["TestedTickers"] = ";".join(f"{c['symbol']}:{r['status']}" for c, r in observations)
    valid = [(c, r) for c, r in observations if r["status"] == "VALIDE"]
    if len(valid) == 1:
        c, r = valid[0]
        attach_candidate(out, c)
        out.update(r.get("data", {}))
        if len(pool) > len(observations) or any(r2["status"] in {"ERREUR_API", "IDENTITE_A_VERIFIER"} for c2, r2 in observations if c2["symbol"] != c["symbol"]):
            return finish(out, "AMBIGU", "Un candidat concordant, mais alternatives non résolues : " + " | ".join(f"{c2['symbol']}: {r2['reason']}" for c2, r2 in observations if c2["symbol"] != c["symbol"])[:1200])
        if not home and not out["ISIN_Fournisseur"]:
            return finish(out, "AMBIGU", "Cotation hors pays de domiciliation : confirmation manuelle nécessaire")
        return finish(out, "VALIDE", r["reason"])
    if len(valid) > 1:
        # Le volume en nombre de titres ne permet pas une comparaison internationale fiable.
        return finish(out, "AMBIGU", "Plusieurs cotations concordantes : choisir la place principale manuellement")
    c, r = observations[0]
    attach_candidate(out, c)
    out.update(r.get("data", {}))
    statuses = {r2["status"] for _, r2 in observations}
    status = "ERREUR_API" if "ERREUR_API" in statuses else ("IDENTITE_A_VERIFIER" if "IDENTITE_A_VERIFIER" in statuses else "DONNEES_INSUFFISANTES")
    return finish(out, status, " | ".join(f"{c2['symbol']}: {r2['reason']}" for c2, r2 in observations)[:1500])


def save(rows, path):
    # Collision de ticker entre ISIN distincts : bloquer les deux, sans choisir arbitrairement.
    by_ticker = Counter(r["Ticker_Yahoo"] for r in rows if r["Ticker_Yahoo"])
    for r in rows:
        if r["Status"] == "VALIDE" and by_ticker[r["Ticker_Yahoo"]] > 1:
            finish(r, "AMBIGU", "Même ticker proposé pour plusieurs ISIN : contrôle indispensable")
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_suffix(".tmp")
    pd.DataFrame(rows, columns=FIELDS).to_csv(tmp, index=False, encoding="utf-8-sig")
    tmp.replace(path)


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--input-dir", type=Path, default=ROOT / "outputs/verification_isin")
    parser.add_argument("--output", type=Path, default=ROOT / "outputs/validation_tickers/security_master.csv")
    parser.add_argument("--limit", type=int, help="Test des N premiers titres, affichage uniquement (aucun CSV modifié)")
    parser.add_argument("--offline", action="store_true", help="Test local des propositions, sans Yahoo ni export")
    parser.add_argument("--refresh", action="store_true", help="Revalider aussi les lignes VALIDE précédemment enregistrées")
    parser.add_argument("--max-candidates", type=int, default=3, help="Nombre maximum de tickers interrogés par ISIN")
    parser.add_argument("--delay", type=float, default=1.5, help="Pause entre interrogations de tickers, secondes")
    parser.add_argument("--min-sessions", type=int, default=20, help="Minimum de clôtures positives sur 3 mois")
    parser.add_argument("--max-stale-days", type=int, default=14, help="Âge maximal du dernier cours, jours calendaires")
    parser.add_argument("--min-history-years", type=int, default=3, help="Profondeur minimale indicative (modifiable)")
    args = parser.parse_args()
    if any(v < 1 for v in (args.max_candidates, args.min_sessions, args.max_stale_days, args.min_history_years)) or args.delay < 0 or (args.limit is not None and args.limit < 1):
        parser.error("Les seuils et la limite doivent être positifs ; la pause doit être >= 0.")
    if args.output.resolve().is_relative_to(args.input_dir.resolve()):
        parser.error("La sortie doit rester hors du dossier des données OpenFIGI.")
    audit, candidates = read_inputs(args.input_dir)
    if len(audit) != 353:
        print(f"Attention : {len(audit)} titres en entrée, et non les 353 attendus pour GreenRock.")
    print(f"Entrées : {len(audit)} titres, {len(candidates)} candidats OpenFIGI.")
    yf = None
    if not args.offline:
        try:
            import yfinance as yf
        except ImportError:
            sys.exit("yfinance absent : python -m pip install yfinance")
    preview = args.offline or args.limit is not None
    previous = {}
    if not preview and not args.refresh and args.output.exists():
        old = pd.read_csv(args.output, dtype=str, keep_default_na=False, encoding="utf-8-sig")
        if set(FIELDS) <= set(old.columns) and not old.ISIN.duplicated().any():
            previous = {r["ISIN"]: r for r in old.to_dict("records") if r["Status"] == "VALIDE"}
    groups = {k: v for k, v in candidates.groupby("isin", sort=False)}
    inputs = audit.head(args.limit) if args.limit is not None else audit
    jobs = []
    for row in inputs.to_dict("records"):
        group = groups.get(row["isin"], candidates.iloc[0:0])
        fp = fingerprint(row, group, args)
        out = base_row(row, fp)
        if row["isin"] in previous and previous[row["isin"]]["InputFingerprint"] == fp:
            old = previous[row["isin"]]
            # Ne réutiliser une validation que si elle reste récente.
            try:
                fresh = (datetime.now(timezone.utc).date() - pd.Timestamp(old["LastPriceDate"]).date()).days <= args.max_stale_days
            except Exception:
                fresh = False
            if fresh:
                out = {k: old.get(k, "") for k in FIELDS}
                out["ReadyForPriceCollection"] = True
        jobs.append((row, group, out))
    rows = [j[2] for j in jobs]
    consecutive_errors = 0
    try:
        for i, (row, group, out) in enumerate(jobs, 1):
            if out["Status"] == "NON_TRAITE":
                validate(row, group, out, args, yf)
            print(f"{i}/{len(jobs)} {out['Entreprise']} | {out['Ticker_Yahoo'] or '-'} | {out['Status']} | {out['ValidationComment'][:160]}", flush=True)
            consecutive_errors = consecutive_errors + 1 if out["Status"] == "ERREUR_API" else 0
            # Sauvegarde progressive dans le même CSV ; lignes non traitées explicitement bloquées.
            if not preview and (i % 5 == 0 or i == len(jobs)):
                save(rows, args.output)
            limited = out["Status"] in {"ERREUR_API", "AMBIGU"} and any(s in out["ValidationComment"].lower() for s in ("rate limit", "ratelimit", "too many requests", "429"))
            if not args.offline and (limited or consecutive_errors >= 5):
                print("Arrêt prudent : erreurs API répétées ou limitation Yahoo. Relancer ultérieurement sans --refresh.")
                break
    except KeyboardInterrupt:
        print("\nInterruption utilisateur ; résultats partiels conservés si exécution complète.")
    finally:
        if not preview:
            save(rows, args.output)
            print(f"Fichier principal : {args.output}")
        else:
            print("Mode test : aucun fichier de sortie créé ni modifié.")
        print("BILAN :", json.dumps(dict(Counter(r["Status"] for r in rows)), ensure_ascii=False))
        print("Prêts pour collecte :", sum(truth(r["ReadyForPriceCollection"]) for r in rows), "/", len(rows))


if __name__ == "__main__":
    try:
        main()
    except (OSError, ValueError, pd.errors.ParserError) as exc:
        sys.exit(f"ERREUR : {exc}")
