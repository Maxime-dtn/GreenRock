#!/usr/bin/env python3
"""GreenInvestment — audit ISIN et préparation du référentiel titres.

Usage : python verification_isin.py --local-only
Dépendances : pip install pandas openpyxl
API : https://www.openfigi.com/api/documentation (v3)
La clé facultative est lue depuis OPENFIGI_API_KEY, jamais écrite sur disque.
Les rapprochements proposés ne sont PAS des validations de cotation.
"""
from __future__ import annotations

import argparse
from collections import Counter
from datetime import datetime, timezone
from difflib import SequenceMatcher
from http.client import HTTPException
import json
import math
import os
from pathlib import Path
import re
from tempfile import NamedTemporaryFile
import time
import unicodedata
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen

import pandas as pd

ROOT = Path(__file__).resolve().parent
DEFAULT_INPUT = ROOT / "Data" / "GreenInvestment_ISIN_nettoye.xlsx"
DEFAULT_OUTPUT = ROOT / "outputs" / "verification_isin"
API_URL = "https://api.openfigi.com/v3/mapping"
SHEET = "Classement_362"
FIELDS = ("figi", "name", "ticker", "exchCode", "securityType", "securityType2",
          "marketSector", "shareClassFIGI", "compositeFIGI", "securityDescription")
# Indices géographiques, pas une preuve de cotation primaire. Codes OpenFIGI,
# distincts des MIC : https://www.openfigi.com/about/exchange-codes
COUNTRY_HINTS = {
    "United States": "US", "Canada": "CN", "France": "FP", "Germany": "GR",
    "United Kingdom": "LN", "Switzerland": "SW", "Netherlands": "NA",
    "Sweden": "SS", "Spain": "SM", "Denmark": "DC", "Italy": "IM",
    "Finland": "FH", "Belgium": "BB", "Ireland": "ID", "Greece": "GA",
    "Japan": "JP", "Austria": "AV", "Luxembourg": "LX", "India": "IN",
    "Thailand": "TB", "Israel": "IT", "South Africa": "SJ", "Slovenia": "SV",
}
LEGAL_WORDS = {"SA", "SAS", "SE", "AG", "NV", "PLC", "LTD", "LIMITED", "INC",
               "CORP", "CORPORATION", "CO", "COMPANY", "GROUP", "HOLDINGS", "HOLDING",
               "AB", "ASA", "SPA", "OYJ", "AS", "CLASS", "CL"}


def clean(value):
    return "" if pd.isna(value) else str(value).strip()


def normalize_isin(value):
    return re.sub(r"\s+", "", clean(value)).upper()


def valid_isin(isin):
    """ISO 6166 : format et clé de contrôle Luhn (pas l'existence du titre)."""
    if not re.fullmatch(r"[A-Z]{2}[A-Z0-9]{9}[0-9]", isin):
        return False
    digits = "".join(str(ord(c) - 55) if c.isalpha() else c for c in isin)
    total = sum((2 * int(c) - 9 if int(c) >= 5 else 2 * int(c))
                if i % 2 else int(c) for i, c in enumerate(reversed(digits)))
    return total % 10 == 0


def name_tokens(name):
    s = unicodedata.normalize("NFKD", str(name or ""))
    s = "".join(c for c in s if not unicodedata.combining(c)).upper()
    s = re.sub(r"(?<=\w)['’](?=\w)", "", s)
    s = re.sub(r"\bA\s*/\s*S\b", "AS", s)
    tokens = re.findall(r"[A-Z0-9]+", s)
    return [t for t in tokens if t not in LEGAL_WORDS]


def name_similarity(left, right):
    """Heuristique [0,1] : aide au tri, jamais probabilité de correspondance."""
    a, b = name_tokens(left), name_tokens(right)
    if not a or not b:
        return 0.0
    sa, sb = set(a), set(b)
    overlap = 2 * len(sa & sb) / (len(sa) + len(sb))
    ratio = SequenceMatcher(None, " ".join(a), " ".join(b)).ratio()
    return round(max(overlap, ratio), 4)


def utc_now():
    return datetime.now(timezone.utc).isoformat()


def write_json(path, data):
    with NamedTemporaryFile(mode="w", encoding="utf-8", dir=path.parent, delete=False) as tmp:
        temp_path = Path(tmp.name)
        try:
            json.dump(data, tmp, ensure_ascii=False, indent=2)
            tmp.close()
            temp_path.replace(path)
        finally:
            temp_path.unlink(missing_ok=True)


def load_cache(path):
    if not path.exists():
        return {}
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        if isinstance(data, dict):
            return data
    except (OSError, ValueError):
        pass
    raise ValueError(f"Cache illisible : {path}. Renommez-le avant de relancer.")


def cache_key(isin, include_unlisted):
    return f"v3|{isin}|unlisted={int(include_unlisted)}"


def response_kind(response):
    if not isinstance(response, dict):
        return None
    fields = {"data", "warning", "error"} & response.keys()
    if fields == {"data"}:
        data = response["data"]
        if isinstance(data, list) and data and all(
            isinstance(c, dict) and isinstance(c.get("figi"), str) and c["figi"].strip()
            for c in data
        ):
            return "data"
    if len(fields) == 1 and fields != {"data"}:
        kind = next(iter(fields))
        if isinstance(response[kind], str) and response[kind].strip():
            return kind
    return None


def fresh(entry, days):
    if not isinstance(entry, dict) or response_kind(entry.get("response")) not in {"data", "warning"}:
        return False
    try:
        age = datetime.now(timezone.utc) - datetime.fromisoformat(entry["queried_at"])
        return 0 <= age.total_seconds() < days * 86400
    except (KeyError, TypeError, ValueError):
        return False


class OpenFIGI:
    def __init__(self, api_key=None):
        self.api_key = api_key
        self.batch_size = 100 if api_key else 10
        # Marge sous les limites officielles de 250 / 25 requêtes par minute.
        self.interval = 0.27 if api_key else 2.6
        self.last_request = 0.0

    def mapping(self, isins, include_unlisted=False):
        jobs = [{"idType": "ID_ISIN", "idValue": isin,
                 "includeUnlistedEquities": include_unlisted} for isin in isins]
        request = Request(API_URL, data=json.dumps(jobs).encode("utf-8"),
                          headers={"Content-Type": "application/json", "Accept": "application/json"},
                          method="POST")
        if self.api_key:
            request.add_unredirected_header("X-OPENFIGI-APIKEY", self.api_key)
        for attempt in range(5):
            time.sleep(max(0, self.interval - (time.monotonic() - self.last_request)))
            self.last_request = time.monotonic()
            try:
                with urlopen(request, timeout=30) as resp:
                    data = json.load(resp)
            except HTTPError as exc:
                status, headers = exc.code, exc.headers
                exc.close()
                if status != 429 and not 500 <= status < 600:
                    raise RuntimeError(f"OpenFIGI : HTTP {status}. Vérifier la clé et la requête.") from None
                if attempt == 4:
                    raise RuntimeError(f"OpenFIGI : HTTP {status}, tentatives épuisées.") from None
                wait = 2 ** attempt
                retry_after = headers.get("Retry-After", headers.get("ratelimit-reset", ""))
                if retry_after.isascii() and retry_after.isdecimal():
                    wait = max(wait, int(retry_after))
                time.sleep(wait)
                continue
            except (URLError, OSError, HTTPException) as exc:
                if attempt == 4:
                    reason = exc.reason if isinstance(exc, URLError) else exc
                    raise RuntimeError(f"OpenFIGI inaccessible après 5 tentatives : {reason}") from None
                time.sleep(2 ** attempt)
                continue
            except ValueError:
                raise RuntimeError("Réponse OpenFIGI illisible (JSON invalide).") from None
            if not isinstance(data, list) or len(data) != len(jobs):
                raise RuntimeError("Nombre de résultats OpenFIGI différent du nombre d’ISIN du lot.")
            return data
        raise RuntimeError("Échec de la requête OpenFIGI.")


def fetch_many(isins, unlisted, api, cache, cache_path, days, refresh):
    """Cache par ISIN et mode de requête ; les erreurs ne sont pas mémorisées."""
    results = {}
    pending = []
    for isin in isins:
        entry = cache.get(cache_key(isin, unlisted), {})
        if not refresh and fresh(entry, days):
            results[isin] = {**entry, "from_cache": True}
        else:
            pending.append(isin)
    print(f"OpenFIGI (non-cotés inclus : {unlisted}) : {len(results)} en cache, {len(pending)} à interroger.")
    for start in range(0, len(pending), api.batch_size):
        batch = pending[start:start + api.batch_size]
        try:
            data = api.mapping(batch, unlisted)
        except RuntimeError as exc:
            print(f"ERREUR : {exc}. Résultats partiels conservés ; relancer pour reprendre.")
            for isin in batch:
                results[isin] = {"response": {"error": str(exc)}, "queried_at": "", "from_cache": False}
            for isin in pending[start + len(batch):]:
                results[isin] = {"response": {"error": "Lot non interrogé après l’échec du lot précédent"},
                                 "queried_at": "", "from_cache": False}
            break
        for isin, response in zip(batch, data):
            kind = response_kind(response)
            if kind is None:
                response = {"error": "Résultat OpenFIGI incomplet ou inattendu pour cet ISIN"}
            entry = {"response": response, "queried_at": utc_now()}
            results[isin] = {**entry, "from_cache": False}
            if kind in {"data", "warning"}:
                cache[cache_key(isin, unlisted)] = entry
        write_json(cache_path, cache)
        print(f"  {start + len(batch)}/{len(pending)} traités")
    return results


def read_universe(path, sheet):
    df = pd.read_excel(path, sheet_name=sheet, dtype=str, keep_default_na=False)
    required = {"ISIN", "Nom de l’entreprise", "Pays", "Région", "Secteur d’activité"}
    if not required.issubset(df.columns):
        raise ValueError(f"Colonnes manquantes : {sorted(required - set(df.columns))}")
    rows = []
    for idx, row in df.iterrows():
        rows.append({"ligne_excel": idx + 2, "isin_original": row["ISIN"],
                     "isin": normalize_isin(row["ISIN"]), "entreprise": clean(row["Nom de l’entreprise"]),
                     "pays": clean(row["Pays"]), "region": clean(row["Région"]),
                     "secteur": clean(row["Secteur d’activité"])})
    counts = Counter(r["isin"] for r in rows if r["isin"])
    for row in rows:
        row["isin_valide"] = valid_isin(row["isin"])
        row["isin_duplique"] = counts[row["isin"]] > 1
    return rows


def get_candidates(row, entry, mode):
    result = []
    seen = set()
    for c in entry.get("response", {}).get("data", []) or []:
        if not isinstance(c, dict):
            continue
        figi = c.get("figi")
        if figi and figi in seen:
            continue
        if figi:
            seen.add(figi)
        candidate = {k: c.get(k) or "" for k in FIELDS}
        types = {str(candidate[k]).strip().casefold() for k in ("securityType", "securityType2")} - {""}
        candidate.update({
            "ligne_excel": row["ligne_excel"], "isin": row["isin"], "entreprise": row["entreprise"],
            "pays": row["pays"], "similarite_nom": name_similarity(row["entreprise"], candidate["name"]),
            "action_ordinaire": candidate["marketSector"] == "Equity" and types == {"common stock"},
            "indice_pays": bool(COUNTRY_HINTS.get(row["pays"])) and candidate["exchCode"] == COUNTRY_HINTS[row["pays"]],
            "figi_composite": bool(figi) and figi == candidate["compositeFIGI"],
            "mode_recherche": mode, "date_requete_utc": entry.get("queried_at", ""),
        })
        result.append(candidate)
    return sorted(result, key=lambda x: (x["action_ordinaire"], x["similarite_nom"] >= 0.8,
                                         x["indice_pays"], x["figi_composite"], x["similarite_nom"]), reverse=True)


def classify(row, entry, mode):
    """Sélection prudente : conserver les alternatives ; ne jamais corriger l'ISIN."""
    base = {**row, "statut": "", "motif": "", "nb_candidats": 0, "nb_actions_ordinaires": 0,
            "nb_classes_figi": 0, "mode_recherche": mode, "date_requete_utc": entry.get("queried_at", ""),
            "depuis_cache": entry.get("from_cache", False), "similarite_nom": "",
            **{f"proposition_{k}": "" for k in FIELDS}}
    if not row["isin_valide"]:
        base.update(statut="ISIN_INVALIDE", motif="Format ou clé Luhn invalide")
        return base, []
    if mode == "local":
        base.update(statut="DOUBLON" if row["isin_duplique"] else "A_INTERROGER", motif="Contrôle local uniquement")
        return base, []
    candidates = get_candidates(row, entry, mode)
    equity = [c for c in candidates if c["action_ordinaire"]]
    compatible = [c for c in equity if c["similarite_nom"] >= 0.8]
    plausible = [c for c in compatible if str(c["ticker"]).strip()]
    classes = {c["shareClassFIGI"] for c in equity if c["shareClassFIGI"]}
    base.update(nb_candidats=len(candidates), nb_actions_ordinaires=len(equity), nb_classes_figi=len(classes))
    response = entry.get("response", {})
    proposal = None
    if row["isin_duplique"]:
        status, reason = "DOUBLON", "ISIN répété dans le classeur ; vérifier les lignes"
    elif response_kind(response) not in {"data", "warning"}:
        status, reason = "ERREUR_API", str(response.get("error", "Pas de réponse"))
    elif not candidates:
        status, reason = "INTROUVABLE", str(response.get("warning", "Aucun FIGI retourné"))
    elif mode == "incluant_non_cotes":
        status, reason = "A_VERIFIER_COTATION", "Trouvé seulement en incluant les non-cotés : vérifier radiation, changement d'ISIN ou autre statut"
    elif not equity:
        status, reason = "TYPE_A_VERIFIER", "Aucune action ordinaire identifiée ; examiner les autres types de titres"
    elif len(classes) > 1:
        status, reason = "AMBIGU", "Plusieurs classes FIGI distinctes ; vérifier la catégorie d'action"
    elif not compatible:
        status, reason = "NOM_A_VERIFIER", "Nom absent ou similarité insuffisante"
    elif not plausible:
        status, reason = "METADONNEES_A_VERIFIER", "Ticker absent pour les actions ordinaires au nom compatible"
    elif len(equity) == 1 and len(plausible) == 1:
        status, reason = "PROPOSITION_UNIQUE", "Une action ordinaire et nom compatible ; validation du fournisseur encore requise"
        proposal = plausible[0]
    else:
        # Le pays est celui de l'entreprise, non nécessairement de sa cotation.
        # Une proposition composite n'est jamais présentée comme une place primaire validée.
        preferred = [c for c in plausible if c["indice_pays"] and c["figi_composite"]]
        if len(preferred) == 1 and all(c["shareClassFIGI"] for c in equity):
            proposal = preferred[0]
            status, reason = "PROPOSITION_COMPOSITE", "Plusieurs cotations ; composite du pays proposé à titre indicatif"
        else:
            status, reason = "AMBIGU", "Plusieurs cotations possibles ; aucun choix automatique"
    base.update(statut=status, motif=reason)
    if proposal:
        base.update({f"proposition_{k}": proposal[k] for k in FIELDS})
        base["similarite_nom"] = proposal["similarite_nom"]
    return base, candidates


def export(rows, candidates, output):
    master = pd.DataFrame(rows)
    master.to_csv(output / "audit_isin.csv", index=False, encoding="utf-8-sig")
    pd.DataFrame(candidates, columns=["ligne_excel", "isin", "entreprise", "pays", *FIELDS,
                                    "similarite_nom", "action_ordinaire", "indice_pays", "figi_composite",
                                    "mode_recherche", "date_requete_utc"]).to_csv(
                                        output / "candidats_openfigi.csv", index=False, encoding="utf-8-sig")
    # Un référentiel PROVISOIRE : champs à compléter après validation auprès du fournisseur.
    ref = master[["isin", "isin_original", "ligne_excel", "entreprise", "pays", "region", "secteur", "statut",
                  "proposition_figi", "proposition_name", "proposition_ticker", "proposition_exchCode",
                  "proposition_securityType", "proposition_securityType2", "proposition_marketSector",
                  "proposition_compositeFIGI", "proposition_shareClassFIGI", "date_requete_utc"]].copy()
    for col in ("figi_valide", "ticker_fournisseur", "mic", "devise_cotation", "statut_cotation", "source_validation"):
        ref[col] = ""
    ref["pret_collecte_prix"] = False
    # Le fichier de travail manuel n'est jamais écrasé par une nouvelle exécution.
    ref.to_csv(output / "security_master_provisoire.csv", index=False, encoding="utf-8-sig")
    template = output / "security_master_a_valider.csv"
    try:
        with template.open("x", encoding="utf-8-sig", newline="") as handle:
            ref.to_csv(handle, index=False)
    except FileExistsError:
        print(f"Fichier de validation manuelle conservé : {template}")
    counts = master["statut"].value_counts().to_dict()
    summary = {"date_utc": utc_now(), "nb_lignes": len(master),
               "nb_isin_valides": int(master["isin_valide"].sum()),
               "nb_lignes_dupliquees": int(master["isin_duplique"].sum()), "statuts": counts,
               "nb_candidats": len(candidates), "nb_prets_collecte_prix": 0}
    write_json(output / "resume_audit.json", summary)
    print("\nBILAN :", json.dumps(summary, ensure_ascii=False, indent=2))
    print(f"Résultats : {output.resolve()}")


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--input", type=Path, default=DEFAULT_INPUT,
                        help=f"Classeur source (par défaut : {DEFAULT_INPUT.relative_to(ROOT)})")
    parser.add_argument("--sheet", default=SHEET)
    parser.add_argument("--output", type=Path, default=DEFAULT_OUTPUT,
                        help=f"Dossier de sortie (par défaut : {DEFAULT_OUTPUT.relative_to(ROOT)})")
    parser.add_argument("--cache-days", type=float, default=30, help="Durée de validité du cache, en jours")
    parser.add_argument("--refresh", action="store_true", help="Ignorer les résultats en cache")
    parser.add_argument("--local-only", action="store_true", help="Contrôler le fichier sans connexion API")
    parser.add_argument("--limit", type=int, help="Tester uniquement les N premières lignes")
    args = parser.parse_args()
    if not math.isfinite(args.cache_days) or args.cache_days <= 0 or (args.limit is not None and args.limit <= 0):
        parser.error("--cache-days et --limit doivent être positifs")
    try:
        rows = read_universe(args.input, args.sheet)
    except (OSError, ValueError) as exc:
        parser.error(str(exc))
    if args.limit:
        rows = rows[:args.limit]
    if not rows:
        parser.error("Univers vide")
    # Un test ne doit pas écraser un audit complet.
    output = args.output / f"test_{args.limit}" if args.limit else args.output
    if args.local_only:
        output = output / "local_only"
    output.mkdir(parents=True, exist_ok=True)
    cache_path = args.output / "cache_openfigi.json"
    first, fallback = {}, {}
    if not args.local_only:
        try:
            cache = load_cache(cache_path)
        except ValueError as exc:
            parser.error(str(exc))
        api = OpenFIGI(os.getenv("OPENFIGI_API_KEY", "").strip())
        isins = list(dict.fromkeys(r["isin"] for r in rows if r["isin_valide"]))
        first = fetch_many(isins, False, api, cache, cache_path, args.cache_days, args.refresh)
        missing = [isin for isin in isins if "warning" in first.get(isin, {}).get("response", {})]
        if missing:
            fallback = fetch_many(missing, True, api, cache, cache_path, args.cache_days, args.refresh)
        if not cache_path.exists():
            write_json(cache_path, cache)
    master, all_candidates = [], []
    for row in rows:
        isin = row["isin"]
        if args.local_only:
            entry, mode = {}, "local"
        elif isin in fallback:
            entry, mode = fallback[isin], "incluant_non_cotes"
        else:
            entry, mode = first.get(isin, {}), "cotes_par_defaut"
        record, candidates = classify(row, entry, mode)
        master.append(record)
        all_candidates.extend(candidates)
    export(master, all_candidates, output)
    return 2 if any(
        "error" in entry["response"] for results in (first, fallback) for entry in results.values()
    ) else 0


if __name__ == "__main__":
    raise SystemExit(main())
