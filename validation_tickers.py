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
VERSION = "1.3"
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
# Rapprochements documentés, limités à l'ISIN, au code marché, au ticker FIGI
# et au type exact. Ne dispensent jamais des contrôles Yahoo ni des prix.
# Source émetteur / place, et convention Yahoo si nécessaire (14/12/2026).
DOCUMENTED_LISTINGS = {
    "ES0105563003": ("SM", "ANE", "Common Stock", "ANE.MC", "https://www.cnmv.es/portal/ancv/isin?isin=ES0105563003&lang=es"),
    "DK0060094928": ("DC", "ORSTED", "Common Stock", "ORSTED.CO", "https://view.news.eu.nasdaq.com/view?id=bfbfab02760159420e99cfb9c6cbd54b8&lang=en"),
    "DK0062498333": ("DC", "NOVOB", "Common Stock", "NOVO-B.CO", "https://www.novonordisk.com/investors/stock-information.html"),
    "SE0000112724": ("SS", "SCAB", "Common Stock", "SCA-B.ST", "https://www.sca.com/en/investors/the-share/trade-information/"),
    "SE0017486889": ("SS", "ATCOA", "Common Stock", "ATCO-A.ST", "https://www.atlascopcogroup.com/en/investors/atlas-copco-ab-share/share-information"),
    "IE00BTN1Y115": ("US", "MDT", "Common Stock", "MDT", "https://investorrelations.medtronic.com/investor-FAQs"),
    "FR0010040865": ("FP", "GFC", "REIT", "GFC.PA", "https://www.gecina.fr/fr/investisseurs/action-gecina"),
    "US74340W1036": ("US", "PLD", "REIT", "PLD", "https://zertifikate.morganstanley.com/basiswertdetails/pld_us_equity"),
}

# Corrections de syntaxe Yahoo vérifiées sur les fiches du fournisseur (14/12/2026).
# Clé ISIN + marché + ticker FIGI + type : ne modifie pas une autre classe de titres.
# Ce ne sont PAS des validations de l’identité ni des dérogations aux contrôles.
SYMBOL_FORMAT_FIXES = {
    ('DK0060448595', 'DC', 'COLOB', 'Common Stock'): 'COLO-B.CO',  # https://finance.yahoo.com/quote/COLO-B.CO/
    ('SE0000171100', 'SS', 'SSABA', 'Common Stock'): 'SSAB-A.ST',  # https://finance.yahoo.com/quote/SSAB-A.ST/
    ('GB00BDR05C01', 'LN', 'NG/', 'Common Stock'): 'NG.L',  # https://finance.yahoo.com/quote/NG.L/
    ('SE0000108656', 'SS', 'ERICB', 'Common Stock'): 'ERIC-B.ST',  # https://finance.yahoo.com/quote/ERIC-B.ST/
    ('SE0000115446', 'SS', 'VOLVB', 'Common Stock'): 'VOLV-B.ST',  # https://finance.yahoo.com/quote/VOLV-B.ST/
    ('SE0000202624', 'SS', 'GETIB', 'Common Stock'): 'GETI-B.ST',  # https://finance.yahoo.com/quote/GETI-B.ST/
    ('DK0010244508', 'DC', 'MAERSKB', 'Common Stock'): 'MAERSK-B.CO',  # https://finance.yahoo.com/quote/MAERSK-B.CO/
    ('GB0007980591', 'LN', 'BP/', 'Common Stock'): 'BP.L',  # https://finance.yahoo.com/quote/BP.L/
    ('GB00B63H8491', 'LN', 'RR/', 'Common Stock'): 'RR.L',  # https://finance.yahoo.com/quote/RR.L/
    ('GB00B39J2M42', 'LN', 'UU/', 'Common Stock'): 'UU.L',  # https://finance.yahoo.com/quote/UU.L/
    ('SE0000106270', 'SS', 'HMB', 'Common Stock'): 'HM-B.ST',  # https://finance.yahoo.com/quote/HM-B.ST/
    ('GB0009223206', 'LN', 'SN/', 'Common Stock'): 'SN.L',  # https://finance.yahoo.com/quote/SN.L/
    ('SE0021921269', 'SS', 'SAABB', 'Common Stock'): 'SAAB-B.ST',  # https://finance.yahoo.com/quote/SAAB-B.ST/
    ('DK0010181759', 'DC', 'CARLB', 'Common Stock'): 'CARL-B.CO',  # https://finance.yahoo.com/quote/CARL-B.CO/
    ('SE0009778848', 'SS', 'MCOVB', 'Common Stock'): 'MCOV-B.ST',  # https://finance.yahoo.com/quote/MCOV-B.ST/
    ('GB0002634946', 'LN', 'BA/', 'Common Stock'): 'BA.L',  # https://finance.yahoo.com/quote/BA.L/
}

# v1.3 : cotations existantes documentées, pas nécessairement une primaire unique.
# Choix opérationnel : préférer une place de référence avec historique exploitable ;
# pour les doubles cotations, la place retenue est une décision de collecte.
NEW_LISTINGS = {'CNE100000296': ('HK', '1211', 'Common Stock', '1211.HK', 'https://etp.morganstanley.com/fr/en/underlying-details/1211_hk_equity'),
 'US09075V1026': ('US', 'BNTX', 'ADR', 'BNTX', 'https://www.sec.gov/Archives/edgar/data/1776985/000119312525243618/d941432d425.htm'),
 'NL0015002SN0': ('GY',
                  'QIA',
                  'Common Stock',
                  'QIA.DE',
                  'https://corporate.qiagen.com/English/investor-relations/resources-and-newsroom/faqs/default.aspx'),
 'DE0007664039': ('GY',
                  'VOW3',
                  'Preference',
                  'VOW3.DE',
                  'https://annualreport2025.volkswagen-group.com/group-management-report/shares-and-bonds/share-key-figures.html'),
 'CH1216478797': ('NA',
                  'DSFIR',
                  'Common Stock',
                  'DSFIR.AS',
                  'https://investors.dsm-firmenich.com/en/investors/shares-adrs/share-information.html'),
 'NL00150001Q9': ('IM', 'STLAM', 'Common Stock', 'STLAM.MI', 'https://live.euronext.com/nl/product/equities/NL00150001Q9-MTAA'),
 'NL0000226223': ('FP',
                  'STMPA',
                  'Common Stock',
                  'STMPA.PA',
                  'https://live.euronext.com/en/product/equities/nl0000226223-xpar/market-information'),
 'DE0006048432': ('GY', 'HEN3', 'Preference', 'HEN3.DE', 'https://www.henkel.com/investors-and-analysts/shares'),
 'GB00BDSFG982': ('US',
                  'FTI',
                  'Common Stock',
                  'FTI',
                  'https://www.technipfmc.com/en/investors/financial-news-releases/press-release/technipfmc-announces-completion-of-delisting-of-shares-on-euronext-paris/'),
 'IE000S9YS762': ('US',
                  'LIN',
                  'Common Stock',
                  'LIN',
                  'https://assets.linde.com/-/media/global/corporate/corporate/documents/investors/credit-investors/linde_dip-2026_1st-supplement-dated-30-october-2026.pdf'),
 'FR0013326246': ('FP', 'URW', 'REIT', 'URW.PA', 'https://westfieldgroup.com/investors/share/share-information'),
 'IE0001827041': ('US', 'CRH', 'Common Stock', 'CRH', 'https://www.sec.gov/Archives/edgar/data/849395/000165495423012100/a1355n.htm'),
 'MHY8162K2046': ('US', 'SBLK', 'Common Stock', 'SBLK', 'https://www.starbulk.com/gr/en/euronext-athens-faqs/'),
 'LU1598757687': ('NA', 'MT', 'Common Stock', 'MT.AS', 'https://live.euronext.com/en/product/equities/LU1598757687-xams'),
 'IE00BWT6H894': ('US', 'FLUT', 'Common Stock', 'FLUT', 'https://www.sec.gov/Archives/edgar/data/1635327/000119312524017407/d680440dex991.htm'),
 'LU0075646355': ('NO', 'SUBC', 'Common Stock', 'SUBC.OL', 'https://www.subsea7.com/en/investors/shareholder-centre/faqs.html'),
 'INE089A01031': ('IS',
                  'DRRD',
                  'Common Stock',
                  'DRREDDY.NS',
                  'https://nsearchives.nseindia.com/corporate/ixbrl/INTEGRATED_FILING_INDAS_177024_22072026184701_iXBRL_WEB.html'),
 'NL0015001FS8': ('SM',
                  'FER',
                  'Common Stock',
                  'FER.MC',
                  'https://www.sec.gov/Archives/edgar/data/1468522/000146852226000062/delistingeffectiveness.htm'),
 'NL0000235190': ('FP', 'AIR', 'Common Stock', 'AIR.PA', 'https://live.euronext.com/en/product/equities/nl0000235190-xpar'),
 'NL0015002J37': ('US', 'JBS', 'Common Stock', 'JBS', 'https://www.sec.gov/Archives/edgar/data/1791942/000179194226000011/jbsay-20260930.htm'),
 'MHY1771G1026': ('US', 'CMRE', 'Common Stock', 'CMRE', 'https://stockanalysis.com/stocks/cmre/company/'),
 'NL0010696654': ('US', 'QURE', 'Common Stock', 'QURE', 'https://www.finanzen.net/aktien/uniqure-aktie'),
 'FR0000130452': ('FP', 'FGR', 'Common Stock', 'FGR.PA', 'https://live.euronext.com/fr/product/equities/fr0000130452-xpar'),
 'GB00B5ZN1N88': ('LN', 'SGRO', 'REIT', 'SGRO.L', 'https://www.londonstockexchange.com/en/quote/equity/SGRO/segro-plc'),
 'JE00BV7DQ550': ('US',
                  'AMCR',
                  'Common Stock',
                  'AMCR',
                  'https://www.sec.gov/Archives/edgar/data/1503123/000094040026028747/xslFormNPORT-P_X01/primary_doc.xml'),
 'IE00028FXN24': ('US', 'SW', 'Common Stock', 'SW', 'https://www.sec.gov/Archives/edgar/data/1732845/000110465924071256/tm2416911d1_425.htm'),
 'BMG9108L1735': ('US', 'TEN', 'Common Stock', 'TEN', 'https://www.sec.gov/Archives/edgar/data/1166663/000119312526144027/d49235d20f.htm'),
 'CA87261Y1060': ('US', 'TMC', 'Common Stock', 'TMC', 'https://digital.fidelity.com/prgw/digital/research/quote/dashboard/summary?symbol=TMC'),
 'JE00B4T3BW64': ('LN', 'GLEN', 'Common Stock', 'GLEN.L', 'https://www.glencore.com/investors/shareholder-centre/shareholder-faqs'),
 'CH0334081137': ('US', 'CRSP', 'Common Stock', 'CRSP', 'https://www.boursorama.com/cours/CRSP/'),
 'FO0000000179': ('NO', 'BAKKA', 'Common Stock', 'BAKKA.OL', 'https://live.euronext.com/en/product/equities/FO0000000179-XOSL'),
 'DE000FRE5EN2': ('GY', 'FRE', 'Common Stock', 'FRE.DE', 'https://www.fresenius.com/faq'),
 'LU2598331598': ('IM',
                  'TEN',
                  'Common Stock',
                  'TEN.MI',
                  'https://ir.tenaris.com/news-releases/news-release-details/tenaris-announces-new-central-securities-depository-and-isin'),
 'GB00BMWC6P49': ('LN', 'MNDI', 'Common Stock', 'MNDI.L', 'https://www.mondigroup.com/investors/share-price/'),
 'GB00BN49H029': ('NO', 'CDLR', 'Common Stock', 'CDLR.OL', 'https://newsweb.oslobors.no/message/685657')}
DOCUMENTED_LISTINGS.update(NEW_LISTINGS)

# Anciens ISIN : le fichier Excel reste la source à corriger par l'utilisateur.
OBSOLETE_ISINS = {'DE0005785604': ('DE000FRE5EN2', '2026-08-13', 'https://www.fresenius.com/faq'),
 'LU0156801721': ('LU2598331598',
                  '2023-10-31',
                  'https://ir.tenaris.com/news-releases/news-release-details/tenaris-announces-new-central-securities-depository-and-isin'),
 'GB00B1CRLC47': ('GB00BMWC6P49', '2024-01-29', 'https://www.mondigroup.com/investors/share-price/'),
 'DK0061412772': ('GB00BN49H029', '2026-11-05', 'https://newsweb.oslobors.no/message/685657')}

# Variantes exactes des noms relevées dans le Security Master du 14/12/2026.
# La clé inclut l'ISIN et la cotation exacte ; pas de réduction globale des seuils.
# Les métadonnées et les prix Yahoo sont toujours revérifiés.
SCOPED_NAMES = {('FR001400AJ45', 'FP', 'ML', 'ML.PA'): ('Michelin',
                                         'MICHELIN (CGDE)',
                                         'Compagnie Générale des Établissements Michelin Société en commandite par actions'),
 ('US6541061031', 'US', 'NKE', 'NKE'): ('Nike', 'NIKE INC -CL B', 'NIKE, Inc.'),
 ('IT0003242622', 'IM', 'TRN', 'TRN.MI'): ('Terna', 'TERNA-RETE ELETTRICA NAZIONA', 'Terna S.p.A.'),
 ('PTEDP0AM0009', 'PL', 'EDP', 'EDP.LS'): ('EDP', 'EDP SA', 'EDP, S.A.'),
 ('SE0000108656', 'SS', 'ERICB', 'ERIC-B.ST'): ('Ericsson', 'ERICSSON LM-B SHS', 'Telefonaktiebolaget LM Ericsson (publ)'),
 ('NL0010273215', 'NA', 'ASML', 'ASML.AS'): ('ASML', 'ASML HOLDING NV', 'ASML Holding N.V.'),
 ('FR001400NLM4', 'FP', 'EMEIS', 'EMEIS.PA'): ('Orpea', 'EMEIS SA', 'emeis Société anonyme'),
 ('DK0010244508', 'DC', 'MAERSKB', 'MAERSK-B.CO'): ('Maersk', 'AP MOLLER-MAERSK A/S-B', 'A.P. Møller - Mærsk A/S'),
 ('DE0008430026', 'GY', 'MUV2', 'MUV2.DE'): ('Munich Re',
                                             'MUENCHENER RUECKVER AG-REG',
                                             'Münchener Rückversicherungs-Gesellschaft Aktiengesellschaft in München'),
 ('ES0167050915', 'SM', 'ACS', 'ACS.MC'): ('ACS', 'ACS ACTIVIDADES CONS Y SERV', 'ACS, Actividades de Construcción y Servicios, S.A.'),
 ('IT0003132476', 'IM', 'ENI', 'ENI.MI'): ('Eni', 'ENI SPA', 'Eni S.p.A.'),
 ('GB0007980591', 'LN', 'BP/', 'BP.L'): ('BP', 'BP PLC', 'BP p.l.c.'),
 ('IT0003153415', 'IM', 'SRG', 'SRG.MI'): ('Snam', 'SNAM SPA', 'Snam S.p.A.'),
 ('FR0000121014', 'FP', 'MC', 'MC.PA'): ('LVMH', 'LVMH MOET HENNESSY LOUIS VUI', 'LVMH Moët Hennessy - Louis Vuitton, Société Européenne'),
 ('DE0007037129', 'GY', 'RWE', 'RWE.DE'): ('RWE', 'RWE AG', 'RWE Aktiengesellschaft'),
 ('CZ0005112300', 'CP', 'CEZ', 'CEZ.PR'): ('CEZ', 'CEZ AS', 'CEZ, a. s.'),
 ('JP3876600002', 'JP', '1333', '1333.T'): ('Maruha Nichiro', 'UMIOS CORP', 'Umios Corporation'),
 ('NO0010208051', 'NO', 'YAR', 'YAR.OL'): ('Yara', 'YARA INTERNATIONAL ASA', 'Yara International ASA'),
 ('IT0001233417', 'IM', 'A2A', 'A2A.MI'): ('A2A', 'A2A SPA', 'A2A S.p.A.'),
 ('US3453708600', 'US', 'F', 'F'): ('Ford', 'FORD MOTOR CO', 'Ford Motor Company'),
 ('ES0177542018', 'SM', 'IAG', 'IAG.MC'): ('IAG', 'INTL CONSOLIDATED AIRLINE-DI', 'International Consolidated Airlines Group S.A.'),
 ('NL0011821202', 'NA', 'INGA', 'INGA.AS'): ('ING', 'ING GROEP NV', 'ING Groep N.V.'),
 ('AT0000743059', 'AV', 'OMV', 'OMV.VI'): ('OMV', 'OMV AG', 'OMV Aktiengesellschaft'),
 ('NL0009432491', 'NA', 'VPK', 'VPK.AS'): ('Royal Vopak', 'VOPAK', 'Koninklijke Vopak N.V.'),
 ('US09075V1026', 'US', 'BNTX', 'BNTX'): ('BioNTech', 'BIONTECH SE-ADR', 'BioNTech SE'),
 ('DE0007664039', 'GY', 'VOW3', 'VOW3.DE'): ('Volkswagen', 'VOLKSWAGEN AG-PREF', 'Volkswagen AG'),
 ('DE0006048432', 'GY', 'HEN3', 'HEN3.DE'): ('Henkel', 'HENKEL AG & CO KGAA VOR-PREF', 'Henkel AG & Co. KGaA'),
 ('CNE100000296', 'HK', '1211', '1211.HK'): ('BYD', 'BYD CO LTD-H', 'BYD Company Limited', 'BYD COMPANY LTD'),
 ('NL0015002J37', 'US', 'JBS', 'JBS'): ('JBS', 'JBS NV-A', 'JBS N.V.'),
 ('MHY8162K2046', 'US', 'SBLK', 'SBLK'): ('Star Bulk Carriers', 'STAR BULK CARRIERS CORP', 'Star Bulk Carriers Corp.', 'Star Bulk'),
 ('INE089A01031', 'IS', 'DRRD', 'DRREDDY.NS'): ('Dr Reddys Laboratories', "DR. REDDY'S LABORATORIES", "Dr. Reddy's Laboratories Limited"),
 ('CA87261Y1060', 'US', 'TMC', 'TMC'): ('The Metals Company', 'TMC THE METALS CO INC', 'TMC the metals company Inc.'),
 ('FO0000000179', 'NO', 'BAKKA', 'BAKKA.OL'): ('Bakkafrost', 'BAKKAFROST P/F', 'P/F Bakkafrost'),
 ('GB00BN49H029', 'NO', 'CDLR', 'CDLR.OL'): ('Cadeler', 'CADELER PLC', 'Cadeler plc')}
NAME_CHANGE_SOURCES = {'FR001400NLM4': 'https://live.euronext.com/fr/product/equities/FR001400NLM4-XPAR',
 'JP3876600002': 'https://www.umios.com/en/media/2025/news20250328.html'}
V13_ISINS = set(NEW_LISTINGS) | set(OBSOLETE_ISINS) | {k[0] for k in SCOPED_NAMES}
# Luka Koper : cotation officielle identifiée mais couverture Yahoo non établie.
NO_PROVIDER_CONFIRMED = {"SI0031101346": "Ljubljana, LKPG ; https://ljse.si/en/papir/310?isin=SI0031101346 ; couverture Yahoo non confirmée"}
V13_ISINS |= set(NO_PROVIDER_CONFIRMED)

TYPES = {"Common Stock", "REIT", "Preference", "ADR"}
LEGAL = set("SA SE AG NV PLC LTD LIMITED INC CORP CORPORATION CO COMPANY GROUP HOLDINGS HOLDING AB AKTIEBOLAGET PUBL ASA SPA OYJ REG REGISTERED SHS SHARES STOCK CLASS THE".split())
FIELDS = "Entreprise ISIN Pays Region Secteur StatutOpenFIGI ShareClassFIGI CompositeFIGI FIGI Ticker_OpenFIGI ExchangeCode_OpenFIGI Ticker_Yahoo Nom_OpenFIGI Nom_Yahoo Exchange ExchangeName MIC Currency SecurityType QuoteType ISIN_Fournisseur FirstPriceDate FirstPriceDateSource LastPriceDate AverageDailyVolume VolumeSessions VolumePeriod HistorySampleCount PrimaryListingConfirmed ValidationMethod Status ValidationComment ReadyForPriceCollection AlternativeTickers TestedTickers InputFingerprint CheckedAtUTC".split()


def clean(x):
    return "" if x is None or pd.isna(x) else str(x).strip()


def truth(x):
    return clean(x).lower() in {"true", "1", "yes", "oui"}


def tokens(x):
    s = unicodedata.normalize("NFKD", clean(x)).upper().replace("Ø", "O")
    s = re.sub(r"\bOERSTED\b", "ORSTED", s)
    s = re.sub(r"\bRENOVA\b", "RENOVABLES", s)
    s = re.sub(r"\bCORPORACION\b", "CORP", s)
    s = "".join(c for c in s if not unicodedata.combining(c))
    s = re.sub(r"\bA/S\b", " ", s)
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



def scoped_match(isin, c, a, b):
    key = (isin, c["exchCode"], c["ticker"], c["symbol"])
    def key_name(name):
        return " ".join(unicodedata.normalize("NFKC", clean(name)).casefold().split())
    names = {key_name(n) for n in SCOPED_NAMES.get(key, ()) if clean(n)}
    return bool(key_name(a) and key_name(a) in names and key_name(b) in names)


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
        documented = DOCUMENTED_LISTINGS.get(row["isin"])
        verified = bool(documented and (code, r["ticker"], r["securityType"]) == documented[:3])
        symbol = documented[3] if verified else SYMBOL_FORMAT_FIXES.get(
            (row["isin"], code, r["ticker"], r["securityType"]), ticker_symbol(r["ticker"], suffix))
        if not symbol:
            continue
        # Le pays est seulement un indice de préférence. Pas de preuve de primaire.
        home = clean(row["pays"]) == market_country
        score = issuer_score(row["entreprise"], r["name"])
        if scoped_match(row["isin"], {**r, "symbol": symbol}, row["entreprise"], r["name"]):
            score = 1.0
        # Priorité aux FIGI de place explicite lorsque disponibles, à nom égal.
        rank = (int(verified), int(home), score, int(code in {"GY", "CT", "CV"}), int(truth(r.get("figi_composite"))))
        item = {**r, "symbol": symbol, "home": home, "name_score": score,
                "rank": rank, "documented_source": documented[4] if verified else "", "expected_exchanges": exchanges.split(), "expected_currencies": currencies.split()}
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
    # La v1.2 ne change que des symboles explicitement ciblés. Les autres
    # validations v1.1 restent réutilisables si leurs entrées/seuils sont inchangés.
    impacted = any((row["isin"], r["exchCode"], r["ticker"], r["securityType"]) in SYMBOL_FORMAT_FIXES
                   for r in group.to_dict("records"))
    fingerprint_version = "1.3" if row["isin"] in V13_ISINS else ("1.2" if impacted else "1.1")
    content = [fingerprint_version, row, group.sort_values(list(group.columns)).to_dict("records"),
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


def history_kwargs(yf):
    # Nouveau yfinance : config.debug.hide_exceptions ; ancienne version : raise_errors.
    try:
        yf.config.debug.hide_exceptions = False
        return {}
    except AttributeError:
        return {"raise_errors": True}


def inspect_yahoo(yf, c, row, args):
    """Historique récent + dates historiques indicatives, jamais sauvegardés ici."""
    t = yf.Ticker(c["symbol"])
    try:
        recent = t.history(period="3mo", interval="1d", auto_adjust=False, actions=False, timeout=20, **history_kwargs(yf))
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
    alias_of = scoped_match(row["isin"], c, c["name"], data["Nom_Yahoo"])
    alias_input = scoped_match(row["isin"], c, row["entreprise"], data["Nom_Yahoo"])
    if c["name_score"] < .8 or (name_score(c["name"], data["Nom_Yahoo"]) < .78 and not alias_of) or (issuer_score(row["entreprise"], data["Nom_Yahoo"]) < .78 and not alias_input):
        return {"status": "IDENTITE_A_VERIFIER", "reason": "Noms initiaux / OpenFIGI / Yahoo insuffisamment concordants", "data": data}
    # Yahoo EQUITY ne distingue pas toujours ADR, préférentielles et REIT.
    # Sans ISIN fournisseur explicite, ces types restent soumis à contrôle humain.
    if c["securityType"] != "Common Stock" and not provider_isin and not c.get("documented_source"):
        return {"status": "IDENTITE_A_VERIFIER", "reason": "Classe spéciale : confirmer exactement l'ADR, la préférentielle ou le REIT", "data": data}
    age = (datetime.now(timezone.utc).date() - last).days
    if len(recent) < args.min_sessions or age > args.max_stale_days or age < -1 or not len(volume) or volume.mean() <= 0:
        return {"status": "DONNEES_INSUFFISANTES", "reason": f"Historique récent ou volume insuffisant (séances={len(recent)}, âge={age} j)", "data": data}
    # Échantillon mensuel max : test de profondeur sans télécharger tous les prix journaliers.
    try:
        hist = t.history(period="max", interval="1mo", auto_adjust=False, actions=False, timeout=25, **history_kwargs(yf))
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
    if alias_of or alias_input:
        data["ValidationMethod"] += " ; variantes exactes de nom, limitées à l'ISIN et à la cotation"
        if row["isin"] in NAME_CHANGE_SOURCES:
            data["ValidationMethod"] += " ; changement de nom : " + NAME_CHANGE_SOURCES[row["isin"]]
    if c.get("documented_source"):
        data["ValidationMethod"] += " ; rapprochement ISIN/cotation documenté : " + c["documented_source"]
    return {"status": "VALIDE", "reason": "Concordance opérationnelle ; primaire non certifiée", "data": data}


def validate(row, group, out, args, yf):
    if row["isin"] in OBSOLETE_ISINS:
        new_isin, effective, source = OBSOLETE_ISINS[row["isin"]]
        return finish(out, "IDENTITE_A_VERIFIER", f"ISIN obsolète ; remplacer dans Excel par {new_isin} (depuis {effective}), puis relancer verification_isin.py ; {source}")
    if row["isin"] in NO_PROVIDER_CONFIRMED:
        return finish(out, "IDENTITE_A_VERIFIER", NO_PROVIDER_CONFIRMED[row["isin"]])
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
    documented = [c for c in candidates if c.get("documented_source")]
    if row["isin"] in DOCUMENTED_LISTINGS and not documented:
        return finish(out, "IDENTITE_A_VERIFIER", "Rapprochement documenté absent des candidats OpenFIGI : contrôle nécessaire")
    pool = documented or home or candidates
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
        if not home and not out["ISIN_Fournisseur"] and not c.get("documented_source"):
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
