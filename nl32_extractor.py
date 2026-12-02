import argparse
import copy
import csv
import glob
import hashlib
import io
import json
import logging
import math
import os
import re
import shutil
import zipfile
from collections import defaultdict
from datetime import datetime
from pathlib import Path
 
import openpyxl
try:
    import pdfplumber
except Exception:
    pdfplumber = None

try:
    from PyPDF2 import PdfReader
except Exception:
    PdfReader = None
 
try:
    import yaml
except Exception:
    yaml = None
 
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
 
# ── developer-testing path constants ──────────────────────────────────────────
PDF_INPUT_FOLDER        = r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs\_NL_SORTED_ALL\NL-32\2025-2026_Q3"
AUTO_SAVE_OUTPUT_FOLDER = r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent\outputs"
 
NL_CODE = "NL32"
 
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)-7s  %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)
 
 
# ── Company Registry (aligned with NL-17 — single source of truth) ────────────
COMPANY_MAP = {
    # key → (display_name, company_code, sector, industry_competitors, gi_type)
    "bajaj":           ("BGIL",            "00-BGIL",            "Private Sector Insurers", "BGIL",                  "GI Company"),
    "bgil":            ("BGIL",            "00-BGIL",            "Private Sector Insurers", "BGIL",                  "GI Company"),
    "icici":           ("ICICILombard",    "01-ICICILombard",    "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "lombard":         ("ICICILombard",    "01-ICICILombard",    "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "icicilombard":    ("ICICILombard",    "01-ICICILombard",    "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "tata":            ("TATAAIG",         "02-TATAAIG",         "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "tataaig":         ("TATAAIG",         "02-TATAAIG",         "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "hdfc":            ("HDFCERGO",        "03-HDFCERGO",        "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "hdfcergo":        ("HDFCERGO",        "03-HDFCERGO",        "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "digit":           ("GODIGIT",         "04-GODIGIT",         "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "godigit":         ("GODIGIT",         "04-GODIGIT",         "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "sbi":             ("SBI",             "05-SBI",             "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "sbigeneral":      ("SBI",             "05-SBI",             "Private Sector Insurers", "Top 5 Private Players", "GI Company"),
    "star":            ("STAR",            "06-STAR",            "SAHI",                    "Others",                "Others"),
    "starhealth":      ("STAR",            "06-STAR",            "SAHI",                    "Others",                "Others"),
    "generali":        ("GeneraliCentral", "07-GeneraliCentral", "Private Sector Insurers", "Others",                "GI Company"),
    "generalicentral": ("GeneraliCentral", "07-GeneraliCentral", "Private Sector Insurers", "Others",                "GI Company"),
    "newindia":        ("NEWINDIA",        "08-NEWINDIA",        "Public Sector Insurers",  "Others",                "GI Company"),
    "oriental":        ("ORIENTAL",        "09-ORIENTAL",        "Public Sector Insurers",  "Others",                "GI Company"),
    "indusind":        ("INDUSIND",        "10-INDUSIND",        "Private Sector Insurers", "Others",                "GI Company"),
    "nic":             ("NIC",             "11-NIC",             "Public Sector Insurers",  "Others",                "GI Company"),
    "national":        ("NIC",             "11-NIC",             "Public Sector Insurers",  "Others",                "GI Company"),
    "unitedindia":     ("UNITEDINDIA",     "12-UNITEDINDIA",     "Public Sector Insurers",  "Others",                "GI Company"),
    "care":            ("CARE_HEALTH",     "13-CARE_HEALTH",     "SAHI",                    "Others",                "Others"),
    "carehealth":      ("CARE_HEALTH",     "13-CARE_HEALTH",     "SAHI",                    "Others",                "Others"),
    "chola":           ("CHOLA_MS",        "14-CHOLA_MS",        "Private Sector Insurers", "Others",                "GI Company"),
    "cholams":         ("CHOLA_MS",        "14-CHOLA_MS",        "Private Sector Insurers", "Others",                "GI Company"),
    "nivabupa":        ("NIVABUPA",        "15-NIVABUPA",        "SAHI",                    "Others",                "Others"),
    "iffco":           ("IFFCOTokio",      "16-IFFCOTokio",      "Private Sector Insurers", "Others",                "GI Company"),
    "iffcotokio":      ("IFFCOTokio",      "16-IFFCOTokio",      "Private Sector Insurers", "Others",                "GI Company"),
    "aditya":          ("ADITYA_BIRLA",    "17-ADITYA_BIRLA",    "SAHI",                    "Others",                "Others"),
    "adityabirla":     ("ADITYA_BIRLA",    "17-ADITYA_BIRLA",    "SAHI",                    "Others",                "Others"),
    "universal":       ("UNIVERSAL_SOMPO", "18-UNIVERSAL_SOMPO", "Private Sector Insurers", "Others",                "GI Company"),
    "universalsompo":  ("UNIVERSAL_SOMPO", "18-UNIVERSAL_SOMPO", "Private Sector Insurers", "Others",                "GI Company"),
    "royal":           ("ROYAL_SUNDARAM",  "19-ROYAL_SUNDARAM",  "Private Sector Insurers", "Others",                "GI Company"),
    "royalsundaram":   ("ROYAL_SUNDARAM",  "19-ROYAL_SUNDARAM",  "Private Sector Insurers", "Others",                "GI Company"),
    "magma":           ("MAGMA_HDI",       "20-MAGMA_HDI",       "Private Sector Insurers", "Others",                "GI Company"),
    "magmahdi":        ("MAGMA_HDI",       "20-MAGMA_HDI",       "Private Sector Insurers", "Others",                "GI Company"),
    "liberty":         ("LIBERTY",         "21-LIBERTY",         "Private Sector Insurers", "Others",                "GI Company"),
    "manipal":         ("MANIPAL_CIGNA",   "22-MANIPAL_CIGNA",   "SAHI",                    "Others",                "Others"),
    "manipalcigna":    ("MANIPAL_CIGNA",   "22-MANIPAL_CIGNA",   "SAHI",                    "Others",                "Others"),
    "kotak":           ("KOTAK",           "23-KOTAK",           "Private Sector Insurers", "Others",                "GI Company"),
    "zuno":            ("ZUNO",            "24-ZUNO",            "Private Sector Insurers", "Others",                "GI Company"),
    "raheja":          ("RAHEJA_QBE",      "25-RAHEJA_QBE",      "Private Sector Insurers", "Others",                "GI Company"),
    "rahejaqbe":       ("RAHEJA_QBE",      "25-RAHEJA_QBE",      "Private Sector Insurers", "Others",                "GI Company"),
    "aic":             ("AICOF",           "26-AICOF",           "Specialized Insurers",    "Others",                "Others"),
    "aicof":           ("AICOF",           "26-AICOF",           "Specialized Insurers",    "Others",                "Others"),
    "kshema":          ("KSHEMA",          "27-KSHEMA",          "Private Sector Insurers", "Others",                "GI Company"),
    "shriram":         ("SHRIRAM",         "28-SHRIRAM",         "Private Sector Insurers", "Others",                "GI Company"),
    "acko":            ("ACKO",            "29-ACKO",            "Private Sector Insurers", "Others",                "GI Company"),
    "ecgc":            ("ECGC",            "30-ECGC",            "Specialized Insurers",    "Others",                "Others"),
    "future":          ("FUTURE_GENERALI", "31-FUTURE_GENERALI", "Private Sector Insurers", "Others",                "GI Company"),
    "futuregenerali":  ("FUTURE_GENERALI", "31-FUTURE_GENERALI", "Private Sector Insurers", "Others",                "GI Company"),
    "reliance":        ("RELIANCE",        "32-RELIANCE",        "Private Sector Insurers", "Others",                "GI Company"),
    "navi":            ("NAVI",            "31-NAVI",            "Private Sector Insurers", "Others",                "GI Company"),
    "galaxy":          ("GALAXY_HEALTH",   "32-GALAXY_HEALTH",   "SAHI",                    "Others",                "Others"),
    "galaxyhealth":    ("GALAXY_HEALTH",   "32-GALAXY_HEALTH",   "SAHI",                    "Others",                "Others"),
    "narayana":        ("NARAYANA_HEALTH", "33-NARAYANA_HEALTH", "SAHI",                    "Others",                "Others"),
    "narayanahealth":  ("NARAYANA_HEALTH", "33-NARAYANA_HEALTH", "SAHI",                    "Others",                "Others"),
}
 
PDF_TEXT_KEYWORDS = {
    "bajaj allianz":           "bajaj",
    "bajaj":                   "bajaj",
    "icici lombard":           "icicilombard",
    "tata aig":                "tataaig",
    "hdfc ergo":               "hdfcergo",
    "go digit":                "godigit",
    "go-digit":                "godigit",
    "sbi general":             "sbi",
    "star health":             "star",
    "future generali":         "futuregenerali",   # FIX: was wrongly → generalicentral
    "generali":                "generalicentral",
    "new india":               "newindia",
    "new india assurance":     "newindia",
    "new india assurance co":  "newindia",
    "oriental insurance":      "oriental",
    "oriental insurance co":   "oriental",
    "oriental insurance co.":  "oriental",
    "indusind":                "indusind",
    "national insurance":      "nic",
    "national insurance co":   "nic",
    "national insurance co.":  "nic",
    "united india":            "unitedindia",
    "care health":             "carehealth",
    "chola ms":                "cholams",
    "cholamandalam":           "cholams",
    "niva bupa":               "nivabupa",
    "iffco tokio":             "iffcotokio",
    "aditya birla":            "adityabirla",
    "universal sompo":         "universalsompo",
    "royal sundaram":          "royalsundaram",
    "magma hdi":               "magmahdi",
    "liberty videocon":        "liberty",
    "manipal cigna":           "manipalcigna",
    "kotak mahindra":          "kotak",
    "zuno":                    "zuno",
    "raheja qbe":              "rahejaqbe",
    "agriculture insurance":   "aic",
    "agricultural insurance":  "aic",
    "kshema":                  "kshema",
    "shriram":                 "shriram",
    "acko":                    "acko",
    "ecgc":                    "ecgc",
    "reliance":                "reliance",
    "navi general":            "navi",
    "navi general insurance":  "navi",
    "navi general ins":         "navi",
    "galaxy health":           "galaxyhealth",
    "narayana health":         "narayanahealth",
    "sammaan":                 "unitedindia",
}
 
_COMPANY_KEY_ALIASES = {
    "bajaj allianz":  "bajaj",
    "new india":      "newindia",
    "tata aig":       "tataaig",
    "go digit":       "godigit",
    "hdfc ergo":      "hdfcergo",
    "united india":   "unitedindia",
    "star health":    "star",
    "future generali":"futuregenerali",
    "royal sundaram": "royalsundaram",
    "care health":    "carehealth",
    "niva bupa":      "nivabupa",
    "iffco tokio":    "iffcotokio",
    "aditya birla":   "adityabirla",
    "universal sompo":"universalsompo",
    "magma hdi":      "magmahdi",
    "manipal cigna":  "manipalcigna",
    "kotak mahindra": "kotak",
    "raheja qbe":     "rahejaqbe",
    "galaxy health":  "galaxyhealth",
    "narayana health":"narayanahealth",
    "icici lombard":  "icicilombard",
    "sbi general":    "sbi",
    "chola ms":       "cholams",
    "new india assurance": "newindia",
    "oriental insurance":  "oriental",
    "national insurance":  "nic",
    "navi general":         "navi",
}
 
 
def _canonical_company_key(key):
    if not key:
        return None
    k = str(key).strip().lower()
    k = re.sub(r"[^a-z0-9]", "", k)
    # Reverse-alias: strip spaces for alias lookup
    for alias, canonical in _COMPANY_KEY_ALIASES.items():
        if re.sub(r"[^a-z0-9]", "", alias) == k:
            return canonical
    return k if k in COMPANY_MAP else k
 
 
# ── Company Detection — 3-tier cascade ────────────────────────────────────────
 
def _normalise_key(text: str) -> str:
    return re.sub(r"[^a-z0-9]", "", (text or "").lower())
 
 
def detect_company_from_filename(filename: str):
    base = _normalise_key(os.path.splitext(os.path.basename(filename))[0])
    for alias, canonical in _COMPANY_KEY_ALIASES.items():
        if _normalise_key(alias) in base:
            return canonical
    for k in sorted(COMPANY_MAP.keys(), key=len, reverse=True):
        if _normalise_key(k) in base:
            return k
    return None
 
 
def detect_company_from_path_text(file_path: str):
    text = _normalise_key(str(file_path))
    for alias, canonical in _COMPANY_KEY_ALIASES.items():
        if _normalise_key(alias) in text:
            return canonical
    for k in sorted(COMPANY_MAP.keys(), key=len, reverse=True):
        if _normalise_key(k) in text:
            return k
    return None
 
 
def detect_company_from_pdf_text(pdf_bytes: bytes):
    try:
        if pdfplumber:
            with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
                text = " ".join(
                    (p.extract_text() or "") for p in pdf.pages[:3]
                ).lower()
        elif PdfReader:
            reader = PdfReader(io.BytesIO(pdf_bytes))
            text = " ".join(
                (p.extract_text() or "") for p in reader.pages[:3]
            ).lower()
        else:
            return None
        for kw in sorted(PDF_TEXT_KEYWORDS.keys(), key=len, reverse=True):
            if kw in text:
                return PDF_TEXT_KEYWORDS[kw]
    except Exception:
        pass
    return None
 
 
def detect_company(file_path: str, pdf_bytes: bytes):
    return (
        detect_company_from_filename(file_path)
        or detect_company_from_path_text(file_path)
        or detect_company_from_pdf_text(pdf_bytes)
    )
 
 
def get_company_meta(company_key: str) -> dict:
    ck = _canonical_company_key(company_key or "")
    if ck and ck in COMPANY_MAP:
        name, code, sector, industry, gi_type = COMPANY_MAP[ck]
        return dict(name=name, code=code, sector=sector,
                    industry=industry, gi_type=gi_type)
    return dict(name="UNKNOWN", code="??-UNKNOWN",
                sector="Unknown", industry="Unknown", gi_type="Unknown")
 
 
# ── Schema Constants (NL-32 specific) ─────────────────────────────────────────
 
# 11 fixed meta columns — note Quarter_Info added (aligned with NL-17)
META_HEADERS = [
    "CHANNELS", "Company_Name", "Company", "NL", "Quarter", "Quarter_Info",
    "Year", "Year_Info", "Sector", "Industry Competitors", "GI Company",
]
NUM_META = len(META_HEADERS)   # 11
 
# 9 CHANNEL field-type rows — ordered as they appear in the NL-32 PDF
CHANNELS = [
    "Name of the Security",
    "COI",
    "AMOUNT",
    "DATE OF PURCHASE",
    "RATING AGENCY",
    "ORIGINAL GRADE",
    "CURRENT",
    "DATE OF DOWNGRADE",
    "REMARKS",
]
 
# Keys used inside each instrument dict
INST_KEYS = [
    "instrument_name", "coi", "amount",
    "date_of_purchase", "rating_agency", "original_grade",
    "current_grade", "downgrade_date", "remarks",
]
 
# Mapping CHANNEL label → instrument dict key
CHANNEL_TO_KEY = {ch: ik for ch, ik in zip(CHANNELS, INST_KEYS)}
 
# Section detection keywords
SECTION_DURING_KW = [
    "during the quarter", "during quarter", "for the quarter", "for the period",
    "during the period", "quarter ended", "section a", "a.",
    "aduring the quarter", "a during the quarter",
]
SECTION_AS_ON_KW  = [
    "as on date", "as on", "as at", "as at end", "as at the end",
    "as at end of the quarter", "section b", "b.", "cumulative",
    "bas on date", "b as on date",
]
 
 
# ── Number & String Utilities ──────────────────────────────────────────────────
 
def _normalise(text) -> str:
    if text is None:
        return ""
    return re.sub(r"\s+", " ", str(text).lower().strip())
 
 
def clean_number(val):
    if val is None:
        return None
    s = re.sub(r"[₹$€,\s]", "", str(val).strip())
    s = re.sub(r"%$", "", s)
    if re.match(r"^\([\d.]+\)$", s):
        s = "-" + s[1:-1]
    try:
        return float(s)
    except ValueError:
        return None
 
 
def _is_blank_cell(cell) -> bool:
    return cell is None or str(cell).strip() in ("", "-", "--", "nil", "n/a")
 
 
def _match_any(text: str, phrases) -> bool:
    t = _normalise(text)
    return any(p in t for p in phrases)
 
 
def _is_noise_row(row) -> bool:
    """True if the row is a header, blank, or all-dash row."""
    vals = [str(c).strip() for c in (row or []) if c is not None]
    if not vals:
        return True
    joined = " ".join(vals).lower()
    return (
        all(v in ("", "-", "--") for v in vals)
        or any(k in joined for k in (
            "instrument name", "no.", "sr.", "name of security",
            "rating agency", "periodicity", "note", "rs. in",
        ))
    )


def _is_nil_row(row) -> bool:
    joined = " ".join(str(c or "").strip().lower() for c in row)
    return any(k in joined for k in (
        "nil", "n i l", "no downgraded", "no downgrade",
        "no downgraded investments", "no downgraded investment",
    ))
 
 
# ── Date & Period Utilities ───────────────────────────────────────────────────
 
_QUARTER_END_META = {
    "Q1": ("June",      30,  6),
    "Q2": ("September", 30,  9),
    "Q3": ("December",  31, 12),
    "Q4": ("March",     31,  3),
}
 
 
def infer_period_from_input_folder(folder_path: str):
    quarter, year_base = None, None
    m = re.search(r"(\d{4})[_\-](\d{4})", folder_path)
    if m:
        year_base = int(m.group(1))
    q_m = re.search(r"[Qq]([1-4])", folder_path)
    if q_m:
        quarter = f"Q{q_m.group(1)}"
    return quarter, year_base
 
 
def _build_quarter_info_string(quarter: str, year_base: int) -> str:
    """Build 'As at 31 December 2025' style string matching NL-17 Quarter_Info."""
    q = str(quarter or "Q3").upper()
    y = int(year_base or datetime.now().year)
    month_name, day, month_num = _QUARTER_END_META.get(q, ("December", 31, 12))
    # year_base is first year of FY (e.g. 2025 for FY 2025-2026)
    cal_year = y + 1 if q == "Q4" else y
    return f"As at {day} {month_name} {cal_year}"
 
 
def _resolve_period(quarter, year, year_info, input_folder):
    if not quarter or not year:
        q_f, y_f = infer_period_from_input_folder(input_folder or "")
        quarter = quarter or q_f or "Q3"
        year    = year    or y_f or datetime.now().year
    year_info = year_info or "Current Year"
    return str(quarter), int(year), year_info
 
 
# ── Data Container ────────────────────────────────────────────────────────────
 
def _empty_nl32_data():
    return {
        "meta":           {},
        "during_quarter": [],   # list of instrument dicts
        "as_on_date":     [],   # list of instrument dicts
        "raw": {
            "during_quarter": [],
            "as_on_date":     [],
        },
    }
 
 
def _empty_instrument():
    return {k: None for k in INST_KEYS}
 
 
# ── PDF Extraction Engine ─────────────────────────────────────────────────────
 
_TABLE_SETTINGS_LIST = [
    {"vertical_strategy": "lines",    "horizontal_strategy": "lines"},
    {"vertical_strategy": "text",     "horizontal_strategy": "lines"},
    {"vertical_strategy": "explicit", "horizontal_strategy": "text", "snap_tolerance": 4},
]
 
_NL32_KEYWORDS = [
    "downgrad", "instrument", "coi", "rating", "original grade",
    "during the quarter", "as on date", "nil",
]
 
 
def _collect_tables(pdf_bytes: bytes):
    """Multi-strategy table extraction; returns list of (page_idx, table)."""
    results = []
    if not pdfplumber:
        return results
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            for pi, page in enumerate(pdf.pages):
                best_tables, best_count = [], 0
                for settings in _TABLE_SETTINGS_LIST:
                    try:
                        tables = page.extract_tables(settings) or []
                        relevant = [
                            t for t in tables
                            if t and any(
                                any(_match_any(cell, _NL32_KEYWORDS)
                                    for cell in row if cell)
                                for row in t[:5]
                            )
                        ]
                        if len(relevant) > best_count:
                            best_tables, best_count = relevant, len(relevant)
                    except Exception:
                        pass
                if not best_tables and tables:
                    tables = [t for t in tables if t]
                    if tables:
                        tables.sort(key=lambda t: len(t), reverse=True)
                        best_tables = [tables[0]]
                for t in best_tables:
                    results.append((pi, t))
    except Exception as e:
        log.warning("_collect_tables error: %s", e)
    return results
 
 
def _extract_text_lines(pdf_bytes: bytes):
    """Fallback plain-text extraction — page by page."""
    pages = []
    try:
        if pdfplumber:
            with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
                for page in pdf.pages:
                    lines = (page.extract_text() or "").splitlines()
                    pages.append(lines)
        elif PdfReader:
            reader = PdfReader(io.BytesIO(pdf_bytes))
            for page in reader.pages:
                text = page.extract_text() or ""
                pages.append(text.splitlines())
    except Exception:
        pass
    return pages
 
 
# ── Section detection ─────────────────────────────────────────────────────────
 
def _is_section_during(text: str) -> bool:
    t = _normalise(text)
    if t.startswith("aduring"):
        t = t[1:]
    t = re.sub(r"^(a|b)[\.)]?\s+", "", t)
    return _match_any(t, SECTION_DURING_KW)
 
 
def _is_section_as_on(text: str) -> bool:
    t = _normalise(text)
    if t.startswith("bas on"):
        t = t[1:]
    t = re.sub(r"^(a|b)[\.)]?\s+", "", t)
    return _match_any(t, SECTION_AS_ON_KW)
 
 
def _detect_section_from_row(row) -> str:
    """Return 'during' | 'as_on' | None based on row content."""
    joined = " ".join(str(c or "").lower() for c in row)
    if _is_section_during(joined):
        return "during"
    if _is_section_as_on(joined):
        return "as_on"
    return None
 
 
# ── Column mapping ────────────────────────────────────────────────────────────
 
def _find_col_map(header_row):
    """Return a dict mapping instrument-field key → column index in the table."""
    name_kw    = ["instrument", "security", "name", "isin", "description"]
    coi_kw     = ["coi", "category"]
    amount_kw  = ["amount", "amt", "value", "rs.", "inr"]
    dop_kw     = ["date of purchase", "date of\npurchase", "purchase", "date of\nacquisition", "acquisition"]
    agency_kw  = ["rating agency", "agency", "credit rating"]
    orig_kw    = ["original grade", "original\ngrade", "original", "original rating"]
    curr_kw    = ["current grade", "current\ngrade", "current", "current rating"]
    ddown_kw   = ["downgrade date", "downgrade\ndate", "downgrade", "date of downgrade"]
    remarks_kw = ["remarks", "remark"]
 
    col_map = {}
    for ci, cell in enumerate(header_row or []):
        t = _normalise(cell)
        if not t:
            continue
        if any(k in t for k in name_kw) and "instrument_name" not in col_map:
            col_map["instrument_name"] = ci
        elif any(k in t for k in coi_kw) and "coi" not in col_map:
            col_map["coi"] = ci
        elif any(k in t for k in amount_kw) and "amount" not in col_map:
            col_map["amount"] = ci
        elif any(k in t for k in dop_kw) and "date_of_purchase" not in col_map:
            col_map["date_of_purchase"] = ci
        elif any(k in t for k in agency_kw) and "rating_agency" not in col_map:
            col_map["rating_agency"] = ci
        elif any(k in t for k in orig_kw) and "original_grade" not in col_map:
            col_map["original_grade"] = ci
        elif any(k in t for k in curr_kw) and "current_grade" not in col_map:
            col_map["current_grade"] = ci
        elif any(k in t for k in ddown_kw) and "downgrade_date" not in col_map:
            col_map["downgrade_date"] = ci
        elif any(k in t for k in remarks_kw) and "remarks" not in col_map:
            col_map["remarks"] = ci
    return col_map
 
 
def _row_to_instrument(row, col_map) -> dict:
    """Convert a table data-row to an instrument dict using col_map."""
    inst = _empty_instrument()
    populated = 0
    for key, ci in col_map.items():
        if ci < len(row):
            val = row[ci]
            if not _is_blank_cell(val):
                inst[key] = str(val).strip()
                populated += 1
    if populated < 2:
        return None
    if inst["amount"]:
        num = clean_number(inst["amount"])
        if num is not None:
            inst["amount"] = num
    return inst
 
 
# ── Text-line fallback parser ─────────────────────────────────────────────────
 
def _extract_from_text_lines(pages, data):
    """
    Text-line fallback: parses rows manually when table extraction yields nothing.
    Looks for section headers then numbered instrument lines.
    """
    section = None
    date_pat = r"(\d{2}[-/][A-Za-z]{3}[-/]\d{2,4}|\d{2}[-/]\d{2}[-/]\d{2,4})"
    inst_pat = re.compile(
        r"^\s*(\d+)\s+"           # row number
        r"(.+?)\s{2,}"            # instrument name (multi-space separated)
        r"([A-Z]{3,5})\s+"        # COI
        r"([\d,]+\.?\d*)\s+"      # amount
        + date_pat,                # date
        re.IGNORECASE,
    )

    amount_re = re.compile(r"(\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+\.\d+)")
    date_re = re.compile(date_pat, re.IGNORECASE)
    coi_re = re.compile(r"^(?=.*[A-Z])[A-Z0-9]{2,6}$")
    rating_re = re.compile(r"^[A-Z&]{3,}$")
    grade_re = re.compile(r"^[A-Z0-9+\-]{1,5}$")

    def _parse_inline_row(line_text: str):
        raw = str(line_text or "").replace("\u00a0", " ")
        raw = " ".join(raw.split())
        if not raw:
            return None
        raw = re.sub(r"^\d+\s+", "", raw)
        raw = re.sub(r"([A-Z])(?=\d{2}-[A-Za-z]{3}-\d{2,4})", r"\1 ", raw)

        amount = None
        amount_span = None
        dop = None
        for m in amount_re.finditer(raw):
            if raw[m.end():m.end() + 1] == "%":
                continue
            right = raw[m.end():].strip()
            m_dop = date_re.search(right)
            if m_dop and m_dop.start() <= 40:
                amount = m.group(1)
                amount_span = (m.start(), m.end())
                dop = m_dop.group(0)
                break
        if not amount:
            return None

        left = raw[:amount_span[0]].strip()
        right = raw[amount_span[1]:].strip()
        m_dop = date_re.search(right)
        if not m_dop:
            return None

        left_tokens = [t for t in left.split() if t != "-"]
        if not left_tokens:
            return None
        coi_idx = None
        for i in range(len(left_tokens) - 1, -1, -1):
            if coi_re.match(left_tokens[i].upper()):
                coi_idx = i
                break
        if coi_idx is None:
            return None

        name = " ".join(left_tokens[:coi_idx]).strip()
        coi = left_tokens[coi_idx]
        if not name:
            return None

        right_after_dop = right[m_dop.end():].strip()
        rating_agency = None
        original_grade = None
        current_grade = None
        downgrade_date = None

        m_down = date_re.search(right_after_dop)
        pre = right_after_dop
        if m_down:
            pre = right_after_dop[:m_down.start()].strip()
            downgrade_date = m_down.group(0)

        pre_tokens = pre.split()
        for i, tok in enumerate(pre_tokens):
            if rating_re.match(tok.upper()):
                rating_agency = tok
                pre_tokens = pre_tokens[i + 1:]
                break

        grade_tokens = [t for t in pre_tokens if grade_re.match(t.upper())]
        if grade_tokens:
            original_grade = grade_tokens[0]
            if len(grade_tokens) > 1:
                current_grade = grade_tokens[1]

        inst = _empty_instrument()
        inst["instrument_name"] = name
        inst["coi"] = coi
        inst["amount"] = clean_number(amount)
        inst["date_of_purchase"] = dop
        inst["rating_agency"] = rating_agency
        inst["original_grade"] = original_grade
        inst["current_grade"] = current_grade
        inst["downgrade_date"] = downgrade_date
        return inst
    for lines in pages:
        for line in lines:
            t = _normalise(line)
            if _is_section_during(t):
                section = "during"
                continue
            if _is_section_as_on(t):
                section = "as_on"
                continue
            if _match_any(t, ["nil", "no downgraded", "no downgrade"]):
                continue
            if section is None:
                continue
            m = inst_pat.match(line)
            if m:
                inst = _empty_instrument()
                inst["instrument_name"] = m.group(2).strip()
                inst["coi"]             = m.group(3).strip()
                inst["amount"]          = clean_number(m.group(4))
                inst["date_of_purchase"] = m.group(5).strip()
                tail = line[m.end():].strip()
                parts = re.split(r"\s{2,}", tail)
                if len(parts) >= 1: inst["rating_agency"]  = parts[0]
                if len(parts) >= 2: inst["original_grade"] = parts[1]
                if len(parts) >= 3: inst["current_grade"]  = parts[2]
                if len(parts) >= 4: inst["downgrade_date"] = parts[3]
                if len(parts) >= 5: inst["remarks"]        = parts[4]
                target = data["during_quarter"] if section == "during" else data["as_on_date"]
                target.append(inst)
                continue

            inst_inline = _parse_inline_row(line)
            if inst_inline:
                target = data["during_quarter"] if section == "during" else data["as_on_date"]
                target.append(inst_inline)
                continue

            # Continuation line for instrument name split across rows
            if section is not None:
                tail = str(line or "").strip()
                if tail and not re.search(r"\d", tail):
                    target = data["during_quarter"] if section == "during" else data["as_on_date"]
                    if target:
                        last = target[-1]
                        if last.get("instrument_name"):
                            last["instrument_name"] = f"{last['instrument_name']} {tail}".strip()
 
 
# ── Main extraction orchestrator ──────────────────────────────────────────────
 
def extract_nl32_from_pdf(pdf_bytes: bytes, company_key: str = None) -> dict:
    """
    Main extraction function. Returns an _empty_nl32_data() dict populated
    with instrument lists for 'during_quarter' and 'as_on_date'.
    """
    data = _empty_nl32_data()
    tables_with_page = _collect_tables(pdf_bytes)
    pages_text       = _extract_text_lines(pdf_bytes)
 
    # Extract metadata (insurer name, statement date)
    first_lines = pages_text[0] if pages_text else []
    for line in first_lines[:12]:
        t = _normalise(line)
        if "statement as on" in t or "as on:" in t or "as at" in t:
            data["meta"]["statement_date"] = line.strip()
        if "registration number" in t:
            m = re.search(r"registration\s+number\s*[:\-]?\s*(\d+)", t)
            if m:
                data["meta"]["registration_number"] = m.group(1)
        if "name of the insurer" in t:
            data["meta"]["insurer_name"] = re.sub(
                r"name of the insurer\s*[:\-]?\s*", "", t, flags=re.I
            ).strip()
 
    # Pass 1: table-based extraction
    current_section = None
    col_map = {}
 
    for _pi, table in tables_with_page:
        for row_idx, row in enumerate(table):
            if row is None or all(_is_blank_cell(c) for c in row):
                continue

            if _is_nil_row(row):
                continue
 
            sec = _detect_section_from_row(row)
            if sec is not None:
                current_section = sec
                continue
 
            if any(_match_any(cell, ["instrument", "security name", "name of"]) for cell in row if cell):
                new_map = _find_col_map(row)
                if len(new_map) < 3 and row_idx + 1 < len(table):
                    next_row = table[row_idx + 1]
                    if next_row:
                        merged_row = [
                            f"{row[i] or ''} {next_row[i] or ''}".strip()
                            for i in range(max(len(row), len(next_row)))
                        ]
                        new_map = _find_col_map(merged_row)
                if len(new_map) >= 3:
                    col_map = new_map
                continue
 
            if current_section is None:
                continue
            if _is_noise_row(row):
                continue
 
            first_val = str(row[0] or "").strip()
            if not re.match(r"^\d+$", first_val) and not col_map:
                continue
 
            inst = _row_to_instrument(row, col_map)
            if inst is None:
                continue

            # Continuation rows: fill blanks on the last instrument
            if not str(row[0] or "").strip().isdigit():
                target = (
                    data["during_quarter"] if current_section == "during"
                    else data["as_on_date"]
                )
                if target:
                    last = target[-1]
                    for k, v in inst.items():
                        if v and not last.get(k):
                            last[k] = v
                    continue

            target = (
                data["during_quarter"] if current_section == "during"
                else data["as_on_date"]
            )
            target.append(inst)
 
    # Pass 2: text-line fallback if tables yielded nothing
    if not data["during_quarter"] and not data["as_on_date"]:
        log.info("Table extraction empty → falling back to text-line parser")
        _extract_from_text_lines(pages_text, data)

    # NIC: replace table-based output when names are missing
    if _canonical_company_key(company_key) == "nic":
        if any(not i.get("instrument_name") for i in data["as_on_date"]):
            nic_data = _empty_nl32_data()
            _extract_from_text_lines(pages_text, nic_data)
            if nic_data["as_on_date"]:
                data["as_on_date"] = nic_data["as_on_date"]
 
    # Remove dash-only (nil) entries
    def _is_nil_instrument(inst):
        vals = [v for k, v in inst.items() if v is not None and str(v).strip() not in ("-", "")]
        return len(vals) == 0
 
    data["during_quarter"] = [i for i in data["during_quarter"] if not _is_nil_instrument(i)]
    data["as_on_date"]     = [i for i in data["as_on_date"]     if not _is_nil_instrument(i)]
 
    # Preserve raw copy for verification
    data["raw"]["during_quarter"] = copy.deepcopy(data["during_quarter"])
    data["raw"]["as_on_date"]     = copy.deepcopy(data["as_on_date"])

    log.info(
        "Extracted  DQ=%d  AOD=%d  [%s]",
        len(data["during_quarter"]),
        len(data["as_on_date"]),
        company_key or "unknown",
    )
    return data
 
 
# ── Company-Specific Post-Fixes ───────────────────────────────────────────────
 
def _apply_company_post_fixes(data: dict, company_key: str) -> dict:
    """Entry point for all company-specific corrections."""
    fixers = {
        # Add company-specific fixers here as edge cases are discovered
        # "companykey": _post_fix_companyname,
    }
    fixer = fixers.get((_canonical_company_key(company_key) or ""))
    if fixer:
        fixer(data)
    return data
 
 
# ── Consolidation ─────────────────────────────────────────────────────────────
 
def _coalesce_results(results: list) -> list:
    """
    Group per-file extraction results by company_key.
    Merges instrument lists when a company has multiple PDF files.
    Sorts by company code number.
    """
    by_key = defaultdict(list)
    for r in results:
        key = r.get("company_key") or "UNKNOWN"
        by_key[key].append(r)
 
    merged = []
    for key, group in by_key.items():
        base = group[0]
        for extra in group[1:]:
            existing_names_dq  = {i.get("instrument_name") for i in base["data"]["during_quarter"]}
            existing_names_aod = {i.get("instrument_name") for i in base["data"]["as_on_date"]}
            for inst in extra["data"]["during_quarter"]:
                if inst.get("instrument_name") not in existing_names_dq:
                    base["data"]["during_quarter"].append(inst)
            for inst in extra["data"]["as_on_date"]:
                if inst.get("instrument_name") not in existing_names_aod:
                    base["data"]["as_on_date"].append(inst)
        merged.append(base)
 
    def _sort_key(r):
        code = r.get("company_meta", {}).get("code", "99-ZZZ")
        m = re.match(r"(\d+)", code)
        return int(m.group(1)) if m else 99
 
    return sorted(merged, key=_sort_key)
 
 
# ── Validation Engine ─────────────────────────────────────────────────────────
 
def _append_issue(issues, company_name, company_key, filename, severity,
                  check_name, section, message, expected=None, actual=None):
    """Append a validation issue dict — aligned with NL-17 structure."""
    issues.append({
        "filename":     filename or "",
        "company_name": company_name or "",
        "company_key":  company_key or "",
        "severity":     severity,
        "check_name":   check_name,
        "section":      section or "",
        "expected":     expected,
        "actual":       actual,
        "message":      message,
    })
 
 
def run_nl32_validations(results: list) -> list:
    """
    Run validation checks on extracted results.
    Returns list of validation issue dicts (aligned with NL-17 richer structure).
    """
    issues = []
    for r in results:
        key      = r.get("company_key", "")
        cname    = r.get("company_meta", {}).get("name", "")
        fname    = os.path.basename(r.get("pdf_path", ""))
        data     = r["data"]
        dq       = data["during_quarter"]
        aod      = data["as_on_date"]
        raw_dq   = data["raw"]["during_quarter"]
        raw_aod  = data["raw"]["as_on_date"]
 
        # Check 1: both sections empty
        if not dq and not aod:
            _append_issue(issues, cname, key, fname, "WARN",
                          "both_sections_empty", "ALL",
                          "No instruments found in either section (During Quarter or As on Date)")
 
        # Check 2: instrument missing name
        for section_name, lst in [("during_quarter", dq), ("as_on_date", aod)]:
            for idx, inst in enumerate(lst):
                if not inst.get("instrument_name"):
                    _append_issue(issues, cname, key, fname, "WARN",
                                  "missing_instrument_name", section_name,
                                  f"Instrument [{idx}] has no instrument name",
                                  expected="non-blank name", actual=None)
 
        # Check 3: non-numeric amount where expected
        for section_name, lst in [("during_quarter", dq), ("as_on_date", aod)]:
            for idx, inst in enumerate(lst):
                if inst.get("amount") is not None:
                    if isinstance(inst["amount"], str):
                        if clean_number(inst["amount"]) is None and inst["amount"] not in ("-", ""):
                            _append_issue(issues, cname, key, fname, "INFO",
                                          "non_numeric_amount", section_name,
                                          f"Instrument [{idx}] amount is non-numeric",
                                          expected="numeric", actual=repr(inst["amount"]))
 
        # Check 4: during_quarter has entries but missing rating/grade fields
        for idx, inst in enumerate(dq):
            if inst.get("instrument_name") and not inst.get("original_grade") and not inst.get("current_grade"):
                _append_issue(issues, cname, key, fname, "INFO",
                              "missing_grade_fields", "during_quarter",
                              f"Instrument [{idx}] '{inst.get('instrument_name', '')}' has no grade information",
                              expected="original_grade or current_grade", actual=None)
 
        # Check 5: raw vs final instrument count mismatch (post-fix may have altered lists)
        if len(raw_dq) != len(dq):
            _append_issue(issues, cname, key, fname, "INFO",
                          "during_quarter_count_changed", "during_quarter",
                          "Post-fix changed the count of during_quarter instruments",
                          expected=len(raw_dq), actual=len(dq))
        if len(raw_aod) != len(aod):
            _append_issue(issues, cname, key, fname, "INFO",
                          "as_on_date_count_changed", "as_on_date",
                          "Post-fix changed the count of as_on_date instruments",
                          expected=len(raw_aod), actual=len(aod))
 
        def _parse_date_safe(value: str):
            if not value:
                return None
            s = str(value).strip().replace(".", "")
            s = s.title()
            for fmt in ("%d-%b-%y", "%d-%b-%Y", "%d-%m-%y", "%d-%m-%Y", "%d/%m/%y", "%d/%m/%Y"):
                try:
                    return datetime.strptime(s, fmt)
                except ValueError:
                    continue
            return None

        # Check 6: downgrade date earlier than purchase date (sanity check)
        for section_name, lst in [("during_quarter", dq), ("as_on_date", aod)]:
            for idx, inst in enumerate(lst):
                dop = inst.get("date_of_purchase")
                ddown = inst.get("downgrade_date")
                if dop and ddown and isinstance(dop, str) and isinstance(ddown, str):
                    dop_dt = _parse_date_safe(dop)
                    ddown_dt = _parse_date_safe(ddown)
                    if dop_dt and ddown_dt and ddown_dt < dop_dt:
                        _append_issue(issues, cname, key, fname, "WARN",
                                      "downgrade_before_purchase", section_name,
                                      f"Instrument [{idx}] downgrade date '{ddown}' "
                                      f"appears before purchase date '{dop}'",
                                      expected=f">= {dop}", actual=ddown)
 
    return issues
 
 
def write_nl32_validation_report_csv(issues: list, report_csv_path: str):
    """Write validation issues to a CSV file (standalone, matching NL-17 pattern)."""
    Path(report_csv_path).parent.mkdir(parents=True, exist_ok=True)
    fieldnames = [
        "filename", "company_name", "company_key", "severity", "check_name",
        "section", "expected", "actual", "message",
    ]
    with open(report_csv_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames)
        writer.writeheader()
        writer.writerows(issues)
 
 
# ── Excel Style Constants (Aptos Narrow — aligned with NL-17) ─────────────────
 
_THIN      = Side(style="thin", color="000000")
_BORDER    = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HDR_FILL  = PatternFill("solid", fgColor="BDD7EE")   # blue header (NL-17 match)
_SUB_FILL  = PatternFill("solid", fgColor="DDEBF7")   # lighter blue sub-header
_META_FILL = PatternFill("solid", fgColor="E2EFDA")   # green meta
_DQ_FILL   = PatternFill("solid", fgColor="FFF2CC")   # yellow — During Quarter
_AOD_FILL  = PatternFill("solid", fgColor="DAEEF3")   # blue  — As on Date
_DATA_FILL = PatternFill("solid", fgColor="FFFFFF")   # white data rows
_ALT_FILL  = PatternFill("solid", fgColor="EEF4FB")   # alternating row tint
_WARN_FILL = PatternFill("solid", fgColor="FFF3CD")   # validation WARN
_FAIL_FILL = PatternFill("solid", fgColor="F8D7DA")   # validation FAIL
_INFO_FILL = PatternFill("solid", fgColor="D9E2F3")   # validation INFO
 
_F_HDR  = Font(bold=True,  name="Aptos Narrow", size=11)
_F_SUB  = Font(bold=False, name="Aptos Narrow", size=11)
_F_DATA = Font(bold=False, name="Aptos Narrow", size=10)
 
_AL_C = Alignment(horizontal="center", vertical="center", wrap_text=True)
_AL_L = Alignment(horizontal="left",   vertical="center", wrap_text=True)
_AL_R = Alignment(horizontal="right",  vertical="center", wrap_text=False)
 
 
def _col_letter(col_1based: int) -> str:
    col_0, letters = col_1based - 1, ""
    while col_0 >= 0:
        letters = chr(col_0 % 26 + ord("A")) + letters
        col_0 = col_0 // 26 - 1
    return letters
 
 
def _wc(ws, row, col, value, font, align, fill, num_fmt=None):
    """Write a styled cell — aligned with NL-17 helper."""
    c = ws.cell(row=row, column=col)
    c.value = value
    c.font = font
    c.alignment = align
    c.fill = fill
    c.border = _BORDER
    if num_fmt:
        c.number_format = num_fmt


def _auto_fit_sheet(ws, min_col=1, max_col=None, min_width=8, max_width=60, base_height=14):
    """Auto-fit column widths and row heights based on cell contents."""
    if max_col is None:
        max_col = ws.max_column

    width_map = {}
    for col in range(min_col, max_col + 1):
        letter = _col_letter(col)
        existing = ws.column_dimensions[letter].width
        width_map[col] = existing if existing else min_width

    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=min_col, max_col=max_col):
        for cell in row:
            if cell.value is None:
                continue
            text = str(cell.value)
            if "\n" in text:
                max_len = max(len(line) for line in text.splitlines())
            else:
                max_len = len(text)
            width_map[cell.column] = max(width_map[cell.column], max_len + 2)

    for col, width in width_map.items():
        letter = _col_letter(col)
        ws.column_dimensions[letter].width = min(max_width, max(min_width, width))

    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=min_col, max_col=max_col):
        max_lines = 1
        row_idx = row[0].row
        for cell in row:
            if cell.value is None:
                continue
            text = str(cell.value)
            col_width = ws.column_dimensions[_col_letter(cell.column)].width or min_width
            if "\n" in text:
                line_count = sum(max(1, math.ceil(len(line) / max(1, col_width - 1))) for line in text.splitlines())
            else:
                line_count = max(1, math.ceil(len(text) / max(1, col_width - 1)))
            max_lines = max(max_lines, line_count)
        ws.row_dimensions[row_idx].height = max(base_height, max_lines * base_height)
 
 
def _safe_unique_sheet_name(wb, base_name: str) -> str:
    """Return a sheet name that does not collide with existing names (max 31 chars)."""
    base = re.sub(r"[\\/*?:\[\]]", "_", str(base_name or "Sheet"))
    base = (base[:31] or "Sheet").strip()
    name = base
    i = 1
    while name in wb.sheetnames:
        suffix = f"_{i}"
        name = (base[: 31 - len(suffix)] + suffix).strip()
        i += 1
    return name
 
 
# ── Master Sheet Header Writer ────────────────────────────────────────────────
 
def _write_nl32_header_rows(ws, max_dq: int, max_aod: int) -> int:
    """
    Write a 4-row merged-cell header block aligned with NL-17 style:
      Row 1: Full-width merged title
      Row 2: META group | 'A. During the Quarter' | 'B. As on Date'
      Row 3: Individual META column labels | Instrument N labels
      Row 4: CHANNELS sub-label reminder row (light fill separator)
    Returns the first data row (5).
    """
    dq_start  = NUM_META + 1
    aod_start = dq_start + max_dq
    total_cols = NUM_META + max_dq + max_aod
 
    # ── Row 1: Title (full-width merge) ──────────────────────────────────────
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
    _wc(ws, 1, 1, "NL-32 — Statement of Downgraded Investments",
        _F_HDR, _AL_C, _HDR_FILL)
    ws.row_dimensions[1].height = 22
 
    # ── Row 2: Section group spans ────────────────────────────────────────────
    # META span
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=NUM_META)
    _wc(ws, 2, 1, "META INFORMATION", _F_HDR, _AL_C, _META_FILL)
 
    # During the Quarter span
    if max_dq > 0:
        ws.merge_cells(start_row=2, start_column=dq_start,
                       end_row=2, end_column=dq_start + max_dq - 1)
        _wc(ws, 2, dq_start, "A.  During the Quarter",
            _F_HDR, _AL_C, _DQ_FILL)
 
    # As on Date span
    if max_aod > 0:
        ws.merge_cells(start_row=2, start_column=aod_start,
                       end_row=2, end_column=aod_start + max_aod - 1)
        _wc(ws, 2, aod_start, "B.  As on Date",
            _F_HDR, _AL_C, _AOD_FILL)
 
    ws.row_dimensions[2].height = 20
 
    # ── Row 3: Individual column labels ──────────────────────────────────────
    for ci, h in enumerate(META_HEADERS, start=1):
        _wc(ws, 3, ci, h, _F_HDR, _AL_C, _SUB_FILL)
    for i in range(max_dq):
        _wc(ws, 3, dq_start + i, f"Instrument {i + 1}",
            _F_HDR, _AL_C, _DQ_FILL)
    for i in range(max_aod):
        _wc(ws, 3, aod_start + i, f"Instrument {i + 1}",
            _F_HDR, _AL_C, _AOD_FILL)
 
    ws.row_dimensions[3].height = 18
 
    # ── Row 4: CHANNELS key reminder (light separator, mirrors NL-17 row 4) ──
    # META sub-hint
    ws.merge_cells(start_row=4, start_column=1, end_row=4, end_column=NUM_META)
    _wc(ws, 4, 1,
        "↑ CHANNELS col shows field type for each row  "
        "(Name / COI / Amount / Date of Purchase / Rating Agency / "
        "Original Grade / Current / Date of Downgrade / Remarks)",
        _F_SUB, _AL_L, _ALT_FILL)
    # DQ / AOD label reminder
    for i in range(max_dq):
        _wc(ws, 4, dq_start + i, "← DQ fields →", _F_SUB, _AL_C, _DQ_FILL)
    for i in range(max_aod):
        _wc(ws, 4, aod_start + i, "← AOD fields →", _F_SUB, _AL_C, _AOD_FILL)
 
    ws.row_dimensions[4].height = 16
 
    return 5   # first data row
 
 
# ── Per-Company Master Sheet Row Writer ───────────────────────────────────────
 
def _write_company_rows(ws, result, start_row: int, max_dq: int, max_aod: int,
                        quarter: str, year: int, year_info: str,
                        use_alt: bool) -> int:
    """
    Write 9 rows (one per CHANNEL) for a single company.
    Columns 1…NUM_META  → META information
    Columns (NUM_META+1)…(NUM_META+max_dq)   → During the Quarter instruments
    Columns (NUM_META+max_dq+1)…             → As on Date instruments
    Returns the next available row index.
    """
    dq_start  = NUM_META + 1
    aod_start = dq_start + max_dq
    meta      = result["company_meta"]
    data      = result["data"]
    row_fill  = _ALT_FILL if use_alt else _DATA_FILL
 
    # Build Quarter_Info string (e.g. "As at 31 December 2025")
    quarter_info = _build_quarter_info_string(quarter, year)
 
    for ch_idx, channel in enumerate(CHANNELS):
        r = start_row + ch_idx
        field_key = CHANNEL_TO_KEY[channel]
 
        # ── META columns ──────────────────────────────────────────────────────
        meta_vals = [
            channel,
            meta["name"],
            meta["code"],
            NL_CODE,
            quarter,
            quarter_info,          # NEW: Quarter_Info aligned with NL-17
            year,
            year_info,
            meta["sector"],
            meta["industry"],
            meta["gi_type"],
        ]
        for ci, v in enumerate(meta_vals, start=1):
            _wc(ws, r, ci, v, _F_DATA, _AL_L, _META_FILL)
 
        # ── During the Quarter columns ─────────────────────────────────────────
        for i, inst in enumerate(data["during_quarter"]):
            val = inst.get(field_key)
            col = dq_start + i
            fill = _DQ_FILL if val is not None else row_fill
            num_fmt = "#,##0.00" if isinstance(val, (int, float)) else None
            _wc(ws, r, col, val, _F_DATA,
                _AL_R if isinstance(val, (int, float)) else _AL_L,
                fill, num_fmt)
 
        # Blank remaining DQ columns
        for i in range(len(data["during_quarter"]), max_dq):
            _wc(ws, r, dq_start + i, None, _F_DATA, _AL_C, row_fill)
 
        # ── As on Date columns ─────────────────────────────────────────────────
        for i, inst in enumerate(data["as_on_date"]):
            val = inst.get(field_key)
            col = aod_start + i
            fill = _AOD_FILL if val is not None else row_fill
            num_fmt = "#,##0.00" if isinstance(val, (int, float)) else None
            _wc(ws, r, col, val, _F_DATA,
                _AL_R if isinstance(val, (int, float)) else _AL_L,
                fill, num_fmt)
 
        # Blank remaining AOD columns
        for i in range(len(data["as_on_date"]), max_aod):
            _wc(ws, r, aod_start + i, None, _F_DATA, _AL_C, row_fill)
 
        ws.row_dimensions[r].height = 14
 
    return start_row + len(CHANNELS)
 
 
# ── Per-Company Verification Sheet Writer ─────────────────────────────────────
 
def _write_nl32_verification_sheet(wb, result: dict):
    """
    Write a per-company verification tab showing raw extracted instrument data.
 
    Structure (aligned with NL-17 verification sheet pattern):
      Rows 1–5  : Company info header block
      Row  6    : Column headers for instrument table
      Row  7+   : Section A — During the Quarter instruments (raw)
      gap row   : Section label
      Row  N+   : Section B — As on Date instruments (raw)
 
    The raw copy (data['raw']) is used so any post-fix deltas are visible.
    """
    cname    = result.get("company_meta", {}).get("name", "COMP")
    ccode    = result.get("company_meta", {}).get("code", "")
    quarter  = result.get("quarter", "Q?")
    year     = result.get("year", "")
    fname    = os.path.basename(result.get("pdf_path", ""))
    data     = result["data"]
 
    sheet_base = f"{cname}_{quarter}_{year}"
    ws = wb.create_sheet(_safe_unique_sheet_name(wb, sheet_base))
 
    # ── Header block (rows 1-5) ───────────────────────────────────────────────
    ws.merge_cells("A1:J1")
    _wc(ws, 1, 1, f"NL-32 Verification Sheet — {cname}",
        _F_HDR, _AL_C, _HDR_FILL)
 
    header_pairs = [
        (1, "Company",      2, cname),
        (3, "Company Code", 4, ccode),
        (5, "Quarter",      6, quarter),
        (7, "Year",         8, year),
    ]
    for col_l, label, col_v, val in header_pairs:
        _wc(ws, 2, col_l, label, _F_SUB, _AL_L, _ALT_FILL)
        _wc(ws, 2, col_v, val,   _F_DATA, _AL_L, _DATA_FILL)
 
    _wc(ws, 3, 1, "Source File", _F_SUB, _AL_L, _ALT_FILL)
    ws.merge_cells("B3:J3")
    _wc(ws, 3, 2, fname, _F_DATA, _AL_L, _DATA_FILL)
 
    ws.merge_cells("A4:J4")
    _wc(ws, 4, 1,
        "RAW extraction data — values as captured from PDF before any post-fix. "
        "Compare against master sheet to spot any post-fix deltas.",
        _F_SUB, _AL_L, _ALT_FILL)
 
    # ── Instrument table column headers (row 5) ───────────────────────────────
    inst_headers = [
        "Sl. No.", "Instrument Name", "COI", "Amount",
        "Date of Purchase", "Rating Agency",
        "Original Grade", "Current Grade", "Date of Downgrade", "Remarks",
    ]
    for ci, h in enumerate(inst_headers, start=1):
        _wc(ws, 5, ci, h, _F_HDR, _AL_C, _HDR_FILL)
 
    ws.freeze_panes = "A6"
 
    def _write_section(start_row, section_label, instruments, section_fill):
        # Section title row
        ws.merge_cells(
            start_row=start_row, start_column=1,
            end_row=start_row, end_column=10
        )
        _wc(ws, start_row, 1, section_label, _F_HDR, _AL_L, section_fill)
        out_row = start_row + 1
 
        if not instruments:
            ws.merge_cells(
                start_row=out_row, start_column=1,
                end_row=out_row, end_column=10
            )
            _wc(ws, out_row, 1, "(No instruments extracted for this section)",
                _F_SUB, _AL_C, _DATA_FILL)
            return out_row + 2  # blank gap
 
        for idx, inst in enumerate(instruments, start=1):
            row_data = [
                idx,
                inst.get("instrument_name"),
                inst.get("coi"),
                inst.get("amount"),
                inst.get("date_of_purchase"),
                inst.get("rating_agency"),
                inst.get("original_grade"),
                inst.get("current_grade"),
                inst.get("downgrade_date"),
                inst.get("remarks"),
            ]
            for ci, val in enumerate(row_data, start=1):
                num_fmt = "#,##0.00" if isinstance(val, (int, float)) else None
                align = _AL_R if isinstance(val, (int, float)) else (
                    _AL_C if ci == 1 else _AL_L
                )
                _wc(ws, out_row, ci, val, _F_DATA, align, _DATA_FILL, num_fmt)
            ws.row_dimensions[out_row].height = 13
            out_row += 1
 
        return out_row + 1  # blank gap row
 
    out_row = 6
    # Section A — raw during_quarter
    out_row = _write_section(
        out_row,
        "A.  During the Quarter  (raw extraction)",
        data["raw"]["during_quarter"],
        _DQ_FILL,
    )
    # Section B — raw as_on_date
    out_row = _write_section(
        out_row,
        "B.  As on Date  (raw extraction)",
        data["raw"]["as_on_date"],
        _AOD_FILL,
    )
 
    # ── Post-fix delta section (if any change occurred) ───────────────────────
    dq_changed  = len(data["raw"]["during_quarter"])  != len(data["during_quarter"])
    aod_changed = len(data["raw"]["as_on_date"])      != len(data["as_on_date"])
    if dq_changed or aod_changed:
        ws.merge_cells(
            start_row=out_row, start_column=1,
            end_row=out_row, end_column=10
        )
        _wc(ws, out_row, 1,
            "⚠  Post-fix delta detected — instrument counts changed after post-processing. "
            "See Validation_Issues sheet for details.",
            _F_SUB, _AL_L, _WARN_FILL)
        out_row += 1
 
    # ── Column widths ─────────────────────────────────────────────────────────
    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 50
    ws.column_dimensions["C"].width = 12
    ws.column_dimensions["D"].width = 14
    ws.column_dimensions["E"].width = 18
    ws.column_dimensions["F"].width = 20
    ws.column_dimensions["G"].width = 16
    ws.column_dimensions["H"].width = 16
    ws.column_dimensions["I"].width = 18
    ws.column_dimensions["J"].width = 30

    _auto_fit_sheet(ws)
 
 
# ── Validation Sheets Writer ──────────────────────────────────────────────────
 
def _style_validation_sheet(ws, header_rows=(1,)):
    """Apply consistent border + alignment to all cells in a validation sheet."""
    for row in ws.iter_rows():
        for c in row:
            c.border = _BORDER
            c.alignment = _AL_L
            if c.row in header_rows:
                c.font = _F_HDR
                c.fill = _HDR_FILL
            else:
                c.font = _F_DATA
 
 
def append_nl32_validation_sheets(workbook_path: str, issues: list, stats: dict = None):
    """
    Append three validation tabs to an existing NL-32 workbook
    (mirrors NL-17's append_nl17_validation_sheets exactly):
      1. Validation_Summary  — high-level counts + per-check breakdown
      2. Validation_Issues   — full issue table with colour-coding
      3. Validation_Detail   — one-row-per-issue strict audit tab
    """
    wb = openpyxl.load_workbook(workbook_path)
 
    for name in ("Validation_Summary", "Validation_Issues", "Validation_Detail"):
        if name in wb.sheetnames:
            del wb[name]
 
    # ── 1. Validation_Summary ─────────────────────────────────────────────────
    ws_sum = wb.create_sheet("Validation_Summary")
    ws_sum.append(["NL-32 Validation Summary"])
    if stats:
        ws_sum.append(["Files processed:", stats.get("files_processed", "")])
        ws_sum.append(["Files succeeded:", stats.get("files_succeeded", "")])
        ws_sum.append(["Files failed:",    stats.get("files_failed",    "")])
    ws_sum.append(["Total issues:", len(issues)])
    ws_sum.append(["FAIL count:",   sum(1 for i in issues if i["severity"] == "FAIL")])
    ws_sum.append(["WARN count:",   sum(1 for i in issues if i["severity"] == "WARN")])
    ws_sum.append(["INFO count:",   sum(1 for i in issues if i["severity"] == "INFO")])
 
    by_check = defaultdict(int)
    for iss in issues:
        by_check[iss.get("check_name") or "unknown"] += 1
    ws_sum.append([])
    ws_sum.append(["Check Name", "Count"])
    if by_check:
        for chk, cnt in sorted(by_check.items()):
            ws_sum.append([chk, cnt])
    else:
        ws_sum.append(["no_issues", 0])
    _style_validation_sheet(ws_sum)
    ws_sum.column_dimensions["A"].width = 35
    ws_sum.column_dimensions["B"].width = 12
    _auto_fit_sheet(ws_sum)
 
    # ── 2. Validation_Issues ──────────────────────────────────────────────────
    ws_iss = wb.create_sheet("Validation_Issues")
    ws_iss.append([
        "Company", "Company_Key", "Severity", "Check", "Section",
        "Expected", "Actual", "Message", "Filename",
    ])
    fill_map = {"FAIL": _FAIL_FILL, "WARN": _WARN_FILL, "INFO": _INFO_FILL}
    for iss in issues:
        fill = fill_map.get(iss["severity"])
        ws_iss.append([
            iss["company_name"], iss["company_key"], iss["severity"],
            iss["check_name"],   iss["section"],
            iss["expected"],     iss["actual"],
            iss["message"],      iss["filename"],
        ])
        for c in ws_iss[ws_iss.max_row]:
            c.fill   = fill
            c.border = _BORDER
            c.font   = _F_DATA
    _style_validation_sheet(ws_iss, header_rows=(1,))
    for col_letter, width in zip("ABCDEFGHI", [22, 16, 8, 32, 18, 14, 14, 50, 30]):
        ws_iss.column_dimensions[col_letter].width = width
    _auto_fit_sheet(ws_iss)
 
    # ── 3. Validation_Detail ──────────────────────────────────────────────────
    ws_det = wb.create_sheet("Validation_Detail")
    ws_det.append([
        "filename", "company_name", "company_key", "severity",
        "check_name", "section", "expected", "actual", "message",
    ])
    if issues:
        for iss in issues:
            ws_det.append([
                iss.get("filename",     ""),
                iss.get("company_name", ""),
                iss.get("company_key",  ""),
                iss.get("severity",     ""),
                iss.get("check_name",   ""),
                iss.get("section",      ""),
                iss.get("expected",     ""),
                iss.get("actual",       ""),
                iss.get("message",      ""),
            ])
            fill = fill_map.get(iss.get("severity"), _DATA_FILL)
            for c in ws_det[ws_det.max_row]:
                c.fill   = fill
                c.border = _BORDER
                c.font   = _F_DATA
    else:
        ws_det.append(["", "", "", "INFO", "no_issues", "", "", "", "No validation issues found"])
    _style_validation_sheet(ws_det, header_rows=(1,))
    _auto_fit_sheet(ws_det)
 
    wb.save(workbook_path)
 
 
# ── Consolidated Workbook Builder ─────────────────────────────────────────────
 
def build_consolidated_nl32_excel(
    results: list,
    quarter: str = "Q3",
    year: int    = 2025,
    year_info: str = "Current Year",
) -> io.BytesIO:
    """
    Build the multi-company consolidated workbook.
    Column count is determined dynamically by the company with the most
    instruments in each section.
 
    Sheet layout:
      - NL32_Consolidated  : master data sheet (all companies)
      - Per-company tabs    : verification sheets (one per company)
      [Validation sheets are appended separately via append_nl32_validation_sheets]
    """
    if not results:
        raise ValueError("No results to build Excel from")
 
    max_dq  = max((len(r["data"]["during_quarter"]) for r in results), default=0)
    max_aod = max((len(r["data"]["as_on_date"])     for r in results), default=0)
    max_dq  = max(max_dq,  1)   # at least 1 column per section
    max_aod = max(max_aod, 1)
 
    log.info("Building consolidated Excel: max_dq=%d  max_aod=%d  companies=%d",
             max_dq, max_aod, len(results))
 
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "NL32_Consolidated"
    ws.freeze_panes = f"A5"   # freeze above data rows (row 5 = first data row)
 
    cur_row = _write_nl32_header_rows(ws, max_dq, max_aod)
 
    for company_idx, result in enumerate(results):
        cur_row = _write_company_rows(
            ws, result, cur_row, max_dq, max_aod,
            quarter, year, year_info,
            use_alt=(company_idx % 2 == 1),
        )
 
    # ── Column widths ─────────────────────────────────────────────────────────
    ws.column_dimensions["A"].width = 26   # CHANNELS
    col_widths = [16, 14, 8, 10, 22, 6, 12, 18, 22, 14]
    for ci, w in enumerate(col_widths, start=2):
        if ci <= NUM_META:
            ws.column_dimensions[_col_letter(ci)].width = w
    for ci in range(NUM_META + 1, NUM_META + max_dq + max_aod + 1):
        ws.column_dimensions[_col_letter(ci)].width = 24

    _auto_fit_sheet(ws)
 
    # ── Per-company verification sheets ───────────────────────────────────────
    for result in results:
        _write_nl32_verification_sheet(wb, result)
 
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf
 
 
def build_single_nl32_excel(
    result: dict,
    quarter: str   = "Q3",
    year: int      = 2025,
    year_info: str = "Current Year",
) -> io.BytesIO:
    """Single-company workbook (used for per-company ZIP packaging)."""
    return build_consolidated_nl32_excel(
        [result], quarter=quarter, year=year, year_info=year_info
    )
 
 
# ── Manifest / Pipeline Helpers ───────────────────────────────────────────────
 
def _md5(path: str) -> str:
    h = hashlib.md5()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()
 
 
def generate_nl32_manifest(input_folder: str, manifest_csv: str) -> int:
    """Phase-1 scan: detect company key for each PDF and write a manifest CSV."""
    pdf_paths = sorted(
        glob.glob(os.path.join(input_folder, "**", "*.pdf"), recursive=True)
    )
    rows = []
    for p in pdf_paths:
        pdf_bytes = Path(p).read_bytes()
        key  = detect_company(p, pdf_bytes)
        meta = get_company_meta(key)
        rows.append({
            "pdf_file":     os.path.basename(p),
            "md5":          _md5(p),
            "size_bytes":   os.path.getsize(p),
            "company_key":  key,
            "company_name": meta["name"],
            "company_code": meta["code"],
            "sector":       meta["sector"],
        })
    with open(manifest_csv, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(
            f, fieldnames=[
                "pdf_file", "md5", "size_bytes",
                "company_key", "company_name", "company_code", "sector",
            ]
        )
        writer.writeheader()
        writer.writerows(rows)
    log.info("Manifest written: %s  (%d PDFs)", manifest_csv, len(rows))
    return len(rows)
 
 
def auto_save_file(buf: io.BytesIO, filename: str, output_folder: str) -> str:
    Path(output_folder).mkdir(parents=True, exist_ok=True)
    out_path = os.path.join(output_folder, filename)
    with open(out_path, "wb") as f:
        f.write(buf.read())
    return out_path
 
 
def load_pipeline_config(config_path, overrides=None):
    cfg = {}
    if config_path and os.path.exists(config_path):
        with open(config_path, "r", encoding="utf-8") as f:
            if yaml:
                cfg = yaml.safe_load(f) or {}
            else:
                cfg = json.load(f)
    if overrides:
        for k, v in overrides.items():
            if v is not None:
                cfg[k] = v
    return cfg
 
 
def write_sample_pipeline_config(path: str) -> str:
    sample = {
        "base_path":        r"C:\Users\ayush\Downloads\NL_Disclosure_AI_Agent",
        "output_folder":    r"outputs",
        "fiscal_years":     ["2025-2026"],
        "quarters":         ["Q3"],
    }
    with open(path, "w", encoding="utf-8") as f:
        if yaml:
            yaml.dump(sample, f, default_flow_style=False)
        else:
            json.dump(sample, f, indent=2)
    return path
 
 
# ── Full Terminal End-to-End Pipeline ─────────────────────────────────────────
 
def run_nl32_terminal_e2e(
    input_folder: str  = None,
    output_folder: str = None,
    quarter: str       = None,
    year: int          = None,
    year_info: str     = "Current Year",
    show_progress: bool = True,
) -> dict:
    """
    Full end-to-end pipeline (aligned with NL-17's run_nl17_terminal_e2e):
      1. Scan folder for PDFs
      2. Detect company & extract data
      3. Apply company-specific post-fixes
      4. Consolidate (coalesce multi-file companies)
      5. Build consolidated Excel workbook + per-company verification sheets
      6. Append 3-tab validation sheets (Summary / Issues / Detail)
      7. Write validation CSV
      8. Package per-company individual workbooks into ZIP
      9. Return summary dict
    """
    input_folder  = input_folder  or PDF_INPUT_FOLDER
    output_folder = output_folder or AUTO_SAVE_OUTPUT_FOLDER
    Path(output_folder).mkdir(parents=True, exist_ok=True)
 
    quarter, year, year_info = _resolve_period(quarter, year, year_info, input_folder)
 
    pdf_paths = sorted(
        glob.glob(os.path.join(input_folder, "**", "*.pdf"), recursive=True)
    )
    if show_progress:
        print(f"[NL32] Found {len(pdf_paths)} PDFs in {input_folder}")
 
    results_raw = []
    errors      = []
 
    for pdf_path in pdf_paths:
        fname = os.path.basename(pdf_path)
        try:
            pdf_bytes    = Path(pdf_path).read_bytes()
            company_key  = detect_company(pdf_path, pdf_bytes)
            company_meta = get_company_meta(company_key)
 
            if show_progress:
                print(f"[NL32] Processing  {fname}  → {company_meta['name']}")
 
            data = extract_nl32_from_pdf(pdf_bytes, company_key)
            data = _apply_company_post_fixes(data, company_key)
 
            results_raw.append({
                "company_key":  company_key,
                "company_meta": company_meta,
                "quarter":      quarter,
                "year":         year,
                "year_info":    year_info,
                "pdf_path":     pdf_path,
                "data":         data,
            })
        except Exception as e:
            errors.append(f"{fname} - {e}")
            if show_progress:
                print(f"[NL32] ERROR: {fname} - {e}")
 
    results = _coalesce_results(results_raw)
    if show_progress:
        print(f"[NL32] Consolidated records: {len(results)}")
 
    # ── Consolidated workbook ─────────────────────────────────────────────────
    cons_path = None
    if results:
        cons_buf  = build_consolidated_nl32_excel(
            results, quarter=quarter, year=year, year_info=year_info
        )
        cons_name = f"NL32_Consolidated_{quarter}_{year}.xlsx"
        cons_path = auto_save_file(io.BytesIO(cons_buf.getvalue()), cons_name, output_folder)
        if show_progress:
            print(f"[NL32] Saved consolidated workbook: {cons_path}")
 
        # ── Append 3-tab validation sheets (Summary + Issues + Detail) ────────
        issues = run_nl32_validations(results)
        append_nl32_validation_sheets(cons_path, issues, stats={
            "files_processed": len(pdf_paths),
            "files_succeeded": len(results_raw),
            "files_failed":    len(errors),
        })
        if show_progress:
            print(f"[NL32] Validation issues appended: {len(issues)}")
 
        # ── Validation CSV (standalone) ───────────────────────────────────────
        val_csv_path = str(Path(cons_path).with_name(f"NL32_Validation_{quarter}_{year}.csv"))
        write_nl32_validation_report_csv(issues, val_csv_path)
        if show_progress:
            print(f"[NL32] Validation CSV: {val_csv_path}")
    else:
        issues       = []
        val_csv_path = None
 
    # ── Per-company individual ZIP ────────────────────────────────────────────
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for r in results:
            one = build_single_nl32_excel(r, quarter=quarter, year=year, year_info=year_info)
            name = r["company_meta"]["name"]
            zf.writestr(f"NL32_{name}_{quarter}_{year}.xlsx", one.getvalue())
    zip_name = f"NL32_Individual_{quarter}_{year}.zip"
    saved_zip = auto_save_file(io.BytesIO(zip_buf.getvalue()), zip_name, output_folder)
    if show_progress:
        print(f"[NL32] Saved individual workbook ZIP: {saved_zip}")
        print("[NL32] End-to-end terminal run completed")
 
    return {
        "status":                "OK",
        "input_folder":          input_folder,
        "output_folder":         output_folder,
        "quarter":               quarter,
        "year":                  year,
        "pdfs_scanned":          len(pdf_paths),
        "companies_consolidated":len(results),
        "validation_issue_count":len(issues),
        "consolidated_workbook": cons_path,
        "validation_csv":        val_csv_path,
        "individual_zip":        saved_zip,
        "errors":                errors,
    }
 
 
# ── CLI ────────────────────────────────────────────────────────────────────────
 
def cli_main():
    parser = argparse.ArgumentParser(
        description="NL-32 Statement of Downgraded Investments Formatter"
    )
    sub = parser.add_subparsers(dest="command")
 
    p_init = sub.add_parser("init-config", help="Write sample YAML config")
    p_init.add_argument("--config", required=True)
 
    p_scan = sub.add_parser("scan", help="Phase 1: scan PDFs → manifest CSV")
    p_scan.add_argument("--input",    "-i", required=True)
    p_scan.add_argument("--manifest", "-m", required=True)
 
    p_validate = sub.add_parser("validate", help="Re-run validations on existing workbook")
    p_validate.add_argument("--workbook", required=True)
 
    p_run = sub.add_parser("run", help="Full end-to-end batch (scan + extract + save + zip)")
    p_run.add_argument("--input-folder",  default=PDF_INPUT_FOLDER)
    p_run.add_argument("--output-folder", default=AUTO_SAVE_OUTPUT_FOLDER)
    p_run.add_argument("--quarter")
    p_run.add_argument("--year", type=int)
    p_run.add_argument("--year-info", default="Current Year")
 
    args = parser.parse_args()
 
    if args.command == "init-config":
        path = write_sample_pipeline_config(args.config)
        print(json.dumps({"status": "OK", "config_written": path}, indent=2))
        return
 
    if args.command == "scan":
        count = generate_nl32_manifest(args.input, args.manifest)
        print(json.dumps({"status": "OK", "manifest": args.manifest, "files": count}, indent=2))
        return
 
    if args.command == "run":
        result = run_nl32_terminal_e2e(
            input_folder  = args.input_folder,
            output_folder = args.output_folder,
            quarter       = args.quarter,
            year          = args.year,
            year_info     = args.year_info,
            show_progress = True,
        )
        print(json.dumps(result, indent=2, default=str))
        return
 
    if args.command == "validate":
        print("validate: load the saved workbook and call run_nl32_validations() "
              "then append_nl32_validation_sheets() to refresh validation tabs.")
        return
 
    parser.print_help()
 
 
# ── Auto-Run Entry Point (mirrors NL-17's main()) ─────────────────────────────
 
def _auto_run():
    """
    Direct-execution mode: runs the full pipeline using the two path constants
    configured at the top of the file. Infers quarter/year from the input folder
    name (e.g. '2025-2026_Q3') and prints a live summary to stdout.
    """
    print("=" * 70)
    print("  NL-32 Formatter  —  Auto-Run Mode")
    print(f"  Input  : {PDF_INPUT_FOLDER}")
    print(f"  Output : {AUTO_SAVE_OUTPUT_FOLDER}")
    print("=" * 70)
 
    if not os.path.isdir(PDF_INPUT_FOLDER):
        print(f"\n[ERROR] Input folder does not exist:\n  {PDF_INPUT_FOLDER}")
        print("\nPlease set PDF_INPUT_FOLDER at the top of this script and re-run.")
        return
 
    quarter, year_base = infer_period_from_input_folder(PDF_INPUT_FOLDER)
    quarter   = quarter   or "Q3"
    year_base = year_base or datetime.now().year
    year_info = "Current Year"
 
    print(f"\n  Detected period : {quarter} / {year_base}  ({year_info})")
    print()
 
    summary = run_nl32_terminal_e2e(
        input_folder  = PDF_INPUT_FOLDER,
        output_folder = AUTO_SAVE_OUTPUT_FOLDER,
        quarter       = quarter,
        year          = year_base,
        year_info     = year_info,
        show_progress = True,
    )
 
    print()
    print("=" * 70)
    print("  PIPELINE COMPLETE")
    print("=" * 70)
    print(f"  PDFs scanned            : {summary['pdfs_scanned']}")
    print(f"  Companies consolidated  : {summary['companies_consolidated']}")
    print(f"  Validation issues       : {summary['validation_issue_count']}")
    print()
    if summary.get("consolidated_workbook"):
        print(f"  Consolidated Excel      : {summary['consolidated_workbook']}")
    if summary.get("individual_zip"):
        print(f"  Per-company ZIP         : {summary['individual_zip']}")
    if summary.get("validation_csv"):
        print(f"  Validation CSV          : {summary['validation_csv']}")
    if summary.get("errors"):
        print(f"\n  Errors ({len(summary['errors'])}):")
        for e in summary["errors"]:
            print(f"    • {e}")
    print("=" * 70)
 
 
def main():
    print(json.dumps(run_nl32_terminal_e2e(show_progress=True), indent=2, default=str))
 
 
if __name__ == "__main__":
    import sys
    if len(sys.argv) > 1 and sys.argv[1] in {"scan", "validate", "init-config", "run"}:
        cli_main()
    else:
        _auto_run()

# ══════════════════════════════════════════════════════════════════════════════
#  PIPELINE BRIDGE FUNCTIONS
#  These functions mirror the interface expected by pipeline.py, exactly as
#  nl33_extractor.py provides for the NL-33 project.  They allow pipeline.py
#  to call a uniform API regardless of the NL form being processed.
# ══════════════════════════════════════════════════════════════════════════════

def extract_from_pdf(pdf_bytes: bytes, company_key: str = None) -> dict:
    """
    Pipeline-compatible alias for extract_nl32_from_pdf().
    Called by pipeline.py as: _nl32.extract_from_pdf(pdf_bytes, company_key)
    """
    return extract_nl32_from_pdf(pdf_bytes, company_key)


def _count_vals(data: dict) -> int:
    """
    Count the total number of instruments extracted across both sections.
    Pipeline uses this to decide success / partial / failed status.
    """
    if not data:
        return 0
    return len(data.get("during_quarter", [])) + len(data.get("as_on_date", []))


def _load_processed_log(log_path: str) -> dict:
    """Load the incremental-run JSON log; return {} if missing or corrupt."""
    try:
        with open(log_path, "r", encoding="utf-8") as f:
            return json.load(f)
    except (FileNotFoundError, json.JSONDecodeError):
        return {}


def _save_processed_log(log_path: str, log_data: dict) -> None:
    """Persist the incremental-run JSON log to disk."""
    Path(log_path).parent.mkdir(parents=True, exist_ok=True)
    with open(log_path, "w", encoding="utf-8") as f:
        json.dump(log_data, f, indent=2, default=str)


def _results_from_log(log: dict, quarter: str, year: int,
                      quarter_info: str, year_info: str) -> list:
    """
    Reconstruct full result dicts (in build_consolidated_nl32_excel format)
    from every successful/partial log entry that matches the current
    quarter + year.  Used by pipeline.py to rebuild the Excel without
    re-reading any PDFs.
    """
    results = []
    for key, entry in log.items():
        if (entry.get("status") in ("success", "partial") and
                entry.get("quarter") == quarter and
                entry.get("year") == year and
                entry.get("data")):
            meta = get_company_meta(key)
            results.append({
                "company_key":  key,
                "company_meta": meta,
                "quarter":      quarter,
                "year":         year,
                "year_info":    year_info,
                "pdf_path":     entry.get("filename", ""),
                "data":         entry["data"],
            })
    return results


def _write_master_excel(master_path: str, all_results: list,
                        quarter: str, year: int, stats: dict = None) -> None:
    """
    Build a fresh master NL-32 Excel workbook from all_results and save it.
    Also appends the three validation tabs (Summary / Issues / Detail).
    Overwrites any existing file.
    """
    buf = build_consolidated_nl32_excel(all_results, quarter=quarter, year=year)
    buf.seek(0)
    Path(master_path).parent.mkdir(parents=True, exist_ok=True)
    with open(master_path, "wb") as f:
        f.write(buf.read())

    # Append 3-tab validation sheets
    issues = run_nl32_validations(all_results)
    append_nl32_validation_sheets(master_path, issues, stats=stats)


def _find_nl32_section_pages(
    pdf_bytes: bytes,
    keywords: list,
    min_matches: int,
):
    """
    Scan a consolidated PDF and return (start_page, end_page) — both
    0-indexed — for the NL-32 section.  Returns None if the section cannot
    be located.

    Mirrors nl33_extractor._find_nl33_section_pages() exactly, but detects
    the NL-32 form boundary instead of NL-33.
    """
    if not pdfplumber:
        return None
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            pages_text = [
                (i, pdf.pages[i].extract_text() or "")
                for i in range(len(pdf.pages))
            ]
    except Exception:
        return None

    if not pages_text:
        return None

    # ── Phase 1: find start page ──────────────────────────────────
    start_page = None
    kws_upper = [kw.upper() for kw in keywords]
    for i, text in pages_text:
        text_upper = text.upper()
        matches = sum(1 for kw in kws_upper if kw in text_upper)
        if matches >= min_matches:
            start_page = i
            break

    if start_page is None:
        return None

    # ── Phase 2: find end page (stop at next NL form header) ──────
    end_page = len(pages_text) - 1
    nl_header_re = re.compile(r"FORM\s+NL[-\s](\d+)", re.IGNORECASE)
    for i, text in pages_text[start_page + 1:]:
        for m in nl_header_re.finditer(text):
            form_num = m.group(1).strip()
            if form_num != "32":
                end_page = i - 1
                break
        else:
            continue
        break   # inner break propagates here

    return (start_page, end_page)


def _slice_pdf_bytes(pdf_bytes: bytes, start_page: int, end_page: int) -> bytes:
    """
    Extract pages [start_page, end_page] (0-indexed, inclusive) from a PDF
    and return the result as bytes.  Falls back to the original bytes if
    PyPDF2 is unavailable or slicing fails.

    Mirrors nl33_extractor._slice_pdf_bytes() exactly.
    """
    try:
        if PdfReader is None:
            return pdf_bytes
        reader = PdfReader(io.BytesIO(pdf_bytes))
        from PyPDF2 import PdfWriter
        writer = PdfWriter()
        total_pages = len(reader.pages)
        s = max(0, start_page)
        e = min(end_page, total_pages - 1)
        for pi in range(s, e + 1):
            writer.add_page(reader.pages[pi])
        out = io.BytesIO()
        writer.write(out)
        out.seek(0)
        return out.read()
    except Exception:
        return pdf_bytes


# ============================================================================
# NL-32 EXTRACTION HARDENING PATCH
# Added at the end intentionally so the original code remains intact. pipeline.py
# imports this module, so these definitions override the earlier weak versions.
# ============================================================================

def _nl32_patch_text_pages(pdf_bytes: bytes):
    return _extract_text_lines(pdf_bytes)


def _nl32_patch_blob(pdf_bytes: bytes) -> str:
    try:
        return "\n".join(" ".join(lines) for lines in _nl32_patch_text_pages(pdf_bytes)).lower()
    except Exception:
        return ""


def _has_nil_disclosure(pdf_bytes: bytes) -> bool:
    blob = re.sub(r"\s+", " ", _nl32_patch_blob(pdf_bytes))
    has_context = any(x in blob for x in ["nl-32", "nl 32", "nl32", "downgrad", "original grade", "current grade"])
    nil_patterns = [
        r"\bn\s*\.\s*i\s*\.\s*l\b", r"\bnil\b", r"\bn\s*\.\s*a\s*\.\b",
        r"not\s+applicable", r"no\s+downgrad(?:ed|e)", r"there\s+(?:are|were|is)\s+no\s+downgrad",
    ]
    return bool(has_context and any(re.search(p, blob, re.I) for p in nil_patterns))


def _dedupe_instruments(items):
    out, seen = [], set()
    for inst in items or []:
        if not isinstance(inst, dict):
            continue
        name = _normalise(inst.get("instrument_name"))
        amount = inst.get("amount")
        dop = _normalise(inst.get("date_of_purchase"))
        curr = _normalise(inst.get("current_grade"))
        if not name and amount is None:
            continue
        key = (name, str(amount), dop, curr)
        if key in seen:
            continue
        seen.add(key)
        out.append(inst)
    return out


def _merge_extraction_data(primary: dict, secondary: dict) -> dict:
    if not primary:
        primary = _empty_nl32_data()
    if not secondary:
        return primary
    primary.setdefault("meta", {})
    primary["meta"].update({k: v for k, v in (secondary.get("meta") or {}).items() if v})
    for sec in ("during_quarter", "as_on_date"):
        primary.setdefault(sec, [])
        primary[sec].extend(secondary.get(sec, []) or [])
        primary[sec] = _dedupe_instruments(primary[sec])
    primary.setdefault("raw", {"during_quarter": [], "as_on_date": []})
    return primary


def _collect_tables(pdf_bytes: bytes):
    """Robust multi-strategy table collection. Keeps original intent but is less strict."""
    results = []
    if not pdfplumber:
        return results
    settings_list = [
        {"vertical_strategy": "lines", "horizontal_strategy": "lines", "intersection_tolerance": 6},
        {"vertical_strategy": "text", "horizontal_strategy": "lines", "snap_tolerance": 4, "join_tolerance": 4},
        {"vertical_strategy": "lines", "horizontal_strategy": "text", "snap_tolerance": 4, "join_tolerance": 4},
        {"vertical_strategy": "text", "horizontal_strategy": "text", "snap_tolerance": 4, "join_tolerance": 4},
    ]
    def score(table):
        joined = " ".join(str(c or "") for r in (table or []) for c in (r or [])).lower()
        s = min(len(table or []), 30) + max((len(r or []) for r in (table or [])), default=0)
        for kw in ["downgrad", "instrument", "security", "rating", "original grade", "current grade", "date of purchase", "downgrade date", "amount"]:
            if kw in joined:
                s += 4
        return s
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            for pi, page in enumerate(pdf.pages):
                candidates, seen = [], set()
                for st in settings_list:
                    try:
                        for tbl in page.extract_tables(st) or []:
                            rows = [r for r in (tbl or []) if r and any(not _is_blank_cell(c) for c in r)]
                            if not rows:
                                continue
                            sig = tuple(tuple(str(c or '').strip() for c in r) for r in rows[:8])
                            if sig in seen:
                                continue
                            seen.add(sig)
                            candidates.append(rows)
                    except Exception:
                        continue
                candidates.sort(key=score, reverse=True)
                for tbl in candidates[:5]:
                    if score(tbl) >= 6:
                        results.append((pi, tbl))
    except Exception as e:
        log.warning("_collect_tables error: %s", e)
    return results


def _find_col_map(header_row):
    name_kw    = ["instrument", "security", "name", "isin", "description", "particular"]
    coi_kw     = ["coi", "category", "class of investment", "investment category"]
    amount_kw  = ["amount", "amt", "value", "book value", "rs.", "inr", "lakhs"]
    dop_kw     = ["date of purchase", "purchase date", "date of acquisition", "acquisition", "dop"]
    agency_kw  = ["rating agency", "agency", "credit rating", "cra"]
    orig_kw    = ["original grade", "original rating", "old grade", "previous grade", "original"]
    curr_kw    = ["current grade", "current rating", "revised grade", "present grade", "current"]
    ddown_kw   = ["downgrade date", "date of downgrade", "downgraded on", "downgrade"]
    remarks_kw = ["remarks", "remark", "comment"]
    col_map = {}
    for ci, cell in enumerate(header_row or []):
        t = _normalise(cell)
        if not t:
            continue
        if any(k in t for k in name_kw) and "instrument_name" not in col_map: col_map["instrument_name"] = ci
        elif any(k in t for k in coi_kw) and "coi" not in col_map: col_map["coi"] = ci
        elif any(k in t for k in amount_kw) and "amount" not in col_map: col_map["amount"] = ci
        elif any(k in t for k in dop_kw) and "date_of_purchase" not in col_map: col_map["date_of_purchase"] = ci
        elif any(k in t for k in agency_kw) and "rating_agency" not in col_map: col_map["rating_agency"] = ci
        elif any(k in t for k in orig_kw) and "original_grade" not in col_map: col_map["original_grade"] = ci
        elif any(k in t for k in curr_kw) and "current_grade" not in col_map: col_map["current_grade"] = ci
        elif any(k in t for k in ddown_kw) and "downgrade_date" not in col_map: col_map["downgrade_date"] = ci
        elif any(k in t for k in remarks_kw) and "remarks" not in col_map: col_map["remarks"] = ci
    return col_map


def _positional_row_to_instrument(row):
    cells = [str(c or "").replace("\n", " ").strip() for c in (row or [])]
    cells = [c for c in cells if c not in ("", "-", "--")]
    if not cells or _is_nil_row(cells):
        return None
    joined = " ".join(cells)
    if _match_any(joined, ["instrument name", "rating agency", "original grade", "current grade", "name of insurer", "registration number"]):
        return None
    if cells and re.match(r"^\d+\.?$", cells[0]):
        cells = cells[1:]
    date_re = re.compile(r"\d{1,2}[-/][A-Za-z]{3}[-/]\d{2,4}|\d{1,2}[-/]\d{1,2}[-/]\d{2,4}")
    amount_idx, amount_val = None, None
    for i, c in enumerate(cells):
        if date_re.search(c):
            continue
        num = clean_number(c)
        if num is not None and re.search(r"\d", c):
            amount_idx, amount_val = i, num
            break
    if amount_idx is None:
        return None
    left, right = cells[:amount_idx], cells[amount_idx+1:]
    coi, name = None, ""
    for i in range(len(left)-1, -1, -1):
        if re.match(r"^[A-Z0-9]{2,8}$", left[i].upper()):
            coi = left[i]
            name = " ".join(left[:i]).strip()
            break
    if not name:
        name = " ".join(left).strip() or joined[:100]
    dates = []
    for c in right + left:
        m = date_re.search(c)
        if m:
            dates.append(m.group(0))
    inst = _empty_instrument()
    inst["instrument_name"] = name
    inst["coi"] = coi
    inst["amount"] = amount_val
    if dates:
        inst["date_of_purchase"] = dates[0]
        if len(dates) > 1:
            inst["downgrade_date"] = dates[-1]
    tail = " ".join(right)
    toks = tail.split()
    agencies = [t for t in toks if re.match(r"^[A-Z&]{3,}$", t.upper())]
    grades = [t for t in toks if re.match(r"^[A-Z0-9+\-/()]{1,8}$", t.upper())]
    if agencies: inst["rating_agency"] = agencies[0]
    if grades:
        inst["original_grade"] = grades[0]
        if len(grades) > 1: inst["current_grade"] = grades[1]
    return inst if inst.get("instrument_name") and inst.get("amount") is not None else None


def _extract_from_text_lines(pages, data):
    section = None
    date_re = re.compile(r"\d{1,2}[-/][A-Za-z]{3}[-/]\d{2,4}|\d{1,2}[-/]\d{1,2}[-/]\d{2,4}", re.I)
    amount_re = re.compile(r"(?<![A-Za-z])(\(?\d{1,3}(?:,\d{2,3})+(?:\.\d+)?\)?|\(?\d+\.\d+\)?)(?!\s*%)")
    coi_re = re.compile(r"^(?=.*[A-Z])[A-Z0-9]{2,8}$")
    def parse_line(line):
        raw = re.sub(r"\s+", " ", str(line or "").replace("\u00a0", " ")).strip()
        if not raw or _match_any(raw, ["instrument name", "rating agency", "original grade", "current grade", "page "]):
            return None
        raw = re.sub(r"^\d+[\.)]?\s+", "", raw)
        for m in amount_re.finditer(raw):
            right = raw[m.end():]
            md = date_re.search(right)
            if not md or md.start() > 100:
                continue
            left = raw[:m.start()].strip()
            left_tokens = [t for t in left.split() if t not in ("-", "--")]
            if not left_tokens:
                continue
            coi, name = None, ""
            for i in range(len(left_tokens)-1, -1, -1):
                if coi_re.match(left_tokens[i].upper()):
                    coi = left_tokens[i]
                    name = " ".join(left_tokens[:i]).strip()
                    break
            if not name:
                name = " ".join(left_tokens).strip()
            if not name:
                continue
            inst = _empty_instrument()
            inst["instrument_name"] = name
            inst["coi"] = coi
            inst["amount"] = clean_number(m.group(1))
            inst["date_of_purchase"] = md.group(0)
            after = right[md.end():]
            dates2 = date_re.findall(after)
            if dates2: inst["downgrade_date"] = dates2[-1]
            toks = re.sub(date_re, " ", after).split()
            agencies = [t for t in toks if re.match(r"^[A-Z&]{3,}$", t.upper())]
            grades = [t for t in toks if re.match(r"^[A-Z0-9+\-/()]{1,8}$", t.upper())]
            if agencies: inst["rating_agency"] = agencies[0]
            if grades:
                inst["original_grade"] = grades[0]
                if len(grades) > 1: inst["current_grade"] = grades[1]
            return inst
        return None
    for lines in pages:
        for line in lines:
            t = _normalise(line)
            if _is_section_during(t):
                section = "during"; continue
            if _is_section_as_on(t):
                section = "as_on"; continue
            if _match_any(t, ["nil", "n i l", "no downgraded", "no downgrade", "not applicable"]):
                continue
            if section is None and _match_any(t, ["nl-32", "statement of downgraded", "downgraded investments"]):
                section = "as_on"; continue
            if section is None:
                continue
            inst = parse_line(line)
            if inst:
                (data["during_quarter"] if section == "during" else data["as_on_date"]).append(inst)


def extract_nl32_from_pdf(pdf_bytes: bytes, company_key: str = None) -> dict:
    data = _empty_nl32_data()
    data["meta"]["nil_disclosure"] = _has_nil_disclosure(pdf_bytes)
    pages_text = _extract_text_lines(pdf_bytes)
    tables_with_page = _collect_tables(pdf_bytes)
    for line in (pages_text[0] if pages_text else [])[:20]:
        t = _normalise(line)
        if "statement as on" in t or "as on:" in t or "as at" in t: data["meta"]["statement_date"] = line.strip()
        if "registration number" in t:
            m = re.search(r"registration\s+number\s*[:\-]?\s*(\d+)", t)
            if m: data["meta"]["registration_number"] = m.group(1)
        if "name of the insurer" in t:
            data["meta"]["insurer_name"] = re.sub(r"name of the insurer\s*[:\-]?\s*", "", t, flags=re.I).strip()
    current_section, col_map = None, {}
    for _pi, table in tables_with_page:
        for row_idx, row in enumerate(table):
            if not row or all(_is_blank_cell(c) for c in row): continue
            if _is_nil_row(row): data["meta"]["nil_disclosure"] = True; continue
            sec = _detect_section_from_row(row)
            if sec: current_section = sec; continue
            joined = " ".join(str(c or "") for c in row)
            if _match_any(joined, ["instrument", "security", "rating agency", "original grade", "current grade", "date of purchase", "downgrade date"]):
                candidates = [row]
                if row_idx + 1 < len(table):
                    nxt = table[row_idx+1] or []
                    candidates.append([(str(row[i] if i < len(row) else "") + " " + str(nxt[i] if i < len(nxt) else "")).strip() for i in range(max(len(row), len(nxt)))])
                best = {}
                for cand in candidates:
                    cm = _find_col_map(cand)
                    if len(cm) > len(best): best = cm
                if len(best) >= 2: col_map = best
                continue
            if current_section is None: current_section = "as_on"
            if _is_noise_row(row): continue
            inst = _row_to_instrument(row, col_map) if col_map else None
            if inst is None: inst = _positional_row_to_instrument(row)
            if inst is None: continue
            target = data["during_quarter"] if current_section == "during" else data["as_on_date"]
            target.append(inst)
    td = _empty_nl32_data()
    _extract_from_text_lines(pages_text, td)
    data = _merge_extraction_data(data, td)
    data["during_quarter"] = _dedupe_instruments(data.get("during_quarter", []))
    data["as_on_date"] = _dedupe_instruments(data.get("as_on_date", []))
    data.setdefault("raw", {"during_quarter": [], "as_on_date": []})
    data["raw"]["during_quarter"] = copy.deepcopy(data["during_quarter"])
    data["raw"]["as_on_date"] = copy.deepcopy(data["as_on_date"])
    log.info("Extracted  DQ=%d  AOD=%d  [%s]", len(data["during_quarter"]), len(data["as_on_date"]), company_key or "unknown")
    return _apply_company_post_fixes(data, company_key)


def extract_from_pdf(pdf_bytes: bytes, company_key: str = None) -> dict:
    return extract_nl32_from_pdf(pdf_bytes, company_key)


def _count_vals(data: dict) -> int:
    if not data:
        return 0
    return len(data.get("during_quarter", [])) + len(data.get("as_on_date", []))


def _results_from_log(log: dict, quarter: str, year: int, quarter_info: str, year_info: str) -> list:
    results = []
    for key, entry in log.items():
        if (entry.get("status") in ("success", "partial") and entry.get("quarter") == quarter and entry.get("year") == year and entry.get("data")):
            company_key = entry.get("company_key") or key
            if isinstance(company_key, str) and "_Q" in company_key:
                company_key = company_key.split("_")[-1]
            meta = get_company_meta(company_key)
            results.append({"company_key": company_key, "company_meta": meta, "quarter": quarter, "year": year, "year_info": year_info, "pdf_path": entry.get("filename", ""), "data": entry["data"]})
    return results


def _find_nl32_section_pages(pdf_bytes: bytes, keywords: list, min_matches: int):
    if not pdfplumber:
        return None
    try:
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
            pages_text = [(i, pdf.pages[i].extract_text() or "") for i in range(len(pdf.pages))]
    except Exception:
        return None
    def n(s): return re.sub(r"\s+", " ", (s or "").upper()).strip()
    def score(txt):
        t = n(txt); s = 0
        if re.search(r"\bFORM\s+NL[-\s]?32\b|\bNL[-\s]?32\b", t): s += 15
        if "DOWNGRADED" in t: s += 8
        if "STATEMENT OF DOWNGRADED" in t: s += 10
        for kw in ("INSTRUMENT", "RATING", "ORIGINAL GRADE", "CURRENT GRADE", "DATE OF PURCHASE", "DOWNGRADE DATE", "AS ON DATE", "DURING THE QUARTER"):
            if kw in t: s += 3
        if any(x in t for x in ("TABLE OF CONTENTS", "INDEX", "CONTENTS", "PAGE NO", "PAGE NUMBER")): s -= 12
        return s
    candidates = [(i, score(txt), n(txt)) for i, txt in pages_text if score(txt) >= max(10, int(min_matches or 4)*3)]
    if not candidates: return None
    candidates.sort(key=lambda x: (x[1], "ORIGINAL GRADE" in x[2], "CURRENT GRADE" in x[2]), reverse=True)
    start = candidates[0][0]
    end = start
    other_re = re.compile(r"FORM\s+NL[-\s]?(\d+)|\bNL[-\s]?(\d+)\b", re.I)
    for i, txt in pages_text[start+1:]:
        t = n(txt)
        if any(((m.group(1) or m.group(2) or "") != "32") for m in other_re.finditer(txt)):
            break
        if score(txt) >= 8 or any(x in t for x in ("INSTRUMENT", "ORIGINAL GRADE", "CURRENT GRADE", "DOWNGRADE DATE", "RATING AGENCY")):
            end = i
        else:
            break
    return (start, end)
# ============================================================================
