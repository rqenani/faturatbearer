#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import base64
import csv
import io
import json
import os
import re
import sqlite3
from datetime import datetime, date
from functools import wraps

import requests
from flask import Flask, jsonify, render_template, request, send_file, session, redirect, url_for
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.utils import get_column_letter
from werkzeug.security import check_password_hash, generate_password_hash
from cryptography.fernet import Fernet

try:
    import fitz  # PyMuPDF
except Exception:
    fitz = None


BASE_URL = "https://efiskalizimi-app.tatime.gov.al"
API_BASE = f"{BASE_URL}/alimc/api"

app = Flask(__name__)

APP_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.getenv("RAILWAY_VOLUME_MOUNT_PATH") or os.path.join(APP_DIR, "data")
DB_PATH = os.path.join(DATA_DIR, "selfcare_tokens.sqlite3")
FERNET_KEY_PATH = os.path.join(DATA_DIR, "secret.key")

DEFAULT_USERNAME = "rubin"
DEFAULT_PASSWORD_HASH = "pbkdf2:sha256:1000000$LU3LgtRRc8jHGa9K$0dce93c607dc1d1179287d806ce8faed9c0052befdea0a6f9e58d1db5bb26fde"

os.makedirs(DATA_DIR, exist_ok=True)

_session_key_path = os.path.join(DATA_DIR, "flask_session.key")
if not os.path.exists(_session_key_path):
    with open(_session_key_path, "wb") as f:
        f.write(os.urandom(32))
with open(_session_key_path, "rb") as f:
    app.secret_key = f.read()


EXPORT_COLUMNS = [
    ("lloji", "Lloji"),
    ("id", "ID SelfCare"),
    ("nr_fature", "Nr. faturës"),
    ("data", "Data"),
    ("data_regjistrim", "Data regjistrim"),
    ("nivf_fic", "NIVF / FIC"),
    ("nslf_iic", "NSLF / IIC"),
    ("monedha", "Monedha"),
    ("kursi", "Kursi"),
    ("shites_nipt", "NIPT shitësi"),
    ("shites_emri", "Shitësi"),
    ("bleres_nipt", "NIPT blerësi"),
    ("bleres_emri", "Blerësi"),
    ("total_pa_tvsh_fature", "Total pa TVSH fature"),
    ("tvsh_fature", "TVSH fature"),
    ("total_fature", "Total fature"),
    ("artikull_kodi", "Kodi artikullit"),
    ("artikull_emri", "Artikulli / Përshkrimi"),
    ("njesia", "Njësia"),
    ("sasia", "Sasia"),
    ("cmimi_pa_tvsh", "Çmimi pa TVSH"),
    ("cmimi_me_tvsh", "Çmimi me TVSH"),
    ("vlera_pa_tvsh", "Vlera pa TVSH"),
    ("tvsh_norma", "Norma TVSH"),
    ("tvsh_vlera", "Vlera TVSH"),
    ("vlera_me_tvsh", "Vlera me TVSH"),
    ("business_unit", "Njësi biznesi"),
    ("tcr", "TCR"),
    ("operator", "Operator"),
    ("e_invoice", "E-faturë"),
    ("issued_by_scp", "Nga SCP"),
    ("pdf_parse_note", "Shënim PDF parser"),
]


def now_iso():
    return datetime.now().isoformat(timespec="seconds")


def get_fernet():
    if not os.path.exists(FERNET_KEY_PATH):
        with open(FERNET_KEY_PATH, "wb") as f:
            f.write(Fernet.generate_key())

    with open(FERNET_KEY_PATH, "rb") as f:
        return Fernet(f.read().strip())


def encrypt_text(value: str) -> str:
    return get_fernet().encrypt((value or "").encode("utf-8")).decode("utf-8")


def decrypt_text(value: str) -> str:
    if not value:
        return ""
    return get_fernet().decrypt(value.encode("utf-8")).decode("utf-8")


def db():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def add_column_if_missing(conn, table, col, ddl):
    cols = [r["name"] for r in conn.execute(f"PRAGMA table_info({table})").fetchall()]
    if col not in cols:
        conn.execute(f"ALTER TABLE {table} ADD COLUMN {ddl}")


def init_db():
    conn = db()
    cur = conn.cursor()

    cur.execute("""
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL,
            password_hash TEXT NOT NULL,
            created_at TEXT NOT NULL
        )
    """)

    # Migrations për V5.
    for col, ddl in [
        ("full_name", "full_name TEXT DEFAULT ''"),
        ("role", "role TEXT DEFAULT 'user'"),
        ("subscription_type", "subscription_type TEXT DEFAULT 'trial'"),
        ("subscription_status", "subscription_status TEXT DEFAULT 'active'"),
        ("subscription_start", "subscription_start TEXT DEFAULT ''"),
        ("subscription_end", "subscription_end TEXT DEFAULT ''"),
        ("company_limit", "company_limit INTEGER DEFAULT 3"),
        ("is_active", "is_active INTEGER DEFAULT 1"),
        ("updated_at", "updated_at TEXT DEFAULT ''"),
    ]:
        add_column_if_missing(conn, "users", col, ddl)

    cur.execute("""
        CREATE TABLE IF NOT EXISTS companies (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nipt TEXT NOT NULL,
            name TEXT NOT NULL,
            token_enc TEXT NOT NULL,
            notes TEXT DEFAULT '',
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL
        )
    """)
    add_column_if_missing(conn, "companies", "user_id", "user_id INTEGER DEFAULT 1")

    row = cur.execute("SELECT id FROM users WHERE username = ?", (DEFAULT_USERNAME,)).fetchone()
    if not row:
        cur.execute("""
            INSERT INTO users (
                username, password_hash, full_name, role, subscription_type,
                subscription_status, subscription_start, subscription_end,
                company_limit, is_active, created_at, updated_at
            )
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            DEFAULT_USERNAME, DEFAULT_PASSWORD_HASH, "Rubin Qenani", "admin", "lifetime",
            "active", date.today().isoformat(), "", 999, 1, now_iso(), now_iso()
        ))
    else:
        # Siguro që Rubin mbetet admin.
        cur.execute("""
            UPDATE users
            SET role='admin', subscription_type='lifetime', subscription_status='active',
                company_limit=999, is_active=1
            WHERE username=?
        """, (DEFAULT_USERNAME,))

    conn.commit()
    conn.close()


init_db()


def user_to_dict(row, include_private=False):
    out = {
        "id": row["id"],
        "username": row["username"],
        "full_name": row["full_name"] or "",
        "role": row["role"] or "user",
        "subscription_type": row["subscription_type"] or "trial",
        "subscription_status": row["subscription_status"] or "active",
        "subscription_start": row["subscription_start"] or "",
        "subscription_end": row["subscription_end"] or "",
        "company_limit": row["company_limit"] if row["company_limit"] is not None else 3,
        "is_active": bool(row["is_active"]),
        "created_at": row["created_at"],
        "updated_at": row["updated_at"] or "",
    }
    return out


def get_user(user_id=None):
    uid = user_id or session.get("user_id")
    if not uid:
        return None
    conn = db()
    row = conn.execute("SELECT * FROM users WHERE id = ?", (uid,)).fetchone()
    conn.close()
    return row


def subscription_valid(row):
    if not row:
        return False, "Përdoruesi nuk ekziston."
    if not bool(row["is_active"]):
        return False, "Përdoruesi është i çaktivizuar."
    if (row["subscription_status"] or "") != "active":
        return False, "Abonimi nuk është aktiv."
    if (row["subscription_type"] or "") == "lifetime":
        return True, ""
    end = (row["subscription_end"] or "").strip()
    if end:
        try:
            end_date = datetime.strptime(end[:10], "%Y-%m-%d").date()
            if end_date < date.today():
                return False, "Abonimi ka skaduar."
        except Exception:
            pass
    return True, ""


def login_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        if not session.get("logged_in"):
            if request.path.startswith("/api/"):
                return jsonify({"ok": False, "error": "Nuk je loguar në program."}), 401
            return redirect(url_for("login_page"))

        row = get_user()
        ok, msg = subscription_valid(row)
        if not ok:
            session.clear()
            if request.path.startswith("/api/"):
                return jsonify({"ok": False, "error": msg}), 403
            return redirect(url_for("login_page"))

        return fn(*args, **kwargs)
    return wrapper


def admin_required(fn):
    @wraps(fn)
    def wrapper(*args, **kwargs):
        row = get_user()
        if not row or row["role"] != "admin":
            return jsonify({"ok": False, "error": "Vetëm admini mund ta bëjë këtë veprim."}), 403
        return fn(*args, **kwargs)
    return wrapper


def company_to_dict(row, include_token=False):
    out = {
        "id": row["id"],
        "user_id": row["user_id"],
        "nipt": row["nipt"],
        "name": row["name"],
        "notes": row["notes"] or "",
        "created_at": row["created_at"],
        "updated_at": row["updated_at"],
    }
    if include_token:
        try:
            out["token"] = decrypt_text(row["token_enc"])
        except Exception:
            out["token"] = ""
    return out


def make_headers(token: str, content_type: str = "application/json") -> dict:
    token = (token or "").strip().replace("Bearer ", "").strip()
    return {
        "Authorization": f"Bearer {token}",
        "Content-Type": content_type,
        "Accept": "application/json, text/plain, */*",
        "lang": "AL",
        "Origin": BASE_URL,
        "Referer": f"{BASE_URL}/self-care/",
        "User-Agent": "Mozilla/5.0",
        "X-Skip-Interceptor": "true",
    }


def selfcare_error(response: requests.Response):
    if response.status_code == 403:
        return {"ok": False, "error": "403: Token-i ka skaduar ose nuk ka autorizim. Bëj login te SelfCare dhe merr token të ri."}, 403
    if response.status_code != 200:
        return {
            "ok": False,
            "error": f"SelfCare ktheu status {response.status_code}",
            "response": response.text[:3000],
        }, response.status_code
    return None


def build_tables_payload(entity: str, date_from: str, date_to: str, page: int, per_page: int) -> dict:
    date_value = f"{date_from}-{date_to}" if date_to else f"{date_from}-"
    return {
        "entityEnum": entity,
        "page": page,
        "perPage": per_page,
        "sortParams": None,
        "exactFilter": None,
        "filterAllValue": None,
        "filterColumnDataList": [
            {
                "name": "IVS_ISSUE_DATETIME",
                "value": date_value,
                "valueList": None,
                "exactFilterValue": False,
            }
        ],
    }


def post_selfcare_tables(token: str, payload: dict) -> dict:
    r = requests.post(f"{API_BASE}/tables", headers=make_headers(token, "application/json"), json=payload, timeout=60)
    err = selfcare_error(r)
    if err:
        raise RuntimeError(err[0]["error"])
    return r.json()


def post_selfcare_detail(token: str, entity: str, invoice_id: str) -> dict:
    payload = {"entityEnum": entity, "itemId": str(invoice_id), "redirectedEntityPk": "null"}
    r = requests.post(
        f"{API_BASE}/tableRows",
        headers=make_headers(token, "application/x-www-form-urlencoded;charset=UTF-8"),
        data=payload,
        timeout=60,
    )
    err = selfcare_error(r)
    if err:
        raise RuntimeError(err[0]["error"])
    return r.json()


def find_rows(obj):
    if isinstance(obj, list):
        all_rows = []
        if obj and isinstance(obj[0], dict) and "tableRowCells" in obj[0]:
            all_rows.extend(obj)
        for item in obj:
            all_rows.extend(find_rows(item))
        return dedupe_rows(all_rows)

    if isinstance(obj, dict):
        rows = []
        if "tableRowCells" in obj:
            rows.append(obj)
        for val in obj.values():
            if isinstance(val, (dict, list)):
                rows.extend(find_rows(val))
        return dedupe_rows(rows)
    return []


def dedupe_rows(rows):
    unique, seen = [], set()
    for row in rows:
        cells = row.get("tableRowCells", []) or []
        key = row.get("id") or json.dumps([(c.get("columnName"), c.get("value")) for c in cells[:8]], sort_keys=True)
        if key not in seen:
            seen.add(key)
            unique.append(row)
    return unique


def cell_map(row: dict) -> dict:
    out = {}
    for cell in row.get("tableRowCells", []) or []:
        name = cell.get("columnName")
        if not name:
            continue
        value = cell.get("value")
        display = cell.get("valueDisplay")
        out[name] = display if display not in (None, "") else value
    return out


def pick(cells: dict, exact=None, contains=None):
    exact = exact or []
    contains = contains or []
    for key in exact:
        if key in cells and cells.get(key) not in (None, ""):
            return cells.get(key)
    for key, val in cells.items():
        ku = str(key).upper()
        if val in (None, ""):
            continue
        if any(term.upper() in ku for term in contains):
            return val
    return None


def parse_header_from_cells(c: dict, entity: str = "") -> dict:
    return {
        "lloji": "Shitje" if entity == "SALES_INVOICE" else "Blerje" if entity == "PURCHASE_INVOICE" else entity,
        "id": pick(c, ["IVS_ID", "IVP_ID"], ["_ID"]),
        "data": pick(c, ["IVS_ISSUE_DATETIME", "IVP_ISSUE_DATETIME"], ["ISSUE_DATETIME"]),
        "data_regjistrim": pick(c, ["IVS_INPUT_CREATION_DATE", "IVP_INPUT_CREATION_DATE"], ["INPUT_CREATION_DATE", "CREATION_DATE"]),
        "nr_fature": pick(c, ["IVS_INVOICE_ORDER_NUMBER", "IVP_INVOICE_ORDER_NUMBER"], ["INVOICE_ORDER_NUMBER", "ORDER_NUMBER"]),
        "nslf_iic": pick(c, ["IVS_IIC", "IVP_IIC"], ["IIC", "NSLF"]),
        "nivf_fic": pick(c, ["IVS_FIC", "IVP_FIC"], ["FIC", "NIVF"]),
        "shites_nipt": pick(c, ["IVS_SELLER_ID_NUM", "IVP_SELLER_ID_NUM"], ["SELLER_ID_NUM", "SELLER_TIN"]),
        "shites_emri": pick(c, ["IVS_SELLER_NAME", "IVP_SELLER_NAME"], ["SELLER_NAME"]),
        "bleres_nipt": pick(c, ["IVS_BUYER_ID_NUM", "IVP_BUYER_ID_NUM"], ["BUYER_ID_NUM", "BUYER_TIN"]),
        "bleres_emri": pick(c, ["IVS_BUYER_NAME", "IVP_BUYER_NAME"], ["BUYER_NAME"]),
        "monedha": pick(c, ["IVS_CURRENCY_CODE", "IVP_CURRENCY_CODE", "CURRENCY_CODE"], ["CURRENCY", "MONEDHA"]),
        "kursi": pick(c, ["IVS_EXCHANGE_RATE", "IVP_EXCHANGE_RATE", "EXCHANGE_RATE"], ["EXCHANGE_RATE", "KURS"]),
        "total_pa_tvsh_fature": pick(c, ["IVS_TOTAL_PRICE_WITHOUT_VAT", "IVP_TOTAL_PRICE_WITHOUT_VAT"], ["TOTAL_PRICE_WITHOUT_VAT"]),
        "tvsh_fature": pick(c, ["IVS_TOTAL_VAT_AMOUNT", "IVP_TOTAL_VAT_AMOUNT"], ["TOTAL_VAT_AMOUNT"]),
        "total_fature": pick(c, ["IVS_TOTAL_PRICE", "IVP_TOTAL_PRICE"], ["TOTAL_PRICE"]),
        "business_unit": pick(c, ["IVS_BUSINESS_UNIT_CODE", "IVP_BUSINESS_UNIT_CODE"], ["BUSINESS_UNIT"]),
        "tcr": pick(c, ["IVS_TCR_CODE", "IVP_TCR_CODE"], ["TCR_CODE"]),
        "operator": pick(c, ["IVS_OPERATOR_CODE", "IVP_OPERATOR_CODE"], ["OPERATOR_CODE"]),
        "e_invoice": pick(c, ["IVS_IS_EINVOICE", "IVP_IS_EINVOICE"], ["EINVOICE"]),
        "issued_by_scp": pick(c, ["IS_ISSUED_BY_SCP"], ["ISSUED_BY_SCP"]),
    }


def is_header_row(c: dict) -> bool:
    keys = set(c.keys())
    return bool({"IVS_ID", "IVS_FIC", "IVS_IIC", "IVP_ID", "IVP_FIC", "IVP_IIC"} & keys)


def looks_like_item_row(c: dict) -> bool:
    if is_header_row(c):
        return False
    keys = " ".join(c.keys()).upper()
    signals = ["ITEM", "ARTIK", "ARTICLE", "GOOD", "SERVICE", "DESCRIPTION", "QUANTITY", "QTY", "UNIT_PRICE", "VAT_RATE", "VATAMOUNT", "IIL_", "IIS_", "LINE"]
    return any(sig in keys for sig in signals)


def parse_item_from_cells(c: dict) -> dict:
    return {
        "artikull_kodi": pick(c, ["IIS_CODE", "IIL_CODE", "ITEM_CODE", "PRODUCT_CODE"], ["ITEM_CODE", "PRODUCT_CODE", "CODE"]),
        "artikull_emri": pick(c, ["IIS_NAME", "IIL_NAME", "ITEM_NAME", "PRODUCT_NAME", "SERVICE_NAME", "DESCRIPTION"], ["ITEM_NAME", "PRODUCT_NAME", "SERVICE_NAME", "DESCRIPTION", "DESC"]),
        "njesia": pick(c, ["IIS_UNIT", "IIL_UNIT", "UNIT", "MEASUREMENT_UNIT"], ["UNIT"]),
        "sasia": pick(c, ["IIS_QUANTITY", "IIL_QUANTITY", "QUANTITY", "QTY"], ["QUANTITY", "QTY"]),
        "cmimi_pa_tvsh": pick(c, ["UNIT_PRICE_WITHOUT_VAT", "PRICE_WITHOUT_VAT", "UNIT_PRICE"], ["UNIT_PRICE", "PRICE_WITHOUT"]),
        "cmimi_me_tvsh": pick(c, ["UNIT_PRICE_WITH_VAT", "PRICE_WITH_VAT"], ["PRICE_WITH_VAT"]),
        "vlera_pa_tvsh": pick(c, ["TOTAL_PRICE_WITHOUT_VAT", "TOTAL_WITHOUT_VAT", "AMOUNT_WITHOUT_VAT"], ["TOTAL_PRICE_WITHOUT_VAT", "AMOUNT_WITHOUT"]),
        "tvsh_norma": pick(c, ["VAT_RATE"], ["VAT_RATE"]),
        "tvsh_vlera": pick(c, ["VAT_AMOUNT"], ["VAT_AMOUNT"]),
        "vlera_me_tvsh": pick(c, ["TOTAL_PRICE_WITH_VAT", "TOTAL_PRICE", "TOTAL_AMOUNT"], ["TOTAL_PRICE", "TOTAL_AMOUNT"]),
    }


def parse_invoice_row(row: dict, entity: str) -> dict:
    header = parse_header_from_cells(cell_map(row), entity)
    buttons = []
    for btn in row.get("tableButtons", []) or []:
        if btn.get("code"):
            buttons.append(btn.get("code"))
    header["buttons"] = buttons
    return header


def parse_detail(raw: dict, entity: str):
    rows = find_rows(raw)
    header, items = {}, []

    for row in rows:
        c = cell_map(row)
        if is_header_row(c):
            parsed = parse_header_from_cells(c, entity)
            header.update({k: v for k, v in parsed.items() if v not in (None, "")})
        elif looks_like_item_row(c):
            item = parse_item_from_cells(c)
            if any(v not in (None, "") for v in item.values()):
                items.append(item)

    if not header and isinstance(raw, dict) and "tableRowCells" in raw:
        header = parse_invoice_row(raw, entity)

    return header, items


def fetch_pdf_bytes(token: str, entity: str, invoice_id: str) -> bytes:
    payload = {"entityEnum": entity, "type": "BUTTON_GENPDF", "id": str(invoice_id), "columnDataList": [], "language": "AL"}
    r = requests.post(f"{API_BASE}/tableButtonAction", headers=make_headers(token, "application/json"), json=payload, timeout=90)

    err = selfcare_error(r)
    if err:
        raise RuntimeError(err[0]["error"])

    content_type = (r.headers.get("content-type") or "").lower()
    if "application/pdf" in content_type or r.content[:4] == b"%PDF":
        return r.content

    data = r.json()
    pdf_b64 = data.get("pdfFile") or data.get("file") or data.get("content")
    if not pdf_b64:
        raise RuntimeError("PDF response nuk kishte pdfFile.")
    return base64.b64decode(pdf_b64)


def pdf_text_from_bytes(pdf_bytes: bytes) -> str:
    if fitz is None:
        raise RuntimeError("Mungon PyMuPDF. Ekzekuto: pip install PyMuPDF")
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    return "\n".join(page.get_text("text", sort=True) for page in doc)


def normalize_number_text(x):
    if x is None:
        return ""
    return str(x).strip().replace(",", ".")


def regex_find(pattern: str, text: str, flags=re.I | re.S):
    m = re.search(pattern, text, flags)
    return m.group(1).strip() if m else None


def after_label(text: str, label: str):
    idx = text.lower().find(label.lower())
    if idx < 0:
        return None
    tail = text[idx + len(label):].replace("\r", "\n")
    for line in [x.strip(": ").strip() for x in tail.splitlines()[:8]]:
        if line:
            return line
    return None


def parse_pdf_header_from_text(text: str):
    header = {}

    nslf = regex_find(r"Numri i sigurisë së lëshuesit të faturës\s*\(NSLF\)\s*:?\s*([A-Z0-9]+)", text)
    nivf = regex_find(r"Numri identifikues të veçantë të faturës\s*\(NIVF\)\s*:?\s*([a-f0-9-]{20,})", text)
    if nslf:
        header["nslf_iic"] = nslf
    if nivf:
        header["nivf_fic"] = nivf

    for label, key in [
        ("Data dhe ora e lëshimit të faturës", "data"),
        ("Numri i Faturës", "nr_fature"),
        ("Operatori", "operator"),
        ("Kodin e vendit të ushtrimit të veprimtarisë", "business_unit"),
    ]:
        val = after_label(text, label)
        if val and len(val) < 80:
            header[key] = val

    currency = regex_find(r"Totali\s+per\s+tu\s+paguar\s*\(([A-Z]{3})\)", text) or regex_find(r"Sasi\s*\(([A-Z]{3})\)", text)
    if currency:
        header["monedha"] = currency.upper()

    kursi = regex_find(r"(?:Kursi|Kursi i k[eë]mbimit|Exchange rate)[^\d]{0,40}(\d+(?:[.,]\d+)?)", text)
    if kursi:
        header["kursi"] = normalize_number_text(kursi)
    elif header.get("monedha") == "LEK":
        header["kursi"] = "1"

    total = regex_find(r"Totali\s+per\s+tu\s+paguar\s*\([A-Z]{3}\)\s*([0-9]+(?:[.,][0-9]+)?)", text)
    if total:
        header["total_fature"] = normalize_number_text(total)

    vlera_pa = regex_find(r"Vlera\s+pa\s+TVSH\s+([0-9]+(?:[.,][0-9]+)?)", text)
    if vlera_pa:
        header["total_pa_tvsh_fature"] = normalize_number_text(vlera_pa)

    tvsh = regex_find(r"Vlera\s+totale\s+e\s+TVSH-së\s+([0-9]+(?:[.,][0-9]+)?)", text)
    if tvsh:
        header["tvsh_fature"] = normalize_number_text(tvsh)

    return header


def parse_pdf_items_from_text(text: str):
    items = []
    lines = [ln.rstrip() for ln in text.splitlines() if ln.strip()]

    # Shembull i PDF:
    # Konsulence Fiananciare      copë      1.00     15000.00              Pa taksë          15000.00       0         15000.00
    num = r"\d+(?:[.,]\d+)?"
    pattern = re.compile(
        rf"^\s*(?P<name>.+?)\s{2,}(?P<unit>[^\s]+)\s+"
        rf"(?P<qty>{num})\s+(?P<unit_price>{num})\s+"
        rf"(?P<vat_rate>Pa\s+taks[eë]|Pa\s+TVSH|[0-9]+(?:[.,][0-9]+)?%?)\s+"
        rf"(?P<base>{num})\s+(?P<vat>{num})\s+(?P<total>{num})\s*$",
        re.I,
    )

    for ln in lines:
        m = pattern.match(ln)
        if not m:
            continue

        name = m.group("name").strip()
        bad = ["vlera pa tvsh", "totali", "norma", "baza", "shpërndarja", "pershkrimi", "përshkrimi"]
        if any(b in name.lower() for b in bad):
            continue

        items.append({
            "artikull_kodi": "",
            "artikull_emri": name,
            "njesia": m.group("unit").strip(),
            "sasia": normalize_number_text(m.group("qty")),
            "cmimi_pa_tvsh": normalize_number_text(m.group("unit_price")),
            "cmimi_me_tvsh": "",
            "vlera_pa_tvsh": normalize_number_text(m.group("base")),
            "tvsh_norma": m.group("vat_rate").strip(),
            "tvsh_vlera": normalize_number_text(m.group("vat")),
            "vlera_me_tvsh": normalize_number_text(m.group("total")),
        })

    return items


def parse_invoice_pdf(token: str, entity: str, invoice_id: str):
    pdf_bytes = fetch_pdf_bytes(token, entity, invoice_id)
    text = pdf_text_from_bytes(pdf_bytes)
    return parse_pdf_header_from_text(text), parse_pdf_items_from_text(text), text


def build_export_rows(invoices: list, details_by_id: dict):
    export_rows = []
    for inv in invoices:
        inv_id = str(inv.get("id") or "").strip()
        detail = details_by_id.get(inv_id) or {}
        header = {**inv, **detail.get("header", {})}
        items = detail.get("items") or []

        if items:
            # Këtu bëhet ndarja: 1 faturë me 2 artikuj = 2 rreshta.
            for item in items:
                row = {k: "" for k, _ in EXPORT_COLUMNS}
                row.update(header)
                row.update(item)
                export_rows.append(row)
        else:
            row = {k: "" for k, _ in EXPORT_COLUMNS}
            row.update(header)
            export_rows.append(row)
    return export_rows


def get_invoices_from_selfcare(token, entity, date_from, date_to, page, per_page):
    payload = build_tables_payload(entity, date_from, date_to, page, per_page)
    raw = post_selfcare_tables(token, payload)
    rows = find_rows(raw)
    invoices = [parse_invoice_row(row, entity) for row in rows]
    return invoices, raw, payload


@app.get("/login")
def login_page():
    if session.get("logged_in"):
        return redirect(url_for("home"))
    return render_template("login.html")


@app.post("/login")
def login_submit():
    username = (request.form.get("username") or "").strip()
    password = request.form.get("password") or ""

    conn = db()
    row = conn.execute("SELECT * FROM users WHERE username = ?", (username,)).fetchone()
    conn.close()

    if not row or not check_password_hash(row["password_hash"], password):
        return render_template("login.html", error="Username ose password gabim.")

    ok, msg = subscription_valid(row)
    if not ok:
        return render_template("login.html", error=msg)

    session["logged_in"] = True
    session["user_id"] = row["id"]
    session["username"] = row["username"]
    session["role"] = row["role"]
    return redirect(url_for("home"))


@app.get("/logout")
def logout():
    session.clear()
    return redirect(url_for("login_page"))


@app.get("/")
@login_required
def home():
    row = get_user()
    return render_template("index.html", user=user_to_dict(row), is_admin=(row["role"] == "admin"))


@app.get("/api/me")
@login_required
def api_me():
    row = get_user()
    return jsonify({"ok": True, "user": user_to_dict(row)})


@app.get("/api/companies")
@login_required
def api_companies():
    row = get_user()
    conn = db()
    rows = conn.execute("SELECT * FROM companies WHERE user_id = ? ORDER BY updated_at DESC, id DESC", (row["id"],)).fetchall()
    conn.close()
    return jsonify({"ok": True, "companies": [company_to_dict(r) for r in rows]})


@app.get("/api/companies/<int:company_id>/token")
@login_required
def api_company_token(company_id):
    row = get_user()
    conn = db()
    company = conn.execute("SELECT * FROM companies WHERE id = ? AND user_id = ?", (company_id, row["id"])).fetchone()
    conn.close()

    if not company:
        return jsonify({"ok": False, "error": "Ndërmarrja nuk u gjet për këtë user."}), 404

    return jsonify({"ok": True, "company": company_to_dict(company, include_token=True)})


@app.post("/api/companies")
@login_required
def api_save_company():
    row = get_user()
    body = request.get_json(force=True)
    company_id = body.get("id")
    nipt = (body.get("nipt") or "").strip()
    name = (body.get("name") or "").strip() or nipt
    token = (body.get("token") or "").strip().replace("Bearer ", "").strip()
    notes = (body.get("notes") or "").strip()

    if not nipt:
        return jsonify({"ok": False, "error": "Vendos NIPT-in."}), 400
    if not token:
        return jsonify({"ok": False, "error": "Vendos Bearer token."}), 400

    conn = db()
    cur = conn.cursor()

    if company_id:
        existing = cur.execute("SELECT * FROM companies WHERE id = ? AND user_id = ?", (company_id, row["id"])).fetchone()
        if not existing:
            conn.close()
            return jsonify({"ok": False, "error": "Nuk ke të drejtë ta modifikosh këtë ndërmarrje."}), 403
    else:
        count = cur.execute("SELECT COUNT(*) AS c FROM companies WHERE user_id = ?", (row["id"],)).fetchone()["c"]
        limit = int(row["company_limit"] or 0)
        if limit >= 0 and count >= limit:
            conn.close()
            return jsonify({"ok": False, "error": f"Ke arritur limitin e ndërmarrjeve: {limit}."}), 403

    now = now_iso()
    token_enc = encrypt_text(token)

    if company_id:
        cur.execute("""
            UPDATE companies
            SET nipt=?, name=?, token_enc=?, notes=?, updated_at=?
            WHERE id=? AND user_id=?
        """, (nipt, name, token_enc, notes, now, company_id, row["id"]))
    else:
        cur.execute("""
            INSERT INTO companies (user_id, nipt, name, token_enc, notes, created_at, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
        """, (row["id"], nipt, name, token_enc, notes, now, now))

    conn.commit()
    conn.close()
    return jsonify({"ok": True})


@app.delete("/api/companies/<int:company_id>")
@login_required
def api_delete_company(company_id):
    row = get_user()
    conn = db()
    conn.execute("DELETE FROM companies WHERE id = ? AND user_id = ?", (company_id, row["id"]))
    conn.commit()
    conn.close()
    return jsonify({"ok": True})


@app.get("/api/admin/users")
@login_required
@admin_required
def api_admin_users():
    conn = db()
    rows = conn.execute("SELECT * FROM users ORDER BY id ASC").fetchall()
    out = []
    for r in rows:
        d = user_to_dict(r)
        d["company_count"] = conn.execute("SELECT COUNT(*) AS c FROM companies WHERE user_id = ?", (r["id"],)).fetchone()["c"]
        out.append(d)
    conn.close()
    return jsonify({"ok": True, "users": out})


@app.post("/api/admin/users")
@login_required
@admin_required
def api_admin_save_user():
    body = request.get_json(force=True)
    user_id = body.get("id")
    username = (body.get("username") or "").strip()
    full_name = (body.get("full_name") or "").strip()
    password = body.get("password") or ""
    role = body.get("role") or "user"
    subscription_type = body.get("subscription_type") or "trial"
    subscription_status = body.get("subscription_status") or "active"
    subscription_start = body.get("subscription_start") or date.today().isoformat()
    subscription_end = body.get("subscription_end") or ""
    company_limit = int(body.get("company_limit") if body.get("company_limit") not in (None, "") else 3)
    is_active = 1 if body.get("is_active", True) else 0

    if not username:
        return jsonify({"ok": False, "error": "Vendos username."}), 400

    conn = db()
    cur = conn.cursor()
    now = now_iso()

    try:
        if user_id:
            existing = cur.execute("SELECT * FROM users WHERE id = ?", (user_id,)).fetchone()
            if not existing:
                return jsonify({"ok": False, "error": "User nuk u gjet."}), 404

            if password:
                cur.execute("""
                    UPDATE users
                    SET username=?, full_name=?, password_hash=?, role=?, subscription_type=?,
                        subscription_status=?, subscription_start=?, subscription_end=?,
                        company_limit=?, is_active=?, updated_at=?
                    WHERE id=?
                """, (
                    username, full_name, generate_password_hash(password, method="pbkdf2:sha256"),
                    role, subscription_type, subscription_status, subscription_start, subscription_end,
                    company_limit, is_active, now, user_id
                ))
            else:
                cur.execute("""
                    UPDATE users
                    SET username=?, full_name=?, role=?, subscription_type=?,
                        subscription_status=?, subscription_start=?, subscription_end=?,
                        company_limit=?, is_active=?, updated_at=?
                    WHERE id=?
                """, (
                    username, full_name, role, subscription_type, subscription_status, subscription_start,
                    subscription_end, company_limit, is_active, now, user_id
                ))
        else:
            if not password:
                return jsonify({"ok": False, "error": "Vendos password për user të ri."}), 400

            cur.execute("""
                INSERT INTO users (
                    username, password_hash, full_name, role, subscription_type,
                    subscription_status, subscription_start, subscription_end,
                    company_limit, is_active, created_at, updated_at
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                username, generate_password_hash(password, method="pbkdf2:sha256"), full_name,
                role, subscription_type, subscription_status, subscription_start, subscription_end,
                company_limit, is_active, now, now
            ))

        conn.commit()
    except sqlite3.IntegrityError:
        conn.close()
        return jsonify({"ok": False, "error": "Ky username ekziston."}), 400
    finally:
        try:
            conn.close()
        except Exception:
            pass

    return jsonify({"ok": True})


@app.delete("/api/admin/users/<int:user_id>")
@login_required
@admin_required
def api_admin_delete_user(user_id):
    current = get_user()
    if user_id == current["id"]:
        return jsonify({"ok": False, "error": "Nuk mund të fshish userin tënd."}), 400

    conn = db()
    conn.execute("DELETE FROM companies WHERE user_id = ?", (user_id,))
    conn.execute("DELETE FROM users WHERE id = ?", (user_id,))
    conn.commit()
    conn.close()
    return jsonify({"ok": True})


@app.post("/api/invoices")
@login_required
def api_invoices():
    body = request.get_json(force=True)
    try:
        invoices, raw, payload = get_invoices_from_selfcare(
            body.get("token", ""),
            body.get("entity", "SALES_INVOICE"),
            body.get("dateFrom", "01.06.2026"),
            body.get("dateTo", ""),
            int(body.get("page", 1)),
            int(body.get("perPage", 10)),
        )
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500

    return jsonify({"ok": True, "payload": payload, "count": len(invoices), "invoices": invoices, "raw": raw})


@app.post("/api/detail")
@login_required
def api_detail():
    body = request.get_json(force=True)
    token = body.get("token", "")
    entity = body.get("entity", "SALES_INVOICE")
    invoice_id = str(body.get("id", "")).strip()

    if not invoice_id:
        return jsonify({"ok": False, "error": "Mungon ID e faturës."}), 400

    try:
        raw = post_selfcare_detail(token, entity, invoice_id)
        header, items = parse_detail(raw, entity)
        if bool(body.get("pdfFallback", True)) and not items:
            try:
                pdf_header, pdf_items, _ = parse_invoice_pdf(token, entity, invoice_id)
                header.update({k: v for k, v in pdf_header.items() if v not in (None, "")})
                if pdf_items:
                    items = pdf_items
            except Exception as pdf_err:
                header["pdf_parse_note"] = f"PDF parse dështoi: {pdf_err}"
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500

    return jsonify({"ok": True, "header": header, "items": items, "raw": raw})


@app.post("/api/pdf")
@login_required
def api_pdf():
    body = request.get_json(force=True)
    token = body.get("token", "")
    entity = body.get("entity", "SALES_INVOICE")
    invoice_id = str(body.get("id", "")).strip()

    if not invoice_id:
        return jsonify({"ok": False, "error": "Mungon ID e faturës."}), 400

    try:
        pdf_bytes = fetch_pdf_bytes(token, entity, invoice_id)
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500

    return send_file(io.BytesIO(pdf_bytes), mimetype="application/pdf", as_attachment=True, download_name=f"fatura_{entity}_{invoice_id}.pdf")


@app.post("/api/export")
@login_required
def api_export():
    body = request.get_json(force=True)
    token = body.get("token", "")
    entity = body.get("entity", "SALES_INVOICE")
    date_from = body.get("dateFrom", "01.06.2026")
    date_to = body.get("dateTo", "")
    page = int(body.get("page", 1))
    per_page = int(body.get("perPage", 10))
    fmt = body.get("format", "xlsx")
    include_details = bool(body.get("includeDetails", True))
    pdf_fallback = bool(body.get("pdfFallback", True))
    max_details = int(body.get("maxDetails", 200))

    try:
        invoices, raw, payload = get_invoices_from_selfcare(token, entity, date_from, date_to, page, per_page)

        details_by_id = {}
        if include_details:
            for inv in invoices[:max_details]:
                inv_id = str(inv.get("id") or "").strip()
                if not inv_id:
                    continue

                detail_raw = post_selfcare_detail(token, entity, inv_id)
                header, items = parse_detail(detail_raw, entity)

                if pdf_fallback:
                    try:
                        pdf_header, pdf_items, _ = parse_invoice_pdf(token, entity, inv_id)
                        header.update({k: v for k, v in pdf_header.items() if v not in (None, "")})
                        if not items and pdf_items:
                            items = pdf_items
                    except Exception as pdf_err:
                        header["pdf_parse_note"] = f"PDF parse dështoi: {pdf_err}"

                details_by_id[inv_id] = {"header": header, "items": items}

        rows = build_export_rows(invoices, details_by_id)

    except Exception as e:
        return jsonify({"ok": False, "error": str(e)}), 500

    safe_date = f"{date_from}_{date_to or 'open'}".replace(".", "-").replace("/", "-")
    base_name = f"selfcare_{entity}_{safe_date}"

    if fmt == "csv":
        output = io.StringIO()
        writer = csv.DictWriter(output, fieldnames=[k for k, _ in EXPORT_COLUMNS], delimiter=";", extrasaction="ignore")
        writer.writerow({k: label for k, label in EXPORT_COLUMNS})
        for row in rows:
            writer.writerow({k: row.get(k, "") for k, _ in EXPORT_COLUMNS})
        data = ("\ufeff" + output.getvalue()).encode("utf-8")
        return send_file(io.BytesIO(data), mimetype="text/csv", as_attachment=True, download_name=f"{base_name}.csv")

    wb = Workbook()
    ws = wb.active
    ws.title = "Rreshta artikujsh"

    header_fill = PatternFill("solid", fgColor="0B3A75")
    header_font = Font(color="FFFFFF", bold=True)
    thin = Side(style="thin", color="D9E2EF")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    ws.append([label for _, label in EXPORT_COLUMNS])
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border

    for row in rows:
        ws.append([row.get(k, "") for k, _ in EXPORT_COLUMNS])

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=True)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    widths = [12,16,12,20,16,42,34,12,10,16,28,16,32,18,14,14,18,38,12,10,14,14,14,12,14,14,16,14,14,12,12,38]
    for idx, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = width

    ws2 = wb.create_sheet("Info")
    info = [
        ("Entity", entity), ("Data nga", date_from), ("Data deri", date_to), ("Faqja", page),
        ("PerPage", per_page), ("Fatura në listë", len(invoices)), ("Rreshta eksporti", len(rows)),
        ("Detaje të kërkuara", "Po" if include_details else "Jo"),
        ("PDF fallback", "Po" if pdf_fallback else "Jo"),
        ("Shënim", "Nëse një faturë ka 2 artikuj, këtu del në 2 rreshta. Nëse ka më shumë, del në më shumë rreshta."),
    ]
    ws2.append(["Parametër", "Vlerë"])
    for a, b in info:
        ws2.append([a, b])
    for cell in ws2[1]:
        cell.fill = header_fill
        cell.font = header_font
    ws2.column_dimensions["A"].width = 24
    ws2.column_dimensions["B"].width = 100

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)

    return send_file(out, mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", as_attachment=True, download_name=f"{base_name}.xlsx")


@app.get("/health")
def health():
    return jsonify({"ok": True, "time": now_iso()})


if __name__ == "__main__":
    port = int(os.getenv("PORT", "5050"))
    host = "0.0.0.0" if os.getenv("PORT") else "127.0.0.1"
    app.run(host=host, port=port, debug=False)
