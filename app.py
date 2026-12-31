"""
Sweet Mayhem — Order Fulfillment Web App
"""

import streamlit as st
import streamlit.components.v1 as components
import pandas as pd
import gspread
import requests
from google.oauth2.service_account import Credentials
from difflib import SequenceMatcher
from datetime import datetime, date, timedelta, timezone
from copy import deepcopy
from urllib.parse import quote as url_quote
import html
import io
import os
import math
import re
import html as html_lib
import functools
import inspect
import secrets
import time
import uuid
import hashlib
import bcrypt
import openpyxl
from openpyxl.styles import Font
from googleapiclient.discovery import build

# ─── Page Config ─────────────────────────────────────────────────────────────

st.set_page_config(
    page_title="Sweet Mayhem — Fulfillment",
    page_icon=":material/storefront:",
    layout="wide",
)

# ─── Constants ────────────────────────────────────────────────────────────────

SHEET_ID = "1t_L1qR3ikD-jjiA2P1tQETQ60hvR1nocX5AimPdSJ7o"
SCOPES = [
    "https://spreadsheets.google.com/feeds",
    "https://www.googleapis.com/auth/drive",
]

# ─── Google Sheets ────────────────────────────────────────────────────────────

def _service_account_creds():
    creds_dict = dict(st.secrets["gcp_service_account"])
    creds_dict["private_key"] = creds_dict["private_key"].replace("\\n", "\n")
    return Credentials.from_service_account_info(creds_dict, scopes=SCOPES)

@st.cache_resource
def _gc():
    return gspread.authorize(_service_account_creds())

@st.cache_resource
def _drive():
    return build("drive", "v3", credentials=_service_account_creds())

@st.cache_resource
def _spreadsheet():
    return _gc().open_by_key(SHEET_ID)

def _resilient_google_call(fn):
    """Retries once on a transient network error, reconnecting fresh clients
    first. Streamlit Cloud's process can sit idle between requests, and a
    pooled connection Google's end has since closed then surfaces on the next
    call as a low-level OSError (e.g. 'Broken pipe') rather than a clean
    Google API error."""
    @functools.wraps(fn)
    def wrapper(*args, **kwargs):
        try:
            return fn(*args, **kwargs)
        except (BrokenPipeError, ConnectionError, OSError):
            # Looked up by name rather than referenced directly: this fires
            # from calls made early in the script (e.g. the login screen),
            # before later cache functions like _shipment_tracker_spreadsheet
            # are even defined yet in this run — a direct reference would
            # crash with a NameError instead of actually retrying.
            for name in (
                "_gc", "_drive", "_spreadsheet", "_shipment_tracker_spreadsheet",
                "_refunds_spreadsheet", "_cancelled_orders_spreadsheet", "_influencer_spreadsheet",
                "get_ws", "get_users_ws", "get_refunds_ws", "get_co_ws",
                "get_co_settings_ws", "get_product_prices_ws", "get_snapshot_ws",
                "get_shipment_tracker_ws", "get_shipment_line_items_ws",
                "get_inf_library_ws", "get_inf_people_ws", "get_inf_assign_ws",
            ):
                cache_fn = globals().get(name)
                if cache_fn is not None:
                    cache_fn.clear()
            return fn(*args, **kwargs)
    return wrapper

def _resilient_shopify_call(fn):
    """Same idea as _resilient_google_call, for Shopify REST calls — retries
    once on a network hiccup or an unexpected non-JSON response (e.g. a
    transient block page) instead of quietly coming back empty for the rest
    of the cache window."""
    @functools.wraps(fn)
    def wrapper(*args, **kwargs):
        try:
            return fn(*args, **kwargs)
        except (requests.exceptions.RequestException, ValueError):
            return fn(*args, **kwargs)
    return wrapper

@st.cache_resource
@_resilient_google_call
def get_ws():
    return _spreadsheet().get_worksheet(0)

# ─── Users & Access Control ────────────────────────────────────────────────────

USERS_SHEET_NAME = "Users"
ALL_PAGES = [
    "📦 Fulfillment", "🔄 Restock", "➕ Add Product", "📋 View Inventory",
    "📊 Demand & Reorder", "📥 Purchase Orders", "🚢 Shipment Tracker", "🧾 Shipment Details",
    "🚫 Cancelled Orders", "💸 Refunds", "✅ Mark Paid", "🎬 Influencer Scripts",
]
ADMIN_PAGE = "👤 Manage Users"

# "Save Desk" was this page's old name — some users' saved Permissions cells
# may still have the old identity string. Translated on load (below) so
# nobody's page access silently breaks; never written back automatically.
PAGE_KEY_MIGRATIONS = {
    "🛟 Save Desk": "🚫 Cancelled Orders",
}

# Page identity strings above (with emoji) are the stored keys used in existing users'
# saved Permissions cells — keep them unchanged. This maps each to a real icon for
# display only.
PAGE_ICONS = {
    "📦 Fulfillment": ":material/local_shipping:",
    "🔄 Restock": ":material/inventory_2:",
    "➕ Add Product": ":material/add_box:",
    "📋 View Inventory": ":material/list_alt:",
    "📊 Demand & Reorder": ":material/insights:",
    "📥 Purchase Orders": ":material/move_to_inbox:",
    "🚫 Cancelled Orders": ":material/cancel:",
    "💸 Refunds": ":material/currency_exchange:",
    "✅ Mark Paid": ":material/paid:",
    "🎬 Influencer Scripts": ":material/campaign:",
    "🚢 Shipment Tracker": ":material/directions_boat:",
    "🧾 Shipment Details": ":material/receipt_long:",
    ADMIN_PAGE: ":material/group:",
}

def page_label(p):
    return p.split(" ", 1)[1] if " " in p else p

# Lets the current page survive a real browser refresh (which starts a brand
# new Streamlit session, wiping session_state) by round-tripping it through a
# URL query param instead.
PAGE_SLUGS = {p: re.sub(r"[^a-z0-9]+", "-", page_label(p).lower()).strip("-") for p in ALL_PAGES + [ADMIN_PAGE]}
SLUG_TO_PAGE = {v: k for k, v in PAGE_SLUGS.items()}

@st.cache_resource
@_resilient_google_call
def get_users_ws():
    sh = _spreadsheet()
    try:
        return sh.worksheet(USERS_SHEET_NAME)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=USERS_SHEET_NAME, rows=100, cols=5)
        ws.append_row(["Username", "PasswordHash", "Role", "Permissions", "CreatedAt"])
        return ws

@st.cache_data(ttl=60)
@_resilient_google_call
def load_users():
    ws = get_users_ws()
    data = ws.get_all_values()
    users = {}
    for i, row in enumerate(data[1:], start=2):
        if len(row) < 4 or not row[0].strip():
            continue
        username = row[0].strip()
        users[username.lower()] = {
            "username": username,
            "password_hash": row[1],
            "role": row[2].strip().lower(),
            "permissions": [
                PAGE_KEY_MIGRATIONS.get(p.strip(), p.strip())
                for p in row[3].split(",") if p.strip()
            ],
            "remember_hash": row[5] if len(row) > 5 else "",
            "row": i,
        }
    return users

def hash_password(password):
    return bcrypt.hashpw(password.encode(), bcrypt.gensalt()).decode()

def verify_password(password, password_hash):
    try:
        return bcrypt.checkpw(password.encode(), password_hash.encode())
    except (ValueError, TypeError):
        return False

# Remember-me tokens are high-entropy random secrets, not human-chosen passwords —
# a fast hash (unlike bcrypt) is fine here and lets lookup-by-token stay cheap.
def _hash_token(token):
    return hashlib.sha256(token.encode()).hexdigest()

# _resilient_google_call only covers dropped connections, not Google answering
# with a real error. Sheets occasionally returns a transient 429/5xx, and a
# one-cell write like the two below sets the same value every time — so
# unlike retrying an append, a retry can't double-apply anything.
def _retry_transient_api_error(fn, *args, **kwargs):
    delay = 1.0
    for attempt in range(3):
        try:
            return fn(*args, **kwargs)
        except gspread.exceptions.APIError as e:
            if e.code not in (429, 500, 502, 503, 504) or attempt == 2:
                raise
            time.sleep(delay)
            delay *= 2

def issue_remember_token(row):
    token = secrets.token_urlsafe(32)
    _retry_transient_api_error(get_users_ws().update_cell, row, 6, _hash_token(token))
    load_users.clear()
    return token

def revoke_remember_token(row):
    _retry_transient_api_error(get_users_ws().update_cell, row, 6, "")
    load_users.clear()

def create_user(username, password, role, permissions):
    ws = get_users_ws()
    ws.append_row([
        username, hash_password(password), role, ",".join(permissions),
        datetime.now().strftime("%Y-%m-%d %H:%M"), "",
    ])
    load_users.clear()

def update_user(row, role=None, permissions=None, password=None):
    ws = get_users_ws()
    if role is not None:
        ws.update_cell(row, 3, role)
    if permissions is not None:
        ws.update_cell(row, 4, ",".join(permissions))
    if password is not None:
        ws.update_cell(row, 2, hash_password(password))
        # A password change invalidates any existing remember-me link for this account.
        ws.update_cell(row, 6, "")
    load_users.clear()

def delete_user(row):
    get_users_ws().delete_rows(row)
    load_users.clear()

def effective_pages(user):
    if user["role"] == "admin":
        return ALL_PAGES + [ADMIN_PAGE]
    return [p for p in user["permissions"] if p in ALL_PAGES]

# ─── Refunds ──────────────────────────────────────────────────────────────────
# Own separate spreadsheet (like Shipment Tracker's), not a tab inside Users' —
# one row per refund request, shared across every device, unlike the old
# localStorage-based tool, so Khawla, Sacha, and admins all see the same list
# no matter what they're signed in on.

REFUNDS_SHEET_ID = "1e24MtmjE7BRSeZ_WKGbR58BEt9DO1XmR-ykE03F-pjI"
REFUNDS_SHEET_NAME = "Refunds"
REFUND_STATUSES = ["Pending", "Refunded", "Rejected"]

@st.cache_resource
def _refunds_spreadsheet():
    return _gc().open_by_key(REFUNDS_SHEET_ID)

@st.cache_resource
@_resilient_google_call
def get_refunds_ws():
    sh = _refunds_spreadsheet()
    try:
        return sh.worksheet(REFUNDS_SHEET_NAME)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=REFUNDS_SHEET_NAME, rows=200, cols=7)
        ws.append_row(["Order #", "Customer Name", "Amount", "Status", "Whish Number", "Logged By", "Date Logged"])
        return ws

def _parse_amount(v):
    try:
        return float(str(v).strip())
    except (ValueError, TypeError):
        return None

@st.cache_data(ttl=30)
@_resilient_google_call
def load_refunds():
    ws = get_refunds_ws()
    data = ws.get_all_values()
    refunds = []
    for i, row in enumerate(data[1:], start=2):
        if len(row) < 1 or not row[0].strip():
            continue
        status = row[3].strip() if len(row) > 3 else ""
        refunds.append({
            "row": i,
            "order": row[0].strip(),
            "customer": row[1].strip() if len(row) > 1 else "",
            "amount": _parse_amount(row[2]) if len(row) > 2 else None,
            "status": status if status in REFUND_STATUSES else "Pending",
            "whish": row[4].strip() if len(row) > 4 else "",
            "logged_by": row[5].strip() if len(row) > 5 else "",
            "date_logged": row[6].strip() if len(row) > 6 else "",
        })
    return refunds

def add_refund(order, customer, amount, whish, logged_by):
    ws = get_refunds_ws()
    ws.append_row([order, customer, amount, "Pending", whish, logged_by, datetime.now().strftime("%Y-%m-%d %H:%M")])
    load_refunds.clear()

def update_refund_status(row, status):
    get_refunds_ws().update_cell(row, 4, status)
    load_refunds.clear()

def delete_refund(row):
    get_refunds_ws().delete_rows(row)
    load_refunds.clear()

# ─── Influencer Scripts ───────────────────────────────────────────────────────
# Three lists, kept in their own spreadsheet to keep the Drive tidy:
#   Influencers     — who you work with
#   Script Library  — every script, numbered from 1000
#   Assignments     — which script is assigned to which influencer (and for what
#                     campaign), and whether it has been sent
# One script can be assigned to many influencers; each assignment has its own PDF.

INFLUENCER_SHEET_ID = "18rAUERGi2tRvDM-VFpoX5eAhXpxZCpvpM3pH36QSKBU"
INF_LIBRARY_TAB = "Script Library"
INF_LIBRARY_HEADERS = ["Script #", "Title", "Product", "Format", "Script", "Created By", "Created At", "Avatar", "Angle"]
INF_PEOPLE_TAB = "Influencers"
INF_PEOPLE_HEADERS = ["Name", "Platform / Handle", "Contact", "Notes", "Added At", "Rating"]
INF_ASSIGN_TAB = "Assignments"
INF_ASSIGN_HEADERS = ["Script #", "Influencer", "Campaign", "Status", "Assigned At", "Sent At", "Assigned By", "Done At", "Video ID", "Product Sent At", "Posted At"]
INF_SHIP_TAB = "Product Shipments"
INF_SHIP_HEADERS = ["Influencer", "Product", "Sent At"]
PRODUCT_SEP = " + "  # a script that needs several products stores them as "Bra + Thong"
INFLUENCER_STATUSES = ["Assigned", "Sent", "Done", "Posted"]  # Done = filmed; Posted = it has gone live
INFLUENCER_FIRST_NUMBER = 1001
# An influencer who writes her own script: tracked like any other video (product sent, filmed, posted), but with
# no script to send. Each one is a placeholder entry in the Script Library with this format; the Scripts tab
# and its PDF buttons leave them out.
OWN_SCRIPT_FORMAT = "Own script"
OWN_SCRIPT_TEXT = "(This influencer writes her own script — there is nothing to send.)"

@st.cache_resource
def _influencer_spreadsheet():
    return _gc().open_by_key(INFLUENCER_SHEET_ID)

def _influencer_tab(title, headers):
    sh = _influencer_spreadsheet()
    try:
        return sh.worksheet(title)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=title, rows=500, cols=len(headers))
        ws.append_row(headers)
        return ws

@st.cache_resource
@_resilient_google_call
def get_inf_library_ws():
    return _influencer_tab(INF_LIBRARY_TAB, INF_LIBRARY_HEADERS)

@st.cache_resource
@_resilient_google_call
def get_inf_people_ws():
    return _influencer_tab(INF_PEOPLE_TAB, INF_PEOPLE_HEADERS)

@st.cache_resource
@_resilient_google_call
def get_inf_assign_ws():
    ws = _influencer_tab(INF_ASSIGN_TAB, INF_ASSIGN_HEADERS)
    # Older sheets lack the newest columns ("Product Sent At", "Posted At"): add them (once per app start).
    have = len(ws.row_values(1))
    if have < len(INF_ASSIGN_HEADERS):
        if ws.col_count < len(INF_ASSIGN_HEADERS):
            ws.add_cols(len(INF_ASSIGN_HEADERS) - ws.col_count)
        for col in range(have + 1, len(INF_ASSIGN_HEADERS) + 1):
            ws.update_cell(1, col, INF_ASSIGN_HEADERS[col - 1])
    return ws

def split_products(s):
    return [p.strip() for p in (s or "").split(PRODUCT_SEP) if p.strip()]

def _inf_pad(row, n):
    return row + [""] * (n - len(row))

def _inf_now():
    return datetime.now().strftime("%Y-%m-%d %H:%M")

@st.cache_data(ttl=30)
@_resilient_google_call
def load_inf_library():
    out = []
    for i, row in enumerate(get_inf_library_ws().get_all_values()[1:], start=2):
        row = _inf_pad(row, 9)
        if not row[0].strip().isdigit():
            continue
        out.append({
            "row": i, "number": int(row[0]), "title": row[1].strip(), "product": row[2].strip(),
            "products": split_products(row[2]),
            "format": row[3].strip(), "script": row[4], "created_by": row[5].strip(), "created": row[6].strip(),
            "avatar": row[7].strip(), "angle": row[8].strip(),
        })
    return out

@st.cache_data(ttl=30)
@_resilient_google_call
def load_inf_people():
    out = []
    for i, row in enumerate(get_inf_people_ws().get_all_values()[1:], start=2):
        row = _inf_pad(row, 6)
        if not row[0].strip():
            continue
        out.append({
            "row": i, "name": row[0].strip(), "handle": row[1].strip(), "contact": row[2].strip(),
            "notes": row[3].strip(), "added": row[4].strip(),
            "rating": int(row[5]) if row[5].strip() in ("1", "2", "3", "4", "5") else 0,
        })
    return out

@st.cache_data(ttl=30)
@_resilient_google_call
def load_inf_assignments():
    out = []
    for i, row in enumerate(get_inf_assign_ws().get_all_values()[1:], start=2):
        row = _inf_pad(row, 11)
        if not row[0].strip().isdigit() or not row[1].strip():
            continue
        st_ = row[3].strip()
        out.append({
            "row": i, "number": int(row[0]), "influencer": row[1].strip(), "campaign": row[2].strip(),
            "status": "Posted" if st_ == "Posted" else "Done" if st_ == "Done" else "Sent" if st_ in ("Sent", "Used") else "Assigned",
            "assigned_at": row[4].strip(), "sent_at": row[5].strip(), "assigned_by": row[6].strip(),
            "done_at": row[7].strip(), "video": row[8].strip(), "product_sent_at": row[9].strip(),
            "posted_at": row[10].strip(),
        })
    return out

def _inf_fresh(loader):
    loader.clear()
    return loader()

def next_inf_number(library):
    return max([INFLUENCER_FIRST_NUMBER] + [s["number"] + 1 for s in library])

def add_inf_script(title, product, fmt, script, created_by, avatar="", angle=""):
    """Saves a script under the next free number and returns it."""
    number = next_inf_number(_inf_fresh(load_inf_library))
    rec = {"number": number, "title": title or product or f"Script {number}", "product": product,
           "format": fmt, "script": script, "created_by": created_by, "created": _inf_now(),
           "avatar": avatar, "angle": angle}
    get_inf_library_ws().append_row(
        [number, rec["title"], product, fmt, script, created_by, rec["created"], avatar, angle])
    load_inf_library.clear()
    return rec

def update_inf_script(number, title, product, fmt, script):
    """Rewrites a script's title, product, format and text in place."""
    for s in _inf_fresh(load_inf_library):
        if s["number"] == number:
            get_inf_library_ws().batch_update([
                {"range": f"B{s['row']}:E{s['row']}",
                 "values": [[title or product or f"Script {number}", product, fmt, script]]},
            ])
            break
    load_inf_library.clear()

def set_inf_script_meta(number, avatar, angle):
    """Sets a script's avatar and angle."""
    for s in _inf_fresh(load_inf_library):
        if s["number"] == number:
            get_inf_library_ws().batch_update([{"range": f"H{s['row']}:I{s['row']}", "values": [[avatar, angle]]}])
            break
    load_inf_library.clear()

def add_inf_person(name, handle, contact, notes):
    """Adds an influencer; False if someone with that name is already in the list."""
    if any(p["name"].lower() == name.lower() for p in _inf_fresh(load_inf_people)):
        return False
    get_inf_people_ws().append_row([name, handle, contact, notes, _inf_now()])
    load_inf_people.clear()
    return True

def set_inf_rating(name, stars):
    """Sets an influencer's star rating (1-5), or clears it with 0."""
    for p in _inf_fresh(load_inf_people):
        if p["name"].lower() == name.lower():
            get_inf_people_ws().batch_update([{"range": f"F{p['row']}", "values": [[stars or ""]]}])
            break
    load_inf_people.clear()

def assign_inf_script(number, names, campaign, by):
    """Assigns a script to each influencer not already holding it; returns who was added."""
    existing = _inf_fresh(load_inf_assignments)
    have = {(a["number"], a["influencer"].lower()) for a in existing}
    # Each assignment is one video, numbered 1001-01, 1001-02 ... per script (never reused).
    seq = max([int(a["video"].rsplit("-", 1)[1]) for a in existing
               if a["number"] == number and re.fullmatch(r"\d+-\d+", a["video"])] + [0])
    now, rows, added = _inf_now(), [], []
    for n in names:
        if (number, n.lower()) in have:
            continue
        seq += 1
        rows.append([number, n, campaign, "Assigned", now, "", by, "", f"{number}-{seq:02d}", "", ""])
        added.append(n)
    if rows:
        get_inf_assign_ws().append_rows(rows)
        load_inf_assignments.clear()
    return added

def add_inf_own_video(name, products, campaign, by):
    """Starts tracking a video an influencer makes with her own script. Returns its video ID (1050-01)."""
    rec = add_inf_script("Own script", PRODUCT_SEP.join(products), OWN_SCRIPT_FORMAT, OWN_SCRIPT_TEXT, by)
    added = assign_inf_script(rec["number"], [name], campaign, by)
    if not added:
        delete_inf_script(rec["number"])
        return None
    return f"{rec['number']}-01"

def _inf_find(number, name):
    return next((a for a in _inf_fresh(load_inf_assignments)
                 if a["number"] == number and a["influencer"].lower() == name.lower()), None)

def set_inf_status(number, name, status):
    """Moves an assignment to Assigned, Sent, Done (filmed) or Posted (live), keeping the dates that still apply."""
    a = _inf_find(number, name)
    if not a:
        return False
    now = _inf_now()
    sent_at, done_at, posted_at = a["sent_at"], a["done_at"], a["posted_at"]
    if status == "Assigned":
        sent_at = done_at = posted_at = ""
    elif status == "Sent":
        sent_at, done_at, posted_at = sent_at or now, "", ""
    elif status == "Done":
        sent_at, done_at, posted_at = sent_at or now, now, ""
    elif status == "Posted":
        sent_at, done_at, posted_at = sent_at or now, done_at or now, now
    get_inf_assign_ws().batch_update([
        {"range": f"D{a['row']}", "values": [[status]]},
        {"range": f"F{a['row']}", "values": [[sent_at]]},
        {"range": f"H{a['row']}", "values": [[done_at]]},
        {"range": f"K{a['row']}", "values": [[posted_at]]},
    ])
    load_inf_assignments.clear()
    return True

def _pkey(s):
    return (s or "").strip().lower()

@st.cache_resource
@_resilient_google_call
def get_inf_ship_ws():
    sh = _influencer_spreadsheet()
    try:
        return sh.worksheet(INF_SHIP_TAB)
    except gspread.WorksheetNotFound:
        pass
    ws = _influencer_tab(INF_SHIP_TAB, INF_SHIP_HEADERS)
    # First time: carry over any per-script "product sent" dates from the earlier version.
    lib = {s["number"]: s for s in load_inf_library()}
    seen, rows, clears = set(), [], []
    for a in load_inf_assignments():
        if a["product_sent_at"] and a["number"] in lib:
            for prod in lib[a["number"]]["products"]:
                k = (a["influencer"].lower(), _pkey(prod))
                if k not in seen:
                    seen.add(k)
                    rows.append([a["influencer"], prod, a["product_sent_at"]])
            clears.append({"range": f"J{a['row']}", "values": [[""]]})
    if rows:
        ws.append_rows(rows)
    if clears:
        get_inf_assign_ws().batch_update(clears)
        load_inf_assignments.clear()
    return ws

@st.cache_data(ttl=30)
@_resilient_google_call
def load_inf_shipments():
    out = []
    for i, row in enumerate(get_inf_ship_ws().get_all_values()[1:], start=2):
        row = _inf_pad(row, 3)
        if row[0].strip() and row[1].strip():
            out.append({"row": i, "influencer": row[0].strip(), "product": row[1].strip(), "sent_at": row[2].strip()})
    return out

def inf_product_status(records, shipments):
    """{influencer (lowercase): {product: date sent or ""}} — every product the influencer has a script
    for. Sent belongs to the influencer and the product, not to a script, so scripts that share a
    product share its status, and a script with several products tracks each one."""
    sent = {(s["influencer"].lower(), _pkey(s["product"])): s["sent_at"] for s in shipments}
    out = {}
    for r in records:
        prods = out.setdefault(r["influencer"].lower(), {})
        for prod in r.get("products") or split_products(r.get("product")):
            key = next((k for k in prods if _pkey(k) == _pkey(prod)), prod)
            prods[key] = sent.get((r["influencer"].lower(), _pkey(prod)), "")
    return {k: v for k, v in out.items() if v}

def set_inf_product_sent(name, product, sent):
    """Marks a product as sent (or not) to an influencer."""
    ws = get_inf_ship_ws()
    mine = [s for s in _inf_fresh(load_inf_shipments)
            if s["influencer"].lower() == name.lower() and _pkey(s["product"]) == _pkey(product)]
    if sent:
        if mine:
            if not mine[0]["sent_at"]:
                ws.batch_update([{"range": f"C{mine[0]['row']}", "values": [[_inf_now()]]}])
        else:
            ws.append_row([name, product, _inf_now()])
    else:
        for s in sorted(mine, key=lambda s: -s["row"]):
            ws.delete_rows(s["row"])
    load_inf_shipments.clear()
    return True

def delete_inf_assignment(number, name):
    a = _inf_find(number, name)
    if a:
        get_inf_assign_ws().delete_rows(a["row"])
        load_inf_assignments.clear()

def delete_inf_script(number):
    for a in sorted((a for a in _inf_fresh(load_inf_assignments) if a["number"] == number),
                    key=lambda a: -a["row"]):
        get_inf_assign_ws().delete_rows(a["row"])
    for s in _inf_fresh(load_inf_library):
        if s["number"] == number:
            get_inf_library_ws().delete_rows(s["row"])
            break
    load_inf_assignments.clear(); load_inf_library.clear()

def delete_inf_person(name):
    for p in _inf_fresh(load_inf_people):
        if p["name"].lower() == name.lower():
            get_inf_people_ws().delete_rows(p["row"])
            break
    load_inf_people.clear()

# ── The PDF ─────────────────────────────────────────────────────────────────
# Laid out like the Sweet Mayhem script document: title block, an info table
# (Influencer / Brand / Website / Format), then the script. An ALL-CAPS line is
# a shot direction; every other line is spoken and gets quote marks. Georgia's
# metric-compatible open font (Gelasio) is bundled so it looks the same on any
# machine.

INFLUENCER_FONT_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets", "fonts")
_PDF_ACCENT = (0xC5, 0x8D, 0x74)
_PDF_NOTE = "Deliver lines naturally in your own voice/dialect — bracketed directions are shot guidance, not spoken."

_BRACKET = re.compile(r"\[[^\]]*\]")
_QUOTES = "\"“”"

def _is_direction(line):
    # A line with no brackets is a shot direction when it is ALL CAPS.
    return not line[:1] in "\"“”'‘’" and bool(re.search(r"[A-Za-z]", line)) and line == line.upper()

def _script_blocks(text):
    """Splits a script into things to draw: ('dir', text) for a shot direction, or
    ('say', [(kind, text), ...]) for spoken words with any [bracketed] bits kept
    inline. Anything in [brackets] is a direction wherever it appears, even in
    the middle of a spoken line or with quote marks or a full stop around it."""
    text = _BRACKET.sub(lambda m: " ".join(m.group(0).split()), text)  # a [direction] split over lines
    blocks = []
    for raw in text.splitlines():
        t = raw.strip()
        if not t:
            continue
        inner = t[1:-1].strip() if len(t) > 1 and t[0] in "\"“" and t[-1] in "\"”" else t
        if "[" not in inner:
            blocks.append(("dir", t) if _is_direction(t) else ("say", [("say", inner.strip(_QUOTES + " "))]))
            continue
        segs, pos = [], 0

        def _tidy(piece):
            # punctuation right after a [direction] belongs to it, not to the spoken text
            piece = piece.strip().strip(_QUOTES).strip()
            lead = re.match(r"[.,;:!?…]+", piece)
            if lead and segs and segs[-1][0] == "dir":
                segs[-1] = ("dir", segs[-1][1] + lead.group())
                piece = piece[lead.end():].strip()
            return piece

        for m in _BRACKET.finditer(inner):
            before = _tidy(inner[pos:m.start()])
            if before.strip(".,;:!?…- "):
                segs.append(("say", before))
            segs.append(("dir", m.group(0)))
            pos = m.end()
        rest = _tidy(inner[pos:])
        if rest.strip(".,;:!?…- "):
            segs.append(("say", rest))
        says = [i for i, (k, _) in enumerate(segs) if k == "say"]
        if not says:
            blocks.append(("dir", " ".join(x for _, x in segs)))
            continue
        lead, trail = segs[:says[0]], segs[says[-1] + 1:]
        if lead:
            blocks.append(("dir", " ".join(x for _, x in lead)))
        blocks.append(("say", segs[says[0]:says[-1] + 1]))
        if trail:
            blocks.append(("dir", " ".join(x for _, x in trail)))
    return blocks

def _name_words(text):
    return re.sub(r"[^A-Za-z0-9]+", "_", text or "").strip("_")

def influencer_script_filename(script):
    """Sweet_Mayhem_Script_1001-01_Cross_Back_Posture_Bra.pdf"""
    words = _name_words(script["product"] or script["influencer"]) or "Script"
    return f"Sweet_Mayhem_Script_{script.get('video') or script['number']}_{words}.pdf"

def influencer_video_name(rec):
    """What the influencer's finished video should be called: SM_1001-01_Maya_Cross_Back_Posture_Bra"""
    return "_".join(x for x in ("SM", rec.get("video") or str(rec["number"]),
                                _name_words(rec["influencer"]), _name_words(rec["product"])) if x)

def build_influencer_script_pdf(script):
    from fpdf import FPDF  # imported here so a missing package can't take the whole app down

    class _PDF(FPDF):
        def footer(self):
            self.set_y(-46)
            self.set_font("Gelasio", "", 9)
            self.set_text_color(0x77, 0x77, 0x77)
            self.cell(0, 10, f"www.sweetmayhemfit.com   •   Page {self.page_no()}", align="C")

    pdf = _PDF(unit="pt", format="Letter")
    pdf.set_margins(72, 72, 72)
    pdf.set_auto_page_break(True, margin=72)
    for style, fname in (("", "Regular"), ("B", "Bold"), ("I", "Italic"), ("BI", "BoldItalic")):
        pdf.add_font("Gelasio", style, os.path.join(INFLUENCER_FONT_DIR, f"Gelasio-{fname}.ttf"))
    pdf.add_page()
    num, width = script["number"], 468

    # header line
    pdf.set_font("Gelasio", "B", 10); pdf.set_text_color(*_PDF_ACCENT)
    pdf.write(12, "SWEET MAYHEM")
    pdf.set_font("Gelasio", "", 10); pdf.set_text_color(0x44, 0x44, 0x44)
    pdf.write(12, f"   |   Influencer Script #{num}")
    y = pdf.get_y() + 12 + 8
    pdf.set_draw_color(*_PDF_ACCENT); pdf.set_line_width(0.75)
    pdf.line(72, y, 72 + width, y)
    pdf.set_y(y + 16)

    # title block
    pdf.set_font("Gelasio", "B", 24); pdf.set_text_color(*_PDF_ACCENT)
    pdf.cell(width, 28, "SWEET MAYHEM", align="C", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(1)
    pdf.set_font("Gelasio", "B", 13); pdf.set_text_color(0, 0, 0)
    pdf.cell(width, 16, f"UGC / INFLUENCER SCRIPT #{num}", align="C", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(11)

    # info table
    fmt = script.get("format") or ("Vertical video / UGC" + (f" — {script['product']} feature" if script["product"] else ""))
    rows = [("Influencer", script["influencer"], None), ("Brand", "Sweet Mayhem", None),
            ("Website", "www.sweetmayhemfit.com", "https://www.sweetmayhemfit.com"), ("Format", fmt, None),
            ("Name video", influencer_video_name(script), None)]
    lw, vw, pad, lh = 80, 235, 5, 12

    def _wrap_name(txt, maxw):  # break the video name at its underscores rather than mid-word
        pdf.set_font("Gelasio", "", 10)
        lines, cur = [], ""
        for tok in txt.split("_"):
            cand = f"{cur}_{tok}" if cur else tok
            if cur and pdf.get_string_width(cand) > maxw:
                lines.append(cur + "_")
                cur = tok
            else:
                cur = cand
        return "\n".join(lines + [cur])

    rows[-1] = (rows[-1][0], _wrap_name(rows[-1][1], vw - 2 * pad - 10), None)
    pdf.set_line_width(0.5); pdf.set_draw_color(0, 0, 0)
    for label, value, link in rows:
        pdf.set_font("Gelasio", "", 10)
        lines = pdf.multi_cell(vw - 2 * pad, lh, value or " ", split_only=True) or [" "]
        h = len(lines) * lh + 6
        if pdf.get_y() + h > 792 - 72:
            pdf.add_page()
        x, y = 72, pdf.get_y()
        pdf.set_fill_color(0xF3, 0xE2, 0xD8)
        pdf.rect(x, y, lw, h, style="DF")
        pdf.rect(x + lw, y, vw, h, style="D")
        pdf.set_xy(x + pad, y + 3)
        pdf.set_font("Gelasio", "B", 10); pdf.set_text_color(*_PDF_ACCENT)
        pdf.cell(lw - 2 * pad, lh, label)
        pdf.set_xy(x + lw + pad, y + 3)
        pdf.set_font("Gelasio", "", 10)
        if link:
            pdf.set_text_color(0x05, 0x63, 0xC1)
            pdf.cell(vw - 2 * pad, lh, value, link=link)
            tw = pdf.get_string_width(value)
            pdf.set_draw_color(0x05, 0x63, 0xC1)
            pdf.line(x + lw + pad, y + 3 + lh - 2.5, x + lw + pad + tw, y + 3 + lh - 2.5)
            pdf.set_draw_color(0, 0, 0)
        else:
            pdf.set_text_color(0, 0, 0)
            pdf.multi_cell(vw - 2 * pad, lh, value, align="L", new_x="LMARGIN", new_y="NEXT")
        pdf.set_y(y + h)
    pdf.ln(8)

    # script body
    for kind, payload in _script_blocks(script["script"]):
        if kind == "dir":
            if pdf.get_y() > 792 - 72 - 70:
                pdf.add_page()
            pdf.ln(8)
            pdf.set_font("Gelasio", "BI", 10); pdf.set_text_color(0x55, 0x55, 0x55)
            pdf.multi_cell(width, 12, payload, align="L", new_x="LMARGIN", new_y="NEXT")
            pdf.ln(3)
        else:
            pdf.set_left_margin(72 + 13)
            pdf.set_x(72 + 13)
            last = len(payload) - 1
            for i, (k, t) in enumerate(payload):
                gap = " " if i < last else ""
                if k == "say":
                    pdf.set_font("Gelasio", "", 11); pdf.set_text_color(0, 0, 0)
                    pdf.write(13.5, ("“" if i == 0 else "") + t + ("”" if i == last else "") + gap)
                else:  # a [direction] inside the spoken line
                    pdf.set_font("Gelasio", "BI", 10); pdf.set_text_color(0x55, 0x55, 0x55)
                    pdf.write(13.5, t + gap)
            pdf.set_left_margin(72)
            pdf.ln(13.5 + 5)

    # closing note
    if pdf.get_y() > 792 - 72 - 60:
        pdf.add_page()
    pdf.ln(10)
    pdf.set_font("Gelasio", "BI", 10); pdf.set_text_color(*_PDF_ACCENT)
    pdf.write(12, "Note: ")
    pdf.set_font("Gelasio", "I", 10); pdf.set_text_color(0x44, 0x44, 0x44)
    pdf.write(12, _PDF_NOTE)
    return bytes(pdf.output())

# ─── Cancelled Orders ───────────────────────────────────────────────────────────
# Own separate spreadsheet, same reasoning as Refunds: the old tool kept
# everything in browser localStorage, so an admin's upload and an employee's
# WhatsApp/call/coupon progress were only ever visible on whichever single
# device did the work. One shared Sheet fixes that the same way.

CANCELLED_ORDERS_SHEET_ID = "14avUX9udcZ4CYDGOUTI8omKpAOlBeotfV_ONCToO-Pk"
CANCELLED_ORDERS_TAB = "Cancelled Orders"
CANCELLED_ORDERS_SETTINGS_TAB = "Settings"
CO_STAGE_ORDER = ["wa1", "call", "coupon"]
CO_DEFAULT_TEMPLATE_1 = "Hi {firstname}, this is {employee} 👋 I noticed that you cancelled your order for {items} (total {total}) — can you tell me what's the problem?"
CO_DEFAULT_TEMPLATE_COUPON = "Hi {firstname}, this is {employee} 👋 Use code \"{code}\" for {percent}% off, the code is valid for 72 hours!"
CO_COLUMNS = [
    "Order ID", "Reference ID", "Customer Name", "Phone", "Address", "Note",
    "USD Price", "Delivery USD", "Total USD", "Payment Status", "Creation Date",
    "Assigned To", "Stage", "Outcome", "Notes", "Date Added", "Messaged At",
]
CO_SETTINGS_COLUMNS = [
    "Employee1", "Employee1Weight", "Employee2", "Employee2Weight",
    "RRState1", "RRState2", "CouponCode", "CouponPercent",
    "WaTemplate1", "WaTemplateCoupon",
]

@st.cache_resource
def _cancelled_orders_spreadsheet():
    return _gc().open_by_key(CANCELLED_ORDERS_SHEET_ID)

@st.cache_resource
@_resilient_google_call
def get_co_ws():
    sh = _cancelled_orders_spreadsheet()
    try:
        ws = sh.worksheet(CANCELLED_ORDERS_TAB)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=CANCELLED_ORDERS_TAB, rows=1000, cols=len(CO_COLUMNS))
        ws.append_row(CO_COLUMNS)
        return ws
    # Older sheets lack the newest column ("Messaged At"): add it once per app start.
    have = len(ws.row_values(1))
    if have < len(CO_COLUMNS):
        if ws.col_count < len(CO_COLUMNS):
            ws.add_cols(len(CO_COLUMNS) - ws.col_count)
        for col in range(have + 1, len(CO_COLUMNS) + 1):
            ws.update_cell(1, col, CO_COLUMNS[col - 1])
    return ws

@st.cache_resource
@_resilient_google_call
def get_co_settings_ws():
    sh = _cancelled_orders_spreadsheet()
    try:
        return sh.worksheet(CANCELLED_ORDERS_SETTINGS_TAB)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=CANCELLED_ORDERS_SETTINGS_TAB, rows=2, cols=len(CO_SETTINGS_COLUMNS))
        ws.append_row(CO_SETTINGS_COLUMNS)
        ws.append_row(["Khawla", "1", "Sacha", "2", "0", "0", "Comeback15", "15", CO_DEFAULT_TEMPLATE_1, CO_DEFAULT_TEMPLATE_COUPON])
        return ws

@st.cache_data(ttl=30)
@_resilient_google_call
def load_co_settings():
    ws = get_co_settings_ws()
    data = ws.get_all_values()
    if len(data) < 2:
        return {
            "employees": ["Khawla", "Sacha"], "weights": [1.0, 2.0], "rr_state": [0.0, 0.0],
            "coupon_code": "Comeback15", "coupon_percent": 15.0,
            "wa_template_1": CO_DEFAULT_TEMPLATE_1, "wa_template_coupon": CO_DEFAULT_TEMPLATE_COUPON,
        }
    row = data[1]
    def _f(idx, default=0.0):
        try:
            return float(row[idx])
        except (IndexError, ValueError):
            return default
    return {
        "employees": [row[0].strip() or "Khawla", row[2].strip() or "Sacha"] if len(row) > 2 else ["Khawla", "Sacha"],
        "weights": [_f(1, 1.0), _f(3, 2.0)],
        "rr_state": [_f(4, 0.0), _f(5, 0.0)],
        "coupon_code": (row[6].strip() if len(row) > 6 and row[6].strip() else "Comeback15"),
        "coupon_percent": _f(7, 15.0),
        "wa_template_1": (row[8] if len(row) > 8 and row[8].strip() else CO_DEFAULT_TEMPLATE_1),
        "wa_template_coupon": (row[9] if len(row) > 9 and row[9].strip() else CO_DEFAULT_TEMPLATE_COUPON),
    }

def save_co_settings(settings):
    ws = get_co_settings_ws()
    ws.update([[
        settings["employees"][0], settings["weights"][0],
        settings["employees"][1], settings["weights"][1],
        settings["rr_state"][0], settings["rr_state"][1],
        settings["coupon_code"], settings["coupon_percent"],
        settings["wa_template_1"], settings["wa_template_coupon"],
    ]], range_name="A2:J2")
    load_co_settings.clear()

# Weighted round-robin (nginx/LVS "smooth" algorithm): each pick bumps every
# employee's running weight by their share, hands the order to whoever's
# highest, then knocks the total back off them — evenly interleaves a 1:2
# split (S,K,S,S,K,S…) instead of clumping one person's share in batches.
def co_next_assignee(settings):
    emps, weights, rr = settings["employees"], settings["weights"], settings["rr_state"]
    total = sum(weights) or len(emps)
    best = 0
    for i in range(len(emps)):
        rr[i] += weights[i] or 0
        if rr[i] > rr[best]:
            best = i
    rr[best] -= total
    return emps[best]

CO_AVATAR_COLORS = ["#D9531E", "#2A5C8A", "#227A55", "#8A5CA8"]

def co_avatar_color(name, employees):
    idx = employees.index(name) if name in employees else 0
    return CO_AVATAR_COLORS[idx % len(CO_AVATAR_COLORS)]

# Roadrunner packs items into one note like "(1) Product, Color / S sku: ABC-1.
# (1) Other Product / M. (1) Third Product sku: XYZ-3." — the sku suffix is
# inconsistent (some items have it, some don't), so split on each "(qty)"
# marker rather than anchoring the match on "sku:", or items without a sku
# silently vanish instead of falling back.
def co_parse_items(note):
    text = str(note or "").strip()
    if not text:
        return []
    starts = [m.start() for m in re.finditer(r"\(\d+\)", text)]
    if not starts:
        return [text]
    items = []
    for i, start in enumerate(starts):
        end = starts[i + 1] if i + 1 < len(starts) else len(text)
        seg = text[start:end].strip()
        qm = re.match(r"^\((\d+)\)\s*", seg)
        qty = qm.group(1) if qm else "1"
        desc = seg[qm.end():] if qm else seg
        desc = re.sub(r"\s*sku:\s*\S+\s*$", "", desc, flags=re.IGNORECASE)
        desc = re.sub(r"[.\s]+$", "", desc).strip()
        if desc:
            items.append(f"{qty}× {desc}")
    return items if items else [text]

def co_first_name(name):
    parts = str(name or "").strip().split()
    return parts[0] if parts else "there"

def co_fill_template(tpl, order, settings):
    items = ", ".join(co_parse_items(order["note"]))
    code = (settings["coupon_code"] or "").strip() or "the code"
    pct = settings["coupon_percent"]
    pct_str = str(int(pct)) if float(pct).is_integer() else str(pct)
    return (
        str(tpl or "")
        .replace("{name}", order["customer"] or "there")
        .replace("{firstname}", co_first_name(order["customer"]))
        .replace("{employee}", order["assigned_to"] or "")
        .replace("{items}", items)
        .replace("{total}", f"${order['total_usd']:,.2f}")
        .replace("{code}", code)
        .replace("{percent}", pct_str)
    )

# api.whatsapp.com is WhatsApp's own click-to-chat endpoint. The wa.me
# shortlink 302-redirects through it and lands with a "#no_universal_links"
# fragment tacked on by WhatsApp's redirector — linking straight to
# api.whatsapp.com skips that hop entirely.
def co_wa_link(phone, text):
    digits = re.sub(r"\D", "", str(phone or ""))
    url = f"https://api.whatsapp.com/send?phone={digits}"
    if text:
        url += "&text=" + url_quote(text, safe="")
    return url

@st.cache_data(ttl=30)
@_resilient_google_call
def load_cancelled_orders():
    ws = get_co_ws()
    data = ws.get_all_values()
    orders = []
    for i, row in enumerate(data[1:], start=2):
        if len(row) < 1 or not row[0].strip():
            continue
        def _g(idx, default=""):
            return row[idx].strip() if len(row) > idx else default
        stage = _g(12, "wa1")
        orders.append({
            "row": i,
            "order_id": _g(0),
            "reference_id": _g(1),
            "customer": _g(2),
            "phone": _g(3),
            "address": _g(4),
            "note": _g(5),
            "usd_price": _parse_amount(_g(6)) or 0.0,
            "delivery_usd": _parse_amount(_g(7)) or 0.0,
            "total_usd": _parse_amount(_g(8)) or 0.0,
            "payment_status": _g(9),
            "creation_date": _g(10),
            "assigned_to": _g(11),
            "stage": stage if stage in CO_STAGE_ORDER else "wa1",
            "outcome": _g(13) or None,
            "notes": _g(14),
            "date_added": _g(15),
            "sent_at": _g(16),   # when she messaged this customer (empty = not yet)
        })
    return orders

# Roadrunner's date filter works on the date an order was CREATED — not on when it was delivered or
# cancelled — and deliveries lag creation (median 2 days, 99% within 8, a few up to a month). So the
# export has to reach back past the days you care about; overlapping the last export is harmless, since
# orders already handled are skipped.
RR_EXPORT_DAYS = 14        # how far back to export
RR_EXPORT_LAG_DAYS = 8     # 99% of orders are delivered within this many days of being created
RR_EXPORT_MAX_DAYS = 60    # never ask for more than this

def rr_export_start(last_done=None):
    """First creation date to export: 14 days back, or further if the last run was longer ago than that —
    the last run's orders were created up to ~8 days before it, so start from there to leave no gap."""
    today = date.today()
    start = today - timedelta(days=RR_EXPORT_DAYS)
    if last_done:
        start = min(start, last_done - timedelta(days=RR_EXPORT_LAG_DAYS))
    return max(start, today - timedelta(days=RR_EXPORT_MAX_DAYS))

def rr_export_span(data, name):
    """(first, last, rows): the creation dates a Roadrunner export covers, or None if unreadable."""
    try:
        f = io.BytesIO(data)
        f.name = name
        body = _read_roadrunner_table(f)
        dates = pd.to_datetime(body["Creation Date"], errors="coerce").dropna()
        rows = int((body["Order ID"].astype(str).str.strip() != "").sum())
        return (dates.min().date(), dates.max().date(), rows) if len(dates) else None
    except Exception:
        return None

def rr_date_hint(last_done=None):
    """Shown above the uploader: which dates to set on Roadrunner before exporting."""
    start, today = rr_export_start(last_done), date.today()
    st.info(
        f"**In Roadrunner, set the date filter to {start:%b} {start.day} – {today:%b} {today.day}** before exporting"
        + (f" (your last run was {last_done:%b} {last_done.day}; orders delivered since then were created up to a week "
           "before it, so the range starts earlier than that day)" if last_done else "")
        + ". That filter uses the date each order was *created*, not when it was delivered or cancelled — so don't "
        "start it from the last run's date. Overlapping your last export is fine: orders already handled are skipped.",
        icon=":material/event:",
    )

def rr_file_check(files, last_done=None):
    """Shown once file(s) are chosen: what dates they cover together, and a warning if that looks too short.
    Accepts one file or a list (Roadrunner caps an export at 500 orders, so a long range comes as several)."""
    files = list(files) if isinstance(files, (list, tuple)) else [files]
    spans = [(f, rr_export_span(f.getvalue(), f.name)) for f in files]
    good = [(f, sp) for f, sp in spans if sp]
    if not good:
        return
    first = min(sp[0] for _, sp in good)
    last = max(sp[1] for _, sp in good)
    n = sum(sp[2] for _, sp in good)
    today, rec_start = date.today(), rr_export_start(last_done)
    if len(files) == 1:
        st.caption(f"This file covers orders created {first:%b} {first.day} – {last:%b} {last.day} ({n} orders).")
    else:
        st.caption(
            f"These {len(files)} files together cover orders created {first:%b} {first.day} – {last:%b} {last.day} "
            f"({n} orders): "
            + " · ".join(f"{f.name} ({sp[2]})" if sp else f"{f.name} (unreadable)" for f, sp in spans)
        )
    if first > rec_start + timedelta(days=4):
        st.warning(
            f"The earliest file starts on {first:%b} {first.day}. Orders created before that but delivered or "
            f"cancelled recently are not in it. In Roadrunner set the date to **{rec_start:%b} {rec_start.day} – "
            f"{today:%b} {today.day}** and upload it again.",
            icon=":material/warning:",
        )
    if last < today - timedelta(days=1):
        st.warning(f"The latest file ends on {last:%b} {last.day}, so newer orders are missing. Export up to today.",
                   icon=":material/warning:")

def co_status_is_cancelled(raw):
    return bool(re.search("cancel", str(raw or ""), re.IGNORECASE))

def co_payment_status(raw):
    return "Paid" if re.match(r"^paid", str(raw or "").strip(), re.IGNORECASE) else "Unpaid (COD)"

# Roadrunner's daily export — parses .xlsx (via pandas/openpyxl) or .csv, finds
# the header row (it isn't always row 0), maps columns by name, and returns
# only rows whose Status contains "cancel". Cancelled-but-already-tracked
# orders are filtered out by the caller against load_cancelled_orders().
def _read_roadrunner_table(file):
    if file.name.lower().endswith(".csv"):
        raw = pd.read_csv(file, header=None, dtype=str, keep_default_na=False)
    else:
        raw = pd.read_excel(file, header=None, dtype=str, keep_default_na=False)

    header_idx = None
    for i in range(min(10, len(raw))):
        row_vals = [str(v).strip().lower() for v in raw.iloc[i].tolist()]
        if "order id" in row_vals:
            header_idx = i
            break
    if header_idx is None:
        raise ValueError('Couldn\'t find an "Order ID" column — is this the right export?')

    header = [str(v).strip() for v in raw.iloc[header_idx].tolist()]
    body = raw.iloc[header_idx + 1:].reset_index(drop=True)
    body.columns = header
    return body

def parse_roadrunner_export(file):
    body = _read_roadrunner_table(file)

    def col(name):
        return name if name in body.columns else None

    c_order = col("Order ID")
    if not c_order:
        raise ValueError('Couldn\'t find an "Order ID" column — is this the right export?')
    c_ref, c_usd, c_delivery, c_total, c_status, c_created, c_customer, c_phone, c_address, c_note = (
        col("Reference ID"), col("USD Price"), col("Delivery USD"), col("Total USD"),
        col("Status"), col("Creation Date"), col("Customer Name"), col("Phone"),
        col("Address"), col("Note"),
    )

    records, skipped = [], 0
    for _, r in body.iterrows():
        order_id = str(r.get(c_order, "")).strip()
        if not order_id:
            continue
        status_raw = r.get(c_status, "") if c_status else ""
        if not co_status_is_cancelled(status_raw):
            skipped += 1
            continue
        records.append({
            "order_id": order_id,
            "reference_id": str(r.get(c_ref, "")).strip() if c_ref else "",
            "customer": str(r.get(c_customer, "")).strip() if c_customer else "",
            "phone": str(r.get(c_phone, "")).strip() if c_phone else "",
            "address": str(r.get(c_address, "")).strip() if c_address else "",
            "note": str(r.get(c_note, "")).strip() if c_note else "",
            "usd_price": _parse_amount(r.get(c_usd, "")) or 0.0 if c_usd else 0.0,
            "delivery_usd": _parse_amount(r.get(c_delivery, "")) or 0.0 if c_delivery else 0.0,
            "total_usd": _parse_amount(r.get(c_total, "")) or 0.0 if c_total else 0.0,
            "payment_status": co_payment_status(status_raw),
            "creation_date": str(r.get(c_created, "")).strip() if c_created else "",
        })
    return records, len(body), skipped

# Roadrunner's Status cell is two states run together with no separator —
# "<payment state><delivery state>", e.g. "DeliveredDelivered" for a COD order
# that was delivered and collected, "PaidCanceled", "CanceledCanceled". A
# delivered order has been paid (the driver collected the cash), so delivery
# is what counts. Anchor on the END ("delivered" also appears mid-string in
# "DeliveredCanceled"-style states), and never trust an explicit "Unpaid…".
def rr_is_delivered(raw):
    s = re.sub(r"[^a-z]", "", str(raw or "").lower())
    return s.endswith("delivered") and not s.startswith("unpaid")

def parse_roadrunner_all_orders(file):
    body = _read_roadrunner_table(file)
    for needed in ("Order ID", "Reference ID", "Status"):
        if needed not in body.columns:
            raise ValueError(f'Couldn\'t find a "{needed}" column — is this the right export?')
    get = lambda r, c: str(r.get(c, "")).strip() if c in body.columns else ""
    records = []
    for _, r in body.iterrows():
        if not get(r, "Order ID"):
            continue
        records.append({
            "order_id": get(r, "Order ID"),
            "reference_id": get(r, "Reference ID"),
            "customer": get(r, "Customer Name"),
            "status": get(r, "Status"),
            "total_usd": _parse_amount(get(r, "Total USD")),
            "delivered": rr_is_delivered(get(r, "Status")),
            "deliver_date": get(r, "Deliver Date"),
            "created": get(r, "Creation Date"),
        })
    return records

def _shopify_request(method, url, **kwargs):
    """requests wrapper that backs off on Shopify's rate limit (HTTP 429)."""
    for attempt in range(4):
        resp = requests.request(method, url, headers=_SHOPIFY_HEADERS, timeout=30, **kwargs)
        if resp.status_code != 429 or attempt == 3:
            return resp
        time.sleep(float(resp.headers.get("Retry-After", 2)))

# Order numbers. A Roadrunner reference is "MHM" + the Shopify order NUMBER (MHM10010 → 10010). The Shopify
# order NAME is that number with a prefix typed by hand — "#1", "#2", sometimes without the "#" (#110000,
# #210002, 110004, #210008 …) — so a name can't be worked out from the reference, but the number can be matched.
SHOPIFY_NAME_PREFIXES = ("1", "2", "3")

def rr_counter(reference):
    """The Shopify order number in a Roadrunner reference ('MHM10010' → 10010), or None if it isn't one."""
    m = re.fullmatch(r"[A-Za-z]+(\d{4,5})", str(reference or "").strip())
    return int(m.group(1)) if m else None

def shopify_orders_by_counter(counters, with_payments=False):
    """{number: order} for the Shopify orders with these order numbers, whatever prefix their names carry.
    Each order is shaped like Shopify's REST order (id, name, total_price, financial_status, cancelled_at).
    With with_payments, also 'owed' (balance still to pay) and 'store_auths' / 'other_auths': payments that were
    authorized but not captured yet — store credit shows up that way until it's captured."""
    out = {}
    counters = sorted({int(c) for c in counters})
    extra = (
        "totalOutstandingSet { shopMoney { amount } } "
        "transactions(first: 8) { id kind status gateway manuallyCapturable amountSet { shopMoney { amount currencyCode } } } "
    ) if with_payments else ""
    query = (
        "query($q: String!) { orders(first: 45, query: $q) { nodes { id name number displayFinancialStatus "
        "cancelledAt totalPriceSet { shopMoney { amount } } " + extra + "} } }"
    )
    for i in range(0, len(counters), 15):
        chunk = counters[i:i + 15]
        q = " OR ".join(f"name:{p}{n}" for n in chunk for p in SHOPIFY_NAME_PREFIXES)
        resp = _shopify_request("POST", f"{_SHOPIFY_BASE}/graphql.json", json={"query": query, "variables": {"q": q}})
        resp.raise_for_status()
        body = resp.json()
        if body.get("errors"):
            raise Exception("; ".join(e.get("message", "") for e in body["errors"]))
        for o in body["data"]["orders"]["nodes"]:
            if o["number"] in chunk:   # the search ignores the prefix/#, so confirm by the number itself
                order = {
                    "admin_graphql_api_id": o["id"], "name": o["name"], "number": o["number"],
                    "total_price": o["totalPriceSet"]["shopMoney"]["amount"],
                    "financial_status": (o.get("displayFinancialStatus") or "").lower(),
                    "cancelled_at": o.get("cancelledAt"),
                }
                if with_payments:
                    order["owed"] = _parse_amount(o["totalOutstandingSet"]["shopMoney"]["amount"])
                    auths = [t for t in o.get("transactions") or []
                             if t["kind"] == "AUTHORIZATION" and t["status"] == "SUCCESS" and t["manuallyCapturable"]]
                    order["store_auths"] = [
                        {"id": t["id"], "amount": t["amountSet"]["shopMoney"]["amount"],
                         "currency": t["amountSet"]["shopMoney"]["currencyCode"]}
                        for t in auths if t["gateway"] == "shopify_store_credit"
                    ]
                    order["other_auths"] = [t for t in auths if t["gateway"] != "shopify_store_credit"]
                out[o["number"]] = order
    return out

@st.cache_data(ttl=900)
def co_shopify_names(counters):
    """{number: Shopify name} for the cancelled orders on screen (cached a few minutes)."""
    return {n: o["name"] for n, o in shopify_orders_by_counter(counters).items()}

def co_order_label(order, names):
    """How an order is shown on a card: its Shopify name if we can find it (#210010, 110004 → #110004), else
    the Roadrunner reference."""
    ref = (order["reference_id"] or "").strip()
    counter = rr_counter(ref)
    if counter is None:
        return ref or order["order_id"]
    if counter in names:
        return "#" + names[counter].lstrip("#")
    return f"#1{counter}" if counter < 10000 else ref.upper()   # before the number reached 10,000 the prefix was always 1

def shopify_mark_order_paid(order_gid):
    mutation = """
    mutation($input: OrderMarkAsPaidInput!) {
      orderMarkAsPaid(input: $input) {
        order { displayFinancialStatus }
        userErrors { message }
      }
    }"""
    resp = _shopify_request(
        "POST", f"{_SHOPIFY_BASE}/graphql.json",
        json={"query": mutation, "variables": {"input": {"id": order_gid}}},
    )
    if not resp.ok:
        raise Exception(f"{resp.status_code} {resp.text[:200]}")
    body = resp.json()
    if body.get("errors"):
        msg = "; ".join(e.get("message", "") for e in body["errors"])
        if "access denied" in msg.lower() or "write_orders" in msg.lower():
            msg += " — the Shopify app token needs the write_orders scope."
        raise Exception(msg)
    errs = (body["data"]["orderMarkAsPaid"] or {}).get("userErrors") or []
    if errs:
        raise Exception("; ".join(e["message"] for e in errs))

def shopify_capture_authorization(order_gid, auth):
    """Captures one authorized payment (store credit) on an order."""
    mutation = """
    mutation($input: OrderCaptureInput!) {
      orderCapture(input: $input) {
        transaction { id status }
        userErrors { message }
      }
    }"""
    resp = _shopify_request(
        "POST", f"{_SHOPIFY_BASE}/graphql.json",
        # No "finalCapture": store credit's gateway rejects it ("not supported for this payment gateway").
        json={"query": mutation, "variables": {"input": {
            "id": order_gid, "parentTransactionId": auth["id"], "amount": auth["amount"],
            "currency": auth["currency"],
        }}},
    )
    if not resp.ok:
        raise Exception(f"{resp.status_code} {resp.text[:200]}")
    body = resp.json()
    if body.get("errors"):
        raise Exception("; ".join(e.get("message", "") for e in body["errors"]))
    errs = (body["data"]["orderCapture"] or {}).get("userErrors") or []
    if errs:
        raise Exception("; ".join(e["message"] for e in errs))

def rr_date_range(delivered_records):
    """(first, last) delivery date of the given orders as date objects, or
    (None, None). Uses Deliver Date, falling back to Creation Date."""
    days = []
    for r in delivered_records:
        d = pd.to_datetime(r.get("deliver_date") or r.get("created"), errors="coerce")
        if pd.notna(d):
            days.append(d.date())
    return (min(days), max(days)) if days else (None, None)

# One line per Mark Paid run — dates and counts only, no customer details —
# so it's obvious which delivery dates were already covered by the last upload.
MARK_PAID_LOG_TAB = "Mark Paid Log"
MARK_PAID_LOG_COLUMNS = ["Run At", "User", "Deliveries From", "Deliveries To", "Marked Paid", "Failed", "Skipped", "Status"]
MARK_PAID_LOG_KEYS = ["run_at", "user", "from", "to", "marked", "failed", "skipped", "status"]

@st.cache_resource
@_resilient_google_call
def get_mark_paid_log_ws():
    sh = _spreadsheet()
    try:
        ws = sh.worksheet(MARK_PAID_LOG_TAB)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=MARK_PAID_LOG_TAB, rows=500, cols=len(MARK_PAID_LOG_COLUMNS))
        ws.append_row(MARK_PAID_LOG_COLUMNS)
        return ws
    # The first version of this tab had no Status column — add it in place.
    if "Status" not in ws.row_values(1):
        if ws.col_count < len(MARK_PAID_LOG_COLUMNS):
            ws.add_cols(len(MARK_PAID_LOG_COLUMNS) - ws.col_count)
        ws.update_cell(1, len(MARK_PAID_LOG_COLUMNS), "Status")
    return ws

@st.cache_data(ttl=60)
@_resilient_google_call
def load_last_mark_paid_run():
    rows = [r for r in get_mark_paid_log_ws().get_all_values()[1:] if r and r[0].strip()]
    if not rows:
        return None
    r = rows[-1] + [""] * len(MARK_PAID_LOG_COLUMNS)
    return dict(zip(MARK_PAID_LOG_KEYS, r))

# A run is logged as soon as it starts ("In progress") and its counts are
# refreshed as it goes, so a run that gets interrupted partway still leaves an
# accurate record instead of nothing.
@_resilient_google_call
def start_mark_paid_run(user, d_from, d_to, skipped):
    resp = get_mark_paid_log_ws().append_row([
        datetime.now().strftime("%Y-%m-%d %H:%M"), user,
        d_from.isoformat() if d_from else "", d_to.isoformat() if d_to else "",
        0, 0, skipped, "In progress",
    ])
    load_last_mark_paid_run.clear()
    return int(re.search(r"!\D*(\d+)", resp["updates"]["updatedRange"]).group(1))

@_resilient_google_call
def update_mark_paid_run(row, marked, failed, skipped, status):
    get_mark_paid_log_ws().update(values=[[marked, failed, skipped, status]], range_name=f"E{row}:H{row}")
    load_last_mark_paid_run.clear()

def add_cancelled_orders_batch(records, settings):
    ws = get_co_ws()
    rows, per_emp = [], {}
    today = datetime.now().strftime("%Y-%m-%d")
    for rec in sorted(records, key=lambda r: r["creation_date"]):
        emp = co_next_assignee(settings)
        per_emp[emp] = per_emp.get(emp, 0) + 1
        rows.append([
            rec["order_id"], rec["reference_id"], rec["customer"], rec["phone"],
            rec["address"], rec["note"], rec["usd_price"], rec["delivery_usd"],
            rec["total_usd"], rec["payment_status"], rec["creation_date"],
            emp, "wa1", "", "", today,
        ])
    if rows:
        ws.append_rows(rows)
    save_co_settings(settings)
    load_cancelled_orders.clear()
    return per_emp

def update_co_order(row, **fields):
    ws = get_co_ws()
    col_map = {"assigned_to": 12, "stage": 13, "outcome": 14, "notes": 15, "sent_at": 17}
    updates = []
    for key, value in fields.items():
        updates.append({"range": gspread.utils.rowcol_to_a1(row, col_map[key]), "values": [[value]]})
    if updates:
        ws.batch_update(updates)
    # Deliberately NOT clearing load_cancelled_orders' cache here — that forced
    # a full Sheet re-read (on top of the write above) on every single Yes/No/
    # notes click, which is what made those buttons feel laggy. The page
    # applies this exact change to its already-loaded list itself instead (see
    # co_local_patches in session_state); the cache still expires normally
    # (ttl=30) so other devices/sessions pick up the change shortly after, and
    # the "Refresh" button forces an immediate full resync for anyone who
    # wants one right away.
    patches = st.session_state.setdefault("co_local_patches", {})
    patches.setdefault(row, {}).update(fields)

# An order is "messaged" once she has sent the WhatsApp. Orders from the old call / coupon follow-up
# steps, and ones already marked recovered or lost, count as messaged too: they were contacted before.
def co_is_messaged(o):
    return bool(o["sent_at"]) or bool(o["outcome"]) or o["stage"] != "wa1"

def co_mark_messaged(rows):
    """Marks these orders as messaged (one sheet write)."""
    if not rows:
        return
    now = datetime.now().strftime("%Y-%m-%d %H:%M")
    get_co_ws().batch_update([
        {"range": gspread.utils.rowcol_to_a1(r, 17), "values": [[now]]} for r in rows
    ])
    patches = st.session_state.setdefault("co_local_patches", {})
    for r in rows:
        patches.setdefault(r, {}).update(sent_at=now)

def co_put_back(row):
    """Back to 'To message' — also clears any old follow-up stage or outcome."""
    update_co_order(row, stage="wa1", outcome="", sent_at="")

def co_ago(ts):
    """'today', 'yesterday', '3 days ago' for a 'YYYY-MM-DD HH:MM' timestamp."""
    try:
        days = (datetime.now().date() - datetime.strptime(ts[:10], "%Y-%m-%d").date()).days
    except ValueError:
        return ""
    return "today" if days <= 0 else "yesterday" if days == 1 else f"{days} days ago"

def co_added_label(d):
    """'today', 'yesterday' or 'Nov 27' for a 'YYYY-MM-DD' date (empty if unknown)."""
    try:
        day = datetime.strptime((d or "")[:10], "%Y-%m-%d").date()
    except ValueError:
        return ""
    days = (datetime.now().date() - day).days
    return "today" if days == 0 else "yesterday" if days == 1 else day.strftime("%b %d").replace(" 0", " ")

# Newer Streamlit lets st.link_button run a callback when it's clicked: then "Send WhatsApp" opens the
# chat AND marks the order as messaged in one click. Older versions can't, so the card keeps a
# "Mark messaged" button (the app checks which one it's running on).
_LINK_PARAMS = inspect.signature(st.link_button).parameters
CO_LINK_AUTOSENT = "on_click" in _LINK_PARAMS
CO_LINK_HAS_KEY = "key" in _LINK_PARAMS

# ─── Auth ─────────────────────────────────────────────────────────────────────

def _autofill_fix_script():
    """iOS Safari's saved-password autofill sets an input's value without firing the
    events React listens for, so Streamlit's widget state stays stale — the field
    looks filled but the app still sees the old (often empty) value, which reads as
    a wrong password. The animationstart/:-webkit-autofill trick alone isn't reliable
    enough (Keychain's QuickType-bar fill doesn't always trigger it the same way
    Safari's own form-fill styling does), so this resyncs on three independent
    triggers instead of just one: the autofill animation, losing focus, and — as a
    last-resort net — the moment ANY tap starts anywhere on the page, caught in the
    capture phase so it runs before Streamlit's own click handling does."""
    nonce = f"<!-- {datetime.now().isoformat()} -->"  # forces a fresh iframe reload every render
    script = nonce + """
<script>
try {
    const doc = window.parent.document;
    if (!doc.getElementById('__sm_autofill_fix_style__')) {
        const s = doc.createElement('style');
        s.id = '__sm_autofill_fix_style__';
        s.textContent = '@keyframes smAutoFill { from {} to {} } input:-webkit-autofill { animation-name: smAutoFill; }';
        doc.head.appendChild(s);
    }
    const setter = Object.getOwnPropertyDescriptor(window.parent.HTMLInputElement.prototype, 'value').set;
    function syncAll() {
        doc.querySelectorAll('[data-testid="stTextInputRootElement"] input').forEach(function (inp) {
            setter.call(inp, inp.value);
            inp.dispatchEvent(new Event('input', { bubbles: true }));
        });
    }
    doc.querySelectorAll('[data-testid="stTextInputRootElement"] input').forEach(function (inp) {
        if (inp.dataset.smAutofillHooked) return;
        inp.dataset.smAutofillHooked = '1';
        inp.addEventListener('animationstart', function (e) {
            if (e.animationName === 'smAutoFill') syncAll();
        });
        inp.addEventListener('blur', syncAll);
    });
    if (!doc.__smAutofillCaptureHooked) {
        doc.__smAutofillCaptureHooked = true;
        doc.addEventListener('pointerdown', syncAll, true);
        doc.addEventListener('touchstart', syncAll, true);
    }
} catch (e) {}
</script>
"""
    components.html(script, height=0)

def login_screen():
    if st.session_state.get("authenticated"):
        return True

    users = load_users()

    # Silent re-auth: session_state alone doesn't survive a real page reload (mobile
    # browsers in particular tear the whole session down on refresh/background-resume,
    # unlike a typical desktop soft-reload). A token in the URL does survive a reload,
    # so a matching one here logs the user back in without asking again.
    token = st.query_params.get("t")
    if token:
        token_hash = _hash_token(token)
        matched = next((u for u in users.values() if u["remember_hash"] and u["remember_hash"] == token_hash), None)
        if matched:
            st.session_state.authenticated = True
            st.session_state.username = matched["username"]
            st.session_state.role = matched["role"]
            st.session_state.pages = effective_pages(matched)
            return True
        del st.query_params["t"]  # stale/revoked token — drop it so it stops being tried

    st.markdown("""
    <style>
    [data-testid="stAppViewContainer"] { background: #f4f5f7; }
    [data-testid="stForm"] { border: none !important; padding: 0 !important; background: transparent !important; }
    </style>
    """, unsafe_allow_html=True)

    col = st.columns([1, 1.2, 1])[1]
    with col:
        st.markdown("<br><br>", unsafe_allow_html=True)
        st.markdown(
            '<div style="width:56px;height:56px;border-radius:50%;background:#e6394f;'
            'display:flex;align-items:center;justify-content:center;margin:0 auto 0.9rem;'
            'font-family:\'Inter\',sans-serif;font-weight:700;font-size:1.3rem;color:#fff;">SM</div>',
            unsafe_allow_html=True,
        )
        st.markdown('<p style="font-family:\'Inter\',sans-serif;font-size:1.5rem;font-weight:700;color:#1f232c;text-align:center;letter-spacing:0">Sweet Mayhem</p>', unsafe_allow_html=True)
        st.markdown('<p style="font-size:0.7rem;color:#8b8f9b;text-align:center;letter-spacing:0.15em;text-transform:uppercase;margin-top:-1rem">Fulfillment Studio</p>', unsafe_allow_html=True)
        st.markdown("<br>", unsafe_allow_html=True)

        if not users:
            st.info("No accounts exist yet. Create the first admin account to get started.")
            new_user = st.text_input("Admin username")
            new_pass = st.text_input("Admin password", type="password")
            confirm = st.text_input("Confirm password", type="password")
            if st.button("Create Admin Account", type="primary", use_container_width=True):
                if not new_user.strip() or not new_pass:
                    st.error("Username and password are required.")
                elif new_pass != confirm:
                    st.error("Passwords don't match.")
                else:
                    create_user(new_user.strip(), new_pass, "admin", ALL_PAGES)
                    st.success("Admin account created — please sign in.")
                    st.rerun()
        else:
            # Submits both fields as one atomic unit rather than two independent widgets
            # each syncing to the server on their own.
            with st.form("login_form", clear_on_submit=False):
                username = st.text_input("Username", autocomplete="username")
                pwd = st.text_input(
                    "Password", type="password", placeholder="Enter password",
                    autocomplete="current-password",
                )
                submitted = st.form_submit_button("Sign In", type="primary", use_container_width=True)

            if submitted:
                u = users.get(username.strip().lower())
                if u and verify_password(pwd, u["password_hash"]):
                    st.session_state.authenticated = True
                    st.session_state.username = u["username"]
                    st.session_state.role = u["role"]
                    st.session_state.pages = effective_pages(u)
                    # "Remember me" is a convenience — if saving it fails (e.g. the
                    # sheet is temporarily read-only), still let the person in.
                    try:
                        st.query_params["t"] = issue_remember_token(u["row"])
                    except Exception:
                        pass
                    st.rerun()
                else:
                    st.error("Incorrect username or password.")

    _autofill_fix_script()
    return False

if not login_screen():
    st.stop()

@st.cache_data(ttl=60)
@_resilient_google_call
def load_inventory():
    ws = get_ws()
    data = ws.get_all_values()
    inv = {}
    for i, row in enumerate(data[1:], start=2):
        if len(row) < 4:
            continue
        p, c, s, q = row[0].strip(), row[1].strip(), row[2].strip(), row[3]
        if not p or not c or not s:
            continue
        try:
            qty = int(q)
        except (ValueError, TypeError):
            qty = 0
        key = (p.lower(), c.lower(), s.lower())
        if key not in inv:
            inv[key] = {"product": p, "color": c, "size": s, "qty": qty, "row": i}
    return inv

def batch_update_qty(ws, updates):
    ws.batch_update([
        {"range": f"D{row}", "values": [[qty]]}
        for row, qty in updates
    ])
    load_inventory.clear()

PRODUCT_PRICES_TAB = "Product Prices"

@st.cache_resource
@_resilient_google_call
def get_product_prices_ws():
    sh = _spreadsheet()
    try:
        return sh.worksheet(PRODUCT_PRICES_TAB)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=PRODUCT_PRICES_TAB, rows=200, cols=2)
        ws.append_row(["Product", "Unit Price"])
        return ws

@st.cache_data(ttl=120)
@_resilient_google_call
def load_product_prices():
    """Product -> fixed unit price, used to pre-fill Shipment Details' Add New
    Shipment form so prices stay consistent across batches instead of being
    retyped (and potentially mistyped) every time."""
    ws = get_product_prices_ws()
    data = ws.get_all_values()
    prices = {}
    for row in data[1:]:
        if len(row) < 2 or not row[0].strip():
            continue
        try:
            prices[row[0].strip()] = float(row[1])
        except (ValueError, TypeError):
            continue
    return prices

def set_product_prices(updates):
    """updates: dict of product -> unit price. Updates existing rows in place,
    appends new ones for products not yet tracked."""
    ws = get_product_prices_ws()
    data = ws.get_all_values()
    remaining = dict(updates)
    for i, row in enumerate(data[1:], start=2):
        if row and row[0].strip() in remaining:
            ws.update_cell(i, 2, remaining.pop(row[0].strip()))
    if remaining:
        ws.append_rows([[product, price] for product, price in remaining.items()])
    load_product_prices.clear()

# ─── Shopify ──────────────────────────────────────────────────────────────────

_SHOPIFY_STORE   = st.secrets["shopify"]["store"]
_SHOPIFY_TOKEN   = st.secrets["shopify"]["access_token"]
_SHOPIFY_VERSION = st.secrets["shopify"]["api_version"]
_SHOPIFY_HEADERS = {"X-Shopify-Access-Token": _SHOPIFY_TOKEN, "Content-Type": "application/json"}
_SHOPIFY_BASE    = f"https://{_SHOPIFY_STORE}/admin/api/{_SHOPIFY_VERSION}"

def _order_phone(o):
    shipping = o.get("shipping_address") or {}
    customer = o.get("customer") or {}
    return (shipping.get("phone") or o.get("phone") or customer.get("phone") or "").strip()

# A courier-pickup line item for a refund — added to the order on purpose as
# a marker so the driver knows to go collect an item rather than deliver one.
# An order made up of this (alone or alongside real products) should always
# be fulfillable and this item should never block on or consume real
# inventory, since nothing real is actually being shipped out for it.
PICKUP_ITEM_NAME = "سحب"

# Line items that are not products: the courier-pickup marker above and the "extension" custom item
# (a delivery-time extension added to an order). Neither is in the inventory sheet, so they never need
# or consume stock, and must not make an order get skipped as "Can't parse".
NON_STOCK_ITEM_NAMES = {PICKUP_ITEM_NAME.lower(), "extension"}

def is_non_stock_item(name):
    return str(name or "").strip().lower() in NON_STOCK_ITEM_NAMES

def _parse_order(o):
    items = [
        {"name": li["name"], "quantity": li.get("fulfillable_quantity", li["quantity"])}
        for li in o["line_items"]
        if li.get("fulfillable_quantity", li["quantity"]) > 0
    ]
    if not items:
        return None
    return {
        "name": o["name"],
        "id": o["id"],
        "email": o.get("email", ""),
        "phone": _order_phone(o),
        "created_at": o["created_at"],
        "line_items": items,
        "note": (o.get("note") or "").strip(),
    }

def fetch_shopify_orders():
    """Every open unfulfilled order, oldest first. Shopify returns at most 250 per page and the NEWEST first, so
    without following the pages the oldest orders were silently left out once the backlog passed 250 — and the
    newer ones got the stock."""
    orders, url, params = [], f"{_SHOPIFY_BASE}/orders.json", {"fulfillment_status": "unfulfilled", "status": "open", "limit": 250}
    for _ in range(40):   # 40 pages × 250 is far beyond any real backlog; just a stop against a loop
        resp = requests.get(url, headers=_SHOPIFY_HEADERS, params=params)
        resp.raise_for_status()
        orders += [_parse_order(o) for o in resp.json()["orders"]]
        next_url = None
        for part in resp.headers.get("Link", "").split(","):
            if 'rel="next"' in part and "<" in part:
                next_url = part[part.find("<") + 1:part.find(">")]
        if not next_url:
            break
        url, params = next_url, None
    return sorted([o for o in orders if o], key=lambda x: x["created_at"])

def fetch_shopify_order_by_name(order_name):
    name = order_name.strip().lstrip("#")
    resp = requests.get(
        f"{_SHOPIFY_BASE}/orders.json",
        headers=_SHOPIFY_HEADERS,
        params={"name": f"#{name}", "status": "any", "limit": 5},
    )
    resp.raise_for_status()
    results = resp.json().get("orders", [])
    if not results:
        # Typed the number without the prefix you add on Shopify (10010, MHM10010, or 110004 when the name has
        # no "#")? Find it by order number instead.
        counter = rr_counter(name)
        if counter is None and re.fullmatch(r"\d{4,5}", name):
            counter = int(name)
        elif counter is None and re.fullmatch(r"[123]\d{5}", name):
            counter = int(name[1:])
        found = shopify_orders_by_counter([counter]).get(counter) if counter else None
        if found:
            by_id = requests.get(
                f"{_SHOPIFY_BASE}/orders/{found['admin_graphql_api_id'].rsplit('/', 1)[1]}.json",
                headers=_SHOPIFY_HEADERS,
            )
            by_id.raise_for_status()
            results = [by_id.json()["order"]]
            name = found["name"].lstrip("#")
    if not results:
        raise Exception(f"Order #{name} not found in Shopify.")
    o = results[0]
    parsed = _parse_order(o)
    if not parsed:
        raise Exception(f"Order #{name} has no unfulfilled items.")
    return [parsed]

def shopify_fulfill_order(order_id):
    fo_resp = requests.get(f"{_SHOPIFY_BASE}/orders/{order_id}/fulfillment_orders.json", headers=_SHOPIFY_HEADERS)
    if not fo_resp.ok:
        raise Exception(f"Failed to get fulfillment orders: {fo_resp.status_code} {fo_resp.text}")
    fulfillment_orders = fo_resp.json().get("fulfillment_orders", [])
    SKIP = {"closed", "cancelled", "fulfilled", "incomplete"}
    fo_ids = [
        {"fulfillment_order_id": fo["id"]}
        for fo in fulfillment_orders
        if fo["status"] not in SKIP
    ]
    if not fo_ids:
        statuses = [fo["status"] for fo in fulfillment_orders]
        raise Exception(f"No fulfillable fulfillment orders (statuses: {statuses})")
    payload = {
        "fulfillment": {
            "line_items_by_fulfillment_order": fo_ids,
            "notify_customer": False,
        }
    }
    f_resp = requests.post(f"{_SHOPIFY_BASE}/fulfillments.json", headers=_SHOPIFY_HEADERS, json=payload)
    if not f_resp.ok:
        raise Exception(f"Fulfillment failed: {f_resp.status_code} {f_resp.text}")

@st.cache_resource
def get_primary_location_id():
    resp = requests.get(f"{_SHOPIFY_BASE}/locations.json", headers=_SHOPIFY_HEADERS)
    resp.raise_for_status()
    locations = resp.json().get("locations", [])
    if not locations:
        raise Exception("No Shopify locations found.")
    return locations[0]["id"]

@st.cache_data(ttl=600)
def fetch_shopify_variant_map():
    """(product, color, size) [lowercased] -> inventory_item_id, for restock syncing."""
    result = {}
    url = f"{_SHOPIFY_BASE}/products.json"
    params = {"limit": 250, "fields": "id,title,status,variants"}
    while url:
        resp = requests.get(url, headers=_SHOPIFY_HEADERS, params=params)
        resp.raise_for_status()
        for p in resp.json().get("products", []):
            if p.get("status") != "active":
                continue  # a draft/archived copy with the same title would shadow the live one
            for v in p.get("variants", []):
                parts = (v.get("title") or "").split(" / ", 1)
                if len(parts) != 2:
                    continue
                color, size = parts[0].strip(), parts[1].strip()
                key = (p["title"].lower(), color.lower(), size.lower())
                if key not in result:
                    result[key] = v["inventory_item_id"]
        next_url = None
        for part in resp.headers.get("Link", "").split(","):
            if 'rel="next"' in part and "<" in part:
                next_url = part[part.find("<") + 1:part.find(">")]
        url, params = next_url, None
    return result

@st.cache_data(ttl=600)
@_resilient_shopify_call
def fetch_shopify_color_images():
    """(product title, color) [lowercased] -> that color's own variant image URL."""
    result = {}
    url = f"{_SHOPIFY_BASE}/products.json"
    params = {"limit": 250, "fields": "title,status,images,variants"}
    while url:
        resp = requests.get(url, headers=_SHOPIFY_HEADERS, params=params)
        resp.raise_for_status()
        for p in resp.json().get("products", []):
            if p.get("status") != "active":
                continue
            srcs = {i["id"]: i["src"] for i in p.get("images", [])}
            for v in p.get("variants", []):
                parts = (v.get("title") or "").split(" / ", 1)
                src = srcs.get(v.get("image_id"))
                if len(parts) == 2 and src:
                    result.setdefault((p["title"].lower(), parts[0].strip().lower()), src)
        next_url = None
        for part in resp.headers.get("Link", "").split(","):
            if 'rel="next"' in part and "<" in part:
                next_url = part[part.find("<") + 1:part.find(">")]
        url, params = next_url, None
    return result

def _match_color_image(color_images, product, color):
    """That color's own photo, matching the product title the same
    exact-then-fuzzy way as _match_product_image. None if there isn't one."""
    pk, ck = product.lower(), color.lower()
    if (pk, ck) in color_images:
        return color_images[(pk, ck)]
    best, ratio = None, 0.75
    for (p, c), src in color_images.items():
        if c != ck:
            continue
        r = SequenceMatcher(None, pk, p).ratio()
        if r > ratio:
            ratio, best = r, src
    return best

@st.cache_data(ttl=600)
@_resilient_shopify_call
def fetch_shopify_product_images():
    """product title (lowercased) -> featured image URL, for small thumbnails
    in Purchase Orders. Missing/never-set images just come back absent."""
    result = {}
    url = f"{_SHOPIFY_BASE}/products.json"
    params = {"limit": 250, "fields": "title,image,status"}
    while url:
        resp = requests.get(url, headers=_SHOPIFY_HEADERS, params=params)
        resp.raise_for_status()
        for p in resp.json().get("products", []):
            if p.get("status") != "active":
                continue
            img = p.get("image")
            if img and img.get("src"):
                result[p["title"].lower()] = img["src"]
        next_url = None
        for part in resp.headers.get("Link", "").split(","):
            if 'rel="next"' in part and "<" in part:
                next_url = part[part.find("<") + 1:part.find(">")]
        url, params = next_url, None
    return result

def _match_product_image(product_images, product):
    """Same exact-then-fuzzy lookup as find_shopify_inventory_item — the
    inventory sheet's product names don't always match Shopify's titles
    word-for-word (e.g. a sheet's "Seamless Deep V Push-Up Bra" vs. Shopify's
    "Seamless Deep V Push-Up Wireless Bra")."""
    key = product.lower()
    if key in product_images:
        return product_images[key]
    best, ratio = None, 0.75
    for p, url in product_images.items():
        r = SequenceMatcher(None, key, p).ratio()
        if r > ratio:
            ratio, best = r, url
    return best

@st.cache_data(ttl=600)
def fetch_shopify_available_by_key():
    """(product, color, size) [lowercased] -> {"available": qty, "continue_oos": bool}.
    Available (not on_hand) is what actually blocks a sale, so it's what
    determines whether a variant counts as out-of-stock for a given day's
    snapshot. continue_oos reflects Shopify's "Continue selling when out of
    stock" setting (inventoryPolicy == CONTINUE) — when on, the variant can
    always be sold regardless of Available, so no day should ever count as
    out-of-stock for it. Matches the same (product, color, size) key format
    load_inventory() uses."""
    location_id = get_primary_location_id()
    result = {}
    cursor = None
    query = """
    query($cursor: String, $locationId: ID!) {
      products(first: 100, after: $cursor) {
        edges {
          node {
            title
            status
            variants(first: 100) {
              edges {
                node {
                  title
                  inventoryPolicy
                  inventoryItem {
                    inventoryLevel(locationId: $locationId) {
                      quantities(names: ["available"]) { quantity }
                    }
                  }
                }
              }
            }
          }
        }
        pageInfo { hasNextPage endCursor }
      }
    }
    """
    while True:
        resp = requests.post(
            f"{_SHOPIFY_BASE}/graphql.json", headers=_SHOPIFY_HEADERS,
            json={"query": query, "variables": {"cursor": cursor, "locationId": _gid("Location", location_id)}},
        )
        resp.raise_for_status()
        data = resp.json()
        if data.get("errors"):
            raise Exception("; ".join(e["message"] for e in data["errors"]))
        products_page = data["data"]["products"]
        for edge in products_page["edges"]:
            p = edge["node"]
            if p.get("status") != "ACTIVE":
                continue
            for ve in p["variants"]["edges"]:
                v = ve["node"]
                parts = (v.get("title") or "").split(" / ", 1)
                if len(parts) != 2:
                    continue
                color, size = parts[0].strip(), parts[1].strip()
                level = v["inventoryItem"].get("inventoryLevel")
                qty = level["quantities"][0]["quantity"] if level else 0
                key = (p["title"].lower(), color.lower(), size.lower())
                result[key] = {"available": qty, "continue_oos": v.get("inventoryPolicy") == "CONTINUE"}
        if products_page["pageInfo"]["hasNextPage"]:
            cursor = products_page["pageInfo"]["endCursor"]
        else:
            break
    return result

@st.cache_data(ttl=120)
def fetch_shopify_catalog():
    """Every variant of every active Shopify product: [{product, color, size, on_hand}]."""
    location_id = get_primary_location_id()
    out, cursor = [], None
    query = """
    query($cursor: String, $locationId: ID!) {
      products(first: 50, after: $cursor) {
        edges { node { title status variants(first: 100) { edges { node { title
          inventoryItem { inventoryLevel(locationId: $locationId) { quantities(names: ["on_hand"]) { quantity } } }
        } } } } }
        pageInfo { hasNextPage endCursor }
      }
    }
    """
    while True:
        resp = requests.post(
            f"{_SHOPIFY_BASE}/graphql.json", headers=_SHOPIFY_HEADERS,
            json={"query": query, "variables": {"cursor": cursor, "locationId": _gid("Location", location_id)}},
        )
        resp.raise_for_status()
        data = resp.json()
        if data.get("errors"):
            raise Exception("; ".join(e["message"] for e in data["errors"]))
        page = data["data"]["products"]
        for edge in page["edges"]:
            p = edge["node"]
            if p.get("status") != "ACTIVE":
                continue
            for ve in p["variants"]["edges"]:
                v = ve["node"]
                parts = (v.get("title") or "").split(" / ", 1)
                if len(parts) != 2:
                    continue
                level = v["inventoryItem"].get("inventoryLevel")
                out.append({"product": p["title"].strip(), "color": parts[0].strip(), "size": parts[1].strip(),
                            "on_hand": level["quantities"][0]["quantity"] if level else 0})
        if page["pageInfo"]["hasNextPage"]:
            cursor = page["pageInfo"]["endCursor"]
        else:
            break
    return out

def _same_product(a, b):
    """True when one title's words are all inside the other's, e.g. Studio's
    "Seamless Deep V Push-Up Bra" and Shopify's "Seamless Deep V Push-Up Wireless Bra"."""
    wa, wb = set(a.lower().split()), set(b.lower().split())
    return bool(wa and wb) and (wa <= wb or wb <= wa)

def shopify_variants_missing_from_studio(inv, catalog):
    """(missing variants, titles skipped because Studio already has that product under a similar name).
    These are the Shopify variants that Demand & Reorder, fulfillment and restock can't see yet."""
    studio_titles = {k[0] for k in inv}
    missing, skipped = [], set()
    for v in catalog:
        title = v["product"].lower()
        if (title, v["color"].lower(), v["size"].lower()) in inv:
            continue
        if title not in studio_titles and any(_same_product(title, t) for t in studio_titles):
            skipped.add(v["product"])
            continue
        missing.append(v)
    return missing, sorted(skipped)

def find_shopify_inventory_item(variant_map, product, color, size):
    """Same exact-color/size + fuzzy-product-name matching as find_key(), applied to
    Shopify's variant list instead of the Google Sheet inventory."""
    exact = (product.lower(), color.lower(), size.lower())
    if exact in variant_map:
        return variant_map[exact]
    best, ratio = None, 0.75
    for key, item_id in variant_map.items():
        p, c, s = key
        if c != color.lower() or s != size.lower():
            continue
        r = SequenceMatcher(None, product.lower(), p).ratio()
        if r > ratio:
            ratio, best = r, item_id
    return best

def _gid(resource, numeric_id):
    return f"gid://shopify/{resource}/{numeric_id}"

def _current_shopify_onhand(inventory_item_id, location_id):
    query = """
    query currentOnHand($itemId: ID!, $locationId: ID!) {
      inventoryItem(id: $itemId) {
        inventoryLevel(locationId: $locationId) {
          quantities(names: ["on_hand"]) { quantity }
        }
      }
    }
    """
    variables = {
        "itemId": _gid("InventoryItem", inventory_item_id),
        "locationId": _gid("Location", location_id),
    }
    resp = requests.post(
        f"{_SHOPIFY_BASE}/graphql.json",
        headers=_SHOPIFY_HEADERS,
        json={"query": query, "variables": variables},
    )
    if not resp.ok:
        raise Exception(f"{resp.status_code} {resp.text}")
    data = resp.json()
    if data.get("errors"):
        raise Exception("; ".join(e["message"] for e in data["errors"]))
    level = (data.get("data") or {}).get("inventoryItem", {}).get("inventoryLevel")
    if not level:
        raise Exception("No inventory level found for this item at this location.")
    return level["quantities"][0]["quantity"]

def add_shopify_onhand_quantity(inventory_item_id, location_id, delta):
    """Adds delta to whatever Shopify's 'On hand' quantity (not 'Available') currently
    is — does not overwrite it to match the sheet, so manual additions made directly
    in Shopify (e.g. for incoming batches) aren't clobbered."""
    current = _current_shopify_onhand(inventory_item_id, location_id)
    _write_shopify_onhand(inventory_item_id, location_id, current + delta, current)

def set_shopify_onhand_quantity(inventory_item_id, location_id, quantity):
    """Sets Shopify's 'On hand' quantity to exactly this number (used when a quantity is
    edited by hand in the app, so Shopify matches). Safe to repeat: setting the same
    number twice is a no-op."""
    current = _current_shopify_onhand(inventory_item_id, location_id)
    if current != quantity:
        _write_shopify_onhand(inventory_item_id, location_id, quantity, current)

def _write_shopify_onhand(inventory_item_id, location_id, quantity, current):
    query = """
    mutation setOnHand($input: InventorySetQuantitiesInput!, $key: String!) {
      inventorySetQuantities(input: $input) @idempotent(key: $key) {
        userErrors { field message }
      }
    }
    """
    variables = {
        "input": {
            "name": "on_hand",
            "reason": "correction",
            "quantities": [{
                "inventoryItemId": _gid("InventoryItem", inventory_item_id),
                "locationId": _gid("Location", location_id),
                "quantity": quantity,
                "changeFromQuantity": current,
            }],
        },
        "key": str(uuid.uuid4()),
    }
    resp = requests.post(
        f"{_SHOPIFY_BASE}/graphql.json",
        headers=_SHOPIFY_HEADERS,
        json={"query": query, "variables": variables},
    )
    if not resp.ok:
        raise Exception(f"{resp.status_code} {resp.text}")
    data = resp.json()
    if data.get("errors"):
        raise Exception("; ".join(e["message"] for e in data["errors"]))
    errors = data.get("data", {}).get("inventorySetQuantities", {}).get("userErrors", [])
    if errors:
        raise Exception("; ".join(e["message"] for e in errors))

# ─── Logic ────────────────────────────────────────────────────────────────────

def parse_lineitem_name(name):
    if not name or str(name).strip().lower() in ("nan", ""):
        return None, None, None
    name = str(name).strip()
    di = name.rfind(" - ")
    if di == -1:
        return None, None, None
    product = name[:di].strip()
    cs = name[di + 3:].strip()
    si = cs.rfind(" / ")
    if si == -1:
        return product, cs, None
    return product, cs[:si].strip(), cs[si + 3:].strip()

def find_key(inv, product, color, size):
    exact = (product.lower(), color.lower(), size.lower())
    if exact in inv:
        return exact
    best, ratio = None, 0.75
    for key in inv:
        ip, ic, is_ = key
        if ic != color.lower() or is_ != size.lower():
            continue
        r = SequenceMatcher(None, product.lower(), ip).ratio()
        if r > ratio:
            ratio, best = r, key
    return best

def load_orders(file):
    if file.name.lower().endswith(".csv"):
        df = pd.read_csv(file, dtype=str, low_memory=False)
    else:
        df = pd.read_excel(file, dtype=str)
    df.columns = [c.strip() for c in df.columns]
    required = ["Name", "Fulfillment Status", "Created at", "Lineitem quantity", "Lineitem name"]
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise ValueError(f"Missing columns: {missing}")
    unf = set(df.loc[df["Fulfillment Status"].str.strip().str.lower() == "unfulfilled", "Name"])
    if not unf:
        return []
    df_u = df[df["Name"].isin(unf)].copy()
    orders = {}
    for _, row in df_u.iterrows():
        name = str(row["Name"]).strip()
        if name not in orders:
            phone = str(row.get("Shipping Phone") or row.get("Phone") or "").strip()
            orders[name] = {
                "name": name,
                "email": str(row.get("Email", "")).strip(),
                "phone": "" if phone.lower() == "nan" else phone,
                "created_at": str(row.get("Created at", "")).strip(),
                "line_items": [],
            }
        li = str(row.get("Lineitem name", "")).strip()
        try:
            qty = int(float(str(row.get("Lineitem quantity", 1))))
        except Exception:
            qty = 1
        if li and li.lower() != "nan":
            orders[name]["line_items"].append({"name": li, "quantity": qty})
    return sorted(orders.values(), key=lambda x: x["created_at"])

def determine_fulfillable(orders, inv):
    working = deepcopy(inv)
    fulfillable, skipped = [], []
    for order in orders:
        reasons, reqs = [], {}
        for item in order["line_items"]:
            if is_non_stock_item(item["name"]):
                # Courier pickup marker, not a real product — doesn't need
                # or consume any inventory, so just skip checking it.
                continue
            p, c, s = parse_lineitem_name(item["name"])
            if not p or not s:
                reasons.append(f"Can't parse: '{item['name']}'")
                continue
            if not c:
                reasons.append(f"No color in: '{item['name']}'")
                continue
            k = find_key(working, p, c, s)
            if k is None:
                reasons.append(f"Not in inventory: {p} — {c} / {s}")
                continue
            reqs[k] = reqs.get(k, 0) + item["quantity"]
        # Checked for every item that did resolve, regardless of whether some
        # other item on the same order failed to parse — one order can have
        # several different problems and all of them should be reported, not
        # just whichever came first.
        for k, need in reqs.items():
            have = working[k]["qty"]
            if have < need:
                v = working[k]
                reasons.append(f"Low stock: {v['product']} — {v['color']} / {v['size']} (need {need}, have {have})")
        if not reasons:
            for k, q in reqs.items():
                working[k]["qty"] -= q
            fulfillable.append(order)
        else:
            order["skip_reason"] = "; ".join(reasons)
            skipped.append(order)
    return fulfillable, skipped, working

def skipped_items_summary(skipped, left_inv):
    """Totals per item across all skipped orders. left_inv is the stock left after the orders that
    are ready to fulfill. "Short by" is how many more units it takes to ship every skipped order."""
    items = {}
    for order in skipped:
        for item in order["line_items"]:
            if is_non_stock_item(item["name"]):
                continue
            p, c, s = parse_lineitem_name(item["name"])
            k = find_key(left_inv, p, c, s) if p and c and s else None
            if k is not None:
                v = left_inv[k]
                row = items.setdefault(k, {"Product": v["product"], "Color": v["color"], "Size": v["size"],
                                           "Needed": 0, "In stock": max(0, v["qty"]), "orders": set()})
            else:
                label = (p or item["name"].strip(), c or "—", s or "—")
                row = items.setdefault(("missing",) + tuple(x.lower() for x in label), {
                    "Product": label[0], "Color": label[1], "Size": label[2],
                    "Needed": 0, "In stock": 0, "orders": set()})
            row["Needed"] += item["quantity"]
            row["orders"].add(order["name"])
    rows = [{**{k: r[k] for k in ("Product", "Color", "Size", "Needed", "In stock")},
             "Short by": max(0, r["Needed"] - r["In stock"]), "Orders waiting": len(r["orders"]),
             "_orders": r["orders"]} for r in items.values()]
    rows.sort(key=lambda r: (-r["Short by"], -r["Orders waiting"], r["Product"], r["Color"], _size_sort_key(r["Size"])))
    return rows

def recalc_inv(orig, fulfillable):
    new = deepcopy(orig)
    for order in fulfillable:
        for item in order["line_items"]:
            if is_non_stock_item(item["name"]):
                continue
            p, c, s = parse_lineitem_name(item["name"])
            if p and c and s:
                k = find_key(new, p, c, s)
                if k:
                    new[k]["qty"] -= item["quantity"]
    return new

def force_deduct(orders, inv):
    """Inventory after force-fulfilling these orders. Every item takes whatever the sheet has, never below 0.
    An item that is out of stock, only partly in stock, or not in the sheet at all is simply fulfilled without
    taking the missing part. Returns (new_inv, notes) where notes[order name] lists what wasn't fully covered."""
    working = deepcopy(inv)
    notes = {}
    for order in orders:
        short = []
        for item in order["line_items"]:
            if is_non_stock_item(item["name"]):
                continue
            p, c, s = parse_lineitem_name(item["name"])
            k = find_key(working, p, c, s) if (p and c and s) else None
            if k is None:
                short.append(f"{item['name']} (not in the sheet)")
                continue
            have = max(working[k]["qty"], 0)
            take = min(item["quantity"], have)
            working[k]["qty"] -= take
            if take < item["quantity"]:
                short.append(f"{item['name']} (took {take} of {item['quantity']})")
        notes[order["name"]] = short
    return working, notes

# ─── Rebalance: undo fulfillments so older orders get the stock first ─────────
# The Fulfill page gives stock out oldest-first, but only to the orders it could see. When it saw just the
# newest orders (more than 250 waiting), newer orders took stock that older ones needed. This re-runs the
# allocation oldest-first over a day's fulfilled orders plus everything still waiting, and cancels the Shopify
# fulfillment of the orders that wouldn't have got stock — putting their stock back in the sheet.

REBALANCE_LOG_TAB = "Rebalance Log"
try:
    from zoneinfo import ZoneInfo
    BEIRUT = ZoneInfo("Asia/Beirut")
except Exception:   # no tz database on this machine: fixed UTC+2
    BEIRUT = timezone(timedelta(hours=2))

_RB_QUERY = (
    "query($q: String!, $after: String) { orders(first: 30, after: $after, query: $q, sortKey: UPDATED_AT, reverse: true) { "
    "pageInfo { hasNextPage endCursor } nodes { id name number createdAt "
    "fulfillments { id status createdAt } lineItems(first: 20) { nodes { name currentQuantity } } } } }"
)

def shopify_fulfilled_since(since):
    """Fully fulfilled orders updated since `since` (an aware datetime), as parsed order dicts."""
    out, after = [], None
    q = f"fulfillment_status:fulfilled updated_at:>={since.astimezone(timezone.utc):%Y-%m-%dT%H:%M:%SZ}"
    for _ in range(80):
        resp = _shopify_request("POST", f"{_SHOPIFY_BASE}/graphql.json",
                                json={"query": _RB_QUERY, "variables": {"q": q, "after": after}})
        resp.raise_for_status()
        body = resp.json()
        if body.get("errors"):
            raise Exception("; ".join(e.get("message", "") for e in body["errors"]))
        page = body["data"]["orders"]
        for o in page["nodes"]:
            fs = [{"id": f["id"], "at": datetime.fromisoformat(f["createdAt"].replace("Z", "+00:00"))}
                  for f in o.get("fulfillments") or [] if f["status"] == "SUCCESS"]
            if not fs:
                continue
            out.append({
                "id": o["id"].rsplit("/", 1)[1], "name": o["name"], "number": o["number"], "created_at": o["createdAt"],
                "line_items": [{"name": li["name"], "quantity": li["currentQuantity"]}
                               for li in o["lineItems"]["nodes"] if li["currentQuantity"] > 0],
                "fulfillments": fs,
            })
        if not page["pageInfo"]["hasNextPage"]:
            break
        after = page["pageInfo"]["endCursor"]
    return out

def rb_runs(orders, gap_seconds=120):
    """Groups fulfillment times into runs; a pause of 2+ minutes starts a new run."""
    events = sorted((f["at"], o["id"]) for o in orders for f in o["fulfillments"])
    runs = []
    for at, oid in events:
        if runs and (at - runs[-1]["end"]).total_seconds() <= gap_seconds:
            runs[-1]["end"] = at
            runs[-1]["ids"].add(oid)
        else:
            runs.append({"start": at, "end": at, "ids": {oid}})
    return runs

def rb_items(order, inv):
    """{inventory key: quantity} for an order's items, skipping the courier-pickup marker."""
    out = {}
    for li in order["line_items"]:
        if is_non_stock_item(li["name"]):
            continue
        p, c, sz = parse_lineitem_name(li["name"])
        if not p or not c or not sz:
            continue
        k = find_key(inv, p, c, sz)
        if k is not None:
            out[k] = out.get(k, 0) + li["quantity"]
    return out

def rb_analyze(fulfilled, waiting, inv, windows):
    """Oldest-first allocation over the chosen runs' fulfilled orders + the waiting ones.
    Returns keep / undo (fulfilled orders that lose their stock) / move_up (waiting orders that now get it) /
    short (still no stock), the orders left out (and why), and the inventory before/after per item."""
    def in_windows(at):
        return any(a <= at <= b for a, b in windows)
    eligible, excluded = [], []
    for o in fulfilled:
        if not all(in_windows(f["at"]) for f in o["fulfillments"]):
            excluded.append((o, "Also fulfilled at another time, outside the chosen runs"))
            continue
        bad = []
        for li in o["line_items"]:
            if is_non_stock_item(li["name"]):
                continue
            p, c, sz = parse_lineitem_name(li["name"])
            if not p or not c or not sz or find_key(inv, p, c, sz) is None:
                bad.append(li["name"])
        if bad:
            excluded.append((o, "Item not in the inventory sheet: " + "; ".join(bad[:2])))
            continue
        eligible.append(o)
    start_inv = deepcopy(inv)
    for o in eligible:                              # stock before those orders took theirs
        for k, q in rb_items(o, inv).items():
            start_inv[k]["qty"] += q
    ids = {str(o["id"]) for o in eligible}
    waiting = [w for w in waiting if str(w["id"]) not in ids]
    combined = sorted([dict(o) for o in eligible + waiting], key=lambda o: o["created_at"])
    fulfillable, skipped, final = determine_fulfillable(combined, start_inv)
    keep = [o for o in fulfillable if str(o["id"]) in ids]
    move_up = [o for o in fulfillable if str(o["id"]) not in ids]
    undo = [o for o in skipped if str(o["id"]) in ids]
    short = [o for o in skipped if str(o["id"]) not in ids]
    restored = {}
    for o in undo:
        for k, q in rb_items(o, inv).items():
            restored[k] = restored.get(k, 0) + q
    stock = []
    for k, v in inv.items():
        r, after = restored.get(k, 0), final[k]["qty"]
        if r or after != v["qty"]:
            stock.append({"Product": v["product"], "Color": v["color"], "Size": v["size"], "Now in sheet": v["qty"],
                          "Put back": r, "After undo": v["qty"] + r, "After old orders are fulfilled": after})
    undo.sort(key=lambda o: o["created_at"], reverse=True)   # newest first
    return {"keep": keep, "undo": undo, "move_up": move_up, "short": short, "excluded": excluded, "stock": stock}

def shopify_cancel_fulfillment(fulfillment_gid):
    mutation = """
    mutation($id: ID!) {
      fulfillmentCancel(id: $id) {
        fulfillment { id status }
        userErrors { message }
      }
    }"""
    resp = _shopify_request("POST", f"{_SHOPIFY_BASE}/graphql.json",
                            json={"query": mutation, "variables": {"id": fulfillment_gid}})
    if not resp.ok:
        raise Exception(f"{resp.status_code} {resp.text[:200]}")
    body = resp.json()
    if body.get("errors"):
        raise Exception("; ".join(e.get("message", "") for e in body["errors"]))
    errs = (body["data"]["fulfillmentCancel"] or {}).get("userErrors") or []
    if errs:
        raise Exception("; ".join(e["message"] for e in errs))

def rb_undo(orders, user, progress=None):
    """Cancels the Shopify fulfillments of these orders, then adds their stock back to the sheet (only for the
    orders that were fully undone). Returns (results, sheet_error, put_back)."""
    results, done = [], []
    for i, o in enumerate(orders):
        try:
            for f in o["fulfillments"]:
                shopify_cancel_fulfillment(f["id"])
            results.append({"name": o["name"], "ok": True, "result": "Fulfillment cancelled"})
            done.append(o)
        except Exception as e:
            results.append({"name": o["name"], "ok": False, "result": str(e)})
        if progress:
            progress((i + 1) / len(orders), f"Undoing… {i + 1}/{len(orders)}")
        time.sleep(0.3)
    put_back, sheet_error = {}, None
    if done:
        try:
            load_inventory.clear()
            inv = load_inventory()
            for o in done:
                for k, q in rb_items(o, inv).items():
                    put_back[k] = put_back.get(k, 0) + q
            batch_update_qty(get_ws(), [(inv[k]["row"], inv[k]["qty"] + q) for k, q in put_back.items()])
        except Exception as e:
            sheet_error = str(e)
        try:   # a record of what was undone, for tracing — never blocks the undo
            sh = _spreadsheet()
            try:
                ws = sh.worksheet(REBALANCE_LOG_TAB)
            except gspread.WorksheetNotFound:
                ws = sh.add_worksheet(title=REBALANCE_LOG_TAB, rows=1000, cols=4)
                ws.append_row(["When", "User", "Order", "Roadrunner reference"])
            now = datetime.now(BEIRUT).strftime("%Y-%m-%d %H:%M")
            ws.append_rows([[now, user, o["name"], f"MHM{o['number']}"] for o in done])
        except Exception:
            pass
    return results, sheet_error, put_back

def rebalance_panel():
    """Admin-only box on the Fulfillment page."""
    with st.expander("Fix order priority — undo fulfillments so older orders go first", icon=":material/swap_vert:"):
        st.caption(
            "Re-does the stock allocation oldest-first over a day's fulfilled orders plus everything still waiting. "
            "Orders that wouldn't have got stock are un-fulfilled in Shopify and their stock goes back in the sheet. "
            "Steps 1 and 2 only read; nothing changes until you confirm in step 3."
        )
        last = st.session_state.pop("rb_last", None)
        if last:
            ok = [r for r in last["results"] if r["ok"]]
            (st.success if ok else st.error)(f"Undid {len(ok)} of {len(last['results'])} order(s).")
            if last["sheet_error"]:
                st.error(
                    "Shopify was updated but the inventory sheet was NOT: " + last["sheet_error"] +
                    ". Add these quantities back by hand: " + ", ".join(f"{k[0]} {k[1]} {k[2]} +{q}" for k, q in last["put_back"].items())
                )
            elif ok:
                st.success("Stock was put back in the inventory sheet.")
            st.dataframe(pd.DataFrame([{"Order": r["name"], "Result": r["result"]} for r in last["results"]]),
                         hide_index=True, use_container_width=True)
            st.info("Now delete these orders from Roadrunner, then run step 1 and 2 again for the rest.")

        day = st.date_input("Day to look at", value=datetime.now(BEIRUT).date(), key="rb_day")
        if st.button("1 · Find that day's fulfillments", key="rb_find"):
            st.session_state.pop("rb_result", None)
            with st.spinner("Reading fulfilled orders from Shopify…"):
                try:
                    since = datetime.combine(day, datetime.min.time(), tzinfo=BEIRUT)
                    orders = [o for o in shopify_fulfilled_since(since)
                              if any(since <= f["at"] < since + timedelta(days=1) for f in o["fulfillments"])]
                    st.session_state["rb_fulfilled"] = orders
                    st.session_state["rb_runs"] = rb_runs(orders)
                except Exception as e:
                    st.error(f"Couldn't read from Shopify: {e}")
                    st.session_state.pop("rb_fulfilled", None)
        fulfilled, runs = st.session_state.get("rb_fulfilled"), st.session_state.get("rb_runs")
        if fulfilled is None:
            return
        if not runs:
            st.info("No orders were fulfilled on that day.")
            return
        st.markdown(f"**{len(fulfilled)}** orders were fulfilled that day, in **{len(runs)}** run(s):")
        labels = [f"Run {i + 1} · {r['start'].astimezone(BEIRUT):%H:%M}–{r['end'].astimezone(BEIRUT):%H:%M} · {len(r['ids'])} orders"
                  for i, r in enumerate(runs)]
        chosen = st.multiselect("Runs to rebalance — leave out anything fulfilled by hand", labels,
                                default=[l for l, r in zip(labels, runs) if len(r["ids"]) >= 10], key="rb_runs_pick")
        if st.button("2 · Analyze (changes nothing)", key="rb_analyze", disabled=not chosen):
            with st.spinner("Loading stock and waiting orders, then working out who gets what…"):
                try:
                    load_inventory.clear()
                    windows = [(runs[labels.index(l)]["start"], runs[labels.index(l)]["end"]) for l in chosen]
                    st.session_state["rb_result"] = rb_analyze(fulfilled, fetch_shopify_orders(), load_inventory(), windows)
                except Exception as e:
                    st.error(f"Analysis failed: {e}")
        res = st.session_state.get("rb_result")
        if not res:
            return
        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Keep (still get stock)", len(res["keep"]))
        m2.metric("Undo (lose stock)", len(res["undo"]))
        m3.metric("Move up (old, now get stock)", len(res["move_up"]))
        m4.metric("Still short", len(res["short"]))
        if res["excluded"]:
            with st.expander(f"{len(res['excluded'])} order(s) left out of the analysis"):
                st.dataframe(pd.DataFrame([{"Order": o["name"], "Why": why} for o, why in res["excluded"]]),
                             hide_index=True, use_container_width=True)
        if res["stock"]:
            st.markdown("**Inventory, per item that changes**")
            st.dataframe(pd.DataFrame(res["stock"]), hide_index=True, use_container_width=True)
        if res["move_up"]:
            with st.expander(f"{len(res['move_up'])} older order(s) that would now get stock"):
                st.dataframe(pd.DataFrame([{"Order": o["name"], "Created": o["created_at"][:10]} for o in res["move_up"]]),
                             hide_index=True, use_container_width=True)
        if not res["undo"]:
            st.success("Nothing to undo — every one of that day's orders would still get its stock.")
            return
        undo_table = pd.DataFrame([{"Shopify order": o["name"], "Roadrunner reference": f"MHM{o['number']}",
                                    "Created": o["created_at"][:10]} for o in res["undo"]])
        st.markdown(f"**Orders to undo ({len(res['undo'])}), newest first** — you will delete these from Roadrunner too:")
        st.dataframe(undo_table, hide_index=True, use_container_width=True)
        st.download_button("Download this list", undo_table.to_csv(index=False), "orders_to_undo.csv", "text/csv", icon=":material/download:")
        n = st.number_input("3 · How many to undo now (newest first)", min_value=1, max_value=len(res["undo"]),
                            value=min(10, len(res["undo"])), key="rb_n")
        ok = st.checkbox(f"I understand this cancels the Shopify fulfillment of {n} order(s) and adds their stock back to the inventory sheet",
                         key="rb_ok")
        if st.button(f"Undo {n} order(s)", type="primary", disabled=not ok, key="rb_go"):
            bar = st.progress(0.0, text="Undoing…")
            results, sheet_error, put_back = rb_undo(res["undo"][:int(n)], st.session_state.get("username", ""),
                                                     progress=lambda f, t: bar.progress(f, text=t))
            bar.empty()
            st.session_state["rb_last"] = {"results": results, "sheet_error": sheet_error, "put_back": put_back}
            st.session_state.pop("rb_result", None)
            st.session_state.pop("rb_fulfilled", None)
            st.rerun()

def make_report(fulfillable, actions=None):
    actions = actions or {}
    rows = []
    for o in fulfillable:
        for item in o["line_items"]:
            rows.append({
                "Order #": o["name"],
                "Created At": o["created_at"],
                "Email": o["email"],
                "Phone": o.get("phone") or "MISSING",
                "Item": item["name"],
                "Qty": item["quantity"],
                "Action": actions.get(o["name"], "Fulfill in Shopify"),
            })
    buf = io.BytesIO()
    pd.DataFrame(rows).to_excel(buf, index=False)
    buf.seek(0)
    return buf

# ─── Shared status-color styling ───────────────────────────────────────────────
# st.dataframe's grid can't render icon fonts (or even reliably show emoji), so
# status values are plain text and colored via a pandas Styler instead of emoji.

STATUS_COLORS = {
    "Out of Stock": "#fdecea", "Cancelled": "#fdecea", "Rejected": "#fdecea",
    "Reorder Now": "#fdecea",
    "Reorder Soon": "#fff6e0", "Pending": "#fff6e0",
    "In Transit": "#eef2f7",
    "OK": "#eaf7ed", "Received": "#eaf7ed", "Refunded": "#eaf7ed",
}

def style_status(df, column="Status"):
    def _color(val):
        base = str(val).split(" (")[0].strip()
        bg = STATUS_COLORS.get(base, "")
        return f"background-color: {bg}" if bg else ""
    return df.style.map(_color, subset=[column])


def render_reorder_table(df, product_images=None, lead_time=None, color_images=None):
    """Dashboard-style table for Demand & Reorder — same rationale as
    render_shipment_table: pill badges and right-aligned tabular numbers instead
    of a plain st.dataframe grid."""
    def esc(v):
        return html_lib.escape(str(v)) if v not in (None, "") else "—"

    def fmt_int(v):
        if v is None or (isinstance(v, float) and math.isnan(v)):
            return "—"
        return f"{int(v):,}"

    def fmt_stockout(v):
        if v is None or (isinstance(v, float) and math.isnan(v)):
            return "—"
        if isinstance(v, float) and math.isinf(v):
            return '<div class="rr-t-strong">∞</div>'
        d = int(math.floor(v))
        target_date = (datetime.now().date() + timedelta(days=d)).strftime("%b %d, %y")
        return f'<div class="rr-t-strong">{d} day{"s" if d != 1 else ""}</div><div class="rr-t-sub">{target_date}</div>'

    def fmt_reorder_in(v, reorder_qty, status=None):
        if v is None or (isinstance(v, float) and math.isnan(v)):
            return "—"
        if isinstance(v, float) and math.isinf(v):
            return '<span class="rr-pill rr-pill-green">∞</span>'
        # Rounded up, to match the Status column: Reorder Now is days-left <= lead time
        # (v <= 0), Reorder Soon is up to 7 days after that. Rounding down made 0.4 days
        # to go read as "Order now" while the Status said Reorder Soon.
        d = math.ceil(v)
        # The Status column is the source of truth, so the badge can never contradict it
        # (v is rounded to 1 decimal, which could otherwise tip an edge case over a line).
        if status == "Reorder Now":
            d = min(d, 0)
        elif status == "Reorder Soon":
            d = max(1, min(7, d))
        elif status == "OK":
            d = max(8, d)
        # The timing math alone would flag this urgent, but nothing more
        # is actually needed — already fully covered by what's incoming —
        # so don't show a false alarm.
        if reorder_qty == 0 and d <= 7:
            return '<span class="rr-pill rr-pill-green">Covered</span>'
        target_date = (datetime.now().date() + timedelta(days=max(0, d))).strftime("%b %d, %y")
        label = f'{d} day{"s" if d != 1 else ""}'
        if d <= 0:
            pill = '<span class="rr-pill rr-pill-red">Order now</span>'
        elif d <= 7:
            pill = f'<span class="rr-pill rr-pill-amber">{label}</span>'
        else:
            pill = f'<span class="rr-pill rr-pill-green">{label}</span>'
        return f'{pill}<div class="rr-t-sub">{target_date}</div>'

    product_images = product_images or {}
    color_images = color_images or {}
    lead_time_html = (
        f'<span class="rr-pill rr-pill-gray">Lead time: {int(lead_time)}d</span>' if lead_time else ""
    )
    rows_html = []
    for _, r in df.iterrows():
        img_src = (
            _match_color_image(color_images, str(r["Product"]), str(r["Color"]))
            or _match_product_image(product_images, str(r["Product"]))
        )
        img_html = (
            f'<img src="{html_lib.escape(img_src)}" width="32" height="32" '
            f'style="width:32px;height:32px;object-fit:cover;border-radius:6px;display:block;" '
            f'class="rr-t-thumb">' if img_src
            else '<div class="rr-t-thumb rr-t-thumb-empty"></div>'
        )
        rows_html.append(f"""
        <tr>
          <td>{img_html}</td>
          <td>
            <div class="rr-t-strong">{esc(r['Product'])}</div>
            <div class="rr-t-sub">{esc(r['Color'])} / {esc(r['Size'])}</div>
            {lead_time_html}
          </td>
          <td class="rr-t-num rr-t-strong">{fmt_int(r['Available'])}</td>
          <td class="rr-t-num">{fmt_int(r['Incoming Qty'])}</td>
          <td class="rr-t-num">{r['Daily Demand']:.2f}</td>
          <td class="rr-t-num">{fmt_stockout(r['Days Left'])}</td>
          <td class="rr-t-num">{fmt_reorder_in(r['Reorder In'], r['Reorder Qty'], r['Status'])}</td>
          <td class="rr-t-num rr-t-strong">{fmt_int(r['Reorder Qty'])}</td>
        </tr>""")

    headers = [
        "Photo", "Product", "Available", "Incoming",
        "Sales Velocity", "Stockout In", "Reorder In", "Suggested Reorder Qty",
    ]
    num_cols = {"Available", "Incoming", "Sales Velocity", "Stockout In", "Reorder In", "Suggested Reorder Qty"}
    header_html = "".join(
        f'<th class="{"rr-t-num" if h in num_cols else ""}">{h}</th>' for h in headers
    )

    st.markdown(f"""
    <div class="rr-table-wrap">
      <table class="rr-table">
        <thead><tr>{header_html}</tr></thead>
        <tbody>{"".join(rows_html)}</tbody>
      </table>
    </div>
    """, unsafe_allow_html=True)

SHIPMENT_STATUS_PILL = {"Received": "rr-pill-green", "Cancelled": "rr-pill-red", "In Transit": "rr-pill-blue"}

def render_shipment_table(df):
    """Custom dashboard-style table for Shipment Tracker — st.dataframe can't do
    pill badges, truncation-with-tooltip, or per-column typography, so this
    renders the rows as HTML instead, reusing the app's existing design tokens."""
    def esc(v):
        return html_lib.escape(str(v)) if v not in (None, "") else "—"

    def fmt_date(v):
        if v is None or (isinstance(v, float) and math.isnan(v)):
            return "—"
        try:
            return pd.Timestamp(v).strftime("%b %d, %Y")
        except Exception:
            return esc(v)

    def fmt_num(v, prefix=""):
        if v is None or (isinstance(v, float) and math.isnan(v)):
            return "—"
        return f"{prefix}{v:,.0f}"

    def truncated(v, maxlen=42):
        text = str(v) if v not in (None, "") else ""
        if not text:
            return "—"
        short = text if len(text) <= maxlen else text[:maxlen - 1] + "…"
        return f'<span title="{html_lib.escape(text)}">{html_lib.escape(short)}</span>'

    rows_html = []
    for _, r in df.iterrows():
        pill_cls = SHIPMENT_STATUS_PILL.get(r["Status"], "rr-pill-amber")
        rows_html.append(f"""
        <tr>
          <td class="rr-t-strong">{esc(r['Batch #'])}</td>
          <td>{esc(r['Brand'])}</td>
          <td>{fmt_date(r['Date Paid'])}</td>
          <td>{fmt_date(r['Date Shipped'])}</td>
          <td>{esc(r['Shipment Type'])}</td>
          <td>{esc(r['Shipping Company'])}</td>
          <td class="rr-t-mono">{esc(r['Tracking #'])}</td>
          <td class="rr-t-mono">{esc(r['WTB Order #'])}</td>
          <td>{fmt_date(r['Date Received'])}</td>
          <td><span class="rr-pill {pill_cls}">{esc(r['Status'])}</span></td>
          <td class="rr-t-num">{fmt_num(r['Price'], '$')}</td>
          <td class="rr-t-num">{fmt_num(r['# of Cartons'])}</td>
          <td class="rr-t-trunc">{truncated(r['Items Ordered'])}</td>
        </tr>""")

    headers = [
        "Batch #", "Brand", "Date Paid", "Date Shipped", "Shipment Type",
        "Shipping Company", "Tracking #", "WTB Order #", "Date Received", "Status",
        "Price", "# of Cartons", "Items Ordered",
    ]
    num_cols = {"Price", "# of Cartons"}
    header_html = "".join(
        f'<th class="{"rr-t-num" if h in num_cols else ""}">{h}</th>' for h in headers
    )

    st.markdown(f"""
    <div class="rr-table-wrap">
      <table class="rr-table">
        <thead><tr>{header_html}</tr></thead>
        <tbody>{"".join(rows_html)}</tbody>
      </table>
    </div>
    """, unsafe_allow_html=True)

# ─── Demand & Reorder ─────────────────────────────────────────────────────────

SNAPSHOT_SHEET_NAME = "InventorySnapshots"
MIN_TRACKED_DAYS = 5  # minimum days of stock-history before trusting the adjusted rate

@st.cache_resource
@_resilient_google_call
def get_snapshot_ws():
    sh = _spreadsheet()
    try:
        return sh.worksheet(SNAPSHOT_SHEET_NAME)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=SNAPSHOT_SHEET_NAME, rows=1000, cols=5)
        ws.append_row(["Date", "Product", "Color", "Size", "Qty"])
        return ws

def _match_shopify_available(available_by_key, product, color, size):
    """Same exact + fuzzy matching as find_shopify_inventory_item(), against
    fetch_shopify_available_by_key()'s (product, color, size) -> {"available",
    "continue_oos"} dict instead of -> item id. Returns that dict, or None."""
    exact = (product.lower(), color.lower(), size.lower())
    if exact in available_by_key:
        return available_by_key[exact]
    best, ratio, best_val = None, 0.75, None
    for key, info in available_by_key.items():
        p, c, s = key
        if c != color.lower() or s != size.lower():
            continue
        r = SequenceMatcher(None, product.lower(), p).ratio()
        if r > ratio:
            ratio, best_val = r, info
    return best_val

@st.cache_data(ttl=600)
def _snapshot_dates_logged():
    return set(get_snapshot_ws().col_values(1))

def record_snapshot_if_needed(inv):
    """Log today's Shopify Available quantity per variant, once per day —
    Available (not the Studio Inventory count) is what actually blocks a
    sale, so it's the correct signal for whether a variant was genuinely
    out of stock that day, feeding Demand & Reorder's OOS-adjusted demand.
    The "already logged today" check is cached, since otherwise it's a full
    Google Sheets column read on every single Demand & Reorder page load —
    a real (if small) network round-trip paid uselessly ~all day, every day,
    once today's snapshot already exists."""
    today = datetime.now().strftime("%Y-%m-%d")
    if today in _snapshot_dates_logged():
        return False
    ws = get_snapshot_ws()
    existing_dates = set(ws.col_values(1))
    if today in existing_dates:
        return False
    available_by_key = fetch_shopify_available_by_key()
    rows = []
    for v in inv.values():
        info = _match_shopify_available(available_by_key, v["product"], v["color"], v["size"])
        qty = info["available"] if info else v["qty"]  # not found in Shopify — fall back to the Studio count
        rows.append([today, v["product"], v["color"], v["size"], qty])
    if rows:
        ws.append_rows(rows)
        _snapshot_dates_logged.clear()
    return True

@st.cache_data(ttl=600)
@_resilient_google_call
def load_snapshots():
    ws = get_snapshot_ws()
    data = ws.get_all_values()
    records = []
    for row in data[1:]:
        if len(row) < 5:
            continue
        date_s, p, c, s, q = row[0].strip(), row[1].strip(), row[2].strip(), row[3].strip(), row[4]
        try:
            qty = int(q)
        except (ValueError, TypeError):
            continue
        if not date_s or not p:
            continue
        records.append((date_s, p.lower(), c.lower(), s.lower(), qty))
    return records

def compute_stock_days(records, start_date, end_date):
    """Per variant key: which dates (within [start_date, end_date]) were tracked, and which had stock > 0."""
    start_s, end_s = start_date.strftime("%Y-%m-%d"), end_date.strftime("%Y-%m-%d")
    per_key = {}
    for date_s, p, c, s, qty in records:
        if date_s < start_s or date_s > end_s:
            continue
        key = (p, c, s)
        d = per_key.setdefault(key, {"tracked": set(), "in_stock": set()})
        d["tracked"].add(date_s)
        if qty > 0:
            d["in_stock"].add(date_s)
    return per_key

@st.cache_data(ttl=1800)
def fetch_shopify_sales(start_date, end_date):
    """All non-cancelled orders created between start_date and end_date (inclusive)."""
    since = start_date.strftime("%Y-%m-%dT00:00:00Z")
    until = end_date.strftime("%Y-%m-%dT23:59:59Z")
    url = f"{_SHOPIFY_BASE}/orders.json"
    params = {
        "status": "any",
        "created_at_min": since,
        "created_at_max": until,
        "limit": 250,
        "fields": "id,created_at,cancelled_at,line_items",
    }
    orders = []
    while url:
        resp = requests.get(url, headers=_SHOPIFY_HEADERS, params=params)
        resp.raise_for_status()
        orders.extend(resp.json().get("orders", []))
        next_url = None
        for part in resp.headers.get("Link", "").split(","):
            if 'rel="next"' in part and "<" in part:
                next_url = part[part.find("<") + 1:part.find(">")]
        url, params = next_url, None
    return [o for o in orders if not o.get("cancelled_at")]

def aggregate_sales(orders, inv):
    """Units sold per inventory key, matched the same way fulfillment matches line items."""
    sold, unmatched = {}, 0
    for o in orders:
        for li in o.get("line_items", []):
            qty = li.get("quantity", 0)
            p, c, s = parse_lineitem_name(li.get("name", ""))
            k = find_key(inv, p, c, s) if p and c and s else None
            if k is None:
                unmatched += qty
                continue
            sold[k] = sold.get(k, 0) + qty
    return sold, unmatched

def build_reorder_table(inv, sold, stock_days, start_date, end_date, lead_time, coverage_days, incoming=None, continue_oos=None, stock_qty_by_key=None):
    incoming = incoming or {}
    stock_qty_by_key = stock_qty_by_key or {}
    continue_oos = continue_oos or {}
    window_days = max(1, (end_date - start_date).days + 1)
    rows = []
    for key, v in inv.items():
        total_sold = sold.get(key, 0)
        sd = stock_days.get(key, {"tracked": set(), "in_stock": set()})
        days_tracked, days_in_stock = len(sd["tracked"]), len(sd["in_stock"])
        sells_past_zero = bool(continue_oos.get(key))
        if sells_past_zero:
            # "Continue selling when out of stock" is on for this variant, so
            # it's never actually unsellable — no day should be excluded from
            # its demand calculation just because Available hit zero.
            days_in_stock = days_tracked
        days_oos = days_tracked - days_in_stock
        # Shopify's Available quantity when we have it (what actually blocks a
        # sale), falling back to the Studio count only for variants Shopify lacks.
        stock_qty = stock_qty_by_key.get(key, v["qty"])
        cur_qty = max(0, stock_qty)
        incoming_qty = incoming.get(key, 0)

        adjusted = days_tracked >= MIN_TRACKED_DAYS and days_in_stock > 0
        if adjusted:
            daily_demand = total_sold / days_in_stock
        else:
            daily_demand = total_sold / window_days

        days_left = (cur_qty / daily_demand) if daily_demand > 0 else float("inf")
        # Order enough to still have coverage_days of stock once it arrives, so the
        # demand during the lead time is added on top. Uses the raw (possibly
        # negative) stock, not cur_qty: units already oversold on Shopify have to
        # be covered by this order too.
        reorder_qty = max(0, math.ceil(daily_demand * (lead_time + coverage_days)) - stock_qty - incoming_qty)
        # How many days from today you'd need to place the order to have it
        # land before you actually run out — stockout minus lead time. Once
        # this hits zero or below, the order is already overdue.
        reorder_in = days_left - lead_time

        if stock_qty <= 0:
            # Zero on hand is just the most urgent case of "reorder now", not
            # a separate status — showing both "Out of Stock" and "Reorder
            # Now" as different red labels in the same column was confusing.
            # If enough is already incoming to cover it (Reorder Qty came out
            # to 0), it's already handled, so don't flag it as urgent at all.
            status = "Incoming" if (reorder_qty == 0 and incoming_qty > 0) else "Reorder Now"
        elif days_left <= lead_time:
            status = "Reorder Now"
        elif days_left <= lead_time + 7:
            status = "Reorder Soon"
        else:
            status = "OK"
        # Nothing to order: either already fully covered by what's on its way, or (e.g. out
        # of stock with no sales in the window) no demand to cover. Not "reorder" items.
        if status in ("Reorder Now", "Reorder Soon") and reorder_qty == 0:
            status = "Incoming" if incoming_qty > 0 else "OK"

        rows.append({
            "Product": v["product"], "Color": v["color"], "Size": v["size"],
            "Current Qty": stock_qty,
            "Available": stock_qty + incoming_qty,
            "Units Sold": total_sold,
            "Days OOS (window)": days_oos,
            "Daily Demand": round(daily_demand, 2),
            "Days Left": float("inf") if daily_demand == 0 else round(days_left, 1),
            "Reorder In": float("inf") if daily_demand == 0 else round(reorder_in, 1),
            "Incoming Qty": incoming_qty,
            "Reorder Qty": reorder_qty,
            "Status": status,
            "Confidence": ("Adjusted" if adjusted else "Raw (building history)") + (" · sells past zero" if sells_past_zero else ""),
        })
    return pd.DataFrame(rows)

# ─── Shipment Tracker ───────────────────────────────────────────────────────────

SHIPMENT_TRACKER_SHEET_ID = "1xwLzbuUU_xbE7aetCI5CxSpkpEdRN2AwzsuSkpqeS7g"
SHIPMENT_TRACKER_TAB = "Shipments Tracker"

@st.cache_resource
def _shipment_tracker_spreadsheet():
    return _gc().open_by_key(SHIPMENT_TRACKER_SHEET_ID)

@st.cache_resource
@_resilient_google_call
def get_shipment_tracker_ws():
    return _shipment_tracker_spreadsheet().worksheet(SHIPMENT_TRACKER_TAB)

def _parse_sheet_date(v):
    """Handles the sheet's mixed date storage: real date cells (serial numbers) and
    manually-typed text dates like '27/3/2026'. Returns None if it genuinely can't
    make sense of the value — the caller is responsible for surfacing that, rather
    than letting it silently show up as a blank date."""
    if v in (None, ""):
        return None
    if isinstance(v, (int, float)):
        try:
            return date(1899, 12, 30) + timedelta(days=int(v))
        except (ValueError, OverflowError):
            return None
    s = str(v).strip()
    for fmt in ("%d/%m/%Y", "%d/%m/%y", "%m/%d/%Y", "%d-%m-%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            continue
    # Tolerates one specific, seen-in-the-wild typo: a missing slash right before a
    # 4-digit year, e.g. "7/72026" meant as "7/7/2026".
    m = re.match(r"^(\d{1,2})/(\d{1,2})(\d{4})$", s)
    if m:
        try:
            return date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
        except ValueError:
            return None
    return None

def _as_number(v):
    return v if isinstance(v, (int, float)) else None

def _status_display(brand, status):
    if str(brand).strip().upper() == "CANCELLED":
        return "Cancelled"
    s = (status or "").strip()
    low = s.lower()
    if not s:
        return "In Transit"
    if "cancel" in low:
        return "Cancelled"
    if low in ("recieved", "received"):
        return "Received"
    # Anything else that merely mentions "received" (e.g. "Received on stockie",
    # an intermediate holding point) hasn't actually arrived yet — keep it in transit.
    return f"In Transit ({s})"

SHIPMENT_STATUS_OPTIONS = ["In Transit", "Received", "Cancelled"]

def _status_option_default(display_status):
    return display_status if display_status in SHIPMENT_STATUS_OPTIONS else "In Transit"

def _status_option_to_raw(option):
    return {"In Transit": "", "Received": "Received", "Cancelled": "Cancelled"}[option]

SHIPMENT_TYPE_OPTIONS = ["Air", "Sea"]
SHIPPING_COMPANY_OPTIONS = ["WTB"]

# The supplier hands each shipping method a fixed drop-off address — once you
# pick the type + company there's nothing left to type, so it's looked up
# here instead of being a free-text field.
WAREHOUSE_ADDRESS_BY_COMBO = {
    ("Air", "WTB"): (
        "AIR CARGO WAREHOUSE\n\n"
        "地址：广州市天河区沐陂西路八号大院D2-1-2空运仓库\n"
        "入仓号A 1604           （入仓号不需写在外箱，写在运单或者装箱单附带即可）\n"
        "如果货车送货 可以搜索高德地图《中航沈飞地板》\n"
        "周先生  18922246469\n"
        "陈先生  18928745807                                \n"
        "请注意  \n"
        "1  货物外包装四面写唛头   最好纸箱加编织袋包装\n"
        "2  送货请提供客户全名或者ID\n"
        "3  请提供详细装箱单(我司格式) 箱单随货一齐发！！！\n"
        "4 仓库正常收货上班时间周一至周六上午10点到下午18：00，超过正常收货时间将拒收或有偿加班收货，由送货商自行支付\n"
        "5 所有送货卸货自己安排自卸，如需要仓库安排卸货须有偿卸货\n"
        "6 所有送货需要按照要求放置到仓库指定位置,并取得仓库收货回单，方算入仓完成\n"
        "谢谢！"
    ),
}

def _options_with_current(options, current):
    """Keeps a legacy value (e.g. an old 'Rayan' shipment) selectable instead
    of silently swapping it for the first option when the field is opened."""
    current = (current or "").strip()
    return options if (not current or current in options) else options + [current]

@st.cache_data(ttl=120)
@_resilient_google_call
def load_shipments():
    ws = get_shipment_tracker_ws()
    values = ws.get("A2:T500", value_render_option="UNFORMATTED_VALUE")
    if not values:
        return pd.DataFrame(), []
    rows, date_issues = [], []
    date_cols = [("Date Paid", 2), ("Date Shipped", 3), ("Date Received", 9)]
    for sheet_row, row in enumerate(values[1:], start=3):
        row = row + [None] * (20 - len(row))
        batch = row[0]
        if not batch:
            continue
        brand, status = row[1] or "", row[10] or ""

        parsed = {}
        for label, idx in date_cols:
            raw = row[idx]
            parsed[label] = _parse_sheet_date(raw)
            if raw not in (None, "") and parsed[label] is None:
                date_issues.append(f"{batch} — {label}: {raw!r} isn't a recognizable date")

        rows.append({
            "Batch #": batch,
            "Brand": brand,
            "Date Paid": parsed["Date Paid"],
            "Date Shipped": parsed["Date Shipped"],
            "Shipment Type": row[4] or "",
            "Shipping Company": row[5] or "",
            "Warehouse Address": row[6] or "",
            "Shipping Mark": row[7] or "",
            "Tracking #": str(row[8]) if row[8] not in (None, "") else "",
            "Date Received": parsed["Date Received"],
            "Status": _status_display(brand, status),
            "Total Items": _as_number(row[11]),
            "Price": _as_number(row[12]),
            "# of Cartons": _as_number(row[13]),
            "Notes": row[14] or "",
            "Items Ordered": row[15] or "",
            "Img ref.": row[16] or "",
            "Shopify Inventory Status": row[17] or "",
            "Marked as Ordered": row[18] or "",
            "WTB Order #": str(row[19]).strip() if row[19] not in (None, "") else "",
            "row": sheet_row,
            "raw_status": status,
        })
    return pd.DataFrame(rows), date_issues

def _shipment_row_values(fields):
    """fields: dict of the editable columns (Batch # through Marked as
    Ordered, matching load_shipments' keys) -> value, in sheet column order."""
    def d(v):
        return v.strftime("%Y-%m-%d") if v else ""
    return [
        fields["Batch #"], fields["Brand"], d(fields["Date Paid"]), d(fields["Date Shipped"]),
        fields["Shipment Type"], fields["Shipping Company"], fields["Warehouse Address"],
        fields["Shipping Mark"], fields["Tracking #"], d(fields["Date Received"]),
        fields["raw_status"], fields["Total Items"], fields["Price"], fields["# of Cartons"],
        fields["Notes"], fields["Items Ordered"], fields["Img ref."], fields["Shopify Inventory Status"],
        fields["Marked as Ordered"],
    ] + ([fields["WTB Order #"]] if "WTB Order #" in fields else [])

def update_shipment(row_num, fields):
    """Writes the whole row back in one call so a stale read never overwrites
    an unrelated cell."""
    ws = get_shipment_tracker_ws()
    # Column T (WTB Order #) is only written when the caller passes it, so a
    # caller that doesn't know about it can never blank it out.
    last_col = "T" if "WTB Order #" in fields else "S"
    ws.update(f"A{row_num}:{last_col}{row_num}", [_shipment_row_values(fields)])
    load_shipments.clear()

def add_shipment(fields):
    ws = get_shipment_tracker_ws()
    ws.append_row(_shipment_row_values(fields))
    load_shipments.clear()

def _row_to_fields(row):
    """A load_shipments() row -> the fields dict update_shipment() expects,
    for callers that only want to change one or two fields and leave the rest
    of the row exactly as it was."""
    return {
        "Batch #": row["Batch #"], "Brand": row["Brand"],
        "Date Paid": row["Date Paid"], "Date Shipped": row["Date Shipped"],
        "Shipment Type": row["Shipment Type"], "Shipping Company": row["Shipping Company"],
        "Warehouse Address": row["Warehouse Address"], "Shipping Mark": row["Shipping Mark"],
        "Tracking #": row["Tracking #"], "Date Received": row["Date Received"],
        "raw_status": row["raw_status"],
        "Total Items": int(row["Total Items"]) if pd.notna(row["Total Items"]) else 0,
        "Price": float(row["Price"]) if pd.notna(row["Price"]) else 0.0,
        "# of Cartons": int(row["# of Cartons"]) if pd.notna(row["# of Cartons"]) else 0,
        "Notes": row["Notes"], "Items Ordered": row["Items Ordered"],
        "Img ref.": row["Img ref."], "Shopify Inventory Status": row["Shopify Inventory Status"],
        "Marked as Ordered": row["Marked as Ordered"],
        "WTB Order #": row["WTB Order #"],
    }

SHOPIFY_ADDED_MARKER = "Added to Shopify"
MARKED_ORDERED_MARKER = "Marked as Ordered"

def mark_batch_as_ordered(row):
    """Flags a batch as ordered — independent of Shopify — so Demand & Reorder
    and Purchase Orders count its quantities as incoming. Doesn't touch
    Shopify or the Studio inventory at all."""
    update_shipment(int(row["row"]), {**_row_to_fields(row), "Marked as Ordered": MARKED_ORDERED_MARKER})

def receive_batch_to_shopify(line_items):
    """Adds a batch's line-item quantities to Shopify's on-hand inventory —
    additive, same mechanism as Restock, so it's safe to run before the batch
    has physically arrived (e.g. to start pre-selling incoming stock)."""
    variant_map = fetch_shopify_variant_map()
    location_id = get_primary_location_id()
    synced, unmatched, failed = 0, [], []
    for it in line_items:
        label = f"{it['product']} — {it['color']} / {it['size']}"
        inv_item_id = find_shopify_inventory_item(variant_map, it["product"], it["color"], it["size"])
        if inv_item_id is None:
            unmatched.append(label)
            continue
        try:
            add_shopify_onhand_quantity(inv_item_id, location_id, it["qty"])
            synced += 1
        except Exception as e:
            failed.append(f"{label}: {e}")
    return synced, unmatched, failed

def add_batch_to_shopify(row, line_items):
    """Adds a batch's quantities to Shopify's on-hand inventory and marks it
    so Demand & Reorder and Purchase Orders count it as incoming — nothing
    touches Shopify or those numbers before this runs."""
    synced, unmatched, failed = receive_batch_to_shopify(line_items)
    if synced:
        update_shipment(int(row["row"]), {**_row_to_fields(row), "Shopify Inventory Status": SHOPIFY_ADDED_MARKER})
    return synced, unmatched, failed

def receive_batch_to_studio_inventory(line_items):
    """Adds a batch's line-item quantities into the Studio's own Inventory
    sheet — the one Restock/Fulfillment actually read from — for when the
    stock has genuinely arrived and is physically on hand."""
    inv = load_inventory()
    ws = get_ws()
    row_totals = {}
    unmatched = []
    for it in line_items:
        key = find_key(inv, it["product"], it["color"], it["size"])
        if key is None:
            unmatched.append(f"{it['product']} — {it['color']} / {it['size']}")
            continue
        row_num = inv[key]["row"]
        if row_num not in row_totals:
            row_totals[row_num] = inv[key]["qty"]
        row_totals[row_num] += it["qty"]
    if row_totals:
        batch_update_qty(ws, list(row_totals.items()))
    return len(row_totals), unmatched

def delete_shipment_batch(row_num, batch_name):
    """Removes the batch's row from Shipments Tracker (if it has one) and any
    of its Shipment Line Items rows."""
    if row_num:
        get_shipment_tracker_ws().delete_rows(int(row_num))
        load_shipments.clear()
    save_line_items(batch_name, [])

def delete_shipment_detail_file(file_id):
    _drive().files().delete(fileId=file_id).execute()
    list_shipment_detail_files.clear()

SHIPMENT_LINE_ITEMS_TAB = "Shipment Line Items"

@st.cache_resource
@_resilient_google_call
def get_shipment_line_items_ws():
    sh = _shipment_tracker_spreadsheet()
    try:
        return sh.worksheet(SHIPMENT_LINE_ITEMS_TAB)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=SHIPMENT_LINE_ITEMS_TAB, rows=1000, cols=6)
        ws.append_row(["Batch #", "Product", "Color", "Size", "Qty", "Unit Price"])
        return ws

@st.cache_data(ttl=120)
@_resilient_google_call
def load_line_items():
    """Per-(batch, product, color, size) quantities entered in-app — the structured
    alternative to uploading an Excel file for Shipment Details."""
    ws = get_shipment_line_items_ws()
    data = ws.get_all_values()
    items = []
    for row in data[1:]:
        if len(row) < 6 or not row[0].strip():
            continue
        try:
            qty = int(float(row[4]))
        except (ValueError, TypeError):
            qty = 0
        try:
            unit_price = float(row[5])
        except (ValueError, TypeError):
            unit_price = None
        items.append({
            "batch": row[0].strip(), "product": row[1].strip(),
            "color": row[2].strip(), "size": row[3].strip(),
            "qty": qty, "unit_price": unit_price,
        })
    return items

def save_line_items(batch, entries):
    """Replaces this batch's line items with `entries` (list of dicts with product,
    color, size, qty, unit_price) — entries with qty <= 0 are dropped."""
    ws = get_shipment_line_items_ws()
    all_values = ws.get_all_values()
    header = all_values[0] if all_values else ["Batch #", "Product", "Color", "Size", "Qty", "Unit Price"]
    kept = [r for r in all_values[1:] if r and r[0].strip() != batch]
    new_rows = [[batch, e["product"], e["color"], e["size"], e["qty"], e["unit_price"]] for e in entries if e["qty"] > 0]
    ws.clear()
    ws.append_rows([header] + kept + new_rows)
    load_line_items.clear()

def build_po_quantity_edit(old_items, new_qtys):
    """old_items: a batch's line items (as load_line_items() returns them).
    new_qtys: {(product, color, size): qty}, one entry per cell the person could edit.
    Returns (entries to save, old totals, new totals). Each product keeps the unit price it had;
    cells set to 0 simply drop out of the order."""
    price_of = {}
    for it in old_items:
        if it["unit_price"] is not None:
            price_of.setdefault(it["product"], it["unit_price"])
    entries = [{"product": p, "color": c, "size": s, "qty": int(q), "unit_price": price_of.get(p)}
               for (p, c, s), q in new_qtys.items() if int(q) > 0]
    tot = lambda rows: (sum(r["qty"] for r in rows), sum(r["qty"] * (r["unit_price"] or 0) for r in rows))
    return entries, tot(old_items), tot(entries)

SIZE_ORDER = ["XXS", "XS", "S", "M", "L", "XL", "XXL", "2XL", "3XL", "4XL", "5XL"]

def _size_sort_key(size):
    """Sorts sizes as S/M/L/XL.../2XL/3XL instead of alphabetically. Combo sizes
    like 'XS/S' or '2XL/3XL' sort by their first part; anything unrecognized
    sorts after all known sizes, alphabetically."""
    s = str(size).strip().upper()
    first = s.split("/")[0].strip()
    if first in SIZE_ORDER:
        return (0, SIZE_ORDER.index(first))
    return (1, s)

def render_quantity_editor(batch, batch_items, row):
    """Edit mode for an in-app batch's quantities (Shipment Details): it replaces the read-only product
    tables with one editable colour x size table per product. `row` is the batch's Shipment Tracker row (or None)."""
    editing_key = f"qty_editing_{batch}"
    if row is not None:
        if (row["Shopify Inventory Status"] or "").strip() == SHOPIFY_ADDED_MARKER:
            st.warning("Already added to Shopify — changing quantities here does not change Shopify.")
        if row["Status"] == "Received":
            st.warning("Already received — changing quantities here does not change the Studio inventory.")
        elif (row["Marked as Ordered"] or "").strip() == MARKED_ORDERED_MARKER:
            st.caption("Incoming on Demand & Reorder updates as soon as you save.")
    inv_all = load_inventory()
    by_prod = {}
    for it in batch_items:
        by_prod.setdefault(it["product"], []).append(it)
    grids = {}
    with st.form(f"po_edit_form_{batch}"):
        for prod, its in by_prod.items():
            # Every colour/size the product has, so a size left at 0 can be raised too.
            colors, sizes = {}, {}
            for c in [it["color"] for it in its] + [v["color"] for v in inv_all.values() if v["product"] == prod]:
                colors.setdefault(c.lower(), c)
            for s in [it["size"] for it in its] + [v["size"] for v in inv_all.values() if v["product"] == prod]:
                sizes.setdefault(s.lower(), s)
            colors = sorted(colors.values())
            sizes = sorted(sizes.values(), key=_size_sort_key)
            current = {(it["color"].lower(), it["size"].lower()): it["qty"] for it in its}
            price = next((it["unit_price"] for it in its if it["unit_price"] is not None), None)
            st.markdown(f"#### {prod}")
            df = pd.DataFrame([[int(current.get((c.lower(), s.lower()), 0)) for s in sizes] for c in colors],
                              index=colors, columns=sizes)
            grids[prod] = st.data_editor(
                df, key=f"po_edit_{batch}__{prod}", use_container_width=True,
                column_config={s: st.column_config.NumberColumn(s, min_value=0, step=1, format="%d") for s in sizes},
            )
            if price is not None:
                st.caption(f"Unit price ${price:,.2f}")
        b1, b2 = st.columns(2)
        save_edit = b1.form_submit_button("Save quantities", type="primary", use_container_width=True)
        cancel_edit = b2.form_submit_button("Cancel", use_container_width=True)
    if cancel_edit:
        st.session_state.pop(editing_key, None)
        st.rerun()
    if not save_edit:
        return
    edits = {(prod, c, s): int(pd.to_numeric(g.loc[c, s], errors="coerce") if pd.notna(g.loc[c, s]) else 0)
             for prod, g in grids.items() for c in g.index for s in g.columns}
    entries, (old_n, old_price), (new_n, new_price) = build_po_quantity_edit(batch_items, edits)
    if new_n == 0:
        st.error("An order can't have every quantity at 0. To remove the order, delete the batch (admins can do this at the bottom of this page).")
        return
    save_line_items(batch, entries)
    if row is not None:
        fields = _row_to_fields(row)
        # Keep the tracker's totals in step, unless someone typed their own there.
        def _blank_or_equal(cell, old):
            try:
                return pd.isna(cell) or abs(float(cell) - float(old)) < 0.005
            except (TypeError, ValueError):
                return True
        if _blank_or_equal(row["Total Items"], old_n):
            fields["Total Items"] = new_n
        if _blank_or_equal(row["Price"], old_price):
            fields["Price"] = new_price
        update_shipment(int(row["row"]), fields)
    for k in [k for k in st.session_state if k.startswith(f"po_edit_{batch}__")]:
        del st.session_state[k]
    st.session_state.pop(editing_key, None)
    st.session_state["shipment_edit_message"] = (
        f"{batch} updated: {old_n} → {new_n} items"
        + (f" · ${old_price:,.2f} → ${new_price:,.2f}" if old_price or new_price else "") + ".")
    st.rerun()

def line_items_to_products(batch, all_items):
    """Groups one batch's line items into the same shape parse_shipment_detail()
    produces, so Shipment Details can render in-app-entered batches with the same
    product_grid() rendering used for uploaded Excel files."""
    batch_items = [it for it in all_items if it["batch"] == batch]
    by_product = {}
    for it in batch_items:
        by_product.setdefault(it["product"], []).append(it)

    products = []
    for name, items in by_product.items():
        sizes = sorted({it["size"] for it in items}, key=_size_sort_key)
        colors = sorted({it["color"] for it in items})
        color_rows = []
        for c in colors:
            qtys = {s: 0 for s in sizes}
            for it in items:
                if it["color"] == c:
                    qtys[it["size"]] = it["qty"]
            color_rows.append((c, qtys))
        total_qty = sum(it["qty"] for it in items)
        unit_price = next((it["unit_price"] for it in items if it["unit_price"]), None)
        subtotal = (unit_price * total_qty) if unit_price is not None else None
        products.append({
            "name": name, "size_cols": [(s, s) for s in sizes], "total_col": None,
            "colors": color_rows, "unit_price": unit_price,
            "subtotal": subtotal, "total_qty": total_qty,
        })
    subtotals = [p["subtotal"] for p in products if p["subtotal"] is not None]
    grand_total = sum(subtotals) if subtotals else None
    return products, grand_total

@st.cache_data(ttl=120)
@_resilient_google_call
def load_packaging_tables():
    ws = get_shipment_tracker_ws()
    values = ws.get("V2:AB100", value_render_option="UNFORMATTED_VALUE")
    used, orders = [], []
    for row in values[1:] if values else []:
        row = row + [None] * (7 - len(row))
        if row[0]:
            used.append({"Batch": row[0], "Small 15×15": _as_number(row[1]), "Big 35×25": _as_number(row[2])})
        if row[4]:
            orders.append({"Order": row[4], "Small 15×15": _as_number(row[5]), "Big 35×25": _as_number(row[6])})
    return pd.DataFrame(used), pd.DataFrame(orders)

def compute_incoming():
    """Sums quantities for batches that have been explicitly Marked as
    Ordered (independent of whether they've also been added to Shopify) and
    aren't yet Received or Cancelled, per (product, color, size) — for
    Purchase Orders and for Demand & Reorder to subtract before suggesting
    how much more to order. A batch created but not yet marked counts toward
    neither — nothing about Demand & Reorder's numbers changes until that
    button is pressed.

    Returns (qty_by_key, detail_rows, open_batches):
      qty_by_key   — keyed like load_inventory() (lowercased tuples) -> qty
      detail_rows  — display-ready per-variant breakdown with contributing batches
      open_batches — set of batch names counted as still incoming
    """
    tracker_df, _ = load_shipments()
    open_batches = (
        set(tracker_df[
            ~tracker_df["Status"].isin(["Received", "Cancelled"])
            & (tracker_df["Marked as Ordered"].fillna("").str.strip() == MARKED_ORDERED_MARKER)
        ]["Batch #"])
        if not tracker_df.empty else set()
    )

    qty_by_key, batches_by_key, display_by_key = {}, {}, {}
    for it in load_line_items():
        if it["batch"] not in open_batches:
            continue
        key = (it["product"].lower(), it["color"].lower(), it["size"].lower())
        qty_by_key[key] = qty_by_key.get(key, 0) + it["qty"]
        batches_by_key.setdefault(key, set()).add(it["batch"])
        display_by_key[key] = (it["product"], it["color"], it["size"])

    detail_rows = [
        {
            "Product": display_by_key[key][0], "Color": display_by_key[key][1], "Size": display_by_key[key][2],
            "Incoming Qty": qty, "Batches": ", ".join(sorted(batches_by_key[key], key=_batch_num)),
        }
        for key, qty in qty_by_key.items()
    ]
    return qty_by_key, detail_rows, open_batches

# ─── Shipment Details ──────────────────────────────────────────────────────────

SHIPMENT_DETAILS_FOLDER_ID = "1fzGaxnG9fu0dgsUgWIGQYXtKgw0u0_Ex"

def _batch_num(name):
    m = re.search(r"batch[_\s]*(\d+)", name, re.IGNORECASE)
    return int(m.group(1)) if m else -1

@st.cache_data(ttl=300)
@_resilient_google_call
def list_shipment_detail_files():
    """Flat list of real shipment files in the Drive folder (recurses one level into
    subfolders — some batches, e.g. split shipments, are grouped in their own subfolder).
    Excel's temporary lock files (~$...) are skipped."""
    drive = _drive()

    def _list_children(folder_id):
        res = drive.files().list(
            q=f"'{folder_id}' in parents and trashed = false",
            fields="files(id, name, mimeType)",
            pageSize=200,
        ).execute()
        return res.get("files", [])

    files = []
    for f in _list_children(SHIPMENT_DETAILS_FOLDER_ID):
        if f["name"].startswith("~$"):
            continue
        if f["mimeType"] == "application/vnd.google-apps.folder":
            files.extend(sub for sub in _list_children(f["id"]) if not sub["name"].startswith("~$"))
        else:
            files.append(f)

    files.sort(key=lambda f: (_batch_num(f["name"]), f["name"]), reverse=True)
    return files

@st.cache_data(ttl=300)
@_resilient_google_call
def fetch_shipment_detail_bytes(file_id):
    return bytes(_drive().files().get_media(fileId=file_id).execute())

def parse_shipment_detail(file_bytes):
    """Parses the repeating product-block layout: a product name row, a size-header row,
    one row per color, a per-product TOTAL row, and a unit-price/subtotal row — repeated
    per product, ending in a GRAND TOTAL row. Column widths vary per product and per file,
    so this walks row-by-row using content markers rather than fixed column positions."""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb[wb.sheetnames[0]]

    rows = []
    for r in range(2, ws.max_row + 1):  # row 1 is always the "Batch N — Date" title
        row = {c: ws.cell(row=r, column=c).value
               for c in range(2, ws.max_column + 1)
               if ws.cell(row=r, column=c).value not in (None, "")}
        if row:
            rows.append(row)

    products, grand_total = [], None
    state, current = "EXPECT_PRODUCT", None

    for row in rows:
        b = row.get(2)
        if isinstance(b, str) and b.strip().upper() == "GRAND TOTAL":
            nums = [v for c, v in row.items() if c != 2 and isinstance(v, (int, float))]
            grand_total = nums[-1] if nums else None
            continue

        if state == "EXPECT_PRODUCT":
            if isinstance(b, str) and len(row) == 1:
                current = {"name": b.strip(), "size_cols": [], "total_col": None,
                           "colors": [], "unit_price": None, "subtotal": None, "total_qty": None}
                state = "EXPECT_SIZE_HEADER"
            continue

        if state == "EXPECT_SIZE_HEADER":
            if b is None:
                entries = [(c, str(v).strip()) for c, v in row.items() if c >= 3]
                total_col = next((c for c, v in entries if v.upper() == "TOTAL"), None)
                current["size_cols"] = [(c, v) for c, v in entries if c != total_col]
                current["total_col"] = total_col
                state = "IN_COLORS"
            continue

        if state == "IN_COLORS":
            if isinstance(b, str) and b.strip().upper() == "TOTAL":
                current["total_qty"] = row.get(current["total_col"])
                state = "EXPECT_PRICE"
            elif isinstance(b, str) and current["total_col"]:
                qtys = {c: row.get(c) for c, _ in current["size_cols"]}
                current["colors"].append((b.strip(), qtys))
            continue

        if state == "EXPECT_PRICE":
            if current["total_col"]:
                price_text = row.get(current["total_col"] - 1)
                if isinstance(price_text, str):
                    m = re.search(r"[\d.]+", price_text)
                    if m:
                        current["unit_price"] = float(m.group())
                current["subtotal"] = row.get(current["total_col"])
            products.append(current)
            current, state = None, "EXPECT_PRODUCT"
            continue

    return products, grand_total

def product_grid(product):
    """Wide Color × Size grid, mirroring the original sheet layout, for one product block."""
    data = {label: [qtys.get(col) or 0 for _, qtys in product["colors"]]
            for col, label in product["size_cols"]}
    df = pd.DataFrame(data, index=[c for c, _ in product["colors"]])
    if not df.empty:
        df["Total"] = df.sum(axis=1)
    return df

def format_order_summary(batch_name, products, grand_total):
    """Plain-text order summary, formatted to paste straight into a message to a supplier."""
    lines = [batch_name, ""]
    for p in products:
        lines.append(p["name"])
        for color, qtys in p["colors"]:
            parts = ", ".join(f"{label}={qtys.get(col) or 0}" for col, label in p["size_cols"])
            total = sum(qtys.get(col) or 0 for col, label in p["size_cols"])
            lines.append(f"  {color}: {parts} (Total: {total})")
        price_str = f"${p['unit_price']:,.2f}" if p["unit_price"] is not None else "—"
        subtotal_str = f"${p['subtotal']:,.2f}" if p["subtotal"] is not None else "—"
        lines.append(f"  Unit price: {price_str} | Subtotal: {subtotal_str}")
        lines.append("")
    if grand_total is not None:
        lines.append(f"Grand Total: ${grand_total:,.2f}")
    return "\n".join(lines)

def build_order_excel(batch_name, products, grand_total):
    """One-sheet order form — a Color × Size grid per product, unit price and
    subtotal, and a grand total — ready to download and send to a supplier."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Order"
    bold = Font(bold=True)

    row = 1
    ws.cell(row=row, column=1, value=batch_name).font = Font(bold=True, size=14)
    row += 2

    max_col = 1
    for p in products:
        ws.cell(row=row, column=1, value=p["name"]).font = bold
        row += 1

        ws.cell(row=row, column=1, value="Color").font = bold
        for i, (_, label) in enumerate(p["size_cols"], start=2):
            ws.cell(row=row, column=i, value=label).font = bold
        total_col = len(p["size_cols"]) + 2
        ws.cell(row=row, column=total_col, value="Total").font = bold
        max_col = max(max_col, total_col)
        row += 1

        for color, qtys in p["colors"]:
            ws.cell(row=row, column=1, value=color)
            total = 0
            for i, (col, _) in enumerate(p["size_cols"], start=2):
                qty = qtys.get(col) or 0
                ws.cell(row=row, column=i, value=qty)
                total += qty
            ws.cell(row=row, column=total_col, value=total).font = bold
            row += 1

        ws.cell(row=row, column=1, value="Unit Price").font = bold
        ws.cell(row=row, column=2, value=p["unit_price"])
        ws.cell(row=row, column=3, value="Subtotal").font = bold
        ws.cell(row=row, column=4, value=p["subtotal"])
        row += 2

    ws.cell(row=row, column=1, value="Grand Total").font = Font(bold=True, size=12)
    ws.cell(row=row, column=2, value=grand_total).font = Font(bold=True, size=12)

    for col_idx in range(1, max_col + 1):
        letter = openpyxl.utils.get_column_letter(col_idx)
        ws.column_dimensions[letter].width = 14

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()

# ─── Session State ────────────────────────────────────────────────────────────

_defaults = dict(
    fulfillable=None, skipped=None, orig_inv=None, new_inv=None,
    ws=None, preview_done=False, removed=set(),
    fulfilled=False, report_buf=None, report_name=None,
    shopify_errors=[],
)
for k, v in _defaults.items():
    if k not in st.session_state:
        st.session_state[k] = v

# ─── CSS ──────────────────────────────────────────────────────────────────────

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;500;600;700&display=swap');

:root {
    --rr-red: #e6394f;
    --rr-red-dark: #c72e42;
    --rr-red-soft: #fbe3e6;
    --rr-on-red: #fff;
    --rr-red-text: #e6394f;
    --rr-sidebar-bg: #1f232c;
    --rr-sidebar-text: #aeb2bd;
    --rr-bg: #f4f5f7;
    --rr-border: #e5e7eb;
}

/* ── Base ── */
html, body, [data-testid="stAppViewContainer"] {
    font-family: 'Inter', sans-serif;
    background: var(--rr-bg);
    color: #1f232c;
}
[data-testid="stAppViewContainer"] > .main {
    background: var(--rr-bg);
}

/* ── Sidebar ── */
[data-testid="stSidebar"] {
    background: #eef0f4 !important;
    border-right: 1px solid var(--rr-border);
}
[data-testid="stSidebarContent"] {
    padding: 1.6rem 1rem;
}
.sidebar-brand {
    font-family: 'Inter', sans-serif;
    font-size: 1.1rem;
    font-weight: 700;
    color: #1f232c;
    letter-spacing: 0;
    text-transform: none;
    margin-bottom: 0.2rem;
}
.sidebar-tagline {
    font-size: 0.65rem;
    color: #6b6f7b;
    letter-spacing: 0.1em;
    text-transform: uppercase;
    margin-bottom: 1.6rem;
}
.sidebar-section {
    font-size: 0.62rem;
    font-weight: 600;
    color: #6b6f7b;
    letter-spacing: 0.12em;
    text-transform: uppercase;
    margin: 0.9rem 0.8rem 0.3rem;
}
[data-testid="stSidebar"] hr {
    border-color: var(--rr-border);
    margin: 1.1rem 0;
}
[data-testid="stSidebar"] p, [data-testid="stSidebar"] .stCaption {
    color: #6b6f7b !important;
}
[data-testid="stSidebar"] .stButton > button {
    border: 1px solid var(--rr-border) !important;
    color: #1f232c !important;
    background: #fff !important;
    box-shadow: 0 1px 2px rgba(0,0,0,0.05) !important;
}
[data-testid="stSidebar"] .stButton > button:hover:not(.st-key-sidebar_nav *) {
    background: var(--rr-red) !important;
    border-color: var(--rr-red) !important;
    color: #fff !important;
}

/* ── Sidebar nav (icon buttons) ──
   Every pseudo-state pairs its own background + text/icon color in one rule so
   there's never a gap where one property is set but not the other (that gap is
   what caused white-on-white at some interaction states before). Icons render
   as inline SVG (fill), labels as text (color) — both are set together. */
.st-key-sidebar_nav .stButton { margin-bottom: 0.5rem; }
.st-key-sidebar_nav .stButton > button {
    border: 1px solid var(--rr-border) !important;
    font-size: 0.9rem !important;
    font-weight: 500 !important;
    padding: 0.7rem 0.8rem !important;
    border-radius: 10px !important;
    width: 100% !important;
    box-shadow: 0 1px 2px rgba(0,0,0,0.05) !important;
    outline: none !important;
}

.st-key-sidebar_nav .stButton > button[kind="secondary"],
.st-key-sidebar_nav .stButton > button[kind="secondary"]:focus,
.st-key-sidebar_nav .stButton > button[kind="secondary"]:focus-visible {
    background: #fff !important;
    border-color: var(--rr-border) !important;
}
.st-key-sidebar_nav .stButton > button[kind="secondary"]:hover {
    background: #f7f8fa !important;
    border-color: #d0d3d9 !important;
}
.st-key-sidebar_nav .stButton > button[kind="secondary"]:active {
    background: var(--rr-red) !important;
    border-color: var(--rr-red) !important;
}
.st-key-sidebar_nav .stButton > button[kind="secondary"] *,
.st-key-sidebar_nav .stButton > button[kind="secondary"]:focus *,
.st-key-sidebar_nav .stButton > button[kind="secondary"]:hover * {
    color: #1f232c !important; fill: #1f232c !important;
}
.st-key-sidebar_nav .stButton > button[kind="secondary"]:active * {
    color: #fff !important; fill: #fff !important;
}

.st-key-sidebar_nav .stButton > button[kind="primary"],
.st-key-sidebar_nav .stButton > button[kind="primary"]:focus,
.st-key-sidebar_nav .stButton > button[kind="primary"]:focus-visible {
    background: var(--rr-red) !important;
    border-color: var(--rr-red) !important;
}
.st-key-sidebar_nav .stButton > button[kind="primary"]:hover,
.st-key-sidebar_nav .stButton > button[kind="primary"]:active {
    background: var(--rr-red-dark) !important;
    border-color: var(--rr-red-dark) !important;
}
.st-key-sidebar_nav .stButton > button[kind="primary"] *,
.st-key-sidebar_nav .stButton > button[kind="primary"]:focus *,
.st-key-sidebar_nav .stButton > button[kind="primary"]:hover *,
.st-key-sidebar_nav .stButton > button[kind="primary"]:active * {
    color: #fff !important; fill: #fff !important;
}

/* ── Buttons ── */
.stButton > button {
    font-family: 'Inter', sans-serif !important;
    font-size: 0.82rem !important;
    font-weight: 600 !important;
    letter-spacing: 0 !important;
    text-transform: none !important;
    border-radius: 6px !important;
    padding: 0.55rem 1.4rem !important;
    transition: all 0.15s ease !important;
    border: 1.5px solid var(--rr-red) !important;
    background: transparent !important;
    box-shadow: none !important;
    outline: none !important;
}
.stButton > button,
.stButton > button:focus,
.stButton > button:focus-visible {
    color: var(--rr-red) !important;
}
.stButton > button *,
.stButton > button:focus *,
.stButton > button:focus-visible * {
    color: var(--rr-red) !important; fill: var(--rr-red) !important;
}
/* Hover is a light tint, not a full fill — a secondary button that's merely
   sitting under the cursor (e.g. right after a click triggers a rerun and
   the mouse hasn't moved) shouldn't look identical to something actually
   selected/pressed. Only :active (an actual mouse-down) and primary buttons
   get the bold solid fill. */
.stButton > button:hover {
    background: var(--rr-red-soft) !important;
    border-color: var(--rr-red) !important;
}
.stButton > button:hover * {
    color: var(--rr-red) !important; fill: var(--rr-red) !important;
}
.stButton > button:active,
.stButton > button[kind="primary"] {
    background: var(--rr-red) !important;
    border-color: var(--rr-red) !important;
}
.stButton > button:active *,
.stButton > button[kind="primary"] * {
    color: white !important; fill: white !important;
}
.stButton > button[kind="primary"]:hover,
.stButton > button[kind="primary"]:active {
    background: var(--rr-red-dark) !important;
    border-color: var(--rr-red-dark) !important;
}
.stButton > button[kind="primary"]:hover *,
.stButton > button[kind="primary"]:active * {
    color: white !important; fill: white !important;
}

/* ── Inputs ── */
.stTextInput input,
.stTextArea textarea,
.stNumberInput input {
    font-family: 'Inter', sans-serif !important;
    font-size: 0.88rem !important;
    border-radius: 6px !important;
    border: 1px solid var(--rr-border) !important;
    background: #fff !important;
    color: #1f232c !important;
}
.stTextInput input:focus,
.stTextArea textarea:focus {
    border-color: var(--rr-red) !important;
    box-shadow: 0 0 0 2px rgba(230,57,79,0.12) !important;
}
.stSelectbox > div > div {
    border-radius: 6px !important;
    border: 1px solid var(--rr-border) !important;
    font-size: 0.88rem !important;
}
label[data-testid="stWidgetLabel"] p {
    font-size: 0.72rem !important;
    font-weight: 600 !important;
    letter-spacing: 0.06em !important;
    text-transform: uppercase !important;
    color: #6b6f7b !important;
}

/* ── Tabs ── */
.stTabs [data-testid="stTab"] {
    font-size: 0.8rem !important;
    font-weight: 600 !important;
    letter-spacing: 0 !important;
    text-transform: none !important;
    color: #6b6f7b !important;
}
.stTabs [data-testid="stTab"][aria-selected="true"] {
    color: var(--rr-red-text) !important;
    border-bottom-color: var(--rr-red-text) !important;
}

/* ── File uploader ── */
[data-testid="stFileUploader"] {
    border: 1.5px dashed var(--rr-border) !important;
    border-radius: 8px !important;
    background: #fff !important;
    padding: 1rem !important;
}

/* ── Dataframe ── */
[data-testid="stDataFrame"] {
    border: 1px solid var(--rr-border) !important;
    border-radius: 8px !important;
    overflow: hidden;
}

/* ── Alerts ── */
[data-testid="stAlert"] {
    border-radius: 6px !important;
    font-size: 0.88rem !important;
}

/* ── Checkbox ── */
.stCheckbox label p {
    font-size: 0.85rem !important;
    text-transform: none !important;
    letter-spacing: 0 !important;
    font-weight: 400 !important;
    color: #1f232c !important;
}

/* ── Divider ── */
hr { border-color: var(--rr-border) !important; }

/* ── Brand header (top bar) ── */
.brand-header {
    background: var(--rr-red);
    border-radius: 8px;
    padding: 1.1rem 1.6rem;
    margin-bottom: 1.6rem;
}
.brand-header-eyebrow {
    font-family: 'Inter', sans-serif;
    font-size: 0.65rem;
    font-weight: 600;
    letter-spacing: 0.16em;
    text-transform: uppercase;
    color: rgba(255,255,255,0.7);
    margin: 0 0 0.2rem;
}
.brand-header h1 {
    font-family: 'Inter', sans-serif;
    font-size: 1.5rem;
    font-weight: 700;
    color: var(--rr-on-red);
    margin: 0;
    letter-spacing: 0;
    line-height: 1.2;
}
.brand-header p {
    font-size: 0.72rem;
    font-weight: 400;
    letter-spacing: 0.04em;
    text-transform: none;
    color: rgba(255,255,255,0.75);
    margin: 0.25rem 0 0;
}

/* ── Stat cards ── */
.stat {
    background: #fff;
    border: 1px solid var(--rr-border);
    border-radius: 8px;
    padding: 1.2rem 1.4rem;
    text-align: left;
    box-shadow: 0 1px 3px rgba(0,0,0,0.04);
}
.stat .num {
    font-family: 'Inter', sans-serif;
    font-size: 2rem;
    font-weight: 700;
    line-height: 1;
    margin: 0;
}
.stat .lbl {
    font-size: 0.68rem;
    font-weight: 600;
    color: #8b8f9b;
    margin: 0.4rem 0 0;
    text-transform: uppercase;
    letter-spacing: 0.08em;
}

/* ── Pills (status/stage badges — Cancelled Orders, Refunds) ── */
.rr-pill {
    display: inline-flex; align-items: center; gap: 5px;
    font-size: 0.66rem; font-weight: 700; padding: 4px 10px; border-radius: 999px;
    text-transform: uppercase; letter-spacing: 0.04em; white-space: nowrap;
}
.rr-pill-amber { background: #fff6e0; color: #966600; }
.rr-pill-green { background: #eaf7ed; color: #227A55; }
.rr-pill-red   { background: #fdecea; color: #B03A3A; }
.rr-pill-blue  { background: #eef2f7; color: #2A5C8A; }
.rr-pill-gray  {
    background: #f0f1f3; color: #6b6f7b; font-weight: 600; text-transform: none;
    font-size: 0.62rem; padding: 2px 8px; letter-spacing: 0.02em;
}

/* ── Dashboard table (Shipment Tracker) ── */
.rr-table-wrap {
    background: #fff;
    border: 1px solid var(--rr-border);
    border-radius: 10px;
    box-shadow: 0 1px 3px rgba(0,0,0,0.04);
    overflow-x: auto;
    margin-bottom: 0.5rem;
}
.rr-table {
    width: 100%;
    border-collapse: collapse;
    font-size: 0.82rem;
    white-space: nowrap;
}
.rr-table thead th {
    position: sticky;
    top: 0;
    background: #fafbfc;
    color: #6b6f7b;
    font-size: 0.64rem;
    font-weight: 700;
    text-transform: uppercase;
    letter-spacing: 0.06em;
    text-align: left;
    padding: 0.7rem 0.9rem;
    border-bottom: 1px solid var(--rr-border);
}
.rr-table tbody td {
    padding: 0.65rem 0.9rem;
    border-bottom: 1px solid #f0f1f3;
    color: #1f232c;
    vertical-align: middle;
}
.rr-table tbody tr:last-child td { border-bottom: none; }
.rr-table tbody tr:hover td { background: #fafbfc; }
.rr-t-strong { font-weight: 700; }
.rr-t-sub { font-size: 0.72rem; color: #8b8f9b; margin: 1px 0 4px; }
.rr-t-mono { font-family: 'SFMono-Regular', Consolas, monospace; font-size: 0.78rem; color: #4a4e58; }
.rr-t-num, th.rr-t-num { text-align: right; font-variant-numeric: tabular-nums; }
.rr-t-trunc {
    white-space: nowrap; overflow: hidden; text-overflow: ellipsis;
    max-width: 220px; display: table-cell;
}
.rr-t-thumb {
    width: 32px; height: 32px; border-radius: 6px; object-fit: cover;
    display: block; background: #f0f1f3;
}
.rr-t-thumb-empty { border: 1px dashed var(--rr-border); }

/* ── Avatar circle (assigned employee initial) ── */
.rr-avatar {
    width: 30px; height: 30px; border-radius: 999px; flex: none;
    display: inline-flex; align-items: center; justify-content: center;
    font-size: 12px; font-weight: 700; color: #fff; font-family: 'Inter', sans-serif;
}

/* ── Row cards (Cancelled Orders queue, Refunds' update panel) ── */
[class*="st-key-co_card_"], .st-key-rf_update_panel {
    border-radius: 14px !important;
    transition: box-shadow .15s ease, border-color .15s ease;
}
[class*="st-key-co_card_"]:hover {
    border-color: #d7dae0 !important;
    box-shadow: 0 4px 16px rgba(31,35,44,0.07) !important;
}

/* ── WhatsApp-branded link buttons (st.link_button has no default theming) ── */
.stLinkButton a {
    font-family: 'Inter', sans-serif !important;
    font-size: 0.82rem !important;
    font-weight: 700 !important;
    border-radius: 6px !important;
    background: #1D8A4E !important;
    border: 1.5px solid #1D8A4E !important;
    color: #fff !important;
    box-shadow: none !important;
    transition: filter .15s ease !important;
}
.stLinkButton a:hover { filter: brightness(1.08); color: #fff !important; }
.stLinkButton a p { color: #fff !important; }

/* ── Subheaders ── */
h2 {
    font-family: 'Inter', sans-serif !important;
    font-weight: 700 !important;
    font-size: 1.3rem !important;
    color: #1f232c !important;
    letter-spacing: 0 !important;
}
h3 {
    font-family: 'Inter', sans-serif !important;
    font-size: 0.75rem !important;
    font-weight: 600 !important;
    letter-spacing: 0.1em !important;
    text-transform: uppercase !important;
    color: #6b6f7b !important;
}

/* ── Number inputs: hide the +/- stepper buttons ── */
button[data-testid="stNumberInputStepUp"],
button[data-testid="stNumberInputStepDown"] {
    display: none !important;
}
[data-testid="stNumberInputContainer"] {
    border-radius: 0.5rem !important;
}
</style>
""", unsafe_allow_html=True)

# ─── Sidebar ──────────────────────────────────────────────────────────────────

with st.sidebar:
    st.markdown("""
    <div style="display:flex;align-items:center;gap:0.6rem;margin-bottom:0.2rem;">
      <div style="width:34px;height:34px;min-width:34px;border-radius:50%;background:#e6394f;
                  display:flex;align-items:center;justify-content:center;
                  font-family:'Inter',sans-serif;font-weight:700;font-size:0.8rem;color:#fff;">SM</div>
      <p class="sidebar-brand" style="margin-bottom:0;">Sweet Mayhem</p>
    </div>
    <p class="sidebar-tagline">Fulfillment Studio</p>
    """, unsafe_allow_html=True)

    my_pages = st.session_state.get("pages", [])
    if not my_pages:
        st.warning("Your account has no page access yet. Ask an admin to assign some.")
        st.stop()

    # Always show pages in the same canonical order (grouped by section below),
    # regardless of the order they happen to be stored in for this user.
    _page_order = {p: i for i, p in enumerate(ALL_PAGES + [ADMIN_PAGE])}
    my_pages = sorted(my_pages, key=lambda p: _page_order.get(p, len(_page_order)))

    if "page" not in st.session_state:
        qp_page = SLUG_TO_PAGE.get(st.query_params.get("page"))
        st.session_state.page = qp_page if qp_page in my_pages else my_pages[0]
    elif st.session_state.page not in my_pages:
        st.session_state.page = my_pages[0]
    st.query_params["page"] = PAGE_SLUGS[st.session_state.page]

    NAV_SECTIONS = {
        "📦 Fulfillment": "INVENTORY", "🔄 Restock": "INVENTORY",
        "➕ Add Product": "INVENTORY", "📋 View Inventory": "INVENTORY",
        "📊 Demand & Reorder": "SHIPMENTS", "📥 Purchase Orders": "SHIPMENTS",
        "🚢 Shipment Tracker": "SHIPMENTS", "🧾 Shipment Details": "SHIPMENTS",
        "🚫 Cancelled Orders": "SUPPORT", "💸 Refunds": "SUPPORT", "✅ Mark Paid": "SUPPORT",
        "🎬 Influencer Scripts": "MARKETING",
    }
    with st.container(key="sidebar_nav"):
        last_section = None
        for p in my_pages:
            section = NAV_SECTIONS.get(p)
            if section and section != last_section:
                st.markdown(f'<p class="sidebar-section">{section}</p>', unsafe_allow_html=True)
                last_section = section
            if st.button(
                page_label(p), icon=PAGE_ICONS.get(p, ":material/circle:"),
                key=f"nav_{p}", use_container_width=True,
                type="primary" if st.session_state.page == p else "secondary",
            ):
                st.session_state.page = p
                st.session_state._close_sidebar_on_nav = True
                st.rerun()
    page = st.session_state.page

    if st.session_state.pop("_close_sidebar_on_nav", False):
        # The <!-- nonce --> makes this HTML string unique every render. Without it,
        # an identical srcdoc on a later rerun doesn't reload the iframe, so the
        # <script> only ever fires the very first time this appears — which is why
        # closing worked once after login and then silently stopped.
        components.html(
            f"""
            <!-- {datetime.now().isoformat()} -->
            <script>
            try {{
                const el = window.parent.document.querySelector('[data-testid="stSidebarCollapseButton"] button')
                        || window.parent.document.querySelector('[data-testid="stSidebarCollapseButton"]');
                if (el) el.click();
            }} catch (e) {{}}
            </script>
            """,
            height=0,
        )

    st.divider()
    st.caption(f"Signed in as **{st.session_state.username}**  ·  {st.session_state.role}")
    if st.button("Sign Out", use_container_width=True):
        try:
            me = load_users().get(st.session_state.username.lower())
            if me:
                revoke_remember_token(me["row"])
        except gspread.exceptions.APIError as e:
            # Stay signed in rather than half-signing-out: the saved-login link
            # in the URL isn't actually dead until the revoke succeeds. Caught
            # here (instead of crashing) so the real Google error shows on
            # screen — Streamlit Cloud redacts uncaught ones.
            st.error(f"Couldn't sign out — please try again. ({e})")
        else:
            st.query_params.pop("t", None)
            for k in ("authenticated", "username", "role", "pages"):
                st.session_state.pop(k, None)
            st.rerun()

# ─── Header ───────────────────────────────────────────────────────────────────

st.markdown("""
<div class="brand-header">
  <p class="brand-header-eyebrow">Operations Dashboard</p>
  <h1>Sweet Mayhem</h1>
  <p>Order Fulfillment &amp; Inventory</p>
</div>
""", unsafe_allow_html=True)

# ─────────────────────────────────────────────────────────────────────────────
# PAGE: FULFILLMENT
# ─────────────────────────────────────────────────────────────────────────────

if page == "📦 Fulfillment":

    fetch_btn = st.button("Fetch All Unfulfilled", icon=":material/refresh:", use_container_width=True)

    sc1, sc2 = st.columns([3, 1])
    order_input = sc1.text_input("", placeholder="Order number e.g. 17234", label_visibility="collapsed")
    single_btn  = sc2.button("Fetch Order", icon=":material/search:", use_container_width=True)

    st.divider()

    if st.session_state.role == "admin":
        rebalance_panel()

    # ── Fetch orders from Shopify ──────────────────────────────────────────────

    if fetch_btn:
        with st.spinner("Fetching unfulfilled orders from Shopify…"):
            try:
                inv, ws  = load_inventory(), get_ws()
                orders   = fetch_shopify_orders()
                if not orders:
                    st.warning("No unfulfilled orders found in Shopify.")
                    st.stop()
                fulfillable, skipped, new_inv = determine_fulfillable(orders, inv)
                st.session_state.update(
                    fulfillable=fulfillable, skipped=skipped,
                    orig_inv=inv, new_inv=new_inv, ws=ws,
                    preview_done=True, removed=set(),
                    fulfilled=False, report_buf=None,
                )
                st.success(f"Loaded {len(orders)} unfulfilled order(s) from Shopify.")
            except Exception as e:
                st.error(str(e))
                st.stop()

    if single_btn:
        if not order_input.strip():
            st.warning("Enter an order number first.")
            st.stop()
        with st.spinner(f"Fetching order #{order_input.strip().lstrip('#')} from Shopify…"):
            try:
                inv, ws  = load_inventory(), get_ws()
                orders   = fetch_shopify_order_by_name(order_input)
                fulfillable, skipped, new_inv = determine_fulfillable(orders, inv)
                st.session_state.update(
                    fulfillable=fulfillable, skipped=skipped,
                    orig_inv=inv, new_inv=new_inv, ws=ws,
                    preview_done=True, removed=set(),
                    fulfilled=False, report_buf=None,
                )
                st.success(f"Loaded order {orders[0]['name']} from Shopify.")
            except Exception as e:
                st.error(str(e))
                st.stop()

    # ── Results ───────────────────────────────────────────────────────────────

    if st.session_state.preview_done:
        fulfillable = [o for o in st.session_state.fulfillable
                       if o["name"] not in st.session_state.removed]
        skipped  = st.session_state.skipped or []
        orig_inv = st.session_state.orig_inv or {}
        cur_inv  = recalc_inv(orig_inv, fulfillable)
        changes  = [k for k in orig_inv if cur_inv.get(k, {}).get("qty") != orig_inv[k]["qty"]]

        no_phone_count = sum(1 for o in fulfillable if not o.get("phone"))

        # Stat cards
        sc1, sc2, sc3, sc4 = st.columns(4)
        sc1.markdown(f'<div class="stat"><p class="num">{len(fulfillable)}</p><p class="lbl">Ready to fulfill</p></div>', unsafe_allow_html=True)
        sc2.markdown(f'<div class="stat"><p class="num">{len(skipped)}</p><p class="lbl">Skipped</p></div>', unsafe_allow_html=True)
        sc3.markdown(f'<div class="stat"><p class="num">{len(changes)}</p><p class="lbl">Inventory changes</p></div>', unsafe_allow_html=True)
        sc4.markdown(f'<div class="stat"><p class="num" style="color:var(--rr-red)">{no_phone_count}</p><p class="lbl">No Phone Number</p></div>', unsafe_allow_html=True)
        st.markdown("")

        tab1, tab2, tab3 = st.tabs([
            ":material/check_circle: To Fulfill", ":material/warning: Skipped",
            ":material/sync_alt: Inventory Changes",
        ])

        # Tab 1 — To Fulfill
        with tab1:
            if not fulfillable:
                st.info("No fulfillable orders (or all removed).")
            else:
                no_phone = [o for o in fulfillable if not o.get("phone")]
                if no_phone:
                    names = ", ".join(f"`{o['name']}`" for o in no_phone)
                    st.warning(
                        f"{len(no_phone)} order(s) have no phone number on file — carriers can "
                        f"fail delivery without one: {names}",
                        icon=":material/phone_disabled:",
                    )

                noted = [o for o in fulfillable if o.get("note")]
                if noted:
                    names = ", ".join(f"`{o['name']}`" for o in noted)
                    st.warning(
                        f"{len(noted)} order(s) have a note on Shopify — it may be a request to "
                        f"hold or schedule the shipment, check before fulfilling: {names}",
                        icon=":material/event_note:",
                    )

                st.caption(
                    "Click :material/close: to remove an order from this run before fulfilling. "
                    "Hover a flag for details."
                )
                hc = st.columns([1.4, 1.3, 3.6, 2, 0.8])
                hc[0].markdown("**Order #**")
                hc[1].markdown("**Date**")
                hc[2].markdown("**Items**")
                hc[3].markdown("**Flags**")
                hc[4].markdown("**Remove**")

                for order in fulfillable:
                    date = order["created_at"][:10] if len(order["created_at"]) >= 10 else order["created_at"]
                    items_str = "  ·  ".join(
                        f"{i['name']} ×{i['quantity']}" for i in order["line_items"]
                    )

                    flags = []
                    if not order.get("phone"):
                        flags.append('<span class="rr-pill rr-pill-red" style="cursor:help" title="No phone number on file — carriers can fail delivery without one">⚠ No phone</span>')
                    if order.get("note"):
                        flags.append(f'<span class="rr-pill rr-pill-amber" style="cursor:help" title="{html.escape(order["note"])}">📋 Note</span>')

                    rc = st.columns([1.4, 1.3, 3.6, 2, 0.8])
                    rc[0].markdown(f"`{order['name']}`")
                    rc[1].markdown(date)
                    rc[2].markdown(items_str)
                    rc[3].markdown(" ".join(flags) if flags else "—", unsafe_allow_html=True)
                    if rc[4].button("", icon=":material/close:", key=f"rm_{order['name']}"):
                        st.session_state.removed.add(order["name"])
                        st.rerun()

                st.divider()
                confirm = st.checkbox(
                    f"I confirm I want to fulfill {len(fulfillable)} order(s) and update inventory"
                )
                if confirm:
                    if st.button("Fulfill These Orders", icon=":material/check_circle:", type="primary", use_container_width=True):
                        errors = []
                        with st.spinner("Updating inventory in Google Sheets…"):
                            try:
                                updates = [(orig_inv[k]["row"], cur_inv[k]["qty"]) for k in changes]
                                batch_update_qty(st.session_state.ws, updates)
                            except Exception as e:
                                errors.append(f"Inventory update failed: {e}")

                        shopify_errs = []
                        with st.spinner("Marking orders as fulfilled in Shopify…"):
                            for order in fulfillable:
                                try:
                                    shopify_fulfill_order(order["id"])
                                except Exception as e:
                                    shopify_errs.append(f"{order['name']}: {e}")

                        buf      = make_report(fulfillable)
                        date_str = datetime.now().strftime("%Y-%m-%d")
                        st.session_state.update(
                            fulfilled=True, preview_done=False,
                            report_buf=buf,
                            report_name=f"fulfilled_{date_str}.xlsx",
                            shopify_errors=shopify_errs,
                        )
                        st.rerun()

        # Tab 2 — Skipped
        with tab2:
            if not skipped:
                st.info("No skipped orders — everything can be fulfilled!")
            else:
                summary = skipped_items_summary(skipped, cur_inv)
                short = [r for r in summary if r["Short by"] > 0]
                cols = ["Product", "Color", "Size", "Needed", "In stock", "Short by", "Orders waiting"]
                st.markdown("**What you're short on**")
                if short:
                    blocked = set().union(*[r["_orders"] for r in short])
                    by_prod = {}
                    for r in short:
                        by_prod[r["Product"]] = by_prod.get(r["Product"], 0) + r["Short by"]
                    st.caption(
                        f"{len(blocked)} of {len(skipped)} skipped orders are waiting on these. "
                        f"Short {sum(by_prod.values())} units in total: "
                        + " · ".join(f"{p} {n}" for p, n in sorted(by_prod.items(), key=lambda x: -x[1])) + ". "
                        "In stock = what's left after the orders ready to fulfill."
                    )
                    st.dataframe(pd.DataFrame(short)[cols], use_container_width=True, hide_index=True)
                else:
                    st.caption("Nothing is out of stock — these orders were skipped for another reason (see below).")
                enough = [r for r in summary if r["Short by"] == 0]
                if enough:
                    with st.expander(f"Other items in skipped orders that you have enough of ({len(enough)})"):
                        st.dataframe(pd.DataFrame(enough)[cols], use_container_width=True, hide_index=True)

                st.markdown("**Skipped orders**")
                st.caption(
                    "Tick **Force** to fulfill a skipped order anyway. Each item takes whatever the sheet has "
                    "(never below 0); anything out of stock or not in the sheet is just fulfilled."
                )
                rows = [{"Force": False,
                         "Order #": o["name"],
                         "Date": o["created_at"][:10],
                         "Reason": o.get("skip_reason", "")}
                        for o in skipped]
                edited = st.data_editor(
                    pd.DataFrame(rows), use_container_width=True, hide_index=True,
                    disabled=["Order #", "Date", "Reason"],
                    column_config={"Force": st.column_config.CheckboxColumn("Force", default=False)},
                    key="force_editor",
                )
                picked = set(edited.loc[edited["Force"], "Order #"])
                forced = [o for o in skipped if o["name"] in picked]
                if forced:
                    st.warning(
                        f"{len(forced)} order(s) selected. They take stock from the sheet as it is right now, so "
                        "run **Fulfill These Orders** first if the normal orders should get their stock first. "
                        "After a force fulfill, fetch again.",
                        icon=":material/warning:",
                    )
                    fconfirm = st.checkbox(
                        f"I confirm I want to FORCE fulfill {len(forced)} order(s) and take the stock that is there",
                        key="force_confirm",
                    )
                    if fconfirm and st.button("Force Fulfill Selected", icon=":material/bolt:", type="primary",
                                              use_container_width=True, key="force_btn"):
                        with st.spinner("Re-reading the sheet…"):
                            load_inventory.clear()
                            live_inv = load_inventory()
                        new_inv, notes = force_deduct(forced, live_inv)
                        updates = [(live_inv[k]["row"], new_inv[k]["qty"])
                                   for k in live_inv if new_inv[k]["qty"] != live_inv[k]["qty"]]
                        try:
                            if updates:
                                with st.spinner("Updating inventory in Google Sheets…"):
                                    batch_update_qty(st.session_state.ws, updates)
                        except Exception as e:
                            st.error(f"Inventory update failed, nothing was fulfilled: {e}")
                            st.stop()
                        shopify_errs = []
                        with st.spinner("Marking orders as fulfilled in Shopify…"):
                            for order in forced:
                                try:
                                    shopify_fulfill_order(order["id"])
                                except Exception as e:
                                    shopify_errs.append(f"{order['name']}: {e}")
                        actions = {
                            o["name"]: "FORCE fulfilled" + (" — not fully covered: " + "; ".join(notes[o["name"]])
                                                            if notes[o["name"]] else " — all items in stock")
                            for o in forced
                        }
                        date_str = datetime.now().strftime("%Y-%m-%d")
                        st.session_state.update(
                            fulfilled=True, preview_done=False,
                            report_buf=make_report(forced, actions),
                            report_name=f"force_fulfilled_{date_str}.xlsx",
                            shopify_errors=shopify_errs,
                        )
                        st.rerun()

        # Tab 3 — Inventory Changes
        with tab3:
            if not changes:
                st.info("No inventory changes.")
            else:
                rows = []
                for k in changes:
                    o = orig_inv[k]
                    nq = cur_inv[k]["qty"]
                    rows.append({
                        "Product": o["product"], "Color": o["color"],
                        "Size": o["size"], "Before": o["qty"],
                        "After": nq, "Change": f"{nq - o['qty']:+d}",
                    })
                st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

    # Post-fulfill download
    if st.session_state.fulfilled and st.session_state.report_buf:
        shopify_errors = st.session_state.get("shopify_errors", [])
        if shopify_errors:
            st.error("Shopify fulfillment failed for some orders. See details below:", icon=":material/error:")
            for err in shopify_errors:
                st.code(err)
        else:
            st.success("Orders marked as fulfilled in Shopify and inventory updated in Google Sheets.", icon=":material/check_circle:")
        st.download_button(
            "Download Fulfillment Report",
            icon=":material/download:",
            data=st.session_state.report_buf,
            file_name=st.session_state.report_name,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
        if st.button("Start New Run", icon=":material/restart_alt:"):
            for k, v in _defaults.items():
                st.session_state[k] = v
            st.rerun()

# ─────────────────────────────────────────────────────────────────────────────
# PAGE: RESTOCK
# ─────────────────────────────────────────────────────────────────────────────

elif page == "🔄 Restock":
    st.subheader("Add Restock Quantities")
    st.caption("Tap a quantity box to add stock, then click Apply Restock.")

    for m in st.session_state.pop("restock_messages", []):
        getattr(st, m["kind"])(m["text"], **({"icon": m["icon"]} if m.get("icon") else {}))
    if st.session_state.pop("restock_balloons", False):
        st.balloons()

    try:
        with st.spinner("Loading inventory…"):
            inv, ws = load_inventory(), get_ws()

        items = list(inv.items())

        # Streamlit forgets a widget's session_state once it isn't rendered
        # on a run (e.g. filtered out) — a plain st.session_state.get() for a
        # hidden item's key would silently come back empty. Quantities are
        # mirrored into this plain dict the moment they're entered, so
        # switching the product filter back and forth doesn't lose them.
        pending = st.session_state.setdefault("restock_pending", {})

        @st.fragment
        def _render_restock_items():
            restock_products = ["All"] + sorted({v["product"] for _, v in items})
            restock_prod_filter = st.selectbox("Filter by Product", restock_products, key="restock_prod_filter")

            visible_indices = [
                idx for idx, (_, v) in enumerate(items)
                if restock_prod_filter == "All" or v["product"] == restock_prod_filter
            ]

            for idx in visible_indices:
                _, item = items[idx]
                with st.container(border=True):
                    st.markdown(f"**{item['product']}**")
                    st.caption(f"{item['color']} / {item['size']} · Current: {item['qty']}")
                    entered = st.number_input(
                        f"Add qty — {item['product']} {item['color']} {item['size']}",
                        min_value=0, step=1, value=pending.get(item["row"]),
                        key=f"restock_qty_{item['row']}",
                        label_visibility="collapsed",
                        placeholder="0",
                    )
                    pending[item["row"]] = int(entered) if entered else 0

            add_qty_by_idx = {}
            for idx, (_, item) in enumerate(items):
                qty = pending.get(item["row"], 0)
                if qty and qty > 0:
                    add_qty_by_idx[idx] = int(qty)

            if add_qty_by_idx:
                st.info(f"{len(add_qty_by_idx)} item(s) with quantities to add.")

            # A slow/laggy click can fire more than once, and a disabled-button
            # flag alone isn't enough to stop it — Streamlit can interrupt and
            # restart a run that's mid-flight on a slow network call, and a
            # restarted run would just see the same un-cleared quantities and
            # redo the same write. So the button click "claims" the batch —
            # snapshots it and wipes the quantity boxes synchronously, before
            # any network call — so a duplicate/restarted run finds nothing
            # left to redo. Whatever run actually finishes the work then pops
            # the claimed batch atomically, as its very first action, so a
            # run interrupted partway through can't be redone by another one.
            applying = st.session_state.get("restock_applying", False)

            if st.button(
                "Restocking…" if applying else "Apply Restock",
                icon=":material/hourglass_top:" if applying else None,
                type="primary", use_container_width=True, disabled=applying,
            ):
                if not add_qty_by_idx:
                    st.warning("No quantities entered. Tap a quantity box first.")
                else:
                    for idx in add_qty_by_idx:
                        row = items[idx][1]["row"]
                        st.session_state.pop(f"restock_qty_{row}", None)
                        pending.pop(row, None)
                    st.session_state["restock_batch_to_apply"] = add_qty_by_idx
                    st.session_state["restock_applying"] = True
                    st.rerun()

            if applying:
                batch = st.session_state.pop("restock_batch_to_apply", None)
                if not batch:
                    # Already claimed and completed (or aborted) by an
                    # earlier attempt at this same click — nothing left to do.
                    st.session_state["restock_applying"] = False
                else:
                    messages = []
                    sheet_update_ok = False
                    with st.spinner("Updating Google Sheets…"):
                        try:
                            updates = [
                                (items[idx][1]["row"], items[idx][1]["qty"] + delta)
                                for idx, delta in batch.items()
                            ]
                            batch_update_qty(ws, updates)
                            messages.append({"kind": "success", "text": f"{len(updates)} item(s) restocked!", "icon": ":material/check_circle:"})
                            sheet_update_ok = True
                        except Exception as e:
                            messages.append({"kind": "error", "text": str(e)})

                    if sheet_update_ok:
                        with st.spinner("Adding restocked quantities to Shopify…"):
                            try:
                                variant_map = fetch_shopify_variant_map()
                                location_id = get_primary_location_id()
                                synced, unmatched, failed = 0, [], []
                                for idx, delta in batch.items():
                                    _, item = items[idx]
                                    label = f"{item['product']} — {item['color']} / {item['size']}"
                                    inv_item_id = find_shopify_inventory_item(
                                        variant_map, item["product"], item["color"], item["size"]
                                    )
                                    if inv_item_id is None:
                                        unmatched.append(label)
                                        continue
                                    try:
                                        add_shopify_onhand_quantity(inv_item_id, location_id, delta)
                                        synced += 1
                                    except Exception as e:
                                        failed.append(f"{label}: {e}")
                                if synced:
                                    messages.append({"kind": "success", "text": f"{synced} item(s) added to Shopify's on-hand quantity.", "icon": ":material/sync:"})
                                if unmatched:
                                    messages.append({"kind": "warning", "text":
                                        "Couldn't match to a Shopify variant (Sheet quantity was still "
                                        "updated) — check these manually in Shopify:\n\n"
                                        + "\n".join(f"- {m}" for m in unmatched)
                                    })
                                if failed:
                                    messages.append({"kind": "error", "text":
                                        "Matched in Shopify but the inventory update failed:\n\n"
                                        + "\n".join(f"- {f}" for f in failed)
                                    })
                            except Exception as e:
                                messages.append({"kind": "error", "text": str(e)})

                    # Always cleared, success or failure — otherwise a Sheets
                    # write failure would leave the button stuck disabled forever.
                    st.session_state["restock_applying"] = False
                    st.session_state["restock_messages"] = messages
                    st.session_state["restock_balloons"] = sheet_update_ok
                st.rerun()

        # Changing the product filter, typing in a quantity box, or clicking
        # Apply Restock all rerun just this fragment instead of the whole
        # page (sidebar, CSS, the rest of the app) — with up to ~139
        # individual widgets to redraw, that was the actual source of the
        # lag when switching filters. st.rerun() above still forces a full
        # app rerun as normal (its default behavior, even called from inside
        # a fragment), so the success/balloons flow after Apply is unchanged.
        _render_restock_items()
    except Exception as e:
        st.error(f"Could not load inventory: {e}")

# ─────────────────────────────────────────────────────────────────────────────
# PAGE: ADD PRODUCT
# ─────────────────────────────────────────────────────────────────────────────

elif page == "➕ Add Product":
    st.subheader("Add New Product to Inventory")

    # Products created in Shopify only show up in Studio (Demand & Reorder, fulfillment, restock)
    # once they have rows in the inventory sheet — offer to copy them over.
    if "ap_import_msg" in st.session_state:
        st.success(st.session_state.pop("ap_import_msg"), icon=":material/check_circle:")
    try:
        _missing, _skipped = shopify_variants_missing_from_studio(load_inventory(), fetch_shopify_catalog())
    except Exception as e:
        _missing, _skipped = [], []
        st.warning(f"Couldn't check Shopify for new products: {e}")
    if _missing:
        _by_prod = {}
        for v in _missing:
            _by_prod.setdefault(v["product"], []).append(v)
        with st.container(border=True):
            st.markdown("**New in Shopify, not in Studio yet**")
            st.caption("Until they're added here they don't appear in Demand & Reorder, and fulfillment can't take stock off them.")
            _picked = st.multiselect(
                "Products to add", list(_by_prod), default=list(_by_prod), key="ap_import_products",
                format_func=lambda t: f"{t}  —  {len(_by_prod[t])} variants",
            )
            st.caption("Each variant starts at its Shopify on-hand quantity (0 if you haven't received stock yet).")
            if st.button("Add to Studio inventory", type="primary", icon=":material/download:",
                         disabled=not _picked, key="ap_import_btn"):
                with st.spinner("Adding to Google Sheets…"):
                    try:
                        _rows = [[v["product"], v["color"], v["size"], max(0, v["on_hand"])]
                                 for t in _picked for v in _by_prod[t]]
                        get_ws().append_rows(_rows)
                        load_inventory.clear()
                        st.session_state["ap_import_msg"] = f"Added {len(_rows)} variants from {len(_picked)} product(s) to Studio."
                        st.rerun()
                    except Exception as e:
                        st.error(str(e))
    else:
        st.success("Everything in Shopify is already in Studio.", icon=":material/check_circle:")
    if _skipped:
        st.caption("Not listed because Studio already has them under a similar name: " + ", ".join(_skipped))
    st.divider()
    st.markdown("**Or add a product by hand**")

    name = st.text_input("Product Name", placeholder="e.g. High Waist Leggings")
    col1, col2 = st.columns(2)
    with col1:
        colors_raw = st.text_area("Colors (one per line)", placeholder="Black\nNude\nPink", height=160)
    with col2:
        sizes_raw = st.text_area("Sizes (one per line)", value="XS\nS\nM\nL\nXL\nXXL", height=160)
    start_qty = st.number_input("Starting quantity per variant", min_value=0, value=0)

    colors   = [c.strip() for c in colors_raw.splitlines() if c.strip()]
    sizes    = [s.strip() for s in sizes_raw.splitlines() if s.strip()]
    variants = [(name, c, s, start_qty) for c in colors for s in sizes] if name else []

    if variants:
        st.caption(f"Preview — {len(variants)} variant(s):")
        st.dataframe(
            pd.DataFrame(variants, columns=["Product", "Color", "Size", "Qty"]),
            use_container_width=True, hide_index=True,
        )

    if st.button("Add to Inventory", type="primary", disabled=not variants):
        with st.spinner("Adding to Google Sheets…"):
            try:
                ws = get_ws()
                existing_keys = set(load_inventory().keys())
                to_add = [v for v in variants
                          if (v[0].lower(), v[1].lower(), v[2].lower()) not in existing_keys]
                skipped_count = len(variants) - len(to_add)
                if to_add:
                    ws.append_rows([[p, c, s, q] for p, c, s, q in to_add])
                    load_inventory.clear()
                msg = f"{len(to_add)} variant(s) added to inventory."
                if skipped_count:
                    msg += f" ({skipped_count} skipped — already existed.)"
                st.success(msg, icon=":material/check_circle:")
            except Exception as e:
                st.error(str(e))

# ─────────────────────────────────────────────────────────────────────────────
# PAGE: VIEW INVENTORY
# ─────────────────────────────────────────────────────────────────────────────

elif page == "📋 View Inventory":
    st.subheader("Current Inventory")
    is_admin_inv = st.session_state.get("role") == "admin"

    for _m in st.session_state.pop("inv_edit_msgs", []):
        getattr(st, _m["kind"])(_m["text"], icon=_m.get("icon"))

    def _save_inventory_edits(changes, sync_shopify):
        """changes: [(sheet_row, label, old_qty, new_qty, product, color, size)]. Writes the Studio
        sheet, then (if asked) sets Shopify's on-hand to the same number. Setting an exact number
        is safe to repeat, so a double click can't double-apply anything."""
        msgs = []
        load_inventory.clear()
        current = {v["row"]: v for v in load_inventory().values()}
        todo, conflicts = [], []
        for row, label, old, new, prod, color, size in changes:
            cur = current.get(row)
            if cur is None or cur["qty"] != old:
                conflicts.append(label)  # someone changed it since this page loaded
            else:
                todo.append((row, label, new, prod, color, size))
        if todo:
            try:
                batch_update_qty(get_ws(), [(row, new) for row, _, new, *_ in todo])
                msgs.append({"kind": "success", "icon": ":material/check_circle:",
                             "text": f"Saved {len(todo)} quantit{'y' if len(todo) == 1 else 'ies'} to the Studio sheet."})
            except Exception as e:
                msgs.append({"kind": "error", "text": f"Could not save to the Studio sheet: {e}"})
                todo = []
        if todo and sync_shopify:
            synced, unmatched, failed = 0, [], []
            try:
                variant_map = fetch_shopify_variant_map()
                location_id = get_primary_location_id()
                for row, label, new, prod, color, size in todo:
                    item_id = find_shopify_inventory_item(variant_map, prod, color, size)
                    if item_id is None:
                        unmatched.append(label)
                        continue
                    try:
                        set_shopify_onhand_quantity(item_id, location_id, new)
                        synced += 1
                    except Exception as e:
                        failed.append(f"{label}: {e}")
            except Exception as e:
                failed.append(str(e))
            if synced:
                msgs.append({"kind": "success", "icon": ":material/sync:",
                             "text": f"Shopify's on-hand updated for {synced} item(s)."})
            if unmatched:
                msgs.append({"kind": "warning", "text": "Not found in Shopify (the sheet was still saved):"
                                                        + chr(10) * 2 + chr(10).join(f"- {m}" for m in unmatched)})
            if failed:
                msgs.append({"kind": "error", "text": "Saved to the sheet, but Shopify's update failed:"
                                                      + chr(10) * 2 + chr(10).join(f"- {f}" for f in failed)})
        if conflicts:
            msgs.append({"kind": "warning", "text": "Skipped because someone else changed them first. "
                                                    "Check the new value and edit again:"
                                                    + chr(10) * 2 + chr(10).join(f"- {c}" for c in conflicts)})
        st.session_state["inv_edit_msgs"] = msgs
        st.session_state["inv_editor_ver"] = st.session_state.get("inv_editor_ver", 0) + 1  # reset the grid

    try:
        with st.spinner("Loading…"):
            inv = load_inventory()

        df = pd.DataFrame(
            [{"Product": v["product"], "Color": v["color"], "Size": v["size"], "Qty": v["qty"]}
             for v in inv.values()],
            index=[v["row"] for v in inv.values()],
        )

        fc1, fc2 = st.columns(2)
        products = ["All"] + sorted(df["Product"].unique().tolist())
        sel_prod = fc1.selectbox("Filter by Product", products)
        if sel_prod != "All":
            df = df[df["Product"] == sel_prod]
            colors = ["All"] + sorted(df["Color"].unique().tolist())
            sel_col = fc2.selectbox("Filter by Color", colors)
            if sel_col != "All":
                df = df[df["Color"] == sel_col]

        if is_admin_inv:
            sync_shopify = st.checkbox(
                "Also set Shopify's on-hand to the same number when I save", value=True, key="inv_sync_shopify",
                help="Off = only the Studio sheet changes. Nothing syncs automatically — only what you save here.",
            )
            edited = st.data_editor(
                df, hide_index=True, use_container_width=True,
                disabled=["Product", "Color", "Size"], key=f"inv_editor_{st.session_state.get('inv_editor_ver', 0)}",
                column_config={"Qty": st.column_config.NumberColumn("Qty", step=1, format="%d", help="Click a number to change it.")},
            )
            changes = []
            for row in df.index:
                old, new = df.at[row, "Qty"], edited.at[row, "Qty"]
                if pd.isna(new) or int(new) == int(old):
                    continue
                r = df.loc[row]
                changes.append((int(row), f"{r['Product']} — {r['Color']} / {r['Size']}", int(old), int(new),
                                r["Product"], r["Color"], r["Size"]))
            if changes:
                st.markdown(f"**{len(changes)} change{'s' if len(changes) != 1 else ''} not saved yet**")
                for _, label, old, new, *_ in changes:
                    st.caption(f"{label}: {old} → **{new}**")
                st.button(
                    f"Save {len(changes)} change{'s' if len(changes) != 1 else ''}", type="primary", icon=":material/save:",
                    key="inv_save", on_click=_save_inventory_edits, args=(changes, sync_shopify),
                )
        else:
            st.dataframe(df, use_container_width=True, hide_index=True)
        st.caption(f"{len(df)} variant(s)  |  {df['Qty'].sum()} total units")

    except Exception as e:
        st.error(f"Could not load inventory: {e}")

# ─────────────────────────────────────────────────────────────────────────────
# PAGE: DEMAND & REORDER
# ─────────────────────────────────────────────────────────────────────────────

elif page == "📊 Demand & Reorder":
    st.subheader("Demand & Reorder Suggestions")
    st.caption(
        "Sales velocity is adjusted for the days each item was actually out of stock "
        "on Shopify (Available quantity at or below zero), so a stock-out doesn't make "
        "demand look lower than it really is. Logged automatically once a day — "
        "accuracy improves the more often this page is checked."
    )

    today = datetime.now().date()

    try:
        with st.spinner("Loading inventory & recording today's stock snapshot…"):
            inv = load_inventory()
            recorded_today = record_snapshot_if_needed(inv)
            if recorded_today:
                load_snapshots.clear()
            records = load_snapshots()

        tracking_start_date = min(
            (datetime.strptime(r[0], "%Y-%m-%d").date() for r in records),
            default=today,
        )

        d1, d2, d3, d4 = st.columns([1, 1, 1, 1.2])
        start_date = d1.date_input(
            "Sales data from", value=max(tracking_start_date, today - timedelta(days=90)),
            min_value=tracking_start_date, max_value=today,
            help="Set this to a product's launch date to exclude the period before it existed. "
                 f"Can't go earlier than when stock tracking began ({tracking_start_date.strftime('%b %d, %Y')}).",
        )
        end_date = d2.date_input("Sales data to", value=today, min_value=tracking_start_date, max_value=today)
        lead_time = d3.slider("Lead time (days)", min_value=5, max_value=21, value=9,
                               help="Sweet Mayhem's supplier lead time is ~7–10 days.")
        coverage_days = d4.number_input("Target stock coverage (days)", min_value=5, max_value=90, value=25, step=1,
                                         help="How many days of stock you want on hand once the order arrives. "
                                              "Reorder qty = daily demand × (lead time + this) − stock − incoming.")

        if start_date > end_date:
            st.error("'Sales data from' must be on or before 'Sales data to'.")
            st.stop()

        try:
            _new_in_shopify, _ = shopify_variants_missing_from_studio(inv, fetch_shopify_catalog())
        except Exception:
            _new_in_shopify = []
        if _new_in_shopify:
            _names = sorted({v["product"] for v in _new_in_shopify}, key=str.lower)
            st.warning(
                "These Shopify products aren't in Studio inventory yet, so they're missing from this list: "
                + ", ".join(_names) + ". Open **➕ Add Product** and press *Add to Studio inventory*.",
                icon=":material/inventory:",
            )

        with st.spinner("Fetching sales history from Shopify…"):
            orders = fetch_shopify_sales(start_date=start_date, end_date=end_date)
            sold, _unmatched = aggregate_sales(orders, inv)

        stock_days = compute_stock_days(records, start_date, end_date)

        tracked_counts = [len(v["tracked"]) for v in stock_days.values()]
        max_tracked = max(tracked_counts) if tracked_counts else 0
        if max_tracked < MIN_TRACKED_DAYS:
            st.info(
                f"{max_tracked} day(s) of stock-history recorded so far. Demand is shown as a "
                f"raw average (unadjusted) until {MIN_TRACKED_DAYS} days are tracked — check back "
                f"as the history builds up.",
                icon=":material/calendar_month:",
            )
        else:
            st.info(
                f"{max_tracked} day(s) of stock-history recorded — adjusted figures below where available.",
                icon=":material/calendar_month:",
            )

        incoming_by_key, _incoming_detail, _open_batches = compute_incoming()

        available_data = fetch_shopify_available_by_key()
        continue_oos_by_key, shopify_qty_by_key = {}, {}
        for key, v in inv.items():
            info = _match_shopify_available(available_data, v["product"], v["color"], v["size"])
            continue_oos_by_key[key] = bool(info and info.get("continue_oos"))
            if info:
                shopify_qty_by_key[key] = info["available"]

        df = build_reorder_table(
            inv, sold, stock_days, start_date, end_date, lead_time, coverage_days,
            incoming_by_key, continue_oos_by_key, shopify_qty_by_key,
        )

        s1, s2, s3, s4 = st.columns(4)
        s1.markdown(f'<div class="stat"><p class="num">{(df["Status"]=="Reorder Now").sum()}</p><p class="lbl">Reorder Now</p></div>', unsafe_allow_html=True)
        s2.markdown(f'<div class="stat"><p class="num">{(df["Status"]=="Reorder Soon").sum()}</p><p class="lbl">Reorder Soon</p></div>', unsafe_allow_html=True)
        s3.markdown(f'<div class="stat"><p class="num">{(df["Current Qty"]<=0).sum()}</p><p class="lbl">Out of Stock</p></div>', unsafe_allow_html=True)
        s4.markdown(f'<div class="stat"><p class="num">{int(df["Reorder Qty"].sum())}</p><p class="lbl">Units to Reorder</p></div>', unsafe_allow_html=True)
        st.markdown("<br>", unsafe_allow_html=True)

        needs_reorder_only = st.checkbox("Only show items I need to reorder", value=False)

        fc1, fc2 = st.columns(2)
        status_options = df["Status"].unique().tolist()
        status_filter = fc1.multiselect(
            "Filter by Status", status_options,
            default=[x for x in ("Reorder Now", "Reorder Soon") if x in status_options] or status_options,
            help="Reorder Now: order today. Reorder Soon: stock runs out within 7 days after the lead time. "
                 "OK: no order needed yet. Create Order and the Excel report use exactly what is shown here.",
        )
        products = ["All"] + sorted(df["Product"].unique().tolist())
        prod_filter = fc2.selectbox("Filter by Product", products)

        fdf = df[df["Status"].isin(status_filter)]
        if prod_filter != "All":
            fdf = fdf[fdf["Product"] == prod_filter]
        if needs_reorder_only:
            fdf = fdf[fdf["Reorder Qty"] > 0]
        fdf = fdf.sort_values("Days Left")

        try:
            reorder_product_images = fetch_shopify_product_images()
        except Exception as e:
            reorder_product_images = {}
            rc1, rc2 = st.columns([5, 1])
            rc1.error(f"Product photos unavailable right now: {type(e).__name__}: {e}")
            if rc2.button("Retry photos", key="reorder_retry_photos"):
                fetch_shopify_product_images.clear()
                st.rerun()
        else:
            if not reorder_product_images:
                st.warning(
                    "Shopify returned no product photos at all (0 products with an "
                    "image) — check that your products have a featured image set."
                )
        try:
            reorder_color_images = fetch_shopify_color_images()
        except Exception:
            reorder_color_images = {}
        render_reorder_table(fdf, reorder_product_images, lead_time, reorder_color_images)
        st.caption(
            f"{len(fdf)} variant(s) shown  |  Sales data: {start_date.strftime('%b %d, %Y')} – "
            f"{end_date.strftime('%b %d, %Y')}  |  Lead time: {lead_time} days  |  "
            f"Target coverage: {coverage_days} days"
        )

        reorder_items = fdf[fdf["Reorder Qty"] > 0]
        st.markdown("")
        oc1, oc2 = st.columns(2)
        if oc1.button(
            f"Create Order — {len(reorder_items)} item(s), {int(reorder_items['Reorder Qty'].sum())} units (as filtered)",
            icon=":material/local_shipping:", type="primary", use_container_width=True,
            disabled=reorder_items.empty,
        ):
            prefill = {}
            for _, r in reorder_items.iterrows():
                prefill.setdefault(r["Product"], {})[(r["Color"], r["Size"])] = int(r["Reorder Qty"])
            # Start the order form fresh, so it shows exactly these filtered quantities and
            # nothing left over from an earlier visit.
            for k in list(st.session_state.keys()):
                if k.startswith("new_ship_"):
                    del st.session_state[k]
            st.session_state.pop("prefill_reorder_applied", None)
            st.session_state["prefill_reorder"] = prefill
            st.session_state.page = "📥 Purchase Orders"
            st.rerun()

        buf = io.BytesIO()
        fdf.sort_values("Days Left").to_excel(buf, index=False)
        buf.seek(0)
        oc2.download_button(
            "Download Reorder Report (as filtered)",
            icon=":material/download:",
            data=buf,
            file_name=f"reorder_report_{datetime.now().strftime('%Y-%m-%d')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )

    except Exception as e:
        st.error(f"Could not compute demand & reorder data: {e}")

# ─────────────────────────────────────────────────────────────────────────────
# PAGE: PURCHASE ORDERS
# ─────────────────────────────────────────────────────────────────────────────

elif page == "📥 Purchase Orders":
    st.subheader("Purchase Orders")
    st.caption(
        "Create a purchase order here — it shows up in Shipment Tracker and "
        "Shipment Details too. New orders stay invisible to Shopify and Demand "
        "& Reorder until you act on them below. Mark as Ordered so Demand & "
        "Reorder counts the quantities as incoming. Add to Shopify's on-hand "
        "inventory whenever you're confident an order is coming — even before "
        "it physically arrives, e.g. to start pre-selling. Add to the Studio's "
        "own inventory separately, once you actually have it on hand. All "
        "three are independent."
    )

    if "shipment_edit_message" in st.session_state:
        st.success(st.session_state.pop("shipment_edit_message"), icon=":material/check_circle:")

    if st.button("Refresh", icon=":material/refresh:"):
        load_shipments.clear()
        load_line_items.clear()
        st.rerun()

    try:
        with st.spinner("Loading purchase orders…"):
            tracker_df, _ = load_shipments()
            qty_by_key, detail_rows, marked_batches = compute_incoming()

        pending_df = tracker_df[~tracker_df["Status"].isin(["Received", "Cancelled"])] if not tracker_df.empty else tracker_df
        total_incoming_units = sum(r["Incoming Qty"] for r in detail_rows)

        s1, s2, s3, s4 = st.columns(4)
        s1.markdown(f'<div class="stat"><p class="num">{len(pending_df)}</p><p class="lbl">Pending Batches</p></div>', unsafe_allow_html=True)
        s2.markdown(f'<div class="stat"><p class="num">{len(marked_batches)}</p><p class="lbl">Marked as Ordered</p></div>', unsafe_allow_html=True)
        s3.markdown(f'<div class="stat"><p class="num">{total_incoming_units:,}</p><p class="lbl">Total Incoming Units</p></div>', unsafe_allow_html=True)
        s4.markdown(f'<div class="stat"><p class="num">{len(detail_rows)}</p><p class="lbl">Variants Incoming</p></div>', unsafe_allow_html=True)
        st.markdown("")

        existing_batch_nums = [
            int(m.group(1)) for m in (
                re.match(r"Batch (\d+)$", str(b).strip(), re.IGNORECASE) for b in tracker_df["Batch #"]
            ) if m
        ] if not tracker_df.empty else []
        next_batch_default = f"Batch {max(existing_batch_nums) + 1}" if existing_batch_nums else "Batch 1"
        po_product_names = sorted({v["product"] for v in load_inventory().values()})

        # Kept in session_state (not popped) so every rerun — including the one
        # triggered by clicking "Create Purchase Order" itself — rebuilds the
        # grids with the same base quantities. A data_editor's returned value
        # falls back to whatever its `data` argument says for any cell the
        # user hasn't explicitly touched, so if this disappeared after the
        # first render, an untouched prefilled cell would silently go back to
        # 0 the moment the create-order rerun re-evaluated the page.
        reorder_prefill = st.session_state.get("prefill_reorder")
        if reorder_prefill and not st.session_state.get("prefill_reorder_applied"):
            st.session_state["new_ship_items"] = list(reorder_prefill.keys())
            st.session_state["prefill_reorder_applied"] = True

        with st.expander("Create Purchase Order", icon=":material/add_circle:", expanded=bool(reorder_prefill)):
            if reorder_prefill:
                st.info(
                    "Pre-filled from your Demand & Reorder list — review the quantities "
                    "below before creating the order.",
                    icon=":material/auto_awesome:",
                )

            c1, c2 = st.columns(2)
            nb_batch = c1.text_input("Batch #", value=next_batch_default, key="new_ship_batch")
            nb_brand = c2.text_input("Brand", value="Sweet Mayhem", key="new_ship_brand")

            nb_items = st.multiselect("Products in this order", options=po_product_names, key="new_ship_items")

            nb_line_items = []
            nb_unit_prices = {}
            inv_for_new = load_inventory()
            fixed_prices = load_product_prices()
            try:
                nb_product_images = fetch_shopify_product_images()
            except Exception as e:
                nb_product_images = {}
                st.error(f"Product photos unavailable right now: {type(e).__name__}: {e}")
            for prod in nb_items:
                prod_variants = [v for v in inv_for_new.values() if v["product"] == prod]
                colors = sorted({v["color"] for v in prod_variants})
                sizes = sorted({v["size"] for v in prod_variants}, key=_size_sort_key)
                prod_img = _match_product_image(nb_product_images, prod)
                hdr_img_col, hdr_name_col = st.columns([1, 9])
                if prod_img:
                    hdr_img_col.image(prod_img, width=40)
                hdr_name_col.markdown(f"**{prod}**")
                prod_prefill = (reorder_prefill or {}).get(prod, {})
                if colors and sizes:
                    hdr_cols = st.columns([2] + [1] * len(sizes))
                    hdr_cols[0].caption("")
                    for hc, size in zip(hdr_cols[1:], sizes):
                        hc.caption(size)
                    for color in colors:
                        row_cols = st.columns([2] + [1] * len(sizes))
                        row_cols[0].write(color)
                        for cc, size in zip(row_cols[1:], sizes):
                            cc.number_input(
                                f"{prod} — {color} / {size}",
                                min_value=0, step=1,
                                value=int(prod_prefill.get((color, size), 0)),
                                key=f"new_ship_qty_{prod}__{color}__{size}",
                                label_visibility="collapsed",
                            )
                else:
                    st.caption("No color/size variants found in inventory for this product.")
                unit_price = st.number_input(
                    f"Unit price — {prod} ($)", min_value=0.0, step=0.01, format="%.2f",
                    value=fixed_prices.get(prod, 0.0), key=f"new_ship_price_{prod}",
                    help="Remembered from last time — changing it here updates the fixed price for future shipments too.",
                )
                nb_unit_prices[prod] = unit_price
                prod_items = 0
                for color in colors:
                    for size in sizes:
                        qty = int(st.session_state.get(f"new_ship_qty_{prod}__{color}__{size}", 0) or 0)
                        if qty > 0:
                            prod_items += qty
                            nb_line_items.append({
                                "product": prod, "color": color, "size": size,
                                "qty": qty, "unit_price": unit_price,
                            })
                st.caption(f"Total: **{prod_items} items · ${prod_items * unit_price:,.2f}**")

            if nb_line_items:
                nb_total_items = sum(e["qty"] for e in nb_line_items)
                nb_price = sum(e["qty"] * e["unit_price"] for e in nb_line_items)
                st.caption(f"Total: **{nb_total_items} items · ${nb_price:,.2f}**")
            else:
                nb_total_items, nb_price = 0, 0.0

            if st.button("Create Purchase Order", type="primary", use_container_width=True, key="new_ship_create"):
                if not nb_batch.strip():
                    st.error("Batch # is required.")
                elif not tracker_df.empty and nb_batch.strip().lower() in tracker_df["Batch #"].str.lower().tolist():
                    st.error(f"'{nb_batch.strip()}' already exists — pick a different Batch #.")
                else:
                    batch_name = nb_batch.strip()
                    add_shipment({
                        "Batch #": batch_name,
                        "Brand": nb_brand.strip(),
                        "Date Paid": datetime.now().date(),
                        "Date Shipped": None,
                        "Shipment Type": "",
                        "Shipping Company": "",
                        "Warehouse Address": "",
                        "Shipping Mark": "",
                        "Tracking #": "",
                        "Date Received": None,
                        "raw_status": "",
                        "Total Items": nb_total_items,
                        "Price": nb_price,
                        "# of Cartons": 0,
                        "Notes": "",
                        "Items Ordered": ", ".join(nb_items),
                        "Img ref.": "",
                        "Shopify Inventory Status": "",
                        "Marked as Ordered": "",
                        "WTB Order #": "",
                    })
                    if nb_line_items:
                        save_line_items(batch_name, nb_line_items)
                    priced = {p: v for p, v in nb_unit_prices.items() if v > 0}
                    if priced:
                        set_product_prices(priced)
                    for k in list(st.session_state.keys()):
                        if k.startswith("new_ship_"):
                            del st.session_state[k]
                    st.session_state.pop("prefill_reorder", None)
                    st.session_state.pop("prefill_reorder_applied", None)
                    st.session_state["shipment_edit_message"] = f"{batch_name} created — fill in its shipping details below."
                    st.session_state["shipment_detail_select"] = batch_name
                    st.session_state[f"ship_editing_{batch_name}"] = True
                    st.session_state.page = "🧾 Shipment Details"
                    st.rerun()

        st.markdown("### Receiving")
        if pending_df.empty:
            st.caption("No pending batches to receive.")
        else:
            po_batch = st.selectbox("Batch #", pending_df["Batch #"].tolist(), key="po_receive_batch_select")
            po_row = pending_df[pending_df["Batch #"] == po_batch].iloc[0]
            po_line_items = [it for it in load_line_items() if it["batch"] == po_batch]

            if not po_line_items:
                st.info(f"{po_batch} has no product breakdown yet — this only applies to batches created via \"Create Purchase Order\" above.")
            else:
                po_shopify_done = (po_row["Shopify Inventory Status"] or "").strip() == SHOPIFY_ADDED_MARKER
                po_received_done = po_row["Status"] == "Received"
                po_marked_done = (po_row["Marked as Ordered"] or "").strip() == MARKED_ORDERED_MARKER

                if po_marked_done:
                    st.success(f"{po_batch} is marked as ordered — its quantities count as incoming on Demand & Reorder.", icon=":material/check_circle:")
                else:
                    st.caption(f"{po_batch}: mark it as ordered so Demand & Reorder counts these quantities as incoming, without touching Shopify.")
                if st.button(
                    "Mark as Ordered" if not po_marked_done else "Already marked as ordered",
                    icon=":material/playlist_add_check:", use_container_width=True,
                    type="primary" if not po_marked_done else "secondary",
                    disabled=po_marked_done,
                    key=f"po_mark_ordered_{po_row['row']}",
                ):
                    mark_batch_as_ordered(po_row)
                    st.session_state["shipment_edit_message"] = f"{po_batch} marked as ordered — now counted as incoming on Demand & Reorder."
                    st.rerun()

                st.markdown("")
                rc1, rc2 = st.columns(2)
                with rc1:
                    if po_shopify_done:
                        st.success("Added to Shopify", icon=":material/check_circle:")
                        st.caption("Adding again will add these quantities a second time — only do this if you're sure it's needed.")
                    if st.button(
                        "Add to Shopify Inventory" if not po_shopify_done else "Add to Shopify again",
                        icon=":material/sync:", use_container_width=True,
                        type="secondary" if po_shopify_done else "primary",
                        key=f"po_add_shopify_{po_row['row']}",
                    ):
                        with st.spinner("Adding to Shopify's on-hand inventory…"):
                            synced, unmatched, failed = add_batch_to_shopify(po_row, po_line_items)
                        msg = []
                        if synced:
                            msg.append(f"{synced} item(s) added to Shopify.")
                        if unmatched:
                            msg.append(f"{len(unmatched)} unmatched: " + ", ".join(unmatched))
                        if failed:
                            msg.append(f"{len(failed)} failed: " + ", ".join(failed))
                        st.session_state["shipment_edit_message"] = " ".join(msg) if msg else "Nothing to add."
                        st.rerun()

                with rc2:
                    if po_received_done:
                        st.success("Added to Studio Inventory", icon=":material/check_circle:")
                        st.caption("Adding again will add these quantities a second time — only do this if you're sure it's needed.")
                    if st.button(
                        "Add to Studio Inventory" if not po_received_done else "Add to Studio Inventory again",
                        icon=":material/inventory_2:", use_container_width=True,
                        type="secondary" if po_received_done else "primary",
                        key=f"po_add_studio_{po_row['row']}",
                    ):
                        with st.spinner("Adding to the Studio inventory…"):
                            added, unmatched = receive_batch_to_studio_inventory(po_line_items)
                        update_shipment(int(po_row["row"]), {
                            **_row_to_fields(po_row),
                            "raw_status": "Received",
                            "Date Received": datetime.now().date(),
                        })
                        msg = [f"{added} item(s) added to Studio inventory."]
                        if unmatched:
                            msg.append(f"{len(unmatched)} unmatched: " + ", ".join(unmatched))
                        st.session_state["shipment_edit_message"] = " ".join(msg)
                        st.rerun()

        st.markdown("")
        st.markdown("### Pending Batches")
        if pending_df.empty:
            st.info("No pending purchase orders — every batch is either Received or Cancelled.")
        else:
            render_shipment_table(pending_df)

    except Exception as e:
        st.error(f"Could not load purchase orders: {e}")

# ─────────────────────────────────────────────────────────────────────────────
# PAGE: CANCELLED ORDERS
# ─────────────────────────────────────────────────────────────────────────────

elif page == "🚫 Cancelled Orders":
    st.subheader("Cancelled Orders")
    st.caption("Roadrunner cancellations → Khawla & Sacha's follow-up queue. Shared across every device.")

    is_admin = st.session_state.role == "admin"

    if st.button("Refresh", icon=":material/refresh:"):
        load_cancelled_orders.clear()
        load_co_settings.clear()
        st.session_state.pop("co_local_patches", None)
        st.rerun()

    if "co_upload_msg" in st.session_state:
        st.success(st.session_state.pop("co_upload_msg"), icon=":material/check_circle:")
    if "co_upload_err" in st.session_state:
        st.error(st.session_state.pop("co_upload_err"))

    try:
        with st.spinner("Loading…"):
            co_settings = load_co_settings()
            co_orders = load_cancelled_orders()
    except Exception as e:
        st.error(f"Could not load cancelled orders: {e}")
        st.stop()

    # Edits made THIS session (stage/outcome/notes) are applied on top of the
    # possibly-cached list rather than forcing a fresh Sheet read on every
    # click — see the comment on update_co_order() for why.
    co_patches = st.session_state.get("co_local_patches", {})
    if co_patches:
        for o in co_orders:
            if o["row"] in co_patches:
                o.update(co_patches[o["row"]])

    co_locked_employee = None
    if not is_admin and st.session_state.username:
        for emp in co_settings["employees"]:
            if emp.lower() == st.session_state.username.strip().lower():
                co_locked_employee = emp
                break

    co_visible = [o for o in co_orders if (not co_locked_employee or o["assigned_to"] == co_locked_employee)]

    co_today = datetime.now().strftime("%Y-%m-%d")
    co_added_today = [o for o in co_visible if o["date_added"] == co_today]
    co_todo_all = [o for o in co_visible if not co_is_messaged(o)]

    ct1, ct2, ct3 = st.columns(3)
    ct1.markdown(f'<div class="stat"><p class="num">{len(co_added_today)}</p><p class="lbl">Added today · ${sum(o["total_usd"] for o in co_added_today):,.2f} at risk</p></div>', unsafe_allow_html=True)
    ct2.markdown(f'<div class="stat"><p class="num" style="color:var(--rr-red)">{len(co_todo_all)}</p><p class="lbl">To message · ${sum(o["total_usd"] for o in co_todo_all):,.2f}</p></div>', unsafe_allow_html=True)
    ct3.markdown(f'<div class="stat"><p class="num" style="color:#227A55">{len(co_visible) - len(co_todo_all)}</p><p class="lbl">Messaged</p></div>', unsafe_allow_html=True)

    st.markdown("")

    if is_admin:
        with st.expander("Upload today's Roadrunner export", icon=":material/upload:"):
            st.caption('.xlsx or .csv — the "Orders" export from the dashboard. Already-tracked orders are skipped automatically.')
            try:
                co_last_done = max((datetime.strptime(o["date_added"][:10], "%Y-%m-%d").date()
                                    for o in co_orders if o["date_added"]), default=None)
            except ValueError:
                co_last_done = None
            rr_date_hint(co_last_done)
            co_file = st.file_uploader("Roadrunner export", type=["xlsx", "xls", "csv"], label_visibility="collapsed")
            if co_file is not None:
                rr_file_check(co_file, co_last_done)
            # The uploaded file stays in the widget's state across the rerun
            # triggered below, so without this guard the same file would be
            # re-parsed and re-added in an infinite loop.
            co_file_id = f"{co_file.name}:{co_file.size}" if co_file is not None else None
            if co_file is not None and co_file_id != st.session_state.get("co_last_uploaded_file_id"):
                try:
                    with st.spinner("Parsing…"):
                        co_records, co_total_rows, co_skipped = parse_roadrunner_export(co_file)
                    co_existing_ids = {o["order_id"] for o in co_orders}
                    co_new_records = [r for r in co_records if r["order_id"] not in co_existing_ids]
                    co_existing_count = len(co_records) - len(co_new_records)
                    if co_new_records:
                        with st.spinner("Assigning and saving…"):
                            co_per_emp = add_cancelled_orders_batch(co_new_records, co_settings)
                        co_bits = ", ".join(f"{n} to {e}" for e, n in co_per_emp.items())
                        co_msg = f"Parsed {co_total_rows} row(s) → {len(co_new_records)} new order(s) added ({co_bits}), {co_existing_count} already tracked"
                    else:
                        co_msg = f"Parsed {co_total_rows} row(s) → 0 new order(s) added, {co_existing_count} already tracked"
                    if co_skipped:
                        co_msg += f", {co_skipped} skipped (not cancelled)"
                    st.session_state["co_last_uploaded_file_id"] = co_file_id
                    st.session_state["co_upload_msg"] = co_msg
                    st.rerun()
                except Exception as e:
                    st.session_state["co_last_uploaded_file_id"] = co_file_id
                    st.session_state["co_upload_err"] = f"Couldn't read that file — {e}"
                    st.rerun()

        with st.expander("Settings", icon=":material/settings:"):
            with st.form("co_settings_form"):
                cs1, cs2 = st.columns(2)
                co_emp1 = cs1.text_input("Employee 1", value=co_settings["employees"][0])
                co_emp1_w = cs1.number_input("Employee 1 workload share", min_value=0.0, step=0.5, value=float(co_settings["weights"][0]))
                co_emp2 = cs2.text_input("Employee 2", value=co_settings["employees"][1])
                co_emp2_w = cs2.number_input("Employee 2 workload share", min_value=0.0, step=0.5, value=float(co_settings["weights"][1]))
                cs3, cs4 = st.columns(2)
                co_coupon_code = cs3.text_input("Reusable coupon code", value=co_settings["coupon_code"])
                co_coupon_pct = cs4.number_input("Discount %", min_value=0.0, max_value=100.0, value=float(co_settings["coupon_percent"]))
                st.caption("New cancellations are split by these shares — changing them only affects orders added after that; use Rebalance below for untouched orders.")
                co_tpl1 = st.text_area("1st WhatsApp message template", value=co_settings["wa_template_1"])
                co_tpl_coupon = st.text_area("Coupon WhatsApp message template", value=co_settings["wa_template_coupon"])
                st.caption("Tokens: {firstname} {name} {employee} {items} {total} {code} {percent}")
                if st.form_submit_button("Save settings", type="primary", use_container_width=True):
                    co_old_names = co_settings["employees"]
                    co_new_names = [co_emp1.strip() or "Employee 1", co_emp2.strip() or "Employee 2"]
                    if co_old_names != co_new_names:
                        co_rename_map = {old: new for old, new in zip(co_old_names, co_new_names) if old != new}
                        if co_rename_map:
                            co_ws = get_co_ws()
                            co_rename_updates = [
                                {"range": gspread.utils.rowcol_to_a1(o["row"], 12), "values": [[co_rename_map[o["assigned_to"]]]]}
                                for o in co_orders if o["assigned_to"] in co_rename_map
                            ]
                            if co_rename_updates:
                                co_ws.batch_update(co_rename_updates)
                    co_new_weights = [co_emp1_w, co_emp2_w]
                    co_rr_state = [0.0, 0.0] if co_new_weights != co_settings["weights"] else co_settings["rr_state"]
                    save_co_settings({
                        "employees": co_new_names, "weights": co_new_weights, "rr_state": co_rr_state,
                        "coupon_code": co_coupon_code, "coupon_percent": co_coupon_pct,
                        "wa_template_1": co_tpl1, "wa_template_coupon": co_tpl_coupon,
                    })
                    load_cancelled_orders.clear()
                    st.success("Settings saved.")
                    st.rerun()

            if st.button("↻ Rebalance untouched orders", use_container_width=True):
                co_untouched = [o for o in co_orders if not co_is_messaged(o)]
                if not co_untouched:
                    st.info("Nothing untouched to rebalance.")
                else:
                    co_untouched.sort(key=lambda o: o["creation_date"])
                    co_settings["rr_state"] = [0.0, 0.0]
                    co_ws = get_co_ws()
                    co_rb_updates, co_per_emp = [], {}
                    for o in co_untouched:
                        emp = co_next_assignee(co_settings)
                        co_per_emp[emp] = co_per_emp.get(emp, 0) + 1
                        co_rb_updates.append({"range": gspread.utils.rowcol_to_a1(o["row"], 12), "values": [[emp]]})
                    co_ws.batch_update(co_rb_updates)
                    save_co_settings(co_settings)
                    co_bits = ", ".join(f"{n} to {e}" for e, n in co_per_emp.items())
                    st.success(f"Rebalanced {len(co_untouched)} untouched order(s): {co_bits}")
                    st.rerun()

    st.markdown("")

    if not co_locked_employee:
        co_tab_defs = ["All"] + co_settings["employees"]
        co_active_tab = st.radio("Assigned to", co_tab_defs, horizontal=True, label_visibility="collapsed")
    else:
        co_active_tab = "All"

    co_filtered = co_visible
    if not co_locked_employee and co_active_tab != "All":
        co_filtered = [o for o in co_filtered if o["assigned_to"] == co_active_tab]
    # Newest additions first (the day they were uploaded), then newest Roadrunner order within that day,
    # so today's upload is always at the top — whatever date Roadrunner created each order on.
    co_filtered.sort(key=lambda o: (o["date_added"], o["creation_date"]), reverse=True)

    # Two plain lists: who still needs a message, and who has had one.
    co_to_msg = [o for o in co_filtered if not co_is_messaged(o)]
    co_msgd = sorted((o for o in co_filtered if co_is_messaged(o)),
                     key=lambda o: (o["sent_at"] or o["date_added"], o["row"]), reverse=True)
    co_view_names = {"todo": f"To message ({len(co_to_msg)})", "done": f"Messaged ({len(co_msgd)})"}
    # The counts are part of each label, so when an order moves Streamlit sees a "new" radio and resets it
    # to the first option — remember the pick ourselves and put it back every run.
    if st.session_state.get("co_view_keep") not in co_view_names:
        st.session_state["co_view_keep"] = "todo"
    st.session_state["co_view"] = st.session_state["co_view_keep"]
    co_view = st.radio(
        "Show", list(co_view_names), horizontal=True, label_visibility="collapsed", key="co_view",
        format_func=co_view_names.get,
        on_change=lambda: st.session_state.__setitem__("co_view_keep", st.session_state["co_view"]),
    )
    co_shown = co_to_msg if co_view == "todo" else co_msgd

    if co_filtered:
        co_tsv = ["Order ID\tCustomer\tPhone\tAmount USD\tPayment\tCreated\tAddress\tItems\tStatus\tMessaged At\tNotes"]
        for o in co_filtered:
            co_status = "Recovered" if o["outcome"] == "recovered" else "Lost" if o["outcome"] == "lost" \
                else "Messaged" if co_is_messaged(o) else "To message"
            co_tsv.append("\t".join(str(v).replace("\t", " ").replace("\n", " ") for v in [
                o["order_id"], o["customer"], o["phone"], f"{o['total_usd']:.2f}", o["payment_status"],
                (o["creation_date"] or "").split(" ")[0], o["address"], "; ".join(co_parse_items(o["note"])),
                co_status, o["sent_at"], o["notes"],
            ]))
        st.download_button(
            "Download this list", "\n".join(co_tsv),
            file_name=f"cancelled_orders_{datetime.now().strftime('%Y-%m-%d')}.tsv",
            mime="text/tab-separated-values", icon=":material/download:",
        )

    if not co_filtered:
        st.info(
            "No cancellations tracked yet — upload today's Roadrunner export above to get started."
            if is_admin else
            "No cancellations tracked yet — ask an admin to upload today's export."
        )
    elif not co_shown:
        st.info("Everyone has been messaged. 🎉" if co_view == "todo" else "No one has been messaged yet.")
    else:
        if co_view == "todo" and len(co_shown) > 1:
            bk1, bk2 = st.columns([3, 2], vertical_alignment="center")
            co_bulk_ok = bk1.checkbox(f"I've messaged all {len(co_shown)} below", key=f"co_bulk_ok_{len(co_shown)}")
            bk2.button(
                f"Mark all {len(co_shown)} as messaged", icon=":material/done_all:", key="co_bulk_btn",
                disabled=not co_bulk_ok, use_container_width=True,
                on_click=co_mark_messaged, args=([o["row"] for o in co_shown],),
            )
        # Names of the newer orders (number ≥ 10,000: the prefix has changed by hand) come from Shopify.
        co_need = tuple(sorted({c for o in co_shown if (c := rr_counter(o["reference_id"])) and c >= 10000}))
        try:
            co_names = co_shopify_names(co_need) if co_need else {}
        except Exception:
            co_names = {}
        for o in co_shown:
            with st.container(border=True, key=f"co_card_{o['row']}"):
                cc1, cc2, cc3 = st.columns([1.6, 2.6, 1.4])
                with cc1:
                    co_avatar_bg = co_avatar_color(o["assigned_to"], co_settings["employees"])
                    co_initial = (o["assigned_to"] or "?").strip()[:1].upper()
                    st.markdown(
                        f'<div style="display:flex;align-items:center;gap:9px;margin-bottom:2px">'
                        f'<div class="rr-avatar" style="background:{co_avatar_bg}">{co_initial}</div>'
                        f'<div><div style="font-weight:700">{html.escape(co_order_label(o, co_names))}</div>'
                        f'<div style="font-size:0.72rem;color:#8b8f9b">{o["assigned_to"] or "—"}</div></div></div>',
                        unsafe_allow_html=True,
                    )
                with cc2:
                    st.markdown(f"**{o['customer'] or '—'}**")
                    if o["phone"]:
                        co_phone_digits = re.sub(r"[^0-9+]", "", o["phone"])
                        st.markdown(f"[:material/call: {o['phone']}](tel:{co_phone_digits})")
                    co_items = co_parse_items(o["note"])
                    if co_items:
                        st.caption(" · ".join(co_items))
                    if o["notes"]:
                        st.caption(f"Note: {o['notes']}")
                with cc3:
                    st.markdown(f"**${o['total_usd']:,.2f}**")
                    if o["outcome"] == "recovered":
                        co_pill_cls, co_label = "rr-pill-green", "✓ Recovered"
                    elif o["outcome"] == "lost":
                        co_pill_cls, co_label = "rr-pill-red", "✕ Lost"
                    elif co_is_messaged(o):
                        co_pill_cls = "rr-pill-blue"
                        co_label = f"Messaged {co_ago(o['sent_at'])}".strip()
                    else:
                        co_pill_cls, co_label = "rr-pill-amber", "To message"
                    st.markdown(f'<span class="rr-pill {co_pill_cls}">{co_label}</span>', unsafe_allow_html=True)
                    if co_added_label(o["date_added"]):
                        st.caption(f"Added {co_added_label(o['date_added'])}")

                st.markdown("")
                ac1, ac2 = st.columns([2.2, 1.6])
                if co_view == "todo":
                    with ac1:
                        if o["phone"]:
                            co_text = co_fill_template(co_settings["wa_template_1"], o, co_settings)
                            co_link_kw = {}
                            if CO_LINK_AUTOSENT:
                                # Opening the chat counts as messaging her: it moves to the Messaged list.
                                co_link_kw = {"on_click": co_mark_messaged, "args": ([o["row"]],)}
                                if CO_LINK_HAS_KEY:
                                    co_link_kw["key"] = f"co_wa_{o['row']}"
                            st.link_button("💬 Send WhatsApp", co_wa_link(o["phone"], co_text),
                                           use_container_width=True, **co_link_kw)
                        else:
                            st.caption("No phone number")
                    # Only needed when the link can't record the message itself (older Streamlit), or no phone.
                    if not CO_LINK_AUTOSENT or not o["phone"]:
                        with ac2:
                            st.button("Mark messaged", key=f"co_sent_{o['row']}", use_container_width=True,
                                      type="primary" if o["phone"] else "secondary",
                                      on_click=co_mark_messaged, args=([o["row"]],))
                else:
                    with ac1:
                        if o["phone"]:
                            st.link_button("Open chat", co_wa_link(o["phone"], ""), use_container_width=True)
                    with ac2:
                        st.button("↩ Put back in To message", key=f"co_back_{o['row']}", type="tertiary",
                                  use_container_width=True, on_click=co_put_back, args=(o["row"],))

# ─────────────────────────────────────────────────────────────────────────────
# PAGE: REFUNDS
# ─────────────────────────────────────────────────────────────────────────────

elif page == "💸 Refunds":
    st.subheader("Refunds")
    st.caption("Customer refund requests → Whish payout tracker. Shared across every device — everyone sees the same list.")

    if st.button("Refresh", icon=":material/refresh:"):
        load_refunds.clear()
        st.rerun()

    try:
        with st.spinner("Loading refunds…"):
            refunds = load_refunds()
    except Exception as e:
        st.error(f"Could not load refunds: {e}")
        st.stop()

    pending = [r for r in refunds if r["status"] == "Pending"]
    refunded = [r for r in refunds if r["status"] == "Refunded"]
    rejected = [r for r in refunds if r["status"] == "Rejected"]
    pending_sum = sum(r["amount"] or 0 for r in pending)
    refunded_sum = sum(r["amount"] or 0 for r in refunded)

    s1, s2, s3 = st.columns(3)
    s1.markdown(f'<div class="stat"><p class="num" style="color:#966600">{len(pending)}</p><p class="lbl">Pending · ${pending_sum:,.2f} owed</p></div>', unsafe_allow_html=True)
    s2.markdown(f'<div class="stat"><p class="num" style="color:#227A55">{len(refunded)}</p><p class="lbl">Refunded · ${refunded_sum:,.2f} paid out</p></div>', unsafe_allow_html=True)
    s3.markdown(f'<div class="stat"><p class="num" style="color:var(--rr-red)">{len(rejected)}</p><p class="lbl">Rejected</p></div>', unsafe_allow_html=True)

    st.markdown("")
    with st.expander("Log a new refund request", icon=":material/add_circle:"):
        with st.form("add_refund_form", clear_on_submit=True):
            c1, c2 = st.columns(2)
            order = c1.text_input("Order # *")
            customer = c2.text_input("Customer name *")
            c3, c4 = st.columns(2)
            amount = c3.number_input("Amount ($) *", min_value=0.0, step=0.01, format="%.2f")
            whish = c4.text_input("Whish number *")
            submitted = st.form_submit_button("Save refund", type="primary", use_container_width=True)
            if submitted:
                if not order.strip() or not customer.strip() or not whish.strip() or amount <= 0:
                    st.error("Order #, Customer name, Amount, and Whish number are all required.")
                else:
                    add_refund(order.strip(), customer.strip(), amount, whish.strip(), st.session_state.username)
                    st.success(f"Refund for {customer.strip()} logged.")
                    st.rerun()

    st.markdown("")
    if not refunds:
        st.info("No refund requests logged yet — use the form above to log one.")
    else:
        fc1, fc2 = st.columns([2, 1])
        search = fc1.text_input("Search", placeholder="Search order # or customer…", label_visibility="collapsed")
        status_filter = fc2.selectbox("Status filter", ["All"] + REFUND_STATUSES, label_visibility="collapsed")

        filtered = refunds
        if status_filter != "All":
            filtered = [r for r in filtered if r["status"] == status_filter]
        if search.strip():
            q = search.strip().lower().lstrip("#")   # "#19050" and "19050" find the same refund
            filtered = [r for r in filtered if q in r["order"].lower() or q in r["customer"].lower()]
        filtered = sorted(filtered, key=lambda r: r["date_logged"], reverse=True)

        if not filtered:
            st.caption("No refunds match this filter.")
        else:
            df = pd.DataFrame([{
                "Order #": r["order"], "Customer": r["customer"],
                "Amount": r["amount"], "Status": r["status"],
                "Whish Number": r["whish"], "Logged By": r["logged_by"],
                "Date": r["date_logged"],
            } for r in filtered])
            st.dataframe(
                style_status(df, column="Status"),
                use_container_width=True, hide_index=True,
                column_config={"Amount": st.column_config.NumberColumn(format="$%.2f")},
            )
            st.caption(f"{len(filtered)} of {len(refunds)} refund(s) shown")

        st.markdown("")
        st.markdown("### Update a Refund")
        with st.container(border=True, key="rf_update_panel"):
            sel_choice = st.selectbox(
                "Refund", refunds, label_visibility="collapsed",
                format_func=lambda r: f"{r['order']} — {r['customer']}",
                key="rf_selected_refund",
            )
            # Streamlit's selectbox can hand back a stale copy of the chosen
            # dict across a rerun (it doesn't reliably re-match a mutated
            # object by value) — re-resolve by row against the just-reloaded
            # list so the panel below always reflects the latest status.
            sel_refund = next((r for r in refunds if r["row"] == sel_choice["row"]), sel_choice)

            rf_pill_cls = {"Pending": "rr-pill-amber", "Refunded": "rr-pill-green", "Rejected": "rr-pill-red"}[sel_refund["status"]]
            st.markdown(f'<span class="rr-pill {rf_pill_cls}">{sel_refund["status"]}</span>', unsafe_allow_html=True)
            st.markdown("")

            d1, d2 = st.columns(2)
            with d1:
                amt_str = f"${sel_refund['amount']:,.2f}" if sel_refund["amount"] is not None else "—"
                st.markdown(f"**Amount:** {amt_str}")
                st.markdown(f"**Whish number:** {sel_refund['whish'] or '—'}")
            with d2:
                st.markdown(f"**Logged by:** {sel_refund['logged_by'] or '—'}")
                st.markdown(f"**Date logged:** {sel_refund['date_logged'] or '—'}")

            new_status = st.selectbox(
                "Status", REFUND_STATUSES,
                index=REFUND_STATUSES.index(sel_refund["status"]),
                key=f"status_select_{sel_refund['row']}",
            )
            if st.button(
                "Update Status", type="primary", use_container_width=True,
                disabled=(new_status == sel_refund["status"]),
            ):
                update_refund_status(sel_refund["row"], new_status)
                st.success(f"Marked {sel_refund['order']} as {new_status}.")
                st.rerun()

            if st.session_state.role == "admin":
                confirm_key = f"confirm_del_refund_{sel_refund['row']}"
                if not st.session_state.get(confirm_key):
                    if st.button("Delete this refund", icon=":material/delete:", use_container_width=True):
                        st.session_state[confirm_key] = True
                        st.rerun()
                else:
                    st.warning(
                        f"Permanently delete the refund for {sel_refund['customer']} "
                        f"({sel_refund['order']})? This can't be undone."
                    )
                    cc1, cc2 = st.columns(2)
                    if cc1.button("Yes, delete", type="primary", use_container_width=True):
                        delete_refund(sel_refund["row"])
                        st.session_state.pop(confirm_key, None)
                        st.success("Refund deleted.")
                        st.rerun()
                    if cc2.button("Cancel", use_container_width=True):
                        st.session_state.pop(confirm_key, None)
                        st.rerun()

# ─────────────────────────────────────────────────────────────────────────────
# PAGE: MARK PAID
# ─────────────────────────────────────────────────────────────────────────────

elif page == "✅ Mark Paid":
    st.subheader("Mark Paid")
    st.caption(
        "Upload Roadrunner's all-orders export. Orders it shows as delivered get "
        "marked as paid on Shopify (COD orders sit as Payment pending until then)."
    )

    last_run = None
    try:
        last_run = load_last_mark_paid_run()
    except Exception:
        pass  # the log is a convenience — never block the page on it
    if last_run:
        covered = f"deliveries {last_run['from']} to {last_run['to']}" if last_run["from"] else "no delivery dates"
        incomplete = last_run["status"] in ("In progress", "Interrupted")
        st.info(
            f"**Last run:** {last_run['run_at']} by {last_run['user']} — {covered}, "
            f"{last_run['marked'] or 0} marked paid"
            + (" (this run was interrupted — upload the file again to finish it)." if incomplete else "."),
            icon=":material/history:",
        )

    try:
        mp_last_done = datetime.strptime(last_run["run_at"][:10], "%Y-%m-%d").date() if last_run else None
    except ValueError:
        mp_last_done = None
    rr_date_hint(mp_last_done)
    mp_files = st.file_uploader(
        "Roadrunner all-orders export (.xlsx or .csv). Roadrunner exports at most 500 orders at a time, so "
        "you can choose several files and they are read together.",
        type=["xlsx", "csv"], key="mp_file", accept_multiple_files=True,
    )
    if not mp_files:
        for k in ("mp_check", "mp_results", "mp_out"):
            st.session_state.pop(k, None)
        st.stop()
    rr_file_check(mp_files, mp_last_done)

    sig = "|".join(sorted(f"{f.name}:{f.size}" for f in mp_files))
    records, seen_ids, dupes = [], set(), 0
    for f in mp_files:
        try:
            file_records = parse_roadrunner_all_orders(f)
        except Exception as e:
            st.error(f"Couldn't read {f.name}: {e}")
            st.stop()
        for r in file_records:
            if r["order_id"] in seen_ids:
                dupes += 1      # the same order in two files (they overlap) — count it once
                continue
            seen_ids.add(r["order_id"])
            records.append(r)
    if dupes:
        st.caption(f"{dupes} order(s) appear in more than one file — each is counted once.")
    if not records:
        st.warning("No orders found in " + ("that file." if len(mp_files) == 1 else "those files."))
        st.stop()
    if st.session_state.get("mp_sig") != sig:
        st.session_state.mp_sig = sig
        for k in ("mp_check", "mp_results", "mp_out"):
            st.session_state.pop(k, None)

    eligible = [r for r in records if r["delivered"]]
    not_delivered = len(records) - len(eligible)

    mp_from, mp_to = rr_date_range(eligible)
    if mp_from:
        st.markdown(f"**This file:** deliveries from **{mp_from:%b %d}** to **{mp_to:%b %d, %Y}**")
        if last_run and last_run["to"] and mp_from.isoformat() <= last_run["to"]:
            st.caption(
                f"This overlaps the last run (up to {last_run['to']}). That's safe — orders already "
                "paid on Shopify are skipped."
            )

    s1, s2 = st.columns(2)
    s1.markdown(f'<div class="stat"><p class="num" style="color:#227A55">{len(eligible)}</p><p class="lbl">Delivered</p></div>', unsafe_allow_html=True)
    s2.markdown(f'<div class="stat"><p class="num" style="color:#966600">{not_delivered}</p><p class="lbl">Not delivered (skipped)</p></div>', unsafe_allow_html=True)

    with st.expander("How Roadrunner statuses were read", icon=":material/rule:"):
        counts = {}
        for r in records:
            counts[r["status"] or "(blank)"] = counts.get(r["status"] or "(blank)", 0) + 1
        st.dataframe(
            pd.DataFrame(
                [{"Roadrunner status": k, "Orders": v,
                  "Counted as": "Delivered" if rr_is_delivered(k) else "Skipped"}
                 for k, v in sorted(counts.items(), key=lambda kv: -kv[1])]
            ),
            hide_index=True, use_container_width=True,
        )

    if not_delivered:
        with st.expander(f"Skipped — not delivered ({not_delivered})", icon=":material/block:"):
            def _rr_skip_reason(r):
                squashed = re.sub(r"[^a-z]", "", r["status"].lower())
                if not squashed:
                    return "No status in the export"
                if squashed.startswith("unpaid"):
                    return f"Marked unpaid by Roadrunner ({r['status']})"
                return f"Not delivered — Roadrunner status is {r['status']}"
            st.dataframe(
                pd.DataFrame([{
                    "Reference": r["reference_id"], "Customer": r["customer"],
                    "Roadrunner total": r["total_usd"], "Reason": _rr_skip_reason(r),
                } for r in records if not r["delivered"]]),
                hide_index=True, use_container_width=True,
                column_config={"Roadrunner total": st.column_config.NumberColumn(format="$%.2f")},
            )

    if not eligible:
        st.info("None of these orders are delivered, so there's nothing to mark on Shopify.")
        st.stop()

    st.markdown("")
    if st.button("Check these orders on Shopify", type="primary", icon=":material/search:"):
        rows, seen = [], set()
        bar = st.progress(0.0, text="Checking Shopify…")
        counters = sorted({c for c in (rr_counter(r["reference_id"]) for r in eligible) if c})
        found, found_err = {}, None
        if counters:
            try:
                found = _resilient_shopify_call(shopify_orders_by_counter)(counters, with_payments=True)
            except Exception as e:
                found_err = str(e)
        for i, r in enumerate(eligible):
            counter = rr_counter(r["reference_id"])
            row = {"reference": r["reference_id"], "customer": r["customer"], "rr_total": r["total_usd"],
                   "name": "", "gid": "", "shop_total": None, "shop_owed": None, "shop_status": "", "verdict": "",
                   "ready": False, "action": "", "captures": [], "mark_after": True}
            if counter is None:
                row["verdict"] = f"Reference isn't an order number like MHM9050 ({r['reference_id'] or 'blank'})"
            elif counter in seen:
                row["name"] = r["reference_id"]
                row["verdict"] = "Duplicate row in the file (already handled above)"
            elif found_err:
                row["verdict"] = f"Lookup failed: {found_err}"
            else:
                seen.add(counter)
                o = found.get(counter)
                if o is None:
                    row["name"] = r["reference_id"]
                    row["verdict"] = "Not found on Shopify"
                else:
                    row["name"] = "#" + o["name"].lstrip("#")
                    row["gid"] = o["admin_graphql_api_id"]
                    row["shop_total"] = _parse_amount(o["total_price"])
                    row["shop_owed"] = o["owed"]
                    row["shop_status"] = (o.get("financial_status") or "").replace("_", " ").title()
                    status, owed = o["financial_status"], o["owed"]
                    # What the driver should have collected is the balance still owed — less than the total
                    # when part was paid already (store credit, a deposit).
                    matches = row["rr_total"] is not None and owed is not None and abs(row["rr_total"] - owed) <= 0.01
                    if o.get("cancelled_at"):
                        row["verdict"] = "Cancelled on Shopify"
                    elif status == "paid":
                        row["verdict"] = "Already paid"
                    elif status in ("pending", "partially_paid"):
                        if matches:
                            row["verdict"], row["action"], row["ready"] = "Ready", "Mark paid", True
                        else:
                            row["verdict"] = "Amount differs from the balance owed — review manually"
                    elif status == "authorized":
                        # Store credit sits as an authorization until it's captured; the cash part is a separate
                        # pending payment. Only that exact picture is handled — a card or other gateway
                        # authorization is real money, so it stays manual.
                        if o["other_auths"] or not o["store_auths"]:
                            row["verdict"] = "Review manually (Authorized — not store credit)"
                        elif not matches:
                            row["verdict"] = "Amount differs from the balance owed — review manually"
                        else:
                            credit = sum(_parse_amount(a["amount"]) or 0 for a in o["store_auths"])
                            row["captures"], row["mark_after"] = o["store_auths"], owed > 0.005
                            row["verdict"], row["ready"] = "Ready", True
                            row["action"] = f"Capture store credit ${credit:,.2f}" + (", then mark paid" if row["mark_after"] else "")
                    else:
                        row["verdict"] = f"Review manually ({row['shop_status']})"
            rows.append(row)
            bar.progress((i + 1) / len(eligible), text=f"Checking Shopify… {i + 1}/{len(eligible)}")
        bar.empty()
        st.session_state.mp_check = rows
        st.session_state.pop("mp_results", None)
        st.session_state.pop("mp_out", None)

    results = st.session_state.get("mp_results")
    check = st.session_state.get("mp_check")

    if results is not None:
        ok = [r for r in results if r["ok"]]
        bad = [r for r in results if not r["ok"]]
        if st.session_state.pop("mp_log_error", None):
            st.warning("Orders were marked, but the run couldn't be saved to the Mark Paid Log sheet.")
        if ok:
            st.success(f"Marked {len(ok)} order(s) as paid on Shopify.")
        if bad:
            st.error(f"{len(bad)} order(s) failed — nothing was changed for these:")
        st.dataframe(
            pd.DataFrame([{"Order": r["name"], "Customer": r["customer"], "Result": "Marked paid" if r["ok"] else r["error"]} for r in results]),
            hide_index=True, use_container_width=True,
        )
    elif check is not None:
        ready = [r for r in check if r["ready"]]
        skipped = [r for r in check if not r["ready"]]
        _cfg = {
            "Roadrunner total": st.column_config.NumberColumn(format="$%.2f"),
            "Shopify total": st.column_config.NumberColumn(format="$%.2f"),
            "Balance owed": st.column_config.NumberColumn(format="$%.2f"),
        }
        st.markdown(f"**{len(ready)}** ready to mark paid · **{len(skipped)}** skipped")
        if ready:
            st.dataframe(
                pd.DataFrame([{
                    "Order": r["name"], "Customer": r["customer"],
                    "Roadrunner total": r["rr_total"], "Shopify total": r["shop_total"],
                    "Balance owed": r["shop_owed"], "What happens": r["action"],
                } for r in ready]),
                hide_index=True, use_container_width=True, column_config=_cfg,
            )
        if skipped:
            st.markdown("**Skipped — will not be changed**")
            st.dataframe(
                pd.DataFrame([{
                    "Order": r["name"] or r["reference"] or "—", "Customer": r["customer"],
                    "Roadrunner total": r["rr_total"], "Shopify total": r["shop_total"],
                    "Balance owed": r["shop_owed"],
                    "Shopify payment": r["shop_status"] or "—", "Reason": r["verdict"],
                } for r in skipped]),
                hide_index=True, use_container_width=True, column_config=_cfg,
            )
        if ready:
            # Orders marked by an earlier run in this session that got interrupted
            # (a click while it was running) — never mark those a second time.
            out = st.session_state.setdefault("mp_out", [])
            done = {o["name"] for o in out}
            todo = [r for r in ready if r["name"] not in done]
            if done and not todo:
                st.session_state.mp_results = out
                st.session_state.pop("mp_check", None)
                st.session_state.pop("mp_out", None)
                st.rerun()
            if done:
                st.info(
                    f"{len(done)} order(s) were already handled by a run that was interrupted. "
                    f"Continuing with the remaining {len(todo)}.",
                    icon=":material/info:",
                )
            n_capture = sum(1 for r in todo if r.get("captures"))
            confirm = st.checkbox(
                f"I confirm I want to mark {len(todo)} order(s) as paid on Shopify"
                + (f", capturing store credit on {n_capture} of them" if n_capture else "")
            )
            if st.button("Mark as Paid on Shopify", type="primary", disabled=not confirm, icon=":material/check_circle:"):
                skipped_n = len(check) - len(ready)
                log_row = None
                try:
                    log_row = start_mark_paid_run(st.session_state.username, mp_from, mp_to, skipped_n)
                except Exception as e:
                    st.session_state.mp_log_error = str(e)

                def _log_progress(status):
                    if log_row is None:
                        return
                    try:
                        seg = out[len(done):]
                        update_mark_paid_run(
                            log_row, sum(1 for o in seg if o["ok"]), sum(1 for o in seg if not o["ok"]),
                            skipped_n, status,
                        )
                    except Exception as e:
                        st.session_state.mp_log_error = str(e)

                bar = st.progress(0.0, text="Marking paid…")
                finished = False
                try:
                    for i, r in enumerate(todo):
                        try:
                            captured = False
                            for auth in r.get("captures") or []:
                                shopify_capture_authorization(r["gid"], auth)
                                captured = True
                            if r.get("mark_after", True):
                                try:
                                    shopify_mark_order_paid(r["gid"])
                                except Exception as e:
                                    if captured:
                                        raise Exception(
                                            f"Store credit was captured, but marking the rest as paid failed ({e}). "
                                            "Run the check again or finish it in Shopify."
                                        )
                                    raise
                            out.append({"name": r["name"], "customer": r["customer"], "ok": True, "error": ""})
                        except Exception as e:
                            out.append({"name": r["name"], "customer": r["customer"], "ok": False, "error": str(e)})
                        if (i + 1) % 5 == 0:
                            _log_progress("In progress")
                        bar.progress((i + 1) / len(todo), text=f"Marking paid… {i + 1}/{len(todo)}")
                        time.sleep(0.3)
                    finished = True
                finally:
                    # Also runs when Streamlit interrupts the script mid-loop.
                    _log_progress("Done" if finished else "Interrupted")
                bar.empty()
                st.session_state.mp_results = out
                st.session_state.pop("mp_check", None)
                st.session_state.pop("mp_out", None)
                st.rerun()
        else:
            st.info("Nothing here is ready to mark — see the reasons in the Skipped list above.")

# ─────────────────────────────────────────────────────────────────────────────
# PAGE: INFLUENCER SCRIPTS
# ─────────────────────────────────────────────────────────────────────────────

elif page == "🎬 Influencer Scripts":
    st.subheader("Influencer Scripts")
    st.caption(
        "Add your influencers, write a script, assign it to one or more influencers, then download "
        "each one's PDF to send. Press Sent in Tracking once it has gone out."
    )

    def _toast(text, icon=":material/check_circle:"):
        # Queued rather than shown, because a callback can't display elements during a fragment rerun.
        st.session_state["inf_toast"] = (text, icon)

    def _flush_toast():
        if "inf_toast" in st.session_state:
            text, icon = st.session_state.pop("inf_toast")
            st.toast(text, icon=icon)

    if "inf_msg" in st.session_state:
        _kind, _text = st.session_state.pop("inf_msg")
        getattr(st, _kind)(_text)
    _flush_toast()

    try:
        with st.spinner("Loading…"):
            library_all = load_inf_library()
            people = load_inf_people()
            assigns = load_inf_assignments()
            inv_products = sorted({v["product"] for v in load_inventory().values()})
    except gspread.exceptions.APIError as e:
        if getattr(e.response, "status_code", None) == 403:
            st.error(
                "Google refused to create the tabs this page stores its data in. Add these tabs to the "
                "Influencer Scripts spreadsheet, each with its header in row 1, then reload:\n\n"
                f"**{INF_PEOPLE_TAB}**: " + ", ".join(INF_PEOPLE_HEADERS) + "\n\n"
                f"**{INF_LIBRARY_TAB}**: " + ", ".join(INF_LIBRARY_HEADERS) + "\n\n"
                f"**{INF_ASSIGN_TAB}**: " + ", ".join(INF_ASSIGN_HEADERS)
            )
        else:
            st.error(f"Could not load influencer data: {e}")
        st.stop()
    except Exception as e:
        st.error(f"Could not load influencer data: {e}")
        st.stop()

    me = st.session_state.get("username", "")
    is_admin = st.session_state.role == "admin"
    product_options = [""] + inv_products
    pill_class = {"Assigned": "rr-pill-gray", "Sent": "rr-pill-blue", "Done": "rr-pill-amber", "Posted": "rr-pill-green"}

    library = [s for s in library_all if s["format"] != OWN_SCRIPT_FORMAT]   # own-script placeholders aren't scripts
    lib_by_num = {s["number"]: s for s in library_all}
    avatar_opts = sorted({s["avatar"] for s in library if s["avatar"]}, key=str.lower)
    angle_opts = sorted({s["angle"] for s in library if s["angle"]}, key=str.lower)
    # One record per assignment: the assignment's own fields over the script's.
    records = [{**lib_by_num[a["number"]], **a} for a in assigns if a["number"] in lib_by_num]
    recs_by_num, recs_by_person = {}, {}
    for r in records:
        recs_by_num.setdefault(r["number"], []).append(r)
        recs_by_person.setdefault(r["influencer"].lower(), []).append(r)
    people_names = sorted((p["name"] for p in people), key=str.lower)

    def _fmt_product(p):
        return p or "— none / general —"

    def _pdf_button(rec, key, label="PDF", primary=False):
        # Built only when clicked, so a long list doesn't render a PDF per row.
        st.download_button(
            label, data=lambda rec=rec: build_influencer_script_pdf(rec),
            file_name=influencer_script_filename(rec), mime="application/pdf",
            icon=":material/picture_as_pdf:", key=key, type="primary" if primary else "secondary",
            on_click="ignore",
        )

    def _vid(r):
        return r.get("video") or str(r["number"])

    def _sname(s):
        return s["title"] or s["product"] or "General"

    def _what(r):
        title = r["title"] if r["title"] and r["title"] != r["product"] else ""
        return " · ".join(x for x in (title, r["product"] or "General", r["campaign"]) if x)

    # ── actions (callbacks run before the page redraws, so they read fresh state) ──
    def _create_script():
        ss = st.session_state
        body = (ss.get("inf_s_body") or "").strip()
        if not body:
            ss["inf_msg"] = ("warning", "Write the script first.")
            return
        title = (ss.get("inf_s_title") or "").strip()
        prod = PRODUCT_SEP.join(ss.get("inf_s_product") or [])
        fmt = (ss.get("inf_s_format") or "").strip()
        avatar = (ss.get("inf_s_avatar") or "").strip()
        angle = (ss.get("inf_s_angle") or "").strip()
        camp = (ss.get("inf_s_camp") or "").strip()
        names = list(ss.get("inf_s_assign") or [])
        sig = (title.lower(), prod, fmt, avatar, angle, body, tuple(names))
        last = ss.get("inf_last_sig")
        if last and last[0] == sig and time.time() - last[1] < 20:
            return  # the same script submitted moments ago — a double click
        rec = add_inf_script(title, prod, fmt, body, me, avatar, angle)
        added = assign_inf_script(rec["number"], names, camp, me) if names else []
        ss["inf_last_sig"] = (sig, time.time())
        ss["inf_msg"] = ("success", f"Script #{rec['number']} created"
                         + (f" and assigned to {', '.join(added)}" if added else "") + ".")
        for k in ("inf_s_title", "inf_s_format", "inf_s_body", "inf_s_camp"):
            ss[k] = ""
        ss["inf_s_product"] = []
        ss["inf_s_avatar"] = ""
        ss["inf_s_angle"] = ""
        ss["inf_s_assign"] = []

    def _add_person():
        ss = st.session_state
        name = " ".join((ss.get("inf_p_name") or "").split())
        if not name:
            ss["inf_msg"] = ("warning", "Enter the influencer's name.")
            return
        if not add_inf_person(name, (ss.get("inf_p_handle") or "").strip(),
                              (ss.get("inf_p_contact") or "").strip(), (ss.get("inf_p_notes") or "").strip()):
            ss["inf_msg"] = ("warning", f"{name} is already in your list.")
            return
        for k in ("inf_p_name", "inf_p_handle", "inf_p_contact", "inf_p_notes"):
            ss[k] = ""
        ss["inf_open_person"] = name
        ss["inf_msg"] = ("success", f"{name} added.")

    def _rate(name, key):
        v = st.session_state.get(key)
        set_inf_rating(name, (v + 1) if v is not None else 0)

    def _assign_script(number):
        ss = st.session_state
        names = list(ss.get(f"inf_asg_{number}") or [])
        if not names:
            _toast("Pick at least one influencer to assign.", icon=":material/warning:")
            return
        added = assign_inf_script(number, names, (ss.get(f"inf_asgc_{number}") or "").strip(), me)
        for k in (f"inf_asg_{number}", f"inf_asgc_{number}"):
            ss.pop(k, None)
        ss["inf_open_card"] = number
        _toast(f"Script #{number} assigned to {', '.join(added)}." if added else "They already have that script.",
                 icon=":material/check_circle:")

    def _assign_bulk(numbers):
        ss = st.session_state
        names = list(ss.get("inf_bulk_who") or [])
        if not names:
            _toast("Pick at least one influencer.", icon=":material/warning:")
            return
        camp = (ss.get("inf_bulk_camp") or "").strip()
        new = sum(len(assign_inf_script(n, names, camp, me)) for n in numbers)
        ss.pop("inf_bulk_who", None)
        ss.pop("inf_bulk_camp", None)
        _toast(f"Assigned {len(numbers)} script{'s' if len(numbers) != 1 else ''} to {', '.join(names)}"
               + (f" ({new} new)." if new != len(numbers) * len(names) else "."), icon=":material/check_circle:")

    def _assign_to_person(name, prow):
        ss = st.session_state
        ss["inf_open_person"] = name
        number = ss.get(f"inf_pa_pick_{prow}")
        if number is None:
            ss["inf_msg"] = ("warning", "Choose a script to assign.")
            return
        added = assign_inf_script(number, [name], (ss.get(f"inf_pa_camp_{prow}") or "").strip(), me)
        ss.pop(f"inf_pa_pick_{prow}", None)
        ss.pop(f"inf_pa_camp_{prow}", None)
        ss["inf_msg"] = ("success", f"Script #{number} assigned to {name}.") if added else \
                        ("info", f"{name} already has script #{number}.")

    def _add_own_video(name, prow):
        ss = st.session_state
        ss["inf_open_person"] = name
        vid = add_inf_own_video(name, list(ss.get(f"inf_ov_prod_{prow}") or []),
                                (ss.get(f"inf_ov_camp_{prow}") or "").strip(), me)
        ss.pop(f"inf_ov_prod_{prow}", None)
        ss.pop(f"inf_ov_camp_{prow}", None)
        ss["inf_msg"] = ("success", f"Own-script video {vid} added for {name}.") if vid else \
                        ("warning", "Couldn't add that video.")

    def _start_edit(s):
        ss = st.session_state
        n = s["number"]
        ss[f"inf_edit_{n}"] = True
        ss["inf_open_card"] = n
        ss[f"inf_e_title_{n}"] = s["title"]
        ss[f"inf_e_product_{n}"] = s["products"]
        ss[f"inf_e_format_{n}"] = s["format"]
        ss[f"inf_e_body_{n}"] = s["script"]

    def _save_meta(n):
        ss = st.session_state
        set_inf_script_meta(n, (ss.get(f"inf_m_avatar_{n}") or "").strip(), (ss.get(f"inf_m_angle_{n}") or "").strip())
        ss["inf_open_card"] = n
        _toast(f"Script #{n}: avatar and angle saved.", icon=":material/check_circle:")

    def _cancel_edit(n):
        st.session_state.pop(f"inf_edit_{n}", None)

    def _save_edit(n):
        ss = st.session_state
        body = (ss.get(f"inf_e_body_{n}") or "").strip()
        if not body:
            _toast("The script can't be empty.", icon=":material/warning:")
            return
        update_inf_script(n, (ss.get(f"inf_e_title_{n}") or "").strip(), PRODUCT_SEP.join(ss.get(f"inf_e_product_{n}") or []),
                          (ss.get(f"inf_e_format_{n}") or "").strip(), body)
        ss.pop(f"inf_edit_{n}", None)
        ss["inf_open_card"] = n
        _toast(f"Script #{n} saved.", icon=":material/check_circle:")

    def _set_status(number, name, status):
        if set_inf_status(number, name, status):
            if _is_own(lib_by_num.get(number, {})):
                what = {"Done": "marked as filmed.", "Posted": "marked as posted.",
                        "Assigned": "set back to not filmed."}.get(status, "updated.")
            else:
                what = {"Sent": "marked as sent.", "Done": "marked as done.", "Posted": "marked as posted.",
                        "Assigned": "set back to not sent."}[status]
            _toast(f"Script #{number} for {name}: " + what)

    _STATUS_LABELS = {"Assigned": "Not sent", "Sent": "Sent", "Done": "Done", "Posted": "Posted"}
    # An influencer with her own script has nothing to be sent, so her video goes To film → Done → Posted.
    _OWN_STATUS_LABELS = {"Assigned": "To film", "Sent": "To film", "Done": "Done", "Posted": "Posted"}
    _STATUS_FROM_LABEL = {**{v: k for k, v in _STATUS_LABELS.items()}, "To film": "Assigned"}

    def _is_own(r):
        return r.get("format") == OWN_SCRIPT_FORMAT

    def _remember_person(name):
        # Keeps that influencer's card open when the page redraws after a click.
        st.session_state["inf_open_person"] = name

    def _toggle_product(name, product, key):
        _remember_person(name)
        sent = bool(st.session_state.get(key))
        if set_inf_product_sent(name, product, sent):
            _toast(f"{product} for {name}: " + ("marked as sent." if sent else "set back to not sent."))

    def _status_changed(number, name, key):
        _remember_person(name)
        _set_status(number, name, _STATUS_FROM_LABEL[st.session_state[key]])

    def _product_toggles(name, status, k):
        """One on/off switch per product she has a script for: has it been sent to her?"""
        if not status:
            st.caption("No products yet — they show up once a script with a product is assigned.")
            return
        for prod in sorted(status, key=str.lower):
            when = status[prod]
            key = f"{k}_{_pkey(prod)}_{int(bool(when))}"   # the state is in the key, so the switch always matches the sheet
            st.toggle(f"{prod} — sent {when[:10]}" if when else f"{prod} — not sent yet", value=bool(when), key=key,
                      on_change=_toggle_product, args=(name, prod, key))

    def _script_rows(rows, k, can_remove=False):
        """A script per line: its number, what it is, where it's at (Not sent / Sent / Done / Posted), and the PDF."""
        for r in rows:
            c = st.columns([0.9, 3.0, 3.6, 0.9, 0.5] if can_remove else [0.9, 3.0, 3.6, 0.9], vertical_alignment="center")
            c[0].markdown(f"**{_vid(r)}**")
            c[1].write(_what(r))
            when = {"Posted": r["posted_at"], "Done": r["done_at"], "Sent": r["sent_at"]}.get(r["status"], "")
            if when:
                c[1].caption(f"{r['status']} {when[:10]}")
            key = f"{k}_s{r['row']}_{r['status']}"
            own = _is_own(r)
            labels = _OWN_STATUS_LABELS if own else _STATUS_LABELS
            c[2].segmented_control("Status", list(dict.fromkeys(labels.values())), default=labels[r["status"]],
                                   required=True, key=key, label_visibility="collapsed",
                                   on_change=_status_changed, args=(r["number"], r["influencer"], key))
            with c[3]:
                if own:
                    st.caption("Own script")
                else:
                    _pdf_button(r, key=f"{k}_pdf{r['row']}")
            if can_remove:
                c[4].button("", icon=":material/close:", key=f"{k}_un{r['row']}", help="Take this script off her list",
                            on_click=_unassign, args=(r["number"], r["influencer"]))

    def _unassign(number, name):
        _remember_person(name)
        if _is_own(lib_by_num.get(number, {})):
            delete_inf_script(number)       # an own-script video is its own placeholder entry: remove both
        else:
            delete_inf_assignment(number, name)
        st.session_state["inf_open_card"] = number
        _toast(f"Script #{number} unassigned from {name}.", icon=":material/check_circle:")

    def _ask_delete(key):
        st.session_state[key] = True

    def _cancel_delete(key):
        st.session_state.pop(key, None)

    def _confirm_delete(key, what, do):
        do()
        st.session_state.pop(key, None)
        st.session_state["inf_msg"] = ("success", f"Deleted {what}.")

    def _delete_button(key, label, what, do):
        """Two-step delete: the button asks, then Yes/Cancel. All callbacks, so each click is one clean rerun."""
        if not st.session_state.get(key):
            st.button(label, icon=":material/delete:", key=f"{key}_ask", on_click=_ask_delete, args=(key,))
            return
        st.warning(f"Permanently delete {what}? This can't be undone.")
        d1, d2 = st.columns(2)
        d1.button("Yes, delete", type="primary", use_container_width=True, key=f"{key}_y",
                  on_click=_confirm_delete, args=(key, what, do))
        d2.button("Cancel", use_container_width=True, key=f"{key}_n", on_click=_cancel_delete, args=(key,))

    def _script_card(n):
        """One script's card."""
        s = next((x for x in load_inf_library() if x["number"] == n), None)
        if s is None:
            return
        members = [{**s, **a} for a in load_inf_assignments() if a["number"] == n]
        names = sorted((p["name"] for p in load_inf_people()), key=str.lower)
        who = ", ".join(r["influencer"] for r in members) or "not assigned yet"
        # A fixed key keeps the card open when its label changes (e.g. after assigning someone).
        with st.expander(f"#{n} · {_sname(s)}  —  {who}", key=f"inf_card_{n}",
                         expanded=st.session_state.get("inf_open_card") == n):
            if st.session_state.get(f"inf_edit_{n}"):
                st.text_input("Title", key=f"inf_e_title_{n}")
                e1, e2 = st.columns(2)
                e1.multiselect("Product(s)", list(dict.fromkeys(inv_products + s["products"])),
                               key=f"inf_e_product_{n}", placeholder="Pick one or more products…")
                e2.text_input("Format", key=f"inf_e_format_{n}")
                st.text_area("Script", height=240, key=f"inf_e_body_{n}")
                e3, e4, _sp = st.columns([1, 1, 3])
                e3.button("Save", type="primary", icon=":material/check:", key=f"inf_e_save_{n}",
                          on_click=_save_edit, args=(n,), use_container_width=True)
                e4.button("Cancel", key=f"inf_e_cancel_{n}", on_click=_cancel_edit, args=(n,),
                          use_container_width=True)
            else:
                meta = " · ".join(x for x in (s["product"], s["format"]) if x)
                if meta:
                    st.caption(meta)
                st.code(s["script"], language=None, wrap_lines=True)
                st.button("Edit script", icon=":material/edit:", key=f"inf_e_start_{n}",
                          on_click=_start_edit, args=(s,))

            st.session_state.setdefault(f"inf_m_avatar_{n}", s["avatar"])
            st.session_state.setdefault(f"inf_m_angle_{n}", s["angle"])
            m1, m2 = st.columns(2)
            m1.text_input("Avatar", key=f"inf_m_avatar_{n}", placeholder="e.g. Busy mom",
                          help="Who the script is aimed at. Saves when you press Enter or click away.",
                          on_change=_save_meta, args=(n,))
            m2.text_input("Angle", key=f"inf_m_angle_{n}", placeholder="e.g. Posture fix",
                          help="The hook or approach. Saves when you press Enter or click away.",
                          on_change=_save_meta, args=(n,))

            st.caption("ASSIGNED TO")
            if not members:
                st.write("Nobody yet.")
            for r in members:
                c = st.columns([2.2, 2, 1.1, 1.3, 0.7], vertical_alignment="center")
                c[0].write(r["influencer"])
                c[1].write(" · ".join(x for x in (_vid(r), r["campaign"]) if x))
                c[2].markdown(f'<span class="rr-pill {pill_class[r["status"]]}">{r["status"]}</span>', unsafe_allow_html=True)
                with c[3]:
                    _pdf_button(r, key=f"inf_dl_s_{r['row']}")
                if r["status"] == "Assigned" or is_admin:
                    c[4].button("", icon=":material/close:", key=f"inf_un_s_{r['row']}", help="Unassign",
                                on_click=_unassign, args=(n, r["influencer"]))

            free = [p for p in names if p.lower() not in {r["influencer"].lower() for r in members}]
            st.caption("ASSIGN TO")
            if not names:
                st.caption("Add an influencer in the Influencers tab first, then assign them here.")
            elif not free:
                st.caption("Every influencer already has this script.")
            else:
                # A form: picking names doesn't rerun anything; Assign submits the whole row at once.
                with st.form(f"inf_asgf_{n}", border=False):
                    a1, a2, a3 = st.columns([3, 2, 1.2], vertical_alignment="bottom")
                    a1.multiselect("Assign to", free, key=f"inf_asg_{n}", placeholder="Pick influencers…",
                                   label_visibility="collapsed")
                    a2.text_input("Campaign (optional)", key=f"inf_asgc_{n}", placeholder="Campaign (optional)",
                                  label_visibility="collapsed")
                    a3.form_submit_button("Assign", type="primary", icon=":material/person_add:",
                                          on_click=_assign_script, args=(n,), use_container_width=True)
            if is_admin:
                _delete_button(f"inf_del_s_{n}", "Delete script", f"script #{n} and its assignments",
                               lambda n=n: delete_inf_script(n))

    # A saved selector instead of st.tabs: st.tabs forgets which tab is open whenever the page
    # redraws, which kept bouncing you back to the first tab.
    _views = {"Scripts": ":material/description: Scripts", "Influencers": ":material/groups: Influencers",
              "Tracking": ":material/fact_check: Tracking"}
    view = st.segmented_control("View", list(_views), default="Scripts", required=True, key="inf_view",
                                format_func=_views.get, label_visibility="collapsed")

    # ── Scripts: create, then assign ─────────────────────────────────────────
    if view == "Scripts":
        ss = st.session_state
        for _k in ("inf_s_title", "inf_s_format", "inf_s_body", "inf_s_camp", "inf_s_avatar", "inf_s_angle"):
            ss.setdefault(_k, "")
        ss.setdefault("inf_s_product", [])
        if not isinstance(ss["inf_s_product"], list):
            ss["inf_s_product"] = []
        ss.setdefault("inf_s_assign", [])

        with st.expander(":material/add_circle: Create a new script", expanded=not library):
            with st.form("inf_script_form"):
                st.caption(f"This will be script **#{next_inf_number(library_all)}**.")
                st.text_input("Title", placeholder="e.g. Cross-Back Posture Bra — hook v1", key="inf_s_title")
                c1, c2 = st.columns(2)
                c1.multiselect("Product(s)", inv_products, key="inf_s_product", placeholder="Pick one or more products…",
                               help="Pick every product this script needs. You track each one separately per influencer.")
                c2.text_input(
                    "Format", placeholder="Vertical video / UGC", key="inf_s_format",
                    help="Shown in the PDF. Left blank, it's filled in from the product.",
                )
                c5, c6 = st.columns(2)
                c5.text_input("Avatar", placeholder="e.g. Busy mom", key="inf_s_avatar",
                              help="Who the script is aimed at.")
                c6.text_input("Angle", placeholder="e.g. Posture fix", key="inf_s_angle",
                              help="The hook or approach.")
                st.text_area(
                    "Script", height=240, key="inf_s_body",
                    help="One line each. A [bracketed] or ALL-CAPS line is a shot direction; every other line is spoken "
                         "and gets quote marks in the PDF.",
                )
                c3, c4 = st.columns([3, 2])
                c3.multiselect(
                    "Assign to (optional)", people_names, key="inf_s_assign",
                    placeholder="Pick influencers…" if people_names else "Add influencers in the Influencers tab first",
                )
                c4.text_input("Campaign (optional)", placeholder="e.g. Winter launch", key="inf_s_camp")
                st.form_submit_button("Create script", type="primary", use_container_width=True, on_click=_create_script)

        if not library:
            st.info("No scripts yet — create your first one above.")
        else:
            sf1, sf2, sf3, sf4 = st.columns(4)
            n_by_prod = {}
            for x in library:
                for pr in x["products"] or [""]:
                    n_by_prod[pr] = n_by_prod.get(pr, 0) + 1
            all_products = sorted({p for p in inv_products if p} | {p for p in n_by_prod if p}, key=str.lower)
            prod_q = sf1.selectbox("Product", all_products, index=None, key="inf_s_prod_f",
                                   placeholder="All products — type to search",
                                   format_func=lambda p: f"{p}  ({n_by_prod.get(p, 0)})")
            who_q = sf2.selectbox("Influencer", sorted({r["influencer"] for r in records}, key=str.lower),
                                  index=None, key="inf_s_who_f", placeholder="All influencers")
            avatar_q = sf3.selectbox("Avatar", avatar_opts, index=None, key="inf_s_avatar_f", placeholder="All avatars")
            angle_q = sf4.selectbox("Angle", angle_opts, index=None, key="inf_s_angle_f", placeholder="All angles")
            shown = [
                s for s in reversed(library)
                if (not prod_q or prod_q in s["products"])
                and (not avatar_q or s["avatar"] == avatar_q)
                and (not angle_q or s["angle"] == angle_q)
                and (not who_q or any(r["influencer"] == who_q for r in recs_by_num.get(s["number"], [])))
            ]
            if prod_q and not shown:
                st.info(f"No scripts for {prod_q} yet — create one above.")
            elif (prod_q or who_q or avatar_q or angle_q) and shown and people_names:
                # Found a set of scripts: assign all of them to the people you pick in one go.
                with st.form("inf_bulk_form", border=True):
                    st.caption(f"ASSIGN ALL {len(shown)} SCRIPT{'S' if len(shown) != 1 else ''} SHOWN")
                    g1, g2, g3 = st.columns([3, 2, 1.4], vertical_alignment="bottom")
                    g1.multiselect("Influencers", people_names, key="inf_bulk_who", placeholder="Pick influencers…",
                                   label_visibility="collapsed")
                    g2.text_input("Campaign (optional)", key="inf_bulk_camp", placeholder="Campaign (optional)",
                                  label_visibility="collapsed")
                    g3.form_submit_button(f"Assign all {len(shown)}", type="primary", icon=":material/group_add:",
                                          on_click=_assign_bulk, args=(tuple(x["number"] for x in shown),),
                                          use_container_width=True)
            st.caption(f"{len(shown)} script{'s' if len(shown) != 1 else ''}")
            for s in shown:
                _script_card(s["number"])

    # ── Influencers: add, see who's worked on what ───────────────────────────
    if view == "Influencers":
        ss = st.session_state
        for _k in ("inf_p_name", "inf_p_handle", "inf_p_contact", "inf_p_notes"):
            ss.setdefault(_k, "")

        with st.expander(":material/person_add: Add an influencer", expanded=not people):
            with st.form("inf_person_form"):
                p1, p2 = st.columns(2)
                p1.text_input("Name", placeholder="e.g. Sara Khoury", key="inf_p_name")
                p2.text_input("Platform / handle", placeholder="@sara · Instagram", key="inf_p_handle")
                p3, p4 = st.columns(2)
                p3.text_input("Contact", placeholder="Email or phone", key="inf_p_contact")
                p4.text_input("Notes", key="inf_p_notes")
                st.form_submit_button("Add influencer", type="primary", use_container_width=True, on_click=_add_person)

        if not people:
            st.info("No influencers yet — add your first one above.")
        else:
            pstat_all = inf_product_status(records, load_inf_shipments())
            sort_by = st.segmented_control("Sort", ["Name", "Best rated"], default="Name", required=True,
                                           key="inf_p_sort", label_visibility="collapsed")
            shown_people = sorted(people, key=lambda p: p["name"].lower())
            if sort_by == "Best rated":
                shown_people = sorted(people, key=lambda p: (-p["rating"], p["name"].lower()))
            st.caption("Click a name to see the products sent to her, the scripts she has to do, the ones she's filmed and the ones she's posted.")

            for p in shown_people:
                mine = recs_by_person.get(p["name"].lower(), [])
                todo_p = [r for r in reversed(mine) if r["status"] in ("Assigned", "Sent")]
                done_p = [r for r in reversed(mine) if r["status"] == "Done"]
                posted_p = [r for r in reversed(mine) if r["status"] == "Posted"]
                label = (f"{p['name']}   {'★' * p['rating']}   ·   {len(todo_p)} to do   ·   "
                         f"{len(done_p)} to post   ·   {len(posted_p)} posted")
                with st.expander(label, key=f"inf_pe_{p['row']}",
                                 expanded=st.session_state.get("inf_open_person") == p["name"]):
                    k = f"ip{p['row']}"
                    st.caption(" · ".join(x for x in (p["handle"], p["contact"], p["notes"]) if x) or "No details saved.")
                    rk = f"inf_rate_{p['name'].lower()}"
                    st.session_state.setdefault(rk, p["rating"] - 1 if p["rating"] else None)
                    st.feedback("stars", key=rk, on_change=_rate, args=(p["name"], rk))

                    st.markdown("**Products**")
                    _product_toggles(p["name"], pstat_all.get(p["name"].lower(), {}), k)

                    st.markdown(f"**Scripts to do ({len(todo_p)})**")
                    if todo_p:
                        _script_rows(todo_p, k, can_remove=True)
                    else:
                        st.caption("Nothing waiting.")

                    st.markdown(f"**Done — not posted yet ({len(done_p)})**")
                    if done_p:
                        _script_rows(done_p, k, can_remove=is_admin)
                    else:
                        st.caption("Nothing waiting to be posted.")

                    st.markdown(f"**Posted ({len(posted_p)})**")
                    if posted_p:
                        _script_rows(posted_p, k, can_remove=is_admin)
                    else:
                        st.caption("None posted yet.")

                    held = {r["number"] for r in mine}
                    open_scripts = [s["number"] for s in reversed(library) if s["number"] not in held]
                    if open_scripts:
                        st.markdown("**Give her a script**")
                        b1, b2 = st.columns([4, 1], vertical_alignment="bottom")
                        b1.selectbox("Script", open_scripts, index=None, placeholder="Choose a script…",
                                     key=f"inf_pa_pick_{p['row']}", label_visibility="collapsed",
                                     format_func=lambda n: f"#{n} · {_sname(lib_by_num[n])}"
                                     + (f"  ({lib_by_num[n]['product']})" if lib_by_num[n]["product"] else ""))
                        b2.button("Assign", type="primary", key=f"inf_pa_btn_{p['row']}",
                                  on_click=_assign_to_person, args=(p["name"], p["row"]), use_container_width=True)
                    elif not library:
                        st.caption("Create a script in the Scripts tab to assign it.")
                    st.markdown("**Her own script**")
                    st.caption("For a video she writes herself — nothing to send. It's tracked like the others: "
                               "product sent, filmed, posted.")
                    o1, o2, o3 = st.columns([3, 2, 1.2], vertical_alignment="bottom")
                    o1.multiselect("Products", inv_products, key=f"inf_ov_prod_{p['row']}",
                                   placeholder="Product(s) she's making it for (optional)",
                                   label_visibility="collapsed")
                    o2.text_input("Campaign (optional)", key=f"inf_ov_camp_{p['row']}",
                                  placeholder="Campaign (optional)", label_visibility="collapsed")
                    o3.button("Add video", type="primary", icon=":material/videocam:", key=f"inf_ov_btn_{p['row']}",
                              on_click=_add_own_video, args=(p["name"], p["row"]), use_container_width=True)
                    if is_admin:
                        _delete_button(f"inf_del_p_{p['row']}", "Delete influencer", f"influencer {p['name']}",
                                       lambda name=p["name"]: delete_inf_person(name))

    # ── Tracking: what's been sent ───────────────────────────────────────────
    @st.fragment
    def _tracking():
        """A fragment, so pressing Sent updates this list in place without reloading the page."""
        _flush_toast()
        library_all = load_inf_library()
        library = [s for s in library_all if s["format"] != OWN_SCRIPT_FORMAT]
        lib_by_num = {s["number"]: s for s in library_all}
        records = [{**lib_by_num[a["number"]], **a} for a in load_inf_assignments() if a["number"] in lib_by_num]
        if not records:
            st.info("Nothing here yet — assign a script to an influencer and it'll show up here.")
            return
        f1, f2, f3 = st.columns(3)
        q = f1.selectbox("Influencer", ["All"] + sorted({r["influencer"] for r in records}, key=str.lower),
                         key="inf_t_search")
        video_f = f3.selectbox("Video", sorted({_vid(r) for r in records}), index=None, key="inf_t_video",
                               placeholder="All videos — type an ID like 1001-02")
        script_f = f2.selectbox("Script", [None] + [s["number"] for s in reversed(library)], key="inf_t_script",
                                format_func=lambda n: "All" if n is None else f"#{n} · {_sname(lib_by_num[n])}")

        shown = [r for r in reversed(records)
                 if (script_f is None or r["number"] == script_f) and (q == "All" or r["influencer"] == q)
                 and (not video_f or _vid(r) == video_f)]
        todo = [r for r in shown if r["status"] in ("Assigned", "Sent")]
        done = [r for r in shown if r["status"] == "Done"]
        posted = [r for r in shown if r["status"] == "Posted"]
        _stages = {"In progress": f"To do ({len(todo)})", "Done": f"Done · not posted ({len(done)})",
                   "Posted": f"Posted ({len(posted)})"}
        stage = st.segmented_control("Stage", list(_stages), default="In progress", required=True,
                                     key="inf_t_view", format_func=_stages.get, label_visibility="collapsed")
        pstat = inf_product_status(records, load_inf_shipments())

        rows = {"In progress": todo, "Done": done, "Posted": posted}[stage]
        if not rows:
            st.info({"In progress": "Nothing to do here.", "Done": "Nothing is waiting to be posted.",
                     "Posted": "Nothing is posted yet."}[stage])
        groups = {}
        for r in rows:
            groups.setdefault(r["influencer"], []).append(r)
        for person, prows in sorted(groups.items(), key=lambda kv: kv[0].lower()):
            with st.container(border=True):
                st.markdown(f"**{person}**")
                _product_toggles(person, pstat.get(person.lower(), {}), f"tk{stage[:2]}_{person.lower()}")
                _script_rows(prows, f"tk{stage[:2]}")

    if view == "Tracking":
        _tracking()

# ─────────────────────────────────────────────────────────────────────────────
# PAGE: MANAGE USERS (admin only)
# ─────────────────────────────────────────────────────────────────────────────

elif page == ADMIN_PAGE:
    if st.session_state.role != "admin":
        st.error("Admins only.")
        st.stop()

    st.subheader("Manage Users")
    st.caption("Create accounts and control which pages each person can see. Only admins can reach this page.")

    users = load_users()
    admin_count = sum(1 for u in users.values() if u["role"] == "admin")

    st.markdown("### Existing Users")
    rows = [
        {
            "Username": u["username"],
            "Role": u["role"],
            "Page Access": "All" if u["role"] == "admin" else (", ".join(u["permissions"]) or "None"),
        }
        for u in users.values()
    ]
    st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

    st.divider()
    st.markdown("### Add New User")
    with st.form("add_user_form", clear_on_submit=True):
        new_username = st.text_input("Username")
        new_password = st.text_input("Password", type="password")
        new_role = st.selectbox("Role", ["user", "admin"])
        new_perms = st.multiselect(
            "Page Access", ALL_PAGES,
            help="Ignored for admins — admins always have access to every page.",
        )
        submitted = st.form_submit_button("Create User", type="primary")
        if submitted:
            if not new_username.strip() or not new_password:
                st.error("Username and password are required.")
            elif new_username.strip().lower() in users:
                st.error("That username already exists.")
            else:
                perms = ALL_PAGES if new_role == "admin" else new_perms
                create_user(new_username.strip(), new_password, new_role, perms)
                st.success(f"User '{new_username.strip()}' created.")
                st.rerun()

    st.divider()
    st.markdown("### Edit or Remove a User")
    if not users:
        st.info("No users yet.")
    else:
        usernames = sorted(u["username"] for u in users.values())
        sel = st.selectbox("Select a user", usernames)
        u = users[sel.lower()]
        is_self = sel.lower() == st.session_state.username.lower()
        is_last_admin = u["role"] == "admin" and admin_count <= 1

        with st.form("edit_user_form"):
            role_options = ["user", "admin"]
            edit_role = st.selectbox(
                "Role", role_options, index=role_options.index(u["role"]) if u["role"] in role_options else 0,
                disabled=is_last_admin,
                help="The last remaining admin can't be demoted." if is_last_admin else None,
            )
            edit_perms = st.multiselect(
                "Page Access", ALL_PAGES, default=[p for p in u["permissions"] if p in ALL_PAGES],
                help="Ignored for admins — admins always have access to every page.",
            )
            new_pw = st.text_input("Reset Password (leave blank to keep current)", type="password")
            save = st.form_submit_button("Save Changes", type="primary")
            if save:
                perms = ALL_PAGES if edit_role == "admin" else edit_perms
                update_user(u["row"], role=edit_role, permissions=perms, password=new_pw or None)
                if is_self:
                    st.session_state.role = edit_role
                    st.session_state.pages = effective_pages({"role": edit_role, "permissions": perms})
                st.success(f"Updated '{u['username']}'.")
                st.rerun()

        if is_last_admin:
            st.caption("Can't delete the last remaining admin.")
        elif is_self:
            st.caption("You can't delete your own account while signed in as it.")
        else:
            if st.button(f"Delete '{u['username']}'", icon=":material/delete:", use_container_width=True):
                delete_user(u["row"])
                st.success(f"Deleted '{u['username']}'.")
                st.rerun()

# ─────────────────────────────────────────────────────────────────────────────
# PAGE: SHIPMENT TRACKER
# ─────────────────────────────────────────────────────────────────────────────

elif page == "🚢 Shipment Tracker":
    st.subheader("Shipment Tracker")
    st.caption(
        "Reads live from the shared Shipments Tracker Google Sheet. To edit a "
        "batch, go to Shipment Details."
    )

    if "shipment_edit_message" in st.session_state:
        st.success(st.session_state.pop("shipment_edit_message"), icon=":material/check_circle:")

    if st.button("Refresh", icon=":material/refresh:"):
        load_shipments.clear()
        load_packaging_tables.clear()
        st.rerun()

    try:
        with st.spinner("Loading shipments…"):
            df, date_issues = load_shipments()

        if date_issues:
            st.warning(
                "Some dates in the Sheet couldn't be read and are showing blank below "
                "— fix them at the source:\n\n" + "\n".join(f"- {i}" for i in date_issues),
                icon=":material/event_busy:",
            )

        if df.empty:
            st.info("No shipments found in the Sheet yet.")
        else:
            total_shipments = len(df)
            received = df["Status"].eq("Received").sum()
            cancelled = df["Status"].eq("Cancelled").sum()
            total_spent = df["Price"].fillna(0).sum()

            s1, s2, s3, s4 = st.columns(4)
            s1.markdown(f'<div class="stat"><p class="num">{total_shipments}</p><p class="lbl">Total Shipments</p></div>', unsafe_allow_html=True)
            s2.markdown(f'<div class="stat"><p class="num">{received}</p><p class="lbl">Received</p></div>', unsafe_allow_html=True)
            s3.markdown(f'<div class="stat"><p class="num">{total_shipments - received - cancelled}</p><p class="lbl">In Transit</p></div>', unsafe_allow_html=True)
            s4.markdown(f'<div class="stat"><p class="num">${total_spent:,.0f}</p><p class="lbl">Total Spent</p></div>', unsafe_allow_html=True)
            st.markdown("")

            fc1, fc2, fc3 = st.columns(3)
            brands = ["All"] + sorted(df["Brand"].replace("", pd.NA).dropna().unique().tolist())
            sel_brand = fc1.selectbox("Brand", brands)
            statuses = ["All"] + sorted(df["Status"].unique().tolist())
            sel_status = fc2.selectbox("Status", statuses)
            types = ["All"] + sorted(df["Shipment Type"].replace("", pd.NA).dropna().unique().tolist())
            sel_type = fc3.selectbox("Shipment Type", types)

            fdf = df.copy()
            if sel_brand != "All":
                fdf = fdf[fdf["Brand"] == sel_brand]
            if sel_status != "All":
                fdf = fdf[fdf["Status"] == sel_status]
            if sel_type != "All":
                fdf = fdf[fdf["Shipment Type"] == sel_type]

            render_shipment_table(fdf)
            st.caption(f"{len(fdf)} of {total_shipments} shipment(s) shown")

            st.divider()
            used_df, orders_df = load_packaging_tables()
            with st.expander("Packaging Usage & Stock Orders", icon=":material/inventory_2:"):
                p1, p2 = st.columns(2)
                with p1:
                    st.markdown("**Packaging Used (per batch)**")
                    st.dataframe(used_df, use_container_width=True, hide_index=True)
                with p2:
                    st.markdown("**Packaging Stock (orders)**")
                    st.dataframe(orders_df, use_container_width=True, hide_index=True)

    except Exception as e:
        st.error(f"Could not load shipment data: {e}")

# ─────────────────────────────────────────────────────────────────────────────
# PAGE: SHIPMENT DETAILS
# ─────────────────────────────────────────────────────────────────────────────

elif page == "🧾 Shipment Details":
    st.subheader("Shipment Details")
    st.caption(
        "View and edit a batch's product breakdown and order summary — to "
        "send straight to your supplier. To create a new one, go to Purchase "
        "Orders. Also shows shipments uploaded as an Excel file to the Drive "
        "folder."
    )

    if "shipment_edit_message" in st.session_state:
        st.success(st.session_state.pop("shipment_edit_message"), icon=":material/check_circle:")

    if st.button("Refresh", icon=":material/refresh:"):
        list_shipment_detail_files.clear()
        load_line_items.clear()
        load_shipments.clear()
        st.rerun()

    try:
        with st.spinner("Loading shipment list…"):
            files = list_shipment_detail_files()
            all_line_items = load_line_items()
            tracker_df, _ = load_shipments()

        sheet_batches = sorted({it["batch"] for it in all_line_items}, key=_batch_num, reverse=True)
        drive_names = [f["name"] for f in files]
        # Sheet-entered batches take priority over a Drive file for the same batch
        # number — matched by number, not exact name, since a Drive file's name
        # (e.g. "Batch_19_Sep17_2026_SM.xlsx") never matches the sheet's "Batch 19"
        # as a string even when they represent the same shipment (e.g. after
        # importing an old Excel file's breakdown into the sheet).
        sheet_batch_nums = {_batch_num(b) for b in sheet_batches}
        all_names = sheet_batches + [n for n in drive_names if _batch_num(n) not in sheet_batch_nums]

        if not all_names:
            st.info("No shipment details yet — create one from Purchase Orders, or upload an Excel file to the Drive folder.")
        else:
            sel_name = st.selectbox("Shipment", all_names, key="shipment_detail_select")

            tracker_match = tracker_df[tracker_df["Batch #"] == sel_name] if not tracker_df.empty else tracker_df
            has_tracker_row = not tracker_match.empty
            edit_row = tracker_match.iloc[0] if has_tracker_row else None
            editing_key = f"ship_editing_{sel_name}"

            if sel_name in sheet_batches:
                st.caption("Source: entered in-app")
                products, grand_total = line_items_to_products(sel_name, all_line_items)
            else:
                st.caption("Source: uploaded Excel file")
                sel_file = next(f for f in files if f["name"] == sel_name)
                with st.spinner(f"Loading {sel_name}…"):
                    file_bytes = fetch_shipment_detail_bytes(sel_file["id"])
                    products, grand_total = parse_shipment_detail(file_bytes)

            if has_tracker_row:
                hc1, hc2 = st.columns([5, 1])
                with hc1:
                    st.markdown(f"### {html_lib.escape(sel_name)}")
                with hc2:
                    if st.button("Edit", icon=":material/edit:", use_container_width=True):
                        st.session_state[editing_key] = not st.session_state.get(editing_key, False)
                        st.rerun()

                if not st.session_state.get(editing_key):
                    with st.container(border=True):
                        d1, d2 = st.columns(2)
                        d1.text_input("Brand", value=edit_row["Brand"], disabled=True)
                        d2.selectbox(
                            "Status", SHIPMENT_STATUS_OPTIONS,
                            index=SHIPMENT_STATUS_OPTIONS.index(_status_option_default(edit_row["Status"])),
                            disabled=True,
                        )

                        d3, d4, d5 = st.columns(3)
                        d3.date_input("Date Paid", value=edit_row["Date Paid"], disabled=True)
                        d4.date_input("Date Shipped", value=edit_row["Date Shipped"], disabled=True)
                        d5.date_input("Date Received", value=edit_row["Date Received"], disabled=True)

                        d6, d7, d8 = st.columns(3)
                        d6.text_input("Shipment Type", value=edit_row["Shipment Type"], disabled=True)
                        d7.text_input("Shipping Company", value=edit_row["Shipping Company"], disabled=True)
                        d8.text_input("Tracking #", value=edit_row["Tracking #"], disabled=True)

                        d9, d10 = st.columns(2)
                        d9.number_input(
                            "Price ($)", step=0.01, format="%.2f",
                            value=float(edit_row["Price"]) if pd.notna(edit_row["Price"]) else 0.0,
                            disabled=True,
                        )
                        d10.number_input(
                            "# of Cartons", step=1,
                            value=int(edit_row["# of Cartons"]) if pd.notna(edit_row["# of Cartons"]) else 0,
                            disabled=True,
                        )

                        d11, d12 = st.columns(2)
                        d11.text_input("Shipping Mark", value=edit_row["Shipping Mark"], disabled=True)
                        d12.text_input("Img ref.", value=edit_row["Img ref."], disabled=True)
                        st.text_input("WTB Order #", value=edit_row["WTB Order #"], disabled=True)

                        st.text_area("Warehouse Address", value=edit_row["Warehouse Address"], height=90, disabled=True)
                        st.text_input("Items Ordered", value=edit_row["Items Ordered"], disabled=True)
                        st.text_area("Notes", value=edit_row["Notes"], height=90, disabled=True)
                else:
                    with st.container(border=True, key="shipment_edit_panel"):
                        st.caption("Items Ordered isn't editable here — it's set from the batch's product breakdown.")
                        type_options = _options_with_current(SHIPMENT_TYPE_OPTIONS, edit_row["Shipment Type"])
                        co_options = _options_with_current(SHIPPING_COMPANY_OPTIONS, edit_row["Shipping Company"])

                        with st.form(f"edit_shipment_form_{edit_row['row']}"):
                            c1, c2 = st.columns(2)
                            f_brand = c1.text_input("Brand", value=edit_row["Brand"])
                            f_status = c2.selectbox(
                                "Status", SHIPMENT_STATUS_OPTIONS,
                                index=SHIPMENT_STATUS_OPTIONS.index(_status_option_default(edit_row["Status"])),
                            )

                            c3, c4, c5 = st.columns(3)
                            f_date_paid = c3.date_input("Date Paid", value=edit_row["Date Paid"])
                            f_date_shipped = c4.date_input("Date Shipped", value=edit_row["Date Shipped"])
                            f_date_received = c5.date_input("Date Received", value=edit_row["Date Received"])

                            c6, c7, c8 = st.columns(3)
                            sel_ship_type = c6.selectbox(
                                "Shipment Type", type_options,
                                index=type_options.index((edit_row["Shipment Type"] or "").strip() or SHIPMENT_TYPE_OPTIONS[0]),
                            )
                            sel_ship_co = c7.selectbox(
                                "Shipping Company", co_options,
                                index=co_options.index((edit_row["Shipping Company"] or "").strip() or SHIPPING_COMPANY_OPTIONS[0]),
                            )
                            f_tracking = c8.text_input("Tracking #", value=edit_row["Tracking #"])

                            c9, c10 = st.columns(2)
                            f_price = c9.number_input(
                                "Price ($)", min_value=0.0, step=0.01, format="%.2f",
                                value=float(edit_row["Price"]) if pd.notna(edit_row["Price"]) else 0.0,
                            )
                            f_cartons = c10.number_input(
                                "# of Cartons", min_value=0, step=1,
                                value=int(edit_row["# of Cartons"]) if pd.notna(edit_row["# of Cartons"]) else 0,
                            )

                            c11, c12 = st.columns(2)
                            f_ship_mark = c11.text_input("Shipping Mark", value=edit_row["Shipping Mark"])
                            f_img_ref = c12.text_input("Img ref.", value=edit_row["Img ref."])
                            f_wtb_order = st.text_input("WTB Order #", value=edit_row["WTB Order #"])

                            f_notes = st.text_area("Notes", value=edit_row["Notes"], height=90)

                            fc1, fc2 = st.columns(2)
                            if fc1.form_submit_button("Save Changes", type="primary", use_container_width=True):
                                # Only overwrite the address when this type+company pair has a
                                # known fixed one — otherwise keep whatever was there before,
                                # rather than blanking out a manually-entered address.
                                fixed_addr = WAREHOUSE_ADDRESS_BY_COMBO.get((sel_ship_type, sel_ship_co))
                                sel_warehouse = fixed_addr if fixed_addr is not None else edit_row["Warehouse Address"]
                                update_shipment(int(edit_row["row"]), {
                                    "Batch #": edit_row["Batch #"],
                                    "Brand": f_brand.strip(),
                                    "Date Paid": f_date_paid,
                                    "Date Shipped": f_date_shipped,
                                    "Shipment Type": sel_ship_type,
                                    "Shipping Company": sel_ship_co,
                                    "Warehouse Address": sel_warehouse,
                                    "Shipping Mark": f_ship_mark.strip(),
                                    "Tracking #": f_tracking.strip(),
                                    "Date Received": f_date_received,
                                    "raw_status": _status_option_to_raw(f_status),
                                    "Total Items": int(edit_row["Total Items"]) if pd.notna(edit_row["Total Items"]) else 0,
                                    "Price": f_price,
                                    "# of Cartons": f_cartons,
                                    "Notes": f_notes.strip(),
                                    "Items Ordered": edit_row["Items Ordered"],
                                    "Img ref.": f_img_ref.strip(),
                                    "Shopify Inventory Status": edit_row["Shopify Inventory Status"],
                                    "Marked as Ordered": edit_row["Marked as Ordered"],
                                    "WTB Order #": f_wtb_order.strip(),
                                })
                                st.session_state.pop(editing_key, None)
                                st.session_state["shipment_edit_message"] = f"Batch {edit_row['Batch #']} updated."
                                st.rerun()
                            if fc2.form_submit_button("Cancel", use_container_width=True):
                                st.session_state.pop(editing_key, None)
                                st.rerun()

                st.divider()

            if not products:
                st.warning("Couldn't find any recognizable product blocks in this shipment.")
            else:
                qty_key = f"qty_editing_{sel_name}"
                if sel_name in sheet_batches and st.session_state.get(qty_key):
                    # Edit mode replaces the read-only tables, so nothing is shown twice.
                    render_quantity_editor(sel_name, [it for it in all_line_items if it["batch"] == sel_name], edit_row)
                else:
                    if sel_name in sheet_batches:
                        if st.button("Edit quantities", icon=":material/edit:", key=f"qty_edit_btn_{sel_name}"):
                            st.session_state[qty_key] = True
                            st.rerun()
                    for p in products:
                        st.markdown(f"#### {p['name']}")
                        st.dataframe(product_grid(p), use_container_width=True)
                        price_str = f"${p['unit_price']:,.2f}" if p["unit_price"] is not None else "—"
                        subtotal_str = f"${p['subtotal']:,.2f}" if p["subtotal"] is not None else "—"
                        st.caption(
                            f"Total ordered: {p['total_qty']}  |  Unit price: {price_str}  |  "
                            f"Subtotal: {subtotal_str}"
                        )
                        st.markdown("")

                    if grand_total is not None:
                        st.markdown(f"### Grand Total: ${grand_total:,.2f}")

                st.divider()
                st.markdown("##### Order Summary")
                st.caption("Copy this, or download it as an Excel file, to send straight to your supplier.")
                st.code(format_order_summary(sel_name, products, grand_total), language=None)
                st.download_button(
                    "Download as Excel",
                    data=build_order_excel(sel_name, products, grand_total),
                    file_name=f"{sel_name}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    icon=":material/download:",
                )

                if st.session_state.role == "admin":
                    st.divider()
                    confirm_key = f"confirm_del_shipment_{sel_name}"
                    if not st.session_state.get(confirm_key):
                        if st.button("Delete this batch", icon=":material/delete:"):
                            st.session_state[confirm_key] = True
                            st.rerun()
                    else:
                        st.warning(
                            f"Permanently delete {sel_name}? This removes it from Shipment "
                            "Tracker and its product breakdown here. This can't be undone."
                        )
                        cc1, cc2 = st.columns(2)
                        if cc1.button("Yes, delete", type="primary", use_container_width=True):
                            if sel_name in sheet_batches:
                                tracker_match = tracker_df[tracker_df["Batch #"] == sel_name]
                                del_row = int(tracker_match.iloc[0]["row"]) if not tracker_match.empty else None
                                delete_shipment_batch(del_row, sel_name)
                            else:
                                delete_shipment_detail_file(sel_file["id"])
                            st.session_state.pop(confirm_key, None)
                            st.session_state.pop("shipment_detail_select", None)
                            st.session_state["shipment_edit_message"] = f"{sel_name} deleted."
                            st.rerun()
                        if cc2.button("Cancel", use_container_width=True):
                            st.session_state.pop(confirm_key, None)
                            st.rerun()

    except Exception as e:
        st.error(f"Could not load shipment details: {e}")
