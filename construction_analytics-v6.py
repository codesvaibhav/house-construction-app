"""
House Construction Analytics, Full Edit, Persistence, Undo & Cloud Sync Engine (v6.1)
-------------------------------------------------------------------------------------
Drop this file + `app-v6.py` into your existing v6 folder alongside your populated
`House_Construction_Tracker-v6.xlsx`. None of your existing data will be touched.

New in v6.1:
- Full in-place editing of any existing Transaction (`update_transaction_row`) with
  automatic Date-Once-Per-Day preservation so neighbor rows never lose their dates.
- Full in-place editing of any existing Family Funding entry (`update_funding_row`).
- Full editing of Saved Lists (Rename + Edit Group/Tag/Role) for Variables, Vendors,
  and Family Members.
- Automatic Multi-Step Undo snapshot before EVERY edit, add, rename, or delete.
- Optional GitHub Cloud Sync when deployed to Streamlit Community Cloud with Secrets.
"""

import os
import json
import time
import base64
import shutil
import pandas as pd
import numpy as np
import openpyxl
from datetime import datetime

try:
    import requests
except ImportError:
    requests = None

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_EXCEL_NAME = "House_Construction_Tracker-v6.xlsx"
EXCEL_PATH = os.path.join(BASE_DIR, DEFAULT_EXCEL_NAME)
UNDO_DIR = os.path.join(BASE_DIR, ".undo_history")
MAX_UNDO_STEPS = 30
NO_VENDOR_LABEL = "Direct / No Vendor"

# ------------------------------------------------------------------------------
# OPTIONAL GITHUB CLOUD SYNC (DORMANT LOCALLY, ACTIVE ON STREAMLIT CLOUD)
# ------------------------------------------------------------------------------
def get_cloud_config():
    cfg = {
        "enabled": False,
        "token": "",
        "repo": "",
        "branch": "main",
        "filename": DEFAULT_EXCEL_NAME,
        "admin_pin": "",
        "view_pin": ""
    }
    try:
        import streamlit as st
        sec = st.secrets
        cfg["token"]     = str(sec.get("GITHUB_TOKEN", "")).strip()
        cfg["repo"]      = str(sec.get("GITHUB_REPO", "")).strip()
        cfg["branch"]    = str(sec.get("GITHUB_BRANCH", "main")).strip() or "main"
        cfg["filename"]  = str(sec.get("EXCEL_FILENAME", DEFAULT_EXCEL_NAME)).strip() or DEFAULT_EXCEL_NAME
        cfg["admin_pin"] = str(sec.get("ADMIN_PIN", "")).strip()
        cfg["view_pin"]  = str(sec.get("VIEW_PIN", "")).strip()
    except Exception:
        cfg["token"]     = os.environ.get("GITHUB_TOKEN", "").strip()
        cfg["repo"]      = os.environ.get("GITHUB_REPO", "").strip()
        cfg["branch"]    = os.environ.get("GITHUB_BRANCH", "main").strip() or "main"
        cfg["filename"]  = os.environ.get("EXCEL_FILENAME", DEFAULT_EXCEL_NAME).strip() or DEFAULT_EXCEL_NAME
        cfg["admin_pin"] = os.environ.get("ADMIN_PIN", "").strip()
        cfg["view_pin"]  = os.environ.get("VIEW_PIN", "").strip()

    cfg["enabled"] = bool(cfg["token"] and cfg["repo"] and requests is not None)
    return cfg

def get_active_excel_path():
    cfg = get_cloud_config()
    return os.path.join(BASE_DIR, cfg["filename"])

def _gh_headers(token):
    return {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github+json",
        "X-GitHub-Api-Version": "2022-11-28"
    }

def sync_pull_from_github(force=False):
    cfg = get_cloud_config()
    if not cfg["enabled"]:
        return False, "Local mode."
    target_path = get_active_excel_path()
    url = f"https://api.github.com/repos/{cfg['repo']}/contents/{cfg['filename']}"
    resp = requests.get(url, headers=_gh_headers(cfg["token"]), params={"ref": cfg["branch"]}, timeout=20)
    if resp.status_code != 200:
        return False, f"GitHub pull failed ({resp.status_code}): {resp.text[:160]}"
    payload = resp.json()
    raw_bytes = None
    if payload.get("content") and payload.get("encoding") == "base64":
        raw_bytes = base64.b64decode(payload["content"])
    elif payload.get("sha"):
        b_resp = requests.get(f"https://api.github.com/repos/{cfg['repo']}/git/blobs/{payload['sha']}", headers=_gh_headers(cfg["token"]), timeout=25)
        if b_resp.status_code == 200:
            raw_bytes = base64.b64decode(b_resp.json().get("content", ""))
    if not raw_bytes:
        return False, "Could not decode Excel file from GitHub."
    tmp_path = target_path + ".downloading"
    with open(tmp_path, "wb") as f:
        f.write(raw_bytes)
    shutil.move(tmp_path, target_path)
    return True, f"Synced latest '{cfg['filename']}' from GitHub."

def sync_push_to_github(commit_message="Update construction tracker", excel_path=None):
    cfg = get_cloud_config()
    if not cfg["enabled"]:
        return True, "Saved to Excel."
    src_path = excel_path or get_active_excel_path()
    if not os.path.exists(src_path):
        return False, "Local Excel file missing."
    url = f"https://api.github.com/repos/{cfg['repo']}/contents/{cfg['filename']}"
    headers = _gh_headers(cfg["token"])
    sha = None
    get_r = requests.get(url, headers=headers, params={"ref": cfg["branch"]}, timeout=15)
    if get_r.status_code == 200:
        sha = get_r.json().get("sha")
    elif get_r.status_code != 404:
        return False, f"GitHub check failed ({get_r.status_code})."
    with open(src_path, "rb") as f:
        encoded = base64.b64encode(f.read()).decode("utf-8")
    body = {
        "message": f"{commit_message} [{datetime.now().strftime('%Y-%m-%d %H:%M:%S')}]",
        "content": encoded,
        "branch": cfg["branch"]
    }
    if sha:
        body["sha"] = sha
    put_r = requests.put(url, headers=headers, json=body, timeout=25)
    if put_r.status_code in (200, 201):
        return True, "Saved & synced to GitHub Cloud!"
    return False, f"Saved locally; GitHub sync warning ({put_r.status_code})."

# ------------------------------------------------------------------------------
# UNDO SNAPSHOT MANAGER
# ------------------------------------------------------------------------------
def _load_undo_log(undo_dir=UNDO_DIR):
    log_path = os.path.join(undo_dir, "history.json")
    if not os.path.exists(log_path):
        return []
    try:
        with open(log_path, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return []

def _save_undo_log(entries, undo_dir=UNDO_DIR):
    os.makedirs(undo_dir, exist_ok=True)
    log_path = os.path.join(undo_dir, "history.json")
    with open(log_path, "w", encoding="utf-8") as f:
        json.dump(entries, f, indent=2)

def save_undo_snapshot(action_label, excel_path=None, undo_dir=UNDO_DIR):
    excel_path = excel_path or get_active_excel_path()
    if not os.path.exists(excel_path):
        return
    os.makedirs(undo_dir, exist_ok=True)
    ts = int(time.time() * 1000)
    snap_name = f"snap_{ts}_{os.getpid()}.xlsx"
    snap_path = os.path.join(undo_dir, snap_name)
    while os.path.exists(snap_path):
        ts += 1
        snap_name = f"snap_{ts}_{os.getpid()}.xlsx"
        snap_path = os.path.join(undo_dir, snap_name)
    shutil.copy2(excel_path, snap_path)

    log = _load_undo_log(undo_dir)
    log.append({
        "file": snap_name,
        "label": action_label,
        "time": datetime.now().strftime("%H:%M:%S")
    })
    while len(log) > MAX_UNDO_STEPS:
        old = log.pop(0)
        old_p = os.path.join(undo_dir, old["file"])
        if os.path.exists(old_p):
            try:
                os.remove(old_p)
            except Exception:
                pass
    _save_undo_log(log, undo_dir)

def get_undo_stack(undo_dir=UNDO_DIR):
    return _load_undo_log(undo_dir)

def undo_last_action(excel_path=None, undo_dir=UNDO_DIR):
    excel_path = excel_path or get_active_excel_path()
    log = _load_undo_log(undo_dir)
    if not log:
        return False, "Nothing to undo."
    last = log.pop()
    snap_path = os.path.join(undo_dir, last["file"])
    if not os.path.exists(snap_path):
        _save_undo_log(log, undo_dir)
        return False, "Snapshot file missing."
    shutil.copy2(snap_path, excel_path)
    try:
        os.remove(snap_path)
    except Exception:
        pass
    _save_undo_log(log, undo_dir)
    export_powerbi_csvs(excel_path=excel_path)
    sync_push_to_github(f"Undo: {last['label']}", excel_path=excel_path)
    return True, f"Undid: {last['label']} (from {last['time']})"

# ------------------------------------------------------------------------------
# ENTITY REGISTRIES (VARIABLES, OPTIONAL VENDORS, CUSTOM FAMILY MEMBERS)
# ------------------------------------------------------------------------------
def get_registered_entities(excel_path=None):
    excel_path = excel_path or get_active_excel_path()
    wb = openpyxl.load_workbook(excel_path, data_only=False)

    def _read_col_a(sheet_name, max_r):
        if sheet_name not in wb.sheetnames:
            return []
        ws = wb[sheet_name]
        items, seen = [], set()
        for r in range(5, max_r + 1):
            v = ws.cell(row=r, column=1).value
            if v is not None:
                s = str(v).strip()
                if s and not s.startswith("=") and s.lower() not in seen:
                    seen.add(s.lower())
                    items.append(s)
        return items

    variables = _read_col_a("Variable_Accounts", 44)
    vendors = _read_col_a("Vendor_Accounts", 44)
    family_members = _read_col_a("Family_Accounts", 24)
    wb.close()
    return variables, vendors, family_members

def get_entity_details(sheet_name, max_r, excel_path=None):
    """Returns dict of {name: tag_or_role} for editing tags in Manage Saved Lists."""
    excel_path = excel_path or get_active_excel_path()
    wb = openpyxl.load_workbook(excel_path, data_only=False)
    out = {}
    if sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        for r in range(5, max_r + 1):
            v = ws.cell(row=r, column=1).value
            if v is not None:
                s = str(v).strip()
                if s and not s.startswith("="):
                    tag = ws.cell(row=r, column=2).value
                    out[s] = str(tag).strip() if tag is not None else ""
    wb.close()
    return out

def _register_in_sheet(sheet_name, name, tag, max_r, excel_path=None, record_undo=False, undo_dir=UNDO_DIR):
    excel_path = excel_path or get_active_excel_path()
    clean = str(name).strip()
    if not clean:
        return False, "Name cannot be empty."
    wb = openpyxl.load_workbook(excel_path)
    ws = wb[sheet_name]
    first_empty = None
    for r in range(5, max_r + 1):
        val = ws.cell(row=r, column=1).value
        if val is not None and str(val).strip().lower() == clean.lower():
            wb.close()
            return False, f"'{clean}' is already saved."
        if (val is None or str(val).strip() == "") and first_empty is None:
            first_empty = r
    if first_empty is None:
        wb.close()
        return False, f"Maximum capacity reached in {sheet_name}."
    wb.close()

    if record_undo:
        save_undo_snapshot(f"Add '{clean}' to {sheet_name}", excel_path=excel_path, undo_dir=undo_dir)

    wb = openpyxl.load_workbook(excel_path)
    ws = wb[sheet_name]
    ws.cell(row=first_empty, column=1).value = clean
    if tag and str(tag).strip():
        ws.cell(row=first_empty, column=2).value = str(tag).strip()
    wb.save(excel_path)
    wb.close()
    return True, f"Saved '{clean}'."

def add_variable(var_name, group_tag="", excel_path=None, record_undo=True, undo_dir=UNDO_DIR):
    excel_path = excel_path or get_active_excel_path()
    ok, msg = _register_in_sheet("Variable_Accounts", var_name, group_tag, 44, excel_path, record_undo, undo_dir)
    if ok and record_undo:
        export_powerbi_csvs(excel_path=excel_path)
        sync_push_to_github(f"Add variable: {var_name}", excel_path=excel_path)
    return ok, msg

def add_vendor(vendor_name, linked_var="", excel_path=None, record_undo=True, undo_dir=UNDO_DIR):
    excel_path = excel_path or get_active_excel_path()
    ok, msg = _register_in_sheet("Vendor_Accounts", vendor_name, linked_var, 44, excel_path, record_undo, undo_dir)
    if ok and record_undo:
        export_powerbi_csvs(excel_path=excel_path)
        sync_push_to_github(f"Add vendor: {vendor_name}", excel_path=excel_path)
    return ok, msg

def add_family_member(member_name, relation="", excel_path=None, record_undo=True, undo_dir=UNDO_DIR):
    excel_path = excel_path or get_active_excel_path()
    ok, msg = _register_in_sheet("Family_Accounts", member_name, relation, 24, excel_path, record_undo, undo_dir)
    if ok and record_undo:
        export_powerbi_csvs(excel_path=excel_path)
        sync_push_to_github(f"Add family member: {member_name}", excel_path=excel_path)
    return ok, msg

def edit_registered_entity(entity_type, old_name, new_name, new_tag=None, excel_path=None, undo_dir=UNDO_DIR):
    """Edits a saved Variable, Vendor, or Family Member (name AND/OR tag/role) and updates all past entries."""
    excel_path = excel_path or get_active_excel_path()
    old_s = str(old_name).strip()
    new_s = str(new_name).strip() if new_name is not None and str(new_name).strip() else old_s
    tag_s = str(new_tag).strip() if new_tag is not None else None

    cfg = {
        "variable": ("Variable_Accounts", 44, [("Daily_Transactions", 3, 600)]),
        "vendor":   ("Vendor_Accounts",   44, [("Daily_Transactions", 4, 600)]),
        "family":   ("Family_Accounts",   24, [("Daily_Transactions", 11, 600), ("Family_Funding_Input", 3, 300)]),
    }
    sheet_name, max_r, refs = cfg[entity_type]
    save_undo_snapshot(f"Edit {entity_type} '{old_s}'", excel_path=excel_path, undo_dir=undo_dir)

    wb = openpyxl.load_workbook(excel_path)
    ws = wb[sheet_name]
    found = False
    for r in range(5, max_r + 1):
        val = ws.cell(row=r, column=1).value
        if val is not None and str(val).strip() == old_s:
            ws.cell(row=r, column=1).value = new_s
            if tag_s is not None:
                ws.cell(row=r, column=2).value = tag_s if tag_s else None
            found = True
    if found:
        if new_s != old_s:
            for ref_sheet, col_idx, ref_max_r in refs:
                ws_ref = wb[ref_sheet]
                for r in range(5, ref_max_r + 1):
                    cur = ws_ref.cell(row=r, column=col_idx).value
                    if cur is not None and str(cur).strip() == old_s:
                        ws_ref.cell(row=r, column=col_idx).value = new_s
        wb.save(excel_path)
        wb.close()
        export_powerbi_csvs(excel_path=excel_path)
        sync_push_to_github(f"Edit {entity_type}: {old_s} -> {new_s}", excel_path=excel_path)
        return True, f"Updated '{old_s}' -> '{new_s}'."
    wb.close()
    return False, f"'{old_s}' not found."

def rename_entity(entity_type, old_name, new_name, excel_path=None, undo_dir=UNDO_DIR):
    return edit_registered_entity(entity_type, old_name, new_name, new_tag=None, excel_path=excel_path, undo_dir=undo_dir)

def remove_registered_entity(sheet_name, name_to_remove, max_row, excel_path=None, undo_dir=UNDO_DIR):
    excel_path = excel_path or get_active_excel_path()
    target = str(name_to_remove).strip()
    save_undo_snapshot(f"Remove '{target}' from {sheet_name}", excel_path=excel_path, undo_dir=undo_dir)
    wb = openpyxl.load_workbook(excel_path)
    ws = wb[sheet_name]
    found_row = None
    for r in range(5, max_row + 1):
        val = ws.cell(row=r, column=1).value
        if val is not None and str(val).strip() == target:
            found_row = r
            break
    if found_row is None:
        wb.close()
        return False
    for r in range(found_row, max_row):
        ws.cell(row=r, column=1).value = ws.cell(row=r + 1, column=1).value
        ws.cell(row=r, column=2).value = ws.cell(row=r + 1, column=2).value
    ws.cell(row=max_row, column=1).value = None
    ws.cell(row=max_row, column=2).value = None
    wb.save(excel_path)
    wb.close()
    export_powerbi_csvs(excel_path=excel_path)
    sync_push_to_github(f"Remove {target} from {sheet_name}", excel_path=excel_path)
    return True

# ------------------------------------------------------------------------------
# HELPER: SAFE DATE PARSING & SINGLE-DATE-PER-DAY NORMALIZATION
# ------------------------------------------------------------------------------
def _coerce_date(val):
    if val is None or str(val).strip() == "":
        return None
    if isinstance(val, datetime):
        return val.date()
    if hasattr(val, "year") and hasattr(val, "month") and hasattr(val, "day"):
        return val
    try:
        ts = pd.to_datetime(val, errors="coerce")
        return ts.date() if pd.notna(ts) else None
    except Exception:
        return None

def _is_txn_row_filled(ws, r):
    return (
        ws.cell(row=r, column=3).value is not None
        or ws.cell(row=r, column=6).value is not None
        or ws.cell(row=r, column=7).value is not None
    )

def _extract_effective_dates(ws, max_row=600):
    """Returns dict {row_idx: effective_date_obj} for every active transaction row."""
    eff = {}
    running = None
    for r in range(5, max_row + 1):
        raw_d = _coerce_date(ws.cell(row=r, column=2).value)
        if raw_d is not None:
            running = raw_d
        if _is_txn_row_filled(ws, r):
            eff[r] = running
    return eff

def _normalize_single_date_column(ws, eff_dates_map):
    """
    Rewrites Col B cleanly so each consecutive same-day block shows the date ONCE
    on its first row and leaves subsequent same-day rows blank — without ever
    corrupting neighbor dates when any row's date is edited!
    """
    prev_date = None
    for r in sorted(eff_dates_map.keys()):
        d = eff_dates_map[r]
        cell = ws.cell(row=r, column=2)
        if d is not None and d != prev_date:
            cell.value = d
            cell.number_format = "YYYY-MM-DD"
            prev_date = d
        else:
            cell.value = None

# ------------------------------------------------------------------------------
# DATA LOADING & FULL CRUD (ADD + EDIT + DELETE)
# ------------------------------------------------------------------------------
def load_data(excel_path=None):
    excel_path = excel_path or get_active_excel_path()
    df_txn = pd.read_excel(excel_path, sheet_name="Daily_Transactions", skiprows=3)
    date_col = "Date (Once/Day)" if "Date (Once/Day)" in df_txn.columns else "Date"
    var_col  = "Expense Variable *" if "Expense Variable *" in df_txn.columns else "Expense Variable"
    vnd_col  = "Vendor / Person (Optional)" if "Vendor / Person (Optional)" in df_txn.columns else "Vendor / Person"
    paid_col = "Paid By (Optional)" if "Paid By (Optional)" in df_txn.columns else "Paid By"

    df_txn["Date"] = pd.to_datetime(df_txn[date_col], errors="coerce").ffill()
    df_txn["Quoted Amount (₹)"] = pd.to_numeric(df_txn["Quoted Amount (₹)"], errors="coerce")
    df_txn["Amount Paid (₹)"]   = pd.to_numeric(df_txn["Amount Paid (₹)"], errors="coerce")

    has_data = (
        df_txn[var_col].notna()
        | df_txn["Quoted Amount (₹)"].notna()
        | df_txn["Amount Paid (₹)"].notna()
    )
    df_txn = df_txn.loc[has_data].copy()

    if len(df_txn) == 0:
        clean_txn = pd.DataFrame(columns=[
            "Txn ID", "Date", "Expense Variable", "Vendor / Person",
            "Work / Material Details", "Quoted Amount (₹)", "Amount Paid (₹)",
            "Txn Due / Balance (₹)", "Payment Mode", "Payment Sub-Mode / Ref",
            "Paid By", "Remarks", "_ExcelRow"
        ])
    else:
        df_txn["_ExcelRow"] = df_txn.index + 5
        df_txn["Txn ID"] = [f"TXN-{i+1:03d}" for i in range(len(df_txn))]
        df_txn["Expense Variable"] = df_txn[var_col].fillna("Unspecified").astype(str).str.strip()
        df_txn["Vendor / Person"] = (
            df_txn[vnd_col].fillna("").astype(str).str.strip()
            .replace({"": NO_VENDOR_LABEL, "nan": NO_VENDOR_LABEL})
        )
        df_txn["Quoted Amount (₹)"] = df_txn["Quoted Amount (₹)"].fillna(0.0)
        df_txn["Amount Paid (₹)"] = df_txn["Amount Paid (₹)"].fillna(0.0)
        df_txn["Txn Due / Balance (₹)"] = df_txn["Quoted Amount (₹)"] - df_txn["Amount Paid (₹)"]
        df_txn["Payment Mode"] = df_txn["Payment Mode"].fillna("Offline").astype(str).str.strip()
        df_txn["Work / Material Details"] = df_txn["Work / Material Details"].fillna("").astype(str)
        df_txn["Payment Sub-Mode / Ref"] = df_txn["Payment Sub-Mode / Ref"].fillna("").astype(str)
        df_txn["Paid By"] = df_txn[paid_col].fillna("").astype(str).str.strip().replace({"nan": ""})
        df_txn["Remarks"] = df_txn["Remarks"].fillna("").astype(str)
        clean_txn = df_txn[[
            "Txn ID", "Date", "Expense Variable", "Vendor / Person",
            "Work / Material Details", "Quoted Amount (₹)", "Amount Paid (₹)",
            "Txn Due / Balance (₹)", "Payment Mode", "Payment Sub-Mode / Ref",
            "Paid By", "Remarks", "_ExcelRow"
        ]].reset_index(drop=True)

    df_fund = pd.read_excel(excel_path, sheet_name="Family_Funding_Input", skiprows=3)
    df_fund["Amount Contributed (₹)"] = pd.to_numeric(df_fund["Amount Contributed (₹)"], errors="coerce")
    has_fund = df_fund["Family Member"].notna() & df_fund["Amount Contributed (₹)"].notna()
    df_fund = df_fund.loc[has_fund].copy()

    if len(df_fund) == 0:
        clean_fund = pd.DataFrame(columns=[
            "Fund ID", "Date", "Family Member", "Amount Contributed (₹)",
            "Mode", "Reference / Bank", "Remarks", "_ExcelRow"
        ])
    else:
        df_fund["_ExcelRow"] = df_fund.index + 5
        df_fund["Fund ID"] = [f"FND-{i+1:03d}" for i in range(len(df_fund))]
        df_fund["Date"] = pd.to_datetime(df_fund["Date"], errors="coerce")
        df_fund["Family Member"] = df_fund["Family Member"].astype(str).str.strip()
        df_fund["Amount Contributed (₹)"] = df_fund["Amount Contributed (₹)"].fillna(0.0)
        df_fund["Mode"] = df_fund["Mode"].fillna("Online").astype(str).str.strip()
        df_fund["Reference / Bank"] = df_fund["Reference / Bank"].fillna("").astype(str)
        df_fund["Remarks"] = df_fund["Remarks"].fillna("").astype(str)
        clean_fund = df_fund[[
            "Fund ID", "Date", "Family Member", "Amount Contributed (₹)",
            "Mode", "Reference / Bank", "Remarks", "_ExcelRow"
        ]].reset_index(drop=True)

    return clean_txn, clean_fund

def add_transaction(date_obj, variable_name, vendor_name, details, quoted, paid, mode, submode, paid_by, remarks, excel_path=None, undo_dir=UNDO_DIR):
    excel_path = excel_path or get_active_excel_path()
    variable_name = str(variable_name).strip()
    vendor_clean  = str(vendor_name).strip() if vendor_name else ""
    if vendor_clean == NO_VENDOR_LABEL:
        vendor_clean = ""
    paid_by_clean = str(paid_by).strip() if paid_by else ""

    save_undo_snapshot(f"Add Txn ({variable_name} | Paid ₹{float(paid):,.0f})", excel_path=excel_path, undo_dir=undo_dir)

    wb = openpyxl.load_workbook(excel_path)
    ws = wb["Daily_Transactions"]

    next_row = 5
    last_date_seen = None
    while _is_txn_row_filled(ws, next_row):
        b_d = _coerce_date(ws.cell(row=next_row, column=2).value)
        if b_d is not None:
            last_date_seen = b_d
        next_row += 1

    if last_date_seen != date_obj:
        c_dt = ws.cell(row=next_row, column=2)
        c_dt.value = date_obj
        c_dt.number_format = "YYYY-MM-DD"
    else:
        ws.cell(row=next_row, column=2).value = None

    ws.cell(row=next_row, column=3).value = variable_name
    ws.cell(row=next_row, column=4).value = vendor_clean if vendor_clean else None
    ws.cell(row=next_row, column=5).value = str(details).strip() or None
    ws.cell(row=next_row, column=6).value = float(quoted)
    ws.cell(row=next_row, column=7).value = float(paid)
    ws.cell(row=next_row, column=9).value = mode
    ws.cell(row=next_row, column=10).value = str(submode).strip() or None
    ws.cell(row=next_row, column=11).value = paid_by_clean if paid_by_clean else None
    ws.cell(row=next_row, column=12).value = str(remarks).strip() or None
    wb.save(excel_path)
    wb.close()

    add_variable(variable_name, excel_path=excel_path, record_undo=False)
    if vendor_clean:
        add_vendor(vendor_clean, linked_var=variable_name, excel_path=excel_path, record_undo=False)
    if paid_by_clean:
        add_family_member(paid_by_clean, excel_path=excel_path, record_undo=False)

    export_powerbi_csvs(excel_path=excel_path)
    sync_push_to_github(f"Add TXN-{next_row - 4:03d}: {variable_name}", excel_path=excel_path)
    return f"TXN-{next_row - 4:03d}"

def update_transaction_row(excel_row, date_obj, variable_name, vendor_name, details, quoted, paid, mode, submode, paid_by, remarks, excel_path=None, undo_dir=UNDO_DIR):
    """
    Edits an existing transaction row in-place WITHOUT losing any data or corrupting
    neighbor rows' dates. Automatically takes an Undo snapshot first and re-normalizes
    the single-date-per-day column cleanly.
    """
    excel_path = excel_path or get_active_excel_path()
    excel_row = int(excel_row)
    variable_name = str(variable_name).strip()
    vendor_clean  = str(vendor_name).strip() if vendor_name else ""
    if vendor_clean == NO_VENDOR_LABEL:
        vendor_clean = ""
    paid_by_clean = str(paid_by).strip() if paid_by else ""

    txn_label = f"TXN-{excel_row - 4:03d}"
    save_undo_snapshot(f"Edit {txn_label} ({variable_name})", excel_path=excel_path, undo_dir=undo_dir)

    wb = openpyxl.load_workbook(excel_path)
    ws = wb["Daily_Transactions"]

    # 1. Capture every active row's true effective date BEFORE editing
    eff_dates = _extract_effective_dates(ws, max_row=600)
    eff_dates[excel_row] = _coerce_date(date_obj)

    # 2. Update the edited row's content columns
    ws.cell(row=excel_row, column=3).value = variable_name
    ws.cell(row=excel_row, column=4).value = vendor_clean if vendor_clean else None
    ws.cell(row=excel_row, column=5).value = str(details).strip() or None
    ws.cell(row=excel_row, column=6).value = float(quoted)
    ws.cell(row=excel_row, column=7).value = float(paid)
    ws.cell(row=excel_row, column=9).value = mode
    ws.cell(row=excel_row, column=10).value = str(submode).strip() or None
    ws.cell(row=excel_row, column=11).value = paid_by_clean if paid_by_clean else None
    ws.cell(row=excel_row, column=12).value = str(remarks).strip() or None

    # 3. Re-normalize Col B cleanly so single-date blocks stay intact
    _normalize_single_date_column(ws, eff_dates)

    wb.save(excel_path)
    wb.close()

    # Auto-register any newly typed variable, vendor, or family member
    add_variable(variable_name, excel_path=excel_path, record_undo=False)
    if vendor_clean:
        add_vendor(vendor_clean, linked_var=variable_name, excel_path=excel_path, record_undo=False)
    if paid_by_clean:
        add_family_member(paid_by_clean, excel_path=excel_path, record_undo=False)

    export_powerbi_csvs(excel_path=excel_path)
    sync_push_to_github(f"Edit {txn_label}: {variable_name}", excel_path=excel_path)
    return txn_label

def delete_transaction_rows(excel_rows, label="Delete transaction(s)", excel_path=None, undo_dir=UNDO_DIR):
    excel_path = excel_path or get_active_excel_path()
    rows_sorted = sorted(set(int(r) for r in excel_rows), reverse=True)
    if not rows_sorted:
        return
    save_undo_snapshot(label, excel_path=excel_path, undo_dir=undo_dir)

    wb = openpyxl.load_workbook(excel_path)
    ws = wb["Daily_Transactions"]

    for excel_row in rows_sorted:
        eff_dates = _extract_effective_dates(ws, max_row=600)
        # Shift rows up by 1 and carry effective dates cleanly
        new_eff = {}
        r = 5
        while r < 600:
            if r < excel_row:
                if r in eff_dates:
                    new_eff[r] = eff_dates[r]
            else:
                next_filled = _is_txn_row_filled(ws, r + 1)
                for col in [2, 3, 4, 5, 6, 7, 9, 10, 11, 12]:
                    ws.cell(row=r, column=col).value = ws.cell(row=r + 1, column=col).value if next_filled else None
                if next_filled and (r + 1) in eff_dates:
                    new_eff[r] = eff_dates[r + 1]
                if not next_filled and r >= excel_row:
                    break
            r += 1
        _normalize_single_date_column(ws, new_eff)

    wb.save(excel_path)
    wb.close()
    export_powerbi_csvs(excel_path=excel_path)
    sync_push_to_github(label, excel_path=excel_path)

def add_family_funding(date_obj, member_name, amount, mode, ref, remarks, excel_path=None, undo_dir=UNDO_DIR):
    excel_path = excel_path or get_active_excel_path()
    member_clean = str(member_name).strip()
    save_undo_snapshot(f"Add Funding ({member_clean} ₹{float(amount):,.0f})", excel_path=excel_path, undo_dir=undo_dir)

    wb = openpyxl.load_workbook(excel_path)
    ws = wb["Family_Funding_Input"]
    next_row = 5
    while ws.cell(row=next_row, column=3).value is not None:
        next_row += 1
    c_dt = ws.cell(row=next_row, column=2)
    c_dt.value = date_obj
    c_dt.number_format = "YYYY-MM-DD"
    ws.cell(row=next_row, column=3).value = member_clean
    ws.cell(row=next_row, column=4).value = float(amount)
    ws.cell(row=next_row, column=5).value = mode
    ws.cell(row=next_row, column=6).value = str(ref).strip() or None
    ws.cell(row=next_row, column=7).value = str(remarks).strip() or None
    wb.save(excel_path)
    wb.close()

    add_family_member(member_clean, excel_path=excel_path, record_undo=False)
    export_powerbi_csvs(excel_path=excel_path)
    sync_push_to_github(f"Add Funding: {member_clean}", excel_path=excel_path)
    return f"FND-{next_row - 4:03d}"

def update_funding_row(excel_row, date_obj, member_name, amount, mode, ref, remarks, excel_path=None, undo_dir=UNDO_DIR):
    """Edits an existing Family Funding entry in-place with Undo protection."""
    excel_path = excel_path or get_active_excel_path()
    excel_row = int(excel_row)
    member_clean = str(member_name).strip()
    fund_label = f"FND-{excel_row - 4:03d}"

    save_undo_snapshot(f"Edit {fund_label} ({member_clean})", excel_path=excel_path, undo_dir=undo_dir)

    wb = openpyxl.load_workbook(excel_path)
    ws = wb["Family_Funding_Input"]
    c_dt = ws.cell(row=excel_row, column=2)
    c_dt.value = date_obj
    c_dt.number_format = "YYYY-MM-DD"
    ws.cell(row=excel_row, column=3).value = member_clean
    ws.cell(row=excel_row, column=4).value = float(amount)
    ws.cell(row=excel_row, column=5).value = mode
    ws.cell(row=excel_row, column=6).value = str(ref).strip() or None
    ws.cell(row=excel_row, column=7).value = str(remarks).strip() or None
    wb.save(excel_path)
    wb.close()

    add_family_member(member_clean, excel_path=excel_path, record_undo=False)
    export_powerbi_csvs(excel_path=excel_path)
    sync_push_to_github(f"Edit {fund_label}: {member_clean}", excel_path=excel_path)
    return fund_label

def delete_funding_rows(excel_rows, label="Delete funding entry", excel_path=None, undo_dir=UNDO_DIR):
    excel_path = excel_path or get_active_excel_path()
    rows_sorted = sorted(set(int(r) for r in excel_rows), reverse=True)
    if not rows_sorted:
        return
    save_undo_snapshot(label, excel_path=excel_path, undo_dir=undo_dir)

    wb = openpyxl.load_workbook(excel_path)
    ws = wb["Family_Funding_Input"]
    for excel_row in rows_sorted:
        r = excel_row
        while r < 300:
            next_filled = ws.cell(row=r + 1, column=3).value is not None
            for col in [2, 3, 4, 5, 6, 7]:
                ws.cell(row=r, column=col).value = ws.cell(row=r + 1, column=col).value if next_filled else None
            if not next_filled:
                break
            r += 1
    wb.save(excel_path)
    wb.close()
    export_powerbi_csvs(excel_path=excel_path)
    sync_push_to_github(label, excel_path=excel_path)

# ------------------------------------------------------------------------------
# ANALYTICS & POWER BI EXPORTS
# ------------------------------------------------------------------------------
def compute_summaries(df_txn, df_fund, family_members=None):
    if len(df_txn) == 0:
        daily = pd.DataFrame(columns=[
            "Date", "Txn_Count", "Total_Quoted", "Total_Paid", "Online_Paid",
            "Offline_Paid", "Daily_Net_Due", "Cumulative_Quoted", "Cumulative_Paid", "Cumulative_Net_Due"
        ])
        variables = pd.DataFrame(columns=[
            "Expense Variable", "Txn_Count", "Total_Quoted", "Total_Paid",
            "Online_Paid", "Offline_Paid", "Net_Due", "Share_%", "Status"
        ])
        vendors = pd.DataFrame(columns=[
            "Vendor / Person", "Txn_Count", "Total_Quoted", "Total_Paid",
            "Online_Paid", "Offline_Paid", "Net_Due", "Status"
        ])
    else:
        daily = df_txn.groupby("Date", as_index=False).agg(
            Txn_Count=("Txn ID", "count"),
            Total_Quoted=("Quoted Amount (₹)", "sum"),
            Total_Paid=("Amount Paid (₹)", "sum"),
            Online_Paid=("Amount Paid (₹)", lambda s: s[df_txn.loc[s.index, "Payment Mode"] == "Online"].sum()),
            Offline_Paid=("Amount Paid (₹)", lambda s: s[df_txn.loc[s.index, "Payment Mode"] == "Offline"].sum())
        ).sort_values("Date")
        daily["Daily_Net_Due"] = daily["Total_Quoted"] - daily["Total_Paid"]
        daily["Cumulative_Quoted"] = np.cumsum(daily["Total_Quoted"].values)
        daily["Cumulative_Paid"] = np.cumsum(daily["Total_Paid"].values)
        daily["Cumulative_Net_Due"] = np.cumsum(daily["Daily_Net_Due"].values)

        tot_q = float(np.sum(df_txn["Quoted Amount (₹)"].values))
        variables = df_txn.groupby("Expense Variable", as_index=False).agg(
            Txn_Count=("Txn ID", "count"),
            Total_Quoted=("Quoted Amount (₹)", "sum"),
            Total_Paid=("Amount Paid (₹)", "sum"),
            Online_Paid=("Amount Paid (₹)", lambda s: s[df_txn.loc[s.index, "Payment Mode"] == "Online"].sum()),
            Offline_Paid=("Amount Paid (₹)", lambda s: s[df_txn.loc[s.index, "Payment Mode"] == "Offline"].sum())
        )
        variables["Net_Due"] = variables["Total_Quoted"] - variables["Total_Paid"]
        variables["Share_%"] = np.where(tot_q > 0, (variables["Total_Quoted"] / tot_q) * 100.0, 0.0)
        variables["Status"] = np.where(variables["Net_Due"] > 0, "DUE PENDING",
                              np.where(variables["Net_Due"] < 0, "ADVANCE PAID", "SETTLED"))
        variables = variables.sort_values("Total_Quoted", ascending=False).reset_index(drop=True)

        vendors = df_txn.groupby("Vendor / Person", as_index=False).agg(
            Txn_Count=("Txn ID", "count"),
            Total_Quoted=("Quoted Amount (₹)", "sum"),
            Total_Paid=("Amount Paid (₹)", "sum"),
            Online_Paid=("Amount Paid (₹)", lambda s: s[df_txn.loc[s.index, "Payment Mode"] == "Online"].sum()),
            Offline_Paid=("Amount Paid (₹)", lambda s: s[df_txn.loc[s.index, "Payment Mode"] == "Offline"].sum())
        )
        vendors["Net_Due"] = vendors["Total_Quoted"] - vendors["Total_Paid"]
        vendors["Status"] = np.where(vendors["Net_Due"] > 0, "DUE PENDING",
                            np.where(vendors["Net_Due"] < 0, "ADVANCE PAID", "SETTLED"))
        vendors = vendors.sort_values("Net_Due", ascending=False).reset_index(drop=True)

    seen_members = list(family_members) if family_members else []
    if len(df_fund) > 0:
        for m in df_fund["Family Member"].dropna().unique():
            if m and m not in seen_members:
                seen_members.append(m)
    if len(df_txn) > 0:
        for m in df_txn["Paid By"].dropna().unique():
            if m and m not in seen_members:
                seen_members.append(m)

    if len(seen_members) == 0:
        family = pd.DataFrame(columns=[
            "Family Member", "Contributions", "Total_Contributed", "Direct_Site_Paid", "Share_%"
        ])
    else:
        tot_fund = float(df_fund["Amount Contributed (₹)"].sum()) if len(df_fund) > 0 else 0.0
        fam_rows = []
        for m in seen_members:
            sub_f = df_fund[df_fund["Family Member"] == m] if len(df_fund) > 0 else pd.DataFrame()
            sub_p = df_txn[df_txn["Paid By"] == m] if len(df_txn) > 0 else pd.DataFrame()
            contrib = float(sub_f["Amount Contributed (₹)"].sum()) if len(sub_f) > 0 else 0.0
            direct_p = float(sub_p["Amount Paid (₹)"].sum()) if len(sub_p) > 0 else 0.0
            fam_rows.append({
                "Family Member": m,
                "Contributions": int(len(sub_f)),
                "Total_Contributed": contrib,
                "Direct_Site_Paid": direct_p,
                "Share_%": (contrib / tot_fund * 100.0) if tot_fund > 0 else 0.0
            })
        family = pd.DataFrame(fam_rows)
    return daily, variables, vendors, family

def export_powerbi_csvs(excel_path=None):
    excel_path = excel_path or get_active_excel_path()
    out_dir = os.path.dirname(os.path.abspath(excel_path))
    _, _, family_members = get_registered_entities(excel_path)
    df_txn, df_fund = load_data(excel_path)
    daily, variables, vendors, family = compute_summaries(df_txn, df_fund, family_members)

    df_txn.drop(columns=["_ExcelRow"], errors="ignore").to_csv(os.path.join(out_dir, "PBI_Fact_Transactions-v6.csv"), index=False)
    df_fund.drop(columns=["_ExcelRow"], errors="ignore").to_csv(os.path.join(out_dir, "PBI_Fact_Funding-v6.csv"), index=False)
    daily.to_csv(os.path.join(out_dir, "PBI_DateWise_Summary-v6.csv"), index=False)
    variables.to_csv(os.path.join(out_dir, "PBI_Variable_Accounts-v6.csv"), index=False)
    vendors.to_csv(os.path.join(out_dir, "PBI_Vendor_Accounts-v6.csv"), index=False)
    family.to_csv(os.path.join(out_dir, "PBI_Family_Funding-v6.csv"), index=False)
    return df_txn, df_fund, daily, variables, vendors, family
