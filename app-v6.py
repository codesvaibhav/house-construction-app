import os
import streamlit as st
import pandas as pd
import numpy as np
import altair as alt
from datetime import date
from importlib import import_module

eng = import_module("construction_analytics-v6")

st.set_page_config(
    page_title="House Construction Command Center (v6.1)",
    page_icon="🏗️",
    layout="wide",
    initial_sidebar_state="collapsed"
)

st.markdown("""
<style>
    .block-container { padding-top: 1.2rem; padding-bottom: 2.2rem; }
    .hero-banner {
        background: linear-gradient(135deg, #0F172A 0%, #1E293B 65%, #0F766E 100%);
        padding: 1.25rem 1.7rem;
        border-radius: 14px;
        color: #FFFFFF;
        margin-bottom: 0.9rem;
        box-shadow: 0 4px 14px rgba(15, 23, 42, 0.15);
    }
    .hero-title { font-size: 1.6rem; font-weight: 700; margin: 0; letter-spacing: -0.02em; }
    .hero-sub { font-size: 0.9rem; color: #CBD5E1; margin-top: 0.25rem; }
    .kpi-card {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-top: 4px solid #0369A1;
        border-radius: 10px;
        padding: 0.9rem 1.05rem;
        box-shadow: 0 2px 6px rgba(15, 23, 42, 0.04);
    }
    .kpi-card.teal { border-top-color: #0F766E; }
    .kpi-card.amber { border-top-color: #B45309; }
    .kpi-card.purple { border-top-color: #4338CA; }
    .kpi-card.emerald { border-top-color: #047857; }
    .kpi-label { font-size: 0.74rem; font-weight: 700; color: #64748B; text-transform: uppercase; letter-spacing: 0.04em; }
    .kpi-val { font-size: 1.42rem; font-weight: 800; color: #0F172A; margin-top: 0.2rem; }
    .kpi-sub { font-size: 0.78rem; color: #475569; margin-top: 0.15rem; }
</style>
""", unsafe_allow_html=True)

# Optional Cloud Sync (active only if Streamlit Secrets are configured)
cfg = eng.get_cloud_config()
if cfg["enabled"] and "cloud_synced_once" not in st.session_state:
    ok_pull, pull_msg = eng.sync_pull_from_github()
    st.session_state.cloud_synced_once = True
    if not ok_pull:
        st.error(pull_msg)

# Flash message helper
if "flash_msg" in st.session_state and st.session_state.flash_msg:
    kind, txt = st.session_state.flash_msg
    if kind == "success":
        st.success(txt)
    elif kind == "warning":
        st.warning(txt)
    elif kind == "error":
        st.error(txt)
    st.session_state.flash_msg = None

def set_flash(kind, txt):
    st.session_state.flash_msg = (kind, txt)

# View-only (?mode=view) & Admin PIN support (locally unlocked automatically when no ADMIN_PIN secret is set)
url_mode = str(st.query_params.get("mode", "")).lower().strip()
is_view_only_link = url_mode in ("view", "readonly")
if "is_admin" not in st.session_state:
    st.session_state.is_admin = (not cfg["admin_pin"]) and (not is_view_only_link)
if is_view_only_link:
    st.session_state.is_admin = False
IS_ADMIN = bool(st.session_state.is_admin)

if cfg["view_pin"] and not IS_ADMIN and not st.session_state.get("viewer_ok", False):
    st.markdown('<div class="hero-banner"><div class="hero-title">🏗️ House Construction Command Center</div><div class="hero-sub">Enter Viewer Passcode</div></div>', unsafe_allow_html=True)
    vp = st.text_input("Viewer Passcode", type="password")
    if st.button("Enter Dashboard", type="primary"):
        if vp.strip() == cfg["view_pin"]:
            st.session_state.viewer_ok = True
            st.rerun()
        else:
            st.error("Incorrect passcode.")
    st.stop()

excel_path = eng.get_active_excel_path()
if not os.path.exists(excel_path):
    st.error(f"Could not find `{os.path.basename(excel_path)}` in this folder. Place your existing Excel workbook beside `app-v6.py` and refresh.")
    st.stop()

# Load live state directly from Excel (always fresh)
variables_list, vendors_list, family_members = eng.get_registered_entities(excel_path)
var_tags = eng.get_entity_details("Variable_Accounts", 44, excel_path)
vnd_tags = eng.get_entity_details("Vendor_Accounts", 44, excel_path)
fam_tags = eng.get_entity_details("Family_Accounts", 24, excel_path)

df_txn, df_fund = eng.load_data(excel_path)
daily_df, var_df, vend_df, fam_df = eng.compute_summaries(df_txn, df_fund, family_members)
undo_stack = eng.get_undo_stack()

if "active_entry_date" not in st.session_state:
    st.session_state.active_entry_date = date.today()

# Hero Banner
mode_txt = "👁️ Seeing Access Only" if is_view_only_link else ("✏️ Full Edit Mode" if IS_ADMIN else "👁️ View-Only (Locked)")
sync_txt = f"☁️ Cloud Sync ({cfg['repo']})" if cfg["enabled"] else f"📁 Workbook: {os.path.basename(excel_path)}"
st.markdown(f"""
<div class="hero-banner">
    <div class="hero-title">🏗️ House Construction Financial Command Center</div>
    <div class="hero-sub">{mode_txt} &nbsp;•&nbsp; {sync_txt} &nbsp;•&nbsp; Edit, Delete &amp; Undo Across Every Section</div>
</div>
""", unsafe_allow_html=True)

# Top Global Bar: Status, Excel Backup, Sync/Admin Login, Global Undo
ub1, ub2, ub3 = st.columns([2.8, 1.1, 1.1])
with ub1:
    if undo_stack and IS_ADMIN:
        last_act = undo_stack[-1]
        st.caption(f"🕒 Last saved change: **{last_act['label']}** at {last_act['time']} ({len(undo_stack)} undo step(s) available)")
    else:
        st.caption(f"📊 Records: **{len(df_txn)}** txns, **{len(df_fund)}** funding  |  Saved: **{len(variables_list)}** vars, **{len(vendors_list)}** vendors, **{len(family_members)}** family")
with ub2:
    with open(excel_path, "rb") as f_xl:
        st.download_button(
            "⬇️ Backup Excel",
            data=f_xl.read(),
            file_name=os.path.basename(excel_path),
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True
        )
with ub3:
    if IS_ADMIN:
        if st.button("↩️ Undo Last Action", disabled=(len(undo_stack) == 0), use_container_width=True, key="global_undo_btn"):
            try:
                ok, msg = eng.undo_last_action(excel_path=excel_path)
                set_flash("warning" if ok else "error", msg)
                st.rerun()
            except PermissionError:
                st.error("⚠️ Close your Excel workbook first so Undo can restore it.")
    elif not is_view_only_link and cfg["admin_pin"]:
        with st.popover("🔐 Admin Login", use_container_width=True):
            pin_try = st.text_input("Admin PIN", type="password")
            if st.button("Unlock", type="primary", use_container_width=True):
                if pin_try.strip() == cfg["admin_pin"]:
                    st.session_state.is_admin = True
                    st.rerun()
                else:
                    st.error("Incorrect PIN.")

# ==============================================================================
# REUSABLE EDIT + DELETE PANELS (EMBEDDED IN EVERY SECTION!)
# ==============================================================================
def render_txn_edit_panel(subset_df, key_prefix, title="✏️ Edit Any Existing Entry"):
    if not IS_ADMIN or len(subset_df) == 0:
        return
    with st.expander(title, expanded=False):
        ordered = subset_df.sort_values(["Date", "Txn ID"], ascending=[False, False]).reset_index(drop=True)
        labels = []
        row_lookup = {}
        for _, r in ordered.iterrows():
            dt_s = r["Date"].strftime("%Y-%m-%d") if pd.notna(r["Date"]) else "—"
            lbl = f"{r['Txn ID']} | {dt_s} | {r['Expense Variable']} | {r['Vendor / Person']} | Quoted ₹{r['Quoted Amount (₹)']:,.0f} | Paid ₹{r['Amount Paid (₹)']:,.0f}"
            labels.append(lbl)
            row_lookup[lbl] = r

        sel_lbl = st.selectbox("Select entry to edit:", labels, key=f"{key_prefix}_edit_sel")
        rec = row_lookup[sel_lbl]
        ex_row = int(rec["_ExcelRow"])
        uk = f"{key_prefix}_r{ex_row}"  # Unique per row so switching entries refreshes all defaults!

        cur_date = rec["Date"].date() if pd.notna(rec["Date"]) else date.today()
        cur_var  = str(rec["Expense Variable"]).strip()
        cur_vnd  = "" if str(rec["Vendor / Person"]).strip() == eng.NO_VENDOR_LABEL else str(rec["Vendor / Person"]).strip()
        cur_det  = str(rec["Work / Material Details"])
        cur_q    = float(rec["Quoted Amount (₹)"])
        cur_p    = float(rec["Amount Paid (₹)"])
        cur_mode = str(rec["Payment Mode"]).strip() if str(rec["Payment Mode"]).strip() in ("Online", "Offline") else "Offline"
        cur_ref  = str(rec["Payment Sub-Mode / Ref"])
        cur_fam  = str(rec["Paid By"]).strip()
        cur_rem  = str(rec["Remarks"])

        var_opts = list(variables_list)
        if cur_var and cur_var not in var_opts:
            var_opts = [cur_var] + var_opts

        vnd_opts = ["— None / Direct Expense (No Vendor) —"] + list(vendors_list)
        if cur_vnd and cur_vnd not in vnd_opts:
            vnd_opts.append(cur_vnd)
        vnd_idx = vnd_opts.index(cur_vnd) if cur_vnd in vnd_opts else 0

        fam_opts = ["— None / Unspecified —"] + list(family_members)
        if cur_fam and cur_fam not in fam_opts:
            fam_opts.append(cur_fam)
        fam_idx = fam_opts.index(cur_fam) if cur_fam in fam_opts else 0

        with st.form(f"form_edit_txn_{uk}"):
            st.caption(f"Editing **{rec['Txn ID']}** (Excel Row {ex_row}). Neighbor rows' dates are automatically protected.")
            ec1, ec2, ec3 = st.columns(3)
            e_date = ec1.date_input("Date", value=cur_date, key=f"dt_{uk}")
            e_var_sel = ec2.selectbox("Expense Variable *", var_opts, index=var_opts.index(cur_var) if cur_var in var_opts else 0, key=f"vs_{uk}")
            e_var_new = ec2.text_input("Or change to NEW Variable:", value="", key=f"vn_{uk}")
            e_vnd_sel = ec3.selectbox("Vendor / Person (Optional)", vnd_opts, index=vnd_idx, key=f"nds_{uk}")
            e_vnd_new = ec3.text_input("Or change to NEW Vendor:", value="", key=f"ndn_{uk}")

            e_det = st.text_input("Work / Material Details", value=cur_det, key=f"det_{uk}")

            eq1, eq2, eq3 = st.columns(3)
            e_q = eq1.number_input("Quoted Amount (₹)", min_value=0.0, value=cur_q, step=100.0, key=f"q_{uk}")
            e_p = eq2.number_input("Amount Paid (₹)", min_value=0.0, value=cur_p, step=100.0, key=f"p_{uk}")
            e_mode = eq3.selectbox("Payment Mode", ["Online", "Offline"], index=0 if cur_mode == "Online" else 1, key=f"md_{uk}")

            em1, em2, em3 = st.columns(3)
            e_ref = em1.text_input("Sub-Mode / Ref", value=cur_ref, key=f"ref_{uk}")
            e_fam_sel = em2.selectbox("Paid By (Optional)", fam_opts, index=fam_idx, key=f"fms_{uk}")
            e_fam_new = em2.text_input("Or NEW Family Member:", value="", key=f"fmn_{uk}")
            e_rem = em3.text_input("Remarks", value=cur_rem, key=f"rem_{uk}")

            if st.form_submit_button(f"💾 Save Changes to {rec['Txn ID']}", use_container_width=True):
                final_var = e_var_new.strip() if e_var_new.strip() else e_var_sel
                final_vnd = e_vnd_new.strip() if e_vnd_new.strip() else ("" if e_vnd_sel.startswith("—") else e_vnd_sel)
                final_fam = e_fam_new.strip() if e_fam_new.strip() else ("" if e_fam_sel.startswith("—") else e_fam_sel)

                if not final_var:
                    st.error("Expense Variable cannot be empty.")
                elif e_q == 0 and e_p == 0:
                    st.error("Quoted Amount and Amount Paid cannot both be zero.")
                else:
                    try:
                        tid = eng.update_transaction_row(
                            ex_row, e_date, final_var, final_vnd, e_det,
                            e_q, e_p, e_mode, e_ref, final_fam, e_rem,
                            excel_path=excel_path
                        )
                        set_flash("success", f"Updated **{tid}** ({e_date} | {final_var} | Quoted ₹{e_q:,.0f} | Paid ₹{e_p:,.0f}). You can Undo anytime!")
                        st.rerun()
                    except PermissionError:
                        st.error("⚠️ Close your Excel workbook in Microsoft Excel first so changes can be saved.")

def render_txn_delete_panel(subset_df, key_prefix, title="🗑️ Delete Any Entry / Undo"):
    if not IS_ADMIN or len(subset_df) == 0:
        return
    with st.expander(title, expanded=False):
        options_map = {}
        for _, row in subset_df.sort_values(["Date", "Txn ID"], ascending=[False, False]).iterrows():
            dt_s = row["Date"].strftime("%Y-%m-%d") if pd.notna(row["Date"]) else "—"
            lbl = f"{row['Txn ID']} | {dt_s} | {row['Expense Variable']} | {row['Vendor / Person']} | Quoted ₹{row['Quoted Amount (₹)']:,.0f} | Paid ₹{row['Amount Paid (₹)']:,.0f}"
            options_map[lbl] = int(row["_ExcelRow"])
        chosen = st.multiselect("Select one or more entries to delete:", list(options_map.keys()), key=f"{key_prefix}_del_ms")
        dc1, dc2 = st.columns([1.2, 1])
        if dc1.button("🗑️ Delete Selected Entries", disabled=(len(chosen) == 0), use_container_width=True, key=f"{key_prefix}_del_btn"):
            rows_to_del = [options_map[c] for c in chosen]
            try:
                eng.delete_transaction_rows(rows_to_del, label=f"Delete {len(rows_to_del)} txn(s)", excel_path=excel_path)
                set_flash("warning", f"Deleted {len(rows_to_del)} transaction(s). Click '↩️ Undo Last Action' anytime to restore.")
                st.rerun()
            except PermissionError:
                st.error("⚠️ Close your Excel workbook before deleting.")
        if dc2.button("↩️ Undo Last Action", disabled=(len(undo_stack) == 0), use_container_width=True, key=f"{key_prefix}_undo_btn"):
            try:
                ok, msg = eng.undo_last_action(excel_path=excel_path)
                set_flash("warning" if ok else "error", msg)
                st.rerun()
            except PermissionError:
                st.error("⚠️ Close Excel first.")

def render_funding_edit_panel(fund_df, key_prefix, title="✏️ Edit Any Funding Entry"):
    if not IS_ADMIN or len(fund_df) == 0:
        return
    with st.expander(title, expanded=False):
        ordered = fund_df.sort_values(["Date", "Fund ID"], ascending=[False, False]).reset_index(drop=True)
        labels = []
        row_lookup = {}
        for _, r in ordered.iterrows():
            dt_s = r["Date"].strftime("%Y-%m-%d") if pd.notna(r["Date"]) else "—"
            lbl = f"{r['Fund ID']} | {dt_s} | {r['Family Member']} | ₹{r['Amount Contributed (₹)']:,.0f} ({r['Mode']})"
            labels.append(lbl)
            row_lookup[lbl] = r

        sel_lbl = st.selectbox("Select funding entry to edit:", labels, key=f"{key_prefix}_fedit_sel")
        rec = row_lookup[sel_lbl]
        ex_row = int(rec["_ExcelRow"])
        uk = f"{key_prefix}_fr{ex_row}"

        cur_dt   = rec["Date"].date() if pd.notna(rec["Date"]) else date.today()
        cur_mem  = str(rec["Family Member"]).strip()
        cur_amt  = float(rec["Amount Contributed (₹)"])
        cur_mode = str(rec["Mode"]).strip() if str(rec["Mode"]).strip() in ("Online", "Offline") else "Online"
        cur_ref  = str(rec["Reference / Bank"])
        cur_rem  = str(rec["Remarks"])

        mem_opts = list(family_members)
        if cur_mem and cur_mem not in mem_opts:
            mem_opts = [cur_mem] + mem_opts

        with st.form(f"form_edit_fund_{uk}"):
            st.caption(f"Editing **{rec['Fund ID']}** (Excel Row {ex_row}).")
            fc1, fc2, fc3 = st.columns(3)
            f_dt = fc1.date_input("Date", value=cur_dt, key=f"fdt_{uk}")
            f_msel = fc2.selectbox("Family Member *", mem_opts, index=mem_opts.index(cur_mem) if cur_mem in mem_opts else 0, key=f"fms_{uk}")
            f_mnew = fc2.text_input("Or NEW Family Member:", value="", key=f"fmn_{uk}")
            f_amt = fc3.number_input("Amount Contributed (₹)", min_value=0.0, value=cur_amt, step=1000.0, key=f"famt_{uk}")

            fc4, fc5, fc6 = st.columns(3)
            f_mode = fc4.selectbox("Mode", ["Online", "Offline"], index=0 if cur_mode == "Online" else 1, key=f"fmd_{uk}")
            f_ref = fc5.text_input("Reference / Bank", value=cur_ref, key=f"fref_{uk}")
            f_rem = fc6.text_input("Remarks", value=cur_rem, key=f"frem_{uk}")

            if st.form_submit_button(f"💾 Save Changes to {rec['Fund ID']}", use_container_width=True):
                final_mem = f_mnew.strip() if f_mnew.strip() else f_msel
                if not final_mem:
                    st.error("Family Member cannot be empty.")
                elif f_amt <= 0:
                    st.error("Amount must be greater than 0.")
                else:
                    try:
                        fid = eng.update_funding_row(ex_row, f_dt, final_mem, f_amt, f_mode, f_ref, f_rem, excel_path=excel_path)
                        set_flash("success", f"Updated **{fid}** ({final_mem} | ₹{f_amt:,.0f}). You can Undo anytime!")
                        st.rerun()
                    except PermissionError:
                        st.error("⚠️ Close your Excel workbook first.")

def render_funding_delete_panel(fund_df, key_prefix, title="🗑️ Delete Any Funding Entry / Undo"):
    if not IS_ADMIN or len(fund_df) == 0:
        return
    with st.expander(title, expanded=False):
        f_map = {}
        for _, row in fund_df.sort_values(["Date", "Fund ID"], ascending=[False, False]).iterrows():
            dt_s = row["Date"].strftime("%Y-%m-%d") if pd.notna(row["Date"]) else "—"
            lbl = f"{row['Fund ID']} | {dt_s} | {row['Family Member']} | ₹{row['Amount Contributed (₹)']:,.0f} ({row['Mode']})"
            f_map[lbl] = int(row["_ExcelRow"])
        chosen = st.multiselect("Select funding entry/entries to delete:", list(f_map.keys()), key=f"{key_prefix}_fdel_ms")
        fc1, fc2 = st.columns([1.2, 1])
        if fc1.button("🗑️ Delete Selected Funding", disabled=(len(chosen) == 0), use_container_width=True, key=f"{key_prefix}_fdel_btn"):
            rows_to_del = [f_map[c] for c in chosen]
            try:
                eng.delete_funding_rows(rows_to_del, label=f"Delete {len(rows_to_del)} funding entry/entries", excel_path=excel_path)
                set_flash("warning", f"Deleted {len(rows_to_del)} funding entry/entries. You can Undo anytime.")
                st.rerun()
            except PermissionError:
                st.error("⚠️ Close your Excel workbook first.")
        if fc2.button("↩️ Undo Last Action", disabled=(len(undo_stack) == 0), use_container_width=True, key=f"{key_prefix}_fundo_btn"):
            try:
                ok, msg = eng.undo_last_action(excel_path=excel_path)
                set_flash("warning" if ok else "error", msg)
                st.rerun()
            except PermissionError:
                st.error("⚠️ Close Excel first.")

# Tabs
if IS_ADMIN:
    tab_input, tab_daily, tab_accounts, tab_fund, tab_setup, tab_dash = st.tabs([
        "➕ Daily Input",
        "📅 Date-Wise Tracker",
        "📒 Variable & Vendor Accounts",
        "💰 Family Funding",
        "⚙️ Manage Saved Lists",
        "📊 Executive Dashboard"
    ])
else:
    tab_dash, tab_daily, tab_accounts, tab_fund = st.tabs([
        "📊 Executive Dashboard",
        "📅 Date-Wise Tracker",
        "📒 Variable & Vendor Accounts",
        "💰 Family Funding"
    ])
    tab_input = tab_setup = None

# ==============================================================================
# TAB 1: DAILY INPUT (ADD + EDIT + DELETE)
# ==============================================================================
if tab_input is not None:
    with tab_input:
        st.subheader("Log Daily Transactions (Set Date Once per Day)")

        with st.expander("⚡ Quick-Add New Variable, Vendor, or Family Member (saves permanently)", expanded=(len(variables_list) == 0)):
            qa1, qa2, qa3 = st.columns(3)
            with qa1:
                with st.form("qa_var_form", clear_on_submit=True):
                    q_var = st.text_input("New Expense Variable", placeholder="e.g., Bricks, Labor, Sand")
                    if st.form_submit_button("➕ Save Variable", use_container_width=True):
                        if q_var.strip():
                            try:
                                ok, msg = eng.add_variable(q_var.strip(), excel_path=excel_path)
                                set_flash("success" if ok else "warning", msg)
                                st.rerun()
                            except PermissionError:
                                st.error("Close Excel first.")
            with qa2:
                with st.form("qa_vnd_form", clear_on_submit=True):
                    q_vnd = st.text_input("New Vendor / Person (Optional)", placeholder="e.g., Balaji Kiln, Ramesh")
                    if st.form_submit_button("➕ Save Vendor", use_container_width=True):
                        if q_vnd.strip():
                            try:
                                ok, msg = eng.add_vendor(q_vnd.strip(), excel_path=excel_path)
                                set_flash("success" if ok else "warning", msg)
                                st.rerun()
                            except PermissionError:
                                st.error("Close Excel first.")
            with qa3:
                with st.form("qa_fam_form", clear_on_submit=True):
                    q_fam = st.text_input("New Family Member", placeholder="e.g., Papa, Mummy")
                    if st.form_submit_button("➕ Save Family Member", use_container_width=True):
                        if q_fam.strip():
                            try:
                                ok, msg = eng.add_family_member(q_fam.strip(), excel_path=excel_path)
                                set_flash("success" if ok else "warning", msg)
                                st.rerun()
                            except PermissionError:
                                st.error("Close Excel first.")

        col_dt, col_tip = st.columns([1, 2.2])
        with col_dt:
            st.session_state.active_entry_date = st.date_input(
                "Active Transaction Date (stays locked until you change day):",
                value=st.session_state.active_entry_date
            )
        with col_tip:
            st.info("Pick any saved name from the dropdowns, **or** type a new name in any 'Or type new...' box — it automatically saves for next time.")

        with st.form("daily_txn_form", clear_on_submit=True):
            c1, c2 = st.columns(2)
            if variables_list:
                var_sel = c1.selectbox("Choose Saved Expense Variable *", variables_list)
            else:
                var_sel = ""
                c1.caption("No saved variables yet — type your first variable below.")
            var_new = c1.text_input("Or type a NEW Expense Variable (auto-saves):", placeholder="Leave blank if chosen above")

            vnd_opts = ["— None / Direct Expense (No Vendor) —"] + vendors_list
            vnd_sel = c2.selectbox("Choose Saved Vendor / Person (Optional)", vnd_opts, index=0)
            vnd_new = c2.text_input("Or type a NEW Vendor / Person (Optional, auto-saves):", placeholder="Leave blank if no vendor or chosen above")

            f_details = st.text_input("Work / Material Details", placeholder="e.g., 4000 Red Bricks @ ₹9.50, Unloading 100 bags, or Old due settlement")

            q1, q2, q3 = st.columns(3)
            f_quoted = q1.number_input("Quoted Amount (₹) [Enter 0 if paying old due]", min_value=0.0, value=0.0, step=100.0)
            f_paid   = q2.number_input("Amount Paid Today (₹)", min_value=0.0, value=0.0, step=100.0)
            f_mode   = q3.selectbox("Payment Mode", ["Online", "Offline"])

            m1, m2, m3 = st.columns(3)
            f_sub = m1.text_input("Sub-Mode / Ref", placeholder="UPI, NEFT, Cash, Cheque")
            fam_opts = ["— None / Unspecified —"] + family_members
            fam_sel = m2.selectbox("Paid By — Saved Family Member (Optional)", fam_opts, index=0)
            fam_new = m2.text_input("Or type a NEW Family Member (auto-saves):", placeholder="Leave blank if chosen above or none")
            f_rem = m3.text_input("Remarks", placeholder="Optional notes")

            if st.form_submit_button(f"💾 Save Entry for {st.session_state.active_entry_date}", use_container_width=True):
                final_var = var_new.strip() if var_new.strip() else var_sel
                final_vnd = vnd_new.strip() if vnd_new.strip() else ("" if vnd_sel.startswith("—") else vnd_sel)
                final_fam = fam_new.strip() if fam_new.strip() else ("" if fam_sel.startswith("—") else fam_sel)

                if not final_var:
                    st.error("Please select a saved Expense Variable or type a new Variable name.")
                elif f_quoted == 0 and f_paid == 0:
                    st.error("Please enter a Quoted Amount or an Amount Paid (both cannot be zero).")
                else:
                    try:
                        tid = eng.add_transaction(
                            st.session_state.active_entry_date, final_var, final_vnd,
                            f_details, f_quoted, f_paid, f_mode, f_sub, final_fam, f_rem,
                            excel_path=excel_path
                        )
                        set_flash("success", f"Saved **{tid}** ({st.session_state.active_entry_date} | {final_var}).")
                        st.rerun()
                    except PermissionError:
                        st.error("⚠️ Close your Excel workbook first so Python can save your entry.")

        st.markdown("### Input Records Ledger")
        if len(df_txn) == 0:
            st.caption("No transactions logged yet.")
        else:
            show_cols = [c for c in df_txn.columns if c != "_ExcelRow"]
            st.dataframe(df_txn[show_cols].sort_values(["Date", "Txn ID"], ascending=[False, False]), use_container_width=True, hide_index=True)
            render_txn_edit_panel(df_txn, key_prefix="tab_input", title="✏️ Edit Any Transaction Entry")
            render_txn_delete_panel(df_txn, key_prefix="tab_input", title="🗑️ Delete Any Transaction Entry or Undo")

# ==============================================================================
# TAB 2: DATE-WISE TRACKER (EDIT + DELETE)
# ==============================================================================
with tab_daily:
    st.subheader("Date-Wise Financial Rollup")
    if len(daily_df) == 0:
        st.info("No transactions logged yet.")
    else:
        st.dataframe(
            daily_df.sort_values("Date", ascending=False).style.format({
                "Total_Quoted": "₹{:,.2f}", "Total_Paid": "₹{:,.2f}",
                "Online_Paid": "₹{:,.2f}", "Offline_Paid": "₹{:,.2f}",
                "Daily_Net_Due": "₹{:,.2f}", "Cumulative_Quoted": "₹{:,.2f}",
                "Cumulative_Paid": "₹{:,.2f}", "Cumulative_Net_Due": "₹{:,.2f}"
            }),
            use_container_width=True, hide_index=True
        )
        st.markdown("---")
        st.markdown("### Inspect, Edit, or Delete Entries for a Specific Date")
        avail_dates = sorted(df_txn["Date"].dt.strftime("%Y-%m-%d").unique(), reverse=True)
        sel_date = st.selectbox("Choose Date:", avail_dates)
        day_txns = df_txn[df_txn["Date"].dt.strftime("%Y-%m-%d") == sel_date]
        d1, d2, d3, d4 = st.columns(4)
        d1.metric("Day Transactions", len(day_txns))
        d2.metric("Day Quoted", f"₹{day_txns['Quoted Amount (₹)'].sum():,.2f}")
        d3.metric("Day Paid", f"₹{day_txns['Amount Paid (₹)'].sum():,.2f}")
        d4.metric("Day Net Due", f"₹{day_txns['Txn Due / Balance (₹)'].sum():,.2f}")
        st.dataframe(day_txns.drop(columns=["_ExcelRow"], errors="ignore"), use_container_width=True, hide_index=True)
        render_txn_edit_panel(day_txns, key_prefix="tab_daily", title=f"✏️ Edit Any Entry from {sel_date}")
        render_txn_delete_panel(day_txns, key_prefix="tab_daily", title=f"🗑️ Delete Entries from {sel_date} or Undo")

# ==============================================================================
# TAB 3: VARIABLE & VENDOR ACCOUNTS (EDIT + DELETE)
# ==============================================================================
with tab_accounts:
    acc_mode = st.radio(
        "View Accounts By:",
        ["Expense Variable Accounts", "Vendor / Person Accounts (Optional)"],
        horizontal=True
    )
    if len(df_txn) == 0:
        st.info("No account activity yet.")
    elif acc_mode == "Expense Variable Accounts":
        st.subheader("All Expense Variable Accounts (Quoted vs Paid vs Due)")
        st.dataframe(
            var_df.style.format({
                "Total_Quoted": "₹{:,.2f}", "Total_Paid": "₹{:,.2f}",
                "Online_Paid": "₹{:,.2f}", "Offline_Paid": "₹{:,.2f}",
                "Net_Due": "₹{:,.2f}", "Share_%": "{:.1f}%"
            }),
            use_container_width=True, hide_index=True
        )
        st.markdown("---")
        sel_var = st.selectbox("Open Individual Statement for Variable:", var_df["Expense Variable"].tolist())
        sub = df_txn[df_txn["Expense Variable"] == sel_var].sort_values("Date").copy()
        sub["Running_Due_₹"] = (sub["Quoted Amount (₹)"] - sub["Amount Paid (₹)"]).cumsum()
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Total Quoted", f"₹{sub['Quoted Amount (₹)'].sum():,.2f}")
        c2.metric("Total Paid", f"₹{sub['Amount Paid (₹)'].sum():,.2f}")
        c3.metric("Net Due", f"₹{(sub['Quoted Amount (₹)'].sum() - sub['Amount Paid (₹)'].sum()):,.2f}")
        c4.metric("Entries", len(sub))
        st.dataframe(sub.drop(columns=["_ExcelRow"], errors="ignore"), use_container_width=True, hide_index=True)
        render_txn_edit_panel(sub, key_prefix="tab_acc_var", title=f"✏️ Edit Any Entry in '{sel_var}'")
        render_txn_delete_panel(sub, key_prefix="tab_acc_var", title=f"🗑️ Delete Entries from '{sel_var}' or Undo")
    else:
        st.subheader("Vendor / Person Accounts (Includes 'Direct / No Vendor')")
        st.dataframe(
            vend_df.style.format({
                "Total_Quoted": "₹{:,.2f}", "Total_Paid": "₹{:,.2f}",
                "Online_Paid": "₹{:,.2f}", "Offline_Paid": "₹{:,.2f}",
                "Net_Due": "₹{:,.2f}"
            }),
            use_container_width=True, hide_index=True
        )
        st.markdown("---")
        sel_vnd = st.selectbox("Open Individual Statement for Vendor / Person:", vend_df["Vendor / Person"].tolist())
        sub = df_txn[df_txn["Vendor / Person"] == sel_vnd].sort_values("Date").copy()
        sub["Running_Due_₹"] = (sub["Quoted Amount (₹)"] - sub["Amount Paid (₹)"]).cumsum()
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Total Quoted", f"₹{sub['Quoted Amount (₹)'].sum():,.2f}")
        c2.metric("Total Paid", f"₹{sub['Amount Paid (₹)'].sum():,.2f}")
        c3.metric("Net Due", f"₹{(sub['Quoted Amount (₹)'].sum() - sub['Amount Paid (₹)'].sum()):,.2f}")
        c4.metric("Entries", len(sub))
        st.dataframe(sub.drop(columns=["_ExcelRow"], errors="ignore"), use_container_width=True, hide_index=True)
        render_txn_edit_panel(sub, key_prefix="tab_acc_vnd", title=f"✏️ Edit Any Entry in '{sel_vnd}'")
        render_txn_delete_panel(sub, key_prefix="tab_acc_vnd", title=f"🗑️ Delete Entries from '{sel_vnd}' or Undo")

# ==============================================================================
# TAB 4: FAMILY FUNDING (ADD + EDIT + DELETE)
# ==============================================================================
with tab_fund:
    if IS_ADMIN:
        st.subheader("Record Family Capital Contribution")
        with st.form("family_fund_form", clear_on_submit=True):
            fc1, fc2, fc3 = st.columns(3)
            fd_dt = fc1.date_input("Date", value=date.today())
            if family_members:
                fd_mem_sel = fc2.selectbox("Choose Saved Family Member", family_members)
            else:
                fd_mem_sel = ""
                fc2.caption("No saved family members yet — type a name below.")
            fd_mem_new = fc2.text_input("Or type a NEW Family Member (auto-saves):", placeholder="Leave blank if chosen above")
            fd_amt = fc3.number_input("Amount Contributed (₹)", min_value=0.0, value=0.0, step=1000.0)

            fc4, fc5, fc6 = st.columns(3)
            fd_mode = fc4.selectbox("Mode", ["Online", "Offline"])
            fd_ref = fc5.text_input("Reference / Bank")
            fd_rem = fc6.text_input("Remarks")

            if st.form_submit_button("💾 Record Contribution", use_container_width=True):
                final_mem = fd_mem_new.strip() if fd_mem_new.strip() else fd_mem_sel
                if not final_mem:
                    st.error("Please choose a saved family member or type a new name.")
                elif fd_amt <= 0:
                    st.error("Please enter an amount greater than 0.")
                else:
                    try:
                        fid = eng.add_family_funding(fd_dt, final_mem, fd_amt, fd_mode, fd_ref, fd_rem, excel_path=excel_path)
                        set_flash("success", f"Recorded **{fid}**: **{final_mem}** contributed ₹{fd_amt:,.2f}.")
                        st.rerun()
                    except PermissionError:
                        st.error("⚠️ Close your Excel workbook first.")

    st.markdown("### Custom Family Funding Summary")
    if len(fam_df) == 0:
        st.caption("No family members or contributions logged yet.")
    else:
        st.dataframe(
            fam_df.style.format({
                "Total_Contributed": "₹{:,.2f}",
                "Direct_Site_Paid": "₹{:,.2f}",
                "Share_%": "{:.1f}%"
            }),
            use_container_width=True, hide_index=True
        )

    if len(df_fund) > 0:
        st.markdown("### Contribution History")
        st.dataframe(df_fund.drop(columns=["_ExcelRow"], errors="ignore").sort_values("Date", ascending=False), use_container_width=True, hide_index=True)
        render_funding_edit_panel(df_fund, key_prefix="tab_fund", title="✏️ Edit Any Funding Entry")
        render_funding_delete_panel(df_fund, key_prefix="tab_fund", title="🗑️ Delete Any Funding Entry or Undo")

# ==============================================================================
# TAB 5: MANAGE SAVED LISTS (ADD + FULL EDIT NAME & TAG + DELETE)
# ==============================================================================
if tab_setup is not None:
    with tab_setup:
        st.subheader("Manage Saved Lists (Add, Edit Name/Role, or Delete)")
        col_s1, col_s2, col_s3 = st.columns(3)

        with col_s1:
            st.markdown("### 🧱 Expense Variables")
            with st.form("add_var_form", clear_on_submit=True):
                v_nm = st.text_input("Add Variable Name", placeholder="e.g., Bricks, Cement, Labor")
                v_tag = st.text_input("Group / Tag (Optional)")
                if st.form_submit_button("➕ Save Variable", use_container_width=True):
                    if v_nm.strip():
                        try:
                            ok, msg = eng.add_variable(v_nm.strip(), v_tag, excel_path=excel_path)
                            set_flash("success" if ok else "warning", msg)
                            st.rerun()
                        except PermissionError:
                            st.error("Close Excel first.")
            if variables_list:
                st.write(f"**Saved ({len(variables_list)}):**", ", ".join(variables_list))
                with st.expander("✏️ Edit / Delete Variable"):
                    sel_v = st.selectbox("Choose Variable:", variables_list, key="ed_v_sel")
                    new_v = st.text_input("Edit Name:", value=sel_v, key=f"ed_v_txt_{sel_v}")
                    new_vt = st.text_input("Edit Group / Tag:", value=var_tags.get(sel_v, ""), key=f"ed_vt_txt_{sel_v}")
                    b1, b2 = st.columns(2)
                    if b1.button("💾 Save Edit", key="ren_v_btn", use_container_width=True):
                        try:
                            ok, msg = eng.edit_registered_entity("variable", sel_v, new_v, new_vt, excel_path=excel_path)
                            set_flash("success" if ok else "warning", msg)
                            st.rerun()
                        except PermissionError:
                            st.error("Close Excel first.")
                    if b2.button("🗑️ Delete", key="del_v_btn", use_container_width=True):
                        try:
                            eng.remove_registered_entity("Variable_Accounts", sel_v, 44, excel_path=excel_path)
                            set_flash("warning", f"Removed variable '{sel_v}'.")
                            st.rerun()
                        except PermissionError:
                            st.error("Close Excel first.")
            else:
                st.caption("No variables saved yet.")

        with col_s2:
            st.markdown("### 👤 Vendors / People (Optional)")
            with st.form("add_vnd_form", clear_on_submit=True):
                vn_nm = st.text_input("Add Vendor / Person Name", placeholder="e.g., Balaji Kiln")
                vn_var = st.text_input("Role / Linked Variable (Optional)")
                if st.form_submit_button("➕ Save Vendor", use_container_width=True):
                    if vn_nm.strip():
                        try:
                            ok, msg = eng.add_vendor(vn_nm.strip(), vn_var, excel_path=excel_path)
                            set_flash("success" if ok else "warning", msg)
                            st.rerun()
                        except PermissionError:
                            st.error("Close Excel first.")
            if vendors_list:
                st.write(f"**Saved ({len(vendors_list)}):**", ", ".join(vendors_list))
                with st.expander("✏️ Edit / Delete Vendor"):
                    sel_vn = st.selectbox("Choose Vendor:", vendors_list, key="ed_vn_sel")
                    new_vn = st.text_input("Edit Name:", value=sel_vn, key=f"ed_vn_txt_{sel_vn}")
                    new_vnt = st.text_input("Edit Role / Linked Variable:", value=vnd_tags.get(sel_vn, ""), key=f"ed_vnt_txt_{sel_vn}")
                    b1, b2 = st.columns(2)
                    if b1.button("💾 Save Edit", key="ren_vn_btn", use_container_width=True):
                        try:
                            ok, msg = eng.edit_registered_entity("vendor", sel_vn, new_vn, new_vnt, excel_path=excel_path)
                            set_flash("success" if ok else "warning", msg)
                            st.rerun()
                        except PermissionError:
                            st.error("Close Excel first.")
                    if b2.button("🗑️ Delete", key="del_vn_btn", use_container_width=True):
                        try:
                            eng.remove_registered_entity("Vendor_Accounts", sel_vn, 44, excel_path=excel_path)
                            set_flash("warning", f"Removed vendor '{sel_vn}'.")
                            st.rerun()
                        except PermissionError:
                            st.error("Close Excel first.")
            else:
                st.caption("No vendors saved yet (optional).")

        with col_s3:
            st.markdown("### 👨‍👩‍👦‍👦 Family Members")
            with st.form("add_fam_form", clear_on_submit=True):
                fm_nm = st.text_input("Add Family Member Name", placeholder="e.g., Papa, Mummy")
                fm_rel = st.text_input("Relation / Role (Optional)")
                if st.form_submit_button("➕ Save Family Member", use_container_width=True):
                    if fm_nm.strip():
                        try:
                            ok, msg = eng.add_family_member(fm_nm.strip(), fm_rel, excel_path=excel_path)
                            set_flash("success" if ok else "warning", msg)
                            st.rerun()
                        except PermissionError:
                            st.error("Close Excel first.")
            if family_members:
                st.write(f"**Saved ({len(family_members)}):**", ", ".join(family_members))
                with st.expander("✏️ Edit / Delete Family Member"):
                    sel_fm = st.selectbox("Choose Member:", family_members, key="ed_fm_sel")
                    new_fm = st.text_input("Edit Name:", value=sel_fm, key=f"ed_fm_txt_{sel_fm}")
                    new_fmt = st.text_input("Edit Relation / Role:", value=fam_tags.get(sel_fm, ""), key=f"ed_fmt_txt_{sel_fm}")
                    b1, b2 = st.columns(2)
                    if b1.button("💾 Save Edit", key="ren_fm_btn", use_container_width=True):
                        try:
                            ok, msg = eng.edit_registered_entity("family", sel_fm, new_fm, new_fmt, excel_path=excel_path)
                            set_flash("success" if ok else "warning", msg)
                            st.rerun()
                        except PermissionError:
                            st.error("Close Excel first.")
                    if b2.button("🗑️ Delete", key="del_fm_btn", use_container_width=True):
                        try:
                            eng.remove_registered_entity("Family_Accounts", sel_fm, 24, excel_path=excel_path)
                            set_flash("warning", f"Removed family member '{sel_fm}'.")
                            st.rerun()
                        except PermissionError:
                            st.error("Close Excel first.")
            else:
                st.caption("No family members saved yet.")

# ==============================================================================
# TAB 6: EXECUTIVE DASHBOARD (CHARTS + DIRECT EDIT & DELETE CONTROLS)
# ==============================================================================
with tab_dash:
    tot_q = float(df_txn["Quoted Amount (₹)"].sum()) if len(df_txn) else 0.0
    tot_p = float(df_txn["Amount Paid (₹)"].sum()) if len(df_txn) else 0.0
    tot_d = tot_q - tot_p
    tot_f = float(df_fund["Amount Contributed (₹)"].sum()) if len(df_fund) else 0.0
    cash_hand = tot_f - tot_p
    on_p  = float(df_txn[df_txn["Payment Mode"] == "Online"]["Amount Paid (₹)"].sum()) if len(df_txn) else 0.0
    off_p = float(df_txn[df_txn["Payment Mode"] == "Offline"]["Amount Paid (₹)"].sum()) if len(df_txn) else 0.0
    paid_pct = (tot_p / tot_q * 100.0) if tot_q > 0 else 0.0

    k1, k2, k3, k4, k5 = st.columns(5)
    k1.markdown(f'<div class="kpi-card"><div class="kpi-label">Total Quoted Spend</div><div class="kpi-val">₹{tot_q:,.0f}</div><div class="kpi-sub">{len(df_txn)} records logged</div></div>', unsafe_allow_html=True)
    k2.markdown(f'<div class="kpi-card teal"><div class="kpi-label">Total Paid Till Date</div><div class="kpi-val">₹{tot_p:,.0f}</div><div class="kpi-sub">{paid_pct:.1f}% of quoted settled</div></div>', unsafe_allow_html=True)
    k3.markdown(f'<div class="kpi-card amber"><div class="kpi-label">Total Net Due</div><div class="kpi-val">₹{tot_d:,.0f}</div><div class="kpi-sub">{int((vend_df["Net_Due"]>0).sum()) if len(vend_df) else 0} accounts with due</div></div>', unsafe_allow_html=True)
    k4.markdown(f'<div class="kpi-card purple"><div class="kpi-label">Family Funding Pool</div><div class="kpi-val">₹{tot_f:,.0f}</div><div class="kpi-sub">{len(fam_df)} contributors | {len(df_fund)} entries</div></div>', unsafe_allow_html=True)
    k5.markdown(f'<div class="kpi-card emerald"><div class="kpi-label">Cash in Hand</div><div class="kpi-val">₹{cash_hand:,.0f}</div><div class="kpi-sub">Online ₹{on_p:,.0f} | Cash ₹{off_p:,.0f}</div></div>', unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)

    if len(df_txn) == 0 and len(df_fund) == 0:
        st.info("✨ Your Executive Dashboard is ready. Log entries in **➕ Daily Input** to view interactive charts here.")
    else:
        r1c1, r1c2 = st.columns(2)
        with r1c1:
            st.markdown("#### 📅 Date-Wise: Quoted vs Paid")
            if len(daily_df) > 0:
                daily_melt = daily_df.melt(id_vars=["Date"], value_vars=["Total_Quoted", "Total_Paid"], var_name="Metric", value_name="Amount")
                daily_melt["DateStr"] = daily_melt["Date"].dt.strftime("%Y-%m-%d")
                ch_daily = alt.Chart(daily_melt).mark_bar(cornerRadiusTopLeft=4, cornerRadiusTopRight=4).encode(
                    x=alt.X("DateStr:N", title="Date"),
                    y=alt.Y("Amount:Q", title="Amount (₹)"),
                    color=alt.Color("Metric:N", scale=alt.Scale(domain=["Total_Quoted", "Total_Paid"], range=["#0369A1", "#0F766E"])),
                    xOffset="Metric:N",
                    tooltip=["DateStr", "Metric", alt.Tooltip("Amount:Q", format=",.2f")]
                ).properties(height=300)
                st.altair_chart(ch_daily, use_container_width=True)

        with r1c2:
            st.markdown("#### 📈 Cumulative Spend vs Outstanding Due")
            if len(daily_df) > 0:
                cum_melt = daily_df.melt(id_vars=["Date"], value_vars=["Cumulative_Quoted", "Cumulative_Paid", "Cumulative_Net_Due"], var_name="Series", value_name="Amount")
                ch_cum = alt.Chart(cum_melt).mark_line(point=True, strokeWidth=3).encode(
                    x=alt.X("Date:T", title="Date"),
                    y=alt.Y("Amount:Q", title="Cumulative (₹)"),
                    color=alt.Color("Series:N", scale=alt.Scale(domain=["Cumulative_Quoted", "Cumulative_Paid", "Cumulative_Net_Due"], range=["#0369A1", "#047857", "#B45309"])),
                    tooltip=[alt.Tooltip("Date:T", format="%Y-%m-%d"), "Series", alt.Tooltip("Amount:Q", format=",.2f")]
                ).properties(height=300)
                st.altair_chart(ch_cum, use_container_width=True)

        r2c1, r2c2 = st.columns([1.35, 1])
        with r2c1:
            st.markdown("#### 🧱 Expense Variables: Paid vs Net Due")
            if len(var_df) > 0:
                v_melt = var_df.melt(id_vars=["Expense Variable"], value_vars=["Total_Paid", "Net_Due"], var_name="Status", value_name="Amount")
                ch_var = alt.Chart(v_melt).mark_bar(cornerRadiusEnd=4).encode(
                    y=alt.Y("Expense Variable:N", sort="-x", title=None),
                    x=alt.X("Amount:Q", title="Amount (₹)"),
                    color=alt.Color("Status:N", scale=alt.Scale(domain=["Total_Paid", "Net_Due"], range=["#0F766E", "#DC2626"])),
                    tooltip=["Expense Variable", "Status", alt.Tooltip("Amount:Q", format=",.2f")]
                ).properties(height=300)
                st.altair_chart(ch_var, use_container_width=True)

        with r2c2:
            st.markdown("#### 👨‍👩‍👦‍👦 Custom Family Funding Split")
            if tot_f > 0 and len(fam_df) > 0:
                ch_fam = alt.Chart(fam_df[fam_df["Total_Contributed"] > 0]).mark_arc(innerRadius=55, outerRadius=105).encode(
                    theta=alt.Theta("Total_Contributed:Q"),
                    color=alt.Color("Family Member:N", scale=alt.Scale(scheme="tableau10")),
                    tooltip=["Family Member", alt.Tooltip("Total_Contributed:Q", format=",.2f"), alt.Tooltip("Share_%:Q", format=".1f")]
                ).properties(height=300)
                st.altair_chart(ch_fam, use_container_width=True)
            else:
                st.caption("No family funding recorded yet.")

        r3c1, r3c2 = st.columns([1, 1.5])
        with r3c1:
            st.markdown("#### 💳 Online vs Offline Payment Split")
            if tot_p > 0:
                mode_df = pd.DataFrame({"Mode": ["Online", "Offline"], "Paid": [on_p, off_p]})
                ch_mode = alt.Chart(mode_df).mark_arc(innerRadius=45, outerRadius=90).encode(
                    theta="Paid:Q",
                    color=alt.Color("Mode:N", scale=alt.Scale(domain=["Online", "Offline"], range=["#0284C7", "#475569"])),
                    tooltip=["Mode", alt.Tooltip("Paid:Q", format=",.2f")]
                ).properties(height=240)
                st.altair_chart(ch_mode, use_container_width=True)
            else:
                st.caption("No payments logged yet.")

        with r3c2:
            st.markdown("#### 👤 Vendor / Person Dues Monitor")
            if len(vend_df) > 0:
                st.dataframe(
                    vend_df[["Vendor / Person", "Total_Quoted", "Total_Paid", "Net_Due", "Status"]].style.format({
                        "Total_Quoted": "₹{:,.0f}", "Total_Paid": "₹{:,.0f}", "Net_Due": "₹{:,.0f}"
                    }),
                    use_container_width=True, hide_index=True
                )

        if IS_ADMIN:
            st.markdown("---")
            st.markdown("#### 🛠️ Edit or Delete Any Entry Directly from Dashboard")
            em1, em2 = st.columns(2)
            with em1:
                render_txn_edit_panel(df_txn, key_prefix="tab_dash_txn", title="✏️ Edit Any Transaction")
                render_txn_delete_panel(df_txn, key_prefix="tab_dash_txn", title="🗑️ Delete Any Transaction or Undo")
            with em2:
                render_funding_edit_panel(df_fund, key_prefix="tab_dash_fnd", title="✏️ Edit Any Funding Entry")
                render_funding_delete_panel(df_fund, key_prefix="tab_dash_fnd", title="🗑️ Delete Any Funding Entry or Undo")
