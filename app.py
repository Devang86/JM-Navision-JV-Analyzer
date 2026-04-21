"""
KKC & Associates LLP — JM Navision JV Testing Tool
===================================================
Automated JV / Daybook analysis for SA 240 compliance.
Entity: JM Financial Services Limited (JMFSL)
Framework: Streamlit | Excel: openpyxl | PDF: ReportLab

Usage:
    streamlit run app.py
"""

import streamlit as st
import pandas as pd
import traceback
from io import BytesIO
from datetime import datetime
import calendar
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.colors import HexColor
from reportlab.lib.units import inch
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_JUSTIFY
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
    PageBreak, HRFlowable, KeepTogether,
)

# ═══════════════════════════════════════════════════════════════════════════════
# SECTION A — CONSTANTS & KKC BRANDING
# ═══════════════════════════════════════════════════════════════════════════════

KKC_GREEN = "#7CB542"
KKC_GREEN_DARK = "#5E9A2A"
KKC_GREY = "#808285"
KKC_DARK = "#1E2328"

# openpyxl hex (no #)
XL_GREEN = "7CB542"
XL_GREY = "808285"
XL_WHITE = "FFFFFF"
XL_BLACK = "000000"
XL_LIGHT_GREEN = "E8F5D8"
XL_LIGHT_RED = "FDE8E8"
XL_RED = "FF0000"

HEADER_FILL = PatternFill(start_color=XL_GREEN, end_color=XL_GREEN, fill_type="solid")
HEADER_FONT = Font(name="Source Sans Pro", bold=True, color=XL_WHITE, size=11)
BODY_FONT = Font(name="Source Sans Pro", size=10, color=XL_BLACK)
BOLD_FONT = Font(name="Source Sans Pro", size=10, bold=True, color=XL_BLACK)
TITLE_FONT = Font(name="Source Sans Pro", size=14, bold=True, color=XL_GREEN)
SUBTITLE_FONT = Font(name="Source Sans Pro", size=11, bold=True, color=XL_GREY)
RED_FONT = Font(name="Source Sans Pro", size=10, color=XL_RED, bold=True)
GREEN_FONT = Font(name="Source Sans Pro", size=10, color=XL_GREEN, bold=True)
ALT_FILL = PatternFill(start_color=XL_LIGHT_GREEN, end_color=XL_LIGHT_GREEN, fill_type="solid")
HIGH_RISK_FILL = PatternFill(start_color=XL_LIGHT_RED, end_color=XL_LIGHT_RED, fill_type="solid")
THIN_BORDER = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin"),
)
WRAP_ALIGN = Alignment(horizontal="left", vertical="top", wrap_text=True)
CENTER_ALIGN = Alignment(horizontal="center", vertical="center", wrap_text=True)

NUM_FMT_INR = '#,##,##0'
DATE_FMT = 'DD-MMM-YYYY'

INDIAN_HOLIDAYS_2025 = {
    datetime(2025, 4, 14).date(): "Ambedkar Jayanti",
    datetime(2025, 4, 18).date(): "Good Friday",
    datetime(2025, 5, 1).date(): "Maharashtra Day",
    datetime(2025, 5, 12).date(): "Buddha Purnima",
    datetime(2025, 6, 27).date(): "Eid-ul-Adha (Bakri Eid)",
}

DISPLAY_COLS = [
    "Posting Date", "Voucher No.", "G/L Account No.", "Description",
    "Debit Amount", "Credit Amount", "Common Narration", "Narration",
    "Entry User ID", "User ID", "Entry No.",
]

# ═══════════════════════════════════════════════════════════════════════════════
# SECTION B — STREAMLIT PAGE CONFIG & CSS
# ═══════════════════════════════════════════════════════════════════════════════

st.set_page_config(
    page_title="JM Navision JV Testing Tool",
    page_icon="\U0001f4ca",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Source+Sans+Pro:wght@300;400;600;700&display=swap');
html, body, [class*="css"] { font-family: 'Source Sans Pro', 'Segoe UI', Arial, sans-serif; }
.kkc-header {
    background: linear-gradient(135deg, #7CB542 0%, #5E9A2A 100%);
    padding: 18px 32px; border-radius: 8px; margin-bottom: 24px;
    display: flex; justify-content: space-between; align-items: center;
}
.kkc-header-left h1 { color: white; font-size: 22px; margin: 0; font-weight: 700; }
.kkc-header-left p  { color: rgba(255,255,255,0.85); font-size: 13px; margin: 2px 0 0 0; }
.kkc-header-right   { color: white; text-align: right; font-size: 13px; }
.kkc-header-right b { font-size: 15px; }
.metric-card {
    background: white; border: 1px solid #e0e0e0; border-radius: 8px;
    padding: 14px 16px; text-align: center;
}
.metric-card h4 { font-size: 13px; color: #808285; margin: 0 0 6px 0; }
.metric-card .val { font-size: 22px; font-weight: 700; }
.flag-green  .val { color: #2E7D32; }
.flag-amber  .val { color: #E65100; }
.flag-red    .val { color: #B71C1C; }
.kkc-footer {
    text-align: center; color: #808285; font-size: 12px;
    border-top: 1px solid #e0e0e0; padding: 12px 0; margin-top: 40px;
}
</style>
""", unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════════════════════════════
# SECTION C — DATA LOADING
# ═══════════════════════════════════════════════════════════════════════════════

import re

# Canonical names → list of aliases (also matched in a fuzzy/normalised form)
_COLUMN_ALIASES = {
    "Voucher No.": ["Voucher No", "Voucher Number", "Document No.", "Document No", "Document Number", "Vch No", "Vch No."],
    "Posting Date": ["Posting_Date", "Post Date", "Date", "Transaction Date", "Txn Date"],
    "G/L Account No.": ["G/L Account No", "GL Account No.", "GL Account No", "GL Account Number", "Account No.", "Account No", "G/L Account Number"],
    "Debit Amount": ["Debit", "Dr Amount", "Dr. Amount", "Debit Amt", "Dr"],
    "Credit Amount": ["Credit", "Cr Amount", "Cr. Amount", "Credit Amt", "Cr"],
    "Entry No.": ["Entry No", "Entry Number", "Sr No", "Sr. No."],
    "Entry User ID": ["Entry User", "Created By", "Maker", "Entered By"],
    "User ID": ["Posted By", "Checker", "Approved By"],
    "Common Narration": ["Header Narration", "Description Common"],
    "Narration": ["Line Narration", "Remarks"],
    "Description": ["Desc", "Line Description"],
}


def _canon_key(s):
    """Collapse to lowercase alphanumerics only — handles stray spaces,
    non-breaking spaces, punctuation variants, case differences."""
    return re.sub(r"[^a-z0-9]", "", str(s).lower())


def _normalise_columns(df):
    # Clean raw column labels first: replace non-breaking spaces, collapse whitespace
    df.columns = [re.sub(r"\s+", " ", str(c).replace("\xa0", " ")).strip() for c in df.columns]

    canon_to_actual = {_canon_key(c): c for c in df.columns}
    rename_map = {}
    for canonical, aliases in _COLUMN_ALIASES.items():
        if canonical in df.columns:
            continue
        candidates = [canonical] + aliases
        for alt in candidates:
            actual = canon_to_actual.get(_canon_key(alt))
            if actual and actual != canonical and actual not in rename_map.values():
                rename_map[actual] = canonical
                break
    if rename_map:
        df = df.rename(columns=rename_map)
    return df


def _load_single(uploaded_file):
    df = pd.read_excel(uploaded_file, sheet_name=0)
    df = _normalise_columns(df)
    if "Posting Date" in df.columns:
        df["Posting Date"] = pd.to_datetime(df["Posting Date"], errors="coerce")
    for c in ["Debit Amount", "Credit Amount", "Amount"]:
        if c in df.columns:
            df[c] = pd.to_numeric(df[c], errors="coerce").fillna(0)
    for c in ["Common Narration", "Narration"]:
        if c in df.columns:
            df[c] = df[c].fillna("").astype(str).str.strip()
    for c in ["Entry User ID", "User ID"]:
        if c in df.columns:
            df[c] = df[c].fillna("").astype(str).str.strip()
    if "Entry No." in df.columns:
        df["Entry No."] = pd.to_numeric(df["Entry No."], errors="coerce")
    if "Posting Date" in df.columns:
        df = df.dropna(subset=["Posting Date"])
    df["_Source File"] = getattr(uploaded_file, "name", "uploaded.xlsx")
    return df


def load_daybook(uploaded_files):
    if not isinstance(uploaded_files, (list, tuple)):
        uploaded_files = [uploaded_files]
    frames = [_load_single(f) for f in uploaded_files]
    df = pd.concat(frames, ignore_index=True)
    required = ["Voucher No.", "Posting Date", "Debit Amount", "Credit Amount"]
    missing = [c for c in required if c not in df.columns]
    if missing:
        raise KeyError(
            "Missing required column(s): "
            + ", ".join(missing)
            + ". Columns detected in file(s): "
            + " | ".join(df.columns.astype(str))
        )
    return df


def _flag_df(df, flag_col="Flag Reason"):
    """Return a copy with display columns + flag reason."""
    cols = [c for c in DISPLAY_COLS if c in df.columns]
    if flag_col in df.columns:
        cols.append(flag_col)
    return df[cols].copy()


# ═══════════════════════════════════════════════════════════════════════════════
# SECTION D — 10 TEST FUNCTIONS
# ═══════════════════════════════════════════════════════════════════════════════

def test_weekend_holiday(df):
    d = df.copy()
    d["_dow"] = d["Posting Date"].dt.weekday
    d["_date"] = d["Posting Date"].dt.date
    reasons = []
    for _, row in d.iterrows():
        dow = row["_dow"]
        dt = row["_date"]
        if dt in INDIAN_HOLIDAYS_2025:
            reasons.append(f"Public Holiday: {INDIAN_HOLIDAYS_2025[dt]}")
        elif dow == 5:
            reasons.append("Weekend (Saturday)")
        elif dow == 6:
            reasons.append("Weekend (Sunday)")
        else:
            reasons.append("")
    d["Flag Reason"] = reasons
    flagged = d[d["Flag Reason"] != ""].copy()
    return {
        "test_id": "T1", "test_name": "Weekend / Holiday Entries",
        "description": "Entries posted on weekends (Saturday/Sunday) or Indian public holidays. Entries on non-business days may indicate unauthorised access or override of normal controls.",
        "sa_reference": "SA 240, Para 32(a)(i) & A29 — Fraud risk indicators include entries at unusual times",
        "methodology": "The tool checked the day-of-week for every Posting Date. Saturdays, Sundays, and dates matching the Indian public holiday calendar (Ambedkar Jayanti, Good Friday, Maharashtra Day, Buddha Purnima, Eid-ul-Adha) were flagged.",
        "action_items": [
            "Obtain explanation from management for entries posted on non-business days.",
            "Verify whether these represent legitimate batch/catch-up entries or indicate unauthorised access.",
            "Inspect system access logs for the flagged dates to confirm user activity.",
        ],
        "priority": "Medium",
        "flagged": _flag_df(flagged),
        "total_tested": len(df),
    }


def test_round_amounts(df, threshold=1000000):
    d = df.copy()
    max_amt = d[["Debit Amount", "Credit Amount"]].max(axis=1)
    is_round = (max_amt % 100000 == 0) & (max_amt >= threshold)
    d["Flag Reason"] = ""
    d.loc[is_round, "Flag Reason"] = d.loc[is_round].apply(
        lambda r: f"Round amount: Rs. {max(r['Debit Amount'], r['Credit Amount']):,.0f}", axis=1
    )
    flagged = d[d["Flag Reason"] != ""].copy()
    return {
        "test_id": "T2", "test_name": "Round Amount Entries",
        "description": "Entries where the debit or credit amount is a round multiple of Rs. 1,00,000 and exceeds the threshold. Round amounts in provisions and accruals may indicate insufficient computation or management bias.",
        "sa_reference": "SA 240, Para A29 & SA 500, Para A31 — Management bias indicators in estimates",
        "methodology": f"The tool checked whether the larger of Debit/Credit Amount is an exact multiple of Rs. 1,00,000 and exceeds Rs. {threshold:,.0f}. Such entries were flagged as potentially lacking detailed underlying computation.",
        "action_items": [
            "For each round-amount entry, verify the underlying computation or invoice.",
            "Confirm whether the amount is contractually fixed or represents an estimate.",
            "Pay special attention to provisions and accruals with round amounts — these may indicate insufficient computation.",
        ],
        "priority": "Medium",
        "flagged": _flag_df(flagged),
        "total_tested": len(df),
    }


def test_period_end(df, window_days=3):
    d = df.copy()
    d["_date"] = d["Posting Date"].dt.date
    d["_month_end"] = d["Posting Date"].apply(
        lambda x: datetime(x.year, x.month, calendar.monthrange(x.year, x.month)[1]).date()
    )
    d["_days_to_end"] = (pd.to_datetime(d["_month_end"]) - pd.to_datetime(d["_date"])).dt.days
    d["Flag Reason"] = ""
    mask = d["_days_to_end"] <= window_days
    qtr_ends = [datetime(2025, 6, 30).date()]
    for idx in d[mask].index:
        me = d.loc[idx, "_month_end"]
        days = d.loc[idx, "_days_to_end"]
        if me in qtr_ends:
            d.loc[idx, "Flag Reason"] = f"Posted {days} day(s) before quarter-end ({me.strftime('%d %b %Y')})"
        else:
            d.loc[idx, "Flag Reason"] = f"Posted {days} day(s) before month-end ({me.strftime('%d %b %Y')})"
    flagged = d[d["Flag Reason"] != ""].copy()
    return {
        "test_id": "T3", "test_name": "Period-End Entries",
        "description": "Entries posted in the last few days of each month or quarter. Period-end entries may include window-dressing adjustments or entries to manipulate reported figures.",
        "sa_reference": "SA 240, Para 32(c) — Specifically requires testing journal entries at period-end; SA 330, Para 21",
        "methodology": f"The tool identified the last day of each month in the data. Any entry posted within {window_days} day(s) of month-end was flagged. Quarter-end dates (30 June 2025) are separately identified.",
        "action_items": [
            "Examine the business rationale for entries clustered at period-end.",
            "Verify whether these are routine accruals or adjusting entries.",
            "For quarter-end entries, check if they reverse in the subsequent period.",
            "Focus especially on entries posted on the last day of the quarter.",
        ],
        "priority": "Medium",
        "flagged": _flag_df(flagged),
        "total_tested": len(df),
    }


def test_high_value(df, materiality=10000000):
    d = df.copy()
    max_amt = d[["Debit Amount", "Credit Amount"]].max(axis=1)
    mask = max_amt > materiality
    d["Flag Reason"] = ""
    d.loc[mask, "Flag Reason"] = d.loc[mask].apply(
        lambda r: f"Amount Rs. {max(r['Debit Amount'], r['Credit Amount']):,.0f} exceeds materiality Rs. {materiality:,.0f}",
        axis=1,
    )
    flagged = d[d["Flag Reason"] != ""].copy()
    return {
        "test_id": "T4", "test_name": "High-Value Entries",
        "description": "Entries where the debit or credit amount exceeds the defined materiality threshold. High-value entries require more persuasive audit evidence and senior-level authorisation.",
        "sa_reference": "SA 330, Para 21 — Procedures responsive to assessed risks; SA 320, Para A13 — Materiality",
        "methodology": f"The tool compared the larger of Debit/Credit Amount against the materiality threshold of Rs. {materiality:,.0f}. All entries exceeding this threshold were flagged for detailed examination.",
        "action_items": [
            "Obtain supporting documentation (invoices, agreements, board resolutions) for each high-value entry.",
            "Verify authorisation levels — entries above materiality typically require senior management approval.",
            "Confirm the entry is recorded in the correct period and GL account.",
        ],
        "priority": "High",
        "flagged": _flag_df(flagged),
        "total_tested": len(df),
    }


def test_infrequent_users(df, freq_threshold=5):
    d = df.copy()
    user_counts = d["Entry User ID"].value_counts()
    infrequent = user_counts[user_counts < freq_threshold].index
    mask = d["Entry User ID"].isin(infrequent) & (d["Entry User ID"] != "")
    d["Flag Reason"] = ""
    d.loc[mask, "Flag Reason"] = d.loc[mask, "Entry User ID"].map(
        lambda u: f"User {u} posted only {user_counts.get(u, 0)} entries (threshold: {freq_threshold})"
    )
    flagged = d[d["Flag Reason"] != ""].copy()
    return {
        "test_id": "T5", "test_name": "Entries by Infrequent Users",
        "description": "Entries posted by users who have very few entries in the period. Infrequent posters may represent unauthorised access or entries by persons not normally involved in the process.",
        "sa_reference": "SA 240, Para 32(a)(ii) & A29 — Unusual activities by persons not normally involved; SA 315, Para A68",
        "methodology": f"The tool counted the total number of entries per Entry User ID. Users with fewer than {freq_threshold} entries in the entire dataset were flagged as infrequent posters.",
        "action_items": [
            "Verify whether the infrequent user had appropriate authorisation to post journal entries.",
            "Confirm the user's role and whether JE posting is part of their normal duties.",
            "Check if these entries were subsequently reviewed by a supervisor.",
        ],
        "priority": "Medium",
        "flagged": _flag_df(flagged),
        "total_tested": len(df),
    }


def test_no_narration(df, min_length=10):
    d = df.copy()
    combined_len = d["Common Narration"].str.len() + d["Narration"].str.len()
    both_blank = (d["Common Narration"] == "") & (d["Narration"] == "")
    too_short = (~both_blank) & (combined_len < min_length)
    d["Flag Reason"] = ""
    d.loc[both_blank, "Flag Reason"] = "No narration provided"
    d.loc[too_short, "Flag Reason"] = d.loc[too_short].apply(
        lambda r: f"Narration too short ({len(r['Common Narration']) + len(r['Narration'])} chars, minimum {min_length})",
        axis=1,
    )
    flagged = d[d["Flag Reason"] != ""].copy()
    return {
        "test_id": "T6", "test_name": "No / Insufficient Narration",
        "description": "Entries where both Common Narration and Narration are blank or the combined text is too short. Inadequate narration weakens the audit trail.",
        "sa_reference": "SA 230, Para 8 — Documentation requirements; SA 500, Para A5 — Sufficient appropriate audit evidence",
        "methodology": f"The tool checked both the 'Common Narration' and 'Narration' columns. Entries where both are blank, or where their combined length is less than {min_length} characters, were flagged.",
        "action_items": [
            "Request management to provide explanations for entries without adequate narration.",
            "Verify the nature and purpose of each flagged entry through supporting documents.",
            "Flag as a documentation deficiency in the management letter if the issue is pervasive.",
        ],
        "priority": "Medium",
        "flagged": _flag_df(flagged),
        "total_tested": len(df),
    }


def test_same_user(df):
    d = df.copy()
    entry_user = d["Entry User ID"].str.upper().str.strip()
    post_user = d["User ID"].str.upper().str.strip()
    mask = (entry_user == post_user) & (entry_user != "")
    d["Flag Reason"] = ""
    d.loc[mask, "Flag Reason"] = d.loc[mask, "Entry User ID"].map(
        lambda u: f"Same user {u} entered and posted the entry"
    )
    flagged = d[d["Flag Reason"] != ""].copy()
    return {
        "test_id": "T7", "test_name": "Same User Entered & Posted",
        "description": "Entries where the person who entered the journal entry is the same as the person who posted it. This may indicate a lack of segregation of duties (maker-checker control).",
        "sa_reference": "SA 315, Para A68 & Appendix 1 — Segregation of duties; SA 240, Para A29",
        "methodology": "The tool compared 'Entry User ID' and 'User ID' (case-insensitive). Entries where both match indicate the same person entered and approved the transaction, bypassing maker-checker controls.",
        "action_items": [
            "Evaluate whether the lack of segregation of duties in journal entry processing is a control deficiency.",
            "Discuss with management the system controls in place (e.g., maker-checker workflow in Navision).",
            "Consider whether this represents a significant deficiency to be communicated to Those Charged With Governance per SA 265.",
        ],
        "priority": "High",
        "flagged": _flag_df(flagged),
        "total_tested": len(df),
    }


def test_backdated(df):
    d = df.copy()
    d = d.sort_values("Entry No.").reset_index(drop=True)
    # pandas 2.x / numpy 2.x no longer allow direct astype(np.int64) on datetime64 — use view/subtract
    d["_post_ts"] = (d["Posting Date"] - pd.Timestamp("1970-01-01")) // pd.Timedelta("1s")
    d["_rolling_median"] = d["_post_ts"].rolling(window=100, min_periods=10, center=True).median()
    d["_expected_date"] = pd.to_datetime(d["_rolling_median"], unit="s", errors="coerce")
    d["_diff_days"] = (d["_expected_date"] - d["Posting Date"]).dt.days
    mask = d["_diff_days"] > 15
    d["Flag Reason"] = ""
    d.loc[mask, "Flag Reason"] = d.loc[mask].apply(
        lambda r: (
            f"Posting date {r['Posting Date'].strftime('%d %b %Y')} is "
            f"{int(r['_diff_days'])} days before expected sequence date "
            f"{r['_expected_date'].strftime('%d %b %Y') if pd.notna(r['_expected_date']) else 'N/A'}"
        ),
        axis=1,
    )
    flagged = d[d["Flag Reason"] != ""].copy()
    return {
        "test_id": "T8", "test_name": "Back-Dated Entries",
        "description": "Entries where the posting date is significantly earlier than what the entry sequence number suggests. Back-dated entries may indicate deliberate manipulation of the recording date.",
        "sa_reference": "SA 240, Para 32(a)(i) — Entries that appear to bypass normal controls",
        "methodology": "The tool sorted all entries by Entry No. (chronological sequence) and computed a rolling median of posting dates. Entries whose posting date is more than 15 days before the rolling median were flagged as potentially back-dated.",
        "action_items": [
            "Investigate the reason for back-dated posting with the concerned user.",
            "Verify whether the entry was recorded late (legitimate catch-up) or the posting date was deliberately set to an earlier period.",
            "Check if the back-dating affects period-end financial statements or cut-off.",
        ],
        "priority": "High",
        "flagged": _flag_df(flagged),
        "total_tested": len(df),
    }


def test_duplicates(df):
    d = df.copy()
    d["_date_str"] = d["Posting Date"].dt.strftime("%Y-%m-%d")
    group_cols = ["_date_str", "G/L Account No.", "Debit Amount", "Credit Amount"]
    d["_max_amt"] = d[["Debit Amount", "Credit Amount"]].max(axis=1)
    d = d[d["_max_amt"] > 0]
    dup_counts = d.groupby(group_cols).transform("size")
    mask = dup_counts > 1
    d["Flag Reason"] = ""
    d.loc[mask, "Flag Reason"] = d.loc[mask].apply(
        lambda r: (
            f"Duplicate: {int(dup_counts.loc[r.name])} entries with same date, "
            f"GL {r['G/L Account No.']}, "
            f"Dr Rs. {r['Debit Amount']:,.0f} / Cr Rs. {r['Credit Amount']:,.0f}"
        ),
        axis=1,
    )
    flagged = d[d["Flag Reason"] != ""].copy()
    return {
        "test_id": "T9", "test_name": "Duplicate Entries",
        "description": "Entries with the same posting date, GL account number, and debit/credit amounts. Duplicates may represent recording errors or fraudulent double-posting.",
        "sa_reference": "SA 240, Para A44 — Fraudulent entries; SA 500, Para A1 — Sufficient appropriate evidence",
        "methodology": "The tool grouped all entries by (Posting Date, GL Account No., Debit Amount, Credit Amount). Groups with more than one entry were flagged as potential duplicates. Zero-amount entries were excluded.",
        "action_items": [
            "Verify whether duplicate entries represent genuine separate transactions or recording errors.",
            "Check if any of the duplicates have been subsequently reversed.",
            "Obtain supporting documentation for each instance to confirm legitimacy.",
        ],
        "priority": "High",
        "flagged": _flag_df(flagged),
        "total_tested": len(df),
    }


def test_unusual_gl(df):
    d = df.copy()
    if "Voucher No." not in d.columns or "G/L Account No." not in d.columns:
        return {
            "test_id": "T10", "test_name": "Unusual GL Account Combinations",
            "description": "Entries involving GL account debit-credit pairings that rarely occur together.",
            "sa_reference": "SA 240, Para 32(a)(iii) & A29",
            "methodology": "Skipped — 'Voucher No.' or 'G/L Account No.' column not found in the uploaded file.",
            "action_items": ["Ensure the daybook export includes Voucher No. and G/L Account No. columns."],
            "priority": "Medium",
            "flagged": pd.DataFrame(),
            "total_tested": len(df),
        }
    # Build GL pairs per voucher
    voucher_groups = d.groupby("Voucher No.")
    pair_counter = {}
    voucher_pairs = {}

    for vno, grp in voucher_groups:
        debit_gls = grp[grp["Debit Amount"] > 0]["G/L Account No."].dropna().unique()
        credit_gls = grp[grp["Credit Amount"] > 0]["G/L Account No."].dropna().unique()
        pairs = set()
        for dgl in debit_gls:
            for cgl in credit_gls:
                try:
                    pair = (int(dgl), int(cgl))
                except (ValueError, TypeError):
                    pair = (str(dgl), str(cgl))
                pairs.add(pair)
                pair_counter[pair] = pair_counter.get(pair, 0) + 1
        voucher_pairs[vno] = pairs

    # Flag vouchers containing rare pairs
    d["Flag Reason"] = ""
    for vno, pairs in voucher_pairs.items():
        rare = [(p, pair_counter[p]) for p in pairs if pair_counter[p] < 3]
        if rare:
            pair_info = rare[0]
            reason = (
                f"Unusual combination: GL {pair_info[0][0]} (Dr) with "
                f"GL {pair_info[0][1]} (Cr) — occurred only {pair_info[1]} time(s)"
            )
            mask = d["Voucher No."] == vno
            d.loc[mask, "Flag Reason"] = reason

    flagged = d[d["Flag Reason"] != ""].copy()
    return {
        "test_id": "T10", "test_name": "Unusual GL Account Combinations",
        "description": "Entries involving GL account debit-credit pairings that rarely occur together. Unusual combinations may indicate misclassification or entries to rarely-used accounts.",
        "sa_reference": "SA 240, Para 32(a)(iii) & A29 — Entries to unusual or rarely-used accounts",
        "methodology": "The tool analysed every voucher to identify which GL accounts were debited and credited together. A frequency count of all (Debit GL, Credit GL) pairs was built. Vouchers containing any pair that occurs fewer than 3 times in the entire dataset were flagged.",
        "action_items": [
            "Examine the business rationale for unusual account pairings.",
            "Verify whether the entry represents a legitimate but infrequent transaction type or a potential misclassification.",
            "Discuss with the process owner to understand the nature of the transaction.",
        ],
        "priority": "Medium",
        "flagged": _flag_df(flagged),
        "total_tested": len(df),
    }


def run_all_tests(df, params):
    results = []
    results.append(test_weekend_holiday(df))
    results.append(test_round_amounts(df, threshold=params["round_threshold"]))
    results.append(test_period_end(df, window_days=params["period_end_days"]))
    results.append(test_high_value(df, materiality=params["materiality"]))
    results.append(test_infrequent_users(df, freq_threshold=params["infrequent_threshold"]))
    results.append(test_no_narration(df, min_length=params["narration_min"]))
    results.append(test_same_user(df))
    results.append(test_backdated(df))
    results.append(test_duplicates(df))
    results.append(test_unusual_gl(df))
    return results


# ═══════════════════════════════════════════════════════════════════════════════
# SECTION E — EXCEL EXPORT
# ═══════════════════════════════════════════════════════════════════════════════

def _xl_style_header(ws, headers, widths, row_num=1):
    for col_idx, (hdr, w) in enumerate(zip(headers, widths), 1):
        cell = ws.cell(row=row_num, column=col_idx, value=hdr)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = CENTER_ALIGN
        cell.border = THIN_BORDER
        ws.column_dimensions[get_column_letter(col_idx)].width = w


def _xl_write_row(ws, row_num, values, bold=False, high_risk=False):
    for col_idx, val in enumerate(values, 1):
        cell = ws.cell(row=row_num, column=col_idx, value=val)
        cell.font = BOLD_FONT if bold else BODY_FONT
        cell.alignment = WRAP_ALIGN
        cell.border = THIN_BORDER
        if high_risk:
            cell.fill = HIGH_RISK_FILL
        elif row_num % 2 == 0:
            cell.fill = ALT_FILL


def _xl_format_amounts(ws, row_num, amount_cols):
    for col_idx in amount_cols:
        cell = ws.cell(row=row_num, column=col_idx)
        cell.number_format = NUM_FMT_INR


def export_excel(df, test_results, params):
    wb = openpyxl.Workbook()

    # ── COVER SHEET ──────────────────────────────────────────────────────
    ws = wb.active
    ws.title = "Cover Sheet"
    ws.sheet_properties.tabColor = XL_GREEN

    ws.merge_cells("A2:H2")
    ws["A2"].value = "KKC & Associates LLP"
    ws["A2"].font = Font(name="Source Sans Pro", size=20, bold=True, color=XL_GREEN)
    ws["A2"].alignment = Alignment(horizontal="center")

    ws.merge_cells("A3:H3")
    ws["A3"].value = "Chartered Accountants"
    ws["A3"].font = Font(name="Source Sans Pro", size=13, color=XL_GREY)
    ws["A3"].alignment = Alignment(horizontal="center")

    ws.merge_cells("A5:H5")
    ws["A5"].value = "JOURNAL ENTRY TESTING \u2014 AUTOMATED ANALYSIS REPORT"
    ws["A5"].font = Font(name="Source Sans Pro", size=14, bold=True, color=XL_BLACK)
    ws["A5"].alignment = Alignment(horizontal="center")

    min_date = df["Posting Date"].min().strftime("%d %B %Y")
    max_date = df["Posting Date"].max().strftime("%d %B %Y")

    cover_items = [
        ("Entity Name", params.get("entity_name", "JM Financial Services Limited")),
        ("Period Covered", f"{min_date} to {max_date}"),
        ("Financial Year", params.get("fy", "2025-26")),
        ("Audit Type", "Statutory Audit"),
        ("Reviewed By", params.get("reviewed_by", "")),
        ("Prepared By", params.get("prepared_by", "")),
        ("Data Source", "Navision Daybook Export"),
        ("Total Entries Analysed", f"{len(df):,}"),
        ("Materiality Threshold", f"Rs. {params['materiality']:,.0f}"),
        ("Date Generated", datetime.now().strftime("%d %B %Y")),
        ("Tool", "JM Navision JV Testing Tool v1.0"),
        ("Applicable Standards", "SA 240, SA 315, SA 330, SA 500"),
    ]
    for i, (label, value) in enumerate(cover_items):
        r = 7 + i
        ws.cell(row=r, column=2, value=label).font = BOLD_FONT
        ws.cell(row=r, column=2).border = THIN_BORDER
        ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
        ws.cell(row=r, column=3, value=value).font = BODY_FONT
        ws.cell(row=r, column=3).border = THIN_BORDER

    ws.column_dimensions["B"].width = 26
    ws.column_dimensions["C"].width = 50

    # ── EXECUTIVE SUMMARY ────────────────────────────────────────────────
    ws_es = wb.create_sheet("Executive Summary")
    ws_es.sheet_properties.tabColor = XL_GREEN

    ws_es.merge_cells("A1:H1")
    ws_es["A1"].value = "Journal Entry Testing \u2014 Executive Summary"
    ws_es["A1"].font = TITLE_FONT
    ws_es["A1"].alignment = Alignment(horizontal="center")

    es_headers = ["Sr. No.", "Test Name", "Description", "SA Reference",
                  "Total Tested", "Flagged", "Flag Rate %", "Status"]
    es_widths = [8, 24, 44, 30, 14, 10, 12, 16]
    _xl_style_header(ws_es, es_headers, es_widths, row_num=3)

    for i, tr in enumerate(test_results):
        r = 4 + i
        flag_count = len(tr["flagged"])
        total = tr["total_tested"]
        rate = (flag_count / total * 100) if total > 0 else 0
        status = "OBSERVATION" if flag_count > 0 else "NO EXCEPTION"
        _xl_write_row(ws_es, r, [
            i + 1, tr["test_name"], tr["description"], tr["sa_reference"],
            total, flag_count, f"{rate:.1f}%", status,
        ])
        # Color the status cell
        status_cell = ws_es.cell(row=r, column=8)
        status_cell.font = RED_FONT if flag_count > 0 else GREEN_FONT

    # Total row
    r_total = 4 + len(test_results)
    total_flags = sum(len(tr["flagged"]) for tr in test_results)
    ws_es.cell(row=r_total, column=5, value="TOTAL").font = BOLD_FONT
    ws_es.cell(row=r_total, column=5).border = THIN_BORDER
    ws_es.cell(row=r_total, column=6, value=total_flags).font = BOLD_FONT
    ws_es.cell(row=r_total, column=6).border = THIN_BORDER

    # ── METHODOLOGY ──────────────────────────────────────────────────────
    ws_m = wb.create_sheet("Methodology")
    ws_m.sheet_properties.tabColor = XL_GREEN

    ws_m.merge_cells("A1:E1")
    ws_m["A1"].value = "Journal Entry Testing \u2014 Methodology and Approach"
    ws_m["A1"].font = TITLE_FONT

    m_headers = ["Sr. No.", "Test Name", "Objective & Procedure", "SA Reference", "Parameters Used"]
    m_widths = [8, 24, 70, 30, 30]
    _xl_style_header(ws_m, m_headers, m_widths, row_num=3)

    for i, tr in enumerate(test_results):
        r = 4 + i
        param_text = ""
        if tr["test_id"] == "T2":
            param_text = f"Round amount threshold: Rs. {params['round_threshold']:,.0f}"
        elif tr["test_id"] == "T3":
            param_text = f"Period-end window: {params['period_end_days']} day(s)"
        elif tr["test_id"] == "T4":
            param_text = f"Materiality threshold: Rs. {params['materiality']:,.0f}"
        elif tr["test_id"] == "T5":
            param_text = f"Infrequent user threshold: {params['infrequent_threshold']} entries"
        elif tr["test_id"] == "T6":
            param_text = f"Minimum narration length: {params['narration_min']} characters"
        else:
            param_text = "No configurable parameters"
        _xl_write_row(ws_m, r, [
            i + 1, tr["test_name"], tr["methodology"], tr["sa_reference"], param_text,
        ])
    ws_m.row_dimensions[3].height = 20
    for i in range(len(test_results)):
        ws_m.row_dimensions[4 + i].height = 60

    # ── PER-TEST SHEETS ──────────────────────────────────────────────────
    test_sheet_names = [
        "T1-Weekend Holiday", "T2-Round Amounts", "T3-Period End",
        "T4-High Value", "T5-Infrequent Users", "T6-No Narration",
        "T7-Same User", "T8-Backdated", "T9-Duplicates", "T10-Unusual GL",
    ]
    test_headers = [
        "Sr. No.", "Posting Date", "Voucher No.", "G/L Account No.",
        "Description", "Debit Amount", "Credit Amount", "Common Narration",
        "Narration", "Entry User ID", "User ID", "Entry No.", "Flag Reason",
    ]
    test_widths = [8, 14, 22, 16, 30, 16, 16, 30, 30, 16, 16, 14, 40]
    amount_col_indices = [6, 7]  # 1-based: col 6 = Debit, col 7 = Credit

    for idx, tr in enumerate(test_results):
        ws_t = wb.create_sheet(test_sheet_names[idx])
        ws_t.sheet_properties.tabColor = XL_GREEN

        ws_t.merge_cells("A1:M1")
        ws_t["A1"].value = f"KKC & Associates LLP \u2014 Journal Entry Testing \u2014 {tr['test_name']}"
        ws_t["A1"].font = TITLE_FONT

        ws_t.merge_cells("A2:M2")
        entity = params.get("entity_name", "JM Financial Services Limited")
        reviewer = params.get("reviewed_by", "")
        header_parts = [f"Entity: {entity}", f"Period: {min_date} to {max_date}"]
        if reviewer:
            header_parts.append(f"Reviewed By: {reviewer}")
        ws_t["A2"].value = " | ".join(header_parts)
        ws_t["A2"].font = SUBTITLE_FONT

        _xl_style_header(ws_t, test_headers, test_widths, row_num=4)

        flagged = tr["flagged"]
        if len(flagged) == 0:
            ws_t.merge_cells("A6:M6")
            ws_t["A6"].value = "No entries flagged under this test."
            ws_t["A6"].font = GREEN_FONT
            ws_t["A6"].alignment = CENTER_ALIGN
        else:
            for row_i, (_, row_data) in enumerate(flagged.iterrows()):
                r = 5 + row_i
                posting_date = row_data.get("Posting Date", "")
                if isinstance(posting_date, pd.Timestamp):
                    posting_date = posting_date.strftime("%d %b %Y")
                vals = [
                    row_i + 1,
                    posting_date,
                    row_data.get("Voucher No.", ""),
                    row_data.get("G/L Account No.", ""),
                    row_data.get("Description", ""),
                    row_data.get("Debit Amount", 0),
                    row_data.get("Credit Amount", 0),
                    row_data.get("Common Narration", ""),
                    row_data.get("Narration", ""),
                    row_data.get("Entry User ID", ""),
                    row_data.get("User ID", ""),
                    row_data.get("Entry No.", ""),
                    row_data.get("Flag Reason", ""),
                ]
                _xl_write_row(ws_t, r, vals)
                _xl_format_amounts(ws_t, r, amount_col_indices)

            # Summary row
            r_sum = 5 + len(flagged) + 1
            ws_t.merge_cells(f"A{r_sum}:E{r_sum}")
            ws_t.cell(row=r_sum, column=1,
                      value=f"Total flagged entries: {len(flagged)} out of {tr['total_tested']}").font = BOLD_FONT

        ws_t.sheet_view.zoomScale = 85

    # ── ACTION ITEMS ─────────────────────────────────────────────────────
    ws_ai = wb.create_sheet("Action Items")
    ws_ai.sheet_properties.tabColor = XL_GREEN

    ws_ai.merge_cells("A1:H1")
    ws_ai["A1"].value = "Journal Entry Testing \u2014 Action Items for Engagement Team"
    ws_ai["A1"].font = TITLE_FONT

    ai_headers = ["Sr. No.", "Test Area", "Observation Summary",
                  "Recommended Follow-Up Action", "Priority", "Assigned To",
                  "Status", "Completion Date"]
    ai_widths = [8, 22, 40, 50, 10, 14, 12, 16]
    _xl_style_header(ws_ai, ai_headers, ai_widths, row_num=3)

    sr = 0
    for tr in test_results:
        flag_count = len(tr["flagged"])
        if flag_count == 0:
            continue
        sr += 1
        obs_summary = f"{flag_count} entries flagged. {tr['description']}"
        action_text = "\n".join(f"{i+1}. {a}" for i, a in enumerate(tr["action_items"]))
        r = 3 + sr
        _xl_write_row(ws_ai, r, [
            sr, tr["test_name"], obs_summary, action_text,
            tr["priority"], "", "Open", "",
        ], high_risk=(tr["priority"] == "High"))
        ws_ai.row_dimensions[r].height = 80

    if sr == 0:
        ws_ai.merge_cells("A5:H5")
        ws_ai["A5"].value = "No observations requiring follow-up action."
        ws_ai["A5"].font = GREEN_FONT
        ws_ai["A5"].alignment = CENTER_ALIGN

    # Save
    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


# ═══════════════════════════════════════════════════════════════════════════════
# SECTION F — PDF EXPORT
# ═══════════════════════════════════════════════════════════════════════════════

def export_pdf(df, test_results, params):
    buf = BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=A4,
        topMargin=1.0 * inch, bottomMargin=0.8 * inch,
        leftMargin=0.8 * inch, rightMargin=0.8 * inch,
        title="JM Navision JV Testing Report",
        author="KKC & Associates LLP",
    )

    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(
        name="KKCTitle", fontName="Helvetica-Bold", fontSize=18,
        textColor=HexColor(KKC_GREEN), alignment=TA_CENTER, spaceAfter=4,
    ))
    styles.add(ParagraphStyle(
        name="KKCSubtitle", fontName="Helvetica", fontSize=8,
        textColor=HexColor(KKC_GREY), alignment=TA_CENTER, spaceAfter=6, leading=12,
    ))
    styles.add(ParagraphStyle(
        name="KKCHeading", fontName="Helvetica-Bold", fontSize=12,
        textColor=HexColor(KKC_GREEN_DARK), spaceBefore=18, spaceAfter=8,
    ))
    styles.add(ParagraphStyle(
        name="KKCBody", fontName="Helvetica", fontSize=9.5,
        textColor=HexColor("#4A4E54"), alignment=TA_JUSTIFY, leading=14, spaceAfter=6,
    ))
    styles.add(ParagraphStyle(
        name="KKCBold", fontName="Helvetica-Bold", fontSize=9.5,
        textColor=HexColor("#4A4E54"), spaceAfter=4,
    ))
    styles.add(ParagraphStyle(
        name="KKCFooter", fontName="Helvetica", fontSize=7,
        textColor=HexColor(KKC_GREY), alignment=TA_CENTER,
    ))

    story = []

    # ── Cover Page
    story.append(Paragraph("KKC &amp; Associates LLP", styles["KKCTitle"]))
    story.append(Paragraph("CHARTERED ACCOUNTANTS", styles["KKCSubtitle"]))
    story.append(HRFlowable(width="60%", thickness=2, color=HexColor(KKC_GREEN),
                             spaceAfter=12, spaceBefore=4, hAlign="CENTER"))
    story.append(Paragraph("Journal Entry Testing \u2014 Automated Analysis Report",
                           ParagraphStyle(name="_rpt", fontName="Helvetica-Bold", fontSize=14,
                                          textColor=HexColor(KKC_DARK), alignment=TA_CENTER, spaceAfter=6)))

    entity = params.get("entity_name", "JM Financial Services Limited")
    story.append(Paragraph(entity,
                           ParagraphStyle(name="_ent", fontName="Helvetica-Bold", fontSize=12,
                                          textColor=HexColor("#4A4E54"), alignment=TA_CENTER, spaceAfter=4)))

    min_date = df["Posting Date"].min().strftime("%d %B %Y")
    max_date = df["Posting Date"].max().strftime("%d %B %Y")
    report_date = datetime.now().strftime("%d %B %Y")

    story.append(Paragraph(f"Period: {min_date} to {max_date}", styles["KKCSubtitle"]))
    story.append(Paragraph(f"Report Date: {report_date}", styles["KKCSubtitle"]))
    prepared_by = params.get("prepared_by", "")
    reviewed_by = params.get("reviewed_by", "")
    sig_parts = []
    if prepared_by:
        sig_parts.append(f"Prepared By: {prepared_by}")
    if reviewed_by:
        sig_parts.append(f"Reviewed By: {reviewed_by}")
    if sig_parts:
        story.append(Paragraph(" &nbsp;&nbsp;|&nbsp;&nbsp; ".join(sig_parts), styles["KKCSubtitle"]))
    story.append(HRFlowable(width="100%", thickness=0.5, color=HexColor("#E2E5E9"),
                             spaceAfter=16, spaceBefore=12))

    # ── Executive Summary
    story.append(Paragraph("Executive Summary", styles["KKCHeading"]))
    story.append(HRFlowable(width="100%", thickness=1.5, color=HexColor(KKC_GREEN), spaceAfter=8))

    total_flags = sum(len(tr["flagged"]) for tr in test_results)
    tests_with_obs = sum(1 for tr in test_results if len(tr["flagged"]) > 0)
    story.append(Paragraph(
        f"A total of <b>{len(df):,}</b> journal entries were subjected to <b>10</b> automated tests. "
        f"<b>{total_flags:,}</b> entries were flagged across <b>{tests_with_obs}</b> test(s) requiring "
        f"follow-up by the engagement team.",
        styles["KKCBody"],
    ))

    # Summary table
    tbl_data = [["Sr.", "Test Name", "Flagged", "Total", "Status"]]
    for i, tr in enumerate(test_results):
        fc = len(tr["flagged"])
        status = "OBSERVATION" if fc > 0 else "NO EXCEPTION"
        tbl_data.append([str(i + 1), tr["test_name"], str(fc), str(tr["total_tested"]), status])

    tbl = Table(tbl_data, colWidths=[30, 180, 55, 55, 100])
    tbl_style = TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), HexColor(KKC_GREEN)),
        ("TEXTCOLOR", (0, 0), (-1, 0), HexColor("#FFFFFF")),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 9),
        ("FONTNAME", (0, 1), (-1, -1), "Helvetica"),
        ("FONTSIZE", (0, 1), (-1, -1), 8.5),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("ALIGN", (1, 1), (1, -1), "LEFT"),
        ("GRID", (0, 0), (-1, -1), 0.5, HexColor("#CCCCCC")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [HexColor("#FFFFFF"), HexColor("#E8F5D8")]),
    ])
    # Color OBSERVATION rows
    for i, tr in enumerate(test_results):
        if len(tr["flagged"]) > 0:
            tbl_style.add("TEXTCOLOR", (4, i + 1), (4, i + 1), HexColor("#B71C1C"))
            tbl_style.add("FONTNAME", (4, i + 1), (4, i + 1), "Helvetica-Bold")
        else:
            tbl_style.add("TEXTCOLOR", (4, i + 1), (4, i + 1), HexColor("#2E7D32"))
    tbl.setStyle(tbl_style)
    story.append(tbl)
    story.append(Spacer(1, 12))

    # ── Methodology Section
    story.append(PageBreak())
    story.append(Paragraph("Methodology", styles["KKCHeading"]))
    story.append(HRFlowable(width="100%", thickness=1.5, color=HexColor(KKC_GREEN), spaceAfter=8))
    story.append(Paragraph(
        "The following automated procedures were applied to the Navision daybook export to identify "
        "journal entries requiring further audit scrutiny. The methodology is designed in accordance with "
        "SA 240 (The Auditor's Responsibilities Relating to Fraud) and SA 330 (The Auditor's Responses to "
        "Assessed Risks). Each test is described below in simple language.",
        styles["KKCBody"],
    ))
    for i, tr in enumerate(test_results):
        story.append(Paragraph(f"<b>Test {i+1}: {tr['test_name']}</b>", styles["KKCBold"]))
        story.append(Paragraph(tr["methodology"], styles["KKCBody"]))
        story.append(Paragraph(f"<i>SA Reference: {tr['sa_reference']}</i>", styles["KKCBody"]))

    # ── Per-Test Sections
    for i, tr in enumerate(test_results):
        story.append(PageBreak())
        story.append(Paragraph(f"{i+1}. {tr['test_name']}", styles["KKCHeading"]))
        story.append(HRFlowable(width="100%", thickness=1.5, color=HexColor(KKC_GREEN), spaceAfter=8))

        story.append(Paragraph(f"<b>Procedure:</b> {tr['methodology']}", styles["KKCBody"]))
        story.append(Paragraph(f"<b>SA Reference:</b> {tr['sa_reference']}", styles["KKCBody"]))

        fc = len(tr["flagged"])
        total = tr["total_tested"]
        rate = (fc / total * 100) if total > 0 else 0

        if fc == 0:
            story.append(Paragraph(
                f"<b>Findings:</b> No entries flagged out of {total:,} tested ({rate:.1f}%). No exception noted.",
                styles["KKCBody"],
            ))
        else:
            story.append(Paragraph(
                f"<b>Findings:</b> {fc:,} entries flagged out of {total:,} tested ({rate:.1f}%).",
                styles["KKCBody"],
            ))

            # Sample table (top 20)
            show_df = tr["flagged"].head(20)
            sample_cols = ["Posting Date", "Voucher No.", "G/L Account No.", "Debit Amount", "Credit Amount", "Flag Reason"]
            available_cols = [c for c in sample_cols if c in show_df.columns]

            tbl_data2 = [available_cols]
            for _, row in show_df.iterrows():
                row_vals = []
                for c in available_cols:
                    v = row[c]
                    if isinstance(v, pd.Timestamp):
                        v = v.strftime("%d %b %Y")
                    elif isinstance(v, float) and c in ("Debit Amount", "Credit Amount"):
                        v = f"{v:,.0f}"
                    else:
                        v = str(v) if pd.notna(v) else ""
                    row_vals.append(v)
                tbl_data2.append(row_vals)

            n_cols = len(available_cols)
            col_w = [70, 90, 70, 65, 65, 140][:n_cols]
            tbl2 = Table(tbl_data2, colWidths=col_w, repeatRows=1)
            tbl2.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), HexColor(KKC_GREEN)),
                ("TEXTCOLOR", (0, 0), (-1, 0), HexColor("#FFFFFF")),
                ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, 0), 7.5),
                ("FONTNAME", (0, 1), (-1, -1), "Helvetica"),
                ("FONTSIZE", (0, 1), (-1, -1), 7),
                ("GRID", (0, 0), (-1, -1), 0.4, HexColor("#CCCCCC")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [HexColor("#FFFFFF"), HexColor("#E8F5D8")]),
            ]))
            story.append(tbl2)

            if fc > 20:
                story.append(Paragraph(
                    f"<i>Showing top 20 of {fc:,} flagged entries. Full list available in Excel export.</i>",
                    styles["KKCBody"],
                ))

            story.append(Spacer(1, 8))
            story.append(Paragraph("<b>Recommended Action:</b>", styles["KKCBold"]))
            for a in tr["action_items"]:
                safe = a.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
                story.append(Paragraph(f"\u2022 {safe}", styles["KKCBody"]))

    # ── Conclusion
    story.append(PageBreak())
    story.append(Paragraph("Conclusion", styles["KKCHeading"]))
    story.append(HRFlowable(width="100%", thickness=1.5, color=HexColor(KKC_GREEN), spaceAfter=8))

    if total_flags == 0:
        conclusion = (
            "Based on the automated journal entry testing procedures performed on the Navision daybook "
            f"export for the period {min_date} to {max_date}, no entries were flagged under any of the "
            "10 tests applied. No exceptions were noted."
        )
    else:
        obs_tests = [tr["test_name"] for tr in test_results if len(tr["flagged"]) > 0]
        conclusion = (
            f"Based on the automated journal entry testing procedures performed on the Navision daybook "
            f"export for the period {min_date} to {max_date}, a total of {total_flags:,} entries were "
            f"flagged across {tests_with_obs} test area(s): {', '.join(obs_tests)}. "
            f"The engagement team is required to follow up on the flagged entries as detailed in the "
            f"Action Items section of the Excel export. Management responses should be documented and "
            f"maintained in the audit file."
        )
    story.append(Paragraph(conclusion, styles["KKCBody"]))

    story.append(Spacer(1, 24))
    story.append(HRFlowable(width="100%", thickness=0.5, color=HexColor("#E2E5E9"),
                             spaceAfter=8, spaceBefore=8))
    story.append(Paragraph(
        "KKC &amp; Associates LLP | Mumbai \u00b7 Pune \u00b7 Bengaluru \u00b7 Ahmedabad",
        styles["KKCFooter"],
    ))
    story.append(Paragraph(
        "This report is for internal audit documentation purposes only.",
        styles["KKCFooter"],
    ))

    doc.build(story)
    buf.seek(0)
    return buf.getvalue()


# ═══════════════════════════════════════════════════════════════════════════════
# SECTION G — STREAMLIT UI
# ═══════════════════════════════════════════════════════════════════════════════

def main():
    # Header
    st.markdown("""
    <div class="kkc-header">
        <div class="kkc-header-left">
            <h1>KKC &amp; Associates LLP</h1>
            <p>Chartered Accountants</p>
        </div>
        <div class="kkc-header-right">
            <b>JM Navision JV Testing Tool</b><br>
            Statutory Audit &mdash; JMFSL
        </div>
    </div>
    """, unsafe_allow_html=True)

    # Sidebar
    with st.sidebar:
        st.markdown(f"### \U0001f4c2 Upload Daybook(s)")
        uploaded_files = st.file_uploader(
            "Upload one or more Navision Daybook Exports (.xlsx)",
            type=["xlsx", "xls"],
            accept_multiple_files=True,
        )

        st.markdown("---")
        st.markdown("### \U0001f3e2 Engagement Details")
        entity_name = st.text_input("Entity Name", value="JM Financial Services Limited")
        fy = st.text_input("Financial Year", value="2025-26")
        prepared_by = st.text_input("Prepared By", value="")
        reviewed_by = st.text_input("Reviewed By", value="")

        st.markdown("---")
        st.markdown("### \u2699\ufe0f Test Parameters")
        materiality = st.number_input("Materiality Threshold (Rs.)", value=10000000, step=100000, format="%d")
        period_end_days = st.slider("Period-End Window (days)", min_value=1, max_value=7, value=3)
        round_threshold = st.number_input("Round Amount Threshold (Rs.)", value=1000000, step=100000, format="%d")
        narration_min = st.slider("Narration Minimum Length (chars)", min_value=3, max_value=30, value=10)
        infrequent_threshold = st.slider("Infrequent User Threshold (entries)", min_value=1, max_value=20, value=5)

    params = {
        "entity_name": entity_name, "fy": fy,
        "prepared_by": prepared_by, "reviewed_by": reviewed_by,
        "materiality": materiality, "period_end_days": period_end_days,
        "round_threshold": round_threshold, "narration_min": narration_min,
        "infrequent_threshold": infrequent_threshold,
    }

    if not uploaded_files:
        st.info("Please upload one or more Navision daybook export files (.xlsx) from the sidebar to begin.")
        return

    try:
        df = load_daybook(uploaded_files)
    except KeyError as e:
        msg = e.args[0] if e.args else str(e)
        st.error(msg)
        return

    with st.expander("Detected columns (click to verify mapping)", expanded=False):
        st.write(list(df.columns))

    # Voucher prefix filter
    if "Voucher No." in df.columns:
        vno = df["Voucher No."].dropna().astype(str)
        prefixes = sorted(vno.str.extract(r"^([A-Z]+/)")[0].dropna().unique())
        if prefixes:
            with st.sidebar:
                st.markdown("---")
                st.markdown("### \U0001f50d Voucher Filter")
                selected_prefixes = st.multiselect(
                    "Filter by Voucher Prefix (leave blank for all)",
                    options=prefixes,
                )
            if selected_prefixes:
                pattern = "|".join([f"^{p}" for p in selected_prefixes])
                df = df[df["Voucher No."].astype(str).str.contains(pattern, na=False)]

    # Summary metrics
    min_date = df["Posting Date"].min().strftime("%d %b %Y")
    max_date = df["Posting Date"].max().strftime("%d %b %Y")
    n_vouchers = df["Voucher No."].nunique() if "Voucher No." in df.columns else 0
    n_users = df["Entry User ID"].nunique() if "Entry User ID" in df.columns else 0

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Total Entries", f"{len(df):,}")
    c2.metric("Unique Vouchers", f"{n_vouchers:,}")
    c3.metric("Date Range", f"{min_date} \u2014 {max_date}")
    c4.metric("Unique Entry Users", f"{n_users}")

    st.markdown("---")

    # Run analysis
    if st.button("\u25b6\ufe0f  Run Analysis", type="primary", use_container_width=True):
        with st.spinner("Running 10 automated journal entry tests..."):
            st.session_state["test_results"] = run_all_tests(df, params)
            st.session_state["params"] = params

    if "test_results" not in st.session_state:
        return

    test_results = st.session_state["test_results"]

    # Dashboard — 2 rows of 5 metric cards
    st.markdown("### Dashboard")
    row1 = st.columns(5)
    row2 = st.columns(5)
    all_cols = row1 + row2

    for i, tr in enumerate(test_results):
        fc = len(tr["flagged"])
        if fc == 0:
            css_class = "flag-green"
        elif fc <= 10:
            css_class = "flag-amber"
        else:
            css_class = "flag-red"

        with all_cols[i]:
            st.markdown(f"""
            <div class="metric-card {css_class}">
                <h4>{tr['test_name']}</h4>
                <div class="val">{fc}</div>
            </div>
            """, unsafe_allow_html=True)

    st.markdown("---")

    # Export buttons
    col_xl, col_pdf = st.columns(2)
    with col_xl:
        xl_data = export_excel(df, test_results, params)
        st.download_button(
            label="\U0001f4e5  Download Excel Report",
            data=xl_data,
            file_name=f"JM_Navision_JV_Testing_{entity_name.replace(' ', '_')}_{fy}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    with col_pdf:
        pdf_data = export_pdf(df, test_results, params)
        st.download_button(
            label="\U0001f4c4  Download PDF Report",
            data=pdf_data,
            file_name=f"JM_Navision_JV_Testing_{entity_name.replace(' ', '_')}_{fy}.pdf",
            mime="application/pdf",
            use_container_width=True,
        )

    st.markdown("---")

    # Detailed results
    st.markdown("### Detailed Test Results")
    for i, tr in enumerate(test_results):
        fc = len(tr["flagged"])
        status_icon = "\u2705" if fc == 0 else "\u26a0\ufe0f"
        with st.expander(f"{status_icon} {tr['test_id']}: {tr['test_name']} \u2014 {fc} flagged", expanded=(fc > 0 and i < 3)):
            st.markdown(f"**Description:** {tr['description']}")
            st.markdown(f"**SA Reference:** {tr['sa_reference']}")
            st.markdown(f"**Methodology:** {tr['methodology']}")

            rate = (fc / tr["total_tested"] * 100) if tr["total_tested"] > 0 else 0
            if fc == 0:
                st.success(f"No entries flagged out of {tr['total_tested']:,} tested. No exception noted.")
            else:
                st.warning(f"**{fc:,}** entries flagged out of {tr['total_tested']:,} tested ({rate:.1f}%)")
                st.dataframe(
                    tr["flagged"],
                    use_container_width=True,
                    hide_index=True,
                    height=min(400, 40 + 35 * len(tr["flagged"])),
                )

                st.markdown("**Recommended Follow-Up Actions:**")
                for a in tr["action_items"]:
                    st.markdown(f"- {a}")

    # Footer
    st.markdown("""
    <div class="kkc-footer">
        KKC & Associates LLP | Mumbai &middot; Pune &middot; Bengaluru &middot; Ahmedabad<br>
        JM Navision JV Testing Tool v1.0 | For internal audit documentation purposes only
    </div>
    """, unsafe_allow_html=True)


if __name__ == "__main__":
    try:
        main()
    except Exception as e:
        st.error(f"**App crashed:** {type(e).__name__}: {e}")
        st.code(traceback.format_exc(), language="python")
