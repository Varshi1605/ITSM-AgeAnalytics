import re
import math
from pathlib import Path
from datetime import date

import pandas as pd
import numpy as np
import requests
import streamlit as st
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.table import Table, TableStyleInfo

# ---------------------------------------------------------------------------
# 1.1  Page config
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="Ageing Analysis and Reporting Agent",
    page_icon="📈",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ---------------------------------------------------------------------------
# 1.2  Theme
# ---------------------------------------------------------------------------
THEME = {
    "bg_top": "#0A1330", "bg_bottom": "#050912", "surface": "rgba(20,32,64,.92)",
    "surface_alt": "#152449", "border": "#2C3F6B", "text": "#E7EDFA", "muted": "#A9B7D6",
    "navy": "#E7EDFA", "heading": "#EEF3FF", "input_bg": "#101B3A", "input_text": "#E7EDFA",
    "shadow": "rgba(0,0,0,.45)", "hero_start": "#050A1C", "hero_mid": "#0F1E4A", "hero_end": "#1B3A78",
    "sidebar_start": "#050A1C", "sidebar_end": "#122048", "sidebar_text": "#E7EDFA",
    "sidebar_muted": "#B7C4E3", "download_bg": "#101B3A", "download_text": "#DCE6FB",
    "accent": "#3D7BD9",
    "table_bg": "#D6E9FA", "table_bg_alt": "#C3DEF5", "table_text": "#000000",
    "table_header_bg": "#9FC5EC", "table_grid": "#000000",
}

# ---------------------------------------------------------------------------
# 1.3  CSS injection
# ---------------------------------------------------------------------------
_CSS = f"""
<style>
/* --- App background --- */
.stApp {{
  background: radial-gradient(ellipse at 90% 0%, rgba(61,123,217,.12) 0%, transparent 50%),
              linear-gradient(180deg, {THEME['bg_top']}, {THEME['bg_bottom']});
  color: {THEME['text']};
}}

/* --- Header bar --- */
header[data-testid="stHeader"] {{
  background: {THEME['bg_top']};
  background-image: none !important;
}}
header[data-testid="stHeader"] * {{ color: {THEME['text']}; }}
div[data-testid="stToolbar"] {{ background: transparent !important; }}
div[data-testid="stDecoration"] {{ background-color: {THEME['accent']} !important; }}

/* --- Hero banner --- */
.ageing-hero {{
  background: linear-gradient(135deg, {THEME['hero_start']}, {THEME['hero_mid']}, {THEME['hero_end']});
  border-radius: 14px;
  padding: 2.2rem 2.6rem 1.8rem;
  margin-bottom: 1.4rem;
  position: relative;
  overflow: hidden;
}}
.ageing-hero::after {{
  content: '';
  position: absolute;
  top: -40px; right: -40px;
  width: 200px; height: 200px;
  border-radius: 50%;
  background: rgba(61,123,217,.15);
  pointer-events: none;
}}
.ageing-eyebrow {{
  font-size: .72rem;
  text-transform: uppercase;
  letter-spacing: .12em;
  color: {THEME['muted']};
  margin-bottom: .35rem;
}}
.ageing-title {{
  font-size: 1.75rem;
  font-weight: 700;
  color: {THEME['heading']};
  margin: 0 0 .35rem;
}}
.ageing-subtitle {{
  font-size: .88rem;
  color: {THEME['muted']};
}}

/* --- KPI metric cards --- */
div[data-testid="stMetric"] {{
  background: {THEME['surface']};
  border-left: 5px solid {THEME['accent']};
  border-radius: 10px;
  padding: 1rem 1.2rem;
  box-shadow: 0 4px 14px {THEME['shadow']};
}}
div[data-testid="stMetric"] label {{ color: {THEME['muted']}; }}
div[data-testid="stMetric"] [data-testid="stMetricValue"] {{
  color: {THEME['heading']}; font-weight: 700;
}}

/* --- Sidebar --- */
section[data-testid="stSidebar"] {{
  background: linear-gradient(180deg, {THEME['sidebar_start']}, {THEME['sidebar_end']});
}}
section[data-testid="stSidebar"] * {{ color: {THEME['sidebar_text']}; }}
section[data-testid="stSidebar"] caption,
section[data-testid="stSidebar"] label,
section[data-testid="stSidebar"] .stCaption {{ color: {THEME['sidebar_muted']}; }}
section[data-testid="stSidebar"] input,
section[data-testid="stSidebar"] textarea,
section[data-testid="stSidebar"] [data-baseweb="input"] {{
  background: {THEME['input_bg']} !important;
  color: {THEME['input_text']} !important;
}}

/* --- Sidebar number-input stepper buttons --- */
[data-testid="stNumberInput"] button {{
  background: {THEME['accent']} !important;
  border: none !important;
  color: #fff !important;
}}
[data-testid="stNumberInput"] button:hover {{
  background: #1E3A75 !important;
}}
[data-testid="stNumberInput"] button svg {{ fill: #fff !important; }}

/* --- File uploader --- */
div[data-testid="stFileUploader"] {{
  background: {THEME['surface']};
  border-radius: 10px;
  padding: .8rem;
}}
div[data-testid="stFileUploaderDropzone"] button {{
  background: linear-gradient(135deg, {THEME['navy']}, {THEME['accent']});
  color: #fff !important;
  font-weight: 700;
  border: none;
  border-radius: 8px;
}}

/* --- General buttons --- */
.stButton>button {{
  background: linear-gradient(135deg, {THEME['navy']}, {THEME['accent']});
  color: #fff !important;
  border: none;
  border-radius: 8px;
  padding: .55rem 1.2rem;
  box-shadow: 0 3px 10px {THEME['shadow']};
  transition: transform .15s;
}}
.stButton>button:hover {{ transform: translateY(-1px); }}

/* --- Download buttons (muted) --- */
.stDownloadButton>button {{
  background: {THEME['download_bg']};
  color: {THEME['download_text']} !important;
}}

/* --- Alerts --- */
div[data-testid="stAlert"] {{
  background: {THEME['surface']};
  border-radius: 10px;
}}

/* --- Footer hidden --- */
footer {{ visibility: hidden; }}

/* --- Module cards (fixed height, line-clamped) --- */
.module-card {{
  background: {THEME['surface']};
  border-top: 4px solid var(--card-accent);
  border-radius: 12px;
  padding: 1.1rem 1.2rem .8rem;
  height: 170px;
  box-sizing: border-box;
  overflow: hidden;
  box-shadow: 0 4px 14px {THEME['shadow']};
  margin-bottom: .4rem;
}}
.module-card .card-badge {{
  display: inline-block;
  background: var(--card-accent);
  color: #fff;
  font-size: .68rem;
  font-weight: 700;
  padding: .2rem .55rem;
  border-radius: 6px;
  margin-bottom: .5rem;
}}
.module-card h3 {{
  font-size: .98rem;
  font-weight: 700;
  color: {THEME['heading']};
  margin: 0 0 .3rem;
  display: -webkit-box;
  -webkit-line-clamp: 2;
  -webkit-box-orient: vertical;
  overflow: hidden;
  height: 2.8em;
}}
.module-card p {{
  font-size: .78rem;
  color: {THEME['muted']};
  margin: 0;
  display: -webkit-box;
  -webkit-line-clamp: 3;
  -webkit-box-orient: vertical;
  overflow: hidden;
  height: 4.2em;
}}

/* --- Output data-grid toolbar --- */
div[data-testid="stElementToolbar"],
div[data-testid="stElementToolbarButton"] {{
  background: {THEME['table_bg']} !important;
  border: 1px solid {THEME['table_grid']} !important;
}}
div[data-testid="stElementToolbar"] *,
div[data-testid="stElementToolbarButton"] * {{
  color: {THEME['table_text']} !important;
}}
</style>
"""

st.markdown(_CSS, unsafe_allow_html=True)

# ---------------------------------------------------------------------------
# 1.4  Module registry
# ---------------------------------------------------------------------------
MODULES = {
    "Incidents": {
        "icon": "INC", "accent": "#3D7BD9",
        "title": "Incident Ageing Analysis",
        "short": "Identify aged, stale and high-risk incidents.",
        "description": "Analyse open incidents by support group, ageing band, last update, SLA exposure and escalation priority.",
        "output_filename": "Weekly_Aged_Incident_Report_Latest.xlsx",
        "record_noun": "incident",
    },
    "Service Requests": {
        "icon": "SR", "accent": "#5B8DEF",
        "title": "Service Request Ageing Analysis",
        "short": "Monitor pending and overdue fulfilment requests.",
        "description": "Analyse open service requests by fulfilment group, ageing band, last update and escalation priority.",
        "output_filename": "Weekly_Aged_Service_Request_Report_Latest.xlsx",
        "record_noun": "service request",
    },
    "Problems": {
        "icon": "PRB", "accent": "#4C6FE7",
        "title": "Problem Ageing Analysis",
        "short": "Track long-running problem investigations and RCA progress.",
        "description": "Analyse open problem records by owning group, ageing band, last update and root-cause escalation priority.",
        "output_filename": "Weekly_Aged_Problem_Report_Latest.xlsx",
        "record_noun": "problem",
    },
    "Changes": {
        "icon": "CHG", "accent": "#2F5FC4",
        "title": "Change Ageing Analysis",
        "short": "Track pending, overdue and at-risk change records.",
        "description": "Analyse open change records by implementation group, ageing band, last update and risk escalation priority.",
        "output_filename": "Weekly_Aged_Change_Report_Latest.xlsx",
        "record_noun": "change",
    },
    "Releases": {
        "icon": "REL", "accent": "#274E9E",
        "title": "Release Ageing Analysis",
        "short": "Monitor release readiness, delays and rollout ageing.",
        "description": "Analyse open release records by delivery group, ageing band, last update and rollout escalation priority.",
        "output_filename": "Weekly_Aged_Release_Report_Latest.xlsx",
        "record_noun": "release",
    },
}

# ---------------------------------------------------------------------------
# 1.5  Default output directory (fixed OneDrive path)
# ---------------------------------------------------------------------------
DEFAULT_OUTPUT_DIR = Path(r"C:\Users\HP ELITEBOOK\OneDrive - AgedINC")

# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------
def norm(v):
    return re.sub(r"[^a-z0-9]", "", str(v).lower())


# ---------------------------------------------------------------------------
# 3.1  Aliases dict
# ---------------------------------------------------------------------------
ALIASES = {
    "id": [
        "Incident ID", "INC number", "INC Number", "number", "incident_number", "Incident Number",
        "Ticket ID", "Ticket Number", "Ticket_Number", "TicketID", "Case ID", "Case Number",
        "Record ID", "Record Number", "Reference Number", "Reference ID", "SR Number",
        "Request ID", "Request Number", "Problem ID", "Problem Number", "PRB Number",
        "Change ID", "Change Number", "CHG Number", "Release ID", "Release Number", "REL Number",
        "Work Order", "Work Order ID", "Issue Key", "Issue ID", "Key", "sys_id",
    ],
    "created": [
        "Submit Date", "Create Date", "sys_created_on", "opened_at", "Created Date", "Created On",
        "Created", "Open Date", "Opened Date", "Opened", "Date Created", "Date Opened",
        "Reported Date", "Reported On", "Logged Date", "Log Date", "Raised Date", "Raised On",
        "Submission Date", "Start Date", "Received Date", "Initiated Date", "Requested Date",
        "Creation Date", "Creation Time", "Open Time", "Submit Time",
    ],
    "updated": [
        "Last Modified Date", "Last Updated Date", "sys_updated_on", "Updated Date", "Updated On",
        "Last Updated", "Last Modified", "Modified Date", "Modified On", "Modify Date",
        "Last Activity Date", "Last Action Date", "Update Date", "Change Date", "Last Touch Date",
    ],
    "resolved": [
        "Last Resolved Date", "Resolved Date", "resolved_at", "closed_at", "Closed Date",
        "Close Date", "Resolution Date", "Completed Date", "Completion Date", "Finished Date",
        "Fix Date", "Closed On", "Resolved On",
    ],
    "status": [
        "Status", "state", "incident_state", "Ticket Status", "Current Status", "Record Status",
        "Case Status", "Request Status", "Problem Status", "Change Status", "Release Status",
        "Workflow Status", "Stage",
    ],
    "ticket_status": [
        "Ticket_Status", "Ticket Status", "active", "Open Closed", "Open/Closed", "Is Open",
        "Record State",
    ],
    "group": [
        "AssignedGroup", "Assigned Group", "assignment_group", "Support Group", "Owning Group",
        "Owner Group", "Resolver Group", "Assignment Group", "Team", "Support Team",
        "Fulfilment Group", "Fulfillment Group", "Queue", "Group", "Assigned Team",
        "Responsible Group", "Handling Group",
    ],
    "owner": [
        "Owner Group", "OwnerGroup", "Owner", "Ticket Owner", "Case Owner", "Assigned To",
        "Assignee", "Handled By",
    ],
    "category": [
        "ServiceArea", "Service Area", "category", "Incident Category", "Category",
        "Ticket Category", "Classification", "Type", "Sub Category", "Subcategory",
        "Service Category", "Issue Type", "Request Type",
    ],
    "service_ci": [
        "ServiceCI", "Service CI", "cmdb_ci", "business_service", "Configuration Item", "CI",
        "Affected CI", "Application", "Service", "Business Service",
    ],
    "priority": [
        "Priority", "priority", "Ticket Priority", "Severity", "Urgency", "Impact Priority",
        "P1P2P3", "Priority Level",
    ],
    "sla": [
        "SLM Status", "SLA Status", "u_slm_status", "SLA", "SLA Compliance", "SLA State",
        "Target Status", "Compliance Status", "Breach Status",
    ],
}


# ---------------------------------------------------------------------------
# 3.4  Content helpers
# ---------------------------------------------------------------------------
def _looks_like_date_series(series, sample_size=40):
    sample = series.dropna().astype(str).head(sample_size)
    if sample.empty:
        return False
    parsed = pd.to_datetime(sample, errors="coerce", format="mixed", dayfirst=False)
    return parsed.notna().mean() >= 0.6


def _looks_like_id_series(series, sample_size=60):
    sample = series.dropna().astype(str).head(sample_size)
    if sample.empty:
        return False
    if _looks_like_date_series(series, sample_size):
        return False
    uniqueness = sample.nunique() / max(len(sample), 1)
    avg_len = sample.str.len().mean()
    alnum_ratio = sample.str.match(r"^[A-Za-z0-9_\-\.]+$").mean()
    return uniqueness >= 0.8 and 2 <= avg_len <= 40 and alnum_ratio >= 0.6


# ---------------------------------------------------------------------------
# 3.6  Keyword scoring helper
# ---------------------------------------------------------------------------
def _token_score(column_name, keyword_sets):
    normalised = norm(column_name)
    score = 0
    for keywords in keyword_sets:
        if any(kw in normalised for kw in keywords):
            score += 1
    return score


# ---------------------------------------------------------------------------
# 3.8  detect(df) entry point
# ---------------------------------------------------------------------------
def detect(df):
    cols = list(df.columns)
    norm_lookup = {norm(c): c for c in cols}
    mapping = {}

    # --- Pass 1: alias dictionary matching ---
    for field, aliases in ALIASES.items():
        for alias in aliases:
            n = norm(alias)
            if n in norm_lookup:
                mapping[field] = norm_lookup[n]
                break
        else:
            mapping[field] = None

    used_columns = {v for v in mapping.values() if v is not None}

    def _pick_best(candidates):
        if not candidates:
            return None
        best = max(candidates, key=lambda x: x[1])
        col = best[0]
        if col in used_columns:
            return None
        used_columns.add(col)
        return col

    # --- Pass 2: heuristic fallback ---
    # 2a. Record ID
    if not mapping.get("id"):
        id_kw = [
            ["ticketid", "ticketnumber", "ticket"],
            ["incidentid", "incidentnumber", "incident"],
            ["caseid", "casenumber", "case"],
            ["requestid", "requestnumber", "request"],
            ["problemid", "problemnumber", "problem"],
            ["changeid", "changenumber", "change"],
            ["releaseid", "releasenumber", "release"],
            ["recordid", "recordnumber", "record"],
            ["number", "id", "ref", "key", "sysid"],
        ]
        candidates = []
        for c in cols:
            if c in used_columns:
                continue
            ks = _token_score(c, id_kw)
            content_ok = _looks_like_id_series(df[c])
            if ks > 0 or content_ok:
                candidates.append((c, ks * 2 + int(content_ok)))
        mapping["id"] = _pick_best(candidates)

    # 2b. Created date
    if not mapping.get("created"):
        created_kw = [["creat"], ["open"], ["submit"], ["report"], ["log"], ["raise"], ["start"], ["receiv"], ["initiat"], ["request"]]
        date_kw = [["date"], ["time"], ["on", "dt"]]
        candidates = []
        for c in cols:
            if c in used_columns:
                continue
            cs = _token_score(c, created_kw)
            dw = _token_score(c, date_kw)
            content_is_date = _looks_like_date_series(df[c])
            if cs > 0 and (dw > 0 or content_is_date):
                candidates.append((c, cs * 2 + dw + int(content_is_date) * 3))
        if not candidates:
            # last resort: any column whose content parses as dates
            for c in cols:
                if c in used_columns:
                    continue
                if _looks_like_date_series(df[c]):
                    candidates.append((c, 1))
        mapping["created"] = _pick_best(candidates)

    # 2c. Last updated date
    if not mapping.get("updated"):
        updated_kw = [["updat"], ["modif"], ["activ"], ["action"], ["chang"], ["touch"], ["revis"]]
        date_kw = [["date"], ["time"], ["on", "dt"]]
        candidates = []
        for c in cols:
            if c in used_columns:
                continue
            cs = _token_score(c, updated_kw)
            dw = _token_score(c, date_kw)
            content_is_date = _looks_like_date_series(df[c])
            if cs > 0 and (dw > 0 or content_is_date):
                candidates.append((c, cs * 2 + dw + int(content_is_date) * 3))
        mapping["updated"] = _pick_best(candidates)

    # 2d. Resolved/closed date
    if not mapping.get("resolved"):
        resolved_kw = [["resolv"], ["clos"], ["complet"], ["finish"], ["fix"], ["done"]]
        date_kw = [["date"], ["time"], ["on", "dt"]]
        candidates = []
        for c in cols:
            if c in used_columns:
                continue
            cs = _token_score(c, resolved_kw)
            dw = _token_score(c, date_kw)
            content_is_date = _looks_like_date_series(df[c])
            if cs > 0 and (dw > 0 or content_is_date):
                candidates.append((c, cs * 2 + dw + int(content_is_date) * 3))
        mapping["resolved"] = _pick_best(candidates)

    # 2e. Support group / owner
    if not mapping.get("group"):
        group_kw = [["group"], ["team"], ["queue"], ["assign"], ["owner", "own"], ["resolver"], ["handl"]]
        candidates = []
        for c in cols:
            if c in used_columns:
                continue
            ks = _token_score(c, group_kw)
            if ks > 0 and not _looks_like_date_series(df[c]):
                candidates.append((c, ks))
        mapping["group"] = _pick_best(candidates)

    # 2f. Status
    if not mapping.get("status"):
        status_kw = [["status"], ["state"], ["stage"]]
        candidates = []
        for c in cols:
            if c in used_columns:
                continue
            ks = _token_score(c, status_kw)
            if ks > 0:
                candidates.append((c, ks))
        mapping["status"] = _pick_best(candidates)

    # 2g. Priority
    if not mapping.get("priority"):
        priority_kw = [["priority"], ["severity"], ["urgency"], ["impact"]]
        candidates = []
        for c in cols:
            if c in used_columns:
                continue
            ks = _token_score(c, priority_kw)
            if ks > 0:
                candidates.append((c, ks))
        mapping["priority"] = _pick_best(candidates)

    # --- 3.9  Fatal-error handling ---
    missing = []
    if not mapping.get("id"):
        missing.append("Record ID")
    if not mapping.get("created"):
        missing.append("Created Date")
    if missing:
        header_preview = cols[:25]
        suffix = " ..." if len(cols) > 25 else ""
        raise ValueError(
            f"Cannot detect required field(s): {', '.join(missing)}. "
            f"Actual column headers found: {header_preview}{suffix}"
        )

    return mapping


# ---------------------------------------------------------------------------
# 3.10  Accessor helpers
# ---------------------------------------------------------------------------
def text(df, mapping, key, default=""):
    col = mapping.get(key)
    if col and col in df.columns:
        return df[col].fillna(default).astype(str)
    return pd.Series(default, index=df.index)


def dates(df, mapping, key):
    col = mapping.get(key)
    if col and col in df.columns:
        return pd.to_datetime(df[col], errors="coerce", format="mixed", dayfirst=False)
    return pd.Series(pd.NaT, index=df.index)


# ---------------------------------------------------------------------------
# 4.1  Local file upload
# ---------------------------------------------------------------------------
def load_local(f):
    if f.name.lower().endswith((".xlsx", ".xls")):
        return pd.read_excel(f)
    return pd.read_csv(f, sep=None, engine="python")


# ---------------------------------------------------------------------------
# 4.2  ServiceNow REST API import
# ---------------------------------------------------------------------------
def import_servicenow(url, mode, user, password, token, query, limit, table="incident"):
    base = url.strip().rstrip("/")
    if not base.startswith("https://"):
        raise ValueError("ServiceNow instance URL must start with https://")
    headers = {"Accept": "application/json"}
    auth = None
    if mode == "Bearer token":
        if not token.strip():
            raise ValueError("Enter a ServiceNow bearer token.")
        headers["Authorization"] = f"Bearer {token.strip()}"
    else:
        if not user.strip() or not password:
            raise ValueError("Enter the approved ServiceNow integration username and password.")
        auth = (user.strip(), password)
    fields = ("number,sys_created_on,sys_updated_on,resolved_at,closed_at,"
              "short_description,description,category,business_service,"
              "cmdb_ci,state,active,priority,assignment_group,close_notes")
    records, offset = [], 0
    while len(records) < limit:
        batch = min(1000, limit - len(records))
        params = {
            "sysparm_fields": fields,
            "sysparm_display_value": "true",
            "sysparm_exclude_reference_link": "true",
            "sysparm_limit": batch,
            "sysparm_offset": offset,
        }
        if query.strip():
            params["sysparm_query"] = query.strip()
        r = requests.get(f"{base}/api/now/table/{table}", headers=headers,
                         auth=auth, params=params, timeout=90)
        if r.status_code != 200:
            raise RuntimeError(f"ServiceNow returned HTTP {r.status_code}: {r.text[:500]}")
        rows = r.json().get("result", [])
        records.extend(rows)
        if len(rows) < batch:
            break
        offset += batch
    if not records:
        raise ValueError("ServiceNow returned no records for the supplied query.")
    return pd.json_normalize(records)


# ---------------------------------------------------------------------------
# 5.x  Core Ageing/Staleness/Risk Calculation Engine
# ---------------------------------------------------------------------------
def build_report(df, as_of, threshold=30, stale_days=7, record_noun="record"):
    """Returns (excel_bytes, detail_df, summary_df, ageing_summary_df)."""

    # 5.2  Field resolution and date math
    df = df.copy()
    df.columns = [str(c).strip() for c in df.columns]
    m = detect(df)
    created = dates(df, m, "created")
    updated = dates(df, m, "updated")
    resolved = dates(df, m, "resolved")
    rd = pd.Timestamp(as_of).normalize()
    age = (rd - created.dt.normalize()).dt.days
    since = (rd - updated.dt.normalize()).dt.days

    # 5.3  Open/closed determination
    status_txt = text(df, m, "status").str.lower()
    ticket_txt = text(df, m, "ticket_status").str.lower()
    combined = status_txt + " " + ticket_txt
    closed_regex = r"closed|resolved|cancelled|canceled|completed|false"
    is_closed = combined.str.contains(closed_regex, regex=True, na=False) | resolved.notna()

    # 5.4  Derived text fields
    group = text(df, m, "group")
    owner = text(df, m, "owner")
    group = group.where(group != "", owner).where(group != "", "Unassigned")

    category = text(df, m, "category")
    sci = text(df, m, "service_ci")
    category = category.where(category != "", sci).where(category != "", "Uncategorised")

    priority = text(df, m, "priority").where(text(df, m, "priority") != "", "(blank)")

    status_display = text(df, m, "status")
    ts = text(df, m, "ticket_status")
    status_display = status_display.where(status_display != "", ts).where(status_display != "", "(blank)")

    sla_txt = text(df, m, "sla").str.lower()
    breach = sla_txt.str.contains(r"breach|miss|failed", regex=True, na=False)

    # 5.5  Aged / stale flags
    aged = age.fillna(-1) >= threshold
    stale_flag = since > stale_days

    # 5.6  Risk score
    risk = (
        aged.astype(int) * 30
        + (age.fillna(0).clip(0, 90) / 90 * 25).round().astype(int)
        + priority.str.lower().isin(["critical", "p1", "1"]).astype(int) * 25
        + priority.str.lower().isin(["high", "p2", "2"]).astype(int) * 15
        + breach.astype(int) * 20
        + stale_flag.astype(int) * 10
    ).clip(upper=100)

    # 5.7  Attention flag
    opened = ~is_closed
    att = pd.Series("Monitor", index=df.index)
    att[opened & aged] = "Action required"
    att[opened & aged & ((risk >= 70) | breach)] = "Escalate"

    # 5.8  Age range banding
    ar = pd.cut(
        age,
        [-1, 30, 60, 90, float("inf")],
        labels=["0-30 days", "31-60 days", "61-90 days", ">90 Days"],
    ).astype("string")

    # 5.9  Assemble detail dataframe
    detail = df.copy()
    detail["Record ID"] = text(df, m, "id")
    detail["AssignedGroup"] = group
    detail["Priority"] = priority
    detail["Status"] = status_display
    detail["Report Category"] = category
    detail["Ageing Days (Calculated)"] = age
    detail["Days Since Last Update"] = since
    detail["Age Range"] = ar
    detail["SLA Breach Flag (Yes/No)"] = breach.map({True: "Yes", False: "No"})
    detail["Risk Score"] = risk
    detail["Attention"] = att

    detail = detail[detail["Ageing Days (Calculated)"].fillna(-1) >= 0].copy()
    detail = detail.sort_values(["Risk Score", "Ageing Days (Calculated)"], ascending=[False, False]).reset_index(drop=True)

    # 5.10  Stale records subset and summary
    stale = detail[detail["Days Since Last Update"] > stale_days].sort_values(["AssignedGroup", "Days Since Last Update"]).copy()
    if not stale.empty:
        ss = (
            stale.groupby("AssignedGroup", dropna=False)
            .agg(
                Stale_Ticket_Count=("Record ID", "count"),
                Max_Days_Since_Update=("Days Since Last Update", "max"),
            )
            .reset_index()
            .sort_values(["Stale_Ticket_Count", "Max_Days_Since_Update"], ascending=False)
            .reset_index(drop=True)
        )
    else:
        ss = pd.DataFrame(columns=["AssignedGroup", "Stale_Ticket_Count", "Max_Days_Since_Update"])

    # 5.11  Ageing summary pivot
    if not detail.empty:
        ages = detail.pivot_table(
            index="AssignedGroup", columns="Age Range", values="Record ID",
            aggfunc="count", fill_value=0, observed=False,
        ).reset_index()
        for c in [">90 Days", "31-60 days", "61-90 days"]:
            if c not in ages:
                ages[c] = 0
        ages = ages[["AssignedGroup", ">90 Days", "31-60 days", "61-90 days"]]
        ages["Grand Total"] = ages.iloc[:, 1:4].sum(axis=1)
        ages = ages.sort_values(["Grand Total", "AssignedGroup"], ascending=[False, True]).reset_index(drop=True)
    else:
        ages = pd.DataFrame(columns=["AssignedGroup", ">90 Days", "31-60 days", "61-90 days", "Grand Total"])

    # 5.12  Executive summary metrics
    top_group = ages.iloc[0]["AssignedGroup"] if not ages.empty else "N/A"
    stale_count = int(stale_flag.sum())
    total_aged = int(aged.sum())
    escalate_count = int((att == "Escalate").sum())
    gt90 = int((age > 90).sum())
    open_count = int(opened.sum())

    summary = pd.DataFrame({
        "Metric": [
            "Report date",
            "Rows received",
            "Open records",
            "Aged open records",
            "Escalate",
            f"Stale aged records > {stale_days} days since update",
            ">90 day aged records",
            "Top support group",
        ],
        "Value": [
            str(rd.date()),
            str(len(df)),
            str(open_count),
            str(total_aged),
            str(escalate_count),
            str(stale_count),
            str(gt90),
            str(top_group),
        ],
    })

    # 6.x  Insights & Recommendations (inline here for simplicity)
    noun = record_noun + "s"
    total = len(df)
    pct = lambda v: f"{v/total*100:.1f}%" if total else "0.0%"
    band_31_60 = int(((age > 30) & (age <= 60)).sum())
    band_61_90 = int(((age > 60) & (age <= 90)).sum())
    band_gt90 = gt90
    stale_pct_val = stale_count / total * 100 if total else 0
    escalate_pct = escalate_count / total * 100 if total else 0
    breach_count = int(breach.sum())
    breach_pct = breach_count / total * 100 if total else 0
    avg_age = float(age.mean()) if len(age) else 0
    max_age = int(age.max()) if len(age) else 0

    top_stale_group = ss.iloc[0]["AssignedGroup"] if not ss.empty else "N/A"
    top_stale_count = int(ss.iloc[0]["Stale_Ticket_Count"]) if not ss.empty else 0
    top_aged_count = int(ages.iloc[0]["Grand Total"]) if not ages.empty else 0
    top_aged_group = ages.iloc[0]["AssignedGroup"] if not ages.empty else "N/A"

    def _pri(cond_crit, cond_high="always"):
        if callable(cond_crit):
            if cond_crit():
                return "Critical"
        elif cond_crit:
            return "Critical"
        if callable(cond_high) if callable(cond_high) else True:
            return "High"
        return "Medium"

    insights = pd.DataFrame([
        ["Portfolio Overview", "Aged Backlog", f"{total_aged} open aged {noun} with average age {avg_age:.0f} days, oldest {max_age} days.", "Prioritise aged records by risk score for weekly review.", "High", "Service Delivery Lead", "Weekly"],
        ["31-60 Day Pipeline", "Ageing Mix", f"{band_31_60} {noun} ({pct(band_31_60)}) are 31-60 days old.", "Proactive engagement to prevent further ageing.", "Medium", "Support Group Leads", "Weekly"],
        ["61-90 Day Exposure", "Ageing Mix", f"{band_61_90} {noun} ({pct(band_61_90)}) are 61-90 days old.", "Escalate to service delivery for resolution.", "High", "Service Delivery Lead", "Weekly"],
        [">90 Day Legacy Backlog", "Ageing Mix", f"{band_gt90} {noun} ({pct(band_gt90)}) exceed 90 days.", "Immediate executive intervention required.", "Critical" if band_gt90 > 0 else "Low", "Operations Leadership", "Weekly"],
        ["No Recent Update", "Staleness", f"{stale_count} {noun} ({pct(stale_count)}) stale (>{stale_days} days without update).", "Mandatory update cadence enforcement.", "Critical" if stale_pct_val >= 50 else "High", "Support Group Managers", "Twice weekly"],
        ["Largest Aged Backlog", "Concentration", f"{top_aged_count} aged {noun} in '{top_aged_group}'.", "Targeted root-cause review for top group.", "High", "Service Delivery Lead", "Weekly"],
        ["Largest Stale Backlog", "Concentration", f"{top_stale_count} stale {noun} in '{top_stale_group}'.", "Mandatory activity review for top stale group.", "High", "Support Group Manager", "Twice weekly"],
        ["Escalation Exposure", "Risk", f"{escalate_count} {noun} ({pct(escalate_count)}) flagged Escalate.", "Daily triage for escalated records.", "Critical" if escalate_count > 0 else "Low", "Incident Governance Lead", "Daily"],
        ["Breach Exposure", "SLA", f"{breach_count} {noun} ({pct(breach_count)}) with SLA breach.", "SLA compliance review with service owners.", "Critical" if breach_count > 0 else "Low", "SLA Manager", "Weekly"],
        ["Operational Hygiene", "Data Quality", "Ensure all records have valid IDs, assigned groups, and dates.", "Data quality audit on incomplete records.", "Medium", "Reporting Owner", "Every run"],
        ["Backlog Burn-down", "Closure Strategy", f"Total aged: {total_aged}, >90 days: {band_gt90}, stale: {stale_count}.", "Structured closure campaign targeting legacy records.", "High", "Operations Leadership", "Weekly"],
    ], columns=["Analysis Area", "Insight", "Detailed Observation", "Recommendation / Corrective Action", "Priority", "Suggested Owner", "Review Frequency"])

    # Build Excel workbook
    excel_bytes = _build_excel_workbook(detail, stale, ss, ages, summary, insights, record_noun)

    return excel_bytes, detail, summary, ages


# ---------------------------------------------------------------------------
# 7.x  Excel Workbook Generation
# ---------------------------------------------------------------------------
def _build_excel_workbook(detail, stale, ss, ages, summary, insights, record_noun):
    """Build the full multi-sheet Excel workbook and return bytes."""

    # 7.1  Initial pandas write of 6 sheets
    import io
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="Executive Summary", index=False)
        detail.to_excel(writer, sheet_name="Aged Incidents", index=False)
        stale.to_excel(writer, sheet_name="Stale Tickets", index=False)
        ss.to_excel(writer, sheet_name="Stale Ticket Summary", index=False)
        ages.to_excel(writer, sheet_name="Ageing Summary", index=False, startrow=2)
        insights.to_excel(writer, sheet_name="Insights Recommendations", index=False)

    buf.seek(0)
    wb = load_workbook(buf)

    header_fill = PatternFill(start_color="17365D", end_color="17365D", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF")

    # 7.2  Global header styling for every sheet
    for ws in wb.worksheets:
        ws.sheet_view.showGridLines = False
        for cell in ws[1]:
            cell.fill = header_fill
            cell.font = header_font

    # --- Drilldown column list ---
    dd_cols = [
        "Record ID", "AssignedGroup", "Priority", "Status", "Report Category",
        "Ageing Days (Calculated)", "Days Since Last Update", "Age Range",
        "SLA Breach Flag (Yes/No)", "Risk Score", "Attention",
    ]

    # 7.3  add_drilldown helper
    ageing_anchors = {}
    stale_anchors = {}

    def add_drilldown(wb, name, title, groups, columns):
        anchors = {}
        ws = wb.create_sheet(title=name)
        # Title banner
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
        ws.cell(1, 1, title).font = Font(bold=True, size=13, color="FFFFFF")
        ws.cell(1, 1).fill = header_fill
        row = 3
        for key, subset in groups:
            if subset.empty:
                continue
            anchors[str(key)] = row
            # Section header
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=8)
            ws.cell(row, 1, f"{key} | {len(subset)} record(s)")
            ws.cell(row, 1).font = Font(bold=True, size=11)
            ws.cell(row, 1).fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
            row += 1
            # Column headers
            for ci, col_name in enumerate(columns, 1):
                ws.cell(row, ci, col_name)
                ws.cell(row, ci).font = Font(bold=True)
                ws.cell(row, ci).fill = PatternFill(start_color="9FC5EC", end_color="9FC5EC", fill_type="solid")
            row += 1
            # Data rows
            for _, data_row in subset.iterrows():
                for ci, col_name in enumerate(columns, 1):
                    val = data_row.get(col_name, "")
                    ws.cell(row, ci, val if pd.notna(val) else "")
                    ws.cell(row, ci).alignment = Alignment(vertical="top", wrap_text=True)
                row += 1
            row += 2  # separator
        return anchors

    # 7.4  Wire Ageing Drilldown
    if not detail.empty and not ages.empty:
        ageing_groups = []
        for _, arow in ages.iterrows():
            group_name = arow["AssignedGroup"]
            for band in [">90 Days", "31-60 days", "61-90 days"]:
                subset = detail[(detail["AssignedGroup"] == group_name) & (detail["Age Range"] == band)]
                ageing_groups.append((f"{group_name} | {band}", subset))
        ageing_anchors = add_drilldown(wb, "Ageing Drilldown", "Ageing Drilldown", ageing_groups, dd_cols)

    # 7.5  Wire Stale Drilldown
    if not stale.empty:
        stale_groups = [(g, sub) for g, sub in stale.groupby("AssignedGroup", sort=False)]
        stale_anchors = add_drilldown(wb, "Stale Drilldown", "Stale Drilldown", stale_groups, dd_cols)

    # 7.6  Ageing Summary — manual title + hyperlinks
    ws_as = wb["Ageing Summary"]
    ws_as.merge_cells("A1:E1")
    ws_as.cell(1, 1, "All Support Groups by Aged Record Count").font = Font(bold=True, size=13, color="FFFFFF")
    ws_as.cell(1, 1).fill = header_fill
    ws_as.merge_cells("A2:E2")
    ws_as.cell(2, 1, "Count cells link to Ageing Drilldown details").font = Font(italic=True, color="A9B7D6")

    for r in range(4, ws_as.max_row + 1):
        group_name = ws_as.cell(r, 1).value
        if not group_name:
            continue
        for col_idx, band in [(2, ">90 Days"), (3, "31-60 days"), (4, "61-90 days")]:
            cell = ws_as.cell(r, col_idx)
            if cell.value and cell.value != 0:
                key = f"{group_name} | {band}"
                if key in ageing_anchors:
                    cell.hyperlink = f"#'Ageing Drilldown'!A{ageing_anchors[key]}"
                    cell.font = Font(color="0563C1", underline="single")

    # 7.7  Stale Ticket Summary — hyperlinks
    ws_sts = wb["Stale Ticket Summary"]
    for r in range(2, ws_sts.max_row + 1):
        group_name = ws_sts.cell(r, 1).value
        count_cell = ws_sts.cell(r, 2)
        if group_name and count_cell.value and count_cell.value != 0:
            if str(group_name) in stale_anchors:
                count_cell.hyperlink = f"#'Stale Drilldown'!A{stale_anchors[str(group_name)]}"
                count_cell.font = Font(color="0563C1", underline="single")

    # 7.8  Excel Table objects on 4 sheets
    def _add_table(ws, name):
        if ws.max_row < 1 or ws.max_column < 1:
            return
        last_col = ws.cell(1, ws.max_column).column_letter
        last_row = ws.max_row
        tab = Table(displayName=name, ref=f"A1:{last_col}{last_row}")
        tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        ws.add_table(tab)

    _add_table(wb["Aged Incidents"], "AgedRecords")
    _add_table(wb["Stale Tickets"], "StaleRecords")
    _add_table(wb["Stale Ticket Summary"], "StaleSummary")
    _add_table(wb["Insights Recommendations"], "InsightsRecommendations")

    # 7.9  Formatting pass for Ageing Summary, Stale Ticket Summary, drilldowns
    from openpyxl.utils import get_column_letter

    def _format_summary_sheet(ws):
        for r in range(1, ws.max_row + 1):
            ws.row_dimensions[r].height = 15
            for c in range(1, ws.max_column + 1):
                cell = ws.cell(r, c)
                cell.alignment = Alignment(wrap_text=False)
                val = str(cell.value) if cell.value else ""
                width = min(max(len(val) + 2, 10), 55)
                col_letter = get_column_letter(c)
                cur = ws.column_dimensions[col_letter].width or 10
                ws.column_dimensions[col_letter].width = max(cur, width)

    for sname in ["Ageing Summary", "Stale Ticket Summary", "Ageing Drilldown", "Stale Drilldown"]:
        if sname in wb.sheetnames:
            _format_summary_sheet(wb[sname])

    # 7.10  Executive Summary formatting
    ws_es = wb["Executive Summary"]
    ws_es.column_dimensions["A"].width = 42
    ws_es.column_dimensions["B"].width = 34
    for r in range(1, ws_es.max_row + 1):
        for c in range(1, ws_es.max_column + 1):
            ws_es.cell(r, c).alignment = Alignment(wrap_text=True, vertical="top")

    # 7.11  Insights Recommendations formatting
    ws_ir = wb["Insights Recommendations"]
    col_widths = [24, 28, 62, 68, 14, 24, 18]
    for i, w in enumerate(col_widths, 1):
        ws_ir.column_dimensions[ws_ir.cell(1, i).column_letter].width = w
    for r in range(1, ws_ir.max_row + 1):
        if r >= 2:
            ws_ir.row_dimensions[r].height = 30
        for c in range(1, ws_ir.max_column + 1):
            ws_ir.cell(r, c).alignment = Alignment(wrap_text=True, vertical="top")

    # Priority column colour-coding (column E, index 5)
    priority_colours = {
        "critical": ("FFC7CE", "9C0006"),
        "high": ("F8CBAD", "C65911"),
        "medium": ("FFEB9C", "9C6500"),
        "low": ("C6EFCE", "006100"),
    }
    for r in range(2, ws_ir.max_row + 1):
        cell = ws_ir.cell(r, 5)
        val = str(cell.value).strip().lower() if cell.value else ""
        if val in priority_colours:
            fill_hex, font_hex = priority_colours[val]
            cell.fill = PatternFill(start_color=fill_hex, end_color=fill_hex, fill_type="solid")
            cell.font = Font(bold=True, color=font_hex)
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Save to bytes
    out_buf = io.BytesIO()
    wb.save(out_buf)
    return out_buf.getvalue()


# ---------------------------------------------------------------------------
# 10.  render_report_table (Styler-based cell colouring)
# ---------------------------------------------------------------------------
def render_report_table(dataframe):
    if dataframe is None or dataframe.empty:
        st.info("No rows to display.")
        return
    styled = (
        dataframe.style
        .set_properties(**{"background-color": THEME["table_bg"], "color": "#000000"})
        .set_table_styles([
            {"selector": "th", "props": [
                ("background-color", THEME["table_header_bg"]),
                ("color", "#000000"), ("font-weight", "bold")]},
            {"selector": "td", "props": [("color", "#000000")]},
        ])
    )
    st.dataframe(styled, use_container_width=True, hide_index=True)


# ---------------------------------------------------------------------------
# 9.  save_to_onedrive
# ---------------------------------------------------------------------------
def save_to_onedrive(data, filename, output_dir=DEFAULT_OUTPUT_DIR):
    if not output_dir.exists():
        raise FileNotFoundError(f"Output folder does not exist: {output_dir}")
    p = output_dir / filename
    p.write_bytes(data)
    return p


# ---------------------------------------------------------------------------
# 2.x  Navigation, hero banner, home page
# ---------------------------------------------------------------------------

def render_home():
    st.subheader("Ticket Ageing Workspace")
    st.caption("Select a module below to begin analysing ticket data. Column names are auto-detected — upload as-is from your ITSM tool.")
    cols = st.columns(5)
    for col, (name, cfg) in zip(cols, MODULES.items()):
        with col:
            st.markdown(
                f"""<div class="module-card" style="--card-accent:{cfg['accent']}">
  <div class="card-badge" style="background:{cfg['accent']}">{cfg['icon']}</div>
  <h3>{name}</h3>
  <p>{cfg['description']}</p>
</div>""",
                unsafe_allow_html=True,
            )
            if st.button(f"Open {name}", key=f"open_{norm(name)}", use_container_width=True):
                st.session_state.selected_module = name
                st.rerun()


def render_module_workspace(module_name):
    cfg = MODULES[module_name]
    key_ns = norm(module_name)

    # Module header
    st.markdown(
        f"""<div style="border-left:5px solid {cfg['accent']};padding:1rem 1.4rem;
background:{THEME['surface']};border-radius:0 10px 10px 0;margin-bottom:1.2rem">
  <div style="font-size:.72rem;text-transform:uppercase;letter-spacing:.12em;
color:{THEME['muted']}">{cfg['icon']}</div>
  <div style="font-size:1.2rem;font-weight:700;color:{THEME['heading']}">{cfg['title']}</div>
  <div style="font-size:.85rem;color:{THEME['muted']}">{cfg['description']}</div>
</div>""",
        unsafe_allow_html=True,
    )

    # 4.3  Data source radio
    source = st.radio(
        "Data source",
        ["Upload from local system", "Import from ServiceNow"],
        horizontal=True,
        key=f"{key_ns}_source_mode",
    )

    df = None

    # 4.4  File uploader
    if source == "Upload from local system":
        uploaded = st.file_uploader(
            "Upload ticket export",
            type=["xlsx", "xls", "csv", "txt", "tsv"],
            key=f"upload_{key_ns}",
        )
        if uploaded:
            with st.spinner(f"Loading {module_name} data..."):
                df = load_local(uploaded)

    # 4.5  ServiceNow import
    else:
        with st.expander("ServiceNow connection settings", expanded=False):
            sn_url = st.text_input("Instance URL", placeholder="https://your-instance.service-now.com", key=f"{key_ns}_sn_url")
            sn_mode = st.selectbox("Authentication", ["Bearer token", "Basic authentication"], key=f"{key_ns}_sn_auth")
            sn_token = st.text_input("Bearer token", type="password", key=f"{key_ns}_sn_token") if sn_mode == "Bearer token" else None
            sn_user = st.text_input("Username", key=f"{key_ns}_sn_user") if sn_mode != "Bearer token" else None
            sn_pass = st.text_input("Password", type="password", key=f"{key_ns}_sn_pass") if sn_mode != "Bearer token" else None
            sn_query = st.text_input("Encoded query", value="active=true", key=f"{key_ns}_sn_query")
            sn_limit = st.number_input("Maximum records", 100, 10000, 5000, key=f"{key_ns}_sn_limit")

            if st.button("Import from ServiceNow", key=f"{key_ns}_sn_import"):
                try:
                    with st.spinner("Importing from ServiceNow..."):
                        df = import_servicenow(
                            sn_url, sn_mode, sn_user or "", sn_pass or "", sn_token or "", sn_query, sn_limit,
                        )
                    st.success(f"Imported {len(df)} records from ServiceNow.")
                except Exception as exc:
                    st.error(str(exc))

        # Restore previously imported data from session state
        data_key = f"data_{key_ns}"
        if df is not None:
            st.session_state[data_key] = df
        elif data_key in st.session_state:
            df = st.session_state[data_key]

    # For file uploads, store in session state too
    if source == "Upload from local system" and df is not None:
        st.session_state[f"data_{key_ns}"] = df
    elif source == "Upload from local system":
        data_key = f"data_{key_ns}"
        if data_key in st.session_state:
            df = st.session_state[data_key]

    # 4.7  No data → show guidance and return
    if df is None or (hasattr(df, "empty") and df.empty):
        st.info(
            f"Upload or import a {cfg['record_noun']} export to begin analysis. "
            "Column names do not need to match an exact template — the app auto-detects fields from your ITSM tool's export format."
        )
        return

    st.success(f"Loaded {len(df):,} {cfg['record_noun']} records.")

    # --- 8.2  Run analysis ---
    try:
        with st.spinner(f"Running {module_name} ageing analysis..."):
            excel_bytes, detail_df, summary_df, ageing_summary_df = build_report(
                df, as_of, threshold, stale_days, cfg["record_noun"],
            )
    except Exception as exc:
        st.error(str(exc))
        return

    # --- 8.3  KPI metric cards ---
    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Rows loaded", f"{len(df):,}")
    k2.metric("Open", f"{int((detail_df['Ageing Days (Calculated)'].notna()).sum()):,}")
    k3.metric("Aged", f"{len(detail_df):,}")
    k4.metric("Stale", f"{len(detail_df[detail_df['Days Since Last Update'] > stale_days]):,}", help=f"Records with no update in >{stale_days} days")
    k5.metric("Escalate", f"{int((detail_df['Attention'] == 'Escalate').sum()):,}")

    st.markdown("---")

    # --- 8.5  Ageing Summary table ---
    st.subheader("All Support Groups by Aged Record Count")
    render_report_table(ageing_summary_df)

    st.markdown("---")

    # --- 8.6 & 8.7  Download and Save buttons ---
    d1, d2 = st.columns(2)
    with d1:
        st.download_button(
            label=f"Download {cfg['output_filename']}",
            data=excel_bytes,
            file_name=cfg["output_filename"],
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key=f"download_{key_ns}",
        )
    with d2:
        if st.button(f"Save report to OneDrive AgedINC folder", key=f"save_{key_ns}"):
            try:
                saved_path = save_to_onedrive(excel_bytes, cfg["output_filename"])
                st.success(f"Report saved to: {saved_path}")
            except Exception as exc:
                st.error(str(exc))


# --- Hero banner (always visible) ---
st.markdown(
    """<section class="ageing-hero">
  <div class="ageing-eyebrow">IT Service Management Intelligence</div>
  <h1 class="ageing-title">Ageing Analysis and Reporting Agent</h1>
  <div class="ageing-subtitle">One workspace for ageing visibility across
  Incidents, Service Requests, Problems, Changes and Releases.</div>
</section>""",
    unsafe_allow_html=True,
)

# --- Sidebar navigation ---
if "selected_module" not in st.session_state:
    st.session_state.selected_module = "Home"

with st.sidebar:
    st.markdown("### Navigation")
    nav_options = ["Home"] + list(MODULES.keys())
    nav_choice = st.radio(
        "Go to",
        nav_options,
        index=nav_options.index(st.session_state.selected_module),
        label_visibility="collapsed",
        key="nav_radio",
    )
    st.session_state.selected_module = nav_choice

    st.markdown("---")
    if st.session_state.selected_module != "Home":
        threshold = st.number_input("Aged threshold (days)", 1, 365, 30)
        stale_days = st.number_input("No-update threshold (days)", 1, 90, 7)
        as_of = st.date_input("Report as-of date", date.today())
        st.caption(f"Output folder: {DEFAULT_OUTPUT_DIR}")

# --- Branch to home or module workspace ---
if st.session_state.selected_module == "Home":
    render_home()
else:
    render_module_workspace(st.session_state.selected_module)
