import io
import os
import re
import sqlite3
import time
import urllib.parse
from datetime import datetime, timedelta

import pandas as pd
import requests
import streamlit as st
from docx import Document
from docx.shared import Pt
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from paywall import require_subscription

# ==============================================================================
# PAGE CONFIG & ENTERPRISE STYLING
# ==============================================================================
st.set_page_config(
    page_title="SiteRadar UK | Builder Revenue & Planning OS",
    page_icon="🏗️",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown("""
<style>
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    [data-testid="stToolbar"] {visibility: hidden;}
    .stApp {background-color: #F8FAFC;}
    .block-container {padding-top: 1.15rem; padding-bottom: 2.5rem; max-width: 1440px;}

    .hero-card {
        background: linear-gradient(125deg, #0B1120 0%, #1E293B 58%, #1D4ED8 100%);
        border: 1px solid #334155;
        border-radius: 16px;
        padding: 22px 28px;
        margin-bottom: 16px;
        box-shadow: 0 12px 28px -8px rgba(15, 23, 42, 0.28);
    }
    .hero-top {
        display: flex;
        justify-content: space-between;
        align-items: center;
        flex-wrap: wrap;
        gap: 10px;
        margin-bottom: 8px;
    }
    .hero-badge {
        display: inline-block;
        background: rgba(59, 130, 246, 0.22);
        border: 1px solid rgba(147, 197, 253, 0.45);
        color: #BFDBFE;
        font-size: 0.72rem;
        font-weight: 700;
        padding: 4px 12px;
        border-radius: 999px;
        letter-spacing: 0.06em;
        text-transform: uppercase;
    }
    .hero-live {
        display: inline-flex;
        align-items: center;
        gap: 6px;
        background: rgba(16, 185, 129, 0.16);
        border: 1px solid rgba(52, 211, 153, 0.45);
        color: #A7F3D0;
        font-size: 0.72rem;
        font-weight: 600;
        padding: 4px 11px;
        border-radius: 999px;
    }
    .hero-title {
        font-size: 1.75rem;
        font-weight: 700;
        color: #FFFFFF;
        margin: 0;
        line-height: 1.2;
        letter-spacing: -0.015em;
    }
    .hero-sub {
        font-size: 0.93rem;
        color: #CBD5E1;
        margin-top: 6px;
        max-width: 860px;
    }

    .toolbar-card {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 14px;
        padding: 16px 20px 10px 20px;
        margin-bottom: 14px;
        box-shadow: 0 2px 10px rgba(15, 23, 42, 0.04);
    }

    div[data-testid="metric-container"] {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-top: 3px solid #2563EB;
        padding: 15px 18px;
        border-radius: 12px;
        box-shadow: 0 2px 10px rgba(15, 23, 42, 0.04);
    }
    div[data-testid="metric-container"] [data-testid="stMetricLabel"] {
        font-size: 0.78rem;
        font-weight: 600;
        color: #475569;
        text-transform: uppercase;
        letter-spacing: 0.03em;
    }
    div[data-testid="metric-container"] [data-testid="stMetricValue"] {
        font-size: 1.55rem;
        font-weight: 700;
        color: #0F172A;
    }

    .stTabs [data-baseweb="tab-list"] {
        gap: 8px;
        margin-bottom: 14px;
        background: #FFFFFF;
        padding: 6px;
        border-radius: 12px;
        border: 1px solid #E2E8F0;
    }
    .stTabs [data-baseweb="tab"] {
        background-color: transparent;
        border-radius: 8px;
        padding: 9px 16px;
        border: none;
        font-weight: 600;
        color: #334155;
    }
    .stTabs [aria-selected="true"] {
        background-color: #1D4ED8 !important;
        color: #FFFFFF !important;
    }

    .brief-box {
        background: #FFFFFF;
        border: 1px solid #CBD5E1;
        border-left: 4px solid #2563EB;
        border-radius: 10px;
        padding: 14px 18px;
        margin-bottom: 14px;
        color: #0F172A;
        font-size: 0.92rem;
    }
    .alert-gold {
        background: #FFFBEB;
        border: 1px solid #FDE68A;
        border-left: 4px solid #D97706;
        border-radius: 10px;
        padding: 14px 18px;
        margin-bottom: 14px;
        color: #78350F;
        font-size: 0.92rem;
    }
    .sms-bubble {
        background: #DCFCE7;
        border: 1px solid #86EFAC;
        border-radius: 14px 14px 14px 4px;
        padding: 14px 16px;
        color: #14532D;
        font-size: 0.92rem;
        line-height: 1.45;
        margin: 8px 0 12px 0;
    }
    .summary-strip {
        background: #EFF6FF;
        border: 1px solid #BFDBFE;
        color: #1E3A8A;
        border-radius: 10px;
        padding: 10px 14px;
        margin-bottom: 12px;
        font-size: 0.86rem;
    }
</style>
""", unsafe_allow_html=True)

st.markdown("""
<div class="hero-card">
    <div class="hero-top">
        <span class="hero-badge">SiteRadar UK &bull; Builder Revenue &amp; Planning OS</span>
        <span class="hero-live">&#9679; Missed-Call Recovery &amp; 34-Region Live Sync</span>
    </div>
    <div class="hero-title">🏗️ SiteRadar UK — Win More Jobs, Recover Lost Quotes, Protect Margins</div>
    <div class="hero-sub">Catch missed calls while on site, automatically cross-reference callers against live UK planning approvals, chase unaccepted quotes, and lock in variation sign-offs in 30 seconds.</div>
</div>
""", unsafe_allow_html=True)

# ==============================================================================
# PAYWALL GATE
# ==============================================================================
subscriber_email = require_subscription()
is_admin = bool(st.session_state.get("is_admin", False))
active_label = f"Admin Console ({subscriber_email})" if is_admin else f"SiteRadar Pro ({subscriber_email})"
user_key = str(subscriber_email or "member@siteradar.co.uk").strip().lower()

# ==============================================================================
# PERSISTENT LOCAL DATABASE (SQLITE — ZERO EXTRA DEPENDENCIES)
# ==============================================================================
DB_PATH = "siteradar_crm.db"


def _init_db():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute("""
        CREATE TABLE IF NOT EXISTS builder_profile (
            user_email TEXT PRIMARY KEY,
            company_name TEXT,
            phone TEXT,
            trade_type TEXT,
            google_review_url TEXT,
            missed_call_template TEXT
        )
    """)
    c.execute("""
        CREATE TABLE IF NOT EXISTS missed_calls (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_email TEXT,
            caller_name TEXT,
            caller_phone TEXT,
            postcode TEXT,
            job_notes TEXT,
            planning_match TEXT,
            est_value INTEGER,
            sms_sent INTEGER,
            created_at TEXT
        )
    """)
    c.execute("""
        CREATE TABLE IF NOT EXISTS quotes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_email TEXT,
            client_name TEXT,
            client_phone TEXT,
            postcode TEXT,
            job_title TEXT,
            quote_value INTEGER,
            sent_date TEXT,
            status TEXT,
            followups_sent INTEGER DEFAULT 0
        )
    """)
    conn.commit()
    conn.close()


_init_db()


def load_builder_profile(email: str) -> dict:
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute(
        "SELECT company_name, phone, trade_type, google_review_url, missed_call_template FROM builder_profile WHERE user_email = ?",
        (email,),
    )
    row = c.fetchone()
    conn.close()
    default_tpl = (
        "Hi, sorry I missed your call — I'm currently on site with tools! "
        "Reply with your postcode and a quick note on the work you need, "
        "and I'll get right back to you today. — {company}"
    )
    if row:
        return {
            "company_name": row[0] or "Your Company Name Ltd",
            "phone": row[1] or "07700 900123",
            "trade_type": row[2] or "Extensions & General Building",
            "google_review_url": row[3] or "",
            "missed_call_template": row[4] or default_tpl,
        }
    return {
        "company_name": "Your Company Name Ltd",
        "phone": "07700 900123",
        "trade_type": "Extensions & General Building",
        "google_review_url": "",
        "missed_call_template": default_tpl,
    }


def save_builder_profile(email: str, company: str, phone: str, trade: str, review_url: str, tpl: str):
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    c.execute(
        """
        INSERT INTO builder_profile (user_email, company_name, phone, trade_type, google_review_url, missed_call_template)
        VALUES (?, ?, ?, ?, ?, ?)
        ON CONFLICT(user_email) DO UPDATE SET
            company_name=excluded.company_name,
            phone=excluded.phone,
            trade_type=excluded.trade_type,
            google_review_url=excluded.google_review_url,
            missed_call_template=excluded.missed_call_template
        """,
        (email, company, phone, trade, review_url, tpl),
    )
    conn.commit()
    conn.close()


def format_uk_e164(phone_raw: str) -> str:
    digits = re.sub(r"[^\d+]", "", str(phone_raw or "").strip())
    if digits.startswith("00"):
        digits = "+" + digits[2:]
    elif digits.startswith("0") and len(digits) >= 10:
        digits = "+44" + digits[1:]
    elif digits.startswith("44") and not digits.startswith("+"):
        digits = "+" + digits
    return digits


def make_whatsapp_url(phone_raw: str, message: str) -> str:
    e164 = format_uk_e164(phone_raw).replace("+", "")
    return f"https://wa.me/{e164}?text={urllib.parse.quote(message)}"


def twilio_configured() -> bool:
    try:
        return all(
            bool(st.secrets.get(k))
            for k in ("TWILIO_ACCOUNT_SID", "TWILIO_AUTH_TOKEN", "TWILIO_PHONE_NUMBER")
        )
    except Exception:
        return False


def send_twilio_sms(to_phone: str, body: str) -> tuple[bool, str]:
    if not twilio_configured():
        return False, "Twilio keys not configured in st.secrets (using instant WhatsApp/Simulator mode)."
    sid = st.secrets["TWILIO_ACCOUNT_SID"]
    token = st.secrets["TWILIO_AUTH_TOKEN"]
    from_num = st.secrets["TWILIO_PHONE_NUMBER"]
    e164_to = format_uk_e164(to_phone)
    try:
        resp = requests.post(
            f"https://api.twilio.com/2010-04-01/Accounts/{sid}/Messages.json",
            data={"To": e164_to, "From": from_num, "Body": body},
            auth=(sid, token),
            timeout=10,
        )
        if resp.status_code in (200, 201):
            return True, f"Live SMS delivered to {e164_to}."
        return False, f"Twilio error ({resp.status_code}): {resp.text[:160]}"
    except Exception as exc:
        return False, f"SMS request failed: {exc}"


# ==============================================================================
# PLANNING INTELLIGENCE ENGINE (34 UK REGIONS)
# ==============================================================================
REGIONAL_CENTRES = {
    "Norfolk & Norwich (NR / Great Yarmouth / Broads)": (52.6309, 1.3800, 45),
    "West Norfolk & King's Lynn (PE30–PE38)": (52.7517, 0.3956, 35),
    "Suffolk & Ipswich (IP / CO)": (52.0567, 1.1482, 32),
    "Cambridgeshire & Peterborough (CB / PE)": (52.2053, 0.1218, 28),
    "Essex — Chelmsford & Mid-Essex (CM)": (51.7356, 0.4685, 22),
    "Essex — Colchester & Tendring (CO)": (51.8959, 0.8919, 24),
    "Hertfordshire — St Albans & Mid-Herts (AL / SG)": (51.7520, -0.3360, 18),
    "Bedfordshire & Milton Keynes (LU / MK)": (52.0406, -0.7594, 20),
    "Greater London — South West & Surrey Border (SW / TW / KT)": (51.4400, -0.3000, 8),
    "Greater London — South East & Kent Border (SE / BR / CR)": (51.4000, -0.0200, 8),
    "Greater London — North & West (N / NW / HA / UB)": (51.5800, -0.2200, 8),
    "Greater London — East & Essex Border (E / IG / RM)": (51.5600, 0.0800, 8),
    "Surrey — Guildford & Woking (GU / KT)": (51.2362, -0.5704, 18),
    "Kent — Maidstone & Mid-Kent (ME / TN)": (51.2787, 0.5217, 20),
    "Kent — Canterbury & East Kent (CT)": (51.2802, 1.0789, 22),
    "Sussex — Brighton & Mid-Sussex (BN / RH)": (50.8225, -0.1372, 18),
    "Hampshire — Southampton & Winchester (SO)": (50.9097, -1.4044, 18),
    "Dorset — Bournemouth & Poole (BH)": (50.7192, -1.8808, 20),
    "Berkshire — Reading & Wokingham (RG)": (51.4543, -0.9781, 18),
    "Oxfordshire — Oxford & Cherwell (OX)": (51.7520, -1.2577, 18),
    "Bristol & Bath (BS / BA)": (51.4545, -2.5879, 16),
    "Gloucestershire — Cheltenham & Gloucester (GL)": (51.8642, -2.2382, 20),
    "Devon — Exeter & South Devon (EX / TQ)": (50.7184, -3.5339, 24),
    "West Midlands — Birmingham & Solihull (B)": (52.4862, -1.8904, 14),
    "East Midlands — Nottingham & Derby (NG / DE)": (52.9548, -1.1581, 18),
    "East Midlands — Leicester (LE)": (52.6369, -1.1398, 18),
    "North West — Greater Manchester (M / SK / WA)": (53.4808, -2.2426, 14),
    "North West — Liverpool & Merseyside (L / CH)": (53.4084, -2.9916, 14),
    "Yorkshire — Leeds & Bradford (LS / BD)": (53.8008, -1.5491, 14),
    "Yorkshire — Sheffield & South Yorks (S)": (53.3811, -1.4701, 16),
    "North East — Newcastle & Tyneside (NE)": (54.9783, -1.6178, 18),
    "Scotland — Edinburgh & Lothian (EH)": (55.9533, -3.1883, 16),
    "Scotland — Glasgow & Clyde (G)": (55.8642, -4.2518, 16),
    "Wales — Cardiff & Vale (CF)": (51.4816, -3.1791, 18),
}

TRADE_MAPPING = [
    ("New Builds & Self-Builds", ["new dwelling", "erection of dwelling", "erection of a dwelling", "demolition and erection", "self build", "self-build", "replacement dwelling", "barn conversion", "conversion of barn", "new house", "residential development"], 210000, "Phase 1: Groundworks & Main Build"),
    ("Extensions & Structural Builders", ["rear extension", "side extension", "front extension", "two storey", "two-storey", "single storey", "single-storey", "wrap around", "wrap-around", "ground floor extension", "first floor extension", "rear addition", "side addition", "extension"], 50000, "Phase 1: Immediate Tender"),
    ("Loft Conversions & Roofing", ["loft conversion", "dormer", "hip to gable", "hip-to-gable", "mansard", "roof extension", "re-roofing", "roof alterations", "raise roof"], 42000, "Phase 1–2: Structural & Roof"),
    ("Glazing, Orangeries & Bi-Folds", ["bi-fold", "bifold", "sliding doors", "orangery", "conservatory", "glazed", "sunroom", "fenestration", "roof lantern", "windows"], 18000, "Phase 2: First-Fix Watertight"),
    ("Kitchens & Interior Remodelling", ["remodelling", "internal and external alterations", "internal alterations", "external alterations", "alterations to dwelling", "open plan", "annexe", "annex", "holiday let", "alterations"], 25000, "Phase 3: Second-Fix Fit-Out"),
    ("Garage Conversions & Porches", ["garage conversion", "porch", "carport", "cart lodge", "cartlodge", "garage"], 16000, "Phase 1: Immediate Tender"),
    ("Garden Rooms & Outbuildings", ["outbuilding", "garden room", "summerhouse", "home office", "gym", "studio", "workshop"], 20000, "Phase 1: Standalone Build"),
    ("Landscaping, Driveways & Pools", ["swimming pool", "retaining wall", "driveway", "dropped kerb", "patio", "landscaping", "access"], 12000, "Phase 3: External Completion"),
    ("Solar, Heat Pumps & Eco-Retrofit", ["solar", "photovoltaic", "air source heat pump", "ground source", "battery storage", "ev charger"], 8500, "Phase 2–3: M&E Installation"),
    ("Commercial & Change of Use", ["change of use", "shopfront", "office", "warehouse", "industrial", "commercial"], 55000, "Commercial Tender"),
]

EXCLUDE_KEYWORDS = [
    "tree", "felling", "crown", "advertisement", "signage", "discharge of condition",
    "non-material amendment", "non material amendment", "amendment to", "certificate of lawfulness",
    "s73", "variation of condition", "prior approval", "telecom", "mast", "ash", "oak", "sycamore", "hedgerow"
]

_EXCLUDE_RE = re.compile("|".join(re.escape(k) for k in EXCLUDE_KEYWORDS), re.IGNORECASE)
_COMPILED_TRADES = [
    (t_lbl, re.compile("|".join(re.escape(kw) for kw in kws), re.IGNORECASE), b_val, ph)
    for t_lbl, kws, b_val, ph in TRADE_MAPPING
]


def estimate_guide_value(matched_vals: list[int]) -> int:
    if not matched_vals:
        return 0
    ordered = sorted(matched_vals, reverse=True)
    primary = ordered[0]
    secondary_uplift = int(round(sum(ordered[1:]) * 0.25))
    return primary + secondary_uplift


def _classify_description(desc: str):
    if not desc or _EXCLUDE_RE.search(desc):
        return None
    trades, matched_vals, top_val, phase = [], [], 0, "Phase 1: Immediate Tender"
    for t_lbl, rx, b_val, ph in _COMPILED_TRADES:
        if rx.search(desc):
            trades.append(t_lbl)
            matched_vals.append(b_val)
            if b_val >= top_val:
                top_val, phase = b_val, ph
    if not trades:
        return None
    return ", ".join(trades), estimate_guide_value(matched_vals), phase


def _rescore_cached_df(df_in: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    if df_in.empty or "Description" not in df_in.columns:
        return df_in, 0
    keep_rows = []
    removed = 0
    for row in df_in.to_dict("records"):
        desc = str(row.get("Description") or "")
        classified = _classify_description(desc)
        if not classified:
            removed += 1
            continue
        row["Trade Categories"], row["Est. Guide Value (£)"], row["Supply Timing"] = classified
        keep_rows.append(row)
    return pd.DataFrame(keep_rows), removed


@st.cache_data(ttl=3600, show_spinner=False)
def _load_indexed_database_cached(file_mtime: float) -> pd.DataFrame:
    if os.path.exists("uk_leads.csv.gz"):
        return pd.read_csv("uk_leads.csv.gz", compression="gzip")
    return pd.DataFrame()


def cross_reference_postcode(postcode_input: str) -> pd.DataFrame:
    """SiteRadar's unfair advantage: checks if an inbound caller's postcode has active UK planning applications."""
    clean_pc = re.sub(r"\s+", "", str(postcode_input or "").upper())
    if len(clean_pc) < 3:
        return pd.DataFrame()
    db_mtime = os.path.getmtime("uk_leads.csv.gz") if os.path.exists("uk_leads.csv.gz") else 0.0
    base_df = _load_indexed_database_cached(db_mtime)
    if base_df.empty or "Postcode" not in base_df.columns:
        return pd.DataFrame()
    pc_series = base_df["Postcode"].astype(str).str.upper().str.replace(r"\s+", "", regex=True)
    exact = base_df[pc_series == clean_pc]
    if not exact.empty:
        scored, _ = _rescore_cached_df(exact.head(5))
        return scored
    prefix = base_df[pc_series.str.startswith(clean_pc, na=False)]
    if not prefix.empty:
        scored, _ = _rescore_cached_df(prefix.head(5))
        return scored
    return pd.DataFrame()


def _fetch_live_planit(region_name: str, days_back: int = 45) -> tuple[pd.DataFrame, int]:
    lat, lng, radius_km = REGIONAL_CENTRES[region_name]
    cutoff_date = (datetime.now() - timedelta(days=days_back)).strftime("%Y-%m-%d")
    url = "https://www.planit.org.uk/api/applics/json"

    records = None
    for attempt in range(2):
        try:
            resp = requests.get(
                url,
                params={"lat": lat, "lng": lng, "krad": radius_km, "pg_sz": 200},
                headers={"User-Agent": "SiteRadarUK/2.0"},
                timeout=12,
            )
            if resp.status_code == 200:
                records = resp.json().get("records", [])
                break
        except Exception:
            if attempt == 0:
                time.sleep(0.5)

    if not records:
        return pd.DataFrame(), 0

    leads = []
    removed = 0
    for rec in records:
        filed = str(rec.get("start_date") or "")
        if filed and filed < cutoff_date:
            continue
        status = str(rec.get("app_state") or "Undecided")
        if any(b in status.lower() for b in ["withdrawn", "refused", "rejected", "invalid"]):
            removed += 1
            continue
        desc = str(rec.get("description") or "")
        classified = _classify_description(desc)
        if not classified:
            removed += 1
            continue
        trade_str, est_val, phase = classified
        other = rec.get("other_fields") or {}
        agent = next(
            (
                str(other[k]).strip()
                for k in ["agent_company", "agent_name", "applicant_name"]
                if other.get(k) and "see source" not in str(other[k]).lower()
            ),
            "Homeowner Direct",
        )
        is_app = any(w in status.lower() for w in ["permit", "approv", "grant"])
        addr = str(rec.get("address") or "")
        leads.append({
            "Region": region_name,
            "Council": str(rec.get("area_name") or ""),
            "Reference": str(rec.get("name") or ""),
            "Stage": "Approved (Ready to Build)" if is_app else "Submitted (Quote Window)",
            "Supply Timing": phase,
            "Filed Date": filed,
            "Trade Categories": trade_str,
            "Est. Guide Value (£)": est_val,
            "Site Address": addr,
            "Postcode": str(rec.get("postcode") or ""),
            "Architect / Agent": agent,
            "Description": desc,
            "Inspect Site": f"https://www.google.com/maps/search/?api=1&query={urllib.parse.quote(addr)}",
            "Portal Link": str(rec.get("url") or ""),
            "lat": rec.get("location_y"),
            "lon": rec.get("location_x"),
        })
    return pd.DataFrame(leads), removed


@st.cache_data(ttl=1800, show_spinner=False)
def _get_region_leads_cached(region_name: str, db_mtime: float) -> tuple[pd.DataFrame, int, bool]:
    base_df = _load_indexed_database_cached(db_mtime)
    short_prefix = region_name.split("(")[0].strip()
    if not base_df.empty and "Region" in base_df.columns:
        reg_df = base_df[
            (base_df["Region"] == region_name)
            | (base_df["Region"].astype(str).str.startswith(short_prefix))
        ].copy()
    else:
        reg_df = pd.DataFrame()

    reg_df, rem_csv = _rescore_cached_df(reg_df)

    live_df, rem_live = _fetch_live_planit(region_name, days_back=45)
    had_live = not live_df.empty
    if had_live:
        combined = pd.concat([live_df, reg_df], ignore_index=True)
        combined = combined.drop_duplicates(subset=["Reference"], keep="first")
    else:
        combined = reg_df

    if not combined.empty and "Filed Date" in combined.columns:
        combined = combined.sort_values(by="Filed Date", ascending=False)

    result_df = combined.drop(columns=["Region"], errors="ignore").reset_index(drop=True)
    return result_df, (rem_csv + rem_live), had_live


def get_region_leads(region_name: str) -> tuple[pd.DataFrame, int]:
    db_mtime = os.path.getmtime("uk_leads.csv.gz") if os.path.exists("uk_leads.csv.gz") else 0.0
    result_df, removed, had_live = _get_region_leads_cached(region_name, db_mtime)
    if result_df.empty or not had_live:
        _get_region_leads_cached.clear()
    return result_df, removed


# ==============================================================================
# DOCUMENT & EXPORT GENERATORS
# ==============================================================================
def build_styled_excel(df_export):
    buf = io.BytesIO()
    clean_df = df_export.drop(columns=["lat", "lon"], errors="ignore").copy()
    clean_df.to_excel(buf, index=False)
    buf.seek(0)

    wb = load_workbook(buf)
    ws = wb.active
    ws.title = "SiteRadar Leads"
    ws.views.sheetView[0].showGridLines = True

    header_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    header_font = Font(name="Calibri", color="FFFFFF", bold=True, size=11)
    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")
    link_font = Font(name="Calibri", color="1D4ED8", underline="single", size=10)
    body_font = Font(name="Calibri", color="0F172A", size=10)
    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )

    col_widths = {
        "Council": 18, "Reference": 18, "Stage": 25, "Supply Timing": 26,
        "Filed Date": 13, "Trade Categories": 30, "Est. Guide Value (£)": 18,
        "Site Address": 36, "Postcode": 12, "Architect / Agent": 26,
        "Description": 55, "Inspect Site": 16, "Portal Link": 16,
    }

    headers = [ws.cell(row=1, column=c).value for c in range(1, ws.max_column + 1)]
    ws.freeze_panes = "A2"
    ws.row_dimensions[1].height = 30

    for c_idx, col_name in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=c_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="left", vertical="center")
        ws.column_dimensions[cell.column_letter].width = col_widths.get(col_name, 18)

    for r in range(2, ws.max_row + 1):
        desc_text = ""
        for c_idx, col_name in enumerate(headers, start=1):
            cell = ws.cell(row=r, column=c_idx)
            cell.border = thin_border
            cell.font = body_font
            if r % 2 == 0:
                cell.fill = zebra_fill

            if col_name == "Est. Guide Value (£)":
                cell.number_format = "£#,##0"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif col_name == "Description":
                desc_text = str(cell.value or "")
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            elif col_name in ("Site Address", "Trade Categories"):
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            elif col_name == "Inspect Site" and cell.value:
                cell.hyperlink = str(cell.value)
                cell.value = "View Map"
                cell.font = link_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_name == "Portal Link" and cell.value:
                cell.hyperlink = str(cell.value)
                cell.value = "Council File"
                cell.font = link_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

        est_lines = max(1, (len(desc_text) // 50) + 1)
        ws.row_dimensions[r].height = max(26, est_lines * 16 + 8)

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out.getvalue()


def generate_docx_pack(df_export, sender_company, sender_phone):
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)

    for idx, row in df_export.iterrows():
        p = doc.add_paragraph()
        p.add_run(f"Date: {datetime.now().strftime('%d %B %Y')}\n").bold = True
        p.add_run(f"Planning Reference: {row['Reference']} ({row['Council']})")
        doc.add_paragraph(f"To The Homeowner,\n{row['Site Address']}")
        doc.add_paragraph("Dear Homeowner,")
        doc.add_paragraph(
            f"We noticed your planning application ({row['Reference']}) for "
            f"{str(row['Description']).rstrip('.')} at {row['Site Address']}."
        )
        doc.add_paragraph(
            f"As an established local specialist covering {str(row['Trade Categories']).lower()} "
            f"across {row['Council']}, we work directly with homeowners and local architects to deliver "
            f"projects on time and on fixed-price budgets."
        )
        doc.add_paragraph(
            "Because our team is already active in your postcode area, we would be delighted to offer a "
            "complimentary site visit and itemised quotation once you are ready to compare contractors."
        )
        doc.add_paragraph(f"Kind regards,\n\n{sender_company}\nDirect Line: {sender_phone}")
        if idx < len(df_export) - 1:
            doc.add_page_break()

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


def generate_variation_docx(company: str, phone: str, client_name: str, site_addr: str,
                            desc: str, cost_ex_vat: float, add_vat: bool, extra_days: int) -> bytes:
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Calibri"
    style.font.size = Pt(11)

    vat_amt = round(cost_ex_vat * 0.20, 2) if add_vat else 0.0
    total = round(cost_ex_vat + vat_amt, 2)

    h = doc.add_paragraph()
    h.add_run(f"SITE VARIATION & EXTRA WORKS AUTHORISATION\n").bold = True
    h.add_run(f"Contractor: {company} | Direct Line: {phone}\nDate: {datetime.now().strftime('%d %B %Y')}")

    doc.add_paragraph(f"Client: {client_name}\nSite Address: {site_addr}")
    doc.add_paragraph("Additional / Varied Works Requested:").runs[0].bold = True
    doc.add_paragraph(desc)

    p_cost = doc.add_paragraph()
    p_cost.add_run(f"Agreed Additional Cost (ex. VAT): £{cost_ex_vat:,.2f}\n")
    if add_vat:
        p_cost.add_run(f"VAT (20%): £{vat_amt:,.2f}\n")
    p_cost.add_run(f"Total Variation Value: £{total:,.2f}\n").bold = True
    p_cost.add_run(f"Schedule Impact: +{extra_days} working day(s)")

    doc.add_paragraph(
        "Confirmation: Works listed above are outside the original quotation scope and will be added "
        "to the next stage invoice upon written or WhatsApp/SMS confirmation by the client."
    )
    doc.add_paragraph("\nClient Signature: ___________________________    Date: _______________")

    buf = io.BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


def _reset_all_filters(region_key: str):
    for k in [
        f"sr_councils_{region_key}",
        "sr_trades",
        "sr_stage_filter",
        "sr_keyword_search",
        "sr_postcode_prefix",
        "sr_priority_view",
    ]:
        if k in st.session_state:
            del st.session_state[k]


# ==============================================================================
# SIDEBAR NAVIGATION & BUILDER PROFILE
# ==============================================================================
profile = load_builder_profile(user_key)

with st.sidebar:
    st.markdown(f"**Account:** `{active_label}`")
    st.markdown("---")
    workspace = st.radio(
        "🧭 Workspace",
        [
            "📞 Missed-Call & Quote Recovery",
            "🏗️ Live Planning Leads (34 Regions)",
            "🛡️ Profit Protection & Reviews",
        ],
        index=0,
        key="sr_workspace",
    )
    st.markdown("---")

    with st.expander("🏢 Your Builder Profile", expanded=False):
        p_company = st.text_input("Company Name", profile["company_name"], key="prof_company")
        p_phone = st.text_input("Direct Phone", profile["phone"], key="prof_phone")
        p_trade = st.text_input("Primary Trade", profile["trade_type"], key="prof_trade")
        p_review = st.text_input(
            "Google Review Link",
            profile["google_review_url"],
            placeholder="https://g.page/r/...",
            key="prof_review",
        )
        p_tpl = st.text_area(
            "Auto Text-Back Message",
            profile["missed_call_template"],
            height=105,
            help="Use {company} to auto-insert your company name.",
            key="prof_tpl",
        )
        if st.button("💾 Save Profile", use_container_width=True):
            save_builder_profile(user_key, p_company, p_phone, p_trade, p_review, p_tpl)
            st.success("Profile saved.")
            st.rerun()

    client_company = p_company
    client_phone = p_phone
    google_review_url = p_review
    missed_call_tpl = p_tpl

    if workspace == "🏗️ Live Planning Leads (34 Regions)":
        st.markdown("### 🎯 Lead Targeting")
        postcode_search = st.text_input("Postcode Prefix (e.g. NR7, CB1, IP1)", "", key="sr_postcode_prefix").strip().upper()
        priority_filter = st.selectbox(
            "Priority View",
            ["All Verified Leads", "High-Value Jobs (£50k+)", "Named Architect Leads Only"],
            key="sr_priority_view",
        )
        if st.button("🔄 Refresh Live Territory Feed", use_container_width=True):
            _get_region_leads_cached.clear()
            st.rerun()
    else:
        postcode_search = ""
        priority_filter = "All Verified Leads"

    sms_status = "🟢 Live Twilio SMS Active" if twilio_configured() else "🟡 Instant WhatsApp & Demo Mode"
    st.caption(f"Messaging Engine: {sms_status}")


# ==============================================================================
# WORKSPACE 1: MISSED-CALL TEXT-BACK + QUOTE RECOVERY ENGINE
# ==============================================================================
if workspace == "📞 Missed-Call & Quote Recovery":
    conn = sqlite3.connect(DB_PATH)
    quotes_df = pd.read_sql_query(
        "SELECT * FROM quotes WHERE user_email = ? ORDER BY id DESC", conn, params=(user_key,)
    )
    calls_df = pd.read_sql_query(
        "SELECT * FROM missed_calls WHERE user_email = ? ORDER BY id DESC", conn, params=(user_key,)
    )
    conn.close()

    # Top KPI bar
    pending_quotes = quotes_df[quotes_df["status"] == "Pending"] if not quotes_df.empty else pd.DataFrame()
    won_quotes = quotes_df[quotes_df["status"] == "Won"] if not quotes_df.empty else pd.DataFrame()
    rev_at_risk = int(pending_quotes["quote_value"].sum()) if not pending_quotes.empty else 0
    rev_won = int(won_quotes["quote_value"].sum()) if not won_quotes.empty else 0
    calls_saved = len(calls_df)

    overdue_count = 0
    if not pending_quotes.empty:
        for _, q in pending_quotes.iterrows():
            try:
                days_old = (datetime.now() - datetime.strptime(q["sent_date"], "%Y-%m-%d")).days
                if days_old >= 3:
                    overdue_count += 1
            except Exception:
                pass

    k1, k2, k3, k4 = st.columns(4)
    k1.metric("Quotes Awaiting Reply (At Risk)", f"£{rev_at_risk:,}")
    k2.metric("Overdue Follow-Ups (3+ Days)", f"{overdue_count}")
    k3.metric("Missed Calls Captured", f"{calls_saved}")
    k4.metric("Recovered / Won Revenue", f"£{rev_won:,}")

    rec_tab1, rec_tab2 = st.tabs([
        "📲 Instant Missed-Call Text-Back & Planning Check",
        "💰 Quote Graveyard Recovery (Day 3 / 7 / 14 Chaser)",
    ])

    # --- SUB-TAB 1: MISSED-CALL TEXT-BACK + PLANNING CROSS-REFERENCE ---
    with rec_tab1:
        st.markdown(
            """<div class="brief-box">
                <strong>How this wins jobs automatically:</strong> When you miss a call on site, SiteRadar texts the homeowner within 5 seconds so they stop calling your competitors—and <strong>automatically checks their postcode against UK planning records</strong> to tell you if they are sitting on a £40k+ extension or loft approval.
            </div>""",
            unsafe_allow_html=True,
        )

        col_sim, col_prev = st.columns([1.2, 1.0])
        with col_sim:
            st.markdown("#### Log / Simulate a Missed Call")
            with st.form("missed_call_form", clear_on_submit=False):
                mc_name = st.text_input("Caller Name (or leave as Homeowner)", placeholder="e.g. Sarah Jenkins")
                mc_phone = st.text_input("Caller Mobile Number", placeholder="e.g. 07700 900456")
                mc_postcode = st.text_input(
                    "Caller Postcode (triggers instant Planning Intel check)",
                    placeholder="e.g. NR7 8AA or CB1",
                ).strip().upper()
                mc_notes = st.text_input("Job Enquiry Notes (Optional)", placeholder="e.g. Rear extension / patio quote")
                send_live_sms = st.checkbox(
                    "Send live automated SMS via Twilio (if configured)",
                    value=twilio_configured(),
                    disabled=not twilio_configured(),
                )
                submitted_mc = st.form_submit_button("⚡ Run Missed-Call Text-Back + Planning Scan", use_container_width=True)

            if submitted_mc:
                if not mc_phone.strip():
                    st.error("Please enter a caller phone number.")
                else:
                    matches = cross_reference_postcode(mc_postcode) if mc_postcode else pd.DataFrame()
                    match_summary = "No active planning record found"
                    est_val = 0
                    if not matches.empty:
                        top_m = matches.iloc[0]
                        est_val = int(top_m.get("Est. Guide Value (£)") or 0)
                        match_summary = f"{top_m.get('Stage')} — {top_m.get('Trade Categories')} (£{est_val:,})"

                    reply_msg = missed_call_tpl.replace("{company}", client_company)
                    sms_ok = 0
                    if send_live_sms and twilio_configured():
                        ok, msg = send_twilio_sms(mc_phone, reply_msg)
                        if ok:
                            sms_ok = 1
                            st.success(msg)
                        else:
                            st.warning(msg)

                    conn = sqlite3.connect(DB_PATH)
                    conn.execute(
                        """
                        INSERT INTO missed_calls
                        (user_email, caller_name, caller_phone, postcode, job_notes, planning_match, est_value, sms_sent, created_at)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            user_key,
                            mc_name.strip() or "Homeowner",
                            mc_phone.strip(),
                            mc_postcode,
                            mc_notes.strip(),
                            match_summary,
                            est_val,
                            sms_ok,
                            datetime.now().strftime("%Y-%m-%d %H:%M"),
                        ),
                    )
                    conn.commit()
                    conn.close()
                    st.session_state["last_mc_result"] = {
                        "name": mc_name.strip() or "Homeowner",
                        "phone": mc_phone.strip(),
                        "postcode": mc_postcode,
                        "reply_msg": reply_msg,
                        "matches": matches.to_dict("records") if not matches.empty else [],
                    }
                    st.rerun()

        with col_prev:
            st.markdown("#### Instant Homeowner Reply & Intelligence Alert")
            last_mc = st.session_state.get("last_mc_result")
            preview_text = (
                last_mc["reply_msg"]
                if last_mc
                else missed_call_tpl.replace("{company}", client_company)
            )
            st.caption("What lands on the homeowner's phone 5 seconds after a missed call:")
            st.markdown(f'<div class="sms-bubble">💬 {preview_text}</div>', unsafe_allow_html=True)

            if last_mc:
                wa_link = make_whatsapp_url(last_mc["phone"], last_mc["reply_msg"])
                st.link_button(
                    f"📲 Send Instant WhatsApp to {last_mc['name']}",
                    wa_link,
                    use_container_width=True,
                )
                if last_mc["matches"]:
                    top = last_mc["matches"][0]
                    st.markdown(
                        f"""<div class="alert-gold">
                            <strong>🔥 HIGH-VALUE PLANNING MATCH DETECTED ({last_mc['postcode']})</strong><br/>
                            <strong>Project:</strong> {top.get('Trade Categories')} ({top.get('Stage')})<br/>
                            <strong>Est. Guide Value:</strong> £{int(top.get('Est. Guide Value (£)') or 0):,}<br/>
                            <strong>Address:</strong> {top.get('Site Address')}<br/>
                            <strong>Scope:</strong> {str(top.get('Description'))[:180]}...
                        </div>""",
                        unsafe_allow_html=True,
                    )
                elif last_mc["postcode"]:
                    st.info(f"No live planning application matched `{last_mc['postcode']}` — logged as a standard enquiry.")

        if not calls_df.empty:
            st.markdown("#### Recent Missed Calls Log")
            show_calls = calls_df[["created_at", "caller_name", "caller_phone", "postcode", "planning_match", "est_value"]].rename(
                columns={
                    "created_at": "Time",
                    "caller_name": "Caller",
                    "caller_phone": "Phone",
                    "postcode": "Postcode",
                    "planning_match": "Planning Intelligence Match",
                    "est_value": "Est. Value (£)",
                }
            )
            st.dataframe(
                show_calls,
                width="stretch",
                hide_index=True,
                column_config={"Est. Value (£)": st.column_config.NumberColumn(format="£%d")},
            )

    # --- SUB-TAB 2: QUOTE GRAVEYARD RECOVERY ---
    with rec_tab2:
        st.markdown(
            """<div class="brief-box">
                <strong>Stop losing £10k–£50k jobs to silence:</strong> Add every quote you send here. SiteRadar automatically highlights quotes at <strong>Day 3, Day 7, and Day 14</strong> and writes a polite, non-pushy check-in you can fire off in one tap.
            </div>""",
            unsafe_allow_html=True,
        )

        with st.expander("➕ Log a New Sent Quote", expanded=quotes_df.empty):
            with st.form("add_quote_form", clear_on_submit=True):
                qc1, qc2, qc3 = st.columns(3)
                q_client = qc1.text_input("Homeowner Name", placeholder="e.g. Mark Davies")
                q_phone = qc2.text_input("Homeowner Mobile", placeholder="e.g. 07700 900789")
                q_pc = qc3.text_input("Postcode", placeholder="e.g. NR31 9AA").strip().upper()
                qc4, qc5, qc6 = st.columns([2, 1, 1])
                q_job = qc4.text_input("Job Description", placeholder="e.g. Single-storey rear kitchen extension")
                q_val = qc5.number_input("Quote Value (£)", min_value=100, max_value=2000000, value=15000, step=500)
                q_date = qc6.date_input("Date Sent", value=datetime.now().date())
                if st.form_submit_button("💾 Save Quote to Recovery Pipeline", use_container_width=True):
                    if not q_client.strip() or not q_job.strip():
                        st.error("Please enter both Homeowner Name and Job Description.")
                    else:
                        conn = sqlite3.connect(DB_PATH)
                        conn.execute(
                            """
                            INSERT INTO quotes (user_email, client_name, client_phone, postcode, job_title, quote_value, sent_date, status, followups_sent)
                            VALUES (?, ?, ?, ?, ?, ?, ?, 'Pending', 0)
                            """,
                            (user_key, q_client.strip(), q_phone.strip(), q_pc, q_job.strip(), int(q_val), q_date.strftime("%Y-%m-%d")),
                        )
                        conn.commit()
                        conn.close()
                        st.success(f"Added £{int(q_val):,} quote for {q_client.strip()}.")
                        st.rerun()

        if quotes_df.empty:
            st.info("No quotes tracked yet. Add a quote above to start recovering silent leads.")
        else:
            for _, q in quotes_df.iterrows():
                try:
                    age_days = (datetime.now().date() - datetime.strptime(q["sent_date"], "%Y-%m-%d").date()).days
                except Exception:
                    age_days = 0

                if q["status"] == "Pending":
                    if age_days >= 14:
                        stage_tag = "🔴 Day 14+ (Final Check-In)"
                        chase_msg = (
                            f"Hi {q['client_name']}, hope all is well! I'm finalising our build schedule for the next "
                            f"few weeks and just wanted to check if you're still looking to go ahead with the {q['job_title']} "
                            f"quote, or if I should close the file for now? No pressure either way — {client_company}"
                        )
                    elif age_days >= 7:
                        stage_tag = "🟠 Day 7+ (Schedule Check)"
                        chase_msg = (
                            f"Hi {q['client_name']}, quick check-in on the quote for your {q['job_title']}. "
                            f"Happy to tweak any specs or talk through options if anything needs adjusting. — {client_company}"
                        )
                    else:
                        stage_tag = "🟢 Day 3 Check-In Ready" if age_days >= 3 else "⚪ Fresh Quote"
                        chase_msg = (
                            f"Hi {q['client_name']}, just making sure the quote for your {q['job_title']} came through "
                            f"okay and didn't land in spam! Let me know if you have any questions. — {client_company}"
                        )
                elif q["status"] == "Won":
                    stage_tag = "✅ WON"
                    chase_msg = ""
                else:
                    stage_tag = "⬛ Lost / Closed"
                    chase_msg = ""

                with st.container(border=True):
                    r1, r2, r3 = st.columns([2.6, 1.3, 1.6])
                    with r1:
                        st.markdown(f"**{q['client_name']}** — {q['job_title']} (`{q['postcode'] or 'No PC'}`)")
                        st.caption(f"Value: **£{int(q['quote_value']):,}** • Sent: {q['sent_date']} ({age_days} days ago) • {stage_tag}")
                    with r2:
                        if q["status"] == "Pending" and q["client_phone"]:
                            st.link_button(
                                "📲 Chase on WhatsApp",
                                make_whatsapp_url(q["client_phone"], chase_msg),
                                use_container_width=True,
                            )
                            if twilio_configured():
                                if st.button("✉️ Auto-SMS", key=f"sms_q_{q['id']}", use_container_width=True):
                                    ok, msg = send_twilio_sms(q["client_phone"], chase_msg)
                                    if ok:
                                        conn = sqlite3.connect(DB_PATH)
                                        conn.execute("UPDATE quotes SET followups_sent = followups_sent + 1 WHERE id = ?", (q["id"],))
                                        conn.commit()
                                        conn.close()
                                        st.success("SMS sent!")
                                    else:
                                        st.warning(msg)
                    with r3:
                        b_won, b_lost, b_del = st.columns(3)
                        if q["status"] != "Won" and b_won.button("🏆 Won", key=f"won_{q['id']}", use_container_width=True):
                            conn = sqlite3.connect(DB_PATH)
                            conn.execute("UPDATE quotes SET status = 'Won' WHERE id = ?", (q["id"],))
                            conn.commit()
                            conn.close()
                            st.rerun()
                        if q["status"] == "Pending" and b_lost.button("✖️ Lost", key=f"lost_{q['id']}", use_container_width=True):
                            conn = sqlite3.connect(DB_PATH)
                            conn.execute("UPDATE quotes SET status = 'Lost' WHERE id = ?", (q["id"],))
                            conn.commit()
                            conn.close()
                            st.rerun()
                        if b_del.button("🗑️", key=f"del_{q['id']}", use_container_width=True):
                            conn = sqlite3.connect(DB_PATH)
                            conn.execute("DELETE FROM quotes WHERE id = ?", (q["id"],))
                            conn.commit()
                            conn.close()
                            st.rerun()


# ==============================================================================
# WORKSPACE 2: LIVE PLANNING LEADS (34 UK TERRITORIES)
# ==============================================================================
elif workspace == "🏗️ Live Planning Leads (34 Regions)":
    st.markdown('<div class="toolbar-card">', unsafe_allow_html=True)
    t_top1, t_top2 = st.columns([4.5, 1.2])
    with t_top1:
        selected_region = st.selectbox(
            "📍 Select UK Territory (34 Regions Available)",
            list(REGIONAL_CENTRES.keys()),
            index=0,
            key="sr_selected_region",
        )
    with t_top2:
        st.markdown("<div style='height: 27px;'></div>", unsafe_allow_html=True)
        st.button("↺ Reset Filters", use_container_width=True, on_click=_reset_all_filters, args=(selected_region,))
    st.markdown("</div>", unsafe_allow_html=True)

    with st.spinner("Loading territory planning intelligence..."):
        df, noise_removed = get_region_leads(selected_region)

    value_col = "Est. Guide Value (£)" if "Est. Guide Value (£)" in df.columns else "Est. Value (£)"

    if df.empty:
        st.info(
            f"No matching physical build projects currently indexed for **{selected_region}**. "
            "Try clicking **Refresh Live Territory Feed** in the sidebar or selecting another UK territory above."
        )
        filtered = pd.DataFrame()
    else:
        st.markdown('<div class="toolbar-card">', unsafe_allow_html=True)
        f1, f2, f3, f4 = st.columns([1.15, 1.55, 1.0, 1.2])
        with f1:
            councils = sorted(df["Council"].dropna().unique().tolist())
            selected_councils = st.multiselect(
                "Local Council(s)",
                councils,
                placeholder="All Councils in Territory",
                key=f"sr_councils_{selected_region}",
            )
        with f2:
            all_trades = [t[0] for t in TRADE_MAPPING]
            selected_trades = st.multiselect(
                "Trade Sector(s)",
                all_trades,
                placeholder="All 10 Trade Sectors",
                key="sr_trades",
            )
        with f3:
            stage_filter = st.selectbox(
                "Application Stage",
                ["All Stages", "Submitted (Quote Window)", "Approved (Ready to Build)"],
                key="sr_stage_filter",
            )
        with f4:
            keyword_search = st.text_input(
                "Search Street / Works",
                placeholder="e.g. rear extension, High St",
                key="sr_keyword_search",
            ).strip().lower()
        st.markdown("</div>", unsafe_allow_html=True)

        filtered = df.copy()
        if selected_councils:
            filtered = filtered[filtered["Council"].isin(selected_councils)]
        if selected_trades:
            filtered = filtered[filtered["Trade Categories"].apply(lambda x: any(t in str(x) for t in selected_trades))]
        if stage_filter != "All Stages":
            filtered = filtered[filtered["Stage"] == stage_filter]
        if postcode_search:
            filtered = filtered[filtered["Postcode"].astype(str).str.startswith(postcode_search, na=False)]
        if keyword_search:
            filtered = filtered[
                filtered.apply(
                    lambda r: keyword_search in " ".join([
                        str(r.get("Site Address", "")),
                        str(r.get("Description", "")),
                        str(r.get("Reference", "")),
                        str(r.get("Architect / Agent", "")),
                    ]).lower(),
                    axis=1,
                )
            ]
        if priority_filter == "High-Value Jobs (£50k+)" and value_col in filtered.columns:
            filtered = filtered[pd.to_numeric(filtered[value_col], errors="coerce").fillna(0) >= 50000]
        elif priority_filter == "Named Architect Leads Only" and "Architect / Agent" in filtered.columns:
            filtered = filtered[filtered["Architect / Agent"] != "Homeowner Direct"]

        date_span_note = ""
        if "Filed Date" in df.columns and not df.empty:
            dt_vals = pd.to_datetime(df["Filed Date"], errors="coerce").dropna()
            if not dt_vals.empty:
                date_span_note = f" &bull; Feed dates: <strong>{dt_vals.min().strftime('%Y-%m-%d')}</strong> to <strong>{dt_vals.max().strftime('%Y-%m-%d')}</strong>"

        st.markdown(
            f"""<div class="summary-strip">
                Showing <strong>{len(filtered):,}</strong> verified build leads in <strong>{selected_region}</strong>{date_span_note}
                &bull; Filtered out <strong>{noise_removed}</strong> non-build/excluded records.
            </div>""",
            unsafe_allow_html=True,
        )

        m1, m2, m3, m4 = st.columns(4)
        m1.metric("Verified Construction Leads", f"{len(filtered):,}")
        m2.metric("Est. Territory Guide Pipeline", f"£{filtered[value_col].sum():,.0f}" if not filtered.empty else "£0")
        m3.metric("Local Councils Covered", f"{filtered['Council'].nunique()}" if not filtered.empty else "0")
        m4.metric("Named Architects / Agents", f"{(filtered['Architect / Agent'] != 'Homeowner Direct').sum()}" if not filtered.empty else "0")

        if filtered.empty:
            st.info("No leads match your active filters. Click **Reset Filters** above to view all territory leads.")
        else:
            tab1, tab2, tab3, tab4 = st.tabs([
                "📋 Live Tender Feed",
                "🏛️ Architect & Agent Leaderboard",
                "🗺️ Territory Map",
                "✉️ Homeowner & Architect Outreach",
            ])

            with tab1:
                approved_cnt = int((filtered["Stage"] == "Approved (Ready to Build)").sum()) if "Stage" in filtered.columns else 0
                submitted_cnt = int((filtered["Stage"] == "Submitted (Quote Window)").sum()) if "Stage" in filtered.columns else 0
                high_val_cnt = int((pd.to_numeric(filtered[value_col], errors="coerce").fillna(0) >= 50000).sum()) if value_col in filtered.columns else 0
                st.caption(
                    f"Pipeline mix: **{submitted_cnt}** Submitted (early quote window) • "
                    f"**{approved_cnt}** Approved (ready to build) • "
                    f"**{high_val_cnt}** High-value (£50k+) jobs."
                )

                display_df = filtered.drop(columns=["lat", "lon"], errors="ignore")
                st.dataframe(
                    display_df,
                    width="stretch",
                    hide_index=True,
                    column_config={
                        value_col: st.column_config.NumberColumn(format="£%d"),
                        "Inspect Site": st.column_config.LinkColumn("Street View", display_text="📍 Inspect Site"),
                        "Portal Link": st.column_config.LinkColumn("Council File", display_text="📄 View Plans"),
                    },
                )

            with tab2:
                st.markdown("#### Top Active Architectural Practices & Planning Agents")
                st.caption("Contact these practices directly to join their preferred local builder and subcontractor tender lists.")
                arch_df = filtered[filtered["Architect / Agent"] != "Homeowner Direct"]
                if arch_df.empty:
                    st.info("No named architectural practices found in this filtered subset.")
                else:
                    leaderboard = (
                        arch_df.groupby("Architect / Agent", as_index=False)
                        .agg(
                            Active_Applications=("Reference", "count"),
                            Total_Pipeline_Value=(value_col, "sum"),
                            Councils_Active=("Council", lambda x: ", ".join(sorted(set(x)))),
                            Project_Types=("Trade Categories", lambda x: ", ".join(sorted(set(x)))),
                        )
                        .sort_values(by=["Active_Applications", "Total_Pipeline_Value"], ascending=False)
                    )
                    st.dataframe(
                        leaderboard,
                        width="stretch",
                        hide_index=True,
                        column_config={"Total_Pipeline_Value": st.column_config.NumberColumn("Total Guide Pipeline (£)", format="£%d")},
                    )

            with tab3:
                map_df = filtered.copy()
                map_df["lat"] = pd.to_numeric(map_df["lat"], errors="coerce")
                map_df["lon"] = pd.to_numeric(map_df["lon"], errors="coerce")
                map_df = map_df.dropna(subset=["lat", "lon"])
                if not map_df.empty:
                    st.map(map_df[["lat", "lon"]], zoom=9)
                else:
                    st.info("Map coordinates unavailable for this filter selection.")

            with tab4:
                sample_idx = st.selectbox(
                    "Select a project to generate Homeowner Letter + Architect B2B Pitch:",
                    options=filtered.index.tolist(),
                    format_func=lambda i: f"{filtered.loc[i, 'Site Address']} — {filtered.loc[i, 'Trade Categories']} ({filtered.loc[i, 'Stage']})",
                    key=f"sr_outreach_sample_{selected_region}",
                )
                row = filtered.loc[sample_idx]
                st.markdown(
                    f"""<div class="brief-box">
                        <strong>Site Brief:</strong> {row['Site Address']} ({row['Postcode'] or 'Postcode on file'}) &bull;
                        <strong>Ref:</strong> {row['Reference']} ({row['Council']}) &bull;
                        <strong>Guide Value:</strong> £{int(row[value_col] or 0):,} &bull;
                        <strong>Timing:</strong> {row['Supply Timing']}
                    </div>""",
                    unsafe_allow_html=True,
                )
                c_left, c_right = st.columns(2)
                with c_left:
                    st.markdown("**1. Direct-to-Homeowner Letter (Post / Letterbox Drop)**")
                    st.code(f"""Date: {datetime.now().strftime('%d %B %Y')}
Planning Reference: {row['Reference']} ({row['Council']})

To The Homeowner,
{row['Site Address']}

Dear Homeowner,

We noticed your planning application ({row['Reference']}) for {str(row['Description']).rstrip('.')} at {row['Site Address']}.

As an established local specialist covering {str(row['Trade Categories']).lower()} across {row['Council']}, we work directly with homeowners and local architects to deliver projects on time and on fixed-price budgets.

Because our team is already active in your postcode area, we would be delighted to offer a complimentary site visit and itemised quotation once you are ready to compare contractors.

Kind regards,

{client_company}
Direct Line: {client_phone}""", language="text")
                with c_right:
                    st.markdown("**2. B2B Pitch to Architect / Planning Agent**")
                    st.code(f"""Subject: Tender Enquiry — {row['Site Address']} ({row['Reference']})

Hi {row['Architect / Agent']} team,

We saw your plans submitted to {row['Council']} for {str(row['Description']).rstrip('.')} at {row['Site Address']}.

At {client_company}, we specialise in {str(row['Trade Categories']).lower()} across {row['Council']} and have capacity opening up in line with this project's build schedule ({row['Supply Timing']}).

If your client is still inviting contractors to tender—or if you're looking for a reliable local firm to add to your preferred builder list—we would welcome the opportunity to price the works.

Best regards,

{client_company}
{client_phone}""", language="text")

            st.markdown("---")
            dl1, dl2, dl3, _ = st.columns([1.1, 1.3, 1.0, 1.0])
            with dl1:
                st.download_button(
                    label="📊 Download Branded Excel Pack (.xlsx)",
                    data=lambda: build_styled_excel(filtered),
                    file_name=f"SiteRadar_Leads_{datetime.now().strftime('%Y-%m-%d')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    width="stretch",
                )
            with dl2:
                st.download_button(
                    label="✉️ Download Print-Ready Word Letters (.docx)",
                    data=lambda: generate_docx_pack(filtered.reset_index(drop=True), client_company, client_phone),
                    file_name=f"SiteRadar_Letters_{datetime.now().strftime('%Y-%m-%d')}.docx",
                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                    width="stretch",
                )
            with dl3:
                csv_bytes = filtered.drop(columns=["lat", "lon"], errors="ignore").to_csv(index=False).encode("utf-8")
                st.download_button(
                    label="📄 Quick CSV",
                    data=csv_bytes,
                    file_name=f"SiteRadar_Leads_{datetime.now().strftime('%Y-%m-%d')}.csv",
                    mime="text/csv",
                    width="stretch",
                )

    # ==========================================================================
    # SITERADAR UPGRADES INTEGRATION (CLEANED & BOUND TO SUBSCRIBER EMAIL)
    # ==========================================================================
    try:
        from upgrades_engine import clean_leads_dataframe, render_upgrades_panel

        def _run_siteradar_upgrades():
            target_df = filtered if not filtered.empty else df
            if target_df is None or getattr(target_df, "empty", True):
                return
            cleaned_df, extra_removed = clean_leads_dataframe(target_df)
            active_user = str(subscriber_email or "").strip()
            if "@" not in active_user or "member@siteradar.co.uk" in active_user:
                active_user = st.secrets.get("SMTP_USER", "member@siteradar.co.uk")
            render_upgrades_panel(
                cleaned_df,
                user_email=active_user,
                noise_removed=(noise_removed + extra_removed),
            )

        _run_siteradar_upgrades()
    except Exception as _upgrade_err:
        st.warning(f"Upgrades module notice: {_upgrade_err}")


# ==============================================================================
# WORKSPACE 3: PROFIT PROTECTION (VARIATION SIGN-OFF) & 5-STAR REVIEW BOOSTER
# ==============================================================================
elif workspace == "🛡️ Profit Protection & Reviews":
    prot_tab1, prot_tab2 = st.tabs([
        "🛡️ 30-Second Variation / Extra-Work Sign-Off",
        "⭐ 1-Tap 5-Star Google Review Booster",
    ])

    with prot_tab1:
        st.markdown(
            """<div class="brief-box">
                <strong>Kill "While You're Here" Scope Creep:</strong> Whenever a client asks for extra work on site, log it here in 30 seconds and fire off a WhatsApp confirmation. Getting a timestamped <strong>"YES"</strong> before lifting a tool eliminates unpaid extras at final invoice time.
            </div>""",
            unsafe_allow_html=True,
        )
        vc1, vc2 = st.columns([1.15, 1.0])
        with vc1:
            v_client = st.text_input("Client Name", placeholder="e.g. Sarah Jenkins", key="v_client")
            v_phone = st.text_input("Client Mobile", placeholder="e.g. 07700 900123", key="v_phone")
            v_addr = st.text_input("Site Address", placeholder="e.g. 14 Oak Lane, Norwich", key="v_addr")
            v_desc = st.text_area(
                "Extra / Varied Work Requested",
                placeholder="e.g. Supply & install 2 additional Velux roof windows and relocate radiator to east wall.",
                height=90,
                key="v_desc",
            )
            vc_a, vc_b, vc_c = st.columns(3)
            v_cost = vc_a.number_input("Extra Cost (£ ex. VAT)", min_value=0.0, value=650.0, step=50.0, key="v_cost")
            v_vat = vc_b.checkbox("Add 20% VAT", value=True, key="v_vat")
            v_days = vc_c.number_input("Extra Days", min_value=0, max_value=60, value=1, step=1, key="v_days")

        with vc2:
            total_v = round(v_cost * 1.20, 2) if v_vat else round(v_cost, 2)
            vat_label = "inc. VAT" if v_vat else "no VAT"
            var_msg = (
                f"Hi {v_client or '[Client]'}, quick written confirmation for the extra work we just discussed on site: "
                f"{v_desc or '[Extra work description]'}.\n\n"
                f"• Additional cost: £{total_v:,.2f} ({vat_label})\n"
                f"• Extra time: +{v_days} working day(s)\n\n"
                f"Please reply YES to confirm so we can get this ordered and started for you! — {client_company}"
            )
            st.markdown("#### Ready-to-Send Written Approval")
            st.markdown(f'<div class="sms-bubble">{var_msg.replace(chr(10), "<br/>")}</div>', unsafe_allow_html=True)

            if v_phone.strip():
                st.link_button(
                    "📲 Send Variation Approval via WhatsApp",
                    make_whatsapp_url(v_phone, var_msg),
                    use_container_width=True,
                )
            st.download_button(
                label="📄 Download Formal Variation Notice (.docx)",
                data=lambda: generate_variation_docx(
                    client_company, client_phone, v_client or "Homeowner",
                    v_addr or "Site Address", v_desc or "Agreed variation works.",
                    v_cost, v_vat, int(v_days),
                ),
                file_name=f"Variation_Order_{datetime.now().strftime('%Y-%m-%d')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
            )

    with prot_tab2:
        st.markdown(
            """<div class="brief-box">
                <strong>Self-Promoting Inbound Engine:</strong> More 5-star Google reviews push your firm to the top of local Google Maps searches—bringing in free inbound jobs without paying lead sites like Bark or Checkatrade.
            </div>""",
            unsafe_allow_html=True,
        )
        rc1, rc2 = st.columns([1.1, 1.0])
        with rc1:
            r_name = st.text_input("Happy Client Name", placeholder="e.g. David & Claire", key="rev_name")
            r_phone = st.text_input("Client Mobile", placeholder="e.g. 07700 900321", key="rev_phone")
            r_job = st.text_input("Completed Job", placeholder="e.g. rear extension / new driveway", key="rev_job")
            r_link = st.text_input(
                "Your Google Review Link",
                value=google_review_url,
                placeholder="Paste your Google Business Profile review link",
                key="rev_link_override",
            )
        with rc2:
            rev_msg = (
                f"Hi {r_name or '[Client]'}, really pleased we got the {r_job or 'project'} finished up for you! "
                f"As a local business, Google reviews make a massive difference to us—if you have 30 seconds, "
                f"we'd really appreciate a quick review here: {r_link or '[Your Google Review Link]'}\n\n"
                f"Thanks again for having us! — {client_company}"
            )
            st.markdown("#### 1-Tap Review Request")
            st.markdown(f'<div class="sms-bubble">{rev_msg.replace(chr(10), "<br/>")}</div>', unsafe_allow_html=True)
            if r_phone.strip():
                st.link_button(
                    "⭐ Send Review Request via WhatsApp",
                    make_whatsapp_url(r_phone, rev_msg),
                    use_container_width=True,
                )
                if twilio_configured() and st.button("✉️ Send via Live SMS", use_container_width=True):
                    ok, msg = send_twilio_sms(r_phone, rev_msg)
                    st.success(msg) if ok else st.warning(msg)
