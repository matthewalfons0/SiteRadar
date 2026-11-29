import io
import urllib.parse
import requests
import pandas as pd
import streamlit as st
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timedelta
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from docx import Document
from docx.shared import Pt

st.set_page_config(page_title="SiteRadar UK | National Construction & Planning Intelligence", page_icon="🏗️", layout="wide")

st.markdown("""
<style>
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    header {visibility: hidden;}
    .stApp {background-color: #0B1120; color: #F8FAFC;}
    [data-testid="stSidebar"] {background-color: #111827; border-right: 1px solid #1F2937;}
    .block-container {padding-top: 1.2rem; padding-bottom: 2.5rem; max-width: 1440px;}
    .hero-banner {
        background: linear-gradient(135deg, #0F172A 0%, #1E293B 55%, #1D4ED8 100%);
        border: 1px solid #334155;
        border-radius: 14px;
        padding: 22px 28px;
        margin-bottom: 20px;
    }
    .hero-title {font-size: 1.75rem; font-weight: 700; color: #FFFFFF; margin: 0;}
    .hero-sub {font-size: 0.95rem; color: #CBD5E1; margin-top: 6px;}
    div[data-testid="metric-container"] {
        background: #111827;
        border: 1px solid #1F2937;
        border-left: 4px solid #3B82F6;
        padding: 16px 20px;
        border-radius: 10px;
    }
    div[data-testid="metric-container"] label {color: #94A3B8 !important;}
    div[data-testid="metric-container"] [data-testid="stMetricValue"] {color: #FFFFFF !important;}
    .stTabs [data-baseweb="tab-list"] {gap: 10px; margin-bottom: 12px;}
    .stTabs [data-baseweb="tab"] {
        background-color: #111827;
        color: #E2E8F0;
        border-radius: 8px;
        padding: 10px 18px;
        border: 1px solid #1F2937;
        font-weight: 600;
    }
    .stTabs [aria-selected="true"] {
        background-color: #1D4ED8 !important;
        color: #FFFFFF !important;
        border-color: #3B82F6 !important;
    }
</style>
""", unsafe_allow_html=True)

VALID_CLIENT_KEYS = {
    "DEMO-UK-2026": {"company": "Demo Partner (All UK Access)", "locked_region": None},
    "APEX-NR-01": {"company": "Apex Bespoke Builds Ltd", "locked_region": "Norfolk & Norwich (NR)"},
    "CAMB-LOFT-02": {"company": "Cambridge Loft & Extension Co", "locked_region": "Cambridgeshire & Peterborough (CB / PE)"},
}

# 24 UK Counties & Regions (Multi-hub coordinates for deep council extraction)
REGIONAL_HUBS = {
    "Norfolk & Norwich (NR)": [(52.6309, 1.2974, 30), (52.6060, 1.7298, 22), (52.7540, 0.4020, 25)],
    "Suffolk & Ipswich (IP / CO)": [(52.0567, 1.1482, 28), (52.2474, 0.7183, 25)],
    "Cambridgeshire & Peterborough (CB / PE)": [(52.2053, 0.1218, 28), (52.5695, -0.2405, 25)],
    "Essex — Chelmsford, Colchester & Southend (CM / CO / SS)": [(51.7356, 0.4685, 28), (51.8959, 0.8919, 25)],
    "Hertfordshire & Bedfordshire (AL / SG / LU / MK)": [(51.7520, -0.3360, 28), (52.0406, -0.7594, 25)],
    "Greater London — South & West (SW / TW / KT / CR / SM)": [(51.4613, -0.3037, 16), (51.3762, -0.0982, 16)],
    "Greater London — North & East (N / NW / E / EN / IG)": [(51.5900, -0.1500, 16), (51.5500, 0.0500, 16)],
    "Surrey — Guildford, Woking & Reigate (GU / KT / RH)": [(51.2362, -0.5704, 28), (51.2400, -0.2050, 22)],
    "Kent — Maidstone, Canterbury & Sevenoaks (ME / CT / TN)": [(51.2787, 0.5217, 28), (51.2802, 1.0789, 25)],
    "Sussex — Brighton, Crawley & Chichester (BN / RH / PO)": [(50.8225, -0.1372, 28), (50.8365, -0.7792, 25)],
    "Hampshire & Dorset (SO / PO / BH)": [(50.9097, -1.4044, 28), (50.7192, -1.8808, 25)],
    "Berkshire & Oxfordshire (RG / SL / OX)": [(51.4543, -0.9781, 28), (51.7520, -1.2577, 25)],
    "Buckinghamshire & Northamptonshire (HP / MK / NN)": [(51.8156, -0.8084, 28), (52.2405, -0.9027, 25)],
    "Bristol, Bath & Somerset (BS / BA / TA)": [(51.4545, -2.5879, 28), (51.0150, -3.1029, 25)],
    "Gloucestershire & Wiltshire (GL / SN / BA)": [(51.8642, -2.2382, 28), (51.5558, -1.7797, 25)],
    "Devon & Cornwall (EX / PL / TR)": [(50.7184, -3.5339, 28), (50.3755, -4.1427, 25)],
    "West Midlands — Birmingham, Solihull & Coventry (B / CV / WS)": [(52.4862, -1.8904, 28), (52.4068, -1.5197, 22)],
    "East Midlands — Nottingham, Leicester & Derby (NG / LE / DE)": [(52.9548, -1.1581, 28), (52.6369, -1.1398, 25)],
    "Lincolnshire & Humberside (LN / DN / HU)": [(53.2307, -0.5406, 28), (53.7676, -0.3274, 25)],
    "North West — Manchester, Cheshire & Liverpool (M / WA / L / SK)": [(53.4808, -2.2426, 28), (53.4084, -2.9916, 25)],
    "Lancashire & Cumbria (PR / BB / LA / CA)": [(53.7632, -2.7031, 28), (54.8925, -2.9329, 25)],
    "Yorkshire — Leeds, Sheffield & York (LS / S / YO)": [(53.8008, -1.5491, 28), (53.3811, -1.4701, 25)],
    "North East — Newcastle, Durham & Teesside (NE / DH / TS)": [(54.9783, -1.6178, 28), (54.5742, -1.2350, 25)],
    "Scotland & Wales — Edinburgh, Glasgow & Cardiff (EH / G / CF)": [(55.9533, -3.1883, 25), (55.8642, -4.2518, 25), (51.4816, -3.1791, 25)],
}

REGION_OPTIONS = ["🇬🇧 All UK Regions (National Multi-Region Feed)"] + list(REGIONAL_HUBS.keys())

TRADE_MAPPING = [
    ("New Builds & Self-Builds", ["new dwelling", "erection of dwelling", "demolition and erection", "self build", "replacement dwelling"], 220000, "Phase 1: Groundworks & Main Build"),
    ("Extensions & Structural Builders", ["rear extension", "side extension", "two storey", "two-storey", "single storey", "single-storey", "wrap around", "ground floor extension", "first floor extension"], 55000, "Phase 1: Immediate Tender"),
    ("Loft Conversions & Roofing", ["loft conversion", "dormer", "hip to gable", "mansard", "roof extension", "re-roofing", "roof alterations", "pitched roof"], 48000, "Phase 1–2: Structural & Roof"),
    ("Glazing, Orangeries & Bi-Folds", ["bi-fold", "sliding doors", "orangery", "conservatory", "glazed", "sunroom", "fenestration", "roof lantern"], 28000, "Phase 2: First-Fix Watertight"),
    ("Kitchens & Interior Remodelling", ["remodelling", "internal and external alterations", "internal alterations", "open plan", "annexe"], 32000, "Phase 3: Second-Fix Fit-Out"),
    ("Garage Conversions & Porches", ["garage conversion", "porch", "carport"], 22000, "Phase 1: Immediate Tender"),
    ("Garden Rooms & Outbuildings", ["outbuilding", "garden room", "summerhouse", "home office", "gym", "studio"], 24000, "Phase 1: Standalone Build"),
    ("Landscaping, Driveways & Pools", ["swimming pool", "retaining wall", "driveway", "dropped kerb", "patio", "landscaping", "access"], 18000, "Phase 3: External Completion"),
    ("Solar, Heat Pumps & Eco-Retrofit", ["solar", "photovoltaic", "air source heat pump", "ground source", "battery storage", "ev charger"], 14000, "Phase 2–3: M&E Installation"),
    ("Commercial & Change of Use", ["change of use", "shopfront", "office", "warehouse", "industrial", "commercial"], 65000, "Commercial Tender"),
]

EXCLUDE_KEYWORDS = [
    "tree", "felling", "crown", "advertisement", "signage", "discharge of condition",
    "non-material amendment", "non material amendment", "certificate of lawfulness",
    "s73", "variation of condition", "telecom", "mast", "ash", "oak", "sycamore", "hedgerow"
]

def _query_single_hub(args):
    region_label, lat, lng, radius_km, since_date, date_field = args
    url = "https://www.planit.org.uk/api/applics/json"
    params = {"lat": lat, "lng": lng, "krad": radius_km, "pg_sz": 300, date_field: since_date}
    headers = {"User-Agent": "SiteRadarUK-Enterprise/7.0"}
    try:
        resp = requests.get(url, params=params, headers=headers, timeout=35)
        if resp.status_code == 200:
            return [(region_label, r) for r in resp.json().get("records", [])]
    except Exception:
        pass
    return []

@st.cache_data(ttl=3600)
def fetch_region_data(selection, days_back):
    since_date = (datetime.now() - timedelta(days=days_back)).strftime("%Y-%m-%d")

    tasks = []
    if selection.startswith("🇬🇧 All UK"):
        # Query top hub across all 24 UK regions concurrently for fast national coverage
        for reg_name, hubs in REGIONAL_HUBS.items():
            lat, lng, rad = hubs[0]
            tasks.append((reg_name, lat, lng, rad, since_date, "start_date"))
            tasks.append((reg_name, lat, lng, rad, since_date, "decided_date"))
    else:
        for lat, lng, rad in REGIONAL_HUBS[selection]:
            tasks.append((selection, lat, lng, rad, since_date, "start_date"))
            tasks.append((selection, lat, lng, rad, since_date, "decided_date"))

    raw_items = []
    with ThreadPoolExecutor(max_workers=12) as pool:
        for batch in pool.map(_query_single_hub, tasks):
            raw_items.extend(batch)

    seen_uids = set()
    leads = []

    for reg_label, rec in raw_items:
        uid = rec.get("uid") or rec.get("name")
        if uid in seen_uids:
            continue
        seen_uids.add(uid)

        status = str(rec.get("app_state") or "Undecided")
        if any(b in status.lower() for b in ["withdrawn", "refused", "rejected", "invalid"]):
            continue

        desc = str(rec.get("description") or "")
        desc_lower = desc.lower()
        if not desc or any(bad in desc_lower for bad in EXCLUDE_KEYWORDS):
            continue

        matched_trades = []
        est_val = 0
        supply_phase = "Phase 1: Immediate Tender"
        for trade_label, kws, base_val, phase in TRADE_MAPPING:
            if any(kw in desc_lower for kw in kws):
                matched_trades.append(trade_label)
                if base_val >= est_val:
                    est_val = base_val
                    supply_phase = phase

        if not matched_trades:
            continue

        other = rec.get("other_fields") or {}
        agent = next((str(other[k]).strip() for k in ["agent_company", "agent_name", "applicant_name"]
                      if other.get(k) and "see source" not in str(other[k]).lower()), "Homeowner Direct")

        is_approved = any(w in status.lower() for w in ["permit", "approv", "grant"])
        stage = "Approved (Ready to Build)" if is_approved else "Submitted (Quote Window)"
        address = str(rec.get("address") or "")
        street_view_url = f"https://www.google.com/maps/search/?api=1&query={urllib.parse.quote(address)}"

        leads.append({
            "Region": reg_label.split("—")[0].strip(),
            "Council": str(rec.get("area_name") or ""),
            "Reference": str(rec.get("name") or ""),
            "Stage": stage,
            "Supply Timing": supply_phase,
            "Date": str(rec.get("decided_date") or rec.get("start_date") or ""),
            "Trade Categories": ", ".join(matched_trades),
            "Est. Value (£)": est_val,
            "Site Address": address,
            "Postcode": str(rec.get("postcode") or ""),
            "Architect / Agent": agent,
            "Description": desc,
            "Inspect Site": street_view_url,
            "Portal Link": str(rec.get("url") or ""),
            "lat": rec.get("location_y"),
            "lon": rec.get("location_x")
        })

    return pd.DataFrame(leads)

def build_styled_excel(df_export):
    buf = io.BytesIO()
    clean_df = df_export.drop(columns=["lat", "lon"], errors="ignore")
    clean_df.to_excel(buf, index=False)
    buf.seek(0)

    wb = load_workbook(buf)
    ws = wb.active
    ws.title = "SiteRadar Leads"

    header_fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    zebra_fill = PatternFill(start_color="F1F5F9", end_color="F1F5F9", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1")
    )

    ws.row_dimensions[1].height = 28
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="left", vertical="center")

    for r in range(2, ws.max_row + 1):
        ws.row_dimensions[r].height = 24
        for c in range(1, ws.max_column + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = thin_border
            cell.alignment = Alignment(vertical="center", wrap_text=(c == 12))
            if r % 2 == 0:
                cell.fill = zebra_fill

    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out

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
            f"We noticed your recent planning application ({row['Reference']}) for "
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
    return buf

if "auth_user" not in st.session_state:
    st.session_state.auth_user = VALID_CLIENT_KEYS["DEMO-UK-2026"]

st.markdown(f"""
<div class="hero-banner">
    <div class="hero-title">🏗️ SiteRadar UK — National Construction & Planning Intelligence</div>
    <div class="hero-sub">Active License: <strong>{st.session_state.auth_user['company']}</strong> &nbsp;|&nbsp; 24 UK Regions & Counties &bull; Dual-Stage Statutory Feeds &bull; Architect Mapping & Outreach</div>
</div>
""", unsafe_allow_html=True)

with st.sidebar:
    st.markdown("### 🔐 Client Portal Access")
    access_code = st.text_input("Territory License Key", value="DEMO-UK-2026", type="password")
    if access_code in VALID_CLIENT_KEYS:
        st.session_state.auth_user = VALID_CLIENT_KEYS[access_code]
        st.success(f"Verified: {st.session_state.auth_user['company']}")
    else:
        st.error("Invalid License Key")
        st.stop()

    st.markdown("---")
    st.markdown("### 📍 Territory & Search Controls")
    locked_reg = st.session_state.auth_user["locked_region"]
    if locked_reg:
        selected_region = st.selectbox("1. Locked Territory", [locked_reg], disabled=True)
    else:
        selected_region = st.selectbox("1. UK County / Region", REGION_OPTIONS, index=0)

    days_window = st.slider("2. Lookback Window (Days)", min_value=3, max_value=30, value=14)
    postcode_search = st.text_input("3. Postcode Prefix (e.g. NR7, CB2, SW1, M1)", "").strip().upper()

    st.markdown("---")
    st.markdown("### ✉️ Customise Outreach Templates")
    client_company = st.text_input("Contractor Company Name", st.session_state.auth_user["company"])
    client_phone = st.text_input("Contractor Phone Number", "07700 900123")

with st.spinner(f"Aggregating statutory council portals across {selected_region}..."):
    df = fetch_region_data(selected_region, days_window)

if df.empty:
    st.warning("No matching projects found in this window. Expand the Lookback Window slider.")
else:
    f1, f2, f3 = st.columns([1.2, 1.8, 1])
    with f1:
        councils = sorted(df["Council"].dropna().unique().tolist())
        selected_councils = st.multiselect("Filter by Local Council(s)", councils, placeholder="All Councils")
    with f2:
        all_trades = [t[0] for t in TRADE_MAPPING]
        selected_trades = st.multiselect("Filter by Trade Sector(s)", all_trades, placeholder="All 10 Trade Sectors")
    with f3:
        stage_filter = st.selectbox("Application Stage", ["All Stages", "Submitted (Quote Window)", "Approved (Ready to Build)"])

    filtered = df.copy()
    if selected_councils:
        filtered = filtered[filtered["Council"].isin(selected_councils)]
    if selected_trades:
        pattern = "|".join([t.replace("&", r"\&") for t in selected_trades])
        filtered = filtered[filtered["Trade Categories"].str.contains(pattern, na=False)]
    if stage_filter != "All Stages":
        filtered = filtered[filtered["Stage"] == stage_filter]
    if postcode_search:
        filtered = filtered[filtered["Postcode"].str.startswith(postcode_search, na=False)]

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Verified Construction Leads", f"{len(filtered):,}")
    m2.metric("Est. Territory Pipeline", f"£{filtered['Est. Value (£)'].sum():,.0f}")
    m3.metric("Active Councils Covered", f"{filtered['Council'].nunique()}")
    m4.metric("Named Architects / Agents", f"{(filtered['Architect / Agent'] != 'Homeowner Direct').sum()}")

    tab1, tab2, tab3, tab4 = st.tabs([
        "📋 Live Tender Feed",
        "🏛️ Architect & Agent Leaderboard",
        "🗺️ UK Territory Map",
        "✉️ Homeowner & Architect Outreach"
    ])

    with tab1:
        display_df = filtered.drop(columns=["lat", "lon"], errors="ignore")
        st.dataframe(
            display_df,
            width="stretch",
            hide_index=True,
            column_config={
                "Est. Value (£)": st.column_config.NumberColumn(format="£%d"),
                "Inspect Site": st.column_config.LinkColumn("Street View", display_text="📍 Inspect Site"),
                "Portal Link": st.column_config.LinkColumn("Council File", display_text="📄 View Plans")
            }
        )

    with tab2:
        st.markdown("#### Top Active Architectural Practices & Planning Agents")
        st.caption("Contact these practices to join their preferred local builder and subcontractor tender lists.")
        arch_df = filtered[filtered["Architect / Agent"] != "Homeowner Direct"]
        if arch_df.empty:
            st.info("No named architectural practices found in this filtered subset.")
        else:
            leaderboard = (
                arch_df.groupby("Architect / Agent", as_index=False)
                .agg(
                    Active_Applications=("Reference", "count"),
                    Total_Pipeline_Value=("Est. Value (£)", "sum"),
                    Councils_Active=("Council", lambda x: ", ".join(sorted(set(x)))),
                    Project_Types=("Trade Categories", lambda x: ", ".join(sorted(set(x))))
                )
                .sort_values(by=["Active_Applications", "Total_Pipeline_Value"], ascending=False)
            )
            st.dataframe(
                leaderboard,
                width="stretch",
                hide_index=True,
                column_config={"Total_Pipeline_Value": st.column_config.NumberColumn("Total Pipeline (£)", format="£%d")}
            )

    with tab3:
        map_df = filtered.dropna(subset=["lat", "lon"])
        if not map_df.empty:
            zoom_lvl = 5 if selected_region.startswith("🇬🇧 All UK") else 9
            st.map(map_df[["lat", "lon"]], zoom=zoom_lvl)
        else:
            st.info("Map coordinates unavailable for this filter selection.")

    with tab4:
        if not filtered.empty:
            sample_idx = st.selectbox(
                "Select a project to generate Homeowner Letter + Architect B2B Pitch:",
                options=filtered.index.tolist(),
                format_func=lambda i: f"{filtered.loc[i, 'Site Address']} — {filtered.loc[i, 'Trade Categories']} ({filtered.loc[i, 'Stage']})"
            )
            row = filtered.loc[sample_idx]
            c_left, c_right = st.columns(2)
            with c_left:
                st.markdown("**1. Direct-to-Homeowner Letter (Post / Letterbox Drop)**")
                st.code(f"""Date: {datetime.now().strftime('%d %B %Y')}
Planning Reference: {row['Reference']} ({row['Council']})

To The Homeowner,
{row['Site Address']}

Dear Homeowner,

We noticed your recent planning application ({row['Reference']}) for {str(row['Description']).rstrip('.')} at {row['Site Address']}.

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
    dl1, dl2, _ = st.columns([1.1, 1.3, 1.6])
    with dl1:
        if not filtered.empty:
            st.download_button(
                label="📊 Download Branded Excel Pack (.xlsx)",
                data=build_styled_excel(filtered),
                file_name=f"SiteRadar_Leads_{datetime.now().strftime('%Y-%m-%d')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                width="stretch"
            )
    with dl2:
        if not filtered.empty:
            st.download_button(
                label="✉️ Download Print-Ready Word Letters (.docx)",
                data=generate_docx_pack(filtered.reset_index(drop=True), client_company, client_phone),
                file_name=f"SiteRadar_Letters_{datetime.now().strftime('%Y-%m-%d')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                width="stretch"
            )
