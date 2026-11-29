import io
import time
import urllib.parse
import requests
import pandas as pd
import streamlit as st
from datetime import datetime, timedelta
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from docx import Document
from docx.shared import Pt

st.set_page_config(
    page_title="SiteRadar UK | Construction & Planning Intelligence",
    page_icon="🏗️",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
<style>
    #MainMenu {visibility: hidden;}
    footer {visibility: hidden;}
    header {visibility: hidden;}
    .block-container {padding-top: 1.4rem; padding-bottom: 2.5rem; max-width: 1440px;}
    .hero-card {
        background: linear-gradient(125deg, #0F172A 0%, #1E293B 55%, #1D4ED8 100%);
        border: 1px solid #334155;
        border-radius: 14px;
        padding: 24px 30px;
        margin-bottom: 22px;
        box-shadow: 0 10px 25px -5px rgba(0, 0, 0, 0.45);
    }
    .hero-badge {
        display: inline-block;
        background: rgba(59, 130, 246, 0.22);
        border: 1px solid #60A5FA;
        color: #93C5FD;
        font-size: 0.74rem;
        font-weight: 700;
        padding: 4px 12px;
        border-radius: 999px;
        margin-bottom: 10px;
        letter-spacing: 0.05em;
        text-transform: uppercase;
    }
    .hero-title {font-size: 1.85rem; font-weight: 700; color: #FFFFFF; margin: 0; line-height: 1.2;}
    .hero-sub {font-size: 0.95rem; color: #CBD5E1; margin-top: 8px;}
    div[data-testid="metric-container"] {
        background: #111827;
        border: 1px solid #1F2937;
        border-top: 3px solid #3B82F6;
        padding: 18px 20px;
        border-radius: 12px;
        box-shadow: 0 4px 12px rgba(0, 0, 0, 0.25);
    }
    .stTabs [data-baseweb="tab-list"] {gap: 8px; margin-bottom: 14px;}
    .stTabs [data-baseweb="tab"] {
        background-color: #111827;
        border-radius: 8px;
        padding: 10px 18px;
        border: 1px solid #1F2937;
        font-weight: 600;
    }
    .stTabs [aria-selected="true"] {
        background-color: #2563EB !important;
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

REGIONAL_HUBS = {
    "Norfolk & Norwich (NR)": [(52.6309, 1.2974, 32), (52.6060, 1.7298, 22), (52.7540, 0.4020, 25)],
    "Suffolk & Ipswich (IP / CO)": [(52.0567, 1.1482, 30), (52.2474, 0.7183, 25)],
    "Cambridgeshire & Peterborough (CB / PE)": [(52.2053, 0.1218, 30), (52.5695, -0.2405, 25)],
    "Essex — Chelmsford, Colchester & Southend (CM / CO / SS)": [(51.7356, 0.4685, 30), (51.8959, 0.8919, 25)],
    "Hertfordshire & Bedfordshire (AL / SG / LU / MK)": [(51.7520, -0.3360, 30), (52.0406, -0.7594, 25)],
    "Greater London — South & West (SW / TW / KT / CR / SM)": [(51.4613, -0.3037, 18), (51.3762, -0.0982, 18)],
    "Greater London — North & East (N / NW / E / EN / IG)": [(51.5900, -0.1500, 18), (51.5500, 0.0500, 18)],
    "Surrey — Guildford, Woking & Reigate (GU / KT / RH)": [(51.2362, -0.5704, 30), (51.2400, -0.2050, 22)],
    "Kent — Maidstone, Canterbury & Sevenoaks (ME / CT / TN)": [(51.2787, 0.5217, 30), (51.2802, 1.0789, 25)],
    "Sussex — Brighton, Crawley & Chichester (BN / RH / PO)": [(50.8225, -0.1372, 30), (50.8365, -0.7792, 25)],
    "Hampshire & Dorset (SO / PO / BH)": [(50.9097, -1.4044, 30), (50.7192, -1.8808, 25)],
    "Berkshire & Oxfordshire (RG / SL / OX)": [(51.4543, -0.9781, 30), (51.7520, -1.2577, 25)],
    "Buckinghamshire & Northamptonshire (HP / MK / NN)": [(51.8156, -0.8084, 30), (52.2405, -0.9027, 25)],
    "Bristol, Bath & Somerset (BS / BA / TA)": [(51.4545, -2.5879, 30), (51.0150, -3.1029, 25)],
    "Gloucestershire & Wiltshire (GL / SN / BA)": [(51.8642, -2.2382, 30), (51.5558, -1.7797, 25)],
    "Devon & Cornwall (EX / PL / TR)": [(50.7184, -3.5339, 30), (50.3755, -4.1427, 25)],
    "West Midlands — Birmingham, Solihull & Coventry (B / CV / WS)": [(52.4862, -1.8904, 30), (52.4068, -1.5197, 22)],
    "East Midlands — Nottingham, Leicester & Derby (NG / LE / DE)": [(52.9548, -1.1581, 30), (52.6369, -1.1398, 25)],
    "Lincolnshire & Humberside (LN / DN / HU)": [(53.2307, -0.5406, 30), (53.7676, -0.3274, 25)],
    "North West — Manchester, Cheshire & Liverpool (M / WA / L / SK)": [(53.4808, -2.2426, 30), (53.4084, -2.9916, 25)],
    "Lancashire & Cumbria (PR / BB / LA / CA)": [(53.7632, -2.7031, 30), (54.8925, -2.9329, 25)],
    "Yorkshire — Leeds, Sheffield & York (LS / S / YO)": [(53.8008, -1.5491, 30), (53.3811, -1.4701, 25)],
    "North East — Newcastle, Durham & Teesside (NE / DH / TS)": [(54.9783, -1.6178, 30), (54.5742, -1.2350, 25)],
    "Scotland & Wales — Edinburgh, Glasgow & Cardiff (EH / G / CF)": [(55.9533, -3.1883, 25), (55.8642, -4.2518, 25), (51.4816, -3.1791, 25)],
}

TRADE_MAPPING = [
    ("New Builds & Self-Builds", ["new dwelling", "erection of dwelling", "demolition and erection", "self build", "replacement dwelling"], 220000, "Phase 1: Groundworks & Main Build"),
    ("Extensions & Structural Builders", ["rear extension", "side extension", "two storey", "two-storey", "single storey", "single-storey", "wrap around", "ground floor extension", "first floor extension", "extension"], 55000, "Phase 1: Immediate Tender"),
    ("Loft Conversions & Roofing", ["loft conversion", "dormer", "hip to gable", "mansard", "roof extension", "re-roofing", "roof alterations", "pitched roof"], 48000, "Phase 1–2: Structural & Roof"),
    ("Glazing, Orangeries & Bi-Folds", ["bi-fold", "sliding doors", "orangery", "conservatory", "glazed", "sunroom", "fenestration", "roof lantern", "windows"], 28000, "Phase 2: First-Fix Watertight"),
    ("Kitchens & Interior Remodelling", ["remodelling", "internal and external alterations", "internal alterations", "open plan", "annexe", "alterations"], 32000, "Phase 3: Second-Fix Fit-Out"),
    ("Garage Conversions & Porches", ["garage conversion", "porch", "carport", "garage"], 22000, "Phase 1: Immediate Tender"),
    ("Garden Rooms & Outbuildings", ["outbuilding", "garden room", "summerhouse", "home office", "gym", "studio", "shed"], 24000, "Phase 1: Standalone Build"),
    ("Landscaping, Driveways & Pools", ["swimming pool", "retaining wall", "driveway", "dropped kerb", "patio", "landscaping", "access"], 18000, "Phase 3: External Completion"),
    ("Solar, Heat Pumps & Eco-Retrofit", ["solar", "photovoltaic", "air source heat pump", "ground source", "battery storage", "ev charger"], 14000, "Phase 2–3: M&E Installation"),
    ("Commercial & Change of Use", ["change of use", "shopfront", "office", "warehouse", "industrial", "commercial"], 65000, "Commercial Tender"),
]

EXCLUDE_KEYWORDS = [
    "tree", "felling", "crown", "advertisement", "signage", "discharge of condition",
    "non-material amendment", "non material amendment", "certificate of lawfulness",
    "s73", "variation of condition", "telecom", "mast", "ash", "oak", "sycamore", "hedgerow"
]

def _fetch_live_from_api(region_name, days_back):
    hubs = REGIONAL_HUBS[region_name]
    start_date = (datetime.now() - timedelta(days=days_back)).strftime("%Y-%m-%d")
    end_date = datetime.now().strftime("%Y-%m-%d")
    url = "https://www.planit.org.uk/api/applics/json"
    headers = {
        "User-Agent": "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/128.0.0.0 Safari/537.36",
        "Accept": "application/json"
    }

    seen_uids = set()
    leads = []
    api_errors = []

    for idx, (lat, lng, radius_km) in enumerate(hubs):
        if idx > 0:
            time.sleep(1.1)
        params = {
            "lat": lat,
            "lng": lng,
            "krad": radius_km,
            "start_date": start_date,
            "end_date": end_date,
            "pg_sz": 500
        }
        try:
            resp = requests.get(url, params=params, headers=headers, timeout=45)
            if resp.status_code != 200:
                api_errors.append(f"HTTP {resp.status_code}")
                continue
            records = resp.json().get("records", [])
        except Exception as exc:
            api_errors.append(str(exc))
            continue

        for rec in records:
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
                "Council": str(rec.get("area_name") or ""),
                "Reference": str(rec.get("name") or ""),
                "Stage": stage,
                "Supply Timing": supply_phase,
                "Filed Date": str(rec.get("start_date") or ""),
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

    return pd.DataFrame(leads), api_errors

def get_region_leads(region_name, days_back):
    cache_key = f"cache_{region_name}_{days_back}"
    if cache_key in st.session_state and not st.session_state[cache_key].empty:
        return st.session_state[cache_key], []
    df_res, errs = _fetch_live_from_api(region_name, days_back)
    if not df_res.empty:
        st.session_state[cache_key] = df_res
    return df_res, errs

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
            cell.alignment = Alignment(vertical="center", wrap_text=(c == 11))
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
    return buf

if "auth_user" not in st.session_state:
    st.session_state.auth_user = VALID_CLIENT_KEYS["DEMO-UK-2026"]

st.markdown(f"""
<div class="hero-card">
    <div class="hero-badge">Enterprise Construction Intelligence &bull; 24 UK Regions</div>
    <div class="hero-title">🏗️ SiteRadar UK — Live Planning & Tender Portal</div>
    <div class="hero-sub">Active License: <strong>{st.session_state.auth_user['company']}</strong> &nbsp;|&nbsp; Real-Time Council Feeds, Architect Leaderboard & Automated Homeowner Mail-Merge</div>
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
        selected_region = st.selectbox("1. UK County / Region (24 Available)", list(REGIONAL_HUBS.keys()), index=0)

    days_window = st.slider("2. Lookback Window (Days)", min_value=3, max_value=30, value=21)
    postcode_search = st.text_input("3. Postcode Prefix (e.g. NR7, CB2, SW1)", "").strip().upper()

    if st.button("🔄 Refresh Live Council Feed", width="stretch"):
        st.session_state.pop(f"cache_{selected_region}_{days_window}", None)
        st.rerun()

    st.markdown("---")
    st.markdown("### ✉️ Customise Outreach Templates")
    client_company = st.text_input("Contractor Company Name", st.session_state.auth_user["company"])
    client_phone = st.text_input("Contractor Phone Number", "07700 900123")

with st.spinner(f"Aggregating statutory council portals across {selected_region}..."):
    df, errs = get_region_leads(selected_region, days_window)

if df.empty:
    st.warning("No matching projects returned on this pass. Click 'Refresh Live Council Feed' in the sidebar or expand the Lookback Window slider.")
    if errs:
        st.caption(f"API status note: {', '.join(set(errs))}")
else:
    f1, f2, f3 = st.columns([1.2, 1.8, 1])
    with f1:
        councils = sorted(df["Council"].dropna().unique().tolist())
        selected_councils = st.multiselect("Filter by Local Council(s)", councils, placeholder="All Councils in Territory")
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
    m3.metric("Local Councils Covered", f"{filtered['Council'].nunique()}")
    m4.metric("Named Architects / Agents", f"{(filtered['Architect / Agent'] != 'Homeowner Direct').sum()}")

    tab1, tab2, tab3, tab4 = st.tabs([
        "📋 Live Tender Feed",
        "🏛️ Architect & Agent Leaderboard",
        "🗺️ Territory Map",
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
        st.caption("Contact these practices directly to join their preferred local builder and subcontractor tender lists.")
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
            st.map(map_df[["lat", "lon"]], zoom=9)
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
