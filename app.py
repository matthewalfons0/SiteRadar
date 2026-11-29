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
    .block-container {padding-top: 1.3rem; padding-bottom: 2.5rem; max-width: 1440px;}
    .hero-card {
        background: linear-gradient(125deg, #0F172A 0%, #1E293B 55%, #1D4ED8 100%);
        border: 1px solid #334155;
        border-radius: 14px;
        padding: 22px 28px;
        margin-bottom: 20px;
        box-shadow: 0 8px 20px -4px rgba(15, 23, 42, 0.25);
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
        margin-bottom: 8px;
        letter-spacing: 0.05em;
        text-transform: uppercase;
    }
    .hero-title {font-size: 1.8rem; font-weight: 700; color: #FFFFFF; margin: 0; line-height: 1.2;}
    .hero-sub {font-size: 0.94rem; color: #CBD5E1; margin-top: 6px;}
    div[data-testid="metric-container"] {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-top: 3px solid #2563EB;
        padding: 16px 20px;
        border-radius: 12px;
        box-shadow: 0 2px 8px rgba(15, 23, 42, 0.05);
    }
    .stTabs [data-baseweb="tab-list"] {gap: 8px; margin-bottom: 14px;}
    .stTabs [data-baseweb="tab"] {
        background-color: #F8FAFC;
        border-radius: 8px;
        padding: 10px 18px;
        border: 1px solid #E2E8F0;
        font-weight: 600;
    }
    .stTabs [aria-selected="true"] {
        background-color: #1D4ED8 !important;
        color: #FFFFFF !important;
        border-color: #1D4ED8 !important;
    }
</style>
""", unsafe_allow_html=True)

VALID_CLIENT_KEYS = {
    "DEMO-UK-2026": {"company": "Demo Partner (All UK Access)", "locked_region": None},
    "APEX-NR-01": {"company": "Apex Bespoke Builds Ltd", "locked_region": "Norfolk & Norwich (NR)"},
    "CAMB-LOFT-02": {"company": "Cambridge Loft & Extension Co", "locked_region": "Cambridgeshire & Peterborough (CB / PE)"},
}

# Tightly calibrated radii across all 33 territories so PlanIt responds in <4 seconds everywhere
REGIONAL_CENTRES = {
    "Norfolk & Norwich (NR)": (52.6309, 1.2974, 22),
    "Suffolk & Ipswich (IP / CO)": (52.0567, 1.1482, 22),
    "Cambridgeshire & Peterborough (CB / PE)": (52.2053, 0.1218, 20),
    "Essex — Chelmsford & Mid-Essex (CM)": (51.7356, 0.4685, 18),
    "Essex — Colchester & Tendring (CO)": (51.8959, 0.8919, 20),
    "Hertfordshire — St Albans & Mid-Herts (AL / SG)": (51.7520, -0.3360, 14),
    "Bedfordshire & Milton Keynes (LU / MK)": (52.0406, -0.7594, 15),
    "Greater London — South West & Surrey Border (SW / TW / KT)": (51.4400, -0.3000, 6),
    "Greater London — South East & Kent Border (SE / BR / CR)": (51.4000, -0.0200, 6),
    "Greater London — North & West (N / NW / HA / UB)": (51.5800, -0.2200, 6),
    "Greater London — East & Essex Border (E / IG / RM)": (51.5600, 0.0800, 6),
    "Surrey — Guildford & Woking (GU / KT)": (51.2362, -0.5704, 14),
    "Kent — Maidstone & Mid-Kent (ME / TN)": (51.2787, 0.5217, 16),
    "Kent — Canterbury & East Kent (CT)": (51.2802, 1.0789, 18),
    "Sussex — Brighton & Mid-Sussex (BN / RH)": (50.8225, -0.1372, 15),
    "Hampshire — Southampton & Winchester (SO)": (50.9097, -1.4044, 15),
    "Dorset — Bournemouth & Poole (BH)": (50.7192, -1.8808, 16),
    "Berkshire — Reading & Wokingham (RG)": (51.4543, -0.9781, 14),
    "Oxfordshire — Oxford & Cherwell (OX)": (51.7520, -1.2577, 14),
    "Bristol & Bath (BS / BA)": (51.4545, -2.5879, 12),
    "Gloucestershire — Cheltenham & Gloucester (GL)": (51.8642, -2.2382, 16),
    "Devon — Exeter & South Devon (EX / TQ)": (50.7184, -3.5339, 18),
    "West Midlands — Birmingham & Solihull (B)": (52.4862, -1.8904, 11),
    "East Midlands — Nottingham & Derby (NG / DE)": (52.9548, -1.1581, 14),
    "East Midlands — Leicester (LE)": (52.6369, -1.1398, 15),
    "North West — Greater Manchester (M / SK / WA)": (53.4808, -2.2426, 11),
    "North West — Liverpool & Merseyside (L / CH)": (53.4084, -2.9916, 11),
    "Yorkshire — Leeds & Bradford (LS / BD)": (53.8008, -1.5491, 11),
    "Yorkshire — Sheffield & South Yorks (S)": (53.3811, -1.4701, 12),
    "North East — Newcastle & Tyneside (NE)": (54.9783, -1.6178, 13),
    "Scotland — Edinburgh & Lothian (EH)": (55.9533, -3.1883, 12),
    "Scotland — Glasgow & Clyde (G)": (55.8642, -4.2518, 12),
    "Wales — Cardiff & Vale (CF)": (51.4816, -3.1791, 14),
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

def _query_planit_with_fallback(lat, lng, radius_km, start_date):
    url = "https://www.planit.org.uk/api/applics/json"
    headers = {"User-Agent": "SiteRadarUK/1.0"}
    last_err = None

    # Primary radius + automatic half-radius fallback so dense areas never time out
    half_rad = max(3, radius_km // 2)
    for rad, page_size, timeout_sec in [(radius_km, 200, 22), (half_rad, 120, 28)]:
        params = {
            "lat": lat,
            "lng": lng,
            "krad": rad,
            "start_date": start_date,
            "pg_sz": page_size
        }
        try:
            resp = requests.get(url, params=params, headers=headers, timeout=timeout_sec)
            if resp.status_code == 200:
                return resp.json().get("records", []), None
            if resp.status_code == 429:
                time.sleep(3)
                last_err = "Rate limit cooldown (HTTP 429)"
                continue
            last_err = f"HTTP {resp.status_code}"
        except requests.Timeout:
            last_err = "Council feed busy (timed out)"
            continue
        except Exception as exc:
            last_err = str(exc)
            break

    return [], last_err

def get_region_leads(region_name, days_back):
    if "region_cache" not in st.session_state:
        st.session_state.region_cache = {}

    cache_key = f"{region_name}__{days_back}"
    if cache_key in st.session_state.region_cache:
        return st.session_state.region_cache[cache_key], None

    lat, lng, radius_km = REGIONAL_CENTRES[region_name]
    start_date = (datetime.now() - timedelta(days=days_back)).strftime("%Y-%m-%d")

    records, err = _query_planit_with_fallback(lat, lng, radius_km, start_date)
    if err or not records:
        return pd.DataFrame(), err

    leads = []
    for rec in records:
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

    df_out = pd.DataFrame(leads)
    if not df_out.empty:
        st.session_state.region_cache[cache_key] = df_out
    return df_out, None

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
    <div class="hero-badge">Enterprise Construction Intelligence &bull; 33 UK Territories</div>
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
        selected_region = st.selectbox("1. UK County / Region (33 Available)", list(REGIONAL_CENTRES.keys()), index=0)

    days_window = st.slider("2. Lookback Window (Days)", min_value=3, max_value=21, value=14)
    postcode_search = st.text_input("3. Postcode Prefix (e.g. NR7, CB2, SW1)", "").strip().upper()

    if st.button("🔄 Refresh Live Council Feed", width="stretch"):
        if "region_cache" in st.session_state:
            st.session_state.region_cache.pop(f"{selected_region}__{days_window}", None)
        st.rerun()

    with st.expander("✉️ Customise Outreach Letters", expanded=False):
        client_company = st.text_input("Contractor Company Name", st.session_state.auth_user["company"])
        client_phone = st.text_input("Contractor Phone Number", "07700 900123")

with st.spinner(f"Fetching statutory council records across {selected_region}..."):
    df, err_msg = get_region_leads(selected_region, days_window)

if df.empty:
    st.warning("The UK planning portal is momentarily busy for this area. Wait 5 seconds and click 'Refresh Live Council Feed' in the sidebar.")
    if err_msg:
        st.caption(f"Feed status: {err_msg}")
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
        filtered = filtered[filtered["Trade Categories"].apply(lambda x: any(t in str(x) for t in selected_trades))]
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
        map_df = filtered.copy()
        map_df["lat"] = pd.to_numeric(map_df["lat"], errors="coerce")
        map_df["lon"] = pd.to_numeric(map_df["lon"], errors="coerce")
        map_df = map_df.dropna(subset=["lat", "lon"])
        if not map_df.empty:
            st.map(map_df[["lat", "lon"]], zoom=10)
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
