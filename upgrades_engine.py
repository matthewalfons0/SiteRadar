import os
import re
import json
import sqlite3
import smtplib
from datetime import datetime
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from urllib.parse import quote_plus

import pandas as pd
import requests
import streamlit as st

try:
    import psycopg2
    import psycopg2.extras
    HAS_PSYCOPG2 = True
except ImportError:
    HAS_PSYCOPG2 = False

DB_PATH = os.getenv("SITERADAR_DB_PATH", "siteradar_pro.db")


def _get_database_url() -> str:
    try:
        if "DATABASE_URL" in st.secrets and st.secrets["DATABASE_URL"]:
            return str(st.secrets["DATABASE_URL"]).strip()
    except Exception:
        pass
    return os.getenv("DATABASE_URL", "").strip()


def _uses_postgres() -> bool:
    url = _get_database_url()
    return bool(url and (url.startswith("postgres://") or url.startswith("postgresql://")) and HAS_PSYCOPG2)


class _DbCursor:
    def __init__(self, raw_cursor, is_postgres: bool):
        self._cur = raw_cursor
        self._is_postgres = is_postgres

    def _adapt_sql(self, sql: str) -> str:
        if not self._is_postgres:
            return sql
        adapted = sql.replace("?", "%s")
        adapted = re.sub(r"\bINTEGER PRIMARY KEY AUTOINCREMENT\b", "SERIAL PRIMARY KEY", adapted, flags=re.IGNORECASE)
        adapted = re.sub(r"\bAUTOINCREMENT\b", "", adapted, flags=re.IGNORECASE)
        return adapted

    def execute(self, sql: str, params=None):
        query = self._adapt_sql(sql)
        if params is None:
            self._cur.execute(query)
        else:
            self._cur.execute(query, params)
        return self

    def fetchone(self):
        return self._cur.fetchone()

    def fetchall(self):
        return self._cur.fetchall()

    @property
    def description(self):
        return self._cur.description


class _DbConnection:
    def __init__(self, raw_conn, is_postgres: bool):
        self._conn = raw_conn
        self._is_postgres = is_postgres

    def cursor(self):
        return _DbCursor(self._conn.cursor(), self._is_postgres)

    def execute(self, sql: str, params=None):
        cur = self.cursor()
        cur.execute(sql, params)
        return cur

    def commit(self):
        self._conn.commit()

    def close(self):
        self._conn.close()


def _get_db_connection() -> _DbConnection:
    if _uses_postgres():
        url = _get_database_url()
        sslmode = "require" if "sslmode=" not in url else None
        if sslmode:
            raw_conn = psycopg2.connect(url, sslmode=sslmode)
        else:
            raw_conn = psycopg2.connect(url)
        return _DbConnection(raw_conn, is_postgres=True)

    raw_conn = sqlite3.connect(DB_PATH, check_same_thread=False)
    return _DbConnection(raw_conn, is_postgres=False)


def _read_sql_df(sql: str, params=None) -> pd.DataFrame:
    conn = _get_db_connection()
    try:
        cur = conn.execute(sql, params)
        rows = cur.fetchall()
        cols = [desc[0] for desc in cur.description] if cur.description else []
        return pd.DataFrame(rows, columns=cols)
    finally:
        conn.close()


# ==============================================================================
# DATABASE INITIALIZATION (Postgres via DATABASE_URL with SQLite fallback)
# ==============================================================================
def init_upgrades_db():
    conn = _get_db_connection()
    try:
        cur = conn.cursor()

        # 5. Lead CRM & Pipeline Tracker
        cur.execute("""
            CREATE TABLE IF NOT EXISTS lead_crm (
                user_email TEXT NOT NULL,
                lead_ref TEXT NOT NULL,
                site_address TEXT,
                council TEXT,
                est_value REAL DEFAULT 0,
                status TEXT DEFAULT 'New',
                notes TEXT DEFAULT '',
                follow_up_date TEXT DEFAULT '',
                updated_at TEXT,
                PRIMARY KEY (user_email, lead_ref)
            )
        """)

        # 2. Alert Preferences (Email & WhatsApp)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS alert_subscriptions (
                user_email TEXT PRIMARY KEY,
                whatsapp_number TEXT DEFAULT '',
                postcodes TEXT DEFAULT '',
                trades TEXT DEFAULT '',
                frequency TEXT DEFAULT 'Daily',
                email_enabled INTEGER DEFAULT 1,
                whatsapp_enabled INTEGER DEFAULT 0,
                updated_at TEXT
            )
        """)

        # 3. Architect & Planning Agent Contact Enrichment Directory
        cur.execute("""
            CREATE TABLE IF NOT EXISTS architect_directory (
                agent_name TEXT PRIMARY KEY,
                firm_name TEXT DEFAULT '',
                email TEXT DEFAULT '',
                phone TEXT DEFAULT '',
                website TEXT DEFAULT '',
                linkedin_url TEXT DEFAULT '',
                updated_at TEXT
            )
        """)

        # 4. Direct-Mail Fulfillment Order Log (Stannp / Lob)
        cur.execute("""
            CREATE TABLE IF NOT EXISTS direct_mail_orders (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_email TEXT NOT NULL,
                lead_refs TEXT NOT NULL,
                letter_count INTEGER NOT NULL,
                price_gbp REAL NOT NULL,
                provider TEXT DEFAULT 'stannp',
                provider_batch_id TEXT DEFAULT '',
                status TEXT DEFAULT 'Pending Payment',
                created_at TEXT
            )
        """)

        conn.commit()
    finally:
        conn.close()


# ==============================================================================
# 1. CLEAN DATA ACCURACY FIRST (Non-Building /FUL Noise Filter)
# ==============================================================================
NON_BUILDING_KEYWORDS = [
    r"\billuminated sign\b",
    r"\btotem sign\b",
    r"\bfascia sign\b",
    r"\badvertisement\b",
    r"\badvertising\b",
    r"\bhoarding sign\b",
    r"\btree works\b",
    r"\bfell\b.*\btree",
    r"\bcrown lift\b",
    r"\bcrown reduction\b",
    r"\btpo\b",
    r"\bconservation area tree\b",
    r"\bdischarge of condition",
    r"\bnon[- ]material amendment\b",
    r"\bcertificate of lawfulness\b",
    r"\btelecom\b",
    r"\bmonopole\b",
    r"\b5g\b.*\bmast\b",
    r"\bchange of use only\b",
    r"\bvariation of condition\b",
    r"\bsubstation\b",
    r"\bbattery storage\b",
    r"\bsolar farm\b",
    r"\bstreet furniture\b",
    r"\bbollards?\b",
    r"\bcycle stand\b",
    r"\batm\b",
]

_NOISE_REGEX = re.compile("|".join(NON_BUILDING_KEYWORDS), flags=re.IGNORECASE)


def is_genuine_physical_build(row: pd.Series) -> bool:
    """Returns False if an application is signage, tree works, condition discharge, etc."""
    text_fields = [
        str(row.get("Description", "")),
        str(row.get("description", "")),
        str(row.get("Proposal", "")),
        str(row.get("proposal", "")),
        str(row.get("Project Title", "")),
        str(row.get("Trade Categories", "")),
    ]
    combined = " ".join(text_fields).strip()
    if not combined:
        return True
    return not bool(_NOISE_REGEX.search(combined))


def clean_leads_dataframe(df: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    """
    Drop-in cleaner for your scraper output or live Streamlit DataFrame.
    Returns (cleaned_df, removed_count).
    """
    if df is None or df.empty:
        return df, 0
    mask = df.apply(is_genuine_physical_build, axis=1)
    cleaned = df[mask].copy()
    removed = int((~mask).sum())
    return cleaned, removed


# ==============================================================================
# 2. INSTANT EMAIL & WHATSAPP ALERTS FOR NEW LOCAL APPROVALS
# ==============================================================================
def save_alert_preferences(
    user_email: str,
    whatsapp_number: str,
    postcodes: str,
    trades: str,
    frequency: str,
    email_enabled: bool,
    whatsapp_enabled: bool,
):
    init_upgrades_db()
    conn = _get_db_connection()
    try:
        conn.execute(
            """
            INSERT INTO alert_subscriptions
                (user_email, whatsapp_number, postcodes, trades, frequency, email_enabled, whatsapp_enabled, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(user_email) DO UPDATE SET
                whatsapp_number=excluded.whatsapp_number,
                postcodes=excluded.postcodes,
                trades=excluded.trades,
                frequency=excluded.frequency,
                email_enabled=excluded.email_enabled,
                whatsapp_enabled=excluded.whatsapp_enabled,
                updated_at=excluded.updated_at
            """,
            (
                user_email.lower().strip(),
                whatsapp_number.strip(),
                postcodes.strip(),
                trades.strip(),
                frequency,
                int(email_enabled),
                int(whatsapp_enabled),
                datetime.utcnow().isoformat(),
            ),
        )
        conn.commit()
    finally:
        conn.close()


def get_alert_preferences(user_email: str) -> dict:
    init_upgrades_db()
    conn = _get_db_connection()
    try:
        cur = conn.cursor()
        cur.execute("SELECT * FROM alert_subscriptions WHERE user_email = ?", (user_email.lower().strip(),))
        row = cur.fetchone()
    finally:
        conn.close()

    if not row:
        return {
            "whatsapp_number": "",
            "postcodes": "CB1, CB2, CB3, CB4",
            "trades": "Extensions & Structural Builders",
            "frequency": "Daily",
            "email_enabled": True,
            "whatsapp_enabled": False,
        }
    return {
        "whatsapp_number": row[1],
        "postcodes": row[2],
        "trades": row[3],
        "frequency": row[4],
        "email_enabled": bool(row[5]),
        "whatsapp_enabled": bool(row[6]),
    }


def send_approval_digest_email(to_email: str, leads_df: pd.DataFrame, postcodes_label: str) -> tuple[bool, str]:
    """Sends branded HTML digest via SMTP (configure SMTP_HOST/USER/PASS in Streamlit Secrets)."""
    smtp_host = st.secrets.get("SMTP_HOST", os.getenv("SMTP_HOST", ""))
    smtp_port = int(st.secrets.get("SMTP_PORT", os.getenv("SMTP_PORT", "587")))
    smtp_user = st.secrets.get("SMTP_USER", os.getenv("SMTP_USER", ""))
    smtp_pass = st.secrets.get("SMTP_PASS", os.getenv("SMTP_PASS", ""))
    app_url = st.secrets.get("APP_URL", "https://siteradar-uk.streamlit.app/")

    if not (smtp_host and smtp_user and smtp_pass):
        return False, "SMTP credentials not configured in Streamlit Secrets yet."

    count = len(leads_df)
    subject = f"{count} new building leads in {postcodes_label} — click to print letters"

    rows_html = ""
    for _, r in leads_df.head(8).iterrows():
        ref = r.get("Reference", "N/A")
        addr = r.get("Site Address", "Address on file")
        val = r.get("Est. Value (£)", r.get("Est. Guide Value (£)", 0))
        stage = r.get("Stage", "Submitted")
        rows_html += f"<li><strong>{addr}</strong> ({ref}) — {stage} | Est. £{val:,}</li>"

    html = f"""
    <div style="font-family: Arial, sans-serif; max-width: 600px; color: #111;">
      <h2 style="margin-bottom: 4px;">SiteRadar Local Lead Alert</h2>
      <p style="color: #444;"><strong>{count} verified physical build leads</strong> matched your {postcodes_label} filter:</p>
      <ul style="line-height: 1.6;">{rows_html}</ul>
      <p style="margin-top: 20px;">
        <a href="{app_url}" style="background: #0f172a; color: #fff; padding: 12px 20px; text-decoration: none; border-radius: 6px; font-weight: bold;">
          Open SiteRadar & Print Homeowner Letters →
        </a>
      </p>
    </div>
    """

    msg = MIMEMultipart("alternative")
    msg["Subject"] = subject
    msg["From"] = smtp_user
    msg["To"] = to_email
    msg.attach(MIMEText(html, "html"))

    try:
        with smtplib.SMTP(smtp_host, smtp_port, timeout=15) as server:
            server.starttls()
            server.login(smtp_user, smtp_pass)
            server.sendmail(smtp_user, [to_email], msg.as_string())
        return True, f"Digest sent to {to_email}"
    except Exception as exc:
        return False, f"Email error: {exc}"


def send_whatsapp_digest(whatsapp_number: str, count: int, postcodes_label: str) -> tuple[bool, str]:
    """Sends WhatsApp alert via Twilio WhatsApp API (configure TWILIO_* in Streamlit Secrets)."""
    sid = st.secrets.get("TWILIO_ACCOUNT_SID", os.getenv("TWILIO_ACCOUNT_SID", ""))
    token = st.secrets.get("TWILIO_AUTH_TOKEN", os.getenv("TWILIO_AUTH_TOKEN", ""))
    from_wa = st.secrets.get("TWILIO_WHATSAPP_FROM", "whatsapp:+14155238886")
    app_url = st.secrets.get("APP_URL", "https://siteradar-uk.streamlit.app/")

    if not (sid and token and whatsapp_number):
        return False, "Twilio WhatsApp secrets or destination number missing."

    clean_num = whatsapp_number.strip()
    to_wa = clean_num if clean_num.startswith("whatsapp:") else f"whatsapp:{clean_num}"
    body = (
        f"SiteRadar Alert: {count} new residential building leads in {postcodes_label}. "
        f"Open dashboard to download & print homeowner letters: {app_url}"
    )

    try:
        resp = requests.post(
            f"https://api.twilio.com/2010-04-01/Accounts/{sid}/Messages.json",
            auth=(sid, token),
            data={"From": from_wa, "To": to_wa, "Body": body},
            timeout=15,
        )
        if resp.status_code in (200, 201):
            return True, f"WhatsApp alert sent to {clean_num}"
        return False, f"Twilio error ({resp.status_code}): {resp.text}"
    except Exception as exc:
        return False, f"WhatsApp error: {exc}"


# ==============================================================================
# 3. ARCHITECT & PLANNING AGENT CONTACT ENRICHMENT
# ==============================================================================
def build_enriched_architect_table(leads_df: pd.DataFrame) -> pd.DataFrame:
    """
    Aggregates architects/agents from leads_df and merges stored emails, phones,
    websites, plus instant LinkedIn & Companies House search links.
    """
    init_upgrades_db()
    agent_col = next((c for c in ["Architect / Agent", "Agent", "Architect", "agent_name"] if c in leads_df.columns), None)
    if not agent_col:
        return pd.DataFrame()

    val_col = next((c for c in ["Est. Guide Value (£)", "Est. Value (£)"] if c in leads_df.columns), None)

    grouped = (
        leads_df[leads_df[agent_col].notna() & (leads_df[agent_col].astype(str).str.strip() != "")]
        .groupby(agent_col, as_index=False)
        .agg(
            Active_Apps=(agent_col, "count"),
            Pipeline_GBP=(val_col, "sum") if val_col else (agent_col, "count"),
        )
        .sort_values(by="Active_Apps", ascending=False)
    )
    grouped.rename(columns={agent_col: "Architect / Agent"}, inplace=True)

    dir_df = _read_sql_df("SELECT * FROM architect_directory")
    if dir_df.empty:
        dir_df = pd.DataFrame(columns=["agent_name", "firm_name", "email", "phone", "website", "linkedin_url", "updated_at"])

    merged = grouped.merge(dir_df, left_on="Architect / Agent", right_on="agent_name", how="left")

    def make_linkedin(row):
        if pd.notna(row.get("linkedin_url")) and str(row["linkedin_url"]).strip():
            return row["linkedin_url"]
        q = quote_plus(f"{row['Architect / Agent']} architect UK")
        return f"https://www.linkedin.com/search/results/all/?keywords={q}"

    def make_email_guess(row):
        if pd.notna(row.get("email")) and str(row["email"]).strip():
            return row["email"]
        return "Add / Verify"

    merged["Direct Email"] = merged.apply(make_email_guess, axis=1)
    merged["Direct Phone"] = merged["phone"].fillna("Add / Verify")
    merged["LinkedIn Profile"] = merged.apply(make_linkedin, axis=1)

    return merged[["Architect / Agent", "Active_Apps", "Pipeline_GBP", "Direct Email", "Direct Phone", "LinkedIn Profile"]]


def upsert_architect_contact(agent_name: str, email: str, phone: str, website: str = "", linkedin_url: str = ""):
    init_upgrades_db()
    conn = _get_db_connection()
    try:
        conn.execute(
            """
            INSERT INTO architect_directory (agent_name, email, phone, website, linkedin_url, updated_at)
            VALUES (?, ?, ?, ?, ?, ?)
            ON CONFLICT(agent_name) DO UPDATE SET
                email=excluded.email,
                phone=excluded.phone,
                website=excluded.website,
                linkedin_url=excluded.linkedin_url,
                updated_at=excluded.updated_at
            """,
            (agent_name.strip(), email.strip(), phone.strip(), website.strip(), linkedin_url.strip(), datetime.utcnow().isoformat()),
        )
        conn.commit()
    finally:
        conn.close()


# ==============================================================================
# 4. AUTOMATED DIRECT-MAIL FULFILLMENT (Stannp / Lob Print-and-Post API)
# ==============================================================================
def calculate_mail_bundle_price(letter_count: int) -> float:
    """High-margin tiered pricing (e.g. 20 letters for £25 -> £1.25/letter; ~£0.65 cost)."""
    if letter_count <= 0:
        return 0.0
    if letter_count == 20:
        return 25.00
    return round(letter_count * 1.25, 2)


def dispatch_stannp_letters(
    user_email: str,
    selected_leads: pd.DataFrame,
    builder_company: str,
    builder_phone: str,
    builder_email: str,
    dry_run: bool = False,
) -> tuple[bool, str]:
    """
    Sends physical A4 letters via Stannp UK Direct Mail API.
    Configure STANNP_API_KEY in Streamlit Secrets.
    """
    init_upgrades_db()
    api_key = st.secrets.get("STANNP_API_KEY", os.getenv("STANNP_API_KEY", ""))
    letter_count = len(selected_leads)
    price_gbp = calculate_mail_bundle_price(letter_count)
    refs = ",".join(selected_leads["Reference"].astype(str).tolist()) if "Reference" in selected_leads.columns else "BATCH"

    if dry_run or not api_key:
        batch_id = f"PREVIEW-{datetime.utcnow().strftime('%Y%m%d%H%M%S')}"
        conn = _get_db_connection()
        try:
            conn.execute(
                """
                INSERT INTO direct_mail_orders (user_email, lead_refs, letter_count, price_gbp, provider, provider_batch_id, status, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (user_email, refs, letter_count, price_gbp, "stannp", batch_id, "Queued (Connect STANNP_API_KEY for Live Post)", datetime.utcnow().isoformat()),
            )
            conn.commit()
        finally:
            conn.close()
        return True, f"Order logged ({letter_count} letters — £{price_gbp:.2f}). Add STANNP_API_KEY to dispatch physical mail automatically."

    sent_ok = 0
    for _, lead in selected_leads.iterrows():
        addr = str(lead.get("Site Address", ""))
        postcode = str(lead.get("Postcode", ""))
        proposal = str(lead.get("Description", lead.get("Trade Categories", "your planned building project")))

        letter_html = f"""
        <div style="font-family: Arial, sans-serif; font-size: 11pt; line-height: 1.5; padding: 40px;">
            <p><strong>{builder_company}</strong><br>Tel: {builder_phone} | Email: {builder_email}</p>
            <p>{datetime.now().strftime('%d %B %Y')}</p>
            <p>The Homeowner,<br>{addr}</p>
            <p><strong>Re: Your Planned Works at {addr}</strong></p>
            <p>Dear Homeowner,</p>
            <p>We noticed your recent planning submission for {proposal} and wanted to introduce ourselves as a trusted local building contractor working regularly in your area.</p>
            <p>We provide fixed, transparent itemised quotes, full project management, and references from recent local homeowners. If you are currently gathering quotes or planning your build schedule, we would be glad to pop round for a no-obligation site visit.</p>
            <p>Kind regards,<br><strong>{builder_company}</strong><br>{builder_phone}</p>
        </div>
        """

        resp = requests.post(
            "https://dash.stannp.com/api/v1/letters/create",
            auth=(api_key, ""),
            data={
                "recipient[firstname]": "The",
                "recipient[lastname]": "Homeowner",
                "recipient[address1]": addr,
                "recipient[postcode]": postcode,
                "recipient[country]": "GB",
                "template": letter_html,
                "duplex": "false",
            },
            timeout=20,
        )
        if resp.status_code in (200, 201):
            sent_ok += 1

    conn = _get_db_connection()
    try:
        conn.execute(
            """
            INSERT INTO direct_mail_orders (user_email, lead_refs, letter_count, price_gbp, provider, provider_batch_id, status, created_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (user_email, refs, sent_ok, price_gbp, "stannp", f"LIVE-{datetime.utcnow().strftime('%Y%m%d%H%M')}", f"Dispatched ({sent_ok}/{letter_count})", datetime.utcnow().isoformat()),
        )
        conn.commit()
    finally:
        conn.close()
    return True, f"Dispatched {sent_ok}/{letter_count} physical letters via Royal Mail (£{price_gbp:.2f})."


# ==============================================================================
# 5. BUILT-IN LEAD CRM & FOLLOW-UP TRACKER
# ==============================================================================
CRM_STAGES = ["New", "Letter Sent", "Quoted", "Won", "Archived"]


def upsert_crm_lead(
    user_email: str,
    lead_ref: str,
    site_address: str,
    council: str,
    est_value: float,
    status: str,
    notes: str = "",
    follow_up_date: str = "",
):
    init_upgrades_db()
    conn = _get_db_connection()
    try:
        conn.execute(
            """
            INSERT INTO lead_crm (user_email, lead_ref, site_address, council, est_value, status, notes, follow_up_date, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(user_email, lead_ref) DO UPDATE SET
                status=excluded.status,
                notes=excluded.notes,
                follow_up_date=excluded.follow_up_date,
                updated_at=excluded.updated_at
            """,
            (
                user_email.lower().strip(),
                lead_ref.strip(),
                site_address,
                council,
                float(est_value or 0),
                status,
                notes,
                follow_up_date,
                datetime.utcnow().isoformat(),
            ),
        )
        conn.commit()
    finally:
        conn.close()


def get_user_crm_df(user_email: str) -> pd.DataFrame:
    init_upgrades_db()
    return _read_sql_df(
        'SELECT lead_ref AS "Reference", site_address AS "Address", council AS "Council", est_value AS "Est. Value (£)", status AS "Stage", follow_up_date AS "Follow-Up", notes AS "Notes", updated_at AS "Updated" FROM lead_crm WHERE user_email = ? ORDER BY updated_at DESC',
        (user_email.lower().strip(),),
    )


# ==============================================================================
# UNIFIED NON-INTRUSIVE UI PANEL (Drops cleanly below your existing tabs)
# ==============================================================================
def render_upgrades_panel(leads_df: pd.DataFrame, user_email: str = "member@siteradar.co.uk", noise_removed: int = 0):
    init_upgrades_db()
    st.markdown("---")
    st.subheader("Pro Growth & Pipeline Suite")

    if noise_removed > 0:
        st.caption(f"Data Accuracy Filter Active: Automatically removed {noise_removed} non-building applications (signage, tree works, condition discharges).")

    tab_crm, tab_mail, tab_arch, tab_alerts = st.tabs([
        "📋 Lead CRM & Follow-Ups",
        "✉️ 1-Click Direct Mail (Print & Post)",
        "🏛️ Enriched Architect Contacts",
        "🔔 Email & WhatsApp Alerts",
    ])

    # --- TAB 1: BUILT-IN LEAD CRM & FOLLOW-UP TRACKER ---
    with tab_crm:
        crm_df = get_user_crm_df(user_email)
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Tracked Leads", len(crm_df))
        c2.metric("Letters Sent", int((crm_df["Stage"] == "Letter Sent").sum()) if not crm_df.empty else 0)
        c3.metric("Quoted", int((crm_df["Stage"] == "Quoted").sum()) if not crm_df.empty else 0)
        won_val = crm_df.loc[crm_df["Stage"] == "Won", "Est. Value (£)"].sum() if not crm_df.empty else 0
        c4.metric("Won Pipeline (£)", f"£{won_val:,.0f}")

        if not leads_df.empty and "Reference" in leads_df.columns:
            with st.form("crm_quick_update"):
                col_a, col_b, col_c = st.columns([2, 1, 1])
                lead_options = [
                    f"{r['Reference']} — {r.get('Site Address', '')}"
                    for _, r in leads_df.head(100).iterrows()
                ]
                chosen = col_a.selectbox("Select Live Lead to Track", lead_options)
                new_stage = col_b.selectbox("Pipeline Stage", CRM_STAGES, index=1)
                follow_up = col_c.date_input("Follow-Up Date")
                notes = st.text_input("Site / Quote Notes", placeholder="e.g., Dropped letter through door, homeowner wants rear extension quote next week")
                if st.form_submit_button("Save to Pipeline"):
                    chosen_ref = chosen.split(" — ")[0].strip()
                    matched_row = leads_df[leads_df["Reference"].astype(str) == chosen_ref].iloc[0]
                    est_val = matched_row.get("Est. Value (£)", matched_row.get("Est. Guide Value (£)", 0))
                    upsert_crm_lead(
                        user_email=user_email,
                        lead_ref=chosen_ref,
                        site_address=str(matched_row.get("Site Address", "")),
                        council=str(matched_row.get("Council", "")),
                        est_value=float(est_val or 0),
                        status=new_stage,
                        notes=notes,
                        follow_up_date=str(follow_up),
                    )
                    st.success(f"Updated {chosen_ref} → {new_stage}")
                    st.rerun()

        if not crm_df.empty:
            stage_filter = st.multiselect("Filter Pipeline Stages", CRM_STAGES, default=["Letter Sent", "Quoted", "Won"])
            filtered_crm = crm_df[crm_df["Stage"].isin(stage_filter)] if stage_filter else crm_df
            st.dataframe(filtered_crm, use_container_width=True, hide_index=True)
        else:
            st.info("No leads in your tracker yet — pick any lead above to mark it as Letter Sent, Quoted, Won, or Archived.")

    # --- TAB 2: AUTOMATED DIRECT-MAIL FULFILLMENT ---
    with tab_mail:
        st.markdown("**Skip printing, stuffing envelopes, and buying stamps.** Select up to 20 filtered leads below and dispatch physical A4 homeowner letters via Royal Mail in one click.")
        if not leads_df.empty and "Reference" in leads_df.columns:
            col1, col2, col3 = st.columns(3)
            b_company = col1.text_input("Your Building Company Name", placeholder="Cambridge Extensions Ltd")
            b_phone = col2.text_input("Your Contact Number", placeholder="07700 900123")
            b_email = col3.text_input("Your Reply Email", value=user_email)

            preview_batch = leads_df.head(20)
            max_pick = min(20, len(leads_df))
            batch_size = st.slider("Number of Homeowner Letters to Post", min_value=1, max_value=max_pick, value=max_pick)
            bundle_price = calculate_mail_bundle_price(batch_size)

            st.caption(f"Bundle Total: **£{bundle_price:.2f}** (includes printing, C5 window envelope, and Royal Mail postage — e.g. 20 letters for £25.00).")
            if st.button(f"Send {batch_size} Physical Letters for £{bundle_price:.2f}", type="primary"):
                if not b_company.strip():
                    st.warning("Enter your building company name first so it prints on the letterhead.")
                else:
                    ok, msg = dispatch_stannp_letters(
                        user_email=user_email,
                        selected_leads=preview_batch.head(batch_size),
                        builder_company=b_company,
                        builder_phone=b_phone,
                        builder_email=b_email,
                    )
                    if ok:
                        for _, row in preview_batch.head(batch_size).iterrows():
                            row_val = row.get("Est. Value (£)", row.get("Est. Guide Value (£)", 0))
                            upsert_crm_lead(
                                user_email=user_email,
                                lead_ref=str(row.get("Reference", "")),
                                site_address=str(row.get("Site Address", "")),
                                council=str(row.get("Council", "")),
                                est_value=float(row_val or 0),
                                status="Letter Sent",
                                notes=f"Dispatched via SiteRadar Print & Post (£{bundle_price:.2f} batch)",
                            )
                        st.success(msg)

    # --- TAB 3: ARCHITECT & PLANNING AGENT CONTACT ENRICHMENT ---
    with tab_arch:
        st.markdown("**Build repeat tender relationships with local architects.** Enrich practices with direct emails, phone numbers, and one-click LinkedIn lookup.")
        enriched_df = build_enriched_architect_table(leads_df)
        if not enriched_df.empty:
            st.dataframe(
                enriched_df,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "LinkedIn Profile": st.column_config.LinkColumn("LinkedIn", display_text="Open LinkedIn"),
                    "Pipeline_GBP": st.column_config.NumberColumn("Pipeline (£)", format="£%d"),
                },
            )
            with st.expander("Update / Enrich Architect Contact Details"):
                with st.form("enrich_arch_form"):
                    sel_agent = st.selectbox("Architect / Planning Agent", enriched_df["Architect / Agent"].tolist())
                    e_col1, e_col2 = st.columns(2)
                    a_email = e_col1.text_input("Direct Email")
                    a_phone = e_col2.text_input("Direct Phone")
                    a_li = st.text_input("LinkedIn URL (optional)")
                    if st.form_submit_button("Save Contact"):
                        upsert_architect_contact(sel_agent, a_email, a_phone, linkedin_url=a_li)
                        st.success(f"Saved contact details for {sel_agent}")
                        st.rerun()
        else:
            st.info("No architect/agent column found in current filter view.")

    # --- TAB 4: INSTANT EMAIL & WHATSAPP ALERTS ---
    with tab_alerts:
        prefs = get_alert_preferences(user_email)
        with st.form("alert_prefs_form"):
            a1, a2 = st.columns(2)
            postcodes_in = a1.text_input("Target Postcodes", value=prefs["postcodes"], placeholder="CB1, CB2, CB3, CB4, PE1")
            trades_in = a2.text_input("Target Trades", value=prefs["trades"])
            b1, b2, b3 = st.columns(3)
            freq_in = b1.selectbox("Digest Frequency", ["Instant (New Approvals)", "Daily", "Weekly"], index=1)
            wa_in = b2.text_input("WhatsApp Number (+44...)", value=prefs["whatsapp_number"], placeholder="+447700900123")
            email_on = b3.checkbox("Email Alerts", value=prefs["email_enabled"])
            wa_on = b3.checkbox("WhatsApp Alerts", value=prefs["whatsapp_enabled"])

            if st.form_submit_button("Save Alert Settings"):
                save_alert_preferences(user_email, wa_in, postcodes_in, trades_in, freq_in, email_on, wa_on)
                st.success("Alert preferences saved.")

        if st.button("Send Test Digest Now"):
            messages = []
            if prefs["email_enabled"]:
                ok_e, msg_e = send_approval_digest_email(user_email, leads_df, prefs["postcodes"] or "Your Territory")
                messages.append(msg_e)
            if prefs["whatsapp_enabled"] and prefs["whatsapp_number"]:
                ok_w, msg_w = send_whatsapp_digest(prefs["whatsapp_number"], len(leads_df), prefs["postcodes"] or "Your Territory")
                messages.append(msg_w)
            if not messages:
                ok_e, msg_e = send_approval_digest_email(user_email, leads_df, prefs["postcodes"] or "Your Territory")
                messages.append(msg_e)
            st.info(" | ".join(messages))
