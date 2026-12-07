import html
import json
import os
import re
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
    import stripe
    HAS_STRIPE = True
except ImportError:
    stripe = None
    HAS_STRIPE = False

try:
    import psycopg2
    HAS_PSYCOPG2 = True
except ImportError:
    HAS_PSYCOPG2 = False

DB_PATH = os.getenv("SITERADAR_DB_PATH", "siteradar_pro.db")
UK_POSTCODE_RE = re.compile(r"\b([A-Z]{1,2}\d[A-Z\d]?\s*\d[A-Z]{2})\b", re.IGNORECASE)


def _get_secret(key: str, default: str = "") -> str:
    try:
        val = st.secrets.get(key)
        if val is not None and str(val).strip():
            return str(val).strip()
    except Exception:
        pass
    try:
        if key in st.secrets and st.secrets[key] is not None:
            return str(st.secrets[key]).strip()
    except Exception:
        pass
    return os.getenv(key, default).strip()


def _get_stripe_key() -> str:
    return _get_secret("STRIPE_SECRET_KEY", "") or _get_secret("STRIPE_API_KEY", "")


def _get_database_url() -> str:
    return _get_secret("DATABASE_URL", "")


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

    def rollback(self):
        self._conn.rollback()

    def close(self):
        self._conn.close()


def _get_db_connection() -> _DbConnection:
    if _uses_postgres():
        url = _get_database_url()
        if "sslmode=" not in url:
            raw_conn = psycopg2.connect(url, sslmode="require")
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

        cur.execute("""
            CREATE TABLE IF NOT EXISTS direct_mail_orders (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                user_email TEXT NOT NULL,
                builder_company TEXT DEFAULT '',
                builder_phone TEXT DEFAULT '',
                builder_email TEXT DEFAULT '',
                leads_json TEXT DEFAULT '[]',
                lead_refs TEXT NOT NULL,
                letter_count INTEGER NOT NULL,
                price_gbp REAL NOT NULL,
                provider TEXT DEFAULT 'stannp',
                provider_batch_id TEXT DEFAULT '',
                stripe_session_id TEXT DEFAULT '',
                status TEXT DEFAULT 'Awaiting Payment',
                created_at TEXT
            )
        """)

        extra_cols = [
            "ALTER TABLE direct_mail_orders ADD COLUMN builder_company TEXT DEFAULT ''",
            "ALTER TABLE direct_mail_orders ADD COLUMN builder_phone TEXT DEFAULT ''",
            "ALTER TABLE direct_mail_orders ADD COLUMN builder_email TEXT DEFAULT ''",
            "ALTER TABLE direct_mail_orders ADD COLUMN leads_json TEXT DEFAULT '[]'",
            "ALTER TABLE direct_mail_orders ADD COLUMN stripe_session_id TEXT DEFAULT ''",
        ]
        for stmt in extra_cols:
            try:
                cur.execute(stmt)
                conn.commit()
            except Exception:
                try:
                    conn.rollback()
                except Exception:
                    pass

        conn.commit()
    finally:
        conn.close()


# ==============================================================================
# 1. CLEAN DATA ACCURACY FIRST (Non-Building / Noise Filter)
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
    smtp_host = _get_secret("SMTP_HOST", "")
    smtp_port = int(_get_secret("SMTP_PORT", "587") or "587")
    smtp_user = _get_secret("SMTP_USER", "")
    smtp_pass = _get_secret("SMTP_PASS", "")
    app_url = _get_secret("APP_URL", "https://siteradar-uk.streamlit.app/")

    if not (smtp_host and smtp_user and smtp_pass):
        return False, "SMTP credentials not configured in Streamlit Secrets yet."

    count = len(leads_df)
    subject = f"{count} new building leads in {postcodes_label} — click to print letters"

    rows_html = ""
    for _, r in leads_df.head(8).iterrows():
        ref = html.escape(str(r.get("Reference", "N/A")))
        addr = html.escape(str(r.get("Site Address", "Address on file")))
        val = r.get("Est. Value (£)", r.get("Est. Guide Value (£)", 0))
        stage = html.escape(str(r.get("Stage", "Submitted")))
        rows_html += f"<li><strong>{addr}</strong> ({ref}) — {stage} | Est. £{val:,}</li>"

    safe_url = html.escape(app_url)
    html_body = f"""
    <div style="font-family: Arial, sans-serif; max-width: 600px; color: #111;">
      <h2 style="margin-bottom: 4px;">SiteRadar Local Lead Alert</h2>
      <p style="color: #444;"><strong>{count} verified physical build leads</strong> matched your {html.escape(postcodes_label)} filter:</p>
      <ul style="line-height: 1.6;">{rows_html}</ul>
      <p style="margin-top: 20px;">
        <a href="{safe_url}" style="background: #0f172a; color: #fff; padding: 12px 20px; text-decoration: none; border-radius: 6px; font-weight: bold;">
          Open SiteRadar & Print Homeowner Letters →
        </a>
      </p>
    </div>
    """

    msg = MIMEMultipart("alternative")
    msg["Subject"] = subject
    msg["From"] = smtp_user
    msg["To"] = to_email
    msg.attach(MIMEText(html_body, "html"))

    try:
        with smtplib.SMTP(smtp_host, smtp_port, timeout=15) as server:
            server.starttls()
            server.login(smtp_user, smtp_pass)
            server.sendmail(smtp_user, [to_email], msg.as_string())
        return True, f"Digest sent to {to_email}"
    except Exception as exc:
        return False, f"Email error: {exc}"


def send_whatsapp_digest(whatsapp_number: str, count: int, postcodes_label: str) -> tuple[bool, str]:
    sid = _get_secret("TWILIO_ACCOUNT_SID", "")
    token = _get_secret("TWILIO_AUTH_TOKEN", "")
    from_wa = _get_secret("TWILIO_WHATSAPP_FROM", "whatsapp:+14155238886")
    app_url = _get_secret("APP_URL", "https://siteradar-uk.streamlit.app/")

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
# 4. DIRECT-MAIL FULFILLMENT WITH STRIPE CHECKOUT + STANNP API
# ==============================================================================
def calculate_mail_bundle_price(letter_count: int) -> float:
    """£1.25 per physical letter (e.g., 20 letters = £25.00)."""
    if letter_count <= 0:
        return 0.0
    if letter_count == 20:
        return 25.00
    return round(letter_count * 1.25, 2)


def _extract_uk_postcode(address: str, explicit_postcode: str = "") -> str:
    pc = str(explicit_postcode or "").strip().upper()
    if pc:
        return pc
    m = UK_POSTCODE_RE.search(str(address or ""))
    return m.group(1).upper() if m else ""


def _split_address_lines(address: str, postcode: str) -> tuple[str, str]:
    cleaned = str(address or "").strip()
    if postcode:
        cleaned = re.sub(re.escape(postcode), "", cleaned, flags=re.IGNORECASE).strip(" ,")
    parts = [p.strip() for p in cleaned.split(",") if p.strip()]
    if not parts:
        return cleaned, ""
    if len(parts) == 1:
        return parts[0], ""
    return parts[0], ", ".join(parts[1:])


def _build_letter_html(
    builder_company: str,
    builder_phone: str,
    builder_email: str,
    addr_raw: str,
    postcode: str,
    proposal_raw: str,
    date_str: str | None = None,
) -> str:
    safe_company = html.escape(builder_company.strip() or "Local Building Specialist")
    safe_phone = html.escape(builder_phone.strip())
    safe_email = html.escape(builder_email.strip())
    safe_addr = html.escape(addr_raw.strip())
    safe_postcode = html.escape(postcode.strip().upper())
    safe_proposal = html.escape(proposal_raw.strip() or "your planned building project")
    today_str = date_str or datetime.now().strftime("%d %B %Y")

    contact_line = " | ".join(
        [part for part in [f"Tel: {safe_phone}" if safe_phone else "", f"Email: {safe_email}" if safe_email else ""] if part]
    )

    return f"""
    <div style="font-family: Arial, sans-serif; font-size: 11pt; line-height: 1.5; padding: 36px; color: #111;">
        <p><strong>{safe_company}</strong>{("<br>" + contact_line) if contact_line else ""}</p>
        <p>{today_str}</p>
        <p>The Homeowner,<br>{safe_addr}<br>{safe_postcode}</p>
        <p><strong>Re: Your Planned Works at {safe_addr}</strong></p>
        <p>Dear Homeowner,</p>
        <p>We noticed your recent planning submission for {safe_proposal} and wanted to introduce ourselves as a local building specialist working in your area.</p>
        <p>We provide clear, itemised quotations, dependable scheduling, and references from local homeowners. If you are gathering quotes or planning your build timeline, we would be happy to arrange a no-obligation site visit.</p>
        <p>Kind regards,<br><strong>{safe_company}</strong>{("<br>" + safe_phone) if safe_phone else ""}</p>
    </div>
    """


def _build_stannp_payload(
    addr1: str,
    addr2: str,
    postcode: str,
    letter_html: str,
    test_mode: bool = False,
) -> dict:
    template_id = _get_secret("STANNP_TEMPLATE_ID", "")
    payload = {
        "recipient[firstname]": "The",
        "recipient[lastname]": "Homeowner",
        "recipient[address1]": addr1,
        "recipient[postcode]": postcode,
        "recipient[country]": "GB",
        "duplex": "false",
    }
    if addr2:
        payload["recipient[address2]"] = addr2
    if template_id.isdigit():
        payload["template"] = template_id
    else:
        payload["pages"] = letter_html
    if test_mode:
        payload["test"] = "true"
    return payload


def _serialize_leads_batch(selected_leads: pd.DataFrame) -> list[dict]:
    records = []
    for _, row in selected_leads.iterrows():
        addr = str(row.get("Site Address", "") or "").strip()
        pc = _extract_uk_postcode(addr, str(row.get("Postcode", "") or ""))
        records.append({
            "Reference": str(row.get("Reference", "") or "").strip(),
            "Site Address": addr,
            "Postcode": pc,
            "Council": str(row.get("Council", "") or "").strip(),
            "Description": str(row.get("Description", "") or "").strip(),
            "Trade Categories": str(row.get("Trade Categories", "") or "").strip(),
            "Est. Value (£)": float(row.get("Est. Value (£)", row.get("Est. Guide Value (£)", 0)) or 0),
        })
    return records


def create_mail_order_and_checkout(
    user_email: str,
    selected_leads: pd.DataFrame,
    builder_company: str,
    builder_phone: str,
    builder_email: str,
) -> tuple[bool, str, str | None]:
    """
    Creates an order in direct_mail_orders and returns a Stripe Checkout URL
    so payment is collected before letters are sent via Stannp.
    """
    init_upgrades_db()
    stripe_key = _get_stripe_key()
    app_url = _get_secret("APP_URL", "https://siteradar-uk.streamlit.app/").rstrip("/")

    batch_records = _serialize_leads_batch(selected_leads)
    letter_count = len(batch_records)
    if letter_count == 0:
        return False, "No leads selected to post.", None

    price_gbp = calculate_mail_bundle_price(letter_count)
    amount_pence = int(round(price_gbp * 100))
    refs = ",".join([r["Reference"] for r in batch_records if r["Reference"]]) or "BATCH"
    now_iso = datetime.utcnow().isoformat()

    conn = _get_db_connection()
    try:
        cur = conn.cursor()
        if _uses_postgres():
            cur.execute(
                """
                INSERT INTO direct_mail_orders
                    (user_email, builder_company, builder_phone, builder_email, leads_json, lead_refs, letter_count, price_gbp, provider, status, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, 'stannp', 'Awaiting Payment', ?)
                RETURNING id
                """,
                (
                    user_email.lower().strip(),
                    builder_company.strip(),
                    builder_phone.strip(),
                    builder_email.strip(),
                    json.dumps(batch_records),
                    refs,
                    letter_count,
                    price_gbp,
                    now_iso,
                ),
            )
            order_id = cur.fetchone()[0]
        else:
            cur.execute(
                """
                INSERT INTO direct_mail_orders
                    (user_email, builder_company, builder_phone, builder_email, leads_json, lead_refs, letter_count, price_gbp, provider, status, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, 'stannp', 'Awaiting Payment', ?)
                """,
                (
                    user_email.lower().strip(),
                    builder_company.strip(),
                    builder_phone.strip(),
                    builder_email.strip(),
                    json.dumps(batch_records),
                    refs,
                    letter_count,
                    price_gbp,
                    now_iso,
                ),
            )
            order_id = cur.execute("SELECT last_insert_rowid()").fetchone()[0]
        conn.commit()
    finally:
        conn.close()

    if not HAS_STRIPE or not stripe_key:
        return (
            False,
            "STRIPE_SECRET_KEY / STRIPE_API_KEY is not configured yet. Add it to Streamlit Secrets so customers can pay before dispatch.",
            None,
        )

    stripe.api_key = stripe_key
    sep = "&" if "?" in app_url else "?"
    success_url = f"{app_url}{sep}mail_order_id={order_id}&mail_session_id={{CHECKOUT_SESSION_ID}}"
    cancel_url = f"{app_url}{sep}mail_cancelled=1"

    try:
        session = stripe.checkout.Session.create(
            mode="payment",
            customer_email=builder_email.strip() or user_email.strip(),
            line_items=[
                {
                    "price_data": {
                        "currency": "gbp",
                        "product_data": {
                            "name": f"SiteRadar Royal Mail Letter Bundle ({letter_count} Letters)",
                            "description": f"Printed A4 homeowner letters & Royal Mail postage for {builder_company.strip()}",
                            "tax_code": "txcd_10000000",
                        },
                        "unit_amount": amount_pence,
                    },
                    "quantity": 1,
                }
            ],
            metadata={
                "mail_order_id": str(order_id),
                "user_email": user_email.lower().strip(),
                "letter_count": str(letter_count),
            },
            success_url=success_url,
            cancel_url=cancel_url,
        )
    except Exception as exc:
        return False, f"Stripe Checkout error: {exc}", None

    conn = _get_db_connection()
    try:
        conn.execute(
            "UPDATE direct_mail_orders SET stripe_session_id = ? WHERE id = ?",
            (session.id, order_id),
        )
        conn.commit()
    finally:
        conn.close()

    return True, "Checkout ready — click below to complete payment and dispatch letters.", session.url


def dispatch_stannp_letters_for_records(
    user_email: str,
    records: list[dict],
    builder_company: str,
    builder_phone: str,
    builder_email: str,
    order_id: int | None = None,
) -> tuple[bool, str]:
    """Dispatches physical letters via Stannp UK API for verified paid orders."""
    init_upgrades_db()
    api_key = _get_secret("STANNP_API_KEY", "")
    letter_count = len(records)
    price_gbp = calculate_mail_bundle_price(letter_count)
    refs = ",".join([r.get("Reference", "") for r in records if r.get("Reference")]) or "BATCH"

    if not api_key:
        msg = (
            f"Payment received for {letter_count} letters (£{price_gbp:.2f}), "
            "but STANNP_API_KEY is not set yet—order is marked Paid & Ready to Post."
        )
        if order_id is not None:
            conn = _get_db_connection()
            try:
                conn.execute(
                    "UPDATE direct_mail_orders SET status = ? WHERE id = ?",
                    ("Paid — Awaiting STANNP_API_KEY", order_id),
                )
                conn.commit()
            finally:
                conn.close()
        return False, msg

    sent_ok = 0
    errors = []
    today_str = datetime.now().strftime("%d %B %Y")

    for rec in records:
        addr_raw = str(rec.get("Site Address", "") or "").strip()
        postcode = _extract_uk_postcode(addr_raw, str(rec.get("Postcode", "") or ""))
        if not addr_raw or not postcode:
            errors.append(f"{rec.get('Reference', 'Lead')}: missing street address or UK postcode")
            continue

        addr1, addr2 = _split_address_lines(addr_raw, postcode)
        proposal_raw = str(rec.get("Description") or rec.get("Trade Categories") or "your planned building project").strip()

        letter_html = _build_letter_html(
            builder_company=builder_company,
            builder_phone=builder_phone,
            builder_email=builder_email,
            addr_raw=addr_raw,
            postcode=postcode,
            proposal_raw=proposal_raw,
            date_str=today_str,
        )

        payload = _build_stannp_payload(
            addr1=addr1,
            addr2=addr2,
            postcode=postcode,
            letter_html=letter_html,
            test_mode=False,
        )

        try:
            resp = requests.post(
                "https://api-eu1.stannp.com/v1/letters/create",
                auth=(api_key, ""),
                data=payload,
                timeout=20,
            )
            if resp.status_code in (200, 201):
                sent_ok += 1
                upsert_crm_lead(
                    user_email=user_email,
                    lead_ref=str(rec.get("Reference", "") or f"LEAD-{sent_ok}"),
                    site_address=addr_raw,
                    council=str(rec.get("Council", "") or ""),
                    est_value=float(rec.get("Est. Value (£)", 0) or 0),
                    status="Letter Sent",
                    notes=f"Royal Mail letter dispatched via SiteRadar (£{price_gbp:.2f} bundle)",
                )
            else:
                errors.append(f"{rec.get('Reference', addr_raw)}: HTTP {resp.status_code} ({resp.text[:120]})")
        except Exception as exc:
            errors.append(f"{rec.get('Reference', addr_raw)}: {exc}")

    status_label = f"Dispatched ({sent_ok}/{letter_count})" if sent_ok > 0 else "Paid — Dispatch Failed"
    batch_id = f"STANNP-{datetime.utcnow().strftime('%Y%m%d%H%M%S')}"

    if order_id is not None:
        conn = _get_db_connection()
        try:
            conn.execute(
                "UPDATE direct_mail_orders SET provider_batch_id = ?, status = ? WHERE id = ?",
                (batch_id, status_label, order_id),
            )
            conn.commit()
        finally:
            conn.close()
    else:
        conn = _get_db_connection()
        try:
            conn.execute(
                """
                INSERT INTO direct_mail_orders
                    (user_email, builder_company, builder_phone, builder_email, leads_json, lead_refs, letter_count, price_gbp, provider, provider_batch_id, status, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, 'stannp', ?, ?, ?)
                """,
                (
                    user_email.lower().strip(),
                    builder_company.strip(),
                    builder_phone.strip(),
                    builder_email.strip(),
                    json.dumps(records),
                    refs,
                    letter_count,
                    price_gbp,
                    batch_id,
                    status_label,
                    datetime.utcnow().isoformat(),
                ),
            )
            conn.commit()
        finally:
            conn.close()

    summary = f"Dispatched {sent_ok}/{letter_count} physical letters via Royal Mail (£{price_gbp:.2f})."
    if errors:
        summary += " Issues: " + "; ".join(errors[:3])
    return sent_ok > 0, summary


def handle_paid_mail_redirect():
    """Verifies Stripe Checkout session on redirect and dispatches paid letter orders once."""
    init_upgrades_db()
    qp = st.query_params
    order_id_raw = qp.get("mail_order_id")
    session_id = qp.get("mail_session_id")

    if qp.get("mail_cancelled"):
        st.info("Letter bundle checkout was cancelled — no charge was made.")

    if not order_id_raw or not session_id:
        return

    try:
        order_id = int(order_id_raw)
    except ValueError:
        return

    stripe_key = _get_stripe_key()
    if not HAS_STRIPE or not stripe_key:
        st.warning("Stripe key missing; could not verify mail order payment automatically.")
        return

    conn = _get_db_connection()
    try:
        row = conn.execute(
            """
            SELECT user_email, builder_company, builder_phone, builder_email, leads_json, status
            FROM direct_mail_orders WHERE id = ?
            """,
            (order_id,),
        ).fetchone()
    finally:
        conn.close()

    if not row:
        return

    user_email, b_company, b_phone, b_email, leads_json_str, current_status = row
    if str(current_status).startswith("Dispatched"):
        st.success(f"Order #{order_id} already processed: {current_status}")
        return

    stripe.api_key = stripe_key
    try:
        session = stripe.checkout.Session.retrieve(session_id)
    except Exception as exc:
        st.error(f"Could not verify Stripe payment session: {exc}")
        return

    if getattr(session, "payment_status", "") != "paid":
        st.warning("Stripe payment has not completed yet.")
        return

    conn = _get_db_connection()
    try:
        conn.execute(
            "UPDATE direct_mail_orders SET status = 'Paid', stripe_session_id = ? WHERE id = ?",
            (session_id, order_id),
        )
        conn.commit()
    finally:
        conn.close()

    try:
        records = json.loads(leads_json_str or "[]")
    except Exception:
        records = []

    ok, msg = dispatch_stannp_letters_for_records(
        user_email=user_email,
        records=records,
        builder_company=b_company or "",
        builder_phone=b_phone or "",
        builder_email=b_email or user_email,
        order_id=order_id,
    )
    if ok:
        st.success(msg)
    else:
        st.warning(msg)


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
# UNIFIED NON-INTRUSIVE UI PANEL
# ==============================================================================
def render_upgrades_panel(leads_df: pd.DataFrame, user_email: str = "member@siteradar.co.uk", noise_removed: int = 0):
    init_upgrades_db()
    handle_paid_mail_redirect()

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

    with tab_mail:
        st.markdown("**Skip printing, stuffing envelopes, and buying stamps.** Tick up to 20 specific sites below and dispatch physical A4 homeowner letters via Royal Mail after Stripe checkout.")
        if not leads_df.empty and "Reference" in leads_df.columns:
            col1, col2, col3 = st.columns(3)
            b_company = col1.text_input("Your Building Company Name", placeholder="Cambridge Extensions Ltd")
            b_phone = col2.text_input("Your Contact Number", placeholder="07700 900123")
            b_email = col3.text_input("Your Reply Email", value=user_email)

            search_q = st.text_input("Filter Sites by Postcode or Street", placeholder="e.g. CB1, High Street, Extension")
            filtered_mail_df = leads_df.copy()
            if search_q.strip():
                q_low = search_q.strip().lower()
                mask = filtered_mail_df.apply(
                    lambda r: q_low in " ".join([
                        str(r.get("Reference", "")),
                        str(r.get("Site Address", "")),
                        str(r.get("Postcode", "")),
                        str(r.get("Description", "")),
                        str(r.get("Trade Categories", "")),
                    ]).lower(),
                    axis=1,
                )
                filtered_mail_df = filtered_mail_df[mask]

            selectable_df = filtered_mail_df.head(50).copy().reset_index(drop=True)
            if selectable_df.empty:
                st.info("No matching sites for that filter.")
            else:
                val_col = "Est. Guide Value (£)" if "Est. Guide Value (£)" in selectable_df.columns else "Est. Value (£)"
                detected_pcs = [
                    _extract_uk_postcode(str(r.get("Site Address", "")), str(r.get("Postcode", "")))
                    for _, r in selectable_df.iterrows()
                ]
                picker_view = pd.DataFrame({
                    "Send": [False] * len(selectable_df),
                    "Reference": selectable_df["Reference"].astype(str),
                    "Site Address": selectable_df.get("Site Address", "").astype(str),
                    "Postcode": detected_pcs,
                    "Trade Categories": selectable_df.get("Trade Categories", "").astype(str),
                    "Est. Value (£)": selectable_df[val_col] if val_col in selectable_df.columns else 0,
                })

                st.caption("Tick the sites you want to post letters to (maximum 20 per batch):")
                edited_picker = st.data_editor(
                    picker_view,
                    use_container_width=True,
                    hide_index=True,
                    column_config={
                        "Send": st.column_config.CheckboxColumn("Send Letter", default=False),
                        "Est. Value (£)": st.column_config.NumberColumn(format="£%d"),
                    },
                    disabled=["Reference", "Site Address", "Postcode", "Trade Categories", "Est. Value (£)"],
                    key="direct_mail_site_picker",
                )

                chosen_indices = edited_picker.index[edited_picker["Send"] == True].tolist()
                selected_count = len(chosen_indices)

                if selected_count > 20:
                    st.error(f"You selected {selected_count} sites. Untick {selected_count - 20} site(s) — maximum 20 letters per batch.")
                elif selected_count > 0:
                    bundle_price = calculate_mail_bundle_price(selected_count)
                    chosen_leads_df = selectable_df.loc[chosen_indices]
                    missing_pc = [
                        str(r.get("Reference", "Lead"))
                        for _, r in chosen_leads_df.iterrows()
                        if not _extract_uk_postcode(str(r.get("Site Address", "")), str(r.get("Postcode", "")))
                    ]
                    if missing_pc:
                        st.warning(f"Warning: Missing UK postcode on {', '.join(missing_pc[:5])} — Stannp requires a valid postcode to post.")

                    with st.expander("Preview Homeowner Letter"):
                        sample_row = chosen_leads_df.iloc[0]
                        sample_addr = str(sample_row.get("Site Address", ""))
                        sample_pc = _extract_uk_postcode(sample_addr, str(sample_row.get("Postcode", "")))
                        sample_prop = str(sample_row.get("Description") or sample_row.get("Trade Categories") or "your planned building project")
                        st.markdown(
                            _build_letter_html(b_company, b_phone, b_email, sample_addr, sample_pc, sample_prop),
                            unsafe_allow_html=True,
                        )

                    st.caption(f"Selected: **{selected_count} site(s)** | Bundle Total: **£{bundle_price:.2f}** (£1.25/letter — printing, C5 envelope & Royal Mail postage).")
                    if st.button(f"Pay £{bundle_price:.2f} & Send {selected_count} Physical Letter(s)", type="primary"):
                        if not b_company.strip():
                            st.warning("Enter your building company name first so it prints on the letterhead.")
                        else:
                            ok, msg, checkout_url = create_mail_order_and_checkout(
                                user_email=user_email,
                                selected_leads=chosen_leads_df,
                                builder_company=b_company,
                                builder_phone=b_phone,
                                builder_email=b_email,
                            )
                            if ok and checkout_url:
                                st.success(msg)
                                st.link_button("Continue to Stripe Checkout →", checkout_url, type="primary")
                            else:
                                st.warning(msg)

                    # TEMPORARY DRY-RUN TEST BUTTON (Remove after verifying proof PDF)
                    if st.button("Run Free Stannp Demo Test (No Charge / No Post)"):
                        if not b_company.strip():
                            st.warning("Enter your building company name first.")
                        else:
                            api_key = _get_secret("STANNP_API_KEY", "")
                            if not api_key:
                                st.error("STANNP_API_KEY is missing in Streamlit Secrets.")
                            else:
                                test_rec = _serialize_leads_batch(chosen_leads_df.head(1))[0]
                                addr1, addr2 = _split_address_lines(test_rec["Site Address"], test_rec["Postcode"])
                                test_html = _build_letter_html(
                                    builder_company=b_company,
                                    builder_phone=b_phone,
                                    builder_email=b_email,
                                    addr_raw=test_rec["Site Address"],
                                    postcode=test_rec["Postcode"],
                                    proposal_raw=test_rec["Description"] or test_rec["Trade Categories"],
                                )
                                payload = _build_stannp_payload(
                                    addr1=addr1,
                                    addr2=addr2,
                                    postcode=test_rec["Postcode"],
                                    letter_html=test_html,
                                    test_mode=True,
                                )
                                resp = requests.post(
                                    "https://api-eu1.stannp.com/v1/letters/create",
                                    auth=(api_key, ""),
                                    data=payload,
                                    timeout=20,
                                )
                                if resp.status_code in (200, 201):
                                    body = resp.json()
                                    pdf_url = body.get("data", {}).get("pdf", "")
                                    st.success("Stannp API connected & verified! Zero charge, no physical mail posted.")
                                    if pdf_url:
                                        st.link_button("Open Sample Proof PDF →", pdf_url)
                                else:
                                    st.error(f"Stannp API error ({resp.status_code}): {resp.text}")
                else:
                    st.info("Tick at least 1 site in the table above to calculate your bundle price and checkout.")

        orders_df = _read_sql_df(
            """
            SELECT id AS "Order #", builder_company AS "Company", letter_count AS "Letters",
                   price_gbp AS "Total (£)", status AS "Status", created_at AS "Created"
            FROM direct_mail_orders
            WHERE user_email = ?
            ORDER BY id DESC
            LIMIT 10
            """,
            (user_email.lower().strip(),),
        )
        if not orders_df.empty:
            st.markdown("**Recent Letter Orders**")
            st.dataframe(orders_df, use_container_width=True, hide_index=True)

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
