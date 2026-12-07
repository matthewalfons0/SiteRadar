import html
import json
import os
import re
import sqlite3
from datetime import datetime, timedelta
from typing import Any, Dict, List, Optional, Tuple

import pandas as pd
import requests
import streamlit as st

# ==============================================================================
# CONFIGURATION & CONSTANTS
# ==============================================================================
PRICE_PER_LETTER_GBP = 1.25
STANNP_ENDPOINT = "https://api-eu.stannp.com/v1/letters/create"
CRM_STAGES = ["New", "Contacted", "Quote Sent", "Won", "Lost"]

NOISE_KEYWORDS = [
    "tree",
    "tpo",
    "preservation order",
    "felling",
    "crown reduction",
    "crown lift",
    "advertisement",
    "signage",
    "fascia sign",
    "discharge of condition",
    "non-material amendment",
    "non material amendment",
    "certificate of lawfulness",
    "lawful development",
    "prior approval",
    "telecom",
    "mast",
    "antenna",
    "hedge",
    "hedgerow",
]

_NOISE_RE = re.compile("|".join(re.escape(k) for k in NOISE_KEYWORDS), re.IGNORECASE)


def _get_secret(key: str, default: str = "") -> str:
    try:
        if key in st.secrets:
            val = st.secrets[key]
            if val is not None:
                return str(val).strip()
    except Exception:
        pass
    return str(os.environ.get(key, default) or "").strip()


# ==============================================================================
# DATABASE LAYER (SQLITE + OPTIONAL POSTGRES VIA DATABASE_URL)
# ==============================================================================
class _CompatCursor:
    def __init__(self, raw_cursor, is_postgres: bool):
        self._cur = raw_cursor
        self._is_pg = is_postgres

    def _adapt_sql(self, sql: str) -> str:
        if not self._is_pg:
            return sql
        adapted = sql.replace("?", "%s")
        adapted = adapted.replace("INTEGER PRIMARY KEY AUTOINCREMENT", "SERIAL PRIMARY KEY")
        adapted = adapted.replace("INSERT OR REPLACE INTO", "INSERT INTO")
        return adapted

    def execute(self, sql: str, params: Tuple[Any, ...] = ()):
        q = self._adapt_sql(sql)
        if self._is_pg and "INSERT INTO lead_crm" in q and "ON CONFLICT" not in q:
            q = q.rstrip().rstrip(";") + """
                ON CONFLICT (user_email, lead_ref) DO UPDATE SET
                    site_address = EXCLUDED.site_address,
                    council = EXCLUDED.council,
                    est_value = EXCLUDED.est_value,
                    status = EXCLUDED.status,
                    notes = EXCLUDED.notes,
                    follow_up_date = EXCLUDED.follow_up_date,
                    updated_at = EXCLUDED.updated_at
            """
        elif self._is_pg and "INSERT INTO alert_subscriptions" in q and "ON CONFLICT" not in q:
            q = q.rstrip().rstrip(";") + """
                ON CONFLICT (user_email) DO UPDATE SET
                    whatsapp_number = EXCLUDED.whatsapp_number,
                    postcodes = EXCLUDED.postcodes,
                    trades = EXCLUDED.trades,
                    frequency = EXCLUDED.frequency,
                    email_enabled = EXCLUDED.email_enabled,
                    whatsapp_enabled = EXCLUDED.whatsapp_enabled,
                    updated_at = EXCLUDED.updated_at
            """
        elif self._is_pg and "INSERT INTO architect_directory" in q and "ON CONFLICT" not in q:
            q = q.rstrip().rstrip(";") + """
                ON CONFLICT (agent_name) DO UPDATE SET
                    firm_name = EXCLUDED.firm_name,
                    email = EXCLUDED.email,
                    phone = EXCLUDED.phone,
                    website = EXCLUDED.website,
                    linkedin_url = EXCLUDED.linkedin_url,
                    updated_at = EXCLUDED.updated_at
            """
        self._cur.execute(q, params)
        return self

    def fetchone(self):
        return self._cur.fetchone()

    def fetchall(self):
        return self._cur.fetchall()

    @property
    def lastrowid(self):
        return getattr(self._cur, "lastrowid", None)


class _CompatConnection:
    def __init__(self, raw_conn, is_postgres: bool):
        self._conn = raw_conn
        self.is_postgres = is_postgres

    def cursor(self) -> _CompatCursor:
        return _CompatCursor(self._conn.cursor(), self.is_postgres)

    def commit(self):
        self._conn.commit()

    def rollback(self):
        self._conn.rollback()

    def close(self):
        try:
            self._conn.close()
        except Exception:
            pass


def _get_db_connection() -> _CompatConnection:
    db_url = _get_secret("DATABASE_URL", "")
    if db_url.startswith(("postgres://", "postgresql://")):
        try:
            import psycopg2  # type: ignore

            conn = psycopg2.connect(db_url)
            return _CompatConnection(conn, is_postgres=True)
        except Exception:
            pass

    db_path = _get_secret("UPGRADES_DB_PATH", "siteradar_upgrades.db")
    parent = os.path.dirname(db_path)
    if parent:
        os.makedirs(parent, exist_ok=True)
    conn = sqlite3.connect(db_path, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    return _CompatConnection(conn, is_postgres=False)


@st.cache_resource(show_spinner=False)
def _ensure_upgrades_schema_once() -> bool:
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
        return True
    finally:
        conn.close()


def init_upgrades_db():
    _ensure_upgrades_schema_once()


# ==============================================================================
# DATA CLEANING & COLUMN HELPERS
# ==============================================================================
def _find_col(df: pd.DataFrame, candidates: List[str]) -> Optional[str]:
    lower_map = {str(c).strip().lower(): c for c in df.columns}
    for cand in candidates:
        if cand.lower() in lower_map:
            return lower_map[cand.lower()]
    for c in df.columns:
        cl = str(c).strip().lower()
        for cand in candidates:
            if cand.lower() in cl:
                return c
    return None


def clean_leads_dataframe(df: pd.DataFrame) -> Tuple[pd.DataFrame, int]:
    if df is None or df.empty:
        return pd.DataFrame(), 0

    cleaned = df.copy()
    initial_count = len(cleaned)

    desc_col = _find_col(cleaned, ["description", "proposal", "details", "summary", "text"])
    if desc_col:
        mask_noise = cleaned[desc_col].fillna("").astype(str).apply(lambda s: bool(_NOISE_RE.search(s)))
        cleaned = cleaned[~mask_noise].copy()

    ref_col = _find_col(cleaned, ["reference", "ref", "application_reference", "id", "uid"])
    addr_col = _find_col(cleaned, ["address", "site_address", "location", "property"])
    if ref_col:
        cleaned["_dedup_key"] = cleaned[ref_col].fillna("").astype(str).str.strip().str.lower()
        non_empty_refs = cleaned["_dedup_key"] != ""
        dedup_valid = cleaned[non_empty_refs].drop_duplicates(subset=["_dedup_key"], keep="first")
        dedup_empty = cleaned[~non_empty_refs]
        if addr_col:
            dedup_empty = dedup_empty.drop_duplicates(
                subset=[addr_col, desc_col] if desc_col else [addr_col], keep="first"
            )
        cleaned = pd.concat([dedup_valid, dedup_empty], ignore_index=True).drop(columns=["_dedup_key"], errors="ignore")
    elif addr_col:
        subset_cols = [addr_col] + ([desc_col] if desc_col else [])
        cleaned = cleaned.drop_duplicates(subset=subset_cols, keep="first")

    removed_count = max(0, initial_count - len(cleaned))
    return cleaned.reset_index(drop=True), removed_count


# ==============================================================================
# CRM & ARCHITECT DIRECTORY HELPERS
# ==============================================================================
def upsert_crm_record(
    user_email: str,
    lead_ref: str,
    site_address: str,
    council: str,
    est_value: float,
    status: str,
    notes: str,
    follow_up_date: str,
):
    init_upgrades_db()
    now_iso = datetime.utcnow().isoformat(timespec="seconds")
    conn = _get_db_connection()
    try:
        cur = conn.cursor()
        cur.execute(
            """
            INSERT OR REPLACE INTO lead_crm
                (user_email, lead_ref, site_address, council, est_value, status, notes, follow_up_date, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                user_email.strip().lower(),
                str(lead_ref).strip(),
                str(site_address or "").strip(),
                str(council or "").strip(),
                float(est_value or 0.0),
                str(status or "New").strip(),
                str(notes or "").strip(),
                str(follow_up_date or "").strip(),
                now_iso,
            ),
        )
        conn.commit()
    finally:
        conn.close()


def load_crm_map(user_email: str) -> Dict[str, Dict[str, Any]]:
    init_upgrades_db()
    conn = _get_db_connection()
    try:
        cur = conn.cursor()
        cur.execute(
            """
            SELECT lead_ref, site_address, council, est_value, status, notes, follow_up_date, updated_at
            FROM lead_crm
            WHERE user_email = ?
            """,
            (user_email.strip().lower(),),
        )
        rows = cur.fetchall()
        out: Dict[str, Dict[str, Any]] = {}
        for r in rows:
            if isinstance(r, sqlite3.Row):
                ref = r["lead_ref"]
                out[ref] = {
                    "site_address": r["site_address"],
                    "council": r["council"],
                    "est_value": r["est_value"],
                    "status": r["status"],
                    "notes": r["notes"],
                    "follow_up_date": r["follow_up_date"],
                    "updated_at": r["updated_at"],
                }
            else:
                ref = r[0]
                out[ref] = {
                    "site_address": r[1],
                    "council": r[2],
                    "est_value": r[3],
                    "status": r[4],
                    "notes": r[5],
                    "follow_up_date": r[6],
                    "updated_at": r[7],
                }
        return out
    finally:
        conn.close()


def upsert_architect_contact(
    agent_name: str,
    firm_name: str,
    email: str,
    phone: str,
    website: str,
    linkedin_url: str,
):
    init_upgrades_db()
    now_iso = datetime.utcnow().isoformat(timespec="seconds")
    conn = _get_db_connection()
    try:
        cur = conn.cursor()
        cur.execute(
            """
            INSERT OR REPLACE INTO architect_directory
                (agent_name, firm_name, email, phone, website, linkedin_url, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?)
            """,
            (
                str(agent_name or "").strip(),
                str(firm_name or "").strip(),
                str(email or "").strip(),
                str(phone or "").strip(),
                str(website or "").strip(),
                str(linkedin_url or "").strip(),
                now_iso,
            ),
        )
        conn.commit()
    finally:
        conn.close()


def load_architect_directory() -> Dict[str, Dict[str, str]]:
    init_upgrades_db()
    conn = _get_db_connection()
    try:
        cur = conn.cursor()
        cur.execute(
            "SELECT agent_name, firm_name, email, phone, website, linkedin_url FROM architect_directory"
        )
        rows = cur.fetchall()
        out: Dict[str, Dict[str, str]] = {}
        for r in rows:
            if isinstance(r, sqlite3.Row):
                out[r["agent_name"]] = {
                    "firm_name": r["firm_name"] or "",
                    "email": r["email"] or "",
                    "phone": r["phone"] or "",
                    "website": r["website"] or "",
                    "linkedin_url": r["linkedin_url"] or "",
                }
            else:
                out[r[0]] = {
                    "firm_name": r[1] or "",
                    "email": r[2] or "",
                    "phone": r[3] or "",
                    "website": r[4] or "",
                    "linkedin_url": r[5] or "",
                }
        return out
    finally:
        conn.close()


# ==============================================================================
# ALERTS & NOTIFICATIONS HELPERS
# ==============================================================================
def save_alert_subscription(
    user_email: str,
    whatsapp_number: str,
    postcodes: str,
    trades: str,
    frequency: str,
    email_enabled: bool,
    whatsapp_enabled: bool,
):
    init_upgrades_db()
    now_iso = datetime.utcnow().isoformat(timespec="seconds")
    conn = _get_db_connection()
    try:
        cur = conn.cursor()
        cur.execute(
            """
            INSERT OR REPLACE INTO alert_subscriptions
                (user_email, whatsapp_number, postcodes, trades, frequency, email_enabled, whatsapp_enabled, updated_at)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                user_email.strip().lower(),
                str(whatsapp_number or "").strip(),
                str(postcodes or "").strip().upper(),
                str(trades or "").strip(),
                str(frequency or "Daily").strip(),
                1 if email_enabled else 0,
                1 if whatsapp_enabled else 0,
                now_iso,
            ),
        )
        conn.commit()
    finally:
        conn.close()


def load_alert_subscription(user_email: str) -> Dict[str, Any]:
    init_upgrades_db()
    conn = _get_db_connection()
    try:
        cur = conn.cursor()
        cur.execute(
            """
            SELECT whatsapp_number, postcodes, trades, frequency, email_enabled, whatsapp_enabled
            FROM alert_subscriptions
            WHERE user_email = ?
            """,
            (user_email.strip().lower(),),
        )
        r = cur.fetchone()
        if not r:
            return {
                "whatsapp_number": "",
                "postcodes": "",
                "trades": "",
                "frequency": "Daily",
                "email_enabled": True,
                "whatsapp_enabled": False,
            }
        if isinstance(r, sqlite3.Row):
            return {
                "whatsapp_number": r["whatsapp_number"] or "",
                "postcodes": r["postcodes"] or "",
                "trades": r["trades"] or "",
                "frequency": r["frequency"] or "Daily",
                "email_enabled": bool(r["email_enabled"]),
                "whatsapp_enabled": bool(r["whatsapp_enabled"]),
            }
        return {
            "whatsapp_number": r[0] or "",
            "postcodes": r[1] or "",
            "trades": r[2] or "",
            "frequency": r[3] or "Daily",
            "email_enabled": bool(r[4]),
            "whatsapp_enabled": bool(r[5]),
        }
    finally:
        conn.close()


def _send_email_via_smtp(to_email: str, subject: str, body_text: str) -> Tuple[bool, str]:
    smtp_host = _get_secret("SMTP_HOST", "smtp.gmail.com")
    smtp_port = int(_get_secret("SMTP_PORT", "587") or "587")
    smtp_user = _get_secret("SMTP_USER", "")
    smtp_pass = _get_secret("SMTP_PASS", "")
    from_addr = _get_secret("SMTP_FROM", smtp_user or "alerts@siteradar.co.uk")

    if not smtp_user or not smtp_pass:
        return False, "SMTP credentials not configured in Streamlit Secrets (SMTP_USER / SMTP_PASS)."

    try:
        import smtplib
        from email.mime.text import MIMEText

        msg = MIMEText(body_text, "plain", "utf-8")
        msg["Subject"] = subject
        msg["From"] = from_addr
        msg["To"] = to_email

        with smtplib.SMTP(smtp_host, smtp_port, timeout=15) as server:
            server.starttls()
            server.login(smtp_user, smtp_pass)
            server.send_message(msg)
        return True, f"Email alert sent to {to_email}."
    except Exception as exc:
        return False, f"SMTP error: {exc}"


def _send_whatsapp_via_twilio(to_number: str, message_body: str) -> Tuple[bool, str]:
    sid = _get_secret("TWILIO_ACCOUNT_SID", "")
    token = _get_secret("TWILIO_AUTH_TOKEN", "")
    from_wa = _get_secret("TWILIO_WHATSAPP_FROM", "")

    if not sid or not token or not from_wa:
        return False, "Twilio WhatsApp secrets not configured (TWILIO_ACCOUNT_SID / TWILIO_AUTH_TOKEN / TWILIO_WHATSAPP_FROM)."

    clean_to = to_number.strip()
    if not clean_to.startswith("whatsapp:"):
        if not clean_to.startswith("+"):
            clean_to = "+44" + clean_to.lstrip("0")
        clean_to = f"whatsapp:{clean_to}"

    clean_from = from_wa if from_wa.startswith("whatsapp:") else f"whatsapp:{from_wa}"

    try:
        resp = requests.post(
            f"https://api.twilio.com/2010-04-01/Accounts/{sid}/Messages.json",
            data={"From": clean_from, "To": clean_to, "Body": message_body},
            auth=(sid, token),
            timeout=15,
        )
        if resp.status_code in (200, 201):
            return True, f"WhatsApp alert dispatched to {clean_to}."
        return False, f"Twilio API error ({resp.status_code}): {resp.text}"
    except Exception as exc:
        return False, f"WhatsApp request error: {exc}"


# ==============================================================================
# 1-CLICK DIRECT MAIL (LETTER POLISHER + STRIPE + STANNP)
# ==============================================================================
def _clean_proposal_for_letter(proposal_raw: str) -> str:
    txt = re.sub(r"\s+", " ", str(proposal_raw or "")).strip()
    txt = re.sub(r"\.\s*\.", ".", txt).rstrip(".")
    if not txt:
        return "your planned building project"
    if len(txt) > 1 and txt[0].isupper() and not txt[:2].isupper():
        txt = txt[0].lower() + txt[1:]
    return txt


def _clean_street_without_postcode(addr_raw: str, postcode: str) -> str:
    street = str(addr_raw or "").strip()
    if postcode:
        street = re.sub(r",?\s*" + re.escape(postcode) + r"\s*$", "", street, flags=re.IGNORECASE).strip(" ,")
    return street or str(addr_raw or "").strip()


def _build_letter_html(
    builder_company: str,
    builder_phone: str,
    builder_email: str,
    addr_raw: str,
    postcode: str,
    proposal_raw: str,
    date_str: Optional[str] = None,
) -> str:
    company_display = builder_company.strip() or "[Your Building Company Name]"
    phone_display = builder_phone.strip() or "[Your Direct Phone]"
    email_display = builder_email.strip()

    safe_company = html.escape(company_display)
    safe_phone = html.escape(phone_display)
    safe_email = html.escape(email_display)

    clean_pc = postcode.strip().upper()
    clean_street = _clean_street_without_postcode(addr_raw, clean_pc)
    safe_street = html.escape(clean_street)
    safe_postcode = html.escape(clean_pc)
    safe_proposal = html.escape(_clean_proposal_for_letter(proposal_raw))
    today_str = date_str or datetime.now().strftime("%d %B %Y")

    contact_parts = [f"Tel: {safe_phone}"]
    if safe_email:
        contact_parts.append(f"Email: {safe_email}")
    contact_line = " &bull; ".join(contact_parts)

    address_block = f"{safe_street}<br>{safe_postcode}" if safe_postcode else safe_street

    return f"""
    <div style="font-family: 'Segoe UI', Arial, sans-serif; font-size: 10.5pt; line-height: 1.55; padding: 28px 32px; color: #0F172A; background: #FFFFFF; border: 1px solid #E2E8F0; border-radius: 8px; max-width: 680px;">
        <div style="border-bottom: 2px solid #1E293B; padding-bottom: 10px; margin-bottom: 16px;">
            <div style="font-size: 13pt; font-weight: 700; color: #0F172A;">{safe_company}</div>
            <div style="font-size: 9pt; color: #475569; margin-top: 2px;">{contact_line}</div>
        </div>
        <p style="margin: 0 0 14px 0; color: #334155;">{today_str}</p>
        <p style="margin: 0 0 14px 0;"><strong>The Homeowner</strong><br>{address_block}</p>
        <p style="margin: 0 0 14px 0;"><strong>Re: Tender Enquiry &mdash; Planned Works at {safe_street}</strong></p>
        <p style="margin: 0 0 12px 0;">Dear Homeowner,</p>
        <p style="margin: 0 0 12px 0;">We noted your recent planning application regarding {safe_proposal} and wanted to introduce our team as an experienced local building contractor active in your area.</p>
        <p style="margin: 0 0 12px 0;">We help homeowners move smoothly from planning into construction with clear, itemised quotations, realistic build schedules, and direct homeowner references—so you know exact costs and timelines before committing.</p>
        <p style="margin: 0 0 16px 0;">If you are currently gathering tender quotes or planning your start date, we would welcome the chance to walk the site with you and provide a no-obligation quote.</p>
        <p style="margin: 0;">Yours faithfully,<br><br><strong>{safe_company}</strong><br><span style="color: #334155;">{safe_phone}</span></p>
    </div>
    """


def _split_uk_address(full_address: str, postcode: str) -> Dict[str, str]:
    pc = (postcode or "").strip().upper()
    addr = _clean_street_without_postcode(full_address, pc)
    if not pc:
        m = re.search(r"([A-Z]{1,2}\d{1,2}[A-Z]?\s*\d[A-Z]{2})$", addr.upper())
        if m:
            pc = m.group(1).strip()
            addr = addr[: m.start(1)].strip(" ,")

    parts = [p.strip() for p in re.split(r",|\n", addr) if p.strip()]
    line1 = parts[0] if len(parts) >= 1 else "The Homeowner"
    line2 = parts[1] if len(parts) >= 2 else ""
    town = parts[-1] if len(parts) >= 3 else (parts[1] if len(parts) == 2 else "UK")

    return {
        "address1": line1[:120],
        "address2": line2[:120],
        "town": town[:80],
        "postcode": pc[:20],
        "country": "GB",
    }


def _create_stripe_letter_checkout(
    user_email: str,
    order_id: int,
    letter_count: int,
    price_gbp: float,
    success_url: str,
    cancel_url: str,
) -> Tuple[Optional[str], Optional[str], str]:
    stripe_key = _get_secret("STRIPE_SECRET_KEY", "")
    if not stripe_key:
        return None, None, "STRIPE_SECRET_KEY is not configured in Streamlit Secrets."

    amount_pence = int(round(price_gbp * 100))
    sep = "&" if "?" in success_url else "?"
    wired_success = f"{success_url}{sep}mail_order_id={order_id}&session_id={{CHECKOUT_SESSION_ID}}"

    try:
        resp = requests.post(
            "https://api.stripe.com/v1/checkout/sessions",
            headers={"Authorization": f"Bearer {stripe_key}"},
            data={
                "mode": "payment",
                "customer_email": user_email,
                "success_url": wired_success,
                "cancel_url": cancel_url,
                "line_items[0][price_data][currency]": "gbp",
                "line_items[0][price_data][product_data][name]": f"SiteRadar Direct Mail ({letter_count} Homeowner {'Letter' if letter_count == 1 else 'Letters'})",
                "line_items[0][price_data][product_data][description]": "Printed & posted via Royal Mail / Stannp (£1.25 per letter)",
                "line_items[0][price_data][unit_amount]": str(amount_pence),
                "line_items[0][quantity]": "1",
                "metadata[order_id]": str(order_id),
                "metadata[user_email]": user_email,
                "metadata[letter_count]": str(letter_count),
            },
            timeout=20,
        )
        data = resp.json()
        if resp.status_code in (200, 201) and data.get("url"):
            return data.get("id"), data.get("url"), ""
        err_msg = data.get("error", {}).get("message", resp.text)
        return None, None, f"Stripe checkout error: {err_msg}"
    except Exception as exc:
        return None, None, f"Stripe request failed: {exc}"


def _verify_stripe_session_paid(session_id: str) -> Tuple[bool, str]:
    stripe_key = _get_secret("STRIPE_SECRET_KEY", "")
    if not stripe_key or not session_id:
        return False, "Missing Stripe key or session ID."
    try:
        resp = requests.get(
            f"https://api.stripe.com/v1/checkout/sessions/{session_id}",
            headers={"Authorization": f"Bearer {stripe_key}"},
            timeout=15,
        )
        if resp.status_code != 200:
            return False, f"Stripe verification failed ({resp.status_code})."
        data = resp.json()
        paid = data.get("payment_status") == "paid" or data.get("status") == "complete"
        return paid, "" if paid else f"Payment status is '{data.get('payment_status')}'."
    except Exception as exc:
        return False, f"Stripe verification error: {exc}"


def _dispatch_letters_via_stannp(
    leads_payload: List[Dict[str, str]],
    builder_company: str,
    builder_phone: str,
    builder_email: str,
) -> Tuple[bool, str, str]:
    stannp_key = _get_secret("STANNP_API_KEY", "")
    test_mode = _get_secret("STANNP_TEST_MODE", "false").lower() in ("1", "true", "yes")

    if not stannp_key:
        return False, "", "STANNP_API_KEY is not configured in Streamlit Secrets."

    batch_ids: List[str] = []
    errors: List[str] = []

    for item in leads_payload:
        addr_parts = _split_uk_address(item.get("address", ""), item.get("postcode", ""))
        letter_html = _build_letter_html(
            builder_company=builder_company,
            builder_phone=builder_phone,
            builder_email=builder_email,
            addr_raw=item.get("address", ""),
            postcode=addr_parts["postcode"],
            proposal_raw=item.get("proposal", ""),
        )
        payload = {
            "recipient[name]": "The Homeowner",
            "recipient[address1]": addr_parts["address1"],
            "recipient[address2]": addr_parts["address2"],
            "recipient[town]": addr_parts["town"],
            "recipient[postcode]": addr_parts["postcode"],
            "recipient[country]": "GB",
            "html": letter_html,
            "test": "true" if test_mode else "false",
        }
        try:
            resp = requests.post(
                STANNP_ENDPOINT,
                auth=(stannp_key, ""),
                data=payload,
                timeout=20,
            )
            res_json = resp.json() if resp.content else {}
            if resp.status_code in (200, 201) and (res_json.get("success") is True or "data" in res_json):
                jid = str(res_json.get("data", {}).get("id") or res_json.get("id") or "queued")
                batch_ids.append(jid)
            else:
                errors.append(f"{item.get('ref', 'Lead')}: {res_json.get('error') or resp.text}")
        except Exception as exc:
            errors.append(f"{item.get('ref', 'Lead')}: {exc}")

    if batch_ids and not errors:
        return True, ",".join(batch_ids), f"Dispatched {len(batch_ids)} letter(s) via Stannp."
    if batch_ids and errors:
        return True, ",".join(batch_ids), f"Dispatched {len(batch_ids)} with {len(errors)} warning(s): {'; '.join(errors)}"
    return False, "", f"Stannp dispatch failed: {'; '.join(errors)}"


def _create_mail_order(
    user_email: str,
    builder_company: str,
    builder_phone: str,
    builder_email: str,
    leads_payload: List[Dict[str, str]],
) -> int:
    init_upgrades_db()
    now_iso = datetime.utcnow().isoformat(timespec="seconds")
    letter_count = len(leads_payload)
    price_gbp = round(letter_count * PRICE_PER_LETTER_GBP, 2)
    lead_refs = ", ".join([x.get("ref", "") for x in leads_payload if x.get("ref")])

    conn = _get_db_connection()
    try:
        cur = conn.cursor()
        if conn.is_postgres:
            cur.execute(
                """
                INSERT INTO direct_mail_orders
                    (user_email, builder_company, builder_phone, builder_email, leads_json, lead_refs, letter_count, price_gbp, provider, status, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, 'stannp', 'Awaiting Payment', ?)
                RETURNING id
                """,
                (
                    user_email.strip().lower(),
                    builder_company.strip(),
                    builder_phone.strip(),
                    builder_email.strip(),
                    json.dumps(leads_payload),
                    lead_refs,
                    letter_count,
                    price_gbp,
                    now_iso,
                ),
            )
            row = cur.fetchone()
            order_id = int(row[0]) if row else 0
        else:
            cur.execute(
                """
                INSERT INTO direct_mail_orders
                    (user_email, builder_company, builder_phone, builder_email, leads_json, lead_refs, letter_count, price_gbp, provider, status, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, 'stannp', 'Awaiting Payment', ?)
                """,
                (
                    user_email.strip().lower(),
                    builder_company.strip(),
                    builder_phone.strip(),
                    builder_email.strip(),
                    json.dumps(leads_payload),
                    lead_refs,
                    letter_count,
                    price_gbp,
                    now_iso,
                ),
            )
            order_id = int(cur.lastrowid or 0)
        conn.commit()
        return order_id
    finally:
        conn.close()


def _get_mail_order(order_id: int) -> Optional[Dict[str, Any]]:
    init_upgrades_db()
    conn = _get_db_connection()
    try:
        cur = conn.cursor()
        cur.execute(
            """
            SELECT id, user_email, builder_company, builder_phone, builder_email, leads_json,
                   letter_count, price_gbp, provider_batch_id, stripe_session_id, status
            FROM direct_mail_orders
            WHERE id = ?
            """,
            (order_id,),
        )
        r = cur.fetchone()
        if not r:
            return None
        if isinstance(r, sqlite3.Row):
            return dict(r)
        return {
            "id": r[0],
            "user_email": r[1],
            "builder_company": r[2],
            "builder_phone": r[3],
            "builder_email": r[4],
            "leads_json": r[5],
            "letter_count": r[6],
            "price_gbp": r[7],
            "provider_batch_id": r[8],
            "stripe_session_id": r[9],
            "status": r[10],
        }
    finally:
        conn.close()


def _update_mail_order(order_id: int, status: str, batch_id: str = "", stripe_session_id: str = ""):
    init_upgrades_db()
    conn = _get_db_connection()
    try:
        cur = conn.cursor()
        cur.execute(
            """
            UPDATE direct_mail_orders
            SET status = ?,
                provider_batch_id = CASE WHEN ? != '' THEN ? ELSE provider_batch_id END,
                stripe_session_id = CASE WHEN ? != '' THEN ? ELSE stripe_session_id END
            WHERE id = ?
            """,
            (status, batch_id, batch_id, stripe_session_id, stripe_session_id, order_id),
        )
        conn.commit()
    finally:
        conn.close()


def _process_stripe_mail_return_if_any():
    qp = st.query_params
    raw_order_id = qp.get("mail_order_id")
    raw_session_id = qp.get("session_id")
    if isinstance(raw_order_id, list):
        raw_order_id = raw_order_id[0] if raw_order_id else None
    if isinstance(raw_session_id, list):
        raw_session_id = raw_session_id[0] if raw_session_id else None

    if not raw_order_id:
        return

    try:
        order_id = int(raw_order_id)
    except ValueError:
        return

    order = _get_mail_order(order_id)
    if not order:
        st.warning(f"Direct mail order #{order_id} was not found.")
        return

    if order.get("status") == "Dispatched":
        st.success(
            f"Direct mail order #{order_id} ({order.get('letter_count')} letters) was already paid and dispatched "
            f"(Stannp ID: {order.get('provider_batch_id')})."
        )
        return

    session_to_check = str(raw_session_id or order.get("stripe_session_id") or "").strip()
    paid, reason = _verify_stripe_session_paid(session_to_check)
    if not paid:
        st.warning(f"Payment not yet confirmed for mail order #{order_id}: {reason}")
        return

    try:
        leads_payload = json.loads(order.get("leads_json") or "[]")
    except Exception:
        leads_payload = []

    ok, batch_ids, msg = _dispatch_letters_via_stannp(
        leads_payload=leads_payload,
        builder_company=order.get("builder_company") or "Local Building Specialist",
        builder_phone=order.get("builder_phone") or "",
        builder_email=order.get("builder_email") or order.get("user_email") or "",
    )
    if ok:
        _update_mail_order(order_id, "Dispatched", batch_id=batch_ids, stripe_session_id=session_to_check)
        st.success(f"Payment verified! {msg} (Order #{order_id})")
    else:
        _update_mail_order(order_id, "Paid - Dispatch Pending", stripe_session_id=session_to_check)
        st.error(f"Payment succeeded for order #{order_id}, but Stannp dispatch needs attention: {msg}")


# ==============================================================================
# MAIN UPGRADES UI PANEL
# ==============================================================================
def render_upgrades_panel(df: pd.DataFrame, user_email: str, noise_removed: int = 0):
    init_upgrades_db()

    clean_email = (user_email or "").strip().lower()
    if "@" not in clean_email:
        clean_email = "member@siteradar.co.uk"

    st.markdown("---")
    st.markdown("### 🚀 SiteRadar Pro Growth & Pipeline Suite")
    st.caption(
        f"Active workspace: **{clean_email}** • "
        f"Noise & duplicate filter removed **{noise_removed}** non-build/duplicate records."
    )

    _process_stripe_mail_return_if_any()

    if df is None or df.empty:
        st.info("No leads available in the current filter view for CRM, Alerts, Architect CRM, or Direct Mail.")
        return

    ref_col = _find_col(df, ["reference", "ref", "application_reference", "id"])
    addr_col = _find_col(df, ["address", "site_address", "location", "property"])
    council_col = _find_col(df, ["council", "authority", "lpa", "area"])
    val_col = _find_col(df, ["est_value", "estimated_value", "value", "guide_value", "est. guide value (£)"])
    desc_col = _find_col(df, ["description", "proposal", "details", "summary"])
    agent_col = _find_col(df, ["agent", "architect", "applicant_agent", "agent_name", "architect / agent"])
    postcode_col = _find_col(df, ["postcode", "post_code", "zip"])

    crm_map = load_crm_map(clean_email)
    arch_map = load_architect_directory()

    tab_crm, tab_alerts, tab_arch, tab_mail = st.tabs([
        "📊 Lead CRM & Pipeline",
        "🔔 Instant & Daily Alerts",
        "🏛️ Architect CRM",
        "✉️ 1-Click Direct Mail (£1.25/letter)",
    ])

    # --------------------------------------------------------------------------
    # TAB 1: LEAD CRM & PIPELINE TRACKER
    # --------------------------------------------------------------------------
    with tab_crm:
        st.markdown("#### Track Quotes, Site Visits & Won Tenders")
        st.caption("Update statuses, notes, and follow-up dates—saved automatically to your workspace.")

        # Pipeline summary strip
        all_crm_vals = list(crm_map.values())
        won_val = sum(float(x.get("est_value") or 0) for x in all_crm_vals if x.get("status") == "Won")
        quoted_val = sum(float(x.get("est_value") or 0) for x in all_crm_vals if x.get("status") in ("Quote Sent", "Won"))
        won_cnt = sum(1 for x in all_crm_vals if x.get("status") == "Won")
        quote_cnt = sum(1 for x in all_crm_vals if x.get("status") == "Quote Sent")

        k1, k2, k3, k4 = st.columns(4)
        k1.metric("Tracked Leads", f"{len(all_crm_vals)}")
        k2.metric("Quotes Sent", f"{quote_cnt}")
        k3.metric("Tenders Won", f"{won_cnt}")
        k4.metric("Quoted / Won Pipeline", f"£{quoted_val:,.0f}" + (f" (£{won_val:,.0f} won)" if won_val else ""))

        crm_stage_filter = st.selectbox(
            "Filter CRM View by Stage",
            ["All Leads in View", "Tracked Only"] + CRM_STAGES,
            key="sr_crm_stage_filter",
        )

        rows_for_editor = []
        for idx, r in df.head(100).iterrows():
            raw_ref = str(r[ref_col]).strip() if ref_col and pd.notna(r[ref_col]) else f"ROW-{idx}"
            raw_addr = str(r[addr_col]).strip() if addr_col and pd.notna(r[addr_col]) else ""
            raw_council = str(r[council_col]).strip() if council_col and pd.notna(r[council_col]) else ""
            raw_val = 0.0
            if val_col and pd.notna(r[val_col]):
                num_str = re.sub(r"[^\d.]", "", str(r[val_col]))
                raw_val = float(num_str) if num_str else 0.0

            saved = crm_map.get(raw_ref, {})
            stage_val = saved.get("status", "New")
            if stage_val not in CRM_STAGES:
                stage_val = "New"

            if crm_stage_filter == "Tracked Only" and raw_ref not in crm_map:
                continue
            if crm_stage_filter in CRM_STAGES and stage_val != crm_stage_filter:
                continue

            rows_for_editor.append({
                "Reference": raw_ref,
                "Address": raw_addr,
                "Council": raw_council,
                "Est. Value (£)": saved.get("est_value", raw_val),
                "CRM Status": stage_val,
                "Follow-Up Date": saved.get("follow_up_date", ""),
                "Notes": saved.get("notes", ""),
            })

        if not rows_for_editor:
            st.info("No leads match the selected CRM filter in this view.")
        else:
            crm_df = pd.DataFrame(rows_for_editor)
            edited_crm = st.data_editor(
                crm_df,
                hide_index=True,
                use_container_width=True,
                key="sr_crm_editor",
                column_config={
                    "Reference": st.column_config.TextColumn(disabled=True),
                    "Address": st.column_config.TextColumn(disabled=True),
                    "Council": st.column_config.TextColumn(disabled=True),
                    "Est. Value (£)": st.column_config.NumberColumn(format="£%.0f"),
                    "CRM Status": st.column_config.SelectboxColumn(options=CRM_STAGES, required=True),
                    "Follow-Up Date": st.column_config.TextColumn(help="YYYY-MM-DD"),
                    "Notes": st.column_config.TextColumn(),
                },
            )

            if st.button("💾 Save CRM Changes", type="primary", key="sr_save_crm_btn"):
                saved_count = 0
                for _, erow in edited_crm.iterrows():
                    upsert_crm_record(
                        user_email=clean_email,
                        lead_ref=erow["Reference"],
                        site_address=erow["Address"],
                        council=erow["Council"],
                        est_value=float(erow["Est. Value (£)"] or 0.0),
                        status=erow["CRM Status"],
                        notes=erow["Notes"],
                        follow_up_date=erow["Follow-Up Date"],
                    )
                    saved_count += 1
                st.success(f"Saved {saved_count} CRM records for {clean_email}.")

    # --------------------------------------------------------------------------
    # TAB 2: INSTANT & DAILY ALERTS (EMAIL + WHATSAPP)
    # --------------------------------------------------------------------------
    with tab_alerts:
        st.markdown("#### Automated Email & WhatsApp Lead Alerts")
        st.caption("Configure your postcode/trade watch-list and send an immediate digest preview or test alert.")

        sub = load_alert_subscription(clean_email)
        with st.form("sr_alerts_form"):
            c1, c2 = st.columns(2)
            with c1:
                alert_email_enabled = st.checkbox("Enable Email Alerts", value=bool(sub["email_enabled"]))
                frequency = st.selectbox(
                    "Alert Frequency",
                    ["Instant (On New Match)", "Daily", "Weekly"],
                    index=["Instant (On New Match)", "Daily", "Weekly"].index(sub["frequency"])
                    if sub["frequency"] in ["Instant (On New Match)", "Daily", "Weekly"]
                    else 1,
                )
                postcodes_input = st.text_input(
                    "Watched Postcode Prefixes (comma-separated)",
                    value=sub["postcodes"],
                    placeholder="e.g. NR7, CB1, IP1, SG3",
                )
            with c2:
                alert_wa_enabled = st.checkbox("Enable WhatsApp Alerts (Twilio)", value=bool(sub["whatsapp_enabled"]))
                wa_number_input = st.text_input(
                    "WhatsApp Number (UK or International)",
                    value=sub["whatsapp_number"],
                    placeholder="e.g. 07700900123 or +447700900123",
                )
                trades_input = st.text_input(
                    "Watched Trade Keywords (comma-separated)",
                    value=sub["trades"],
                    placeholder="e.g. extension, loft, new build",
                )

            submitted_alert = st.form_submit_button("💾 Save Alert Preferences", type="primary")
            if submitted_alert:
                save_alert_subscription(
                    user_email=clean_email,
                    whatsapp_number=wa_number_input,
                    postcodes=postcodes_input,
                    trades=trades_input,
                    frequency=frequency,
                    email_enabled=alert_email_enabled,
                    whatsapp_enabled=alert_wa_enabled,
                )
                st.success("Alert preferences saved.")
                sub = load_alert_subscription(clean_email)

        matched_df = df.copy()
        pc_list = [p.strip().upper() for p in (sub["postcodes"] or "").split(",") if p.strip()]
        tr_list = [t.strip().lower() for t in (sub["trades"] or "").split(",") if t.strip()]

        if pc_list:
            def _pc_match(row):
                blob = " ".join([
                    str(row[postcode_col] or "") if postcode_col else "",
                    str(row[addr_col] or "") if addr_col else "",
                ]).upper()
                return any(p in blob for p in pc_list)

            matched_df = matched_df[matched_df.apply(_pc_match, axis=1)]

        if tr_list:
            def _tr_match(row):
                blob = " ".join([str(v or "") for v in row.values]).lower()
                return any(t in blob for t in tr_list)

            matched_df = matched_df[matched_df.apply(_tr_match, axis=1)]

        st.info(f"**{len(matched_df)}** leads in the current dataset match your active alert filters.")

        lines = [f"SiteRadar UK Alert Digest ({sub['frequency']}) — {len(matched_df)} matching leads:\n"]
        for _, r in matched_df.head(10).iterrows():
            ref_s = r[ref_col] if ref_col else "N/A"
            addr_s = r[addr_col] if addr_col else "N/A"
            val_s = r[val_col] if val_col else "N/A"
            lines.append(f"• [{ref_s}] {addr_s} | Est. Value: {val_s}")
        digest_text = "\n".join(lines)

        st.text_area("Alert Digest Preview", value=digest_text, height=160, key="sr_digest_preview")

        b_col1, b_col2 = st.columns(2)
        with b_col1:
            if st.button("📧 Send Test Email Alert Now", key="sr_send_test_email"):
                ok_e, msg_e = _send_email_via_smtp(
                    to_email=clean_email,
                    subject=f"SiteRadar UK Lead Alert ({len(matched_df)} matches)",
                    body_text=digest_text,
                )
                (st.success if ok_e else st.warning)(msg_e)
        with b_col2:
            if st.button("💬 Send Test WhatsApp Alert Now", key="sr_send_test_wa"):
                target_wa = sub["whatsapp_number"]
                if not target_wa:
                    st.warning("Please save a WhatsApp number first.")
                else:
                    ok_w, msg_w = _send_whatsapp_via_twilio(
                        to_number=target_wa,
                        message_body=digest_text[:1500],
                    )
                    (st.success if ok_w else st.warning)(msg_w)

    # --------------------------------------------------------------------------
    # TAB 3: ARCHITECT & AGENT CRM
    # --------------------------------------------------------------------------
    with tab_arch:
        st.markdown("#### Architect & Planning Agent Directory")
        st.caption("Build relationships with repeat planning agents submitting high-value jobs in your territory.")

        agents_found: List[str] = []
        if agent_col:
            for val in df[agent_col].dropna().astype(str):
                s = val.strip()
                if s and s.lower() not in ("nan", "none", "n/a", "homeowner direct") and s not in agents_found:
                    agents_found.append(s)
        for k in arch_map.keys():
            if k not in agents_found:
                agents_found.append(k)

        if not agents_found:
            st.info("No named architects or agents were detected in the current leads dataframe.")
        else:
            selected_agent = st.selectbox("Select Architect / Agent", agents_found, key="sr_arch_select")
            existing = arch_map.get(selected_agent, {})

            with st.form("sr_arch_form"):
                ac1, ac2 = st.columns(2)
                with ac1:
                    firm_name = st.text_input("Practice / Firm Name", value=existing.get("firm_name", selected_agent))
                    email_val = st.text_input("Contact Email", value=existing.get("email", ""))
                    phone_val = st.text_input("Contact Phone", value=existing.get("phone", ""))
                with ac2:
                    website_val = st.text_input("Website URL", value=existing.get("website", ""))
                    linkedin_val = st.text_input("LinkedIn URL", value=existing.get("linkedin_url", ""))

                if st.form_submit_button("💾 Save Architect Contact", type="primary"):
                    upsert_architect_contact(
                        agent_name=selected_agent,
                        firm_name=firm_name,
                        email=email_val,
                        phone=phone_val,
                        website=website_val,
                        linkedin_url=linkedin_val,
                    )
                    st.success(f"Saved contact details for {selected_agent}.")
                    arch_map = load_architect_directory()

        if arch_map:
            st.markdown("##### Saved Architect Contacts")
            st.dataframe(
                pd.DataFrame([{"Agent": k, **v} for k, v in arch_map.items()]),
                hide_index=True,
                use_container_width=True,
            )

    # --------------------------------------------------------------------------
    # TAB 4: 1-CLICK DIRECT MAIL (£1.25/LETTER VIA STRIPE + STANNP)
    # --------------------------------------------------------------------------
    with tab_mail:
        st.markdown("#### 1-Click Physical Homeowner Mail (£1.25 per letter)")
        st.caption("Select planning leads, preview the tender letter, pay via Stripe, and dispatch physical letters via Stannp.")

        mc1, mc2, mc3 = st.columns(3)
        with mc1:
            builder_company = st.text_input(
                "Your Building Company Name",
                value=st.session_state.get("sr_client_company", ""),
                placeholder="e.g. Oak & Beam Builders Ltd",
                key="sr_mail_company",
            )
        with mc2:
            builder_phone = st.text_input(
                "Your Phone Number",
                value=st.session_state.get("sr_client_phone", ""),
                placeholder="e.g. 07700 900123",
                key="sr_mail_phone",
            )
        with mc3:
            builder_email = st.text_input(
                "Reply-To Email",
                value=clean_email,
                key="sr_mail_email",
            )

        mail_rows = []
        for idx, r in df.head(100).iterrows():
            raw_ref = str(r[ref_col]).strip() if ref_col and pd.notna(r[ref_col]) else f"LEAD-{idx}"
            raw_addr = str(r[addr_col]).strip() if addr_col and pd.notna(r[addr_col]) else ""
            raw_pc = str(r[postcode_col]).strip().upper() if postcode_col and pd.notna(r[postcode_col]) else ""
            raw_prop = str(r[desc_col]).strip() if desc_col and pd.notna(r[desc_col]) else "planned building works"
            raw_val = str(r[val_col]).strip() if val_col and pd.notna(r[val_col]) else ""

            mail_rows.append({
                "Send Letter": False,
                "Reference": raw_ref,
                "Address": raw_addr,
                "Postcode": raw_pc,
                "Est. Value": raw_val,
                "Proposal": raw_prop,
            })

        mail_df = pd.DataFrame(mail_rows)

        # Quick batch selection helpers
        q1, q2, q3, _ = st.columns([1.0, 1.0, 1.0, 3.0])
        with q1:
            if st.button("Select Top 5", key="sr_mail_sel_5", use_container_width=True):
                mail_df.loc[: min(4, len(mail_df) - 1), "Send Letter"] = True
                st.session_state["sr_mail_editor"] = mail_df
        with q2:
            if st.button("Select Top 10", key="sr_mail_sel_10", use_container_width=True):
                mail_df.loc[: min(9, len(mail_df) - 1), "Send Letter"] = True
                st.session_state["sr_mail_editor"] = mail_df
        with q3:
            if st.button("Clear All", key="sr_mail_clear", use_container_width=True):
                mail_df["Send Letter"] = False
                st.session_state["sr_mail_editor"] = mail_df

        edited_mail = st.data_editor(
            mail_df,
            hide_index=True,
            use_container_width=True,
            key="sr_mail_editor",
            column_config={
                "Send Letter": st.column_config.CheckboxColumn(default=False),
                "Reference": st.column_config.TextColumn(disabled=True),
                "Address": st.column_config.TextColumn(disabled=True),
                "Postcode": st.column_config.TextColumn(disabled=True),
                "Est. Value": st.column_config.TextColumn(disabled=True),
                "Proposal": st.column_config.TextColumn(disabled=True),
            },
        )

        selected_rows = edited_mail[edited_mail["Send Letter"] == True]
        selected_count = int(len(selected_rows))
        total_cost_gbp = round(selected_count * PRICE_PER_LETTER_GBP, 2)

        st.markdown(
            f"**Selected Letters:** `{selected_count}` &nbsp;|&nbsp; "
            f"**Rate:** `£{PRICE_PER_LETTER_GBP:.2f}/letter` &nbsp;|&nbsp; "
            f"**Total:** `£{total_cost_gbp:.2f}`"
        )

        # Live letter preview for first selected row (or first row in table for instant inspection)
        preview_source = selected_rows.iloc[0] if selected_count > 0 else (edited_mail.iloc[0] if not edited_mail.empty else None)
        if preview_source is not None:
            with st.expander("👁️ Preview Homeowner Tender Letter", expanded=(selected_count > 0)):
                st.markdown(
                    _build_letter_html(
                        builder_company=builder_company,
                        builder_phone=builder_phone,
                        builder_email=builder_email,
                        addr_raw=str(preview_source.get("Address") or ""),
                        postcode=str(preview_source.get("Postcode") or ""),
                        proposal_raw=str(preview_source.get("Proposal") or ""),
                    ),
                    unsafe_allow_html=True,
                )

        if selected_count == 0:
            st.info("Tick one or more rows in **Send Letter** above to generate a Stripe checkout link.")
        else:
            leads_payload = [
                {
                    "ref": str(r["Reference"]),
                    "address": str(r["Address"]),
                    "postcode": str(r["Postcode"]),
                    "proposal": str(r["Proposal"]),
                }
                for _, r in selected_rows.iterrows()
            ]

            default_app_url = _get_secret("APP_BASE_URL", "")
            if not default_app_url:
                default_app_url = "https://siteradar-uk.streamlit.app"

            if st.button(
                f"💳 Pay £{total_cost_gbp:.2f} via Stripe & Send {selected_count} {'Letter' if selected_count == 1 else 'Letters'}",
                type="primary",
                key="sr_pay_and_send_mail_btn",
            ):
                if not builder_company.strip():
                    st.warning("Please enter your building company name before paying.")
                else:
                    order_id = _create_mail_order(
                        user_email=clean_email,
                        builder_company=builder_company,
                        builder_phone=builder_phone,
                        builder_email=builder_email,
                        leads_payload=leads_payload,
                    )
                    sess_id, checkout_url, err = _create_stripe_letter_checkout(
                        user_email=clean_email,
                        order_id=order_id,
                        letter_count=selected_count,
                        price_gbp=total_cost_gbp,
                        success_url=default_app_url,
                        cancel_url=default_app_url,
                    )
                    if checkout_url:
                        if sess_id:
                            _update_mail_order(order_id, "Awaiting Payment", stripe_session_id=sess_id)
                        st.success(f"Order #{order_id} created for {selected_count} letter(s) (£{total_cost_gbp:.2f}).")
                        st.link_button("👉 Open Stripe Checkout to Complete Payment", checkout_url)
                    else:
                        st.error(err or "Unable to start Stripe checkout.")

        with st.expander("🧾 Recent Direct Mail Orders"):
            conn = _get_db_connection()
            try:
                cur = conn.cursor()
                cur.execute(
                    """
                    SELECT id, letter_count, price_gbp, status, provider_batch_id, created_at
                    FROM direct_mail_orders
                    WHERE user_email = ?
                    ORDER BY id DESC
                    LIMIT 15
                    """,
                    (clean_email,),
                )
                ord_rows = cur.fetchall()
                if ord_rows:
                    parsed_orders = []
                    for o in ord_rows:
                        if isinstance(o, sqlite3.Row):
                            parsed_orders.append(dict(o))
                        else:
                            parsed_orders.append({
                                "id": o[0],
                                "letter_count": o[1],
                                "price_gbp": o[2],
                                "status": o[3],
                                "provider_batch_id": o[4],
                                "created_at": o[5],
                            })
                    st.dataframe(pd.DataFrame(parsed_orders), hide_index=True, use_container_width=True)
                else:
                    st.caption("No direct mail orders yet.")
            finally:
                conn.close()
