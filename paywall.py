import hmac
import stripe
import streamlit as st


DEFAULT_PAYMENT_LINK = "https://buy.stripe.com/14A00b9f5bQ37bj8n6djO00"


def _get_secret(key: str, default: str = "") -> str:
    """Safely fetches a string secret from st.secrets and strips accidental whitespace."""
    try:
        val = st.secrets.get(key, default)
        if val is None:
            return default
        return str(val).strip()
    except Exception:
        return default


def _get_payment_link() -> str:
    """Returns a valid https:// Stripe payment link without whitespace or trailing newlines."""
    link = _get_secret("STRIPE_PAYMENT_LINK", DEFAULT_PAYMENT_LINK)
    if not link.startswith("http"):
        return DEFAULT_PAYMENT_LINK
    return link


def _get_portal_link() -> str:
    """Returns the Stripe Customer Portal URL if configured in st.secrets."""
    link = _get_secret("STRIPE_PORTAL_LINK", "")
    if link.startswith("http"):
        return link
    return ""


def _configure_stripe() -> bool:
    """Sets stripe.api_key if a valid live/secret key is configured."""
    api_key = _get_secret("STRIPE_API_KEY", "")
    if not api_key or "your_actual" in api_key or "placeholder" in api_key.lower() or "PASTE_YOUR" in api_key:
        return False
    stripe.api_key = api_key
    return True


def _field(obj, name: str, default=None):
    """Safely reads an attribute or dictionary key across both old and new stripe-python SDKs."""
    if obj is None:
        return default
    if isinstance(obj, dict):
        return obj.get(name, default)
    return getattr(obj, name, default)


def _verify_checkout_session(session_id: str) -> str | None:
    """Verifies a Stripe Checkout session ID and returns the customer email if valid."""
    if not session_id or not _configure_stripe():
        return None
    try:
        session = stripe.checkout.Session.retrieve(session_id)
        payment_ok = _field(session, "payment_status") in ("paid", "no_payment_required")
        status_ok = _field(session, "status") in ("complete", "open")
        if not (payment_ok and status_ok):
            return None

        details = _field(session, "customer_details")
        email = (_field(details, "email") or _field(session, "customer_email") or "").strip().lower()
        return email or "subscriber@siteradar.uk"
    except Exception:
        return None


def _has_active_subscription(email: str) -> tuple[bool, str]:
    """Checks Stripe Customers & Subscriptions for an active or trialing subscription."""
    clean_email = (email or "").strip().lower()
    if not clean_email:
        return False, "Please enter an email address."

    if not _configure_stripe():
        return False, "Stripe API key is not configured in Streamlit Secrets."

    try:
        customers = stripe.Customer.list(email=clean_email, limit=10)
        customer_list = _field(customers, "data", []) or []

        for cust in customer_list:
            cust_id = _field(cust, "id")
            if not cust_id:
                continue
            subs = stripe.Subscription.list(customer=cust_id, status="all", limit=20)
            for sub in _field(subs, "data", []) or []:
                if _field(sub, "status") in ("active", "trialing"):
                    return True, ""

        # Fallback: check active/trialing subscriptions directly if customer object wasn't matched
        for status_name in ("active", "trialing"):
            direct_subs = stripe.Subscription.list(status=status_name, limit=50)
            for sub in _field(direct_subs, "data", []) or []:
                sub_cust = _field(sub, "customer")
                if isinstance(sub_cust, str):
                    try:
                        c_obj = stripe.Customer.retrieve(sub_cust)
                        if (_field(c_obj, "email") or "").strip().lower() == clean_email:
                            return True, ""
                    except Exception:
                        pass

        return False, "No active or trialing SiteRadar Pro subscription was found for that email."
    except Exception as exc:
        return False, f"Could not verify subscription with Stripe: {exc}"


def _is_valid_admin(email: str, password: str) -> bool:
    """Checks admin credentials using constant-time comparison."""
    admin_email = _get_secret("ADMIN_EMAIL", "").lower()
    admin_password = _get_secret("ADMIN_PASSWORD", "")
    if not admin_email or not admin_password:
        return False
    email_match = hmac.compare_digest((email or "").strip().lower(), admin_email)
    pass_match = hmac.compare_digest(password or "", admin_password)
    return email_match and pass_match


def _render_subscribe_cta(payment_url: str) -> None:
    """Renders a top-level external link button so Stripe Checkout never loads inside an iframe."""
    st.link_button(
        "Subscribe Now — £49.99 / month",
        url=payment_url,
        type="primary",
        use_container_width=True,
    )
    st.caption(f"Opens Stripe Checkout in a new tab (`{payment_url}`).")


def require_subscription() -> str:
    """
    Enforces subscription or admin access before rendering protected app content.
    Returns the verified user's email when authorized, or calls st.stop() when locked.
    """
    if "verified_user" not in st.session_state:
        st.session_state["verified_user"] = None
    if "is_admin" not in st.session_state:
        st.session_state["is_admin"] = False

    # 1. Check Stripe Checkout redirect query param (?session_id=cs_live_...)
    session_id = st.query_params.get("session_id")
    if isinstance(session_id, list):
        session_id = session_id[0] if session_id else ""
    session_id = (session_id or "").strip()

    if session_id and not st.session_state["verified_user"]:
        verified_email = _verify_checkout_session(session_id)
        if verified_email:
            st.session_state["verified_user"] = verified_email
            st.session_state["is_admin"] = False
            st.query_params.clear()
            st.rerun()

    # 2. If already verified in this session, show Manage/Cancel + Sign Out in sidebar
    if st.session_state["verified_user"]:
        with st.sidebar:
            portal_url = _get_portal_link()
            if portal_url:
                st.link_button(
                    "⚙️ Manage / Cancel Subscription",
                    url=portal_url,
                    use_container_width=True,
                )
            if st.button("🔒 Lock / Sign Out", use_container_width=True):
                st.session_state["verified_user"] = None
                st.session_state["is_admin"] = False
                st.rerun()
        return st.session_state["verified_user"]

    # 3. Render Paywall Gate
    payment_url = _get_payment_link()

    st.markdown("### 🔐 SiteRadar Pro Access Required")
    st.write(
        "Subscribe for **£49.99/month** to unlock live UK planning leads across 33 territories, "
        "the architect leaderboard, interactive maps, and automated Excel & Word outreach packs."
    )

    col_sub, col_login = st.columns([1, 1], gap="large")

    with col_sub:
        st.markdown("#### New Subscribers")
        st.write(
            "Start your monthly subscription via Stripe Checkout. After payment, return to this app "
            "and enter your checkout email to unlock."
        )
        _render_subscribe_cta(payment_url)

    with col_login:
        st.markdown("#### Existing Subscriber or Admin Login")
        with st.form("paywall_login_form", clear_on_submit=False):
            email_input = st.text_input("Billing or Admin Email", placeholder="name@company.co.uk")
            password_input = st.text_input("Admin Password (leave blank for subscribers)", type="password")
            submitted = st.form_submit_button("Unlock Full Access", use_container_width=True)

        if submitted:
            if password_input:
                if _is_valid_admin(email_input, password_input):
                    st.session_state["verified_user"] = email_input.strip().lower()
                    st.session_state["is_admin"] = True
                    st.rerun()
                else:
                    st.error("Invalid admin email or password.")
            else:
                ok, reason = _has_active_subscription(email_input)
                if ok:
                    st.session_state["verified_user"] = email_input.strip().lower()
                    st.session_state["is_admin"] = False
                    st.rerun()
                else:
                    st.warning(reason)

    st.stop()
    return ""
