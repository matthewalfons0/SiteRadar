import hmac
import streamlit as st
import stripe


def _has_active_subscription(email: str) -> bool:
    """Checks Stripe live API for an active or trialing subscription tied to email."""
    email = email.strip().lower()
    if not email or "@" not in email:
        return False

    customers = stripe.Customer.list(email=email, limit=5)
    for customer in customers.data:
        subs = stripe.Subscription.list(customer=customer.id, status="all", limit=10)
        for sub in subs.data:
            if sub.status in ("active", "trialing"):
                return True
    return False


def _verify_checkout_session(session_id: str) -> str | None:
    """Verifies a Stripe Checkout Session ID on redirect and returns customer email if paid."""
    try:
        session = stripe.checkout.Session.retrieve(session_id)
        if session.payment_status == "paid" and session.status == "complete":
            details = session.get("customer_details") or {}
            return details.get("email")
    except Exception:
        return None
    return None


def _is_valid_admin(email: str, password: str) -> bool:
    """Constant-time check against admin credentials stored in Streamlit Secrets."""
    admin_email = st.secrets.get("ADMIN_EMAIL", "").strip().lower()
    admin_pass = st.secrets.get("ADMIN_PASSWORD", "")
    if not admin_email or not admin_pass:
        return False
    email_ok = hmac.compare_digest(email.strip().lower(), admin_email)
    pass_ok = hmac.compare_digest(password, admin_pass)
    return email_ok and pass_ok


def require_subscription() -> str:
    """Blocks access to everything below this call until a paid subscriber or admin is verified."""
    stripe.api_key = st.secrets["STRIPE_API_KEY"]
    payment_link = st.secrets["STRIPE_PAYMENT_LINK"]

    if "verified_user" not in st.session_state:
        st.session_state["verified_user"] = None
        st.session_state["is_admin"] = False

    # 1. Auto-unlock immediately when redirected back from Stripe Checkout
    session_id = st.query_params.get("session_id")
    if session_id and not st.session_state["verified_user"]:
        verified_email = _verify_checkout_session(session_id)
        if verified_email:
            st.session_state["verified_user"] = verified_email
            st.session_state["is_admin"] = False
            st.query_params.clear()
            st.rerun()

    # 2. If already verified in this browser session, allow full app access
    if st.session_state["verified_user"]:
        with st.sidebar:
            badge = "Admin Access" if st.session_state["is_admin"] else "Active Pro Plan"
            st.success(f"{badge}: {st.session_state['verified_user']}")
            if st.button("Log out"):
                st.session_state["verified_user"] = None
                st.session_state["is_admin"] = False
                st.rerun()
        return st.session_state["verified_user"]

    # 3. Otherwise, show locked paywall + admin bypass and halt page execution
    st.warning(
        "🔒 **SiteRadar Pro Access Required** — Live UK planning tenders, architect leaderboards, "
        "and one-click Excel/Word outreach packs are restricted to active subscribers."
    )

    col1, col2 = st.columns(2)

    with col1:
        st.subheader("New Member — £49.99/mo")
        st.write(
            "Instant access to all 33 UK territories, live planning pipeline values, "
            "branded Excel packs, and print-ready homeowner & architect letters."
        )
        st.link_button("Subscribe Now — £49.99/month", payment_link, type="primary")
        st.caption("Cancel anytime • Support: siteradaruk@gmail.com")

    with col2:
        st.subheader("Member / Admin Login")
        email_input = st.text_input(
            "Billing or Admin Email", placeholder="name@company.co.uk"
        )
        admin_pass_input = st.text_input(
            "Admin Password (leave blank for subscribers)", type="password"
        )

        if st.button("Unlock Full Access"):
            if admin_pass_input:
                if _is_valid_admin(email_input, admin_pass_input):
                    st.session_state["verified_user"] = email_input.strip().lower()
                    st.session_state["is_admin"] = True
                    st.rerun()
                else:
                    st.error("Invalid admin email or password.")
            else:
                with st.spinner("Verifying active subscription with Stripe..."):
                    if _has_active_subscription(email_input):
                        st.session_state["verified_user"] = email_input.strip().lower()
                        st.session_state["is_admin"] = False
                        st.rerun()
                    else:
                        st.error(
                            "No active subscription found for that email. "
                            "Please subscribe on the left or check your Stripe billing email."
                        )

    st.stop()
