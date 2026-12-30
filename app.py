
import os
import io
import time
import tempfile
import base64
from datetime import datetime, timezone

import pandas as pd
import streamlit as st
import stripe
from dotenv import load_dotenv
from pydantic import BaseModel, Field
from google import genai
from google.genai import types
from supabase import create_client
from openpyxl.utils import get_column_letter

load_dotenv()

API_KEY = os.getenv("GEMINI_API_KEY") or st.secrets.get("GEMINI_API_KEY")
VIP_PASSCODE = os.getenv("VIP_PASSCODE") or st.secrets.get("VIP_PASSCODE")

SUPABASE_URL = st.secrets.get("SUPABASE_URL")
SUPABASE_SECRET_KEY = st.secrets.get("SUPABASE_SECRET_KEY")

STRIPE_SECRET_KEY = st.secrets.get("STRIPE_SECRET_KEY")
STRIPE_CHECKOUT_ENABLED = st.secrets.get("STRIPE_CHECKOUT_ENABLED", False)

STRIPE_PRICE_ID = "price_1Us9mHCS5OZJaAiAY5Std03y"
STRIPE_CUSTOMER_PORTAL_URL = "https://billing.stripe.com/p/login/5kQ28q8teeHz6j38epfYY00"
APP_URL = "https://receipt-to-excel.streamlit.app/"

FREE_DAILY_BATCHES = 2
PRO_DAILY_BATCHES = 30
FREE_FILES_PER_BATCH = 3
PRO_FILES_PER_BATCH = 25

MAX_FILE_SIZE_MB = 10
MAX_BATCH_SIZE_MB = 50

APP_ID = "receipt"

st.set_page_config(
    page_title="Receipt & Invoice → Excel | Vantage Studio",
    page_icon="🧾",
    layout="centered",
    initial_sidebar_state="collapsed"
)

st.markdown("""
<style>
    :root {
        --vantage-purple: #9565f5;
        --vantage-purple-dark: #7545d6;
        --vantage-bg: #11100f;
        --vantage-card: #1b1a19;
        --vantage-border: #35312f;
        --vantage-text: #f4f1f8;
        --vantage-muted: #a39da8;
    }

    .stApp {
        background: var(--vantage-bg);
        color: var(--vantage-text);
    }

    [data-testid="stHeader"],
    [data-testid="stAppViewContainer"] {
        background: transparent;
    }

    .block-container {
        max-width: 850px;
        padding-top: 2.5rem;
        padding-bottom: 3rem;
    }

    h1, h2, h3 {
        color: var(--vantage-text) !important;
        letter-spacing: -0.7px;
    }

    p, label, .stCaption {
        color: var(--vantage-muted);
    }

    .brand-header {
        display: flex;
        align-items: center;
        gap: 11px;
        margin-bottom: 35px;
    }

    .brand-header img {
        width: 38px;
        height: 38px;
        object-fit: contain;
    }

    .brand-name {
        font-size: 17px;
        font-weight: 800;
        letter-spacing: -0.4px;
        color: #f4f1f8;
    }

    .app-heading {
        font-size: 2.15rem;
        font-weight: 800;
        letter-spacing: -1.2px;
        margin-bottom: 7px;
        color: #f4f1f8;
    }

    .app-description {
        color: #a39da8;
        font-size: 0.92rem;
        line-height: 1.6;
        margin-bottom: 23px;
    }

    .upgrade-card {
        background: #1b1a19;
        border: 1px solid #35312f;
        border-radius: 14px;
        padding: 22px;
        height: 100%;
    }

    .upgrade-card.pro {
        border-color: #9565f5;
        background: linear-gradient(145deg, #211b30, #1b1a19);
    }

    .upgrade-price {
        font-size: 2rem;
        font-weight: 800;
        color: #f4f1f8;
        margin: 8px 0 15px;
    }

    .upgrade-muted {
        color: #a39da8;
        font-size: 0.88rem;
        line-height: 1.6;
    }

    .subscription-note {
        color: #928b99;
        font-size: 0.76rem;
        line-height: 1.5;
        text-align: center;
        margin-top: 10px;
        margin-bottom: 12px;
    }

    .pro-status-card {
        background: linear-gradient(
            115deg,
            rgba(117, 69, 214, 0.17),
            rgba(27, 26, 25, 0.98) 75%
        );
        border: 1px solid rgba(149, 101, 245, 0.48);
        border-radius: 12px;
        padding: 15px 17px;
        margin: 10px 0 16px;
    }

    .pro-status-title {
        color: #c5aaff;
        font-size: 0.78rem;
        font-weight: 800;
        letter-spacing: 0.8px;
    }

    .pro-status-subtitle {
        color: #b8afc4;
        font-size: 0.85rem;
        margin-top: 5px;
    }

    .pro-badge {
        display: inline-flex;
        align-items: center;
        gap: 6px;
        background: rgba(149, 101, 245, 0.13);
        border: 1px solid rgba(149, 101, 245, 0.55);
        color: #c5aaff;
        border-radius: 999px;
        padding: 7px 12px;
        font-size: 0.78rem;
        font-weight: 750;
        letter-spacing: 0.35px;
    }

    [data-testid="stFileUploader"] {
        background: #1b1a19;
        border: 1px solid #3a343e;
        border-radius: 13px;
        padding: 12px;
    }

    [data-testid="stFileUploader"]:hover {
        border-color: var(--vantage-purple);
    }

    [data-testid="stFileUploaderDropzone"] {
        background: #211f20;
        border: 1px dashed #51445e;
        border-radius: 10px;
    }

    [data-testid="stFileUploaderDropzone"]:hover {
        border-color: var(--vantage-purple);
    }

    [data-testid="stFileUploaderDropzoneInstructions"] {
        color: #c8c0d0;
    }

    .stButton > button,
    .stDownloadButton > button,
    [data-testid="stLinkButton"] a {
        border-radius: 9px;
        font-weight: 650;
        transition: 0.2s ease;
    }

    .stButton > button,
    .stDownloadButton > button,
    [data-testid="stLinkButton"] a {
        background: var(--vantage-purple-dark);
        color: white !important;
        border: 1px solid var(--vantage-purple-dark);
    }

    .stButton > button:hover,
    .stDownloadButton > button:hover,
    [data-testid="stLinkButton"] a:hover {
        background: var(--vantage-purple);
        border-color: var(--vantage-purple);
        color: white !important;
    }

    .stButton > button p,
    .stButton > button span,
    .stDownloadButton > button p,
    .stDownloadButton > button span {
        color: white !important;
    }

    [data-testid="stLinkButton"] a,
    [data-testid="stLinkButton"] a *,
    [data-testid="stLinkButton"] a p,
    [data-testid="stLinkButton"] a span {
        color: #ffffff !important;
        opacity: 1 !important;
        filter: none !important;
        font-weight: 700 !important;
    }

    [data-testid="stLinkButton"] a {
        background: #7545d6 !important;
        border-color: #7545d6 !important;
    }

    [data-testid="stLinkButton"] a:hover {
        background: #9565f5 !important;
        border-color: #9565f5 !important;
    }

    [data-testid="stMetric"] {
        background: #1b1a19;
        border: 1px solid var(--vantage-border);
        border-radius: 12px;
        padding: 15px 17px;
    }

    [data-testid="stMetricLabel"] {
        color: #aaa1b2;
    }

    [data-testid="stMetricValue"] {
        color: #f4f1f8;
    }

    [data-testid="stDataFrame"],
    [data-testid="stDataEditor"] {
        border: 1px solid var(--vantage-border);
        border-radius: 10px;
        overflow: hidden;
    }

    [data-testid="stAlert"] {
        border-radius: 10px;
    }

    [data-testid="stProgressBar"] > div > div {
        background-color: var(--vantage-purple);
    }

    .stTextInput input {
        background: #211f20;
        border: 1px solid var(--vantage-border);
        color: white;
        border-radius: 8px;
    }

    div[data-baseweb="popover"] {
        background: #211f20;
    }

    hr {
        border-color: #35312f;
    }

    [data-testid="stSidebar"] {
        background: #171514;
    }

    .st-key-login-card {
        border: 1px solid rgba(149, 101, 245, 0.72);
        border-radius: 16px;
        padding: 1.15rem 1.25rem 0.85rem;
        background: linear-gradient(
            135deg,
            rgba(79, 48, 126, 0.25),
            rgba(27, 26, 25, 0.98) 65%
        );
        box-shadow:
            0 0 18px rgba(149, 101, 245, 0.16),
            0 0 38px rgba(149, 101, 245, 0.08);
        animation: vantage-login-glow 3.2s ease-in-out infinite;
    }

    .st-key-login-card [data-testid="stVerticalBlockBorderWrapper"] {
        border: none !important;
        background: transparent !important;
    }

    .st-key-login-card .stButton > button {
        background: linear-gradient(100deg, #7545d6, #9565f5) !important;
        border: 1px solid #a783ff !important;
        box-shadow: 0 0 13px rgba(149, 101, 245, 0.28);
        font-weight: 750;
        min-height: 2.8rem;
        transition: all 0.2s ease;
    }

    .st-key-login-card .stButton > button:hover {
        background: linear-gradient(100deg, #8755e8, #a77cff) !important;
        border-color: #c0a5ff !important;
        box-shadow: 0 0 20px rgba(149, 101, 245, 0.48);
        transform: translateY(-1px);
    }

    @keyframes vantage-login-glow {
        0%, 100% {
            box-shadow:
                0 0 15px rgba(149, 101, 245, 0.13),
                0 0 30px rgba(149, 101, 245, 0.06);
            border-color: rgba(149, 101, 245, 0.58);
        }

        50% {
            box-shadow:
                0 0 23px rgba(149, 101, 245, 0.25),
                0 0 46px rgba(149, 101, 245, 0.11);
            border-color: rgba(177, 145, 255, 0.88);
        }
    }

    @media (prefers-reduced-motion: reduce) {
        .st-key-login-card {
            animation: none;
        }
    }

    @media (max-width: 650px) {
        .block-container {
            padding-top: 1.5rem;
        }

        .app-heading {
            font-size: 1.75rem;
        }

        .brand-header {
            margin-bottom: 27px;
        }
    }
</style>
""", unsafe_allow_html=True)

logo_path = "vantage-studio-v-logo.png"

if os.path.exists(logo_path):
    with open(logo_path, "rb") as logo_file:
        logo_data = base64.b64encode(logo_file.read()).decode()

    st.markdown(f"""
    <div class="brand-header">
        <img src="data:image/png;base64,{logo_data}">
        <span class="brand-name">VANTAGE STUDIO</span>
    </div>
    """, unsafe_allow_html=True)
else:
    st.markdown("""
    <div class="brand-header">
        <span style="font-size:30px;font-weight:900;color:#9565f5;">V</span>
        <span class="brand-name">VANTAGE STUDIO</span>
    </div>
    """, unsafe_allow_html=True)

if not SUPABASE_URL or not SUPABASE_SECRET_KEY:
    st.error(
        "Supabase configuration is incomplete. "
        "Add SUPABASE_URL and SUPABASE_SECRET_KEY to Streamlit Secrets."
    )
    st.stop()

try:
    supabase = create_client(SUPABASE_URL, SUPABASE_SECRET_KEY)
except Exception as e:
    st.error(
        f"Could not connect to Supabase: "
        f"{type(e).__name__}: {str(e)[:250]}"
    )
    st.stop()


def get_google_user_id():
    if not st.user.is_logged_in:
        return None

    try:
        expires_at = int(st.user.get("exp", 0))

        if expires_at and expires_at <= int(time.time()):
            st.logout()
            return None

        if st.user.get("email_verified") is not True:
            return None

        subject = st.user.get("sub")
        return str(subject) if subject else None

    except Exception:
        return None


google_user_id = get_google_user_id()
is_authenticated = google_user_id is not None


def get_daily_usage(user_id):
    response = supabase.rpc(
        "get_google_daily_usage",
        {"p_user_id": user_id, "p_app_id": APP_ID}
    ).execute()

    result = response.data

    if not result:
        raise RuntimeError("Supabase did not return a usage result.")

    return result[0] if isinstance(result, list) else result


def consume_daily_batch(user_id):
    response = supabase.rpc(
        "consume_google_daily_usage",
        {"p_user_id": user_id, "p_app_id": APP_ID}
    ).execute()

    result = response.data

    if not result:
        raise RuntimeError("Supabase did not return a usage result.")

    return result[0] if isinstance(result, list) else result


def stripe_period_end(subscription):
    if hasattr(subscription, "to_dict"):
        subscription = subscription.to_dict()

    if not isinstance(subscription, dict):
        return None

    period_end = subscription.get("current_period_end")

    if not period_end:
        items = (
            subscription.get("items") or {}
        ).get("data") or []

        item_ends = [
            item.get("current_period_end")
            for item in items
            if isinstance(item, dict) and item.get("current_period_end")
        ]

        period_end = max(item_ends) if item_ends else None

    if not period_end:
        return None

    try:
        return datetime.fromtimestamp(
            int(period_end),
            tz=timezone.utc
        ).isoformat()
    except (ValueError, TypeError, OverflowError, OSError):
        return None


def get_pro_entitlement(user_id):
    response = (
        supabase.table("google_app_entitlements")
        .select("subscription_status, current_period_end")
        .eq("user_id", user_id)
        .eq("app_id", APP_ID)
        .limit(1)
        .execute()
    )

    if not response.data:
        return False

    entitlement = response.data[0]

    if entitlement.get("subscription_status") not in ("active", "trialing"):
        return False

    period_end = entitlement.get("current_period_end")

    if period_end:
        try:
            end_date = datetime.fromisoformat(
                period_end.replace("Z", "+00:00")
            )

            if end_date <= datetime.now(timezone.utc):
                return False

        except (ValueError, TypeError, AttributeError):
            return False

    return True


def sync_checkout_session(session_id, signed_in_user_id):
    if not STRIPE_SECRET_KEY:
        raise RuntimeError(
            "Stripe is not configured in Streamlit Secrets."
        )

    stripe.api_key = STRIPE_SECRET_KEY

    session = stripe.checkout.Session.retrieve(
        session_id,
        expand=["subscription", "line_items"]
    ).to_dict()

    session_metadata = session.get("metadata") or {}
    session_user_id = session.get("client_reference_id")
    metadata_user_id = session_metadata.get("user_id")
    metadata_app_id = session_metadata.get("app_id")

    if session.get("mode") != "subscription":
        raise ValueError(
            "This Checkout Session is not a subscription."
        )

    if session.get("status") != "complete":
        raise ValueError(
            "Stripe has not marked this Checkout Session complete."
        )

    if (
        session_user_id != signed_in_user_id
        or metadata_user_id != signed_in_user_id
    ):
        raise PermissionError(
            "This purchase belongs to a different Google account."
        )

    if metadata_app_id != APP_ID:
        raise ValueError(
            "This Checkout Session belongs to a different Vantage app."
        )

    subscription_value = session.get("subscription")

    if not subscription_value:
        raise ValueError(
            "Stripe did not attach a subscription to this Checkout Session."
        )

    subscription_id = (
        subscription_value.get("id")
        if isinstance(subscription_value, dict)
        else str(subscription_value)
    )

    subscription = stripe.Subscription.retrieve(
        subscription_id
    ).to_dict()

    subscription_metadata = subscription.get("metadata") or {}

    if subscription_metadata.get("user_id") != signed_in_user_id:
        raise PermissionError(
            "The Stripe subscription is not linked to this Google account."
        )

    if subscription_metadata.get("app_id") != APP_ID:
        raise ValueError(
            "The Stripe subscription belongs to a different Vantage app."
        )

    price_ids = []
    subscription_items = (
        subscription.get("items") or {}
    ).get("data") or []

    for item in subscription_items:
        price = item.get("price") or {}
        price_id = price.get("id")

        if price_id:
            price_ids.append(price_id)

    if STRIPE_PRICE_ID not in price_ids:
        raise ValueError(
            "The subscription price does not match Receipt & Invoice Pro."
        )

    if subscription.get("status") not in ("active", "trialing"):
        raise ValueError(
            f"Stripe subscription status is "
            f"{subscription.get('status')!r}, not active."
        )

    customer_value = subscription.get("customer")

    customer_id = (
        customer_value.get("id")
        if isinstance(customer_value, dict)
        else customer_value
    )

    period_end = stripe_period_end(subscription)

    entitlement = {
        "user_id": signed_in_user_id,
        "app_id": APP_ID,
        "stripe_customer_id": customer_id,
        "stripe_subscription_id": subscription_id,
        "stripe_price_id": STRIPE_PRICE_ID,
        "subscription_status": subscription.get("status"),
        "current_period_end": period_end,
        "updated_at": datetime.now(timezone.utc).isoformat()
    }

    result = supabase.table(
        "google_app_entitlements"
    ).upsert(
        entitlement,
        on_conflict="user_id,app_id"
    ).execute()

    if not result.data:
        check = get_pro_entitlement(signed_in_user_id)

        if not check:
            raise RuntimeError(
                "Supabase did not confirm the saved Pro entitlement."
            )

    return True


def create_checkout_session(user_id):
    if not STRIPE_SECRET_KEY:
        raise RuntimeError(
            "Stripe is not configured in Streamlit Secrets."
        )

    stripe.api_key = STRIPE_SECRET_KEY

    session = stripe.checkout.Session.create(
        mode="subscription",
        allow_promotion_codes=True,
        line_items=[
            {"price": STRIPE_PRICE_ID, "quantity": 1}
        ],
        client_reference_id=user_id,
        metadata={
            "user_id": user_id,
            "app_id": APP_ID
        },
        subscription_data={
            "metadata": {
                "user_id": user_id,
                "app_id": APP_ID
            }
        },
        success_url=(
            APP_URL
            + "?payment=success&session_id={CHECKOUT_SESSION_ID}"
        ),
        cancel_url=APP_URL + "?page=upgrade&payment=cancelled"
    )

    if not session.url:
        raise RuntimeError(
            "Stripe did not return a Checkout URL."
        )

    return session.url


payment_status = st.query_params.get("payment")
checkout_session_id = st.query_params.get("session_id")

sync_error = None
sync_completed = False

if payment_status == "success" and checkout_session_id and is_authenticated:
    try:
        sync_completed = sync_checkout_session(
            checkout_session_id,
            google_user_id
        )

        st.session_state["receipt_checkout_synced_session"] = (
            checkout_session_id
        )

        st.query_params.pop("session_id", None)

    except Exception as e:
        sync_error = (
            f"{type(e).__name__}: {str(e)[:240]}"
        )


is_vip = False
is_pro = False

if is_authenticated:
    try:
        is_pro = get_pro_entitlement(google_user_id)

    except Exception as e:
        st.error(
            "Couldn't verify your subscription status. "
            f"{type(e).__name__}: {str(e)[:180]}"
        )
        st.stop()


if payment_status == "cancelled":
    st.session_state.pop("receipt_checkout_url", None)
    st.session_state.pop("receipt_checkout_user", None)
    st.info("Checkout was cancelled. No subscription was started.")

elif payment_status == "success":
    st.session_state.pop("receipt_checkout_url", None)
    st.session_state.pop("receipt_checkout_user", None)

    if not is_authenticated:
        st.info(
            "Your checkout is complete. Sign in with the same Google "
            "account used before checkout to verify and activate Pro."
        )

    elif sync_error:
        st.error(
            "Stripe checkout returned, but Pro could not be verified: "
            + sync_error
        )

        st.caption(
            "Do not purchase again. Check the Stripe subscription "
            "and webhook delivery before retrying."
        )

    elif checkout_session_id and not is_pro:
        st.warning(
            "Stripe returned the session, but the entitlement has not "
            "yet been confirmed. Keep this page open and check the "
            "subscription status."
        )

    elif not checkout_session_id and not is_pro:
        st.warning(
            "The Checkout Session ID is missing. Your subscription "
            "may still be recoverable through the Stripe webhook."
        )


if st.query_params.get("page") == "upgrade":
    st.markdown("""
    <div style="text-align:center;margin-top:15px;">
        <div style="color:#9565f5;font-weight:750;letter-spacing:1px;">
            VANTAGE STUDIO
        </div>
        <h1 style="font-size:2.2rem;margin-bottom:5px;">
            Receipt & Invoice → Excel Pro
        </h1>
        <p style="color:#a39da8;">
            More capacity for larger expense workflows.
        </p>
    </div>
    """, unsafe_allow_html=True)

    st.divider()

    free_col, pro_col = st.columns(2, gap="medium")

    with free_col:
        st.markdown("""
        <div class="upgrade-card">
            <h3>Free</h3>
            <div class="upgrade-price">
                $0
                <span style="font-size:14px;font-weight:400;">
                    / month
                </span>
            </div>
            <p class="upgrade-muted">
                Everything you need for everyday receipt and invoice extraction.
            </p>
            <hr>
            <p>✓ 2 batches per day</p>
            <p>✓ Up to 3 files per batch</p>
            <p>✓ Editable spreadsheet results</p>
            <p>✓ Excel and CSV exports</p>
            <p>✓ Expense and tax summaries</p>
        </div>
        """, unsafe_allow_html=True)

    with pro_col:
        st.markdown("""
        <div class="upgrade-card pro">
            <div style="color:#b99aff;font-weight:750;font-size:12px;">
                VANTAGE PRO
            </div>
            <h3>Pro</h3>
            <div class="upgrade-price">
                $4.99
                <span style="font-size:14px;font-weight:400;">
                    / month
                </span>
            </div>
            <p class="upgrade-muted">
                More capacity for larger expense workflows.
            </p>
            <hr>
            <p>✦ Up to 30 batches per day</p>
            <p>✦ Up to 25 files per batch</p>
            <p>✦ Larger batch processing</p>
            <p>✦ All spreadsheet editing and export tools</p>
        </div>
        """, unsafe_allow_html=True)

    st.markdown("""
    <div class="subscription-note">
        Renews monthly until canceled. Cancel anytime; access
        continues through the end of your billing period.
        Refunds are subject to our refund policy and applicable law.
    </div>
    """, unsafe_allow_html=True)

    if is_pro:
        st.markdown("""
        <div class="pro-status-card">
            <div class="pro-status-title">✦ PRO ACTIVE</div>
            <div style="color:#f4f1f8;font-weight:700;margin-top:5px;">
                You're all set.
            </div>
            <div class="pro-status-subtitle">
                Your Receipt & Invoice Pro subscription is active.
            </div>
        </div>
        """, unsafe_allow_html=True)

        st.link_button(
            "Manage Subscription",
            STRIPE_CUSTOMER_PORTAL_URL,
            use_container_width=True
        )

    elif not is_authenticated:
        st.warning("Sign in with Google before subscribing.")

        st.button(
            "Continue with Google",
            type="primary",
            use_container_width=True,
            on_click=st.login
        )

    elif not STRIPE_CHECKOUT_ENABLED:
        st.info(
            "Pro checkout is being prepared and is not accepting payments yet."
        )

    elif not STRIPE_SECRET_KEY:
        st.error(
            "Stripe is not configured. Please try again later."
        )

    elif payment_status == "success":
        st.info(
            "We're verifying your Stripe subscription. Pro will only "
            "activate after Stripe confirms the matching Google account "
            "and product."
        )

    else:
        checkout_user = st.session_state.get(
            "receipt_checkout_user"
        )

        checkout_url = st.session_state.get(
            "receipt_checkout_url"
        )

        if checkout_user != google_user_id:
            checkout_url = None
            st.session_state.pop("receipt_checkout_url", None)

        if not checkout_url:
            try:
                with st.spinner("Loading secure Stripe Checkout..."):
                    checkout_url = create_checkout_session(
                        google_user_id
                    )

                st.session_state["receipt_checkout_url"] = checkout_url
                st.session_state["receipt_checkout_user"] = google_user_id

            except Exception as e:
                st.error(
                    "Couldn't prepare Stripe Checkout. "
                    f"{type(e).__name__}: {str(e)[:200]}"
                )
                checkout_url = None

        if checkout_url:
            st.link_button(
                "Upgrade to Pro — $4.99/month",
                checkout_url,
                type="primary",
                use_container_width=True
            )

    if st.button(
        "← Back to Receipt & Invoice → Excel",
        use_container_width=True
    ):
        st.query_params.clear()
        st.session_state.pop("receipt_checkout_url", None)
        st.session_state.pop("receipt_checkout_user", None)
        st.rerun()

    st.stop()


with st.sidebar:
    if is_pro:
        st.markdown(
            '<div class="pro-badge">✦ PRO ACTIVE</div>',
            unsafe_allow_html=True
        )

    elif st.button(
        "✦ Explore Receipt & Invoice Pro",
        use_container_width=True
    ):
        st.query_params["page"] = "upgrade"
        st.rerun()

    st.divider()

    if is_authenticated:
        st.caption(
            f"Signed in as {st.user.get('email', 'Google account')}"
        )

        if st.button("Sign out", use_container_width=True):
            st.logout()

    with st.expander("Admin Access"):
        vip_code = st.text_input("Passcode", type="password")


is_vip = (
    bool(VIP_PASSCODE and vip_code == VIP_PASSCODE)
    if "vip_code" in locals()
    else False
)


class ReceiptData(BaseModel):
    date: str = Field(
        description="Date on receipt/invoice in YYYY-MM-DD format, or 'Unknown'"
    )
    vendor: str = Field(
        description="Store, company, or merchant name"
    )
    category: str = Field(
        description=(
            "Business expense category: Meals, Travel, Office Supplies, "
            "Software, Utilities, Equipment, or Other"
        )
    )
    tax: float = Field(
        description="Tax amount as a number (0.0 if none listed)"
    )
    total: float = Field(
        description="Final total paid as a number"
    )
    notes: str = Field(
        description="Brief 3-5 word summary of what was bought"
    )


def to_excel_bytes(df):
    output = io.BytesIO()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(
            writer,
            index=False,
            sheet_name="Expenses"
        )

        worksheet = writer.sheets["Expenses"]

        for col_idx, col in enumerate(
            worksheet.columns,
            start=1
        ):
            max_len = max(
                len(str(cell.value or ""))
                for cell in col
            ) + 4

            column_letter = get_column_letter(col_idx)

            worksheet.column_dimensions[
                column_letter
            ].width = min(max_len, 40)

    return output.getvalue()


st.markdown("""
<div class="app-heading">
    🧾 Receipt & Invoice → Excel
</div>
<div class="app-description">
    Upload messy receipt photos or PDF invoices and extract them into a clean,
    tax-ready Excel spreadsheet in seconds.
</div>
""", unsafe_allow_html=True)


if not is_pro:
    if st.button(
        "✦ Explore Receipt & Invoice Pro — $4.99/month",
        type="primary",
        use_container_width=True
    ):
        st.query_params["page"] = "upgrade"
        st.rerun()


if not is_authenticated and not is_vip:
    with st.container(border=True, key="login-card"):
        st.markdown("### Save your daily usage")

        st.caption(
            "Sign in with Google to keep your free daily batches "
            "connected to your account."
        )

        st.button(
            "Continue with Google",
            type="primary",
            use_container_width=True,
            on_click=st.login
        )

        st.caption(
            "You can upload files below. Sign-in is required only "
            "when you start an extraction."
        )

elif is_authenticated:
    if st.session_state.get("login_toast_user") != google_user_id:
        st.toast(
            "Receipt & Invoice Pro is active."
            if is_pro
            else "You're signed in. Your daily usage is saved.",
            icon="✨" if is_pro else "✅"
        )

        st.session_state["login_toast_user"] = google_user_id


if is_vip:
    st.success(
        "👑 **VIP MODE ACTIVE** — Unlimited batch extractions unlocked"
    )

elif is_authenticated:
    try:
        usage = get_daily_usage(google_user_id)

        used = int(usage["used"])
        daily_limit = int(usage["daily_limit"])
        remaining = max(0, daily_limit - used)

        plan_name = "Pro" if is_pro else "Free"

        if is_pro:
            st.components.v1.html(
                f"""
                <style>
                    * {{
                        box-sizing: border-box;
                    }}

                    html, body {{
                        margin: 0;
                        padding: 0;
                        background: transparent;
                        font-family: sans-serif;
                    }}

                    .pro-status-card {{
                        width: 100%;
                        display: flex;
                        justify-content: space-between;
                        align-items: center;
                        gap: 20px;
                        background: linear-gradient(
                            115deg,
                            rgba(117, 69, 214, 0.17),
                            rgba(27, 26, 25, 0.98) 75%
                        );
                        border: 1px solid rgba(149, 101, 245, 0.48);
                        border-radius: 12px;
                        padding: 16px 18px;
                        color: #f4f1f8;
                    }}

                    .pro-status-left {{
                        display: flex;
                        flex-direction: column;
                        align-items: flex-start;
                        justify-content: center;
                        min-width: 0;
                        flex: 1;
                    }}

                    .pro-status-title {{
                        color: #c5aaff;
                        font-size: 0.78rem;
                        font-weight: 800;
                        letter-spacing: 0.8px;
                        line-height: 1.3;
                    }}

                    .pro-usage {{
                        color: #f4f1f8;
                        font-size: 1.08rem;
                        font-weight: 750;
                        line-height: 1.35;
                        margin-top: 5px;
                    }}

                    .pro-subtitle {{
                        color: #b8afc4;
                        font-size: 0.78rem;
                        line-height: 1.4;
                        margin-top: 4px;
                    }}

                    .pro-status-right {{
                        display: flex;
                        flex-direction: column;
                        align-items: flex-end;
                        justify-content: center;
                        gap: 8px;
                        flex-shrink: 0;
                    }}

                    .manage-subscription {{
                        display: inline-flex;
                        align-items: center;
                        justify-content: center;
                        white-space: nowrap;
                        text-decoration: none;
                        background: #211f20;
                        border: 1px solid #49434d;
                        border-radius: 999px;
                        color: #c8bdd5;
                        padding: 7px 12px;
                        font-size: 0.75rem;
                        font-weight: 650;
                        line-height: 1.2;
                        transition: 0.2s ease;
                    }}

                    .manage-subscription:hover {{
                        background: #29252d;
                        border-color: #655875;
                        color: #e0d6ed;
                    }}

                    .pro-reset-note {{
                        color: #a39da8;
                        font-size: 0.69rem;
                        line-height: 1.3;
                        white-space: nowrap;
                        text-align: right;
                    }}

                    #vantage-pro-countdown {{
                        color: #d7c4ff;
                        font-weight: 700;
                        font-variant-numeric: tabular-nums;
                        letter-spacing: 0.2px;
                    }}

                    @media (max-width: 560px) {{
                        .pro-status-card {{
                            gap: 10px;
                            padding: 14px 12px;
                        }}

                        .pro-status-title {{
                            font-size: 0.69rem;
                        }}

                        .pro-usage {{
                            font-size: 0.92rem;
                        }}

                        .pro-subtitle {{
                            font-size: 0.68rem;
                        }}

                        .pro-status-right {{
                            gap: 7px;
                        }}

                        .manage-subscription {{
                            padding: 6px 9px;
                            font-size: 0.67rem;
                        }}

                        .pro-reset-note {{
                            font-size: 0.59rem;
                        }}
                    }}
                </style>

                <div class="pro-status-card">
                    <div class="pro-status-left">
                        <div class="pro-status-title">
                            ✦ RECIEPT/INVOICE TO EXCEL PRO ACTIVE
                        </div>

                        <div class="pro-usage">
                            {used} / {daily_limit} batches used today
                        </div>

                        <div class="pro-subtitle">
                            {remaining} daily batches remaining ·
                            Up to {PRO_FILES_PER_BATCH} files per batch
                        </div>
                    </div>

                    <div class="pro-status-right">
                        <a
                            class="manage-subscription"
                            href="{STRIPE_CUSTOMER_PORTAL_URL}"
                            target="_blank"
                            rel="noopener noreferrer"
                        >
                            Manage Subscription
                        </a>

                        <div class="pro-reset-note">
                            Resets in
                            <span id="vantage-pro-countdown">--:--:--</span>
                            · Midnight UTC
                        </div>
                    </div>
                </div>

                <script>
                    function updateProCountdown() {{
                        const now = new Date();

                        const reset = new Date(Date.UTC(
                            now.getUTCFullYear(),
                            now.getUTCMonth(),
                            now.getUTCDate() + 1,
                            0, 0, 0
                        ));

                        let seconds = Math.max(
                            0,
                            Math.floor((reset - now) / 1000)
                        );

                        const hours = Math.floor(seconds / 3600);
                        seconds %= 3600;

                        const minutes = Math.floor(seconds / 60);
                        seconds %= 60;

                        const countdown = document.getElementById(
                            "vantage-pro-countdown"
                        );

                        if (countdown) {{
                            countdown.textContent =
                                String(hours).padStart(2, "0") + ":" +
                                String(minutes).padStart(2, "0") + ":" +
                                String(seconds).padStart(2, "0");
                        }}
                    }}

                    updateProCountdown();
                    setInterval(updateProCountdown, 1000);
                </script>
                """,
                height=112,
                scrolling=False
            )

        else:
            st.info(
                f"⚡ **{plan_name} plan:** "
                f"{used}/{daily_limit} batches used today"
            )

            st.progress(
                min(used / daily_limit, 1.0)
                if daily_limit
                else 0,
                text=(
                    f"{remaining} of {daily_limit} "
                    "daily batches remaining"
                )
            )

            st.markdown("**⏳ Daily limit resets in**")

            st.components.v1.html("""
            <div style="
                color:#f4f1f8;
                font-family:sans-serif;
                font-size:25px;
                font-weight:750;
                letter-spacing:1px;
                padding:2px 0 8px 0;
            ">
                <span id="vantage-countdown">Calculating...</span>
            </div>

            <div style="
                color:#a39da8;
                font-family:sans-serif;
                font-size:12px;
            ">
                Resets at midnight UTC
            </div>

            <script>
            function updateCountdown() {
                const now = new Date();

                const reset = new Date(Date.UTC(
                    now.getUTCFullYear(),
                    now.getUTCMonth(),
                    now.getUTCDate() + 1,
                    0, 0, 0
                ));

                let seconds = Math.max(
                    0,
                    Math.floor((reset - now) / 1000)
                );

                const hours = Math.floor(seconds / 3600);
                seconds %= 3600;

                const minutes = Math.floor(seconds / 60);
                seconds %= 60;

                document.getElementById(
                    "vantage-countdown"
                ).textContent =
                    String(hours).padStart(2, "0") + ":" +
                    String(minutes).padStart(2, "0") + ":" +
                    String(seconds).padStart(2, "0");
            }

            updateCountdown();
            setInterval(updateCountdown, 1000);
            </script>
            """, height=85)

        if remaining == 0:
            st.warning("You've reached today's batch limit.")

    except Exception as e:
        st.warning(
            "Couldn't load your usage information. "
            f"Supabase returned {type(e).__name__}: {str(e)[:180]}"
        )


st.divider()

st.markdown("### Upload receipts and invoices")

current_file_limit = (
    PRO_FILES_PER_BATCH if is_pro else FREE_FILES_PER_BATCH
)

st.caption(
    f"Upload up to {current_file_limit} files per batch "
    f"on your {'Pro' if is_pro else 'Free'} plan. "
    f"Maximum {MAX_FILE_SIZE_MB} MB per file."
)

uploaded_files = st.file_uploader(
    "Drop receipts or invoices (PDF, PNG, JPG)",
    type=["pdf", "png", "jpg", "jpeg"],
    accept_multiple_files=True,
    max_upload_size=MAX_FILE_SIZE_MB
)


if uploaded_files:
    total_upload_bytes = sum(file.size for file in uploaded_files)
    max_batch_bytes = MAX_BATCH_SIZE_MB * 1024 * 1024

    if total_upload_bytes > max_batch_bytes:
        st.error(
            f"Your selected files total "
            f"{total_upload_bytes / (1024 * 1024):.1f} MB. "
            f"The maximum combined batch size is {MAX_BATCH_SIZE_MB} MB. "
            "Remove some files and try again."
        )
        st.stop()

    if not API_KEY:
        st.error(
            "Missing GEMINI_API_KEY! "
            "Add it to your .env file or Streamlit Secrets."
        )
        st.stop()

    if not is_vip and len(uploaded_files) > current_file_limit:
        st.warning(
            f"Your {'Pro' if is_pro else 'Free'} plan allows up to "
            f"{current_file_limit} files per batch. "
            "Remove some files or explore Pro for a larger batch."
        )
        st.stop()

    if "export_fmt" not in st.session_state:
        st.session_state["export_fmt"] = "Excel (.xlsx)"

    if "extracted_df" in st.session_state:
        col_gen, col_dl, col_arrow = st.columns(
            [1.6, 1.5, 0.35],
            gap="small"
        )
    else:
        col_gen = st.container()

    with col_gen:
        extract_clicked = st.button(
            f"⚡ Extract {len(uploaded_files)} File(s)",
            type="primary",
            use_container_width=True
        )

    if "extracted_df" in st.session_state:
        df = st.session_state["extracted_df"]
        fmt = st.session_state["export_fmt"]

        if fmt == "Excel (.xlsx)":
            file_bytes = to_excel_bytes(df)
            file_ext = "xlsx"

            mime_type = (
                "application/vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet"
            )
        else:
            file_bytes = df.to_csv(index=False).encode("utf-8")
            file_ext = "csv"
            mime_type = "text/csv"

        with col_dl:
            st.download_button(
                label=f"📥 Download {fmt.split()[0]}",
                data=file_bytes,
                file_name=f"extracted_expenses.{file_ext}",
                mime=mime_type,
                type="primary",
                use_container_width=True
            )

        with col_arrow:
            with st.popover("▾", use_container_width=True):
                chosen = st.radio(
                    "Spreadsheet Format:",
                    ["Excel (.xlsx)", "CSV (.csv)"],
                    captions=[
                        "Auto-formatted columns",
                        "Universal plain spreadsheet"
                    ],
                    index=(
                        0 if fmt == "Excel (.xlsx)" else 1
                    )
                )

                if chosen != fmt:
                    st.session_state["export_fmt"] = chosen
                    st.rerun()

    if extract_clicked:
        if not is_authenticated and not is_vip:
            st.warning(
                "Please sign in with Google before starting an extraction."
            )
            st.stop()

        if not is_vip:
            try:
                usage_result = consume_daily_batch(google_user_id)

                if not usage_result["allowed"]:
                    current_limit = int(
                        usage_result["daily_limit"]
                    )

                    st.warning(
                        f"You've used all {current_limit} "
                        f"{'Pro' if is_pro else 'Free'} batches for today. "
                        "Your limit resets at midnight UTC."
                    )
                    st.stop()

            except Exception as e:
                st.error(
                    "Could not verify your daily usage with Supabase: "
                    f"{type(e).__name__}: {str(e)[:250]}"
                )
                st.stop()

        client = genai.Client(api_key=API_KEY)
        rows = []

        progress = st.progress(
            0,
            text="Starting AI extraction..."
        )

        for idx, file in enumerate(uploaded_files):
            progress.progress(
                idx / len(uploaded_files),
                text=f"Reading {file.name}..."
            )

            suffix = os.path.splitext(file.name)[1].lower()

            mime = (
                "application/pdf"
                if suffix == ".pdf"
                else f"image/{suffix.lstrip('.').replace('jpg', 'jpeg')}"
            )

            gemini_file = None

            with tempfile.NamedTemporaryFile(
                delete=False,
                suffix=suffix
            ) as tmp:
                tmp.write(file.getvalue())
                tmp_path = tmp.name

            try:
                with open(tmp_path, "rb") as f:
                    gemini_file = client.files.upload(
                        file=f,
                        config={"mime_type": mime}
                    )

                response = client.models.generate_content(
                    model="gemini-3.5-flash-lite",
                    contents=[
                        gemini_file,
                        "Extract the expense details from this receipt or invoice accurately."
                    ],
                    config=types.GenerateContentConfig(
                        response_mime_type="application/json",
                        response_schema=ReceiptData
                    )
                )

                data = response.parsed

                if data is None:
                    raise ValueError(
                        "Gemini did not return structured receipt data."
                    )

                rows.append({
                    "Date": data.date,
                    "Vendor": data.vendor,
                    "Category": data.category,
                    "Tax ($)": round(data.tax, 2),
                    "Total ($)": round(data.total, 2),
                    "Notes": data.notes,
                    "Source File": file.name
                })

            except Exception as e:
                rows.append({
                    "Date": "Error",
                    "Vendor": file.name,
                    "Category": "Failed",
                    "Tax ($)": 0.0,
                    "Total ($)": 0.0,
                    "Notes": str(e)[:40],
                    "Source File": file.name
                })

            finally:
                if gemini_file is not None:
                    try:
                        client.files.delete(name=gemini_file.name)
                    except Exception:
                        pass

                if os.path.exists(tmp_path):
                    os.remove(tmp_path)

        progress.progress(
            1.0,
            text="Extraction complete!"
        )

        st.session_state["extracted_df"] = pd.DataFrame(rows)
        st.rerun()


if "extracted_df" in st.session_state:
    df = st.session_state["extracted_df"]

    st.divider()
    st.markdown("### Extraction Summary")

    m1, m2, m3 = st.columns(3)

    m1.metric(
        "Receipts Processed",
        len(df)
    )

    m2.metric(
        "Total Tax",
        f"${df['Tax ($)'].sum():,.2f}"
    )

    m3.metric(
        "Total Expenses",
        f"${df['Total ($)'].sum():,.2f}"
    )

    st.markdown("### Extracted Expenses")

    edited_df = st.data_editor(
        df,
        use_container_width=True,
        hide_index=True
    )

    st.session_state["extracted_df"] = edited_df

    st.caption(
        "💡 Click any cell to edit before downloading. "
        "Verify extracted figures before tax filing."
    )
