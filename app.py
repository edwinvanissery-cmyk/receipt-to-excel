import os
import io
import time
import tempfile
import base64
import json
import hashlib
import html
import zlib
import pandas as pd
import streamlit as st
from dotenv import load_dotenv
from pydantic import BaseModel, Field
from google import genai
from google.genai import types
from supabase import create_client
from supabase.client import ClientOptions
from supabase_auth import SyncSupportedStorage
from streamlit_cookies_controller import CookieController
from cryptography.fernet import Fernet, InvalidToken
from openpyxl.utils import get_column_letter

load_dotenv()

API_KEY = os.getenv("GEMINI_API_KEY") or st.secrets.get("GEMINI_API_KEY")
VIP_PASSCODE = os.getenv("VIP_PASSCODE") or st.secrets.get("VIP_PASSCODE")

SUPABASE_URL = st.secrets.get("SUPABASE_URL")
SUPABASE_KEY = st.secrets.get("SUPABASE_PUBLISHABLE_KEY")
COOKIE_PASSWORD = st.secrets.get("SUPABASE_COOKIE_PASSWORD")

FREE_DAILY_BATCHES = 2
FREE_FILES_PER_BATCH = 3
COOKIE_MAX_AGE = 60 * 60 * 24 * 30
COOKIE_PREFIX = "vantage_receipt_auth_v2_"
APP_URL = "https://receipt-to-excel.streamlit.app/"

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
    [data-testid="stLinkButton"] a,
    .oauth-link {
        background: var(--vantage-purple-dark);
        color: white !important;
        border: 1px solid var(--vantage-purple-dark);
    }

    .stButton > button:hover,
    .stDownloadButton > button:hover,
    [data-testid="stLinkButton"] a:hover,
    .oauth-link:hover {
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

    .oauth-link {
        display: block;
        width: 100%;
        box-sizing: border-box;
        padding: 12px 16px;
        text-align: center;
        border-radius: 9px;
        font-weight: 700;
        text-decoration: none;
        margin-top: 10px;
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


if not SUPABASE_URL or not SUPABASE_KEY or not COOKIE_PASSWORD:
    st.error("Supabase configuration is incomplete. Check your Streamlit Secrets.")
    st.stop()


@st.cache_resource
def get_cookie_cipher(password):
    key = base64.urlsafe_b64encode(
        hashlib.sha256(password.encode("utf-8")).digest()
    )
    return Fernet(key)


cipher = get_cookie_cipher(COOKIE_PASSWORD)

if "cookie_controller_v2" not in st.session_state:
    st.session_state["cookie_controller_v2"] = CookieController(
        key="vantage_receipt_cookies_v2"
    )

cookie_controller = st.session_state["cookie_controller_v2"]


class EncryptedCookieStorage(SyncSupportedStorage):
    def __init__(self, controller, encryption):
        self.controller = controller
        self.encryption = encryption
        self.memory = {}

    def cookie_name(self, key):
        digest = hashlib.sha256(key.encode("utf-8")).hexdigest()[:24]
        return f"{COOKIE_PREFIX}{digest}"

    def safely_remove_cookie(self, name):
        try:
            self.controller.remove(name)
        except KeyError:
            pass

    def get_item(self, key):
        if key in self.memory:
            return self.memory[key]

        name = self.cookie_name(key)

        try:
            stored_value = st.context.cookies.get(name)
        except Exception:
            stored_value = None

        if not stored_value:
            try:
                stored_value = self.controller.get(name)
            except KeyError:
                stored_value = None

        if not stored_value:
            return None

        try:
            decrypted = self.encryption.decrypt(
                stored_value.encode("utf-8")
            )
            value = zlib.decompress(decrypted).decode("utf-8")
            self.memory[key] = value
            return value

        except (
            InvalidToken,
            ValueError,
            TypeError,
            zlib.error,
            UnicodeDecodeError
        ):
            self.safely_remove_cookie(name)
            return None

    def set_item(self, key, value):
        value = str(value)
        self.memory[key] = value

        compressed = zlib.compress(value.encode("utf-8"), level=9)
        encrypted = self.encryption.encrypt(compressed).decode("utf-8")

        self.controller.set(
            self.cookie_name(key),
            encrypted,
            max_age=COOKIE_MAX_AGE,
            path="/",
            secure=True,
            same_site="lax"
        )

    def remove_item(self, key):
        self.memory.pop(key, None)
        self.safely_remove_cookie(self.cookie_name(key))


stage = "Creating Supabase client"

try:
    if "supabase_client_v2" not in st.session_state:
        auth_storage = EncryptedCookieStorage(
            cookie_controller,
            cipher
        )

        st.session_state["supabase_client_v2"] = create_client(
            SUPABASE_URL,
            SUPABASE_KEY,
            options=ClientOptions(
                auto_refresh_token=False,
                persist_session=True,
                storage=auth_storage,
                flow_type="pkce"
            )
        )

    supabase = st.session_state["supabase_client_v2"]

    stage = "Restoring saved authentication session"
    current_session = supabase.auth.get_session()

    auth_error = (
        st.query_params.get("error_description")
        or st.query_params.get("error")
    )

    if auth_error:
        st.session_state.pop("pending_google_oauth_url_v2", None)
        st.error(f"Sign-in failed: {auth_error}")
        st.query_params.clear()

    auth_code = st.query_params.get("code")

    if auth_code:
        stage = "Completing sign-in"
        supabase.auth.exchange_code_for_session(
            {"auth_code": auth_code}
        )
        st.session_state.pop("pending_google_oauth_url_v2", None)
        st.query_params.clear()
        st.rerun()

    stage = "Checking current session"
    current_session = supabase.auth.get_session()

    if current_session:
        expires_at = getattr(current_session, "expires_at", None)
        if expires_at and float(expires_at) <= time.time() + 60:
            stage = "Refreshing expired authentication session"
            refresh_response = supabase.auth.refresh_session()
            current_session = refresh_response.session

except Exception as e:
    st.error(f"Authentication failed during: {stage}")
    st.code(f"{type(e).__name__}: {str(e)[:500]}")
    st.stop()


is_authenticated = bool(current_session)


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
            Take your expense management further.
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
                $0 <span style="font-size:14px;font-weight:400;">/ month</span>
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
                $4.99 <span style="font-size:14px;font-weight:400;">/ month</span>
            </div>
            <p class="upgrade-muted">
                More capacity for larger expense workflows.
            </p>
            <hr>
            <p>✦ Up to 30 batches per day</p>
            <p>✦ Up to 25 files per batch</p>
            <p>✦ Expanded extraction capacity</p>
            <p>✦ Advanced expense organization</p>
            <p>✦ Additional spreadsheet tools</p>
            <div style="margin-top:15px;color:#b99aff;font-size:12px;">
                Planned features — not available yet.
            </div>
        </div>
        """, unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)
    st.info(
        "Pro subscriptions are not available yet. "
        "We're preparing the payment system and additional features."
    )

    if st.button("← Back to Receipt & Invoice → Excel", use_container_width=True):
        st.query_params.clear()
        st.rerun()

    st.stop()


with st.sidebar:
    if st.button("✦ Explore Receipt & Invoice Pro", use_container_width=True):
        st.query_params["page"] = "upgrade"
        st.rerun()

    st.divider()

    if is_authenticated:
        try:
            current_user = supabase.auth.get_user()
            if current_user and current_user.user and current_user.user.email:
                st.caption(f"Signed in as {current_user.user.email}")
        except Exception:
            st.caption("Signed in")

        if st.button("Sign out", use_container_width=True):
            try:
                supabase.auth.sign_out()
            except Exception:
                pass
            st.session_state.pop("supabase_client_v2", None)
            st.session_state.pop("pending_google_oauth_url_v2", None)
            st.session_state.pop("supabase_auth_method", None)
            st.rerun()

    with st.expander("Admin Access"):
        vip_code = st.text_input("Passcode", type="password")


is_vip = bool(VIP_PASSCODE and vip_code == VIP_PASSCODE) if "vip_code" in locals() else False


class ReceiptData(BaseModel):
    date: str = Field(
        description="Date on receipt/invoice in YYYY-MM-DD format, or 'Unknown'"
    )
    vendor: str = Field(
        description="Store, company, or merchant name"
    )
    category: str = Field(
        description="Business expense category: Meals, Travel, Office Supplies, Software, Utilities, Equipment, or Other"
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
        df.to_excel(writer, index=False, sheet_name="Expenses")
        worksheet = writer.sheets["Expenses"]

        for col_idx, col in enumerate(worksheet.columns, start=1):
            max_len = max(
                len(str(cell.value or "")) for cell in col
            ) + 4
            column_letter = get_column_letter(col_idx)
            worksheet.column_dimensions[column_letter].width = min(max_len, 40)

    return output.getvalue()


def get_daily_usage():
    response = supabase.rpc(
        "get_daily_usage",
        {"p_app_id": "receipt"}
    ).execute()

    result = response.data
    if not result:
        raise RuntimeError("Supabase did not return a usage result.")

    return result[0] if isinstance(result, list) else result


def consume_daily_batch():
    response = supabase.rpc(
        "consume_daily_usage",
        {"p_app_id": "receipt"}
    ).execute()

    result = response.data
    if not result:
        raise RuntimeError("Supabase did not return a usage result.")

    return result[0] if isinstance(result, list) else result


st.markdown("""
<div class="app-heading">🧾 Receipt & Invoice → Excel</div>
<div class="app-description">
Upload messy receipt photos or PDF invoices and extract them into a clean,
tax-ready Excel spreadsheet in seconds.
</div>
""", unsafe_allow_html=True)


if not is_authenticated and not is_vip:
    with st.container(border=True):
        st.markdown("### Save your daily usage")
        st.caption(
            "Sign in to keep your free daily batches connected to your account."
        )

        auth_method = st.radio(
            "Sign-in method",
            ["Google", "Email"],
            horizontal=True,
            label_visibility="collapsed",
            key="supabase_auth_method"
        )

        if auth_method == "Google":
            try:
                oauth_url = st.session_state.get("pending_google_oauth_url_v2")

                if not oauth_url:
                    oauth_response = supabase.auth.sign_in_with_oauth(
                        {
                            "provider": "google",
                            "options": {
                                "redirect_to": APP_URL
                            }
                        }
                    )

                    oauth_url = getattr(oauth_response, "url", None)
                    if not oauth_url and getattr(oauth_response, "data", None):
                        oauth_url = getattr(oauth_response.data, "url", None)

                    if not isinstance(oauth_url, str) or not oauth_url.startswith("https://"):
                        raise RuntimeError("Supabase did not return a valid Google sign-in URL.")

                    st.session_state["pending_google_oauth_url_v2"] = oauth_url

                safe_oauth_url = html.escape(oauth_url, quote=True)
                st.markdown(
                    f'<a class="oauth-link" href="{safe_oauth_url}" target="_self">'
                    'Continue with Google</a>',
                    unsafe_allow_html=True
                )
                st.caption("Continue in this tab to finish signing in.")

            except Exception as e:
                st.error(
                    f"Couldn't prepare Google sign-in: "
                    f"{type(e).__name__}: {str(e)[:250]}"
                )

        else:
            st.session_state.pop("pending_google_oauth_url_v2", None)

            with st.form("email_sign_in_form"):
                email_address = st.text_input(
                    "Email address",
                    placeholder="you@example.com"
                )
                email_submitted = st.form_submit_button(
                    "Send sign-in link",
                    use_container_width=True
                )

            if email_submitted:
                if not email_address or "@" not in email_address:
                    st.warning("Enter a valid email address.")
                else:
                    try:
                        supabase.auth.sign_in_with_otp(
                            {
                                "email": email_address.strip(),
                                "options": {
                                    "email_redirect_to": APP_URL
                                }
                            }
                        )
                        st.success(
                            "If email sign-in is available, a sign-in link will be sent. "
                            "Open it in this same browser to finish signing in."
                        )
                    except Exception as e:
                        st.error(
                            f"Couldn't send the sign-in email: "
                            f"{type(e).__name__}: {str(e)[:250]}"
                        )

        st.caption(
            "You can upload files below. Sign-in is required only when you start an extraction."
        )

elif is_authenticated:
    st.success("You're signed in. Your daily usage is saved to your account.")


if is_vip:
    st.success("👑 **VIP MODE ACTIVE** — Unlimited batch extractions unlocked")

elif is_authenticated:
    try:
        usage = get_daily_usage()
        used = int(usage["used"])
        daily_limit = int(usage["daily_limit"])
        remaining = max(0, daily_limit - used)

        st.info(f"⚡ **Free plan:** {used}/{daily_limit} batches used today")
        st.progress(
            min(used / daily_limit, 1.0),
            text=f"{remaining} of {daily_limit} daily batches remaining"
        )

        if remaining == 0:
            st.warning("You've reached today's batch limit.")

        st.markdown("**⏳ Daily limit resets in**")
        st.components.v1.html("""
        <div style="color:#f4f1f8;font-family:sans-serif;font-size:25px;font-weight:750;letter-spacing:1px;padding:2px 0 8px 0;">
            <span id="vantage-countdown">Calculating...</span>
        </div>
        <div style="color:#a39da8;font-family:sans-serif;font-size:12px;">
            Resets at midnight UTC
        </div>
        <script>
        function updateCountdown() {
            const now = new Date();
            const reset = new Date(Date.UTC(
                now.getUTCFullYear(), now.getUTCMonth(), now.getUTCDate() + 1, 0, 0, 0
            ));
            let seconds = Math.max(0, Math.floor((reset - now) / 1000));
            const hours = Math.floor(seconds / 3600);
            seconds %= 3600;
            const minutes = Math.floor(seconds / 60);
            seconds %= 60;
            document.getElementById("vantage-countdown").textContent =
                String(hours).padStart(2, "0") + ":" +
                String(minutes).padStart(2, "0") + ":" +
                String(seconds).padStart(2, "0");
        }
        updateCountdown();
        setInterval(updateCountdown, 1000);
        </script>
        """, height=85)

    except Exception:
        st.warning("Couldn't load your usage information. Please refresh the page.")


st.divider()
st.markdown("### Upload receipts and invoices")
st.caption("Upload up to 3 files per free batch. You can edit the extracted spreadsheet before downloading.")

uploaded_files = st.file_uploader(
    "Drop receipts or invoices (PDF, PNG, JPG)",
    type=["pdf", "png", "jpg", "jpeg"],
    accept_multiple_files=True
)


if uploaded_files:
    if not API_KEY:
        st.error("Missing GEMINI_API_KEY! Add it to your .env file or Streamlit Secrets.")
        st.stop()

    if not is_vip and len(uploaded_files) > FREE_FILES_PER_BATCH:
        st.warning(
            f"Free users can upload up to {FREE_FILES_PER_BATCH} files per batch. "
            "Remove some files or explore Pro for larger batches."
        )
        st.stop()

    if "export_fmt" not in st.session_state:
        st.session_state["export_fmt"] = "Excel (.xlsx)"

    if "extracted_df" in st.session_state:
        col_gen, col_dl, col_arrow = st.columns([1.6, 1.5, 0.35], gap="small")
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
            mime_type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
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
                    index=0 if fmt == "Excel (.xlsx)" else 1
                )

                if chosen != fmt:
                    st.session_state["export_fmt"] = chosen
                    st.rerun()

    if extract_clicked:
        if not is_authenticated and not is_vip:
            st.warning("Please sign in with Google or email before starting an extraction.")
            st.stop()

        if not is_vip:
            try:
                usage_result = consume_daily_batch()
                if not usage_result["allowed"]:
                    st.warning(
                        f"You've used all {FREE_DAILY_BATCHES} free batches for today. "
                        "Your limit resets at midnight UTC."
                    )
                    st.stop()
            except Exception as e:
                st.error(
                    f"Could not verify your daily usage with Supabase: "
                    f"{type(e).__name__}: {str(e)[:250]}"
                )
                st.stop()

        client = genai.Client(api_key=API_KEY)
        rows = []
        progress = st.progress(0, text="Starting AI extraction...")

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

            with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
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
                    raise ValueError("Gemini did not return structured receipt data.")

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

        progress.progress(1.0, text="Extraction complete!")
        st.session_state["extracted_df"] = pd.DataFrame(rows)
        st.rerun()


if "extracted_df" in st.session_state:
    df = st.session_state["extracted_df"]

    st.divider()
    st.markdown("### Extraction Summary")

    m1, m2, m3 = st.columns(3)
    m1.metric("Receipts Processed", len(df))
    m2.metric("Total Tax", f"${df['Tax ($)'].sum():,.2f}")
    m3.metric("Total Expenses", f"${df['Total ($)'].sum():,.2f}")

    st.markdown("### Extracted Expenses")
    edited_df = st.data_editor(
        df,
        use_container_width=True,
        hide_index=True
    )
    st.session_state["extracted_df"] = edited_df

    st.caption(
        "💡 Click any cell to edit before downloading. Verify extracted figures before tax filing."
    )
