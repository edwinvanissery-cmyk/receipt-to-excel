
import os
import io
import time
import tempfile
import pandas as pd
import streamlit as st
from dotenv import load_dotenv
from pydantic import BaseModel, Field
from google import genai
from google.genai import types

load_dotenv()
API_KEY = os.getenv("GEMINI_API_KEY")
VIP_PASSCODE = os.getenv("VIP_PASSCODE")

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

    [data-testid="stHeader"] {
        background: transparent;
    }

    [data-testid="stAppViewContainer"] {
        background: var(--vantage-bg);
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
    .stDownloadButton > button {
        background: var(--vantage-purple-dark);
        color: white;
        border: 1px solid var(--vantage-purple-dark);
        border-radius: 9px;
        font-weight: 650;
        transition: 0.2s ease;
    }

    .stButton > button:hover,
    .stDownloadButton > button:hover {
        background: var(--vantage-purple);
        border-color: var(--vantage-purple);
        color: white;
    }

    .stButton > button:focus,
    .stDownloadButton > button:focus {
        box-shadow: 0 0 0 2px rgba(149, 101, 245, 0.35);
        border-color: var(--vantage-purple);
        color: white;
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

# Vantage Studio branding
logo_path = os.path.join("assets", "vantage-studio-v-logo.png")

if os.path.exists(logo_path):
    with open(logo_path, "rb") as logo_file:
        import base64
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

# Global server-side limiter
@st.cache_resource
def get_global_limiter():
    return {"count": 0, "reset_time": time.time() + 3600}

limiter = get_global_limiter()

if time.time() > limiter["reset_time"]:
    limiter["count"] = 0
    limiter["reset_time"] = time.time() + 3600

with st.sidebar.expander("Admin Access"):
    vip_code = st.text_input("Passcode", type="password")

is_vip = bool(VIP_PASSCODE and vip_code == VIP_PASSCODE)
MAX_HOURLY_BATCHES = 15

class ReceiptData(BaseModel):
    date: str = Field(description="Date on receipt/invoice in YYYY-MM-DD format, or 'Unknown'")
    vendor: str = Field(description="Store, company, or merchant name")
    category: str = Field(description="Business expense category: Meals, Travel, Office Supplies, Software, Utilities, Equipment, or Other")
    tax: float = Field(description="Tax amount as a number (0.0 if none listed)")
    total: float = Field(description="Final total paid as a number")
    notes: str = Field(description="Brief 3-5 word summary of what was bought")

def to_excel_bytes(df):
    output = io.BytesIO()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Expenses")
        worksheet = writer.sheets["Expenses"]

        for col in worksheet.columns:
            max_len = max(len(str(cell.value or "")) for cell in col) + 4
            worksheet.column_dimensions[col[0].column_letter].width = min(max_len, 40)

    return output.getvalue()

st.markdown("""
<div class="app-heading">🧾 Receipt & Invoice → Excel</div>
<div class="app-description">
Upload messy receipt photos or PDF invoices and extract them into a clean,
tax-ready Excel spreadsheet in seconds.
</div>
""", unsafe_allow_html=True)

usage_badge = st.empty()

def render_usage_badge():
    if is_vip:
        usage_badge.success("👑 **VIP MODE ACTIVE** — Unlimited batch extractions unlocked")
    else:
        remaining = max(0, MAX_HOURLY_BATCHES - limiter["count"])
        minutes_left = max(1, int((limiter["reset_time"] - time.time()) // 60) + 1)

        if remaining > 0:
            usage_badge.info(
                f"⚡ **Free Community Pool:** **{remaining} / {MAX_HOURLY_BATCHES}** batches remaining this hour *(resets in ~{minutes_left} min)*"
            )
        else:
            usage_badge.warning(
                f"⏳ **Hourly Limit Reached:** **0 / {MAX_HOURLY_BATCHES}** batches left *(resets in ~{minutes_left} min)*"
            )

render_usage_badge()

uploaded_files = st.file_uploader(
    "Drop receipts or invoices (PDF, PNG, JPG)",
    type=["pdf", "png", "jpg", "jpeg"],
    accept_multiple_files=True
)

if uploaded_files:
    if not API_KEY:
        st.error("Missing GEMINI_API_KEY! Add it to your .env file or Streamlit Secrets.")

    else:
        if not is_vip and limiter["count"] >= MAX_HOURLY_BATCHES:
            minutes_left = max(1, int((limiter["reset_time"] - time.time()) // 60) + 1)
            st.warning(f"Hourly free limit reached ({MAX_HOURLY_BATCHES} batches/hr). Resets in ~{minutes_left} min!")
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
                        captions=["Auto-formatted columns", "Universal plain spreadsheet"],
                        index=0 if fmt == "Excel (.xlsx)" else 1
                    )

                    if chosen != fmt:
                        st.session_state["export_fmt"] = chosen
                        st.rerun()

        if extract_clicked:
            if len(uploaded_files) > 10 and not is_vip:
                st.warning("Free tier supports up to 10 files per batch. Please select 10 or fewer files.")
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
                mime = "application/pdf" if suffix == ".pdf" else f"image/{suffix.lstrip('.').replace('jpg', 'jpeg')}"

                with tempfile.NamedTemporaryFile(delete=False, suffix=suffix) as tmp:
                    tmp.write(file.read())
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

                    client.files.delete(name=gemini_file.name)

                    data = response.parsed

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
                    if os.path.exists(tmp_path):
                        os.remove(tmp_path)

            progress.empty()

            if not is_vip:
                limiter["count"] += 1

            render_usage_badge()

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
