# 🧾 Receipt & Invoice → Excel

A multimodal AI bookkeeping utility that batch-extracts dates, vendors, expense categories, taxes, and totals from messy receipt photos (`JPG`, `PNG`) and `PDF` invoices into an interactive, editable table and downloadable **Excel (`.xlsx`)** or **CSV** spreadsheet.

## Features
- **Batch Multi-File Extraction:** Upload up to 10 receipt images or PDF invoices simultaneously with real-time progress tracking.
- **Structured AI Data Pipeline:** Uses `gemini-3.5-flash-lite` with strict Pydantic JSON schemas to guarantee clean, consistent spreadsheet columns every run.
- **Interactive Editable Grid & Live Totals:** Review and edit any cell directly in the browser while automatically calculating total tax and total expenses.
- **Auto-Formatted Spreadsheet Exports:** Exports to `.xlsx` with auto-adjusted column widths (via `openpyxl` & `pandas`) or standard `.csv`.
- **Rate Limiting & Secrets Management:** Includes a refresh-proof hourly batch pool, admin passcode override, and environment-based credentials (`.env` / Streamlit Secrets).

## Tech Stack
- **Language:** Python 3
- **AI & Structured Outputs:** Google GenAI SDK (`gemini-3.5-flash-lite`), Pydantic
- **Web UI & Data Processing:** Streamlit, Pandas, OpenPyXL

## Local Setup
1. Clone the repository and install dependencies:
   ```bash
   pip install -r requirements.txt
   ```
2. Create a `.env` file in the root directory:
   ```env
   GEMINI_API_KEY=your_api_key_here
   VIP_PASSCODE=your_optional_admin_passcode
   ```
3. Run the web app locally:
   ```bash
   streamlit run app.py
   ```
