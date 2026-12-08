import streamlit as st
import pandas as pd
import json
import requests
import os
import re
import ssl

# ── SSL Bypass (Corporate Proxy) ─────────────────────────────────────────────
# Must be done BEFORE importing llama_cloud or any llama-cloud libraries
# so that all httpx/requests connections skip certificate verification.
os.environ["PYTHONHTTPSVERIFY"] = "0"
ssl._create_default_https_context = ssl._create_unverified_context

import urllib3
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# NOTE: REQUESTS_CA_BUNDLE="" / CURL_CA_BUNDLE="" are silently ignored by requests
# (empty string is falsy), so they do NOT actually disable verification — patch
# requests.Session directly instead so any library call defaults to verify=False.
_original_requests_request = requests.Session.request
def _unverified_requests_request(self, method, url, **kwargs):
    kwargs.setdefault("verify", False)
    return _original_requests_request(self, method, url, **kwargs)
requests.Session.request = _unverified_requests_request

import httpx
# ─────────────────────────────────────────────────────────────────────────────

from io import BytesIO
from dotenv import load_dotenv
from llama_cloud import LlamaCloud
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

# Load environment variables
load_dotenv()

# App configuration
st.set_page_config(
    page_title="AI Invoice Extraction Agent",
    page_icon="📄",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Custom premium styling
st.markdown("""
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Outfit:wght@300;400;600;700&display=swap');
    
    html, body, [class*="css"] {
        font-family: 'Outfit', sans-serif;
    }
    
    .main-title {
        font-size: 3rem;
        font-weight: 700;
        background: linear-gradient(90deg, #FF4B4B, #FF8F8F, #4A90E2);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        margin-bottom: 0.5rem;
    }
    
    .subtitle {
        font-size: 1.2rem;
        color: #6c757d;
        margin-bottom: 2rem;
    }
    
    .metric-card {
        background: rgba(255, 255, 255, 0.05);
        border: 1px solid rgba(255, 255, 255, 0.1);
        border-radius: 12px;
        padding: 1.5rem;
        text-align: center;
        box-shadow: 0 4px 6px rgba(0, 0, 0, 0.1);
        transition: transform 0.2s, box-shadow 0.2s;
    }
    
    .metric-card:hover {
        transform: translateY(-5px);
        box-shadow: 0 8px 16px rgba(0, 0, 0, 0.2);
        border-color: rgba(255, 75, 75, 0.4);
    }
    
    .metric-val {
        font-size: 2.2rem;
        font-weight: 700;
        color: #FF4B4B;
    }
    
    .metric-lbl {
        font-size: 0.9rem;
        text-transform: uppercase;
        letter-spacing: 1px;
        color: #a1a1a1;
        margin-top: 0.5rem;
    }
    
    .success-badge {
        background-color: #d1fae5;
        color: #065f46;
        padding: 4px 8px;
        border-radius: 6px;
        font-weight: 600;
        font-size: 0.8rem;
    }
    
    .fail-badge {
        background-color: #fee2e2;
        color: #991b1b;
        padding: 4px 8px;
        border-radius: 6px;
        font-weight: 600;
        font-size: 0.8rem;
    }
    </style>
""", unsafe_allow_html=True)

# Sidebar Configuration
with st.sidebar:
    st.image("https://cdn-icons-png.flaticon.com/512/2822/2822839.png", width=80)
    st.markdown("## **Invoice Agent Config**")
    st.markdown("Configure the keys below. The application will first look for them in your `.env` file.")
    
    llama_key = st.text_input(
        "LlamaCloud API Key", 
        type="password",
        value=os.environ.get("LLAMA_CLOUD_API_KEY", ""),
        help="Get a key from https://cloud.llamaindex.ai/"
    )

    nvidia_key = st.text_input(
        "NVIDIA API Key",
        type="password",
        value=os.environ.get("NVIDIA_API_KEY", ""),
        help="Your NVIDIA NIM API key (nvapi-...)"
    )

    st.markdown("---")
    st.markdown("### **NVIDIA NIM Config**")
    nvidia_model = st.text_input(
        "Model",
        value=os.environ.get("NVIDIA_MODEL", "nvidia/nemotron-3.5-bolt-e4b"),
        help="The NVIDIA NIM model id, e.g. nvidia/nemotron-3.5-bolt-e4b"
    )

    st.markdown("---")
    st.markdown(
        "### **About LlamaParse**\n"
        "LlamaParse is a specialized document parser optimized for RAG. "
        "It excels at reading tables, complex formatting, and multi-column "
        "documents from PDFs and images."
    )

# Header Section
st.markdown("<h1 class='main-title'>📄 AI Invoice Extraction Agent</h1>", unsafe_allow_html=True)
st.markdown("<p class='subtitle'>Upload one or more invoices (PDF, PNG, JPG). The agent will parse them with LlamaParse and extract key structured information using NVIDIA NIM.</p>", unsafe_allow_html=True)

# Main UI Columns
col_upload, col_info = st.columns([2, 1])

with col_info:
    st.info(
        "💡 **Expected Output Fields (1 row per invoice):**\n"
        "- **Supplier Name** (e.g. Acme Corp Ltd)\n"
        "- **Invoice No** (e.g. INV-12345)\n"
        "- **Invoice Date** (e.g. 2026-05-25)\n"
        "- **Part No** — all part numbers from the invoice (comma-separated)\n"
        "- **Total Quantity** — the combined total from the TOTAL row\n\n"
        "If a PDF contains 2 invoices on separate pages, each will produce its own row."
    )

with col_upload:
    uploaded_files = st.file_uploader(
        "Upload Invoices (PDF or Images)",
        type=["pdf", "png", "jpg", "jpeg"],
        accept_multiple_files=True,
        help="Select one or multiple files to process."
    )

# Session State Initializations
if "extracted_data" not in st.session_state:
    st.session_state.extracted_data = []
if "parsed_markdowns" not in st.session_state:
    st.session_state.parsed_markdowns = {}
if "processing_log" not in st.session_state:
    st.session_state.processing_log = []

def clean_json_string(text):
    text = text.strip()
    if text.startswith("```json"):
        text = text[7:]
    elif text.startswith("```"):
        text = text[3:]
    if text.endswith("```"):
        text = text[:-3]
    return text.strip()

def parse_quantity(value):
    """
    Coerces a quantity value returned by the model into an int.
    Handles plain numbers as well as strings with units/extra text,
    e.g. "20 (PCS)(18 MTR)", "60.00 NOS", "1,760" -> takes the first number found.
    Returns 0 only if no numeric value can be found at all.
    """
    if value is None:
        return 0
    if isinstance(value, (int, float)):
        return int(value)
    match = re.search(r"[\d,]+(?:\.\d+)?", str(value))
    if not match:
        return 0
    number_str = match.group(0).replace(",", "")
    try:
        return int(float(number_str))
    except ValueError:
        return 0

def parse_invoice_with_llama(file_bytes, file_name, api_key):
    """
    Uploads the file and parses it using the LlamaCloud v2 Parse API (agentic tier).
    """
    instruction = (
            "IMPORTANT — DOCUMENT CLASSIFICATION RULE:\n"
            "This PDF may contain a mix of page types: the actual INVOICE, PACKING LIST / PACKING SLIP pages, "
            "and various supporting/ancillary documents such as a Shipper's Certificate for Non-Dangerous Goods, "
            "SCOMET Declaration, Form SDF / Appendix I, Export Value Declaration / Annexure-A, SLI (Shipper's "
            "Letter of Instruction), Certificate of Origin, bank/customs forms, or Terms & Conditions pages.\n\n"
            "A page is the INVOICE ONLY if its own main title/heading at the top of the page is clearly "
            "'Invoice', 'Export Invoice', 'Commercial Invoice', 'Tax Invoice', or 'Proforma Invoice', AND it "
            "contains a genuine line-items table with columns such as Part No/Description, Qty, Rate, Amount.\n\n"
            "*** CRITICAL: DO NOT treat a page as an INVOICE just because it mentions an invoice number as a "
            "cross-reference field (e.g. 'Invoice No. & Date: RI26003504' appearing on a Form SDF, SLI, Annexure, "
            "Shipper's Certificate, Export Value Declaration, or Terms & Conditions page). Those are SUPPORTING "
            "DOCUMENTS, not invoices — SKIP them completely, even though they reference the invoice number. ***\n\n"
            "A Packing List page is identified by a prominent header such as 'Packing List', 'Packing Slip', "
            "'Packaging List', 'PL No', 'Pack List', or any similar title at the top of the page. "
            "COMPLETELY IGNORE and DO NOT parse any page that is a Packing List or Packing Slip, any supporting/"
            "ancillary document described above, any blank page, and any 'Terms & Conditions' page.\n\n"
            "*** DEDUPLICATION RULE: If the SAME invoice (identical invoice number and identical line items) is "
            "printed more than once in the PDF (e.g. a duplicate/reprinted copy, or the same invoice repeated across "
            "multiple 'Page X of Y' sheets), extract it ONLY ONCE. Do not output the same invoice's data twice. ***\n\n"
            "For EACH genuine INVOICE page found (and only once per unique invoice), extract ONLY:\n"
            "1. Supplier Name — the company or vendor who issued the invoice (letterhead at the top).\n"
            "2. Invoice Number — the field explicitly labelled 'Invoice No', 'Invoice Number', or 'Invoice #'.\n"
            "3. Invoice Date — the date associated with the invoice.\n"
            "4. The FULL line-items table exactly as printed, preserving EVERY row and EVERY column "
            "(Part No, Description, Qty/Quantity, Rate, Amount, HS Code, etc.) side by side in a single "
            "markdown table, keeping each cell's content aligned to its correct column — even when the "
            "source table has grouped/merged headers (e.g. 'Country of Origin' + 'Part No' combined) or "
            "a Part No wrapped across two lines. In that case still keep the Part No text (concatenated "
            "if wrapped) in its own column, separate from Country of Origin and separate from the "
            "Description/Part Description text. Do NOT collapse or merge rows, and do NOT drop the "
            "per-row quantity — every part number must keep its own quantity value from the same row, "
            "and that quantity must come from the Qty/Quantity/Nos. column, never from numbers embedded "
            "inside the description text (e.g. '3/2-way', '2MM').\n"
            "5. If the table also has a TOTAL / Grand Total row at the bottom, include that row too as an "
            "extra line, but this is IN ADDITION to (not a replacement for) the individual line-item quantities.\n"
            "Ignore all other details. Format clearly as tables or lists, with a clear separator between invoices."
    )
    client = LlamaCloud(api_key=api_key, http_client=httpx.Client(verify=False))
    uploaded_file = client.files.create(file=(file_name, file_bytes), purpose="parse")
    result = client.parsing.parse(
        file_id=uploaded_file.id,
        tier="agentic",
        version="latest",
        agentic_options={"custom_prompt": instruction},
        expand=["markdown_full"],
    )
    if result.job.status != "COMPLETED" or not (result.markdown_full or "").strip():
        raise ValueError(
            f"LlamaParse returned empty content for {file_name} "
            f"(job status: {result.job.status}, error: {result.job.error_message}) — "
            "check LlamaCloud dashboard for job status/credits."
        )
    return result.markdown_full

def extract_details_from_markdown(markdown_content, nvidia_api_key, nvidia_model):
    """
    Calls the NVIDIA NIM chat completions API to extract structured fields from parsed markdown.
    """
    prompt = f"""
    You are an expert data extraction agent specialising in commercial invoices.
    You will receive markdown content parsed from a PDF that may contain multiple pages.
    Some pages are INVOICES; others are PACKING LISTS, PACKING SLIPS, or SUPPORTING/ANCILLARY
    documents (e.g. Shipper's Certificate for Non-Dangerous Goods, SCOMET Declaration, Form SDF /
    Appendix I, Export Value Declaration / Annexure-A, SLI, Certificate of Origin, bank/customs
    forms, Terms & Conditions).

    ══════════════════════════════════════════════════
    STEP 1 — CLASSIFY EACH PAGE / SECTION
    ══════════════════════════════════════════════════
    Before extracting anything, read the page header/title of every section.

    A page is a PACKING LIST if its heading contains ANY of:
      "Packing List", "Packing Slip", "Packaging List", "Pack List", "PL No",
      "Packing List No", "Packing Slip No", "Packaging List No"

    A page is an INVOICE ONLY if its OWN main title/heading is clearly "Invoice",
    "Export Invoice", "Commercial Invoice", "Tax Invoice", or "Proforma Invoice",
    AND it contains a genuine line-items table (Part No/Description, Qty, Rate, Amount).

    *** CRITICAL RULE: A page is NOT an invoice just because it mentions an invoice number as a
        cross-reference (e.g. "Invoice No. & Date: RI26003504" appearing on a Form SDF, SLI,
        Annexure, Shipper's Certificate, Export Value Declaration, SCOMET Declaration, or Terms &
        Conditions page). These are SUPPORTING DOCUMENTS — SKIP them completely and do NOT create
        any invoice record from them, even though they reference the invoice number. ***

    *** CRITICAL RULE: COMPLETELY SKIP every page classified as a PACKING LIST or a SUPPORTING
        DOCUMENT (as described above). Do NOT create any invoice record from such pages, even if
        they contain part numbers, quantities, or an invoice number reference. ***

    *** DEDUPLICATION RULE: If the SAME invoice (identical invoice number and identical line
        items) appears more than once in the document (e.g. a duplicate/reprinted "Original for
        Buyer" copy, or the same invoice repeated across multiple "Page X of Y" sheets), extract
        it ONLY ONCE. Do NOT output multiple invoice objects for the same underlying invoice. ***

    ══════════════════════════════════════════════════
    STEP 2 — EXTRACT FROM INVOICE PAGES ONLY
    ══════════════════════════════════════════════════
    For EACH unique page classified as an INVOICE, extract these fields:

    1. supplier_name — The company/vendor who issued the invoice
       (letterhead or top-of-page company name).

    2. invoice_no — The number labelled EXACTLY as "Invoice No", "Invoice Number",
       "Invoice #", or "Inv No" on an INVOICE page.
       *** NEVER use a Packing List No, Packing Slip No, PL No, or any number
           from a Packing List page as the invoice_no. ***

    3. invoice_date — The date of the invoice (from an INVOICE page only).

    4. part_nos — Extract ONLY the values from the column explicitly labelled
       "Part No", "Part Number", "Part#", "Item No", "Item Code", or "Part Code"
       in the invoice line-items table.
       *** CRITICAL RULES for part_nos:
           - Read ONLY from the "Part No" (or equivalent) column — the column that contains
             short alphanumeric codes like "21735437" or "ECU-001".
           - Do NOT read from the "Description", "Product Name", "Item Description",
             or any other column. Descriptions often contain words like "GEAR", "BRACKET",
             "AIR COMP", "CRANKSHAFT" — these are NOT part numbers.
           - A part number is typically a numeric or alphanumeric code WITHOUT descriptive words.
             e.g. CORRECT: "21735437, 24301646"
             e.g. WRONG:   "PTO Bracket 21539393, ECU Bracket 21702705"  ← this is description + number mixed
           - If the "Part No" column value also contains a description (e.g. "21735437, GEAR AIR COMP"),
             extract ONLY the numeric/code part, not the description words.
           - The "Part No" column may be grouped under a combined/merged header such as
             "Country of Origin | Part No" or printed across two lines/wrapped text
             (e.g. "21739606-" then "90-22033" underneath). In that case CONCATENATE the
             fragments exactly as printed into one part number string (e.g. "21739606-90-22033")
             — do NOT discard it and do NOT confuse it with the country-of-origin text.
           - Combine all part numbers from all line items into one comma-separated string.
           - Only set part_no to null if there is truly NO Part No / Item Code / Item No column
             anywhere in the table — do not give up just because the column is merged with
             another header or wraps across lines. ***

    5. Per-line-item quantity — For EACH row of the line-items table, read the numeric value from
       the column explicitly labelled "Qty", "Quantity", "Quantity (Nos.)", "Nos.", or equivalent.
       *** CRITICAL RULES for per-line-item quantity:
           - This column is normally positioned near the "Rate" and "Amount" columns, towards the
             right-hand side of the table — NOT inside the "Description of Goods" or
             "Part Description" text.
           - NEVER extract a number that is embedded inside a description sentence as the quantity
             (e.g. the "3" in "3/2-way ISIS Truck Solenoid Valve", the "2" in "2MM Valve", or any
             thread/size code like "M6", "DN25"). Those are part of the product description, not a
             quantity.
           - If the row also shows a Rate and an Amount for that same line, the quantity should
             satisfy Quantity ≈ Amount ÷ Rate. Use this to double-check/correct the quantity you
             read — if your extracted quantity does not roughly match Amount ÷ Rate, re-examine the
             row and use the value consistent with Amount ÷ Rate instead.
           - If a row genuinely has no quantity value at all, set it to null — do not invent one. ***

    6. total_quantity — The SINGLE combined total quantity from the row explicitly
       labelled "TOTAL", "Total", or "Grand Total" at the bottom of the invoice table.
       *** CRITICAL RULES for total_quantity:
           - Read the pre-calculated total from the TOTAL row only.
           - Do NOT add up individual line-item quantities yourself.
           - If there is no TOTAL row, set to null — do not guess or calculate. ***

    ══════════════════════════════════════════════════
    DOCUMENT CONTENT
    ══════════════════════════════════════════════════
    {markdown_content}

    ══════════════════════════════════════════════════
    OUTPUT FORMAT
    ══════════════════════════════════════════════════
    Return ONLY a JSON object (no explanation, no markdown fences) with this structure:
    {{
      "invoices": [
        {{
          "supplier_name": "str or null",
          "invoice_no": "str or null",
          "invoice_date": "str or null",
          "line_items": [
            {{
              "part_no": "str or null",
              "quantity": "int or null"
            }}
          ]
        }}
      ]
    }}

    Rules:
    - Include ONLY records from genuine INVOICE pages. Packing List pages and SUPPORTING/ANCILLARY
      documents (SDF, SLI, Annexure, Shipper's Certificate, Export Value Declaration, SCOMET
      Declaration, Terms & Conditions, etc.) produce NO records, even if they reference an invoice number.
    - Each invoice has a "line_items" array — one object per line item row in the invoice table.
    - Each line_item must have the exact "part_no" from the Part No column and the "quantity" from the Qty column for that row.
    - Do NOT merge or sum line items. Each part number gets its own object.
    - If the invoice has 2 line items (e.g. part 21735437 qty 144 and part 24301646 qty 420), return 2 objects in line_items.
    - If a field is not found, set it to null.
    - If the SAME invoice number with the SAME line items appears more than once (e.g. duplicated/reprinted
      copy, or repeated across multiple "Page X of Y" sheets), output it as ONE invoice object only —
      never duplicate the same invoice.
    - If the document has multiple INVOICE pages, return one invoice object per page.
    - Each invoice object must represent ONE invoice independently. Do NOT mix data.
    - Return only valid JSON. No extra text.
    """

    headers = {
        "Authorization": f"Bearer {nvidia_api_key}",
        "Accept": "application/json",
    }
    payload = {
        "model": nvidia_model,
        "messages": [
            {"role": "system", "content": "You are a precise data extraction agent that outputs JSON only."},
            {"role": "user", "content": prompt}
        ],
        "temperature": 0,
        "top_p": 0.95,
        "max_tokens": 4096,
        "stream": False,
    }
    response = requests.post(
        "https://integrate.api.nvidia.com/v1/chat/completions",
        headers=headers,
        json=payload,
        timeout=180,
    )
    response.raise_for_status()
    result_text = response.json()["choices"][0]["message"]["content"]
    cleaned_json = clean_json_string(result_text)
    return json.loads(cleaned_json)

def generate_styled_excel(df):
    """
    Generates a professionally styled Excel sheet from the DataFrame using openpyxl
    """
    output = BytesIO()
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Extracted Invoice Data"
    
    # Write headers
    headers = list(df.columns)
    ws.append(headers)
    
    # Style configuration
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    header_font = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
    data_font = Font(name="Segoe UI", size=10)
    thin_border = Border(
        left=Side(style='thin', color='DDDDDD'),
        right=Side(style='thin', color='DDDDDD'),
        top=Side(style='thin', color='DDDDDD'),
        bottom=Side(style='thin', color='DDDDDD')
    )
    
    # Style header row
    for col_num in range(1, len(headers) + 1):
        cell = ws.cell(row=1, column=col_num)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")
    
    # Write and style data
    for row_idx, row in enumerate(df.values, start=2):
        ws.append(list(row))
        for col_num in range(1, len(headers) + 1):
            cell = ws.cell(row=row_idx, column=col_num)
            cell.font = data_font
            cell.border = thin_border
            
            # Alignments & formatting based on column
            col_name = headers[col_num - 1]
            if col_name in ["Supplier Name", "Invoice No", "Part No"]:
                cell.alignment = Alignment(horizontal="left", vertical="center")
            elif col_name == "Invoice Date":
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif col_name == "Quantity":
                cell.alignment = Alignment(horizontal="right", vertical="center")
                cell.number_format = '#,##0'
                
    # Auto-adjust column widths
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            if cell.value:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[col_letter].width = max(max_len + 4, 12)
        
    wb.save(output)
    output.seek(0)
    return output

# Trigger Extraction
if uploaded_files:
    if st.button("🚀 Process & Extract Invoices", type="primary"):
        if not llama_key:
            st.error("❌ LlamaCloud API Key is missing. Please provide it in the sidebar.")
            st.stop()
        if not nvidia_key:
            st.error("❌ NVIDIA API Key is missing. Please provide it in the sidebar.")
            st.stop()
            
        st.session_state.extracted_data = []
        st.session_state.parsed_markdowns = {}
        st.session_state.processing_log = []
        
        progress_bar = st.progress(0)
        status_text = st.empty()
        
        total_files = len(uploaded_files)
        
        for idx, uploaded_file in enumerate(uploaded_files):
            file_name = uploaded_file.name
            st.session_state.processing_log.append(f"Started processing {file_name}...")
            
            # Progress update
            pct = int((idx) / total_files * 100)
            progress_bar.progress(pct)
            status_text.markdown(f"**Processing ({idx+1}/{total_files}):** `{file_name}`...")
            
            try:
                # Step 1: LlamaParse
                status_text.markdown(f"**Step 1/2 Parsing with LlamaParse:** `{file_name}`...")
                file_bytes = uploaded_file.read()
                markdown_content = parse_invoice_with_llama(file_bytes, file_name, llama_key)

                # TEMP DEBUG: verify LlamaParse actually returned content before NVIDIA NIM is called
                st.write(f"DEBUG: markdown length = {len(markdown_content)}")
                st.write(f"DEBUG: markdown repr = {repr(markdown_content[:300])}")

                # Save markdown for debugging/inspecting
                st.session_state.parsed_markdowns[file_name] = markdown_content
                
                # Step 2: NVIDIA NIM Extraction
                status_text.markdown(f"**Step 2/2 Extracting details with NVIDIA ({nvidia_model}):** `{file_name}`...")
                extracted_json = extract_details_from_markdown(
                    markdown_content,
                    nvidia_key,
                    nvidia_model
                )
                
                # Process invoices — one row per line item
                invoices = extracted_json.get("invoices", [])
                if not invoices:
                    invoices = [{
                        "supplier_name": extracted_json.get("supplier_name"),
                        "invoice_no": extracted_json.get("invoice_no"),
                        "invoice_date": extracted_json.get("invoice_date"),
                        "line_items": [{
                            "part_no": extracted_json.get("part_nos"),
                            "quantity": extracted_json.get("total_quantity")
                        }]
                    }]

                for inv in invoices:
                    line_items = inv.get("line_items") or []
                    # Fallback if GPT returned old flat format
                    if not line_items:
                        line_items = [{
                            "part_no": inv.get("part_nos") or inv.get("part_no"),
                            "quantity": inv.get("total_quantity") or inv.get("quantity")
                        }]
                    for item in line_items:
                        st.session_state.extracted_data.append({
                            "Source File": file_name,
                            "Supplier Name": inv.get("supplier_name"),
                            "Invoice No": inv.get("invoice_no"),
                            "Invoice Date": inv.get("invoice_date"),
                            "Part No": item.get("part_no") or "N/A",
                            "Quantity": parse_quantity(item.get("quantity")),
                            "Status": "Success"
                        })
                
                st.session_state.processing_log.append(f"✅ Successfully processed {file_name}")
                
            except Exception as e:
                st.session_state.processing_log.append(f"❌ Error processing {file_name}: {str(e)}")
                st.session_state.extracted_data.append({
                    "Source File": file_name,
                    "Supplier Name": "Error",
                    "Invoice No": "Error",
                    "Invoice Date": "Error",
                    "Part No": "N/A",
                    "Quantity": 0,
                    "Status": f"Failed: {str(e)}"
                })
                
        progress_bar.progress(100)
        status_text.markdown("🎉 **All files processed!** Review the extracted details below.")

# Display Results
if st.session_state.extracted_data:
    df_results = pd.DataFrame(st.session_state.extracted_data)
    
    st.markdown("---")
    st.subheader("📊 Extraction Statistics & Metrics")
    
    # Calculate statistics
    success_count = df_results[df_results["Status"] == "Success"]["Source File"].nunique()
    total_invoices = df_results["Source File"].nunique()
    total_parts = len(df_results[df_results["Status"] == "Success"])
    total_qty = df_results["Quantity"].sum()
    
    m_col1, m_col2, m_col3, m_col4 = st.columns(4)
    with m_col1:
        st.markdown(
            f'<div class="metric-card">'
            f'<div class="metric-val">{total_invoices}</div>'
            f'<div class="metric-lbl">Total Uploaded</div>'
            f'</div>', 
            unsafe_allow_html=True
        )
    with m_col2:
        st.markdown(
            f'<div class="metric-card">'
            f'<div class="metric-val">{success_count}</div>'
            f'<div class="metric-lbl">Successfully Parsed</div>'
            f'</div>', 
            unsafe_allow_html=True
        )
    with m_col3:
        st.markdown(
            f'<div class="metric-card">'
            f'<div class="metric-val">{total_parts}</div>'
            f'<div class="metric-lbl">Invoices Extracted</div>'
            f'</div>', 
            unsafe_allow_html=True
        )
    with m_col4:
        st.markdown(
            f'<div class="metric-card">'
            f'<div class="metric-val">{int(total_qty):,}</div>'
            f'<div class="metric-lbl">Total Quantity</div>'
            f'</div>', 
            unsafe_allow_html=True
        )
        
    st.markdown("---")
    
    tab_data, tab_markdown, tab_logs = st.tabs([
        "📋 Extracted Excel Table", 
        "📄 LlamaParse Markdown View", 
        "⚙️ Processing Logs"
    ])
    
    with tab_data:
        st.markdown("### Extracted Invoice Data")
        st.markdown("Below is the tabular data extracted from the invoice(s).")
        
        # Display table with styled status
        def format_status(val):
            if val == "Success":
                return "color: green; font-weight: bold;"
            elif "Failed" in str(val):
                return "color: red; font-weight: bold;"
            else:
                return "color: orange; font-weight: bold;"
                
        styled_df = df_results.style.applymap(format_status, subset=["Status"])
        st.dataframe(styled_df, use_container_width=True)
        
        # Excel download — exclude error rows and internal columns
        excel_df = df_results[df_results["Status"] != "Error"][["Supplier Name", "Invoice No", "Invoice Date", "Part No", "Quantity"]].copy()
        
        excel_data = generate_styled_excel(excel_df)
        
        st.download_button(
            label="📥 Download Extracted Data in Excel Format",
            data=excel_data,
            file_name="extracted_invoice_details.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary"
        )
        
    with tab_markdown:
        st.markdown("### Raw Parsed Markdown")
        st.markdown("Select a file to inspect the raw Markdown text generated by LlamaParse. This helps verify layout mapping.")
        selected_file = st.selectbox("Select Invoice File", list(st.session_state.parsed_markdowns.keys()))
        if selected_file:
            st.markdown("---")
            st.markdown(st.session_state.parsed_markdowns[selected_file])
            
    with tab_logs:
        st.markdown("### Execution logs")
        for log in st.session_state.processing_log:
            if "❌" in log:
                st.error(log)
            elif "✅" in log:
                st.success(log)
            else:
                st.info(log)
else:
    st.markdown("---")
    st.info("ℹ️ Upload files and click **Process & Extract Invoices** to see results.")
