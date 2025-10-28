
import io, re
from datetime import datetime
from typing import List, Dict
import pandas as pd
import streamlit as st
from pdfminer.high_level import extract_text

st.set_page_config(page_title="FINSA PDF → CSV Extractor", layout="centered")
st.title("FINSA PDF → Excel (CSV) – One-click Export")
st.caption("Upload FINSA quote PDFs, get perfectly-mapped CSVs. Built for accuracy.")

MAX_FILE_MB = 25
ALLOWED_TYPES = ["pdf"]

# REQUIRED set is enforced only if the columns are present in the output mapping,
# otherwise we warn instead of hard failing.
REQUIRED_FIELDS = ["QuoteNumber", "Company", "QuoteDate", "CurrencyCode", "TotalSales"]
NUMERIC_FIELDS = ["TotalSales", "Quantity"]

DEFAULT_COLS: List[str] = [
    "ReferralManager","ReferralEmail","Brand","QuoteNumber","QuoteDate",
    "Company","FirstName","LastName","ContactEmail","ContactPhone",
    "CurrencyCode","ContactName","Country","manufacturer_Name","item_id",
    "item_desc","Quantity","TotalSales","PDF","CustomerNumber",
    "UnitSales","Unit_Cost","sales_cost","cust_type","QuoteComment",
    "Created_By","quote_line_no","DemoQuote"
]

@st.cache_data(show_spinner=False)
def _extract_text(file_bytes: bytes) -> str:
    import io as _io
    return extract_text(_io.BytesIO(file_bytes))

def _to_title(s: str) -> str:
    return " ".join(w.capitalize() for w in s.strip().split())

# --- Broader patterns ---
DATE_RX = re.compile(r"\b([0-3]\d/[01]\d/\d{4})\b")

# Quote number patterns: handle 'Número', 'Numero', 'No', 'N°', and 'Numero de cotizacion'
QNUM_RXS = [
    re.compile(r"(?i)(?:\bN[uú]mero(?:\s+de\s+cotizaci[oó]n)?|Numero(?:\s+de\s+cotizacion)?|No\.?|N°)\s*:?\s*\n?(\d{4,})"),
    re.compile(r"(?i)(\d{4,})\s*\nN[uú]mero\s*:")  # line before 'Número:' (observed in FINSA)
]

# Company labels: 'Cliente', 'Customer', 'Empresa', 'Compañía'
COMPANY_RXS = [
    re.compile(r"(?i)Cliente\s*\n([^\n]+)"),
    re.compile(r"(?i)Customer\s*\n([^\n]+)"),
    re.compile(r"(?i)Empresa\s*\n([^\n]+)"),
    re.compile(r"(?i)Compa[nñ][ií]a\s*\n([^\n]+)")
]

ATTN_RX = re.compile(r"(?i)AT'N\s*\n([^\n]+)")
PHONE_RX = re.compile(r"(?i)Tel[eé]fono:\s*([^\n]+)")
CUR_RX = re.compile(r"(?i)Moneda:\s*([A-Z]{3})")
SIGN_RX = re.compile(r"(?i)Atentamente\s*\n([A-ZÁÉÍÓÚÑ ]{3,})")
ITEM_BLOCK_RX = re.compile(r"MODELO.+?\n(.*?)\nSub-Total", re.S)

def find_first(rx_list, text):
    for rx in rx_list:
        m = rx.search(text)
        if m:
            return m
    return None

def parse_pdf_bytes(name: str, data: bytes, out_cols: List[str], debug: bool=False) -> Dict[str, str]:
    raw = _extract_text(data)
    compact = re.sub(r"[ \t]+", " ", raw)
    compact = re.sub(r"\n+", "\n", compact)
    lines = [ln for ln in raw.splitlines() if ln.strip()]

    # Quote number (try multiple patterns)
    qnum = ""
    m_qn = find_first(QNUM_RXS, raw)
    if m_qn:
        qnum = m_qn.group(1).strip()

    # Fallback: if still blank, look for a 4-8 digit block near the word Cotización
    if not qnum:
        for i, ln in enumerate(lines):
            if re.search(r"(?i)cotizaci[oó]n", ln):
                # look within next 5 lines for a pure number
                window = lines[max(0, i-2): i+6]
                cand = next((x.strip() for x in window if re.fullmatch(r"\d{4,8}", x.strip())), "")
                if cand:
                    qnum = cand
                    break

    # Date
    qdate = ""
    m_date = DATE_RX.search(raw)
    if m_date:
        qdate = datetime.strptime(m_date.group(1), "%d/%m/%Y").strftime("%m/%d/%Y")

    # Lead/customer number at very top (optional)
    lead_no = lines[0].strip() if lines and re.match(r"^\d{5,}$", lines[0].strip()) else ""

    # Company
    company = ""
    m_co = find_first(COMPANY_RXS, raw)
    if m_co:
        company = m_co.group(1).strip()
    else:
        # Fallback: next two uppercase lines after 'Cliente' token anywhere
        for i, ln in enumerate(lines):
            if re.search(r"(?i)cliente", ln):
                tail = lines[i+1:i+4]
                uppers = [t.strip() for t in tail if t.strip() and (t.isupper() or t.istitle())]
                if uppers:
                    company = uppers[0]
                    break

    company_combined = f"{lead_no}\n{_to_title(company)}" if lead_no and company else _to_title(company)

    # AT'N contact
    first_name = last_name = ""
    m_attn = ATTN_RX.search(raw)
    if m_attn:
        parts = [p for p in m_attn.group(1).title().split() if p]
        if parts:
            first_name = parts[0]
            last_name = " ".join(parts[1:])

    # Phone
    phone = ""
    m_phone = PHONE_RX.search(raw)
    if m_phone:
        phone = m_phone.group(1).strip()

    # Currency
    currency = ""
    m_cur = CUR_RX.search(raw)
    if m_cur:
        currency = m_cur.group(1)

    # Salesperson signature
    referral_mgr = ""
    m_sig = SIGN_RX.search(raw)
    if m_sig:
        referral_mgr = m_sig.group(1).title().strip()

    # Totals
    def find_amount(lbl: str) -> str:
        matches = list(re.finditer(rf"(?i){lbl}\s*\n?\s*([\d\.,]+)", raw))
        return matches[-1].group(1).replace(",", "") if matches else ""
    subtotal = find_amount("Sub-?Total")
    tax = find_amount("Impto Normal|IVA|Impuesto")
    total = find_amount("Total")

    # Items
    item_id = item_desc = qty = ""
    m_block = ITEM_BLOCK_RX.search(raw)
    if m_block:
        block = re.sub(r"\n+", "\n", m_block.group(1).strip())
        first_line = [ln for ln in block.splitlines() if ln.strip()][0]
        q_matches = re.findall(r"(\d+(?:\.\d{1,2})?)\s*(?:PZA|KIT|PZAS|SET|UND|PCS)?", first_line)
        if q_matches:
            qty = q_matches[-1]
        m_model = re.search(r"([A-Z0-9][A-Z0-9\-]{5,})", first_line)
        if m_model:
            cand = m_model.group(1)
            if cand not in {"KIT","PZA","SET","UND","PCS"} and len(cand) >= 6:
                item_id = cand
        desc = first_line
        if item_id:
            desc = desc.replace(item_id, "").strip()
        desc = re.sub(r"\s+\d+(?:\.\d{2})?\s*(?:PZA|KIT|PZAS|SET|UND|PCS)?\s*[\d,]*\.\d{2}.*$", "", desc).strip()
        item_desc = desc

    # Build row
    row = {col: "" for col in out_cols}
    row.update({
        "ReferralManager": referral_mgr,
        "Brand": "FINSA",
        "QuoteNumber": qnum,
        "QuoteDate": qdate,
        "Company": company_combined,
        "FirstName": first_name,
        "LastName": last_name,
        "ContactPhone": phone,
        "CurrencyCode": currency,
        "Country": "Mexico" if currency == "MXN" else "",
        "manufacturer_Name": "FINSA",
        "item_id": item_id,
        "item_desc": item_desc,
        "Quantity": qty,
        "TotalSales": total,
        "PDF": name,
        "ContactName": f"{first_name} {last_name}".strip(),
    })

    if debug:
        row["_DEBUG_raw_preview"] = raw[:2000]
        row["_DEBUG_quote_match"] = qnum
        row["_DEBUG_company_match"] = company

    return row

# Sidebar controls
st.sidebar.header("Output Mapping")
mapping_file = st.sidebar.file_uploader(
    "Optional: Upload a CSV with the exact column order you want (use your sample as a template)",
    type=["csv"],
    help="If omitted, a default column set is used."
)
if mapping_file is not None:
    try:
        mapping_cols = pd.read_csv(mapping_file, nrows=0).columns.tolist()
    except Exception:
        st.sidebar.error("Couldn't read your CSV header; falling back to defaults.")
        mapping_cols = DEFAULT_COLS
else:
    mapping_cols = DEFAULT_COLS

st.sidebar.subheader("Validation & Limits")
enhanced_checks = st.sidebar.checkbox("Enable strict validation", value=True)
validate_only_present = st.sidebar.checkbox("Validate only fields present in mapping", value=True)
show_debug = st.sidebar.checkbox("Show debug columns", value=False)
max_file_mb = st.sidebar.number_input("Max file size (MB)", min_value=1, max_value=100, value=MAX_FILE_MB)

files = st.file_uploader("Upload one or more FINSA PDF quotes", type=ALLOWED_TYPES, accept_multiple_files=True)

process = st.button("🔄 Extract to CSV", use_container_width=True)

if process:
    if not files:
        st.warning("Please upload at least one PDF.")
        st.stop()

    rows, errors = [], []

    with st.spinner("Parsing PDFs…"):
        for f in files:
            if f.size > max_file_mb * 1024 * 1024:
                errors.append(f"{f.name}: exceeds size limit ({max_file_mb} MB).")
                continue
            try:
                row = parse_pdf_bytes(f.name, f.read(), mapping_cols, debug=show_debug)
                rows.append(row)
            except Exception as e:
                errors.append(f"{f.name}: {e}")

    if errors:
        st.error("\n".join(errors))

    if rows:
        # If debug requested, union debug cols into mapping
        if show_debug:
            for dbg in ["_DEBUG_raw_preview","_DEBUG_quote_match","_DEBUG_company_match"]:
                if dbg not in mapping_cols:
                    mapping_cols.append(dbg)

        df = pd.DataFrame(rows, columns=mapping_cols)

        if enhanced_checks:
            problems = []
            req = [c for c in REQUIRED_FIELDS if (not validate_only_present) or (c in df.columns)]
            for idx, r in df.iterrows():
                for col in req:
                    if not str(r.get(col, "")).strip():
                        problems.append(f"Row {idx+1}: Missing required '{col}'")
                for col in [c for c in NUMERIC_FIELDS if c in df.columns]:
                    val = str(r.get(col, "")).strip()
                    if val and not re.match(r"^-?\d+(?:\.\d+)?$", val):
                        problems.append(f"Row {idx+1}: '{col}' must be numeric (got '{val}')")
            if problems:
                st.error("Validation failed. Please review:")
                st.code("\n".join(problems), language="text")
                st.stop()

        st.success(f"Parsed {len(rows)} file(s) successfully.")
        st.dataframe(df, use_container_width=True)

        csv_bytes = df.to_csv(index=False).encode("utf-8-sig")
        st.download_button(
            "⬇️ Download CSV",
            data=csv_bytes,
            file_name="finsa_parsed.csv",
            mime="text/csv",
            use_container_width=True,
        )

st.markdown("---")
st.caption("v2: broader parsing for QuoteNumber/Company, optional 'validate only present fields', and a debug panel to see matches and raw preview.")
