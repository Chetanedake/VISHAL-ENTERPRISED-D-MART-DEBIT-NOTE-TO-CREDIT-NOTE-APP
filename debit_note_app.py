import base64, io, json, re
import pandas as pd
import streamlit as st
from PIL import Image
import anthropic

MODEL = "claude-sonnet-5-5"

PROMPT = """This is a D-Mart (Avenue Supermarts Ltd) PURCHASE RETURN DEBIT NOTE photo.
Extract the data and return ONLY valid JSON, no markdown, in exactly this format:
{
 "header": {"vendor_code": "", "vendor_name": "", "vendor_gstin": "",
            "debit_grn_no": "", "debit_grn_date": "DD.MM.YYYY",
            "internal_ref_no": "", "po_number": "", "vendor_invoice_no": "", "vendor_invoice_date": "",
            "dmart_store": "", "dmart_gstin": "",
            "total_qty": "", "total_gross": "", "total_sgst": "",
            "total_cgst": "", "total_amount": ""},
 "items": [{"sr_no": "", "article": "", "description": "", "hsn": "",
            "uom": "", "qty": "", "unit_cost": "", "gross": "",
            "sgst_percent": "", "sgst_amount": "", "cgst_percent": "",
            "cgst_amount": "", "amount": ""}]
}
Rules:
- The HSN is written inside the description like [HSN No:19059010]; put only the
  number in "hsn" and remove the bracket part from "description".
- Numbers as plain text without commas. Use "" if a field is not visible.
- Read every row of the table. Do not guess or calculate numbers."""


def to_b64(file):
    img = Image.open(file).convert("RGB")
    img.thumbnail((2000, 2000))
    buf = io.BytesIO()
    img.save(buf, "JPEG", quality=90)
    return base64.standard_b64encode(buf.getvalue()).decode()


def read_note(client, file):
    msg = client.messages.create(
        model=MODEL,
        max_tokens=4000,
        messages=[{
            "role": "user",
            "content": [
                {"type": "image", "source": {"type": "base64",
                                             "media_type": "image/jpeg",
                                             "data": to_b64(file)}},
                {"type": "text", "text": PROMPT},
            ],
        }],
    )
    text = "".join(b.text for b in msg.content if b.type == "text")
    text = re.sub(r"```json|```", "", text).strip()
    return json.loads(text)


st.set_page_config(page_title="Debit Note to Excel", layout="wide")
st.title("Debit Note → Excel")

def secret(k):
    try:
        return st.secrets.get(k, "")
    except Exception:
        return ""


# --- Password gate (so only you can use the app) ---
app_pw = secret("APP_PASSWORD")
if app_pw:
    if st.session_state.get("auth") != True:
        pw = st.text_input("Password", type="password")
        if pw == app_pw:
            st.session_state.auth = True
            st.rerun()
        elif pw:
            st.error("Chukicha password")
        st.stop()

# API key: from Streamlit secrets, else typed in sidebar (local use)
api_key = secret("ANTHROPIC_API_KEY") or st.sidebar.text_input(
    "Anthropic API Key", type="password")

st.sidebar.markdown("### Tally defaults")
SALES_LEDGER = st.sidebar.text_input("Sales ledger", "Goods Return Received")
REASON = st.sidebar.text_input("Reason for Issuing Note", "01-Sales Return")


def num(x):
    try:
        return float(str(x).replace(",", ""))
    except Exception:
        return x


def build_row(h, it, fname):
    # Columns are in the same order as the Tally Credit Note screens
    return {
        "Voucher Date": h.get("debit_grn_date", ""),
        "Party Name": h.get("dmart_store", ""),
        "Sales Ledger": SALES_LEDGER,
        "Item Name": it.get("description", ""),
        "Qty": num(it.get("qty", "")),
        "UOM": it.get("uom", ""),
        "Rate": num(it.get("unit_cost", "")),
        "Amount": num(it.get("gross", "")),
        "CGST %": num(it.get("cgst_percent", "")),
        "CGST Amt": num(it.get("cgst_amount", "")),
        "SGST %": num(it.get("sgst_percent", "")),
        "SGST Amt": num(it.get("sgst_amount", "")),
        "Line Total": num(it.get("amount", "")),
        "Original Invoice No": h.get("vendor_invoice_no", ""),   # blank if not on note
        "Original Invoice Date": h.get("vendor_invoice_date", ""),
        "Reason for Note": REASON,
        "Buyer's Debit Note No": h.get("internal_ref_no", ""),
        "Vendor": h.get("vendor_name", ""),
        "Debit GRN No": h.get("debit_grn_no", ""),
        "PO No": h.get("po_number", ""),
        "Article": it.get("article", ""),
        "HSN": it.get("hsn", ""),
        "Note Total": num(h.get("total_amount", "")),
        "File": fname,
    }
if "rows" not in st.session_state:
    st.session_state.rows = []

mode = st.radio("Photo kasa ghyaycha?", ["Camera ne click kara", "Gallery madhun upload kara"])
files = []
if mode.startswith("Camera"):
    shot = st.camera_input("Photo kadha")
    if shot:
        files = [shot]
else:
    files = st.file_uploader("Photos nivda (ek kinva jast)",
                             type=["jpg", "jpeg", "png"],
                             accept_multiple_files=True)

if files and st.button("Vacha ani table madhe add kara"):
    if not api_key:
        st.error("Sidebar madhe API key tak.")
    else:
        client = anthropic.Anthropic(api_key=api_key)
        for f in files:
            with st.spinner(f"Reading {f.name}..."):
                try:
                    data = read_note(client, f)
                    h = data["header"]
                    try:
                        s_amt = round(sum(float(i["amount"]) for i in data["items"]), 2)
                        t_amt = round(float(h["total_amount"]), 2)
                        if abs(s_amt - t_amt) > 0.05:
                            st.warning(f"{f.name}: lines cha total {s_amt} ani debit note cha total {t_amt} jul-at nahi. Tapasa!")
                        else:
                            st.success(f"{f.name}: total {t_amt} barobar ahe ✔")
                    except Exception:
                        pass
                    for it in data["items"]:
                        st.session_state.rows.append(build_row(h, it, f.name))
                except Exception as e:
                    st.error(f"{f.name}: {e}")

if st.session_state.rows:
    st.subheader("Table (edit kara)")
    df = pd.DataFrame(st.session_state.rows)
    edited = st.data_editor(df, num_rows="dynamic", use_container_width=True)
    buf = io.BytesIO()
    edited.to_excel(buf, index=False, engine="openpyxl")
    st.download_button("Excel download kara", buf.getvalue(),
                       file_name="debit_notes.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    if st.button("Table clear kara"):
        st.session_state.rows = []
        st.rerun()
