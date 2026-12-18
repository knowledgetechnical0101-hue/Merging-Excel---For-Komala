# app.py
import streamlit as st
import pdfplumber
import pandas as pd
import re
from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="SAP Invoice OCR Extractor", layout="wide")

st.title("📄 SAP Invoice OCR Extractor")
st.markdown(
    "Upload SAP Invoice PDFs (Petrol / Diesel / Autogas) to extract invoice "
    "details and export to Excel."
)

uploaded_files = st.file_uploader(
    "Upload SAP Invoice PDFs",
    type=["pdf"],
    accept_multiple_files=True
)

# ---------------------------------------------------------
# OUTPUT COLUMN ORDER
# ---------------------------------------------------------

COLUMNS = [
    "SAP No", "Invoice No", "Invoice Date",
    "Material Code", "Description", "Quantity", "Unit",
    "Rate", "Basic Value",
    "Other Levies", "Transportation Charges",
    "Local Sales Tax %", "Local Sales Tax Value",
    "CGST %", "CGST Value",
    "SGST %", "SGST Value",
    "IGST %", "IGST Value",
    "Total Value", "Round Off", "Grand Total",
]

NUMERIC_COLUMNS = [
    "Quantity", "Rate", "Basic Value", "Other Levies",
    "Transportation Charges", "Local Sales Tax %",
    "Local Sales Tax Value", "CGST %", "CGST Value", "SGST %",
    "SGST Value", "IGST %", "IGST Value", "Total Value",
    "Round Off", "Grand Total",
]

AMT = r'(-?[\d,]+\.\d+)'


def to_num(value):
    """'1,23,456.70' -> 123456.7 ; '' / None -> None"""
    if value is None or value == "":
        return None
    try:
        return float(str(value).replace(",", ""))
    except ValueError:
        return None


# ---------------------------------------------------------
# EXTRACT TEXT FROM PDF (robust version)
# ---------------------------------------------------------

def extract_text_from_pdf(pdf_file):
    full_text = ""

    # Always read fresh bytes (the pointer may have moved on Streamlit reruns)
    pdf_file.seek(0)
    pdf_bytes = pdf_file.read()

    if not pdf_bytes:
        raise ValueError(f"'{pdf_file.name}' is empty.")

    if not pdf_bytes.lstrip().startswith(b"%PDF"):
        raise ValueError(f"'{pdf_file.name}' is not a valid PDF file.")

    try:
        with pdfplumber.open(BytesIO(pdf_bytes)) as pdf:
            for page in pdf.pages:
                text = page.extract_text()
                if text:
                    full_text += text + "\n"

    except Exception as e:
        # Fallback to PyMuPDF if pdfplumber / pdfminer fails
        try:
            import fitz  # PyMuPDF

            full_text = ""
            doc = fitz.open(stream=pdf_bytes, filetype="pdf")

            if doc.needs_pass:
                doc.close()
                raise ValueError("PDF is password-protected.")

            for page in doc:
                full_text += page.get_text() + "\n"
            doc.close()

        except Exception as e2:
            raise ValueError(
                f"Could not read '{pdf_file.name}'. "
                f"pdfplumber error: {repr(e.__cause__ or e)} | "
                f"fallback error: {repr(e2)}"
            )

    return full_text


# ---------------------------------------------------------
# EXTRACT INVOICE DETAILS
# ---------------------------------------------------------

def extract_header(text):
    """Invoice-level fields common to every row of the invoice."""

    header = {}

    # SAP No  -> "SAP Entry no. 7013400449"  OR  "SAP Doc no.7012927750"
    m = re.search(r'SAP\s+(?:Entry|Doc)\s+no\.?\s*(\d+)', text, re.IGNORECASE)
    header["SAP No"] = m.group(1) if m else ""

    # Invoice No
    #   Autogas : KA5539142469      (2 letters + 10 digits)
    #   Petrol  : 20274324B095973   (8 digits + letter + 6 digits)
    m = (
        re.search(r'\b([A-Z]{2}\d{10})\b', text)
        or re.search(r'\b(\d{8}[A-Z]\d{6})\b', text)
    )
    header["Invoice No"] = m.group(1) if m else ""

    # Invoice Date -> "Date 24-Nov-26"  OR  "Date09-Nov-26"
    m = (
        re.search(r'Date\s*(\d{2}-[A-Za-z]{3}-\d{2,4})', text)
        or re.search(r'\b(\d{2}-[A-Za-z]{3}-\d{2,4})\b', text)
    )
    header["Invoice Date"] = m.group(1) if m else ""

    # Round Off
    m = re.search(r'ZRND\s+Rounding Difference\s+' + AMT, text)
    header["Round Off"] = to_num(m.group(1)) if m else 0.0

    # Grand Total (line that starts with "Total")
    m = (
        re.search(r'^Total\s+' + AMT + r'\s*$', text, re.MULTILINE)
        or re.search(r'^Total\s+' + AMT, text, re.MULTILINE)
    )
    header["Grand Total"] = to_num(m.group(1)) if m else None

    return header


def extract_invoice_details(text):

    header = extract_header(text)
    lines = [ln.strip() for ln in text.splitlines()]

    # -----------------------------------------------------
    # Find every material line, e.g.
    #   10 16730 EBMS 5.000 KL 2710 12 42.
    #   10 90100 AUTO - LPG 2.100 TO 271119
    # -----------------------------------------------------
    material_re = re.compile(
        r'^(\d+)\s+(\d{4,})\s+(.+?)\s+(\d+\.\d+)\s+(KL|TO|MT|KG|LTR|L|NOS|EA)\b'
    )

    starts = [i for i, ln in enumerate(lines) if material_re.match(ln)]

    extracted_rows = []

    for n, start in enumerate(starts):

        end = starts[n + 1] if n + 1 < len(starts) else len(lines)
        block_lines = lines[start:end]
        block = "\n".join(block_lines)

        m = material_re.match(lines[start])

        row = {col: None for col in COLUMNS}

        row["SAP No"] = header["SAP No"]
        row["Invoice No"] = header["Invoice No"]
        row["Invoice Date"] = header["Invoice Date"]
        row["Material Code"] = m.group(2)
        row["Description"] = m.group(3).strip()
        row["Quantity"] = to_num(m.group(4))
        row["Unit"] = m.group(5)

        # ---- Rate & Basic value -------------------------
        # Petrol/Diesel : BASIC DESTINATION PRICE 5.000 KL 82298.460 KL 411492.30
        # Autogas       : ZAVL Transaction Value 2.100 TO 106868.560 TO 224423.98
        r = re.search(
            r'(?:BASIC DESTINATION PRICE|ZAVL\s+Transaction Value)\s+'
            r'\d+\.\d+\s+[A-Z]+\s+' + AMT + r'\s+[A-Z]+\s+' + AMT,
            block
        )
        if r:
            row["Rate"] = to_num(r.group(1))
            row["Basic Value"] = to_num(r.group(2))

        # ---- Other levies (Autogas) ---------------------
        # ZMLV Other Levies - Value 16.570 TO 34.80
        r = re.search(r'ZMLV\s+Other Levies.*?' + AMT + r'\s*$', block, re.MULTILINE)
        if r:
            row["Other Levies"] = to_num(r.group(1))

        # ---- Transportation charges (Autogas) -----------
        r = re.search(r'NET TRANSPORTATION CHARGES\s*%?\s*' + AMT, block)
        if r:
            row["Transportation Charges"] = to_num(r.group(1))

        # ---- Local sales tax (Petrol/Diesel) ------------
        r = re.search(r'ZLST\s+Local sales tax\s+([\d.]+)\s*%\s+' + AMT, block)
        if r:
            row["Local Sales Tax %"] = to_num(r.group(1))
            row["Local Sales Tax Value"] = to_num(r.group(2))

        # ---- GST (Autogas) ------------------------------
        r = re.search(r'JOCG\s+IN:\s*Central Tax\s+([\d.]+)\s*%\s+' + AMT, block)
        if r:
            row["CGST %"] = to_num(r.group(1))
            row["CGST Value"] = to_num(r.group(2))

        r = re.search(r'JOSG\s+IN:\s*State Tax\s+([\d.]+)\s*%\s+' + AMT, block)
        if r:
            row["SGST %"] = to_num(r.group(1))
            row["SGST Value"] = to_num(r.group(2))

        r = re.search(r'JOIG\s+IN:\s*Integrated Tax\s+([\d.]+)\s*%\s+' + AMT, block)
        if r:
            row["IGST %"] = to_num(r.group(1))
            row["IGST Value"] = to_num(r.group(2))

        # ---- Total for material -------------------------
        r = re.search(r'Total for material\s+' + AMT, block)
        if r:
            row["Total Value"] = to_num(r.group(1))

        row["Round Off"] = header["Round Off"]
        row["Grand Total"] = header["Grand Total"]

        extracted_rows.append(row)

    return extracted_rows


# ---------------------------------------------------------
# CREATE PROFESSIONAL EXCEL
# ---------------------------------------------------------

def create_excel(df):

    wb = Workbook()
    ws = wb.active
    ws.title = "SAP Invoice Report"

    num_cols = len(df.columns)
    numeric_idx = {
        i + 1 for i, c in enumerate(df.columns) if c in NUMERIC_COLUMNS
    }

    # -----------------------------------------------------
    # TITLE
    # -----------------------------------------------------

    ws.merge_cells(
        start_row=1, start_column=1,
        end_row=1, end_column=num_cols
    )

    title_cell = ws["A1"]
    title_cell.value = "SAP INVOICE OCR EXTRACTION REPORT"
    title_cell.font = Font(bold=True, size=16, color="FFFFFF")
    title_cell.fill = PatternFill("solid", fgColor="1F4E78")
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    # -----------------------------------------------------
    # ADD DATAFRAME
    # -----------------------------------------------------

    thin = Side(border_style="thin", color="000000")

    for row_idx, row in enumerate(
        dataframe_to_rows(df, index=False, header=True),
        start=3
    ):

        for col_idx, value in enumerate(row, start=1):

            # pandas NaN -> empty cell
            if isinstance(value, float) and pd.isna(value):
                value = None

            cell = ws.cell(row=row_idx, column=col_idx, value=value)

            if row_idx == 3:  # HEADER STYLE
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="4F81BD")
                cell.alignment = Alignment(
                    horizontal="center", vertical="center", wrap_text=True
                )
            elif col_idx in numeric_idx:
                cell.number_format = "#,##0.00"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center")

            cell.border = Border(left=thin, right=thin, top=thin, bottom=thin)

    # -----------------------------------------------------
    # AUTO WIDTH (skip merged title row)
    # -----------------------------------------------------

    for col_idx in range(1, num_cols + 1):

        max_length = 0
        column = get_column_letter(col_idx)

        for row_idx in range(3, ws.max_row + 1):
            value = ws.cell(row=row_idx, column=col_idx).value
            if value is not None:
                text = f"{value:,.2f}" if isinstance(value, float) else str(value)
                max_length = max(max_length, len(text))

        ws.column_dimensions[column].width = max_length + 5

    ws.freeze_panes = "A4"

    # -----------------------------------------------------
    # SAVE EXCEL
    # -----------------------------------------------------

    excel_buffer = BytesIO()
    wb.save(excel_buffer)
    excel_buffer.seek(0)

    return excel_buffer


# ---------------------------------------------------------
# MAIN
# ---------------------------------------------------------

if uploaded_files:

    all_invoice_data = []

    with st.spinner("Processing SAP Invoices..."):

        for uploaded_file in uploaded_files:

            try:
                text = extract_text_from_pdf(uploaded_file)

                if not text.strip():
                    st.warning(
                        f"⚠️ No text found in {uploaded_file.name} "
                        f"(scanned image? it would need real OCR)."
                    )
                    continue

                extracted_data = extract_invoice_details(text)

                if extracted_data:
                    all_invoice_data.extend(extracted_data)
                else:
                    st.warning(
                        f"⚠️ No material lines matched in {uploaded_file.name}."
                    )

            except Exception as e:
                st.error(f"❌ {uploaded_file.name}: {e}")

    if all_invoice_data:

        df = pd.DataFrame(all_invoice_data, columns=COLUMNS)

        # Drop columns that are empty for every uploaded invoice
        # (e.g. no IGST anywhere) to keep the report clean
        df = df.dropna(axis=1, how="all")

        st.success("✅ Invoice Data Extracted Successfully")

        st.dataframe(df, use_container_width=True)

        excel_file = create_excel(df)

        st.download_button(
            label="📥 Download Professional Excel Report",
            data=excel_file,
            file_name="SAP_Invoice_Extraction_Report.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    else:

        st.error("❌ No invoice data detected.")


# ---------------------------------------------------------
# FOOTER
# ---------------------------------------------------------

st.markdown("---")
st.caption("Developed for SAP OCR Invoice Extraction")
