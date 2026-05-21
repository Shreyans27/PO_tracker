import streamlit as st
import pandas as pd
import pdfplumber
import re
import io
import os
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────────────────────────────────────
# SMART HEADER DETECTION
# ─────────────────────────────────────────────────────────────────────────────

def find_header_row(file, sheet_name=0) -> int:
    """
    Scans rows top-down and returns the index of the first row that looks like
    a real header: at least 3 non-null string cells where the majority are
    short strings (not numbers, not date titles).
    Handles multiline cell headers (\n in cell value).
    Works regardless of whether the header is at row 0, 3, 5, etc.
    """
    xl    = pd.ExcelFile(file)
    sheet = xl.book.worksheets[
        sheet_name if isinstance(sheet_name, int)
        else xl.sheet_names.index(sheet_name)
    ]
    for i, row in enumerate(sheet.iter_rows(values_only=True)):
        non_null = [c for c in row if c is not None]
        if len(non_null) < 3:
            continue

        # Count how many cells look like header labels:
        # - must be a string
        # - first line (before any \n) is short
        # - not a date, not purely numeric
        header_like = 0
        for c in non_null:
            if not isinstance(c, str):
                continue
            first_line = c.split('\n')[0].strip()
            if len(first_line) > 40:
                continue
            if re.search(r'\d{2}[./]\d{2}[./]\d{4}', first_line):
                continue
            header_like += 1

        # Row is a header if majority of non-null cells look like labels
        if header_like >= max(3, len(non_null) * 0.5):
            return i

    return 0  # fallback


def read_excel_smart(file, sheet_name=0, **kwargs) -> pd.DataFrame:
    """Read an Excel sheet, auto-detecting the header row."""
    header_row = find_header_row(file, sheet_name)
    if hasattr(file, 'seek'):
        file.seek(0)
    df = pd.read_excel(file, sheet_name=sheet_name, header=header_row, **kwargs)
    # Coerce all column names to str — prevents 'X in col' failing on float NaN columns
    df.columns = [str(c).strip() for c in df.columns]
    return df


# ─────────────────────────────────────────────────────────────────────────────
# SKU MASTER PARSING
# ─────────────────────────────────────────────────────────────────────────────

def parse_sku_master(file) -> tuple[pd.DataFrame, pd.DataFrame]:
    """
    Returns (sku_df, loc_df).

    sku_df columns: material_id, material_description, product_number,
                    pack_size, factory, outsourced

    loc_df columns: city, city_code, state, pincode
    """
    def _pn(desc):
        m = re.match(r'^(\d{6})', str(desc).strip())
        return m.group(1) if m else ''

    def _ps(desc):
        m = re.search(r'pack\s+of\s+(\d+)', str(desc), re.IGNORECASE)
        return int(m.group(1)) if m else 1

    # Inhouse SKUs
    df_in = read_excel_smart(file, sheet_name='SKU Basic Details')
    # Coerce all column names to str so 'X in col' never hits a float NaN
    df_in.columns = [str(c) for c in df_in.columns]
    mat_col  = next(c for c in df_in.columns if 'Material ID'          in c)
    desc_col = next(c for c in df_in.columns if 'Material Description' in c)
    fac_col  = next(c for c in df_in.columns if 'Factory'              in c)
    df_in    = df_in[[mat_col, desc_col, fac_col]].dropna(subset=[mat_col]).copy()
    df_in.columns    = ['material_id', 'material_description', 'factory']
    df_in['outsourced'] = 0

    # Outsourced SKUs
    file.seek(0)
    df_out = read_excel_smart(file, sheet_name='Outsource')
    df_out.columns = [str(c) for c in df_out.columns]
    mat_col2  = next(c for c in df_out.columns if 'Material ID'          in c)
    desc_col2 = next(c for c in df_out.columns if 'Material Description' in c)
    fac_col2  = next(c for c in df_out.columns if 'Factory'              in c)
    df_out    = df_out[[mat_col2, desc_col2, fac_col2]].dropna(subset=[mat_col2]).copy()
    df_out.columns      = ['material_id', 'material_description', 'factory']
    df_out['outsourced'] = 1

    # Combine
    df_all = pd.concat([df_in, df_out], ignore_index=True).drop_duplicates(subset=['material_id'])
    df_all['product_number'] = df_all['material_description'].apply(_pn)
    df_all['pack_size']      = df_all['material_description'].apply(_ps)

    # Delivery locations
    file.seek(0)
    df_loc = read_excel_smart(file, sheet_name='PO Tracker')
    df_loc.columns = [str(c) for c in df_loc.columns]
    df_loc = (
        df_loc
        .rename(columns={
            'Cities':    'city',
            'City Code': 'city_code',
            'State':     'state',
            'Pin Code':  'pincode',
        })
        .dropna(subset=['city'])[['city', 'city_code', 'state', 'pincode']]
        .copy()
    )
    df_loc['pincode']   = df_loc['pincode'].apply(  lambda x: str(int(float(x))) if pd.notna(x) else '')
    df_loc['city_code'] = df_loc['city_code'].apply(lambda x: str(int(float(x))) if pd.notna(x) else '')

    return df_all, df_loc


# ─────────────────────────────────────────────────────────────────────────────
# FG STOCK PARSING
# ─────────────────────────────────────────────────────────────────────────────

def parse_fg_stock(tvt_file, npf_file, out_file, master_ids: set) -> pd.DataFrame:
    """
    Reads all three FG stock files, filters to master_ids, sums across batches.
    Returns a single DataFrame with columns: material_id, qty, source.
    Smart header detection used for all files.
    """
    frames = []

    # TVT (Factory 1) — sheet index 1 (date-named sheet)
    if tvt_file:
        try:
            df = read_excel_smart(tvt_file, sheet_name=1)
            stock_col = next(c for c in df.columns if 'Stock' in c and 'Batch' in c)
            df['Material'] = df['Material'].astype(str).str.strip()
            df = df[df['Material'].isin(master_ids)]
            agg = df.groupby('Material')[stock_col].sum().reset_index()
            agg.columns = ['material_id', 'qty']
            agg['source'] = 'TVT1'
            frames.append(agg)
        except Exception as e:
            st.warning(f"TVT FG error: {e}")

    # NPF (Factory 2) — sheet 'FG'
    if npf_file:
        try:
            df = read_excel_smart(npf_file, sheet_name='FG')
            qty_col = next(c for c in df.columns if c.upper() == 'QTY')
            df['Material'] = df['Material'].astype(str).str.strip()
            df = df[df['Material'].isin(master_ids)]
            agg = df.groupby('Material')[qty_col].sum().reset_index()
            agg.columns = ['material_id', 'qty']
            agg['source'] = 'NPF'
            frames.append(agg)
        except Exception as e:
            st.warning(f"NPF FG error: {e}")

    # Outsourced — sheet 'Ageing Report'
    if out_file:
        try:
            df = read_excel_smart(out_file, sheet_name='Ageing Report')
            stock_col = next(c for c in df.columns if 'Total Stock' in c and 'Batch' in c)
            df['Material'] = df['Material'].astype(str).str.strip()
            df = df[df['Material'].isin(master_ids)]
            agg = df.groupby('Material')[stock_col].sum().reset_index()
            agg.columns = ['material_id', 'qty']
            agg['source'] = 'Outsourced'
            frames.append(agg)
        except Exception as e:
            st.warning(f"Outsourced FG error: {e}")

    if not frames:
        return pd.DataFrame(columns=['material_id', 'qty', 'source'])

    combined = pd.concat(frames, ignore_index=True)
    # Sum across all sources per material_id for the fg_map lookup
    return combined


# ─────────────────────────────────────────────────────────────────────────────
# LOOKUP HELPERS
# ─────────────────────────────────────────────────────────────────────────────

def lookup_sku(product_number: str, sku_df: pd.DataFrame) -> dict:
    mask = sku_df['product_number'] == str(product_number).strip()
    if mask.any():
        r = sku_df[mask].iloc[0]
        return {
            'material_id':          r['material_id'],
            'material_description': r['material_description'],
            'pack_size':            int(r['pack_size']),
            'factory':              r['factory'],
        }
    return {'material_id': '', 'material_description': '', 'pack_size': 1, 'factory': ''}


def lookup_location(pincode: str, loc_df: pd.DataFrame) -> dict:
    pin_clean = str(pincode).strip().replace('.0', '')
    mask = loc_df['pincode'].astype(str) == pin_clean
    if mask.any():
        r = loc_df[mask].iloc[0]
        return {
            'delivery_location': r['city'],
            'delivery_state':    r['state'],
            'delivery_pincode':  str(r['pincode']),
            'delivery_code':     str(r['city_code']),
        }
    return {'delivery_location': '', 'delivery_state': '', 'delivery_pincode': pin_clean, 'delivery_code': ''}


# ─────────────────────────────────────────────────────────────────────────────
# PDF PARSER
# ─────────────────────────────────────────────────────────────────────────────

def _find(pattern, text, default=''):
    m = re.search(pattern, text)
    return m.group(1).strip() if m else default


def parse_po_pdf(file_bytes: bytes, filename: str,
                 sku_df: pd.DataFrame, loc_df: pd.DataFrame,
                 fg_map: dict) -> tuple[list[dict], list[str]]:
    """
    Parse one PO PDF. All lookups done in-memory from passed DataFrames.
    No database involved.
    """
    warnings = []

    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        full_text = "\n".join(p.extract_text() or '' for p in pdf.pages)

    # ── Header fields ─────────────────────────────────────────────────────────
    po_number = _find(r'(ZHP\w+-PO-\d+)', full_text) or filename

    hdr = re.search(
        r'ZHP\w+-PO-\d+\s+(\d{2}-\w{3}-\d{4})\s+(\d{2}-\w{3}-\d{4})\s+(\d{10,})\s+(\d+)',
        full_text
    )
    if hdr:
        po_date, del_date, acct_no, vendor_id = (
            hdr.group(1), hdr.group(2), hdr.group(3), hdr.group(4)
        )
    else:
        po_date   = _find(r'Purchase Order Date\s*\n?\s*(\d{2}-\w{3}-\d{4})', full_text)
        del_date  = _find(r'Expected Delivery Date\s*\n?\s*(\d{2}-\w{3}-\d{4})', full_text)
        acct_no   = _find(r'Account Number\s*\n?\s*(\d{10,})', full_text)
        vendor_id = _find(r'Vendor Id\s*\n?\s*(\d+)', full_text)

    # ── GSTIN — Bill From (ITC) and Bill To (Zomato) ──────────────────────────
    bill_from_block = _find(r'Bill From\s*:(.*?)(?=Bill To\s*:)',  full_text)
    bill_to_block   = _find(r'Bill To\s*:(.*?)(?=Shipped)',        full_text)
    itc_gstin       = _find(r'GSTIN\s*:\s*([A-Z0-9]{15})', bill_from_block)
    zomato_gstin    = _find(r'GSTIN\s*:\s*([A-Z0-9]{15})', bill_to_block)

    # Fallback
    if not itc_gstin or not zomato_gstin:
        all_gstins    = list(dict.fromkeys(re.findall(r'GSTIN\s*:\s*([A-Z0-9]{15})', full_text)))
        itc_gstin    = itc_gstin    or (all_gstins[0]  if len(all_gstins) > 0 else '')
        zomato_gstin = zomato_gstin or (all_gstins[-1] if len(all_gstins) > 1 else '')

    # ── Pincode → delivery location ───────────────────────────────────────────
    shipped_block = _find(r'Shipped To\s*:(.*?)(?=Purchase Order Number)', full_text, full_text)
    pincode       = _find(r'State\s*:\s*[\w\s]+-(\d{6})', shipped_block)
    if not pincode:
        m6 = re.search(r'\b(\d{6})\b', shipped_block)
        pincode = m6.group(1) if m6 else ''

    loc_info = lookup_location(pincode, loc_df)
    if not loc_info['delivery_location']:
        warnings.append(f"Pincode '{pincode}' not found in PO Tracker")

    # ── Line items ────────────────────────────────────────────────────────────
    lines = full_text.split('\n')
    items = []
    i = 0
    while i < len(lines):
        line     = lines[i].strip()
        prod_hit = re.match(r'^(\d{6})(?:\s+(.*))?$', line)
        if prod_hit:
            prod_num = prod_hit.group(1)
            rest     = prod_hit.group(2) or ''
            for j in range(i + 1, min(i + 9, len(lines))):
                nxt = lines[j].strip()
                if re.match(r'^\d{6}\s', nxt) and not re.search(r'48\d{6}', nxt):
                    break
                rest += ' ' + nxt
                if re.search(r'48\d{6}', rest):
                    i = j
                    break
            item_m = re.search(
                r'(48\d{6})\s+(\d+\.?\d*)\s+(\d+\.?\d*)\s+Count\s+(\d+)\s+(\d+\.?\d*)\s+(\d+\.?\d*)',
                rest
            )
            if item_m and '%' not in rest[:item_m.start()]:
                items.append({
                    'product_number': prod_num,
                    'hsn':            item_m.group(1),
                    'qty_ordered':    float(item_m.group(2)),
                    'price_per_unit': float(item_m.group(3)),
                    'uom':            'Count',
                    'gst_rate':       float(item_m.group(4)),
                    'tax_amount':     float(item_m.group(5)),
                    'total_amount':   float(item_m.group(6)),
                })
        i += 1

    # ── Enrich ────────────────────────────────────────────────────────────────
    rows = []
    for li in items:
        sku = lookup_sku(li['product_number'], sku_df)
        if not sku['material_id']:
            warnings.append(f"Product {li['product_number']} not found in SKU master")

        pack_size      = sku['pack_size']
        price_per_unit = li['price_per_unit']

        rows.append({
            'po_number':              po_number,
            'po_date':                po_date,
            'expected_delivery_date': del_date,
            'account_number':         acct_no,
            'vendor_id':              vendor_id,
            'itc_gstin':              itc_gstin,
            'zomato_gstin':           zomato_gstin,
            'product_number':         li['product_number'],
            'material_id':            sku['material_id'],
            'material_description':   sku['material_description'],
            'hsn':                    li['hsn'],
            'qty_ordered':            li['qty_ordered'],
            'qty_in_pieces':          li['qty_ordered'] * pack_size,
            'pack_size':              pack_size,
            'price_per_unit':         price_per_unit,
            'price_per_piece':        round(price_per_unit / pack_size, 4) if pack_size else 0,
            'uom':                    li['uom'],
            'gst_rate':               li['gst_rate'],
            'tax_amount':             li['tax_amount'],
            'total_amount':           li['total_amount'],
            'delivery_location':      loc_info['delivery_location'],
            'delivery_state':         loc_info['delivery_state'],
            'delivery_pincode':       loc_info['delivery_pincode'],
            'delivery_code':          loc_info['delivery_code'],
            'current_fg':             fg_map.get(sku['material_id'], 0.0),
            'factory':                sku['factory'],
        })

    return rows, warnings


# ─────────────────────────────────────────────────────────────────────────────
# EXCEL EXPORT
# ─────────────────────────────────────────────────────────────────────────────

DISPATCH_COLS = [
    'po_number',               # from PDF
    'po_date',                 # from PDF
    'expected_delivery_date',  # from PDF
    'account_number',          # from PDF
    'vendor_id',               # from PDF
    'itc_gstin',               # from PDF — Bill From (ITC)
    'zomato_gstin',            # from PDF — Bill To (Zomato)
    'product_number',          # from PDF
    'material_id',             # from SKU master
    'material_description',    # from SKU master
    'hsn',                     # from PDF
    'qty_ordered',             # from PDF
    'qty_in_pieces',           # calculated: qty_ordered × pack_size
    'pack_size',               # from SKU master
    'price_per_unit',          # from PDF
    'price_per_piece',         # calculated: price_per_unit / pack_size
    'uom',                     # from PDF
    'gst_rate',                # from PDF
    'tax_amount',              # from PDF
    'total_amount',            # from PDF
    'delivery_location',       # mapped from PO Tracker
    'delivery_state',          # mapped from PO Tracker
    'delivery_pincode',        # mapped from PO Tracker
    'delivery_code',           # mapped from PO Tracker
    'current_fg',              # from FG stock (all sources summed)
    'factory',                 # from SKU master
]

COL_HEADERS = [
    'PO Number', 'PO Date', 'Expected Delivery Date',
    'Account Number', 'Vendor ID',
    'ITC GSTIN', 'Zomato GSTIN',
    'Product Number',
    'Material ID', 'Material Description',
    'HSN', 'Qty Ordered', 'Qty in Pieces', 'Pack Size',
    'Price Per Unit', 'Price Per Piece', 'UoM',
    'GST Rate', 'Tax Amount', 'Total Amount',
    'Delivery Location', 'Delivery State', 'Delivery Pincode', 'Delivery Code',
    'Current FG', 'Factory',
]

COL_WIDTHS = [
    24, 14, 22, 16, 10,
    18, 18,
    14,
    20, 50,
    12, 13, 13, 10,
    14, 14, 8,
    9, 13, 14,
    18, 16, 16, 14,
    14, 14,
]

COL_FORMATS = {
    'qty_ordered':    '#,##0',
    'qty_in_pieces':  '#,##0',
    'pack_size':      '#,##0',
    'price_per_unit': '#,##0.##',
    'price_per_piece':'#,##0.####',
    'gst_rate':       '0"%"',
    'tax_amount':     '#,##0.##',
    'total_amount':   '#,##0.##',
    'current_fg':     '#,##0',
}


def build_dispatch_excel(df: pd.DataFrame) -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Dispatch"

    hdr_fill  = PatternFill("solid", fgColor="1F3864")
    hdr_font  = Font(bold=True, color="FFFFFF", size=10, name="Arial")
    alt_fill  = PatternFill("solid", fgColor="EBF0FA")
    nil_fill  = PatternFill("solid", fgColor="FCE4D6")
    low_fill  = PatternFill("solid", fgColor="FFF2CC")
    ok_fill   = PatternFill("solid", fgColor="E2EFDA")
    data_font = Font(name="Arial", size=9)
    thin      = Side(style='thin', color='C0C0C0')
    bdr       = Border(left=thin, right=thin, top=thin, bottom=thin)

    for ci, (header, width) in enumerate(zip(COL_HEADERS, COL_WIDTHS), start=1):
        cell           = ws.cell(row=1, column=ci, value=header)
        cell.font      = hdr_font
        cell.fill      = hdr_fill
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border    = bdr
        ws.column_dimensions[get_column_letter(ci)].width = width
    ws.row_dimensions[1].height = 32

    fg_col_idx  = DISPATCH_COLS.index('current_fg')    + 1
    pcs_col_idx = DISPATCH_COLS.index('qty_in_pieces') + 1

    for ri, (_, row) in enumerate(df[DISPATCH_COLS].iterrows(), start=2):
        fg_qty    = float(row.get('current_fg',    0) or 0)
        pcs_qty   = float(row.get('qty_in_pieces', 0) or 0)
        base_fill = alt_fill if ri % 2 == 0 else None

        for ci, col in enumerate(DISPATCH_COLS, start=1):
            val  = row[col]
            cell = ws.cell(row=ri, column=ci, value=val)
            cell.font      = data_font
            cell.border    = bdr
            cell.alignment = Alignment(vertical='center')

            if ci == fg_col_idx:
                cell.fill = (nil_fill if fg_qty == 0
                             else low_fill if fg_qty < pcs_qty
                             else ok_fill)
            elif base_fill:
                cell.fill = base_fill

            if col in COL_FORMATS:
                cell.number_format = COL_FORMATS[col]

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(DISPATCH_COLS))}1"

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ─────────────────────────────────────────────────────────────────────────────
# STREAMLIT APP
# ─────────────────────────────────────────────────────────────────────────────

st.set_page_config(page_title="Dispatch Dashboard", page_icon="📦", layout="wide")

st.title("📦 Dispatch Planning Dashboard")
st.caption("ITC Ecobyte × Hyperpure  —  Upload files each session, no database")

tab_upload, tab_po, tab_fg = st.tabs(["📂 Upload Files", "📋 PO Lines", "📊 FG Stock"])

# ─────────────────────────────────────────────────────────────────────────────
# TAB 1 — UPLOAD
# ─────────────────────────────────────────────────────────────────────────────
with tab_upload:

    st.subheader("Step 1 — Master Files")
    col_sku, col_fg = st.columns(2)

    with col_sku:
        st.markdown("**SKU Master Excel**")
        st.caption("Reads: 'SKU Basic Details', 'Outsource', 'PO Tracker' sheets")
        sku_file = st.file_uploader("Upload SKU Master (.xlsx)", type=['xlsx'], key='sku')

    with col_fg:
        st.markdown("**FG Stock Files**")
        fg1, fg2, fg3 = st.columns(3)
        with fg1:
            st.caption("Factory 1 — TVT")
            tvt_file = st.file_uploader("TVT FG List (.xlsx)", type=['xlsx'], key='tvt')
        with fg2:
            st.caption("Factory 2 — NPF")
            npf_file = st.file_uploader("NPF FG (.xlsx)", type=['xlsx'], key='npf')
        with fg3:
            st.caption("Outsourced")
            out_file = st.file_uploader("Outsourced (.xlsx)", type=['xlsx'], key='out')

    # Parse master files as soon as uploaded
    sku_df, loc_df, fg_df, fg_map = pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), {}

    if sku_file:
        try:
            sku_df, loc_df = parse_sku_master(sku_file)
            st.success(f"✅ SKU Master — {len(sku_df)} SKUs · {len(loc_df)} delivery locations")
        except Exception as e:
            st.error(f"SKU Master error: {e}")

    if any([tvt_file, npf_file, out_file]) and not sku_df.empty:
        master_ids = set(sku_df['material_id'].tolist())
        fg_df      = parse_fg_stock(tvt_file, npf_file, out_file, master_ids)
        # fg_map: sum all sources per material_id
        fg_map = fg_df.groupby('material_id')['qty'].sum().to_dict()
        src_counts = fg_df.groupby('source')['material_id'].count().to_dict()
        for src, cnt in src_counts.items():
            st.success(f"✅ FG Stock ({src}) — {cnt} materials")
    elif any([tvt_file, npf_file, out_file]) and sku_df.empty:
        st.warning("⚠️ Upload SKU Master first so FG stock can be filtered to master materials")

    # Store in session state for other tabs
    st.session_state['sku_df']  = sku_df
    st.session_state['loc_df']  = loc_df
    st.session_state['fg_df']   = fg_df
    st.session_state['fg_map']  = fg_map

    st.divider()
    st.subheader("Step 2 — Upload Purchase Order PDFs")

    if sku_df.empty:
        st.warning("⚠️ Upload SKU Master first so product numbers can be mapped.")

    po_files = st.file_uploader(
        "Upload one or more PO PDFs at once", type=['pdf'],
        accept_multiple_files=True, key='po_pdfs'
    )

    if po_files:
        if st.button("🔄 Process POs", type="primary"):
            if sku_df.empty:
                st.error("Please upload the SKU Master before processing POs.")
            else:
                all_rows  = []
                all_warns = []
                progress  = st.progress(0, text="Starting…")

                for i, f in enumerate(po_files):
                    progress.progress(i / len(po_files), text=f"Parsing {f.name}…")
                    try:
                        rows, warns = parse_po_pdf(
                            f.read(), f.name, sku_df, loc_df, fg_map
                        )
                        all_rows.extend(rows)
                        all_warns.extend([f"{f.name}: {w}" for w in warns])
                        st.success(f"✅ **{f.name}** — {len(rows)} line items")
                    except Exception as e:
                        st.error(f"❌ {f.name}: {e}")

                progress.progress(1.0, text="Done")
                st.session_state['po_rows'] = all_rows

                if all_warns:
                    with st.expander(f"⚠️ {len(all_warns)} warning(s)"):
                        for w in all_warns:
                            st.write(f"• {w}")
                if all_rows:
                    st.success(f"✅ {len(all_rows)} total line items ready — go to PO Lines tab")
                    st.balloons()


# ─────────────────────────────────────────────────────────────────────────────
# TAB 2 — PO LINES
# ─────────────────────────────────────────────────────────────────────────────
with tab_po:
    st.subheader("PO Lines — Dispatch View")

    po_rows = st.session_state.get('po_rows', [])

    if not po_rows:
        st.info("No PO lines yet. Upload and process PDFs in the Upload tab.")
    else:
        df_po = pd.DataFrame(po_rows)

        f1, f2, f3, f4 = st.columns(4)
        po_filter  = f1.multiselect("PO Number",         df_po['po_number'].unique())
        loc_filter = f2.multiselect("Delivery Location", df_po['delivery_location'].unique())
        fac_filter = f3.multiselect("Factory",           df_po['factory'].unique())
        search     = f4.text_input("Search product / material")

        fdf = df_po.copy()
        if po_filter:  fdf = fdf[fdf['po_number'].isin(po_filter)]
        if loc_filter: fdf = fdf[fdf['delivery_location'].isin(loc_filter)]
        if fac_filter: fdf = fdf[fdf['factory'].isin(fac_filter)]
        if search:
            mask = (
                fdf['product_number'].str.contains(search, case=False, na=False) |
                fdf['material_id'].str.contains(search, case=False, na=False) |
                fdf['material_description'].str.contains(search, case=False, na=False)
            )
            fdf = fdf[mask]

        m1, m2, m3, m4, m5 = st.columns(5)
        m1.metric("POs",             fdf['po_number'].nunique())
        m2.metric("Line Items",      len(fdf))
        m3.metric("Total Cartons",   f"{fdf['qty_ordered'].sum():,.0f}")
        m4.metric("Total Pieces",    f"{fdf['qty_in_pieces'].sum():,.0f}")
        m5.metric("Total Value (₹)", f"₹{fdf['total_amount'].sum():,.0f}")

        zero = fdf[fdf['current_fg'] == 0]
        low  = fdf[(fdf['current_fg'] > 0) & (fdf['current_fg'] < fdf['qty_in_pieces'])]
        if not zero.empty:
            st.error(f"🔴 {len(zero)} line(s) have zero FG stock")
        if not low.empty:
            st.warning(f"🟡 {len(low)} line(s) have insufficient FG stock")

        display = [c for c in DISPATCH_COLS if c in fdf.columns]
        st.dataframe(fdf[display], use_container_width=True, height=480)

        xl = build_dispatch_excel(fdf)
        st.download_button(
            "⬇️ Download Dispatch Excel",
            data=xl,
            file_name=f"dispatch_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary"
        )


# ─────────────────────────────────────────────────────────────────────────────
# TAB 3 — FG STOCK
# ─────────────────────────────────────────────────────────────────────────────
with tab_fg:
    st.subheader("FG Stock — Available Inventory")

    fg_df  = st.session_state.get('fg_df', pd.DataFrame())
    po_rows = st.session_state.get('po_rows', [])

    if fg_df.empty:
        st.info("No FG stock loaded. Upload FG files in the Upload tab.")
    else:
        src_opts = ['All'] + sorted(fg_df['source'].unique().tolist())
        src_sel  = st.radio("Source", src_opts, horizontal=True)
        df_show  = fg_df if src_sel == 'All' else fg_df[fg_df['source'] == src_sel]

        # PO demand from session
        df_dem = (
            pd.DataFrame(po_rows)[['material_id', 'qty_in_pieces']]
            .groupby('material_id')['qty_in_pieces'].sum()
            .reset_index()
            .rename(columns={'qty_in_pieces': 'demand'})
            if po_rows else pd.DataFrame(columns=['material_id', 'demand'])
        )

        agg = (
            df_show
            .groupby(['material_id', 'source'])['qty']
            .sum().reset_index()
            .merge(df_dem, on='material_id', how='left')
        )
        agg['demand']  = agg['demand'].fillna(0)
        agg['balance'] = agg['qty'] - agg['demand']
        agg.columns    = ['Material ID', 'Source', 'Stock Qty', 'PO Demand (pcs)', 'Balance']

        def hl(row):
            if row['Balance'] < 0:
                return ['background-color:#FCE4D6'] * len(row)
            if 0 <= row['Balance'] < row['Stock Qty'] * 0.2:
                return ['background-color:#FFF2CC'] * len(row)
            return [''] * len(row)

        st.dataframe(agg.style.apply(hl, axis=1), use_container_width=True, height=480)

        s1, s2, s3 = st.columns(3)
        s1.metric("Materials",    len(agg))
        s2.metric("🔴 Shortages", int((agg['Balance'] < 0).sum()))
        s3.metric("🟡 Low Stock", int(
            ((agg['Balance'] >= 0) & (agg['Balance'] < agg['Stock Qty'] * 0.2)).sum()
        ))