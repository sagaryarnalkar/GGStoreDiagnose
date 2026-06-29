"""
Goodgudi Weekly Store Review - underperforming SKU flagger.
Team uploads the weekly Reorder export (.xls/.xlsx); app returns a multi-tab review workbook.
Deploy free on Streamlit Community Cloud (see README.md).
"""
import io
import re
import numpy as np
import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

st.set_page_config(page_title="Goodgudi Store Review", page_icon="🛍️", layout="centered")

# Store code -> display name. Add new stores here if codes change.
NAME = {
    'BGD': 'Brigade', 'JYN': 'Jayanagar', 'HSR': 'HSR', 'MLW': 'Malleshwaram',
    'CS': 'Commercial Street', 'JPN': 'JP Nagar', 'KHL': 'Kammanahalli',
    'Nexus': 'Nexus', 'KRM': 'Koramangala', 'ECT': 'Ecity', 'OMR': 'OMR Road', 'MTH': 'MTH',
}


def read_any(uploaded):
    """The 'Reorder' export is HTML saved as .xls; real .xlsx also supported."""
    raw = uploaded.getvalue()
    if b'<table' in raw[:5000].lower() or b'<html' in raw[:5000].lower():
        return pd.read_html(io.BytesIO(raw))[0]
    return pd.read_excel(io.BytesIO(raw))


def detect_stores(df):
    """Find store codes from 'XXX 30D Sold Qty' columns that also have an 'XXX Stk' column."""
    codes = []
    for col in df.columns:
        m = re.match(r'^(.*?)\s+\d+D\s+Sold\s+Qty$', str(col))
        if m:
            code = m.group(1).strip()
            if f'{code} Stk' in df.columns:
                codes.append(code)
    return codes


def col_like(df, *cands):
    for c in cands:
        if c in df.columns:
            return c
    low = {str(c).lower().strip(): c for c in df.columns}
    for c in cands:
        if c.lower() in low:
            return low[c.lower()]
    return None


def numcol(df, col):
    return pd.to_numeric(df[col].astype(str).str.replace(',', '', regex=False), errors='coerce').fillna(0)


def analyse(df, min_units, min_exp, bulk_mult, bulk_floor):
    codes = detect_stores(df)
    if not codes:
        raise ValueError("Could not find store columns (expected 'XXX 30D Sold Qty' + 'XXX Stk').")

    c_sku = col_like(df, 'SKU')
    c_prod = col_like(df, 'Product Name', 'Product')
    c_cat = col_like(df, 'Categary', 'Category')
    c_price = col_like(df, 'Selling P', 'Selling Price', 'MRP')
    c_wh = col_like(df, 'WH Stk', 'Warehouse Stk', 'WH Stock')
    if not all([c_sku, c_prod, c_price, c_wh]):
        raise ValueError("Missing one of: SKU / Product Name / Selling P / WH Stk.")
    if c_cat is None:
        df['_cat'] = ''; c_cat = '_cat'

    price = numcol(df, c_price)
    wh = numcol(df, c_wh).values
    sold = {s: numcol(df, f'{s} 30D Sold Qty') for s in codes}
    stk = {s: numcol(df, f'{s} Stk') for s in codes}

    # Auto-exclude non-selling locations (e.g. MTH) from the benchmark.
    active = [s for s in codes if sold[s].sum() > 0]
    excluded = [s for s in codes if s not in active]

    val = {s: (sold[s] * price).sum() for s in active}
    grand = sum(val.values()) or 1
    share = {s: val[s] / grand for s in active}

    QM = np.column_stack([sold[s].values for s in active])
    shares = np.array([share[s] for s in active])
    totq = QM.sum(axis=1)
    keep = totq >= min_units

    def med_pos(row):
        p = row[row > 0]
        return np.median(p) if len(p) else 0
    caps = np.array([max(med_pos(QM[i]) * bulk_mult, bulk_floor) for i in range(len(QM))])
    bulk = QM > caps[:, None]
    adjtot = np.minimum(QM, caps[:, None]).sum(axis=1)

    flags, under = [], []
    d_unfulfillable = d_lowexp = d_insufficient = 0
    for j, s in enumerate(active):
        exp = adjtot * shares[j]
        sst = stk[s].values
        base = keep & (QM[:, j] < 0.5 * exp) & (exp >= 1) & (~bulk[:, j])
        for i in np.where(base)[0]:
            is_so = sst[i] <= 0
            if is_so and wh[i] <= 0:
                d_unfulfillable += 1; continue
            if exp[i] < min_exp:
                d_lowexp += 1; continue
            e, a = exp[i], QM[i, j]
            if (not is_so) and (a + sst[i] < e):
                d_insufficient += 1
                under.append({'Store': NAME.get(s, s), 'SKU': df[c_sku].iloc[i], 'Product': df[c_prod].iloc[i],
                              'Category': df[c_cat].iloc[i], 'Expected Wk Units': round(e, 1), 'Actual Wk Units': int(a),
                              'Store Stk': int(sst[i]), 'Avail (Sold+Stk)': int(a + sst[i]), 'WH Stk': int(wh[i]),
                              'Suggest Send': int(max(round(e) - (a + sst[i]), 0)), 'Price': int(price.iloc[i])})
                continue
            gap = max(e - a, 0)
            flags.append({'Store': NAME.get(s, s), 'SKU': df[c_sku].iloc[i], 'Product': df[c_prod].iloc[i],
                          'Category': df[c_cat].iloc[i], 'Issue': 'STOCK-OUT' if is_so else 'Display/Visibility',
                          'Expected Wk Units': round(e, 1), 'Actual Wk Units': int(a), 'Gap Units': round(gap, 1),
                          'Store Stk': int(sst[i]), 'WH Stk': int(wh[i]), 'Price': int(price.iloc[i]),
                          'Lost Oppty Rs/wk': int(round(gap * price.iloc[i]))})

    fcols = ['Store', 'SKU', 'Product', 'Category', 'Issue', 'Expected Wk Units', 'Actual Wk Units',
             'Gap Units', 'Store Stk', 'WH Stk', 'Price', 'Lost Oppty Rs/wk']
    F = pd.DataFrame(flags, columns=fcols).sort_values('Expected Wk Units', ascending=False)
    ucols = ['Store', 'SKU', 'Product', 'Category', 'Expected Wk Units', 'Actual Wk Units', 'Store Stk',
             'Avail (Sold+Stk)', 'WH Stk', 'Suggest Send', 'Price']
    U = pd.DataFrame(under, columns=ucols).sort_values(['Store', 'Expected Wk Units'], ascending=[True, False])

    M = []
    if len(F):
        for sku, grp in F.groupby('SKU'):
            if grp.Store.nunique() >= 3:
                M.append({'SKU': sku, 'Product': grp.Product.iloc[0], 'Category': grp.Category.iloc[0],
                          'Stores Flagged': grp.Store.nunique(), 'Stock-outs': int((grp.Issue == 'STOCK-OUT').sum()),
                          'Display': int((grp.Issue == 'Display/Visibility').sum()),
                          'Stores': ', '.join(sorted(grp.Store.unique())),
                          'Total Lost Rs/wk': int(grp['Lost Oppty Rs/wk'].sum())})
    M = pd.DataFrame(M, columns=['SKU', 'Product', 'Category', 'Stores Flagged', 'Stock-outs', 'Display', 'Stores', 'Total Lost Rs/wk'])
    if len(M):
        M = M.sort_values(['Stores Flagged', 'Total Lost Rs/wk'], ascending=False)

    B = []
    for i in range(len(QM)):
        for j, s in enumerate(active):
            if bulk[i, j]:
                B.append({'Store': NAME.get(s, s), 'SKU': df[c_sku].iloc[i], 'Product': df[c_prod].iloc[i],
                          'Bulk Wk Units': int(QM[i, j]), 'Typical Store Units': int(round(med_pos(QM[i]))),
                          'Capped At': int(caps[i]), 'Note': 'Excluded from benchmark so other stores are not falsely flagged'})
    B = pd.DataFrame(B, columns=['Store', 'SKU', 'Product', 'Bulk Wk Units', 'Typical Store Units', 'Capped At', 'Note'])
    if len(B):
        B = B.sort_values('Bulk Wk Units', ascending=False)

    summ = []
    for s in active:
        sub = F[F.Store == NAME.get(s, s)]
        summ.append({'Store': NAME.get(s, s), 'Value Share %': round(100 * share[s], 1), 'Total Flags': len(sub),
                     'Stock-outs': int((sub.Issue == 'STOCK-OUT').sum()) if len(sub) else 0,
                     'Display Issues': int((sub.Issue == 'Display/Visibility').sum()) if len(sub) else 0,
                     'Lost Oppty Rs/wk': int(sub['Lost Oppty Rs/wk'].sum()) if len(sub) else 0})
    Sdf = pd.DataFrame(summ).sort_values('Lost Oppty Rs/wk', ascending=False)

    meta = dict(active=active, excluded=excluded, min_units=min_units, min_exp=min_exp,
                d_unfulfillable=d_unfulfillable, d_lowexp=d_lowexp, d_insufficient=d_insufficient,
                lost=int(F['Lost Oppty Rs/wk'].sum()) if len(F) else 0,
                n_so=int((F.Issue == 'STOCK-OUT').sum()) if len(F) else 0,
                n_dp=int((F.Issue == 'Display/Visibility').sum()) if len(F) else 0)
    return F, U, M, B, Sdf, meta


def build_xlsx(F, U, M, B, Sdf, meta):
    HEAD = PatternFill('solid', fgColor='357ABD'); HF = Font(bold=True, color='FFFFFF')
    SO = PatternFill('solid', fgColor='F8CBAD'); DP = PatternFill('solid', fgColor='FFF2CC')
    BK = PatternFill('solid', fgColor='D9E1F2'); MM = PatternFill('solid', fgColor='E2EFDA')
    thin = Side(style='thin', color='D9D9D9'); BORD = Border(thin, thin, thin, thin)

    def hdr(ws, n):
        for c in range(1, n + 1):
            cc = ws.cell(1, c); cc.fill = HEAD; cc.font = HF
            cc.alignment = Alignment(horizontal='center', vertical='center')
        ws.freeze_panes = 'A2'

    def autow(ws, d, maxw=46):
        for j, col in enumerate(d.columns, 1):
            lens = d[col].astype(str).map(len).tolist() or [0]
            ws.column_dimensions[get_column_letter(j)].width = min(max([len(str(col))] + lens) + 2, maxw)

    def writedf(ws, d, plain=None):
        ws.append(list(d.columns))
        for _, r in d.iterrows():
            ws.append(list(r.values))
        hdr(ws, len(d.columns)); autow(ws, d)
        cols = list(d.columns); ic = cols.index('Issue') + 1 if 'Issue' in cols else None
        for rr in range(2, ws.max_row + 1):
            fill = plain
            if ic:
                fill = SO if ws.cell(rr, ic).value == 'STOCK-OUT' else DP
            for cc in range(1, len(cols) + 1):
                if fill:
                    ws.cell(rr, cc).fill = fill
                ws.cell(rr, cc).border = BORD

    wb = Workbook(); wb.remove(wb.active)
    ws = wb.create_sheet('Summary')
    ws.append(['Goodgudi - Weekly Store Review: Underperforming SKU Flags']); ws['A1'].font = Font(bold=True, size=14)
    ws.append(['Logic: flag if a store sold < 50% of its size-adjusted expected. Expected = SKU weekly total (bulk-robust) x store value-share.'])
    ws.append([f"Filters: expected >= {meta['min_exp']} units/wk | stock-outs with WH=0 hidden | display flag only if Sold+Stock >= Expected | bulk store capped | SKU total >= {meta['min_units']}/wk | non-selling stores excluded: {', '.join(meta['excluded']) or 'none'}."])
    ws.append([f"Totals: {len(F)} actionable flags | {meta['n_so']} stock-outs | {meta['n_dp']} display issues | Rs {meta['lost']:,} lost/week | {len(M)} SKUs in 3+ stores | {len(U)} under-stocked | {len(B)} bulk neutralized"])
    ws.append([])
    st_row = ws.max_row + 1
    ws.append(list(Sdf.columns))
    for _, r in Sdf.iterrows():
        ws.append(list(r.values))
    for c in range(1, len(Sdf.columns) + 1):
        cc = ws.cell(st_row, c); cc.fill = HEAD; cc.font = HF; cc.alignment = Alignment(horizontal='center')
    for j, col in enumerate(Sdf.columns, 1):
        ws.column_dimensions[get_column_letter(j)].width = max(len(col), 12) + 3

    writedf(wb.create_sheet('Multi-Store SKUs (3+)'), M, plain=MM)
    writedf(wb.create_sheet('All Flags'), F)
    writedf(wb.create_sheet('Under-stocked (not flagged)'), U, plain=BK)
    writedf(wb.create_sheet('Bulk Orders Detected'), B, plain=BK)
    for s in meta['active']:
        nm = NAME.get(s, s)
        sub = F[F.Store == nm].drop(columns=['Store']).reset_index(drop=True)
        writedf(wb.create_sheet(nm[:28]), sub)

    buf = io.BytesIO(); wb.save(buf); buf.seek(0)
    return buf


# ---------------- UI ----------------
st.title("🛍️ Goodgudi Weekly Store Review")
st.caption("Upload the weekly Reorder export. Get a store-wise list of underperforming SKUs, split into stock-out / display / under-stocked.")

with st.sidebar:
    st.header("Settings")
    min_units = st.number_input("Min SKU sales to consider (units/wk)", 0, 200, 12)
    min_exp = st.number_input("Min expected sale to flag a store (units/wk)", 0, 50, 4)
    bulk_mult = st.number_input("Bulk-order cap (× typical store)", 2, 20, 4)
    bulk_floor = st.number_input("Bulk-order cap floor (units)", 0, 100, 8)
    st.caption("Defaults match the agreed weekly logic. Lower = stricter.")

up = st.file_uploader("Upload Reorder export (.xls / .xlsx)", type=['xls', 'xlsx'])
if up is not None:
    try:
        df = read_any(up)
        F, U, M, B, Sdf, meta = analyse(df, min_units, min_exp, bulk_mult, bulk_floor)
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Actionable flags", len(F))
        c2.metric("Stock-outs", meta['n_so'])
        c3.metric("Display issues", meta['n_dp'])
        c4.metric("Lost/week", f"₹{meta['lost']:,}")
        if meta['excluded']:
            st.info(f"Non-selling stores auto-excluded from benchmark: {', '.join(meta['excluded'])}")
        st.success(f"Processed {len(df):,} SKU rows across {len(meta['active'])} stores.")
        xls = build_xlsx(F, U, M, B, Sdf, meta)
        st.download_button("⬇️ Download review workbook (.xlsx)", xls,
                           file_name="Goodgudi_Store_Review_Flags.xlsx",
                           mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        st.subheader("Store summary")
        st.dataframe(Sdf, use_container_width=True, hide_index=True)
        st.subheader("Multi-store SKUs (fix once, everywhere)")
        st.dataframe(M, use_container_width=True, hide_index=True)
    except Exception as e:
        st.error(f"Could not process this file: {e}")
        st.caption("Expected columns like 'KRM 30D Sold Qty', 'KRM Stk', 'Selling P', 'WH Stk', 'SKU', 'Product Name'.")
else:
    st.info("Awaiting file. The export must have per-store columns ('<STORE> 30D Sold Qty' and '<STORE> Stk'), plus 'Selling P', 'WH Stk', 'SKU', 'Product Name'.")
