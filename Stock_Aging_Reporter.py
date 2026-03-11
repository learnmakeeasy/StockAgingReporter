import streamlit as st
import pandas as pd
from datetime import date, timedelta
from io import BytesIO
import xlsxwriter

pd.set_option("styler.render.max_elements", 10_000_000)

# ── Page Config ────────────────────────────────────────────────
st.set_page_config(
    page_title="Stock Aging Reporter",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# ── CSS ────────────────────────────────────────────────────────
st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Inter:ital,opsz,wght@0,14..32,300;0,14..32,400;0,14..32,500;0,14..32,600;0,14..32,700;0,14..32,800&display=swap');

*, html, body, [class*="css"] {
    font-family: 'Inter', sans-serif !important;
}

/* ── Background — preserved as-is ── */
.stApp {
    background: linear-gradient(145deg, #fdf0f5 0%, #fce8f0 30%, #fdf4f8 60%, #fff0f5 100%) !important;
    min-height: 100vh;
}

/* ── Hide Streamlit chrome ── */
#MainMenu, footer, header { visibility: hidden; }
section[data-testid="stSidebar"] { display: none !important; }
[data-testid="collapsedControl"]  { display: none !important; }

.block-container {
    padding: 1.5rem 2.5rem 3rem 2.5rem !important;
    max-width: 1440px !important;
}

/* ══════════════════════════════════════
   HEADER
══════════════════════════════════════ */
.app-header {
    background: linear-gradient(135deg, #c9184a 0%, #a4133c 50%, #800f2f 100%);
    border-radius: 14px;
    padding: 20px 28px;
    margin-bottom: 24px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    box-shadow: 0 4px 20px rgba(164,19,60,0.25);
}
.app-header-left { display: flex; align-items: center; gap: 14px; }
.app-header-icon {
    font-size: 1.6rem;
    background: rgba(255,255,255,0.15);
    width: 48px; height: 48px;
    border-radius: 10px;
    display: flex; align-items: center; justify-content: center;
    flex-shrink: 0;
}
.app-header-title {
    font-size: 1.2rem;
    font-weight: 700;
    color: #ffffff;
    margin: 0;
    line-height: 1.3;
}
.app-header-sub {
    font-size: 0.73rem;
    color: rgba(255,255,255,0.65);
    margin-top: 2px;
    font-weight: 400;
    letter-spacing: 0.02em;
}
.app-header-badge {
    background: rgba(255,255,255,0.12);
    border: 1px solid rgba(255,255,255,0.2);
    border-radius: 20px;
    padding: 5px 14px;
    color: rgba(255,255,255,0.9);
    font-size: 0.72rem;
    font-weight: 600;
    white-space: nowrap;
}

/* ══════════════════════════════════════
   SECTION CARD
══════════════════════════════════════ */
.card {
    background: #ffffff;
    border-radius: 12px;
    padding: 20px 22px;
    margin-bottom: 18px;
    box-shadow: 0 2px 12px rgba(164,19,60,0.07), 0 1px 3px rgba(0,0,0,0.04);
    border: 1px solid rgba(201,24,74,0.08);
}
.card-title {
    font-size: 0.82rem;
    font-weight: 700;
    color: #374151;
    margin-bottom: 14px;
    padding-bottom: 10px;
    border-bottom: 1px solid #f3e6ec;
    display: flex;
    align-items: center;
    gap: 7px;
    text-transform: uppercase;
    letter-spacing: 0.05em;
}
.card-title .accent { color: #c9184a; }

/* ══════════════════════════════════════
   KPI CARDS
══════════════════════════════════════ */
.kpi-row {
    display: grid;
    grid-template-columns: repeat(5, 1fr);
    gap: 12px;
    margin-bottom: 20px;
}
.kpi {
    background: #ffffff;
    border-radius: 12px;
    padding: 14px 16px;
    border: 1px solid rgba(201,24,74,0.08);
    box-shadow: 0 2px 10px rgba(164,19,60,0.07);
    border-left: 4px solid var(--accent, #c9184a);
    transition: box-shadow 0.2s;
    display: flex;
    align-items: center;
    gap: 14px;
}
.kpi:hover { box-shadow: 0 6px 20px rgba(164,19,60,0.13); }
.kpi-icon {
    font-size: 1.6rem;
    display: flex;
    align-items: center;
    justify-content: center;
    background: var(--icon-bg, #fff5f7);
    width: 44px;
    height: 44px;
    border-radius: 10px;
    flex-shrink: 0;
}
.kpi-body { flex: 1; min-width: 0; }
.kpi-label {
    font-size: 0.65rem;
    font-weight: 700;
    color: #6b7280;
    text-transform: uppercase;
    letter-spacing: 0.06em;
    margin-bottom: 4px;
}
.kpi-value {
    font-size: 1.35rem;
    font-weight: 800;
    color: var(--accent, #1f2937);
    line-height: 1;
    font-variant-numeric: tabular-nums;
}
.kpi-sub {
    font-size: 0.68rem;
    color: #6b7280;
    margin-top: 4px;
    font-weight: 600;
}

/* ══════════════════════════════════════
   UPLOAD AREA
══════════════════════════════════════ */
div[data-testid="stFileUploader"] {
    border: 2px dashed #f4a0b5 !important;
    border-radius: 12px !important;
    background: #fff8fa !important;
    padding: 6px !important;
}
div[data-testid="stFileUploader"] label {
    font-size: 0.85rem !important;
    color: #6b7280 !important;
}

/* ══════════════════════════════════════
   BUTTONS
══════════════════════════════════════ */
.stButton > button {
    border-radius: 8px !important;
    font-weight: 600 !important;
    font-size: 0.85rem !important;
    border: none !important;
    padding: 9px 20px !important;
    background: linear-gradient(135deg, #c9184a 0%, #a4133c 100%) !important;
    color: white !important;
    box-shadow: 0 3px 12px rgba(164,19,60,0.28) !important;
    transition: all 0.2s ease !important;
    font-family: 'Inter', sans-serif !important;
}
.stButton > button:hover {
    transform: translateY(-1px) !important;
    box-shadow: 0 5px 16px rgba(164,19,60,0.38) !important;
}
.stDownloadButton > button {
    border-radius: 8px !important;
    font-weight: 600 !important;
    font-size: 0.85rem !important;
    border: 1.5px solid #c9184a !important;
    padding: 9px 20px !important;
    background: #ffffff !important;
    color: #c9184a !important;
    transition: all 0.2s ease !important;
    font-family: 'Inter', sans-serif !important;
}
.stDownloadButton > button:hover {
    background: #c9184a !important;
    color: #ffffff !important;
}

/* ══════════════════════════════════════
   ALERTS
══════════════════════════════════════ */
.alert-success {
    background: #f0fdf4;
    border: 1px solid #86efac;
    border-left: 4px solid #16a34a;
    border-radius: 8px;
    padding: 10px 14px;
    color: #15803d;
    font-size: 0.83rem;
    margin-bottom: 14px;
    font-weight: 500;
}
.alert-warn {
    background: #fff7ed;
    border: 1px solid #fed7aa;
    border-left: 4px solid #ea580c;
    border-radius: 8px;
    padding: 10px 14px;
    color: #c2410c;
    font-size: 0.83rem;
    margin-bottom: 14px;
    font-weight: 500;
}
.alert-info {
    background: #fffbeb;
    border: 1px solid #fcd34d;
    border-left: 4px solid #f59e0b;
    border-radius: 8px;
    padding: 10px 14px;
    color: #92400e;
    font-size: 0.83rem;
    margin-bottom: 14px;
}

/* ══════════════════════════════════════
   EXPORT CARDS
══════════════════════════════════════ */
.export-card {
    background: #fafafa;
    border: 1px solid #e5e7eb;
    border-radius: 10px;
    padding: 18px;
    text-align: center;
    margin-bottom: 10px;
}
.export-card-icon { font-size: 1.8rem; margin-bottom: 8px; }
.export-card-title { font-weight: 700; font-size: 0.88rem; color: #1f2937; margin-bottom: 3px; }
.export-card-desc  { font-size: 0.73rem; color: #6b7280; margin-bottom: 12px; }

/* ══════════════════════════════════════
   QUICK SUMMARY GRID
══════════════════════════════════════ */
.summary-grid {
    display: grid;
    grid-template-columns: repeat(3, 1fr);
    gap: 10px;
    margin-top: 4px;
}
.summary-item {
    background: #fff5f7;
    border-radius: 8px;
    padding: 12px 14px;
}
.summary-item-label {
    font-size: 0.62rem;
    font-weight: 700;
    color: #9ca3af;
    text-transform: uppercase;
    letter-spacing: 0.06em;
    margin-bottom: 4px;
}
.summary-item-value {
    font-weight: 700;
    font-size: 0.9rem;
    color: #c9184a;
}

/* ══════════════════════════════════════
   DATE INPUTS & SELECTS
══════════════════════════════════════ */

/* Label — bigger, darker, bolder */
[data-testid="stDateInput"] label {
    font-size: 0.92rem !important;
    font-weight: 700 !important;
    color: #1f2937 !important;
    margin-bottom: 6px !important;
}

/* 3D input box */
[data-testid="stDateInput"] input {
    border-radius: 10px !important;
    border: 1.5px solid #c9184a !important;
    background: linear-gradient(180deg, #ffffff 0%, #fff5f7 100%) !important;
    box-shadow: 0 4px 8px rgba(201,24,74,0.12), 0 1px 3px rgba(0,0,0,0.08), inset 0 1px 0 rgba(255,255,255,0.9) !important;
    font-size: 0.92rem !important;
    font-weight: 600 !important;
    color: #c9184a !important;
    padding: 10px 14px !important;
    transition: box-shadow 0.2s, border-color 0.2s !important;
}
[data-testid="stDateInput"] input:focus {
    border-color: #a4133c !important;
    box-shadow: 0 0 0 3px rgba(201,24,74,0.15), 0 4px 10px rgba(201,24,74,0.2) !important;
    outline: none !important;
}

[data-testid="stSelectbox"] > div { border-radius: 8px !important; }

/* ── TABS ── */
[data-testid="stTabs"] button {
    font-weight: 600 !important;
    font-size: 0.85rem !important;
    font-family: 'Inter', sans-serif !important;
}

/* ── DATAFRAME ── */
[data-testid="stDataFrame"] { border-radius: 10px !important; overflow: hidden !important; }

/* ── METRIC ── */
[data-testid="stMetric"] label { font-size: 0.75rem !important; }
</style>
""", unsafe_allow_html=True)

# ── Constants ──────────────────────────────────────────────────
OS_TYPES = {'Apr-OS', 'Sep-OS'}
TX_TYPES = {'PU', 'PR', 'SL', 'SR'}

# ── Session State ──────────────────────────────────────────────
for k in ['df', 'result', 'col_names', 'result_op', 'result_int', 'result_cl', 'file_name']:
    if k not in st.session_state:
        st.session_state[k] = None

# ── Helper Functions ───────────────────────────────────────────
def fmt_date(d):
    return d.strftime('%d-%m-%Y')

def col_date(d):
    return d.strftime('%d-%b')

@st.cache_data(show_spinner=False)
def load_excel(file_bytes, fname):
    df = pd.read_excel(BytesIO(file_bytes), sheet_name='Report')
    df.columns = [c.strip() for c in df.columns]
    df['Doc Date'] = pd.to_datetime(df['Doc Date'], errors='coerce')
    df['Barcode']  = df['Barcode'].astype(str).str.strip()
    df['Qty']      = pd.to_numeric(df['Qty'], errors='coerce').fillna(0)
    df['Doc Type'] = df['Doc Type'].astype(str).str.strip()
    return df.dropna(subset=['Doc Date'])

def get_os_dates(df):
    return sorted(df.loc[df['Doc Type'].isin(OS_TYPES), 'Doc Date'].dt.date.unique())

def pivot(rows, types=None):
    r = rows if types is None else rows[rows['Doc Type'].isin(types)]
    if r.empty: return {}
    return r.groupby('Barcode')['Qty'].sum().to_dict()

# ╔══════════════════════════════════════════════════════════════════════════════╗
# ║                     🔒 LOCKED FORMULA BLOCK                                ║
# ║                                                                              ║
# ║  Formulas verified & approved by Shamim (UCB Karnal).                       ║
# ║  DO NOT modify any formula, date boundary, or logic below                   ║
# ║  without explicit written permission from the owner.                        ║
# ║                                                                              ║
# ║  Last verified : 11-Mar-2026                                                ║
# ║  Verified by   : Shamim  |  Store: UCB-KARNAL                               ║
# ║  Status        : ✅ ALL OUTPUTS MATCH EXPECTED VALUES                       ║
# ║                                                                              ║
# ║  DATE BOUNDARIES (LOCKED):                                                  ║
# ║    PU/PR/SR → P1 : >  op_dt  AND  <= int_dt                                ║
# ║    SL       → P1 : >= op_dt  AND  <  int_dt  (Apr-01 SL included in P1)   ║
# ║    PU/PR/SR → P2 : >  int_dt AND  <= cl_dt                                 ║
# ║    SL       → P2 : >= int_dt AND  <= cl_dt   (Sep-22 SL goes into P2)     ║
# ║                                                                              ║
# ║  CALCULATION FORMULAS (LOCKED):                                             ║
# ║    cs_int = Apr-OS + PU1 + PR1 + SL1 + SR1                                 ║
# ║    bp_int = max(0, Apr-OS + PR1 + SL1 + SR1)         [PU1 excluded]        ║
# ║    ap_int = cs_int - bp_int                                                 ║
# ║    cs_cl  = Apr-OS + PU1+PR1+SL1+SR1 + PU2+PR2+SL2+SR2  [Sep-OS excl.]   ║
# ║    bp_cl  = max(0, Apr-OS+PR1+SL1+SR1+PR2+SL2+SR2)  [PU1,PU2,Sep-OS excl]║
# ║    ap_cl  = cs_cl - bp_cl                                                   ║
# ║                                                                              ║
# ║  RULES:                                                                      ║
# ║    • SL and PR are already NEGATIVE in raw data — only ADD, never subtract  ║
# ║    • max(0,...) applied at BARCODE level — NOT on grand totals               ║
# ╚══════════════════════════════════════════════════════════════════════════════╝
def calculate(df, op_date, int_date, cl_date):
    # 🔒 DO NOT CHANGE WITHOUT OWNER PERMISSION — Locked 11-Mar-2026
    op_dt  = pd.Timestamp(op_date)
    int_dt = pd.Timestamp(int_date)
    cl_dt  = pd.Timestamp(cl_date)

    # 🔒 LOCKED: Opening stocks — exact date match
    apr_os_rows = df[(df['Doc Date'] == op_dt)  & df['Doc Type'].isin(OS_TYPES)]
    sep_os_rows = df[(df['Doc Date'] == int_dt) & df['Doc Type'].isin(OS_TYPES)]

    # 🔒 LOCKED: Date boundaries — verified 11-Mar-2026
    # PU/PR/SR P1 : > op_dt  AND <= int_dt   (Sep-22 PU/PR/SR in P1)
    # SL       P1 : >= op_dt AND <  int_dt   (Apr-01 SL in P1, Sep-22 SL in P2)
    # PU/PR/SR P2 : > int_dt AND <= cl_dt
    # SL       P2 : >= int_dt AND <= cl_dt   (Sep-22 SL in P2)
    tx1_pu_pr_sr = df[(df['Doc Date'] >  op_dt) & (df['Doc Date'] <= int_dt) & df['Doc Type'].isin({'PU','PR','SR'})]
    tx1_sl       = df[(df['Doc Date'] >= op_dt) & (df['Doc Date'] <  int_dt) & (df['Doc Type'] == 'SL')]
    tx2_pu_pr_sr = df[(df['Doc Date'] >  int_dt) & (df['Doc Date'] <= cl_dt) & df['Doc Type'].isin({'PU','PR','SR'})]
    tx2_sl       = df[(df['Doc Date'] >= int_dt) & (df['Doc Date'] <= cl_dt) & (df['Doc Type'] == 'SL')]

    apr_os_map = pivot(apr_os_rows)
    sep_os_map = pivot(sep_os_rows)
    pu1_map  = pivot(tx1_pu_pr_sr, {'PU'}); pr1_map = pivot(tx1_pu_pr_sr, {'PR'})
    sl1_map  = pivot(tx1_sl,       {'SL'}); sr1_map = pivot(tx1_pu_pr_sr, {'SR'})
    pu2_map  = pivot(tx2_pu_pr_sr, {'PU'}); pr2_map = pivot(tx2_pu_pr_sr, {'PR'})
    sl2_map  = pivot(tx2_sl,       {'SL'}); sr2_map = pivot(tx2_pu_pr_sr, {'SR'})

    op_mon  = op_date.strftime('%b')
    int_cd  = col_date(int_date)
    cl_cd   = col_date(cl_date)

    int_cs_col = f"{int_cd}-CS"
    int_bp_col = f"Before-{op_mon} Qty on {int_cd}"
    int_ap_col = f"After-{op_mon} Qty on {int_cd}"
    cl_cs_col  = f"{cl_cd}-CS"
    cl_bp_col  = f"Before-{op_mon} Qty on {cl_cd}"
    cl_ap_col  = f"After-{op_mon} Qty on {cl_cd}"

    info = {}
    for _, r in df.iterrows():
        bc = r['Barcode']
        if bc not in info:
            info[bc] = {
                'Item':       r.get('Item', ''),
                'Color Code': r.get('Color Code', ''),
                'Size':       str(r.get('Size', '')),
                'Season':     r.get('Season', ''),
                'MRP':        r.get('MRP', 0),
            }

    all_bc = set(
        list(apr_os_map) + list(sep_os_map) +
        list(pu1_map) + list(sl1_map) + list(pr1_map) + list(sr1_map) +
        list(pu2_map) + list(sl2_map) + list(pr2_map) + list(sr2_map)
    )

    rows = []
    for bc in sorted(all_bc):
        if bc not in info: continue
        inf = info[bc]

        a_os = apr_os_map.get(bc, 0)
        s_os = sep_os_map.get(bc, 0)
        p1  = pu1_map.get(bc, 0);  r1  = pr1_map.get(bc, 0)
        s1  = sl1_map.get(bc, 0);  sr1 = sr1_map.get(bc, 0)
        p2  = pu2_map.get(bc, 0);  r2  = pr2_map.get(bc, 0)
        s2  = sl2_map.get(bc, 0);  sr2 = sr2_map.get(bc, 0)

        # ╔═══════════════════════════════════════════════════╗
        # ║  🔒 LOCKED CALCULATIONS — DO NOT MODIFY          ║
        # ║  Approved by Shamim | Verified: 11-Mar-2026      ║
        # ╚═══════════════════════════════════════════════════╝

        # 🔒 LOCKED: Sep Closing Stock = Apr-OS + PU1 + PR1 + SL1 + SR1
        cs_int = round(a_os + p1 + r1 + s1 + sr1)

        # 🔒 LOCKED: Before-Apr on Sep = max(0, Apr-OS + PR1 + SL1 + SR1)  [PU1 excluded]
        bp_int = max(0, round(a_os + r1 + s1 + sr1))

        # 🔒 LOCKED: After-Apr on Sep = Sep-CS - Before-Apr-Sep
        ap_int = round(cs_int - bp_int)

        # 🔒 LOCKED: Mar Closing Stock = Apr-OS + P1-all + P2-all  [Sep-OS excluded]
        cs_cl = round(a_os + p1 + p2 + r1 + r2 + s1 + s2 + sr1 + sr2)

        # 🔒 LOCKED: Before-Apr on Mar = max(0, Apr-OS + PR1+SL1+SR1 + PR2+SL2+SR2)  [PU1,PU2,Sep-OS excluded]
        bp_cl = max(0, round(a_os + r1 + s1 + sr1 + r2 + s2 + sr2))

        # 🔒 LOCKED: After-Apr on Mar = Mar-CS - Before-Apr-Mar
        ap_cl = round(cs_cl - bp_cl)

        # ╚═══════════════ END LOCKED CALCULATIONS ═══════════╝

        rows.append({
            'Barcode':    bc,
            'Item':       inf['Item'],
            'Color Code': inf['Color Code'],
            'Size':       inf['Size'],
            'Season':     inf['Season'],
            'MRP':        inf['MRP'],
            'Apr-OS':     round(a_os),
            'PU':         round(p1),
            'PR':         round(r1),
            'SL':         round(s1),
            'SR':         round(sr1),
            'Sep-OS':     round(s_os),
            'PU.1':       round(p2),
            'PR.1':       round(r2),
            'SL.1':       round(s2),
            'SR.1':       round(sr2),
            int_cs_col:   cs_int,
            int_bp_col:   bp_int,
            int_ap_col:   ap_int,
            cl_cs_col:    cs_cl,
            cl_bp_col:    bp_cl,
            cl_ap_col:    ap_cl,
        })

    col_names = {
        'int_cs': int_cs_col, 'int_bp': int_bp_col, 'int_ap': int_ap_col,
        'cl_cs':  cl_cs_col,  'cl_bp':  cl_bp_col,  'cl_ap':  cl_ap_col,
    }
    return pd.DataFrame(rows), col_names


# ── Excel Export ───────────────────────────────────────────────
def to_excel(df_result, col_names, op_date, int_date, cl_date):
    output = BytesIO()
    wb = xlsxwriter.Workbook(output, {'in_memory': True})

    def fmt(**kw):
        return wb.add_format({**kw, 'font_name': 'Arial', 'font_size': 9, 'border': 1})

    hdr_base = {'bold': True, 'font_color': '#FFFFFF', 'align': 'center', 'valign': 'vcenter'}
    hdr1 = fmt(**hdr_base, bg_color='#a4133c')
    hdr2 = fmt(**hdr_base, bg_color='#c9184a')
    hdr3 = fmt(**hdr_base, bg_color='#b45309')
    tot  = fmt(bold=True, font_color='#FFFFFF', bg_color='#a4133c', align='right')
    tot0 = fmt(bold=True, font_color='#FFFFFF', bg_color='#a4133c', align='left')
    num  = fmt(num_format='#,##0', align='right')
    cs_f = fmt(num_format='#,##0', align='right', bold=True, bg_color='#fef3c7', font_color='#92400e')
    bp_f = fmt(num_format='#,##0', align='right', bold=True, font_color='#6d28d9')
    ap_f = fmt(num_format='#,##0', align='right', bold=True, font_color='#065f46')
    txt  = fmt(align='left')
    txc  = fmt(align='center')

    ws = wb.add_worksheet('Inventory Report')
    ws.freeze_panes(2, 0)
    ws.set_row(0, 20); ws.set_row(1, 26)

    ws.merge_range(0, 0, 1, 0, 'Barcode', hdr1)
    ws.merge_range(0, 1, 1, 1, 'Item', hdr1)
    ws.merge_range(0, 2, 1, 2, 'Color Code', hdr1)
    ws.merge_range(0, 3, 1, 3, 'Size', hdr1)
    ws.merge_range(0, 4, 1, 4, 'Season', hdr1)
    ws.merge_range(0, 5, 1, 5, 'MRP', hdr1)
    ws.merge_range(0, 6, 0, 10, 'Apr TO Sep - Data', hdr2)
    ws.merge_range(0, 11, 0, 15, 'Sep TO Mar - Data', hdr2)
    ws.merge_range(0, 16, 0, 21, 'Result', hdr3)

    sub_headers = [
        'Apr-OS', 'PU', 'PR', 'SL', 'SR',
        'Sep-OS', 'PU', 'PR', 'SL', 'SR',
        col_names['int_cs'], col_names['int_bp'], col_names['int_ap'],
        col_names['cl_cs'],  col_names['cl_bp'],  col_names['cl_ap'],
    ]
    for i, h in enumerate(sub_headers):
        ws.write(1, 6 + i, h, hdr1)

    widths = [20, 22, 10, 6, 8, 8, 8, 7, 7, 7, 7, 8, 7, 7, 7, 7, 12, 22, 22, 12, 22, 22]
    for i, w in enumerate(widths):
        ws.set_column(i, i, w)

    cols = list(df_result.columns)
    result_cs_cols = {col_names['int_cs'], col_names['cl_cs']}
    result_bp_cols = {col_names['int_bp'], col_names['cl_bp']}
    result_ap_cols = {col_names['int_ap'], col_names['cl_ap']}
    num_cols = {'Apr-OS','PU','PR','SL','SR','Sep-OS','PU.1','PR.1','SL.1','SR.1'}
    totals = {}

    for ri, row in df_result.iterrows():
        r = ri + 2
        for ci, col in enumerate(cols):
            val = row[col]
            if col in result_cs_cols:
                ws.write(r, ci, val, cs_f); totals[col] = totals.get(col, 0) + val
            elif col in result_bp_cols:
                ws.write(r, ci, val, bp_f); totals[col] = totals.get(col, 0) + val
            elif col in result_ap_cols:
                ws.write(r, ci, val, ap_f); totals[col] = totals.get(col, 0) + val
            elif col in num_cols or col == 'MRP':
                ws.write(r, ci, val, num)
                if col != 'MRP': totals[col] = totals.get(col, 0) + val
            elif col in ('Size', 'Color Code', 'Season'):
                ws.write(r, ci, str(val) if pd.notna(val) else '', txc)
            else:
                ws.write(r, ci, str(val) if pd.notna(val) else '', txt)

    tr = len(df_result) + 2
    ws.set_row(tr, 20)
    for ci, col in enumerate(cols):
        if ci == 0: ws.write(tr, ci, 'TOTAL', tot0)
        elif col in totals: ws.write(tr, ci, totals[col], tot)
        else: ws.write(tr, ci, '', tot)

    ws2 = wb.add_worksheet('Summary')
    ws2.set_column(0, 0, 30); ws2.set_column(1, 1, 16)
    lbl  = fmt(bold=True, bg_color='#fff0f5', align='left')
    vnum = fmt(align='right', num_format='#,##0')
    vtxt = fmt(align='left')

    cn = col_names
    summary = [
        ('Opening Date', str(op_date)), ('Intermediate Date', str(int_date)),
        ('Closing Date', str(cl_date)), ('Total SKUs', len(df_result)),
        ('Apr-OS', int(df_result['Apr-OS'].sum())),
        ('PU (Period 1)', int(df_result['PU'].sum())),
        ('PR (Period 1)', int(df_result['PR'].sum())),
        ('SL (Period 1)', int(df_result['SL'].sum())),
        ('SR (Period 1)', int(df_result['SR'].sum())),
        ('Sep-OS', int(df_result['Sep-OS'].sum())),
        ('PU (Period 2)', int(df_result['PU.1'].sum())),
        ('PR (Period 2)', int(df_result['PR.1'].sum())),
        ('SL (Period 2)', int(df_result['SL.1'].sum())),
        ('SR (Period 2)', int(df_result['SR.1'].sum())),
        (cn['int_cs'], int(df_result[cn['int_cs']].sum())),
        (cn['int_bp'], int(df_result[cn['int_bp']].sum())),
        (cn['int_ap'], int(df_result[cn['int_ap']].sum())),
        (cn['cl_cs'],  int(df_result[cn['cl_cs']].sum())),
        (cn['cl_bp'],  int(df_result[cn['cl_bp']].sum())),
        (cn['cl_ap'],  int(df_result[cn['cl_ap']].sum())),
    ]
    for i, (k, v) in enumerate(summary):
        ws2.write(i, 0, k, lbl)
        ws2.write(i, 1, v, vtxt if isinstance(v, str) else vnum)

    wb.close(); output.seek(0)
    return output


# ══════════════════════════════════════════════════════════════
#  UI — HEADER
# ══════════════════════════════════════════════════════════════
st.markdown("""
<div class="app-header">
  <div class="app-header-left">
    <div class="app-header-icon">📋</div>
    <div>
      <div class="app-header-title">Stock Aging Reporter</div>
      <div class="app-header-sub">Stock Aging &amp; Inventory Reporting System</div>
    </div>
  </div>
  <div class="app-header-badge">Inventory Reports</div>
</div>
""", unsafe_allow_html=True)


# ══════════════════════════════════════════════════════════════
#  UI — FILE UPLOAD
# ══════════════════════════════════════════════════════════════
uploaded = st.file_uploader(
    "Upload Excel file — File must contain a 'Report' sheet with columns: Doc Type, Doc Date, Barcode, Qty",
    type=['xlsx', 'xls'],
    key='file_uploader',
    label_visibility="visible"
)


# ══════════════════════════════════════════════════════════════
#  FILE LOAD
# ══════════════════════════════════════════════════════════════
if uploaded is not None:
    if st.session_state.file_name != uploaded.name:
        for k in ['result', 'col_names', 'result_op', 'result_int', 'result_cl']:
            st.session_state[k] = None
        st.session_state.file_name = uploaded.name
    try:
        df_raw = load_excel(uploaded.read(), uploaded.name)
        st.session_state.df = df_raw
        os_dates = get_os_dates(df_raw)
        os_str = ' | '.join([fmt_date(d) for d in os_dates])
        st.markdown(f"""
        <div class="alert-success">
            ✅ <strong>{uploaded.name}</strong> &nbsp;·&nbsp;
            <strong>{len(df_raw):,} rows loaded</strong> &nbsp;·&nbsp;
            {fmt_date(df_raw['Doc Date'].min().date())} → {fmt_date(df_raw['Doc Date'].max().date())}
            &nbsp;&nbsp; 📌 Opening Stock dates: <strong>{os_str}</strong>
        </div>""", unsafe_allow_html=True)
    except Exception as e:
        st.markdown(f'<div class="alert-warn">❌ File load error: {e}</div>', unsafe_allow_html=True)
        st.session_state.df = None


# ══════════════════════════════════════════════════════════════
#  MAIN CONTENT
# ══════════════════════════════════════════════════════════════
if st.session_state.df is not None:
    df       = st.session_state.df
    os_dates = get_os_dates(df)

    if not os_dates:
        st.markdown('<div class="alert-warn">⚠️ Opening Stock dates नहीं मिलीं।</div>', unsafe_allow_html=True)
    else:
        # ── DATE CONFIGURATION ────────────────────────────────
        st.markdown('<div class="card"><div class="card-title">📅 <span class="accent">Report Date Configuration</span></div>', unsafe_allow_html=True)

        col1, col2, col3, col4 = st.columns([2, 2, 2, 1.5])
        with col1:
            op_input = st.date_input("Opening Date",
                value=os_dates[0], min_value=os_dates[0], max_value=os_dates[-1],
                format="DD-MM-YYYY", key="cal_op")
        with col2:
            inter_dates = [d for d in os_dates if d > op_input]
            if inter_dates:
                int_input = st.date_input("Intermediate Date",
                    value=inter_dates[0], min_value=inter_dates[0], max_value=inter_dates[-1],
                    format="DD-MM-YYYY", key="cal_int")
            else:
                int_input = op_input
                st.date_input("Intermediate Date", value=op_input,
                              disabled=True, format="DD-MM-YYYY", key="cal_int")
        with col3:
            cl_min = int_input + timedelta(days=1) if int_input > op_input else op_input + timedelta(days=1)
            cl_input = st.date_input("Closing Date",
                value=date.today(), min_value=cl_min, max_value=date.today(),
                format="DD-MM-YYYY", key="cal_cl")
        with col4:
            st.markdown("<br>", unsafe_allow_html=True)
            generate = st.button("🔍 Generate Report", type="primary", use_container_width=True)

        valid_op = op_input in os_dates
        if not valid_op:
            st.markdown(
                f'<div class="alert-warn">⚠️ {fmt_date(op_input)} पर Opening Stock नहीं है। '
                f'Valid dates: <strong>{" | ".join([fmt_date(d) for d in os_dates])}</strong></div>',
                unsafe_allow_html=True)
        st.markdown('</div>', unsafe_allow_html=True)

        # ── GENERATE ─────────────────────────────────────────
        if generate and valid_op and int_input and int_input > op_input:
            with st.spinner("⏳ Generating report..."):
                result_df, col_names = calculate(df, op_input, int_input, cl_input)
                st.session_state.result     = result_df
                st.session_state.col_names  = col_names
                st.session_state.result_op  = op_input
                st.session_state.result_int = int_input
                st.session_state.result_cl  = cl_input

        # ── RESULTS ──────────────────────────────────────────
        if st.session_state.result is not None and len(st.session_state.result) > 0:
            res  = st.session_state.result
            cn   = st.session_state.col_names
            op   = st.session_state.result_op
            intr = st.session_state.result_int
            cl   = st.session_state.result_cl

            # ── KPI CARDS ─────────────────────────────────────
            total_skus    = len(res)
            total_apr_os  = int(res['Apr-OS'].sum())
            total_sep_os  = int(res['Sep-OS'].sum())
            total_pu      = int(res['PU'].sum() + res['PU.1'].sum())
            total_sl      = int(res['SL'].sum() + res['SL.1'].sum())
            total_cl_cs   = int(res[cn['cl_cs']].sum())
            total_int_cs  = int(res[cn['int_cs']].sum())

            st.markdown(f"""
            <div class="kpi-row">
              <div class="kpi" style="--accent:#c9184a; --icon-bg:#fff0f3;">
                <div class="kpi-icon">📦</div>
                <div class="kpi-body">
                  <div class="kpi-label">Total SKUs</div>
                  <div class="kpi-value" style="color:#c9184a;">{total_skus:,}</div>
                  <div class="kpi-sub">Unique barcodes</div>
                </div>
              </div>
              <div class="kpi" style="--accent:#0369a1; --icon-bg:#eff6ff;">
                <div class="kpi-icon">🏷️</div>
                <div class="kpi-body">
                  <div class="kpi-label">Apr Opening Stock</div>
                  <div class="kpi-value" style="color:#0369a1;">{total_apr_os:,}</div>
                  <div class="kpi-sub">{fmt_date(op)}</div>
                </div>
              </div>
              <div class="kpi" style="--accent:#047857; --icon-bg:#f0fdf4;">
                <div class="kpi-icon">📥</div>
                <div class="kpi-body">
                  <div class="kpi-label">Total Purchase</div>
                  <div class="kpi-value" style="color:#047857;">{total_pu:,}</div>
                  <div class="kpi-sub">Both periods</div>
                </div>
              </div>
              <div class="kpi" style="--accent:#b45309; --icon-bg:#fffbeb;">
                <div class="kpi-icon">🎯</div>
                <div class="kpi-body">
                  <div class="kpi-label">Intermediate CS</div>
                  <div class="kpi-value" style="color:#b45309;">{total_int_cs:,}</div>
                  <div class="kpi-sub">{fmt_date(intr)}</div>
                </div>
              </div>
              <div class="kpi" style="--accent:#7c3aed; --icon-bg:#f5f3ff;">
                <div class="kpi-icon">✅</div>
                <div class="kpi-body">
                  <div class="kpi-label">Closing Stock</div>
                  <div class="kpi-value" style="color:#7c3aed;">{total_cl_cs:,}</div>
                  <div class="kpi-sub">{fmt_date(cl)}</div>
                </div>
              </div>
            </div>
            """, unsafe_allow_html=True)

            # ── TABS: Export | Verify ─────────────────────────
            tab_export, tab_verify = st.tabs(["⬇️  Export & Download", "🔍  Verify Data"])

            # ════════════════════════════════════════════════
            # TAB — EXPORT
            # ════════════════════════════════════════════════
            with tab_export:
                st.markdown('<div class="card"><div class="card-title">⬇️ <span class="accent">Export & Download</span></div>', unsafe_allow_html=True)

                exp1, exp2, exp3 = st.columns(3)

                with exp1:
                    st.markdown("""
                    <div class="export-card">
                        <div class="export-card-icon">📊</div>
                        <div class="export-card-title">Excel Report</div>
                        <div class="export-card-desc">Full inventory with Summary sheet</div>
                    </div>
                    """, unsafe_allow_html=True)
                    excel_bytes = to_excel(res, cn, op, intr, cl)
                    st.download_button(
                        "⬇️ Download Excel",
                        data=excel_bytes,
                        file_name=f"UCB_Inventory_{op}_to_{cl}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True
                    )

                with exp2:
                    st.markdown("""
                    <div class="export-card">
                        <div class="export-card-icon">📄</div>
                        <div class="export-card-title">CSV Export</div>
                        <div class="export-card-desc">Raw data for further analysis</div>
                    </div>
                    """, unsafe_allow_html=True)
                    csv_data = res.to_csv(index=False).encode('utf-8')
                    st.download_button(
                        "⬇️ Download CSV",
                        data=csv_data,
                        file_name=f"UCB_Inventory_{op}_to_{cl}.csv",
                        mime="text/csv",
                        use_container_width=True
                    )

                with exp3:
                    st.markdown("""
                    <div class="export-card">
                        <div class="export-card-icon">📋</div>
                        <div class="export-card-title">Summary Sheet</div>
                        <div class="export-card-desc">Quick reference numbers</div>
                    </div>
                    """, unsafe_allow_html=True)
                    summary_txt = f"""UCB Inventory Summary
Period: {fmt_date(op)} → {fmt_date(intr)} → {fmt_date(cl)}
Total SKUs       : {total_skus:,}
Apr Opening Stock: {total_apr_os:,}
Total Purchase   : {total_pu:,}
Total Sales      : {total_sl:,}
Sep Opening Stock: {total_sep_os:,}
Intermediate CS  : {total_int_cs:,}  ({fmt_date(intr)})
Closing CS       : {total_cl_cs:,}  ({fmt_date(cl)})
"""
                    st.download_button(
                        "⬇️ Download Summary",
                        data=summary_txt.encode(),
                        file_name=f"UCB_Summary_{op}_to_{cl}.txt",
                        mime="text/plain",
                        use_container_width=True
                    )

                st.markdown('</div>', unsafe_allow_html=True)

                # ── Quick Summary ────────────────────────────
                net_change = total_cl_cs - total_apr_os
                arrow = '▲' if net_change >= 0 else '▼'
                chg_color = '#15803d' if net_change >= 0 else '#c9184a'

                st.markdown(f"""
                <div class="card">
                  <div class="card-title">📌 <span class="accent">Quick Summary</span></div>
                  <div class="summary-grid">
                    <div class="summary-item">
                      <div class="summary-item-label">Report Period</div>
                      <div class="summary-item-value">{fmt_date(op)} → {fmt_date(cl)}</div>
                    </div>
                    <div class="summary-item">
                      <div class="summary-item-label">Net Stock Change</div>
                      <div class="summary-item-value" style="color:{chg_color};">{arrow} {abs(net_change):,}</div>
                    </div>
                    <div class="summary-item">
                      <div class="summary-item-label">Generated On</div>
                      <div class="summary-item-value" style="color:#374151;">{date.today().strftime('%d %b %Y')}</div>
                    </div>
                  </div>
                </div>
                """, unsafe_allow_html=True)

            # ════════════════════════════════════════════════
            # TAB — VERIFY DATA
            # ════════════════════════════════════════════════
            with tab_verify:

                op_dt_v  = pd.Timestamp(op)
                int_dt_v = pd.Timestamp(intr)
                cl_dt_v  = pd.Timestamp(cl)

                raw_p1     = df[(df['Doc Date'] > op_dt_v)  & (df['Doc Date'] < int_dt_v)  & df['Doc Type'].isin(TX_TYPES)]
                raw_p2     = df[(df['Doc Date'] >= int_dt_v) & (df['Doc Date'] <= cl_dt_v) & df['Doc Type'].isin(TX_TYPES)]
                raw_apr_os = df[(df['Doc Date'] == op_dt_v) & df['Doc Type'].isin(OS_TYPES)]
                raw_sep_os = df[(df['Doc Date'] == int_dt_v) & df['Doc Type'].isin(OS_TYPES)]

                apr_os_qty  = int(raw_apr_os['Qty'].sum())
                sep_os_qty  = int(raw_sep_os['Qty'].sum())
                p1_rows     = len(raw_p1)
                p2_rows     = len(raw_p2)

                # ── 4 Metric Cards ──────────────────────────
                st.markdown(f"""
                <div class="kpi-row">
                  <div class="kpi" style="--accent:#c9184a; --icon-bg:#fff0f3;">
                    <div class="kpi-icon">📦</div>
                    <div class="kpi-body">
                      <div class="kpi-label">Apr Opening Stock</div>
                      <div class="kpi-value" style="color:#c9184a;">{apr_os_qty:,}</div>
                      <div class="kpi-sub">{len(raw_apr_os):,} rows · {fmt_date(op)}</div>
                    </div>
                  </div>
                  <div class="kpi" style="--accent:#0369a1; --icon-bg:#eff6ff;">
                    <div class="kpi-icon">🏷️</div>
                    <div class="kpi-body">
                      <div class="kpi-label">Sep Opening Stock</div>
                      <div class="kpi-value" style="color:#0369a1;">{sep_os_qty:,}</div>
                      <div class="kpi-sub">{len(raw_sep_os):,} rows · {fmt_date(intr)}</div>
                    </div>
                  </div>
                  <div class="kpi" style="--accent:#047857; --icon-bg:#f0fdf4;">
                    <div class="kpi-icon">📊</div>
                    <div class="kpi-body">
                      <div class="kpi-label">Period 1 Transactions</div>
                      <div class="kpi-value" style="color:#047857;">{p1_rows:,}</div>
                      <div class="kpi-sub">{fmt_date(op)} → {fmt_date(intr)}</div>
                    </div>
                  </div>
                  <div class="kpi" style="--accent:#b45309; --icon-bg:#fffbeb;">
                    <div class="kpi-icon">📋</div>
                    <div class="kpi-body">
                      <div class="kpi-label">Period 2 Transactions</div>
                      <div class="kpi-value" style="color:#b45309;">{p2_rows:,}</div>
                      <div class="kpi-sub">{fmt_date(intr)} → {fmt_date(cl)}</div>
                    </div>
                  </div>
                </div>
                """, unsafe_allow_html=True)

                # ── Period Tables ────────────────────────────
                p1_totals = raw_p1.groupby('Doc Type')['Qty'].sum().reset_index()
                p1_totals.columns = ['Transaction Type', 'Quantity']
                p2_totals = raw_p2.groupby('Doc Type')['Qty'].sum().reset_index()
                p2_totals.columns = ['Transaction Type', 'Quantity']

                c_p1, c_p2 = st.columns(2)
                with c_p1:
                    st.markdown('<div class="card"><div class="card-title">📅 <span class="accent">Period 1 — Raw Totals</span> &nbsp;<span style="font-weight:400;color:#6b7280;text-transform:none;letter-spacing:0;">(' + fmt_date(op) + ' → ' + fmt_date(intr) + ')</span></div>', unsafe_allow_html=True)
                    if not p1_totals.empty:
                        st.dataframe(
                            p1_totals.style
                                .set_properties(**{'font-weight': '600'}, subset=['Transaction Type'])
                                .format({'Quantity': '{:,.0f}'})
                                .set_table_styles([
                                    {'selector': 'thead th', 'props': [('background-color','#c9184a'),('color','white'),('font-weight','700'),('font-size','0.8rem')]},
                                    {'selector': 'tbody tr:nth-child(even)', 'props': [('background-color','#fff5f7')]},
                                    {'selector': 'tbody tr:hover', 'props': [('background-color','#fce8f0')]},
                                ]),
                            use_container_width=True, hide_index=True
                        )
                    else:
                        st.info("No transaction data found for Period 1.")
                    st.markdown('</div>', unsafe_allow_html=True)

                with c_p2:
                    st.markdown('<div class="card"><div class="card-title">📅 <span class="accent">Period 2 — Raw Totals</span> &nbsp;<span style="font-weight:400;color:#6b7280;text-transform:none;letter-spacing:0;">(' + fmt_date(intr) + ' → ' + fmt_date(cl) + ')</span></div>', unsafe_allow_html=True)
                    if not p2_totals.empty:
                        st.dataframe(
                            p2_totals.style
                                .set_properties(**{'font-weight': '600'}, subset=['Transaction Type'])
                                .format({'Quantity': '{:,.0f}'})
                                .set_table_styles([
                                    {'selector': 'thead th', 'props': [('background-color','#0369a1'),('color','white'),('font-weight','700'),('font-size','0.8rem')]},
                                    {'selector': 'tbody tr:nth-child(even)', 'props': [('background-color','#eff6ff')]},
                                    {'selector': 'tbody tr:hover', 'props': [('background-color','#dbeafe')]},
                                ]),
                            use_container_width=True, hide_index=True
                        )
                    else:
                        st.info("No transaction data found for Period 2.")
                    st.markdown('</div>', unsafe_allow_html=True)

                # ── All Doc Types Table ──────────────────────
                st.markdown('<div class="card"><div class="card-title">🗂️ <span class="accent">All Document Types — Complete Raw Data</span></div>', unsafe_allow_html=True)
                all_doc_types = df.groupby('Doc Type').agg(
                    Rows=('Qty','count'), Total_Qty=('Qty','sum')
                ).reset_index().sort_values('Rows', ascending=False)
                all_doc_types.columns = ['Document Type', 'Row Count', 'Total Quantity']
                st.dataframe(
                    all_doc_types.style
                        .set_properties(**{'font-weight': '600'}, subset=['Document Type'])
                        .format({'Row Count': '{:,}', 'Total Quantity': '{:,.0f}'})
                        .set_table_styles([
                            {'selector': 'thead th', 'props': [('background-color','#374151'),('color','white'),('font-weight','700'),('font-size','0.8rem')]},
                            {'selector': 'tbody tr:nth-child(even)', 'props': [('background-color','#f9fafb')]},
                            {'selector': 'tbody tr:hover', 'props': [('background-color','#f3f4f6')]},
                        ]),
                    use_container_width=True, hide_index=True
                )
                st.markdown('</div>', unsafe_allow_html=True)

        elif st.session_state.result is not None and len(st.session_state.result) == 0:
            st.markdown('<div class="alert-warn">⚠️ इस date range में कोई data नहीं मिला।</div>', unsafe_allow_html=True)

else:
    # ── Empty State ───────────────────────────────────────────
    st.markdown("""
    <div class="card" style="text-align:center; padding:22px 20px;">
        <div style="font-size:2rem; margin-bottom:8px;">📂</div>
        <div style="font-size:0.95rem; font-weight:700; color:#c9184a; margin-bottom:6px;">
            Upload Your Inventory File to Begin
        </div>
        <div style="font-size:0.78rem; color:#6b7280; max-width:460px; margin:0 auto 14px;">
            Please upload your Excel file using the upload box above.
            The file must contain a <strong>'Report'</strong> sheet with columns:
            Doc Type, Doc Date, Barcode and Qty.
        </div>
        <div style="display:flex; gap:8px; justify-content:center; flex-wrap:wrap;">
          <div style="background:#fff5f7;border:1px solid #f4a0b5;border-radius:8px;padding:6px 14px;font-size:0.73rem;color:#c9184a;font-weight:600;">
            ✅ Apr-OS &amp; Sep-OS Support
          </div>
          <div style="background:#fff5f7;border:1px solid #f4a0b5;border-radius:8px;padding:6px 14px;font-size:0.73rem;color:#c9184a;font-weight:600;">
            📋 Inventory Reports
          </div>
          <div style="background:#fff5f7;border:1px solid #f4a0b5;border-radius:8px;padding:6px 14px;font-size:0.73rem;color:#c9184a;font-weight:600;">
            ⬇️ Excel &amp; CSV Export
          </div>
        </div>
    </div>
    """, unsafe_allow_html=True)

# ══════════════════════════════════════════════════════════════
#  FOOTER
# ══════════════════════════════════════════════════════════════
st.markdown("""
<div style="
    background: linear-gradient(135deg, #1f2937 0%, #111827 100%);
    border-radius: 14px;
    padding: 18px 28px;
    margin-top: 32px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    box-shadow: 0 4px 16px rgba(0,0,0,0.15);
">
  <div style="display:flex; align-items:center; gap:14px;">
    <div style="
        background: rgba(201,24,74,0.2);
        border: 1px solid rgba(201,24,74,0.3);
        border-radius: 10px;
        width: 42px; height: 42px;
        display: flex; align-items: center; justify-content: center;
        font-size: 1.3rem; flex-shrink:0;
    ">👨‍💻</div>
    <div>
      <div style="font-size:0.7rem; font-weight:600; color:rgba(255,255,255,0.45); text-transform:uppercase; letter-spacing:0.08em; margin-bottom:2px;">
        Developed by
      </div>
      <div style="font-size:0.95rem; font-weight:700; color:#ffffff;">
        Shamim Ahmad
      </div>
    </div>
  </div>

  <div style="
      width: 1px; height: 36px;
      background: rgba(255,255,255,0.12);
  "></div>

  <div style="display:flex; align-items:center; gap:10px;">
    <div style="
        background: rgba(255,255,255,0.08);
        border-radius: 8px;
        padding: 8px 16px;
        display:flex; align-items:center; gap:8px;
    ">
      <span style="font-size:1rem;">📧</span>
      <div>
        <div style="font-size:0.62rem; font-weight:600; color:rgba(255,255,255,0.45); text-transform:uppercase; letter-spacing:0.06em;">Contact</div>
        <a href="mailto:Shamim.Ahmed@ssipl.in" style="
            font-size:0.82rem; font-weight:600; color:#fb7185;
            text-decoration:none;
        ">Shamim.Ahmed@ssipl.in</a>
      </div>
    </div>
  </div>

  <div style="
      font-size: 0.68rem;
      color: rgba(255,255,255,0.3);
      font-weight: 500;
  ">
    Stock Aging Reporter &nbsp;·&nbsp; v1.0
  </div>
</div>
""", unsafe_allow_html=True)