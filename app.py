"""
app.py  -  Mode Hopping Analysis Web App (Streamlit)
=====================================================
Supports two data formats:
  1. PC Raw Data  : paired {SN}_Operational Current_*.csv + {SN}_Maximum Current_*.csv
  2. WRP Raw Data : single file per SN (CSV / XLS / XLSX), columns without brackets

Key behaviours (WRP format):
  - Reads CSV, XLS (binary or SpreadsheetML XML), and XLSX automatically.
  - When a folder contains both CSV and XLS for the same SN, CSV is preferred
    (CSV is always the most up-to-date copy; XLS is treated as a partial backup).
  - ALL TESTNUMBER sessions in a file are analysed independently – one 4-CH
    block is written per (SN, Equipment) test session, so multi-retest SNs are
    fully captured instead of only the last test being kept.

Deploy on Streamlit Cloud:
  1. Push this folder to a public GitHub repo
  2. Go to https://share.streamlit.io  -> New app -> pick your repo -> app.py
"""

import io
import os
import re
import sys
import zipfile
import tempfile

import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Alignment
from openpyxl.utils import get_column_letter

# ── page config ───────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Mode Hopping Analysis",
    page_icon="laser.png" if os.path.exists("laser.png") else ":flashlight:",
    layout="wide",
)

# ── custom CSS ────────────────────────────────────────────────────────────────
st.markdown("""
<style>
    /* Main background */
    .stApp { background-color: #0f1117; color: #e8eaf0; }

    /* Header */
    .main-title {
        font-family: 'Courier New', monospace;
        font-size: 2.2rem;
        font-weight: 700;
        color: #4fc3f7;
        letter-spacing: 2px;
        margin-bottom: 0;
    }
    .sub-title {
        font-family: 'Courier New', monospace;
        font-size: 0.9rem;
        color: #78909c;
        margin-top: 4px;
        letter-spacing: 1px;
    }

    /* Cards */
    .info-card {
        background: #1a1f2e;
        border: 1px solid #2a3a50;
        border-radius: 8px;
        padding: 16px 20px;
        margin-bottom: 12px;
    }

    /* Result table tweaks */
    .stDataFrame { border-radius: 6px; }

    /* Issue badges */
    .badge {
        display: inline-block;
        padding: 3px 10px;
        border-radius: 12px;
        font-size: 0.78rem;
        font-weight: 600;
        font-family: monospace;
    }
    .badge-mh  { background: #3d3200; color: #ffd600; }
    .badge-smsr{ background: #3d1f00; color: #ff9800; }
    .badge-mm  { background: #3d0000; color: #ef5350; }
    .badge-txp { background: #00243d; color: #4fc3f7; }
    .badge-pass{ background: #003d1a; color: #66bb6a; }

    /* Step numbers */
    .step-num {
        background: #4fc3f7;
        color: #0f1117;
        border-radius: 50%;
        width: 26px; height: 26px;
        display: inline-flex;
        align-items: center; justify-content: center;
        font-weight: 700; font-size: 0.85rem;
        margin-right: 8px;
    }

    /* Download button */
    .stDownloadButton button {
        background-color: #1565c0 !important;
        color: white !important;
        border-radius: 6px !important;
        font-family: monospace !important;
        font-weight: 600 !important;
        letter-spacing: 1px !important;
        padding: 10px 28px !important;
        border: none !important;
        width: 100%;
    }
    .stDownloadButton button:hover {
        background-color: #1976d2 !important;
    }
</style>
""", unsafe_allow_html=True)

# ── header ────────────────────────────────────────────────────────────────────
st.markdown('<p class="main-title">MODE HOPPING ANALYSIS</p>', unsafe_allow_html=True)
st.markdown('<p class="sub-title">Optical Transceiver  |  WRP / PC Raw Data  ->  Filled Excel Report</p>',
            unsafe_allow_html=True)
st.markdown("---")

# ── shared constants ──────────────────────────────────────────────────────────
CH_RANGE = {1:(1265,1275), 2:(1285,1295), 3:(1305,1315), 4:(1325,1335)}

FILL_YELLOW = PatternFill("solid", fgColor="FFFF00")
FILL_ORANGE = PatternFill("solid", fgColor="FFA500")
FILL_RED    = PatternFill("solid", fgColor="FF0000")
FILL_LBLUE  = PatternFill("solid", fgColor="ADD8E6")
FILL_WHITE  = PatternFill("solid", fgColor="FFFFFF")
FILL_GREEN  = PatternFill("solid", fgColor="90EE90")
FILL_GRAY   = PatternFill("solid", fgColor="D9D9D9")
FILL_DATA   = PatternFill("solid", fgColor="FFFACD")

ISSUE_FILL = {
    "Mode Hopping":         FILL_YELLOW,
    "SMSR":                 FILL_ORANGE,
    "Multimode":            FILL_RED,
    "TxP Less":             FILL_LBLUE,
    "Mode Hopping + SMSR":  FILL_YELLOW,
    "PASS":                 FILL_GREEN,
    "TBD":                  FILL_WHITE,
}

COL = dict(SN=1, WO=2, Issue=3, Equipment=4, CH=5,
           Ope_Cur=6, Ope_Temp=7, Ope_WL=8, Oper_status=9,
           Max_Cur=10, Max_Temp=11, Max_WL=12, Max_status=13)

TEMPLATE_HEADERS = [
    "SN", "WO", "Issue", "Equipment", "CH",
    "Operational Current", "Oper Temperature", "Oper Wavelength", "Oper status",
    "Max Current", "Max Temperature", "Max Wavelength", "Max status",
]

# ── analysis helpers ──────────────────────────────────────────────────────────

def strip_brackets(df):
    df.columns = [c.strip("[]") for c in df.columns]
    return df

def _read_spreadsheetml(path):
    """Parse Office 2003 SpreadsheetML XML (.xls saved as XML) into a DataFrame."""
    import xml.etree.ElementTree as ET, re as _re
    NS = {'ss': 'urn:schemas-microsoft-com:office:spreadsheet'}
    with open(path, 'r', encoding='utf-8', errors='replace') as f:
        content = _re.sub(r' +\n', '\n', f.read())
    root = ET.fromstring(content)
    ws    = root.find('.//ss:Worksheet', NS)
    table = ws.find('ss:Table', NS)
    rows_data = []
    for row in table.findall('ss:Row', NS):
        cells = []
        for cell in row.findall('ss:Cell', NS):
            data = cell.find('ss:Data', NS)
            cells.append(data.text if data is not None else None)
        rows_data.append(cells)
    if not rows_data:
        return pd.DataFrame()
    headers = [str(h) if h is not None else '' for h in rows_data[0]]
    return pd.DataFrame(rows_data[1:], columns=headers)

def read_data_file(path):
    """Read CSV, XLS (binary or SpreadsheetML XML), or XLSX into a DataFrame."""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".csv":
        return pd.read_csv(path)
    elif ext == ".xlsx":
        return pd.read_excel(path, engine="openpyxl")
    elif ext == ".xls":
        # Detect SpreadsheetML XML vs legacy binary XLS
        with open(path, 'rb') as f:
            header = f.read(6)
        if header.startswith(b'<?xml') or header.startswith(b'\xef\xbb\xbf<?'):
            return _read_spreadsheetml(path)
        else:
            return pd.read_excel(path, engine="xlrd")
    else:
        raise ValueError("Unsupported file type: {}".format(ext))

def failures(df):
    # Exclude both "0" (pass) and NaN/None (empty cell in XLS).
    fid = df["FailureCodeID"].astype(str).str.strip()
    return df[~fid.isin(["0", "0.0", "nan", "None", ""])]

def up_row(ch_df, fail_idx):
    pos = ch_df.index.get_loc(fail_idx)
    return ch_df.iloc[max(0, pos - 1)]

def fmt_t(v): return round(float(v), 2) if v != "" else ""
def fmt_w(v): return round(float(v), 3) if v != "" else ""

def smsr_label(txp):
    if pd.isna(txp): return "SMSR NaN"
    return "SMSR {}dB".format(int(abs(txp)))

def dw_value(fc_str):
    try:    return abs(float(str(fc_str).split(":")[1]))
    except: return 0.0

def is_smsr_txp(txp):
    return pd.isna(txp) or (not pd.isna(txp) and float(txp) < -10)

def normalise_issue(raw):
    if re.match(r"^SMSR", raw) and "Mode Hopping" not in raw:
        return "SMSR"
    return raw

def get_issue_fill(issue):
    if issue in ISSUE_FILL:
        return ISSUE_FILL[issue]
    for key, fill in ISSUE_FILL.items():
        if key in issue:
            return fill
    return FILL_WHITE

def make_block(sn, wo, issue, equip):
    norm = normalise_issue(issue)
    return {
        "CH{}".format(i): dict(
            SN=sn, WO=wo, Issue=norm, Equipment=equip, CH="CH{}".format(i),
            Ope_Cur=0, Ope_Temp="", Ope_WL="", Oper_status="",
            Max_Cur=0, Max_Temp="", Max_WL="", Max_status="",
        )
        for i in range(1, 5)
    }

def fill_ope(block, n, t, w, s):
    r = block["CH{}".format(n)]
    r.update(Ope_Cur=1, Ope_Temp=fmt_t(t),
             Ope_WL=fmt_w(w) if w != "" else "", Oper_status=s)

def fill_max(block, n, t, w, s):
    r = block["CH{}".format(n)]
    r.update(Max_Cur=1, Max_Temp=fmt_t(t),
             Max_WL=fmt_w(w) if w != "" else "", Max_status=s)

def find_multimode_event(df_max):
    df2 = df_max.copy()
    df2["ch_n"] = pd.to_numeric(df2["CHNumber"].str.split("_").str[0], errors="coerce")
    df2 = df2[df2["ch_n"].notna()].copy()
    df2["ch_n"] = df2["ch_n"].astype(int)

    def check_temps(temp_list):
        for t in sorted(temp_list, reverse=True):
            grp = df2[abs(df2["Case_Temp"] - t) < 0.05]
            wl_map = {}
            for _, row in grp.iterrows():
                ch = row["ch_n"]
                if ch not in wl_map:
                    wl_map[ch] = row["Wavelength"]
            for anchor_ch, (lo, hi) in CH_RANGE.items():
                if len([c for c, w in wl_map.items() if lo <= w <= hi]) >= 3:
                    anchor_rows = grp[grp["ch_n"] == anchor_ch]
                    if not anchor_rows.empty:
                        return anchor_ch, t, anchor_rows.iloc[0]["Wavelength"]
        return None, None, None

    fail_temps = failures(df_max)["Case_Temp"].unique().tolist()
    r = check_temps(fail_temps)
    if r[0] is not None:
        return r
    return check_temps(df2["Case_Temp"].unique().tolist())

# ══════════════════════════════════════════════════════════════════════════════
#  PC RAW  (paired Operational + Maximum files per SN)
# ══════════════════════════════════════════════════════════════════════════════

def detect_issue_pc(df_ope, df_max):
    types = set()
    for _, f in failures(df_ope).iterrows():
        if "_" not in str(f["CHNumber"]): continue
        dw = dw_value(f["FailureCodeID"])
        types.add("TxP Less" if dw > 1 else ("SMSR" if (not pd.isna(f["TXP"]) and float(f["TXP"]) < -10) else "Mode Hopping"))

    for _, f in failures(df_max).iterrows():
        if "_" not in str(f["CHNumber"]): continue
        dw = dw_value(f["FailureCodeID"])
        types.add("Multimode_candidate" if dw > 1 else ("SMSR" if (not pd.isna(f["TXP"]) and float(f["TXP"]) < -10) else "Mode Hopping"))

    if "Multimode_candidate" in types:
        if find_multimode_event(df_max)[0] is not None:
            types.add("Multimode")
        types.discard("Multimode_candidate")

    if not types:                                            return "PASS"
    if types == {"Mode Hopping"}:                           return "Mode Hopping"
    if types == {"SMSR"}:                                   return "SMSR"
    if types == {"TxP Less"}:                               return "TxP Less"
    if types in ({"Multimode"}, {"Multimode","Mode Hopping"}, {"Multimode","SMSR"},
                 {"Multimode","TxP Less"}, {"Multimode","Mode Hopping","SMSR"}):
        return "Multimode"
    if "Multimode" in types:                                return "Multimode"
    if "Mode Hopping" in types and "SMSR" in types:        return "Mode Hopping + SMSR"
    if "Mode Hopping" in types and "TxP Less" in types:    return "Mode Hopping"
    return " + ".join(sorted(types))

def analyse_pc_sn(sn, df_ope, df_max):
    m = re.search(r"(\d{2}-\d{2}_\d{2}-\d{2})", sn)
    equip = m.group(1) if m else ""
    issue = detect_issue_pc(df_ope, df_max)
    block = make_block(sn, wo="", issue=issue, equip=equip)
    if issue == "PASS":
        return block

    for _, f in failures(df_ope).iterrows():
        ch_raw = str(f["CHNumber"])
        if "_" not in ch_raw: continue
        ch_num = int(ch_raw.split("_")[0])
        dw = dw_value(f["FailureCodeID"])
        status = "TxP Less" if dw > 1 else (smsr_label(f["TXP"]) if is_smsr_txp(f["TXP"]) else "Mode Hopping")
        if block["CH{}".format(ch_num)]["Ope_Cur"] == 0:
            ch_df = df_ope[df_ope["CHNumber"] == ch_raw]
            prev  = up_row(ch_df, f.name)
            wl    = prev["Wavelength"] if not pd.isna(prev["Wavelength"]) and prev["Wavelength"] != 0 else ""
            fill_ope(block, ch_num, prev["Case_Temp"], wl, status)

    if issue == "Multimode":
        anchor_ch, event_temp, anchor_wl = find_multimode_event(df_max)
        if anchor_ch is not None:
            fill_max(block, anchor_ch, event_temp, anchor_wl, "Multimode")
    else:
        ch_max_types = {}
        ch_max_first = {}
        for _, f in failures(df_max).iterrows():
            ch_raw = str(f["CHNumber"])
            if "_" not in ch_raw: continue
            ch_num = int(ch_raw.split("_")[0])
            dw = dw_value(f["FailureCodeID"])
            if dw > 1 and not is_smsr_txp(f["TXP"]): continue
            t = "SMSR" if is_smsr_txp(f["TXP"]) else "Mode Hopping"
            if ch_num not in ch_max_types:
                ch_max_types[ch_num] = set()
                ch_max_first[ch_num] = f
            ch_max_types[ch_num].add(t)
        for ch_num, types in ch_max_types.items():
            row = ch_max_first[ch_num]
            if "Mode Hopping" in types and "SMSR" in types:
                combined = "Mode Hopping + SMSR"
            elif "SMSR" in types:
                combined = smsr_label(row["TXP"])
            else:
                combined = "Mode Hopping"
            fill_max(block, ch_num, row["Case_Temp"], row["Wavelength"], combined)
    return block

# ══════════════════════════════════════════════════════════════════════════════
#  WRP RAW  (single CSV per SN)
# ══════════════════════════════════════════════════════════════════════════════

def last_test(df):
    valid_tn = df["TESTNUMBER"].dropna().unique()
    return df[df["TESTNUMBER"] == valid_tn[-1]].copy()

def detect_issue_wrp(lt):
    fail_rows = failures(lt)
    if len(fail_rows) == 0: return "PASS"
    types     = set()
    ope_types = set()   # types from Operational-current failures only
    for _, f in fail_rows.iterrows():
        ch_raw = str(f["CHNumber"])
        if "_" not in ch_raw: continue
        ch_num = int(ch_raw.split("_")[0])
        cur    = ch_raw.split("_")[1]
        txp = f["TXP"]; wl = f["Wavelength"]; dw = dw_value(f["FailureCodeID"])
        if dw > 5:
            lo, hi = CH_RANGE.get(ch_num, (0,9999))
            t = "TxP Less"
        else:
            t = "SMSR" if is_smsr_txp(txp) else "Mode Hopping"
        types.add(t)
        if cur == "Operational":
            ope_types.add(t)

    max_df = lt[lt["CHNumber"].str.endswith("_Maximum").fillna(False)].copy()
    if len(max_df):
        max_df["ch_n"] = pd.to_numeric(max_df["CHNumber"].str.split("_").str[0], errors="coerce")
        max_df = max_df[max_df["ch_n"].notna()].copy()
        max_df["ch_n"] = max_df["ch_n"].astype(int)
        for _, grp in max_df.groupby("Case_Temp"):
            wl_map = dict(zip(grp["ch_n"], grp["Wavelength"]))
            for anchor_ch, (lo, hi) in CH_RANGE.items():
                try:
                    if len([c for c, w in wl_map.items() if lo <= float(w) <= hi]) >= 3:
                        types.add("Multimode")
                except (TypeError, ValueError):
                    pass

    if not types:                                            return "PASS"
    if types == {"Mode Hopping"}:                           return "Mode Hopping"
    if types == {"SMSR"}:                                   return "SMSR"
    if types == {"TxP Less"}:                               return "TxP Less"
    if types == {"Multimode"}:                              return "Multimode"
    if "Multimode" in types:                                return "Multimode"
    if "Mode Hopping" in types and "SMSR" in types:        return "Mode Hopping + SMSR"
    if "SMSR" in types and "TxP Less" in types:
        # SMSR from Operational failures → TxP Less is secondary → "SMSR"
        # SMSR only from Maximum failures → instability at Ope + mode-hop at Max → "Mode Hopping + SMSR"
        return "SMSR" if "SMSR" in ope_types else "Mode Hopping + SMSR"
    if "Mode Hopping" in types and "TxP Less" in types:    return "Mode Hopping"
    return " + ".join(sorted(types))

def analyse_wrp_sn(df):
    """Analyse ALL test sessions in the DataFrame (one block per TESTNUMBER)."""
    # Ensure numeric types for key columns.
    # NOTE: FailureCodeID must NOT be converted – it uses "dW/dT:X" string
    # format; converting it turns "0" → 0.0 whose str() becomes "0.0" ≠ "0",
    # wrongly treating every PASS row as a failure.
    # Use is_numeric_dtype() instead of dtype==object so pandas StringDtype
    # (returned by SpreadsheetML readers) is also handled correctly.
    for col in ["TXP", "Wavelength", "Case_Temp"]:
        if col in df.columns and not pd.api.types.is_numeric_dtype(df[col]):
            df[col] = pd.to_numeric(df[col], errors="coerce")

    valid_tns = df["TESTNUMBER"].dropna().unique()
    blocks = []
    for tn in valid_tns:
        lt  = df[df["TESTNUMBER"] == tn].copy()
        sn  = lt["TESTSN"].iloc[0]
        wo  = lt["WO"].iloc[0]
        eq  = lt["EQUPMENT"].iloc[0]
        issue = detect_issue_wrp(lt)
        block = make_block(sn, wo, issue, eq)
        if issue != "PASS":
            for _, f in failures(lt).iterrows():
                ch_raw = str(f["CHNumber"])
                if "_" not in ch_raw: continue
                ch_num = int(ch_raw.split("_")[0]); cur = ch_raw.split("_")[1]
                txp = f["TXP"]; wl = f["Wavelength"]; dw = dw_value(f["FailureCodeID"])
                status = ("TxP Less" if dw > 5 else (smsr_label(txp) if is_smsr_txp(txp) else "Mode Hopping"))
                if cur == "Maximum":
                    if block["CH{}".format(ch_num)]["Max_Cur"] == 0:
                        fill_max(block, ch_num, f["Case_Temp"], wl, status)
                else:
                    if block["CH{}".format(ch_num)]["Ope_Cur"] == 0:
                        ch_df = lt[lt["CHNumber"] == ch_raw]
                        prev  = up_row(ch_df, f.name)
                        wl2   = prev["Wavelength"] if not pd.isna(prev["Wavelength"]) and prev["Wavelength"] != 0 else ""
                        fill_ope(block, ch_num, prev["Case_Temp"], wl2, status)
        blocks.append(block)
    return blocks

# ══════════════════════════════════════════════════════════════════════════════
#  XLSX WRITER
# ══════════════════════════════════════════════════════════════════════════════

def build_xlsx(all_blocks):
    """Build the result xlsx in-memory and return bytes."""
    # Create workbook from scratch (no template file needed)
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    wb = Workbook()
    ws = wb.active
    ws.title = "Mode Hopping Analysis"

    # Header row
    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(bold=True, color="FFFFFF", size=10)
    thin = Side(style="thin", color="444444")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for col_idx, h in enumerate(TEMPLATE_HEADERS, 1):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = border
    ws.row_dimensions[1].height = 32

    rows = [block["CH{}".format(ch)] for block in all_blocks for ch in range(1, 5)]

    for i, r in enumerate(rows):
        row_num = i + 2
        has_ope = r["Ope_Cur"] == 1
        has_max = r["Max_Cur"] == 1
        no_issue = not has_ope and not has_max
        i_fill  = get_issue_fill(r["Issue"])

        def wc(col_name, val, fill=None):
            cell = ws.cell(row=row_num, column=COL[col_name])
            cell.value = val if val != "" else None
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border
            if fill:
                cell.fill = fill

        wc("SN",          r["SN"])
        wc("WO",          r["WO"])
        wc("Issue",       r["Issue"],         fill=i_fill)
        wc("Equipment",   r["Equipment"])
        wc("CH",          r["CH"])
        wc("Ope_Cur",     r["Ope_Cur"],       fill=FILL_DATA if has_ope else (FILL_GRAY if no_issue else None))
        wc("Ope_Temp",    r["Ope_Temp"],      fill=FILL_DATA if has_ope else None)
        wc("Ope_WL",      r["Ope_WL"],        fill=FILL_DATA if has_ope else None)
        wc("Oper_status", r["Oper_status"],   fill=FILL_DATA if has_ope else None)
        wc("Max_Cur",     r["Max_Cur"],       fill=FILL_DATA if has_max else (FILL_GRAY if no_issue else None))
        wc("Max_Temp",    r["Max_Temp"],      fill=FILL_DATA if has_max else None)
        wc("Max_WL",      r["Max_WL"],        fill=FILL_DATA if has_max else None)
        wc("Max_status",  r["Max_status"],    fill=FILL_DATA if has_max else None)

    # Auto width
    col_widths = [22,12,22,18,6,8,10,14,18,8,10,14,18]
    for idx, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(idx)].width = w

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()

# ══════════════════════════════════════════════════════════════════════════════
#  STREAMLIT UI
# ══════════════════════════════════════════════════════════════════════════════

col_left, col_right = st.columns([1, 1])

# ── LEFT: upload & settings ───────────────────────────────────────────────────
with col_left:
    st.markdown("### <span class='step-num'>1</span> Upload ZIP File", unsafe_allow_html=True)
    uploaded = st.file_uploader(
        "Drag & drop your ZIP (containing CSV / XLS / XLSX files)",
        type=["zip"],
    )

    st.markdown("### <span class='step-num'>2</span> Select Data Format", unsafe_allow_html=True)
    fmt = st.radio(
        "format",
        options=["Auto-detect", "PC Raw Data (Ope + Max paired)", "WRP Raw Data (single CSV per SN)"],
    )

    st.markdown("""
    <div class="info-card">
    <b>PC Raw Data</b> &nbsp;—&nbsp; two files per SN:<br>
    &nbsp;&nbsp;<code>{SN}_Operational Current_*.csv/xls/xlsx</code><br>
    &nbsp;&nbsp;<code>{SN}_Maximum Current_*.csv/xls/xlsx</code><br>
    &nbsp;&nbsp;Column names wrapped in <code>[brackets]</code>
    <br><br>
    <b>WRP Raw Data</b> &nbsp;—&nbsp; one file per SN:<br>
    &nbsp;&nbsp;<code>P172254XXXXXX.csv / .xls / .xlsx</code><br>
    &nbsp;&nbsp;Contains TESTNUMBER / TESTSN / EQUPMENT columns
    </div>
    """, unsafe_allow_html=True)

# ── RIGHT: run & download ─────────────────────────────────────────────────────
with col_right:
    st.markdown("### <span class='step-num'>3</span> Run Analysis", unsafe_allow_html=True)

    run_btn = st.button("Analyze")

    if run_btn and uploaded:
        with st.spinner("Analyzing..."):
            try:
                # Unzip to temp dir
                with tempfile.TemporaryDirectory() as tmpdir:
                    with zipfile.ZipFile(uploaded, "r") as zf:
                        zf.extractall(tmpdir)

                    # Flatten: find all CSV / XLS / XLSX recursively
                    # For WRP: if a folder has both CSV and XLS for the same SN, prefer CSV
                    all_csvs = []
                    for root, dirs, files in os.walk(tmpdir):
                        if not files:
                            continue
                        # Group files in this folder by stem (SN)
                        by_stem = {}
                        for f in sorted(files):
                            if f.startswith("~"):
                                continue
                            ext = os.path.splitext(f)[1].lower()
                            if ext in (".csv", ".xls", ".xlsx"):
                                stem = os.path.splitext(f)[0]
                                by_stem.setdefault(stem, []).append((ext, os.path.join(root, f)))
                        for stem, candidates in by_stem.items():
                            # Priority: .csv > .xlsx > .xls  (csv is most up-to-date)
                            for preferred in (".csv", ".xlsx", ".xls"):
                                match = [p for e, p in candidates if e == preferred]
                                if match:
                                    all_csvs.append(match[0])
                                    break

                    # Determine format
                    detected_fmt = fmt
                    if fmt == "Auto-detect":
                        basenames = [os.path.basename(p) for p in all_csvs]
                        has_ope = any("Operational" in f for f in basenames)
                        has_max = any("Maximum" in f for f in basenames)
                        detected_fmt = ("PC Raw Data (Ope + Max paired)"
                                        if (has_ope and has_max) else
                                        "WRP Raw Data (single CSV per SN)")

                    all_blocks = []
                    results_summary = []
                    errors = []

                    # ── PC format ────────────────────────────────────────────
                    if "PC Raw" in detected_fmt:
                        ope_map = {}; max_map = {}
                        for path in all_csvs:
                            fname = os.path.basename(path)
                            sn = fname.split("_")[0]
                            if "Operational" in fname: ope_map[sn] = path
                            elif "Maximum"     in fname: max_map[sn] = path

                        for sn in sorted(ope_map.keys()):
                            if sn not in max_map:
                                errors.append("{}: missing Maximum file".format(sn))
                                continue
                            try:
                                df_ope = strip_brackets(read_data_file(ope_map[sn]))
                                df_max = strip_brackets(read_data_file(max_map[sn]))
                                block  = analyse_pc_sn(sn, df_ope, df_max)
                                all_blocks.append(block)
                                issue  = list(block.values())[0]["Issue"]
                                results_summary.append({"SN": sn, "Issue": issue,
                                    "Format": "PC Raw"})
                            except Exception as e:
                                errors.append("{}: {}".format(sn, e))

                    # ── WRP format ────────────────────────────────────────────
                    else:
                        for path in all_csvs:
                            sn = os.path.splitext(os.path.basename(path))[0]
                            try:
                                df     = read_data_file(path)
                                if df.empty or "TESTNUMBER" not in df.columns:
                                    errors.append("{}: empty or wrong format".format(sn))
                                    continue
                                blocks = analyse_wrp_sn(df)   # returns list of blocks
                                all_blocks.extend(blocks)
                                for block in blocks:
                                    issue = list(block.values())[0]["Issue"]
                                    equip = list(block.values())[0]["Equipment"]
                                    results_summary.append({"SN": sn, "Issue": issue,
                                        "Equipment": equip, "Format": "WRP Raw"})
                            except Exception as e:
                                errors.append("{}: {}".format(sn, e))

                    # Store results in session state
                    st.session_state["all_blocks"]  = all_blocks
                    st.session_state["summary"]     = results_summary
                    st.session_state["errors"]      = errors
                    st.session_state["detected_fmt"]= detected_fmt

            except Exception as e:
                st.error("Failed to process ZIP: {}".format(e))

    elif run_btn and not uploaded:
        st.warning("Please upload a ZIP file first.")

    # ── results ───────────────────────────────────────────────────────────────
    if "all_blocks" in st.session_state and st.session_state["all_blocks"]:
        blocks   = st.session_state["all_blocks"]
        summary  = st.session_state["summary"]
        errors   = st.session_state["errors"]
        det_fmt  = st.session_state["detected_fmt"]

        # Counts
        issue_counts = {}
        for s in summary:
            issue_counts[s["Issue"]] = issue_counts.get(s["Issue"], 0) + 1

        st.success("Done — {} SNs analyzed ({})".format(len(blocks), det_fmt.split("(")[0].strip()))

        # Issue breakdown
        BADGE_CLASS = {
            "Mode Hopping": "badge-mh",
            "SMSR": "badge-smsr",
            "Multimode": "badge-mm",
            "TxP Less": "badge-txp",
            "PASS": "badge-pass",
            "Mode Hopping + SMSR": "badge-mh",
        }
        badge_html = ""
        for issue, cnt in sorted(issue_counts.items(), key=lambda x: -x[1]):
            cls = BADGE_CLASS.get(issue, "badge-mh")
            badge_html += '<span class="badge {}">{} &nbsp;{}</span>&nbsp; '.format(cls, cnt, issue)
        st.markdown(badge_html, unsafe_allow_html=True)
        st.markdown("")

        # Summary table
        df_summary = pd.DataFrame(summary)
        cols = [c for c in ["SN", "Equipment", "Issue"] if c in df_summary.columns]
        st.dataframe(df_summary[cols], height=220)

        if errors:
            with st.expander("Errors ({})".format(len(errors))):
                for e in errors:
                    st.error(e)

        # Download
        st.markdown("### <span class='step-num'>4</span> Download Result", unsafe_allow_html=True)
        xlsx_bytes = build_xlsx(blocks)
        st.download_button(
            label="Download Analysis Result (.xlsx)",
            data=xlsx_bytes,
            file_name="Mode_Hopping_Analysis_Result.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

# ── footer ────────────────────────────────────────────────────────────────────
st.markdown("---")
st.markdown(
    '<p style="text-align:center; color:#455a64; font-family:monospace; font-size:0.75rem;">'
    'Mode Hopping Analysis Tool &nbsp;|&nbsp; Optical Transceiver QA'
    '</p>',
    unsafe_allow_html=True,
)
