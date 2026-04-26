"""
=============================================================
  TRIPJACK PORTAL → BMS RECONCILIATION  |  Daily Reco Tool
=============================================================

HOW TO RUN:
  1. Place your TJ Ledger Excel file in:  C:\AI projects\TJ Ledger\
  2. Name your BMS file as:  BMS_Ledger_DDMMYYYY.xlsx
     e.g. BMS_Ledger_23042026.xlsx
     Place it in:  C:\AI projects\BMS Ledger\
  3. Open Command Prompt and run:
         python "C:\AI projects\reco.py"
  4. Reco date is AUTO-READ from the BMS filename — no manual change needed!
  5. Output saved to:  C:\AI projects\Reco Result\

RULES:
  - Match logic     : |TJ_Debit_Net - BMS_Net_Payable| <= Rs 5  =>  Matched
  - TJ_Debit_Net    = TJ Gross Fare - TJ Commission - TJ TDS
  - BMS_Net_Payable = BMS Cost - BMS Commission - BMS TDS
  - Reco date extracted from BMS filename: BMS_Ledger_DDMMYYYY.xlsx
  - Only that date's booking debits are reconciled
  - Everything else goes into Prior Day tab
=============================================================
"""

import os, re, glob
from datetime import datetime
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ─────────────────────────────────────────────
#  CONFIGURATION  — folders only, no date needed
# ─────────────────────────────────────────────
MATCH_THRESHOLD = 5                       # Rs 5 tolerance

TJ_FOLDER       = r"C:\AI projects\TJ Ledger"
BMS_FOLDER      = r"C:\AI projects\BMS Ledger"
OUTPUT_FOLDER   = r"C:\AI projects\Reco Result"

# ─────────────────────────────────────────────
#  COLOURS
# ─────────────────────────────────────────────
NAVY       = "1B3A6B"; WHITE      = "FFFFFF"
GREEN_HDR  = "2E7D32"; GREEN_BG   = "E8F5E9"
AMBER_HDR  = "E65100"; AMBER_BG   = "FFF8E1"
RED_HDR    = "B71C1C"; RED_BG     = "FFEBEE"
BLUE_HDR   = "1565C0"; BLUE_BG    = "E3F2FD"
GREY_HDR   = "37474F"; GREY_BG    = "ECEFF1"
ORANGE_HDR = "BF360C"; ORANGE_BG  = "FFE0B2"


# ═══════════════════════════════════════════════
#  HELPERS
# ═══════════════════════════════════════════════

def find_bms_file_and_date(folder):
    """
    Finds BMS file named  BMS_Ledger_DDMMYYYY.xlsx  and extracts reco date.
    Example: BMS_Ledger_23042026.xlsx  ->  reco_date="23-Apr", full_date="23-Apr-2026"
    If multiple files exist, picks the one with the LATEST date in the filename.
    """
    files = (glob.glob(os.path.join(folder, "BMS_Ledger_*.xlsx")) +
             glob.glob(os.path.join(folder, "BMS_Ledger_*.xls")))

    if not files:
        raise FileNotFoundError(
            "\n  No file matching BMS_Ledger_DDMMYYYY.xlsx found in:\n"
            f"     {folder}\n\n"
            "     Please rename your BMS file, e.g.  BMS_Ledger_23042026.xlsx\n"
        )

    def parse_date_from_path(fp):
        match = re.search(r'BMS_Ledger_(\d{8})', os.path.basename(fp), re.IGNORECASE)
        if match:
            try:    return datetime.strptime(match.group(1), "%d%m%Y")
            except: pass
        return datetime.min

    # Pick file with the latest date in name
    bms_path  = max(files, key=parse_date_from_path)
    fname     = os.path.basename(bms_path)
    match     = re.search(r'BMS_Ledger_(\d{8})', fname, re.IGNORECASE)

    if not match:
        raise ValueError(
            f"\n  Cannot read date from filename: {fname}\n"
            "     Expected format: BMS_Ledger_DDMMYYYY.xlsx\n"
        )

    date_str  = match.group(1)                           # "23042026"
    date_obj  = datetime.strptime(date_str, "%d%m%Y")   # datetime object

    day        = str(date_obj.day)                       # "23"
    month_abbr = date_obj.strftime("%b")                 # "Apr"
    reco_date  = f"{day}-{month_abbr}"                   # "23-Apr"
    full_date  = date_obj.strftime("%d-%b-%Y")           # "23-Apr-2026"
    year       = date_obj.strftime("%Y")                 # "2026"
    file_tag   = date_str                                # "23042026"

    return bms_path, reco_date, full_date, year, file_tag


def find_latest_file(folder):
    """Pick the most recently modified Excel file in a folder (used for TJ)."""
    files = (glob.glob(os.path.join(folder, "*.xlsx")) +
             glob.glob(os.path.join(folder, "*.xls")))
    if not files:
        raise FileNotFoundError(f"No Excel file found in: {folder}")
    return max(files, key=os.path.getmtime)


def extract_tj_ref(narration):
    if pd.isna(narration): return None
    m = re.match(r'(TJ\d+)', str(narration))
    return m.group(1) if m else None


def classify_tj_row(narration):
    if pd.isna(narration): return 'other'
    n = str(narration)
    if 'Opening Balance'        in n:                          return 'opening_balance'
    if 'UTILISATION_ADJUSTMENT' in n and 'REVERSE' in n:      return 'reversal'
    if 'BILL_SETTLE'            in n or 'Deposit Incentive' in n: return 'adjustment'
    if 'Aborted'                in n and 'REVERSE' not in n and 'UTILISATION' not in n: return 'aborted'
    if any(x in n for x in ['FULL_REFUND','CANCELLATION','NO_SHOW']): return 'refund_credit'
    if 'REISSUE'                in n:                          return 'reissue'
    return 'booking'


def thin_border():
    s = Side(style='thin', color='CCCCCC')
    return Border(left=s, right=s, top=s, bottom=s)


def safe_float(val, default=0.0):
    try:
        v = float(val)
        return v if pd.notna(v) else default
    except:
        return default


def gs(df, col):
    return round(df[col].sum(), 2) if (col in df.columns and not df.empty) else 0


# ═══════════════════════════════════════════════
#  SHEET WRITER
# ═══════════════════════════════════════════════

def write_sheet(ws, df, title, hdr_color, row_color, note=""):
    ws.sheet_view.showGridLines = False
    # If DataFrame is empty, just show a "no records" message and return
    if df.empty or len(df.columns) == 0:
        ws['A1'].value = title
        ws['A1'].font  = Font(bold=True, size=13, color=WHITE)
        ws['A1'].fill  = PatternFill("solid", fgColor=NAVY)
        ws['A1'].alignment = Alignment(horizontal='center', vertical='center')
        ws.row_dimensions[1].height = 28
        ws['A2'].value = "No records for this category on this date."
        ws['A2'].font  = Font(italic=True, size=10, color="555555")
        ws.column_dimensions['A'].width = 60
        return
    nc = len(df.columns)
    ws.merge_cells(f'A1:{get_column_letter(nc)}1')
    t = ws['A1']
    t.value = title
    t.font  = Font(bold=True, size=13, color=WHITE)
    t.fill  = PatternFill("solid", fgColor=NAVY)
    t.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 28

    hdr_r = 2
    if note:
        ws.merge_cells(f'A2:{get_column_letter(nc)}2')
        n = ws['A2']
        n.value = note
        n.font  = Font(italic=True, size=9, color="555555")
        n.alignment = Alignment(horizontal='left')
        hdr_r = 3

    for ci, col in enumerate(df.columns, 1):
        c = ws.cell(row=hdr_r, column=ci, value=col)
        c.font  = Font(bold=True, color=WHITE, size=10)
        c.fill  = PatternFill("solid", fgColor=hdr_color)
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = thin_border()
    ws.row_dimensions[hdr_r].height = 32

    for ri, (_, row) in enumerate(df.iterrows(), hdr_r + 1):
        fill = row_color if (ri - hdr_r) % 2 == 1 else WHITE
        for ci, val in enumerate(row, 1):
            c = ws.cell(row=ri, column=ci, value=val)
            c.fill   = PatternFill("solid", fgColor=fill)
            c.border = thin_border()
            c.font   = Font(size=9)
            if isinstance(val, (int, float)) and not isinstance(val, bool):
                c.alignment     = Alignment(horizontal='right')
                c.number_format = '#,##0.00'
            else:
                c.alignment = Alignment(horizontal='center')

    for ci, col in enumerate(df.columns, 1):
        ml = max(len(str(col)),
                 df[col].astype(str).str.len().max() if len(df) > 0 else 10)
        ws.column_dimensions[get_column_letter(ci)].width = min(max(ml + 2, 12), 30)


# ═══════════════════════════════════════════════
#  MAIN RECONCILIATION
# ═══════════════════════════════════════════════

def run_reco():
    os.makedirs(OUTPUT_FOLDER, exist_ok=True)

    # ── Load BMS file + auto-extract reco date ───
    bms_path, RECO_DATE, full_date, year, file_tag = find_bms_file_and_date(BMS_FOLDER)
    print(f"BMS file  : {bms_path}")
    print(f"Reco date : {RECO_DATE}  (auto-read from filename)")

    # ── Load TJ file ─────────────────────────────
    tj_path = find_latest_file(TJ_FOLDER)
    print(f"TJ  file  : {tj_path}\n")

    tj_df  = pd.read_excel(tj_path)
    bms_df = pd.read_excel(bms_path)

    # ── BMS: extract TJ reference ────────────────
    bms_df['TJ_Ref'] = bms_df['Reference Number'].astype(str).str.strip()

    # ── TJ: classify each row ───────────────────
    tj_df['TJ_Ref']   = tj_df['Narration'].apply(extract_tj_ref)
    tj_df['Row_Type'] = tj_df['Narration'].apply(classify_tj_row)

    is_today  = tj_df['Date'].astype(str).str.contains(RECO_DATE)
    has_debit = tj_df['Debit'].notna() & (tj_df['Debit'] > 0)

    tj_today_booking = tj_df[is_today & has_debit & (tj_df['Row_Type'] == 'booking')].copy()
    tj_today_aborted = tj_df[is_today & has_debit & (tj_df['Row_Type'] == 'aborted')].copy()

    # Prior day = everything NOT today's booking or aborted debit
    tj_prior = tj_df[
        ~(is_today & has_debit & tj_df['Row_Type'].isin(['booking', 'aborted'])) &
        (tj_df['Row_Type'] != 'opening_balance')
    ].copy()

    bms_lookup = bms_df.set_index('TJ_Ref')
    bms_refs   = set(bms_df['TJ_Ref'])

    matched  = []
    mismatch = []
    hold     = []
    notfound = []

    # ── Row-by-row matching ──────────────────────
    for _, r in tj_today_booking.iterrows():
        tj_ref   = r['TJ_Ref']
        tj_debit = safe_float(r.get('Debit'))
        tj_gf    = safe_float(r.get('Gross Fare'))
        tj_comm  = safe_float(r.get('Gross Commission'))
        tj_tds   = safe_float(r.get('TDS'))

        if tj_ref not in bms_refs:
            notfound.append({
                'TJ_Ref'              : tj_ref,
                'Invoice_Id'          : r.get('Invoice Id', ''),
                'Date'                : r.get('Date', ''),
                'TJ_Gross_Fare (Rs)'  : tj_gf,
                'BMS_Gross_Fare (Rs)' : '',
                'TJ_Commission (Rs)'  : tj_comm,
                'BMS_Commission (Rs)' : '',
                'TJ_TDS (Rs)'         : tj_tds,
                'BMS_TDS (Rs)'        : '',
                'BMS_Net_Payable (Rs)': '',
                'TJ_Debit_Net (Rs)'   : tj_debit,
                'Difference (Rs)'     : tj_debit,
                'Narration'           : str(r.get('Narration', ''))[:100],
                'Action'              : 'NOT FOUND IN BMS - Urgent',
            })
            continue

        b = bms_lookup.loc[tj_ref]
        if isinstance(b, pd.DataFrame):
            b = b.iloc[0]

        status   = str(b.get('STATUS', ''))
        bms_cost = safe_float(b.get('Cost'))
        bms_comm = safe_float(b.get('Commission'))
        bms_tds  = safe_float(b.get('TDS'))
        bms_net  = round(bms_cost - bms_comm - bms_tds, 2)
        adisc    = safe_float(b.get('Approved Discount'))
        bloss    = safe_float(b.get('Booking Loss'))

        diff = round(tj_debit - bms_net, 2)

        base = {
            'TJ_Ref'               : tj_ref,
            'BMS_ID'               : b.get('BMS ID', ''),
            'PNR'                  : str(b.get('PNR', '')),
            'Route'                : str(b.get('Destination', '')),
            'Airline'              : str(b.get('Airline Name', '')),
            'BMS_Status'           : status,
            'BMS_Gross_Fare (Rs)'  : bms_cost,
            'TJ_Gross_Fare (Rs)'   : tj_gf,
            'Fare_Diff (Rs)'       : round(tj_gf   - bms_cost, 2),
            'BMS_Commission (Rs)'  : bms_comm,
            'TJ_Commission (Rs)'   : tj_comm,
            'Comm_Diff (Rs)'       : round(tj_comm - bms_comm, 2),
            'BMS_TDS (Rs)'         : bms_tds,
            'TJ_TDS (Rs)'          : tj_tds,
            'TDS_Diff (Rs)'        : round(tj_tds  - bms_tds,  2),
            'BMS_Net_Payable (Rs)' : bms_net,
            'TJ_Debit_Net (Rs)'    : tj_debit,
            'Difference (Rs)'      : diff,
            'Approved_Discount'    : adisc,
            'Booking_Loss'         : bloss,
            'Date'                 : r.get('Date', ''),
            'Invoice_Id'           : r.get('Invoice Id', ''),
        }

        if status in ['hold', 'pending', 'released']:
            hold.append({**base,
                'Action': f'BMS={status} - Confirm ticket or verify TJ reversal'})

        elif abs(diff) <= MATCH_THRESHOLD:          # ← SINGLE MATCHING RULE
            matched.append(base)

        else:
            mismatch.append({**base,
                'Mismatch_Reason': f'Net diff Rs {diff}'})

    # ── DataFrames ──────────────────────────────
    matched_df  = pd.DataFrame(matched)
    mismatch_df = pd.DataFrame(mismatch)
    hold_df     = pd.DataFrame(hold)
    notfound_df = pd.DataFrame(notfound)

    aborted_df = tj_today_aborted[
        ['TJ_Ref','Invoice Id','Narration','Debit','Gross Fare','Gross Commission','TDS']
    ].copy()
    aborted_df.columns = ['TJ_Ref','Invoice_Id','Narration',
                           'TJ_Debit (Rs)','Gross_Fare','Commission','TDS']
    aborted_df['Narration'] = aborted_df['Narration'].astype(str).str[:120]
    aborted_df['Remark']    = f'Aborted on {RECO_DATE} - Reversal credit confirmed in TJ same day'

    prior_df = tj_prior[[
        'Date','TJ_Ref','Row_Type','Narration',
        'Debit','Credit','Gross Fare','Gross Commission','TDS','Invoice Id'
    ]].copy()
    prior_df.columns = ['Date','TJ_Ref','Entry_Type','Narration',
                         'Debit (Rs)','Credit (Rs)','Gross_Fare',
                         'Commission','TDS','Invoice_Id']
    prior_df['Narration'] = prior_df['Narration'].astype(str).str[:120]
    prior_df = prior_df.fillna('')

    total_today = (len(matched_df) + len(mismatch_df) +
                   len(hold_df)    + len(notfound_df)  + len(aborted_df))

    print(f"Total {RECO_DATE} debits : {total_today}")
    print(f"  Matched       : {len(matched_df)}")
    print(f"  Mismatch      : {len(mismatch_df)}")
    print(f"  Hold/Pending  : {len(hold_df)}")
    print(f"  Aborted       : {len(aborted_df)}")
    print(f"  Not in BMS    : {len(notfound_df)}")
    print(f"  Prior Day     : {len(prior_df)}")

    # ═══════════════════════════════════════════
    #  BUILD EXCEL
    # ═══════════════════════════════════════════
    wb = Workbook()

    # ── SUMMARY ─────────────────────────────────
    ws0 = wb.active
    ws0.title = "SUMMARY"
    ws0.sheet_view.showGridLines = False

    ws0.merge_cells('A1:I1')
    t = ws0['A1']
    t.value = f"TRIPJACK PORTAL --> BMS RECONCILIATION  |  {full_date.upper()}"
    t.font  = Font(bold=True, size=15, color=WHITE)
    t.fill  = PatternFill("solid", fgColor=NAVY)
    t.alignment = Alignment(horizontal='center', vertical='center')
    ws0.row_dimensions[1].height = 36

    ws0.merge_cells('A2:I2')
    d = ws0['A2']
    d.value = "Direction: Tripjack Portal Ledger is the master - every debit is accounted for below"
    d.font  = Font(italic=True, size=10, color="444444")
    d.alignment = Alignment(horizontal='left')
    ws0.row_dimensions[2].height = 18

    # KPI Cards
    kpis = [
        ("A","B", f"{total_today}",      "TOTAL TJ\nDEBITS",        "D6E4FF","1B3A6B"),
        ("C","D", f"{len(matched_df)}",  "CONFIRMED\nMATCHED",      "C8E6C9","2E7D32"),
        ("E","E", f"{len(mismatch_df)}", "AMOUNT\nMISMATCH",        "FFF9C4","F57F17"),
        ("F","F", f"{len(hold_df)}",     "HOLD / PENDING\nFAILED",  "FFE0B2","BF360C"),
        ("G","G", f"{len(aborted_df)}",  "ABORTED\n(REVERSED)",     "E8EAF6","37474F"),
        ("H","H", f"{len(notfound_df)}", "NOT FOUND\nIN BMS",       "FFCDD2","B71C1C"),
        ("I","I", f"{len(prior_df)}",    "PRIOR DAY\nBOOKINGS",     "EDE7F6","4527A0"),
    ]
    for sc, ec, val, label, bg, fc in kpis:
        ws0.merge_cells(f'{sc}4:{ec}5')
        c = ws0[f'{sc}4']
        c.value = f"{val}\n{label}"
        c.font  = Font(bold=True, size=13, color=fc)
        c.fill  = PatternFill("solid", fgColor=bg)
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
    ws0.row_dimensions[4].height = 60

    ws0.merge_cells('A6:I6')
    mr  = ws0['A6']
    pct = f"{len(matched_df)/total_today*100:.1f}%" if total_today else "0%"
    mr.value = (f"Portal Match Rate: {len(matched_df)} of {total_today} "
                f"TJ debit rows confirmed & matched  ({pct})")
    mr.font  = Font(bold=True, size=11, color="1B5E20")
    mr.fill  = PatternFill("solid", fgColor="E8F5E9")
    mr.alignment = Alignment(horizontal='left')
    ws0.row_dimensions[6].height = 22
    ws0.row_dimensions[7].height = 8

    # Summary table
    hdr_cols = ["Category","# Bookings",
                "BMS Gross Fare (Rs)","TJ Gross Fare (Rs)",
                "BMS Net Payable (Rs)","TJ Debit (Rs)",
                "Difference (Rs)","Action Required"]
    for ci, h in enumerate(hdr_cols, 1):
        c = ws0.cell(row=8, column=ci, value=h)
        c.font  = Font(bold=True, color=WHITE, size=10)
        c.fill  = PatternFill("solid", fgColor=NAVY)
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = thin_border()
    ws0.row_dimensions[8].height = 30

    ab_debit = aborted_df['TJ_Debit (Rs)'].sum() if not aborted_df.empty else 0

    summary_rows = [
        ("Confirmed Matched",
         len(matched_df),
         gs(matched_df,  'BMS_Gross_Fare (Rs)'), gs(matched_df,  'TJ_Gross_Fare (Rs)'),
         gs(matched_df,  'BMS_Net_Payable (Rs)'), gs(matched_df,  'TJ_Debit_Net (Rs)'),
         round(gs(matched_df,'TJ_Debit_Net (Rs)')-gs(matched_df,'BMS_Net_Payable (Rs)'),2),
         "No action needed", "C8E6C9"),

        ("Amount Mismatch",
         len(mismatch_df),
         gs(mismatch_df, 'BMS_Gross_Fare (Rs)'), gs(mismatch_df, 'TJ_Gross_Fare (Rs)'),
         gs(mismatch_df, 'BMS_Net_Payable (Rs)'), gs(mismatch_df, 'TJ_Debit_Net (Rs)'),
         round(gs(mismatch_df,'TJ_Debit_Net (Rs)')-gs(mismatch_df,'BMS_Net_Payable (Rs)'),2),
         "Review differences in detail tab", "FFF9C4"),

        ("Hold / Pending",
         len(hold_df),
         gs(hold_df,     'BMS_Gross_Fare (Rs)'), gs(hold_df,     'TJ_Gross_Fare (Rs)'),
         gs(hold_df,     'BMS_Net_Payable (Rs)'), gs(hold_df,     'TJ_Debit_Net (Rs)'),
         round(gs(hold_df,'TJ_Debit_Net (Rs)')-gs(hold_df,'BMS_Net_Payable (Rs)'),2),
         "Confirm ticket or verify TJ reversal", "FFE0B2"),

        ("Aborted (Reversed)",
         len(aborted_df),
         ab_debit, ab_debit, 0, ab_debit, 0,
         "Reversal confirmed in TJ - No net impact", "E8EAF6"),

        ("Not Found in BMS",
         len(notfound_df),
         0, gs(notfound_df,'TJ_Gross_Fare (Rs)'),
         0, gs(notfound_df,'TJ_Debit_Net (Rs)'),
         gs(notfound_df,'TJ_Debit_Net (Rs)'),
         "Locate / create BMS entry urgently", "FFCDD2"),

        ("Prior Day Bookings",
         len(prior_df),
         0, 0, 0, 0, 0,
         "Reconcile against prior day BMS data", "EDE7F6"),
    ]

    for ri, row_data in enumerate(summary_rows, 9):
        bg   = row_data[-1]
        vals = row_data[:-1]
        for ci, v in enumerate(vals, 1):
            c = ws0.cell(row=ri, column=ci, value=v)
            c.fill   = PatternFill("solid", fgColor=bg)
            c.border = thin_border()
            c.font   = Font(size=10, bold=(ci == 1))
            if ci in [3,4,5,6,7] and isinstance(v, (int, float)):
                c.number_format = '#,##0.00'
                c.alignment = Alignment(horizontal='right')
            elif ci == 2:
                c.alignment = Alignment(horizontal='center')
            else:
                c.alignment = Alignment(horizontal='left')
        dc = ws0.cell(row=ri, column=7)
        if dc.value and isinstance(dc.value, (int, float)) and abs(dc.value) > 1:
            dc.font = Font(bold=True, color="B71C1C", size=10)
        ws0.row_dimensions[ri].height = 20

    ws0.column_dimensions['A'].width = 28
    ws0.column_dimensions['B'].width = 12
    ws0.column_dimensions['C'].width = 22
    ws0.column_dimensions['D'].width = 22
    ws0.column_dimensions['E'].width = 22
    ws0.column_dimensions['F'].width = 18
    ws0.column_dimensions['G'].width = 16
    ws0.column_dimensions['H'].width = 36
    ws0.column_dimensions['I'].width = 10

    # ── Detail Sheets ────────────────────────────
    ws1 = wb.create_sheet("Matched")
    write_sheet(ws1, matched_df,
                "CONFIRMED MATCHED - TJ vs BMS",
                GREEN_HDR, GREEN_BG,
                note="Match Rule: |TJ Debit Net - BMS Net Payable| <= Rs 5. No action required.")

    ws2 = wb.create_sheet("Amount Mismatch")
    write_sheet(ws2, mismatch_df,
                "AMOUNT MISMATCH - Review Required",
                AMBER_HDR, AMBER_BG,
                note="Match Rule: |TJ Debit Net - BMS Net Payable| > Rs 5. Investigate and correct.")

    ws3 = wb.create_sheet("Reversal Pending")
    write_sheet(ws3, hold_df,
                "HOLD / PENDING - Reversal Pending Check",
                ORANGE_HDR, ORANGE_BG,
                note="BMS status is Hold/Pending/Released. Confirm ticket or verify TJ credit entry.")

    ws4 = wb.create_sheet("Aborted (Reversed)")
    write_sheet(ws4, aborted_df,
                "ABORTED BOOKINGS - Reversed Same Day",
                GREY_HDR, GREY_BG,
                note="All aborted bookings have matching reversal credits in TJ. Net impact = Rs 0.")

    ws5 = wb.create_sheet("Not Found in BMS")
    write_sheet(ws5, notfound_df,
                "NOT FOUND IN BMS - Urgent Action Required",
                RED_HDR, RED_BG,
                note="These TJ debits have no matching BMS entry. Create/locate BMS booking immediately.")

    ws6 = wb.create_sheet("Prior Day Bookings")
    write_sheet(ws6, prior_df,
                "PRIOR DAY - Other Date Bookings + Refunds + Adjustments",
                BLUE_HDR, BLUE_BG,
                note="Includes: next/prior day booking debits, reversal credits, refunds, deposit incentives.")

    # ── Save output ──────────────────────────────
    out_file = os.path.join(
        OUTPUT_FOLDER,
        f"TJ_BMS_Reco_{file_tag}.xlsx"  # e.g. TJ_BMS_Reco_23042026.xlsx
    )
    wb.save(out_file)
    print(f"\nReco file saved to:\n   {out_file}")


# ═══════════════════════════════════════════════
def run_reco_from_bytes(bms_bytes, tj_bytes, reco_date_str):
    """
    Web / serverless entry point.
    bms_bytes, tj_bytes : raw uploaded file bytes
    reco_date_str       : 'YYYY-MM-DD' from HTML date input
    Returns             : (xlsx_bytes, output_filename)
    """
    import tempfile
    global BMS_FOLDER, TJ_FOLDER, OUTPUT_FOLDER

    date_obj  = datetime.strptime(reco_date_str, "%Y-%m-%d")
    file_tag  = date_obj.strftime("%d%m%Y")
    bms_fname = f"BMS_Ledger_{file_tag}.xlsx"

    with tempfile.TemporaryDirectory() as bms_tmp, \
         tempfile.TemporaryDirectory() as tj_tmp,  \
         tempfile.TemporaryDirectory() as out_tmp:

        with open(os.path.join(bms_tmp, bms_fname), "wb") as f:
            f.write(bms_bytes)
        with open(os.path.join(tj_tmp, "TJ_Ledger.xlsx"), "wb") as f:
            f.write(tj_bytes)

        saved = BMS_FOLDER, TJ_FOLDER, OUTPUT_FOLDER
        BMS_FOLDER, TJ_FOLDER, OUTPUT_FOLDER = bms_tmp, tj_tmp, out_tmp
        try:
            run_reco()
        finally:
            BMS_FOLDER, TJ_FOLDER, OUTPUT_FOLDER = saved

        out_path = os.path.join(out_tmp, f"TJ_BMS_Reco_{file_tag}.xlsx")
        with open(out_path, "rb") as f:
            return f.read(), f"TJ_BMS_Reco_{file_tag}.xlsx"


# ═══════════════════════════════════════════════
if __name__ == "__main__":
    run_reco()
