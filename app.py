"""
Vanvest Trading Statement Portal
---------------------------------
Upload a PDF statement + existing Excel file → get a merged, updated Excel.
Run:  python app.py
Open: http://localhost:5050
"""

import os, re, uuid, datetime
from collections import OrderedDict, defaultdict
from pathlib import Path

from flask import Flask, request, jsonify, send_file, render_template, session
import pdfplumber
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── App setup ──────────────────────────────────────────────────────────────────
app = Flask(__name__)
app.secret_key = "vanvest-portal-2026"

BASE_DIR   = Path(__file__).parent
UPLOAD_DIR = BASE_DIR / "uploads"
OUTPUT_DIR = BASE_DIR / "outputs"
UPLOAD_DIR.mkdir(exist_ok=True)
OUTPUT_DIR.mkdir(exist_ok=True)

# ── PDF Parsing ────────────────────────────────────────────────────────────────
KNOWN_TYPES = ['buy limit', 'sell limit', 'buy stop', 'sell stop', 'balance', 'buy', 'sell']
DATETIME_RE = re.compile(r'\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}:\d{2}')
POS_ID_RE   = re.compile(r'^\d{6,12}\s+')

def normalize_text(text):
    """Fix pdfplumber quirks: add missing space between volume and close date."""
    # e.g. "0.012026-06-04" → "0.01 2026-06-04"
    text = re.sub(r'(\d+\.\d+)(\d{4}-\d{2}-\d{2})', r'\1 \2', text)
    return text

def normalize_thousands(text):
    """'46 000.00' → '46000.00' (space-as-thousand-separator)."""
    for _ in range(3):
        text = re.sub(r'(-?[1-9]\d{0,2})\s(\d{3}(?:\.\d+)?(?!\d))', r'\1\2', text)
    return text

def extract_numbers(text):
    text = normalize_thousands(text)
    return [float(n) for n in re.findall(r'-?\d+(?:\.\d+)?', text)]

def parse_transaction_line(line):
    line = line.strip()
    m = re.match(r'^(\d{6,12})\s+(.+)$', line)
    if not m:
        return None

    pos_id = int(m.group(1))
    rest   = normalize_text(m.group(2).strip())

    # Detect type
    tx_type = None
    for t in KNOWN_TYPES:
        if rest.lower().startswith(t):
            tx_type = t
            rest = rest[len(t):].strip()
            break
    if not tx_type:
        return None

    # Extract open datetime
    dt_m = DATETIME_RE.match(rest)
    if not dt_m:
        return None
    open_time = dt_m.group(0).strip()
    rest = rest[dt_m.end():].strip()

    # Balance entry
    if tx_type == 'balance':
        parts  = rest.split(None, 1)
        symbol = parts[0] if parts else ''
        amount = extract_numbers(parts[1])[0] if len(parts) > 1 and extract_numbers(parts[1]) else 0
        return dict(pos_id=pos_id, type='balance', open_time=open_time,
                    symbol=symbol, open_price=amount, open_vol=None,
                    close_time=None, close_price=None, sl=None, tp=None,
                    commission=0, taxes=0, swap=0, profit=amount, cancelled=False)

    # Extract symbol
    sym_m = re.match(r'([A-Z][A-Z0-9\-]+)\s*(.*)$', rest, re.DOTALL)
    if not sym_m:
        return None
    symbol = sym_m.group(1)
    rest   = normalize_text(sym_m.group(2).strip())

    # Cancelled?
    if 'cancelled' in rest.lower():
        return dict(pos_id=pos_id, type=tx_type, open_time=open_time,
                    symbol=symbol, cancelled=True)

    # Find close datetime
    close_dt_m = DATETIME_RE.search(rest)
    if close_dt_m:
        before_close = rest[:close_dt_m.start()]
        close_time   = close_dt_m.group(0).strip()
        after_close  = rest[close_dt_m.end():]

        open_nums  = extract_numbers(before_close)
        close_nums = extract_numbers(after_close)

        open_price  = open_nums[0]  if len(open_nums) > 0 else None
        open_vol    = open_nums[1]  if len(open_nums) > 1 else None
        close_price = close_nums[0] if len(close_nums) > 0 else None
        sl          = close_nums[2] if len(close_nums) > 2 else None
        tp          = close_nums[3] if len(close_nums) > 3 else None
        commission  = close_nums[4] if len(close_nums) > 4 else 0
        taxes       = close_nums[5] if len(close_nums) > 5 else 0
        swap        = close_nums[6] if len(close_nums) > 6 else 0
        profit      = close_nums[7] if len(close_nums) > 7 else 0
    else:
        nums       = extract_numbers(rest)
        open_price = nums[0] if nums else None
        open_vol   = nums[1] if len(nums) > 1 else None
        close_time = close_price = sl = tp = None
        commission = taxes = swap = profit = 0

    return dict(pos_id=pos_id, type=tx_type, open_time=open_time, symbol=symbol,
                open_price=open_price, open_vol=open_vol,
                close_time=close_time, close_price=close_price,
                sl=sl, tp=tp,
                commission=commission or 0, taxes=taxes or 0,
                swap=swap or 0, profit=profit or 0, cancelled=False)

def parse_pdf(pdf_path):
    raw_text = ""
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            t = page.extract_text()
            if t:
                raw_text += t + "\n"

    # Only parse "Closed Transactions" section — stop at "Open Trades:"
    if 'Closed Transactions:' in raw_text:
        raw_text = raw_text.split('Closed Transactions:')[1]
    if 'Open Trades:' in raw_text:
        raw_text = raw_text.split('Open Trades:')[0]

    # Merge continuation lines
    merged = []
    current = ""
    for line in raw_text.splitlines():
        line = line.strip()
        if not line:
            continue
        if POS_ID_RE.match(line):
            if current:
                merged.append(current)
            current = line
        elif current:
            current += " " + line
    if current:
        merged.append(current)

    transactions = []
    seen_ids = set()  # deduplicate within same PDF
    for line in merged:
        tx = parse_transaction_line(line)
        if tx and tx['pos_id'] not in seen_ids:
            seen_ids.add(tx['pos_id'])
            transactions.append(tx)

    return transactions

# ── Excel helpers ──────────────────────────────────────────────────────────────
def get_existing_ids(ws):
    ids = set()
    for r in range(2, ws.max_row + 1):
        v = ws.cell(r, 1).value
        if v is not None:
            ids.add(str(v))
    return ids

def read_all_rows(ws):
    rows = []
    for r in range(2, ws.max_row + 1):
        row = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        if any(v is not None for v in row):
            rows.append(row)
    return rows

def tx_to_row(tx):
    return [
        tx['pos_id'], tx['type'], None,
        tx['open_time'], tx.get('symbol'),
        tx.get('open_price'), tx.get('open_vol'),
        tx.get('close_time'), tx.get('close_price'),
        tx.get('sl'), tx.get('tp'),
        tx.get('commission', 0), tx.get('taxes', 0),
        tx.get('swap', 0), tx.get('profit', 0),
        None
    ]

def sort_key(row):
    val = row[3]
    if val and isinstance(val, str):
        try:
            return datetime.datetime.strptime(str(val)[:19], "%Y-%m-%d %H:%M:%S")
        except: pass
    return datetime.datetime.min

def get_ym(open_time):
    if not open_time: return ''
    try:
        dt = datetime.datetime.strptime(str(open_time)[:10], "%Y-%m-%d")
        return dt.strftime("%Y-%b")
    except: return ''

# ── Styles ─────────────────────────────────────────────────────────────────────
PALETTE = dict(
    NAVY='1F3864', DKB='2F4F8F', LTB='D6E4F0', MDB='BDD7EE',
    GRN='375623',  LGN='E2EFDA', RED='C00000',
    GRY='F2F2F2',  WHT='FFFFFF', GLD='FFC000', DKG='595959'
)

def F(h): return PatternFill('solid', start_color=h)

def mkbdr(color='CCCCCC'):
    s = Side(style='thin', color=color)
    return Border(left=s, right=s, top=s, bottom=s)

def S(cell, val, bold=False, sz=10, fg='000000', bg='FFFFFF',
      nf=None, al=None, bd=None, it=False):
    if al is None:
        al = Alignment(horizontal='center', vertical='center', wrap_text=True)
    cell.value     = val
    cell.font      = Font(name='Arial', bold=bold, size=sz, color=fg, italic=it)
    cell.fill      = F(bg)
    cell.alignment = al
    if bd: cell.border = bd
    if nf: cell.number_format = nf

# ── Write sheets ───────────────────────────────────────────────────────────────
def write_transactions_sheet(ws, all_rows):
    P  = PALETTE
    B  = mkbdr()
    AC = Alignment(horizontal='center', vertical='center', wrap_text=True)
    C  = Alignment(horizontal='center', vertical='center')
    R  = Alignment(horizontal='right',  vertical='center')
    bal_fill  = F(P['LGN'])
    even_fill = F(P['GRY'])
    odd_fill  = F(P['WHT'])

    headers = ['Position ID','Type','Year-Month','Open Time','Symbol','Open Price',
               'Volume (lots)','Close Time','Close Price','S/L','T/P',
               'Commission','Taxes','Swap','Profit (INR)','Running Balance']
    for c, h in enumerate(headers, 1):
        cell = ws.cell(1, c)
        S(cell, h, bold=True, sz=10, fg=P['WHT'], bg=P['DKB'], al=AC, bd=B)
    ws.row_dimensions[1].height = 22
    ws.freeze_panes = 'A2'

    bottom = len(all_rows) + 1

    for i, row in enumerate(all_rows):
        r      = i + 2
        is_bal = str(row[1] or '').lower() == 'balance'
        rf     = bal_fill if is_bal else (even_fill if r % 2 == 0 else odd_fill)
        ym     = get_ym(row[3])
        vals   = [row[0], row[1], ym] + row[3:15]

        for ci, val in enumerate(vals):
            cell = ws.cell(r, ci + 1)
            cell.value     = val
            cell.font      = Font(name='Arial', size=9)
            cell.fill      = rf
            cell.border    = B
            cell.alignment = C
            if ci in (11, 13, 14):
                cell.number_format = '#,##0.00'
                if ci == 14 and isinstance(val, (int, float)):
                    cell.font = Font(name='Arial', size=9,
                        color=P['GRN'] if val > 0 else (P['RED'] if val < 0 else '000000'))
            elif ci in (5, 8) and isinstance(val, (int, float)):
                cell.number_format = '#,##0.0000' if val < 100 else '#,##0.00'

        p = ws.cell(r, 16)
        p.value         = f"=O{r}+L{r}" if r == bottom else f"=O{r}+L{r}+P{r+1}"
        p.font          = Font(name='Arial', size=9)
        p.fill          = rf; p.border = B; p.alignment = C
        p.number_format = '#,##0.00'

    for i, w in enumerate([14,12,12,20,14,14,10,20,14,14,14,12,8,8,14,16], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

def compute_monthly(all_rows):
    months_seen = set()
    for row in all_rows:
        ym = get_ym(row[3])
        if ym: months_seen.add(ym)

    def msort(m):
        try: return datetime.datetime.strptime(m, "%Y-%b")
        except: return datetime.datetime.min

    month_order = sorted(months_seen, key=msort)
    monthly = OrderedDict()
    for m in month_order:
        monthly[m] = dict(deposit=0, withdrawal=0, total_trades=0, buy=0,
                          sell=0, profitable=0, loss=0, fees=0,
                          gross_pl=0, net_pl=0, total_profit=0, total_loss=0)

    for row in all_rows:
        typ    = str(row[1] or '').lower()
        ym     = get_ym(row[3])
        if ym not in monthly: continue
        comm   = float(row[11] or 0)
        swap   = float(row[13] or 0)
        profit = float(row[14] or 0)
        d      = monthly[ym]
        if typ == 'balance':
            if profit >= 0: d['deposit']    += profit
            else:           d['withdrawal'] += abs(profit)
        else:
            d['total_trades'] += 1
            if typ == 'buy':  d['buy']  += 1
            if typ == 'sell': d['sell'] += 1
            if profit > 0:
                d['profitable'] += 1; d['total_profit'] += profit
            elif profit < 0:
                d['loss'] += 1;       d['total_loss']   += profit
            d['fees']     += comm + swap
            d['gross_pl'] += profit
            d['net_pl']   += profit + comm + swap

    running = 0
    for m in month_order:
        d = monthly[m]
        d['carry_fwd']   = running
        running          = running + d['deposit'] - d['withdrawal'] + d['net_pl']
        d['end_balance'] = running

    return month_order, monthly

def write_summary_sheet(ws, month_order, monthly):
    P  = PALETTE
    B  = mkbdr('B0B0B0')
    AC = Alignment(horizontal='center', vertical='center', wrap_text=True)
    AL = Alignment(horizontal='left',   vertical='center')
    AR = Alignment(horizontal='right',  vertical='center')

    start_m = month_order[0] if month_order else ''
    end_m   = month_order[-1] if month_order else ''

    ws.merge_cells('A1:P2')
    S(ws['A1'], 'Vanvest Ltd (Vanuatu) — Monthly Trading Summary',
      bold=True, sz=15, fg=P['WHT'], bg=P['NAVY'], al=AC, bd=B)
    ws.row_dimensions[1].height = 30; ws.row_dimensions[2].height = 5

    ws.merge_cells('A3:P3')
    S(ws['A3'], f'Account: 405885011 | Name: Saransh - Zero | Currency: INR | Period: {start_m} – {end_m}',
      it=True, sz=10, fg=P['DKG'], bg=P['LTB'], al=AC, bd=B)
    ws.row_dimensions[3].height = 18; ws.row_dimensions[4].height = 8

    hdrs = [('Month',12),('Carry Fwd\nBalance',14),('Deposit',13),('Withdrawal',12),
            ('Total\nTrades',10),('Buy\nPositions',10),('Sell\nPositions',10),
            ('Profitable\nTrades',12),('Loss\nTrades',10),('Total Fees\n(Comm+Swap)',15),
            ('Gross P/L\n(INR)',14),('Total Profit\nAmount (INR)',16),
            ('Total Loss\nAmount (INR)',16),('Net P/L\n(INR)',14),
            ('End Balance\n(INR)',14),('Win Rate\n(%)',10)]
    ws.row_dimensions[5].height = 38
    for col, (h, w) in enumerate(hdrs, 1):
        S(ws.cell(5, col), h, bold=True, sz=10, fg=P['WHT'], bg=P['DKB'], al=AC, bd=B)
        ws.column_dimensions[get_column_letter(col)].width = w

    def plc(v): return (P['GRN'],P['LGN']) if v>0 else ((P['RED'],'FFEBEE') if v<0 else ('000000',P['WHT']))

    grand = {k: 0 for k in ['deposit','withdrawal','total_trades','buy','sell',
                             'profitable','loss','fees','gross_pl','net_pl',
                             'total_profit','total_loss']}

    for ri, m in enumerate(month_order, start=6):
        d  = monthly[m]; bg = P['GRY'] if ri % 2 == 0 else P['WHT']
        ws.row_dimensions[ri].height = 20
        S(ws.cell(ri,1),  m, bold=True, sz=10, fg=P['DKB'], bg=bg, al=AC, bd=B)
        S(ws.cell(ri,2),  round(d['carry_fwd'],2), sz=10, fg=P['DKB'] if d['carry_fwd'] else '000000', bg=bg, nf='#,##0.00', al=AR, bd=B)
        S(ws.cell(ri,3),  round(d['deposit'],2) if d['deposit'] else '', sz=10, fg=P['GRN'] if d['deposit'] else P['DKG'], bg=bg, nf='#,##0.00', al=AR, bd=B)
        S(ws.cell(ri,4),  round(d['withdrawal'],2) if d['withdrawal'] else '', sz=10, fg=P['RED'] if d['withdrawal'] else P['DKG'], bg=bg, nf='#,##0.00', al=AR, bd=B)
        S(ws.cell(ri,5),  d['total_trades'], sz=10, bg=bg, al=AC, bd=B)
        S(ws.cell(ri,6),  d['buy'],          sz=10, bg=bg, al=AC, bd=B)
        S(ws.cell(ri,7),  d['sell'],         sz=10, bg=bg, al=AC, bd=B)
        S(ws.cell(ri,8),  d['profitable'], sz=10, fg=P['GRN'] if d['profitable'] else P['DKG'], bg=bg, al=AC, bd=B)
        S(ws.cell(ri,9),  d['loss'],       sz=10, fg=P['RED'] if d['loss'] else P['DKG'], bg=bg, al=AC, bd=B)
        S(ws.cell(ri,10), round(d['fees'],2), sz=10, fg=P['RED'], bg=bg, nf='#,##0.00', al=AR, bd=B)
        gf,gb = plc(d['gross_pl']); S(ws.cell(ri,11), round(d['gross_pl'],2), sz=10, fg=gf, bg=gb, nf='#,##0.00', al=AR, bd=B)
        tp_v = round(d['total_profit'],2)
        S(ws.cell(ri,12), tp_v if tp_v else '', sz=10, fg=P['GRN'] if tp_v else P['DKG'], bg=P['LGN'] if tp_v else bg, nf='#,##0.00', al=AR, bd=B)
        tl_v = round(d['total_loss'],2)
        S(ws.cell(ri,13), tl_v if tl_v else '', sz=10, fg=P['RED'] if tl_v else P['DKG'], bg='FFEBEE' if tl_v else bg, nf='#,##0.00', al=AR, bd=B)
        nfc,nb = plc(d['net_pl']); S(ws.cell(ri,14), round(d['net_pl'],2), sz=10, fg=nfc, bg=nb, nf='#,##0.00', al=AR, bd=B)
        S(ws.cell(ri,15), round(d['end_balance'],2), bold=True, sz=10, fg=P['DKB'], bg=P['MDB'], nf='#,##0.00', al=AR, bd=B)
        wr = round(d['profitable']/d['total_trades']*100,1) if d['total_trades'] else ''
        wrf = P['GRN'] if isinstance(wr,float) and wr>=60 else (P['RED'] if isinstance(wr,float) and wr<40 else P['DKG'])
        S(ws.cell(ri,16), f"{wr}%" if wr!='' else '', sz=10, fg=wrf, bg=bg, al=AC, bd=B, bold=isinstance(wr,float) and wr>=60)
        for k in grand: grand[k] += d.get(k, 0)

    final_balance = monthly[month_order[-1]]['end_balance'] if month_order else 0
    ov_wr  = round(grand['profitable']/grand['total_trades']*100,1) if grand['total_trades'] else 0
    best_m = max(month_order, key=lambda m: monthly[m]['net_pl']) if month_order else ''
    worst_m= min(month_order, key=lambda m: monthly[m]['net_pl']) if month_order else ''
    tr = len(month_order) + 6
    ws.row_dimensions[tr].height = 22

    for col, val, fg in [
        (1,'TOTAL',P['WHT']),(2,'',P['WHT']),(3,round(grand['deposit'],2),P['WHT']),
        (4,round(grand['withdrawal'],2) if grand['withdrawal'] else '',P['WHT']),
        (5,grand['total_trades'],P['WHT']),(6,grand['buy'],P['WHT']),(7,grand['sell'],P['WHT']),
        (8,grand['profitable'],P['WHT']),(9,grand['loss'],P['WHT']),
        (10,round(grand['fees'],2),P['GLD']),(11,round(grand['gross_pl'],2),P['GLD'] if grand['gross_pl']>=0 else 'FF6B6B'),
        (12,round(grand['total_profit'],2),P['GLD']),(13,round(grand['total_loss'],2),'FF6B6B'),
        (14,round(grand['net_pl'],2),P['GLD'] if grand['net_pl']>=0 else 'FF6B6B'),
        (15,round(final_balance,2),P['GLD']),(16,f"{ov_wr}%",P['GLD'])]:
        nf = '#,##0.00' if isinstance(val, float) else None
        al = AR if isinstance(val, (int, float)) else AC
        S(ws.cell(tr,col), val, bold=True, sz=11, fg=fg, bg=P['NAVY'], nf=nf, al=al, bd=B)

    # KPI section
    kr = tr + 2; ws.row_dimensions[kr].height = 20
    ws.merge_cells(f'A{kr}:P{kr}')
    S(ws[f'A{kr}'], 'KEY PERFORMANCE INDICATORS', bold=True, sz=11, fg=P['WHT'], bg=P['DKB'], al=AC, bd=B)

    kpis = [
        ('Total Deposited (INR)',        f"{grand['deposit']:,.2f}"),
        ('Total Withdrawn (INR)',        f"{grand['withdrawal']:,.2f}" if grand['withdrawal'] else '—'),
        ('Final Account Balance (INR)',  f"{final_balance:,.2f}"),
        ('Total Trades Executed',        str(grand['total_trades'])),
        ('Overall Win Rate',             f"{ov_wr}%"),
        ('Total Fees Paid (INR)',        f"{grand['fees']:,.2f}"),
        ('Gross Profit/Loss (INR)',      f"{grand['gross_pl']:,.2f}"),
        ('Net Profit/Loss (INR)',        f"{grand['net_pl']:,.2f}"),
        ('Best Month (Net P/L)',         f"{best_m}  ▶  ₹{monthly[best_m]['net_pl']:,.2f}" if best_m else '—'),
        ('Worst Month (Net P/L)',        f"{worst_m}  ▶  ₹{monthly[worst_m]['net_pl']:,.2f}" if worst_m else '—'),
    ]
    for i, (label, val) in enumerate(kpis):
        r = kr+1+i; ws.row_dimensions[r].height = 18; bg = P['LTB'] if i%2==0 else P['WHT']
        ws.merge_cells(f'A{r}:H{r}')
        lc = ws.cell(r,1); lc.value=label
        lc.font=Font(name='Arial',bold=True,size=10,color=P['DKB']); lc.fill=F(bg)
        lc.alignment=AL; lc.border=B
        ws.merge_cells(f'I{r}:P{r}')
        vc = ws.cell(r,9); vc.value=val
        is_neg = isinstance(val,str) and '-' in val
        vc.font=Font(name='Arial',size=10,color=P['RED'] if is_neg else P['DKB'])
        vc.fill=F(bg); vc.alignment=AR; vc.border=B

def get_day(open_time):
    if not open_time: return ''
    try:
        return datetime.datetime.strptime(str(open_time)[:10], "%Y-%m-%d").strftime("%Y-%m-%d")
    except: return ''

def compute_daily(all_rows, month_order, monthly):
    """Per-day totals, grouped by month. Returns {month: [(day, stats), ...]} in date order."""
    def blank():
        return dict(deposit=0, withdrawal=0, total_trades=0, buy=0, sell=0,
                    profitable=0, loss=0, fees=0, gross_pl=0, net_pl=0,
                    total_profit=0, total_loss=0)
    daily = defaultdict(blank)
    for row in all_rows:
        day = get_day(row[3]); ym = get_ym(row[3])
        if not day or ym not in monthly: continue
        typ    = str(row[1] or '').lower()
        comm   = float(row[11] or 0)
        swap   = float(row[13] or 0)
        profit = float(row[14] or 0)
        d = daily[(ym, day)]
        if typ == 'balance':
            if profit >= 0: d['deposit']    += profit
            else:           d['withdrawal'] += abs(profit)
        else:
            d['total_trades'] += 1
            if typ == 'buy':  d['buy']  += 1
            if typ == 'sell': d['sell'] += 1
            if profit > 0:
                d['profitable'] += 1; d['total_profit'] += profit
            elif profit < 0:
                d['loss'] += 1;       d['total_loss']   += profit
            d['fees']     += comm + swap
            d['gross_pl'] += profit
            d['net_pl']   += profit + comm + swap

    result = OrderedDict()
    for m in month_order:
        running = monthly[m]['carry_fwd']
        days = []
        for (ym, day) in sorted(k for k in daily if k[0] == m):
            d = daily[(ym, day)]
            d['carry_fwd'] = running
            running += d['deposit'] - d['withdrawal'] + d['net_pl']
            d['end_balance'] = running
            days.append((day, d))
        result[m] = days
    return result

def _day_record(s):
    """Common fields for a month or day row in the UI."""
    wr = round(s['profitable'] / s['total_trades'] * 100, 1) if s['total_trades'] else None
    return dict(
        total_trades=s['total_trades'], buy=s['buy'], sell=s['sell'],
        profitable=s['profitable'], loss=s['loss'], win_rate=wr,
        fees=round(s['fees'], 2), gross_pl=round(s['gross_pl'], 2),
        deposit=round(s['deposit'], 2), withdrawal=round(s['withdrawal'], 2),
        net_pl=round(s['net_pl'], 2),
        end_balance=round(s['end_balance'], 2) if 'end_balance' in s else None,
    )

def build_daily_json(all_rows, month_order, monthly):
    """Month rows with their day rows nested under 'days' — for the UI's Daily tab."""
    daily = compute_daily(all_rows, month_order, monthly)
    out = []
    for m in month_order:
        days = [dict(_day_record(ds), day=day) for day, ds in daily.get(m, [])]
        out.append(dict(_day_record(monthly[m]), month=m, days=days))
    return out

def write_daily_sheet(ws, month_order, monthly, daily):
    P  = PALETTE
    B  = mkbdr('B0B0B0')
    AC = Alignment(horizontal='center', vertical='center', wrap_text=True)
    AL = Alignment(horizontal='left', vertical='center')
    AR = Alignment(horizontal='right', vertical='center')

    start_m = month_order[0] if month_order else ''
    end_m   = month_order[-1] if month_order else ''

    ws.merge_cells('A1:M2')
    S(ws['A1'], 'Vanvest Ltd (Vanuatu) — Daily Trading Summary',
      bold=True, sz=15, fg=P['WHT'], bg=P['NAVY'], al=AC, bd=B)
    ws.row_dimensions[1].height = 30; ws.row_dimensions[2].height = 5
    ws.merge_cells('A3:M3')
    S(ws['A3'], f'Period: {start_m} – {end_m} | Click the +/– buttons at the left to collapse or expand each month',
      it=True, sz=10, fg=P['DKG'], bg=P['LTB'], al=AC, bd=B)
    ws.row_dimensions[3].height = 18; ws.row_dimensions[4].height = 8

    hdrs = [('Month / Day',20),('Trades',9),('Buy',8),('Sell',8),('Profitable',11),
            ('Loss',9),('Win Rate\n(%)',10),('Fees\n(Comm+Swap)',14),('Gross P/L\n(INR)',14),
            ('Deposit\n(INR)',13),('Withdrawal\n(INR)',13),('Net P/L\n(INR)',14),
            ('End Balance\n(INR)',15)]
    ws.row_dimensions[5].height = 34
    for col, (h, w) in enumerate(hdrs, 1):
        S(ws.cell(5, col), h, bold=True, sz=10, fg=P['WHT'], bg=P['DKB'], al=AC, bd=B)
        ws.column_dimensions[get_column_letter(col)].width = w

    # Group day rows under their month; the +/- button sits on the month row.
    ws.sheet_properties.outlinePr.summaryBelow = False
    ws.sheet_format.outlineLevelRow = 1
    ws.freeze_panes = 'A6'

    def plc(v): return (P['GRN'],P['LGN']) if v>0 else ((P['RED'],'FFEBEE') if v<0 else ('000000',P['WHT']))

    def write_line(r, label, s, is_month):
        bg = P['LTB'] if is_month else P['WHT']
        sz = 10
        lab = ws.cell(r, 1)
        S(lab, label, bold=is_month, sz=sz, fg=P['DKB'] if is_month else '000000',
          bg=bg, al=AL if is_month else Alignment(horizontal='left', vertical='center', indent=2), bd=B)
        wr = round(s['profitable']/s['total_trades']*100, 1) if s['total_trades'] else ''
        wrf = P['GRN'] if isinstance(wr, float) and wr >= 60 else (P['RED'] if isinstance(wr, float) and wr < 40 else P['DKG'])
        gf, gb = plc(s['gross_pl']); nf_, nb = plc(s['net_pl'])
        cells = [
            (2, s['total_trades'], '000000', bg, AC, None),
            (3, s['buy'], '000000', bg, AC, None),
            (4, s['sell'], '000000', bg, AC, None),
            (5, s['profitable'], P['GRN'] if s['profitable'] else P['DKG'], bg, AC, None),
            (6, s['loss'], P['RED'] if s['loss'] else P['DKG'], bg, AC, None),
            (7, f"{wr}%" if wr != '' else '', wrf, bg, AC, None),
            (8, round(s['fees'], 2), P['RED'], bg, AR, '#,##0.00'),
            (9, round(s['gross_pl'], 2), gf, gb, AR, '#,##0.00'),
            (10, round(s['deposit'], 2) if s['deposit'] else '', P['GRN'] if s['deposit'] else P['DKG'], bg, AR, '#,##0.00'),
            (11, round(s['withdrawal'], 2) if s['withdrawal'] else '', P['RED'] if s['withdrawal'] else P['DKG'], bg, AR, '#,##0.00'),
            (12, round(s['net_pl'], 2), nf_, nb, AR, '#,##0.00'),
            (13, round(s['end_balance'], 2), P['DKB'], P['MDB'] if is_month else bg, AR, '#,##0.00'),
        ]
        for col, val, fg, cbg, al, nf in cells:
            S(ws.cell(r, col), val, bold=(is_month and col == 13), sz=sz, fg=fg, bg=cbg, al=al, nf=nf, bd=B)

    r = 6
    for m in month_order:
        mo = monthly[m]
        ms = dict(mo)
        ms['end_balance'] = mo['end_balance']
        ws.row_dimensions[r].height = 20
        write_line(r, m, ms, is_month=True)
        ws.row_dimensions[r].outline_level = 0
        r += 1
        for day, ds in daily.get(m, []):
            label = datetime.datetime.strptime(day, "%Y-%m-%d").strftime("%d %b %Y (%a)")
            ws.row_dimensions[r].height = 18
            write_line(r, label, ds, is_month=False)
            ws.row_dimensions[r].outline_level = 1
            r += 1

def write_symbol_sheet(ws, all_rows):
    P  = PALETTE; B = mkbdr(); AC = Alignment(horizontal='center', vertical='center')
    sym_data = defaultdict(lambda: {"trades":0,"profit":0.0,"comm":0.0})
    for row in all_rows:
        if str(row[1] or '').lower() == 'balance': continue
        sym=row[4]; p=float(row[14] or 0); c=float(row[11] or 0)
        sym_data[sym]["profit"]+=p; sym_data[sym]["comm"]+=c; sym_data[sym]["trades"]+=1
    ws.merge_cells('A1:D1')
    c=ws.cell(1,1); c.value='PROFIT & LOSS BY SYMBOL'
    c.font=Font(name='Arial',bold=True,size=11,color='FFFFFF'); c.fill=F(P['DKB']); c.alignment=AC; c.border=B
    for col,h in enumerate(['Symbol','# Trades','Total P&L (INR)','Total Commission (INR)'],1):
        cell=ws.cell(2,col); cell.value=h
        cell.font=Font(name='Arial',bold=True,size=10,color='FFFFFF')
        cell.fill=F(P['DKB']); cell.alignment=AC; cell.border=B
    for r,(sym,d) in enumerate(sorted(sym_data.items()),start=3):
        bg=PatternFill('solid',start_color='EBF1F8') if r%2==0 else PatternFill('solid',start_color='FFFFFF')
        for col,val in enumerate([sym,d['trades'],round(d['profit'],2),round(d['comm'],2)],1):
            cell=ws.cell(r,col); cell.value=val
            cell.font=Font(name='Arial',size=10,color=P['RED'] if col in(3,4) and isinstance(val,float) and val<0 else '000000')
            cell.fill=bg; cell.border=B; cell.alignment=AC
            if col in(3,4): cell.number_format='#,##0.00'
    for col,w in zip([1,2,3,4],[18,12,22,26]):
        ws.column_dimensions[get_column_letter(col)].width=w

# ── Full pipeline ──────────────────────────────────────────────────────────────
def run_pipeline(pdf_path, excel_path, output_path):
    pdf_txs = parse_pdf(pdf_path)

    wb_old        = load_workbook(excel_path)
    ws_old        = wb_old['Closed Transactions']
    existing_ids  = get_existing_ids(ws_old)
    existing_rows = read_all_rows(ws_old)

    new_added = []; skipped_cancelled = 0; skipped_existing = 0
    for tx in pdf_txs:
        if tx.get('cancelled'):
            skipped_cancelled += 1; continue
        if str(tx['pos_id']) in existing_ids:
            skipped_existing += 1; continue
        new_added.append(tx)

    new_rows = [tx_to_row(tx) for tx in new_added]
    all_rows = existing_rows + new_rows
    all_rows.sort(key=sort_key, reverse=True)

    wb_new = Workbook()
    ws_sum = wb_new.active; ws_sum.title = 'Summary'
    ws_day = wb_new.create_sheet('Daily Summary')
    ws_tx  = wb_new.create_sheet('Closed Transactions')
    ws_sym = wb_new.create_sheet('P&L by Symbol')

    write_transactions_sheet(ws_tx, all_rows)
    month_order, monthly = compute_monthly(all_rows)
    write_summary_sheet(ws_sum, month_order, monthly)
    write_daily_sheet(ws_day, month_order, monthly, compute_daily(all_rows, month_order, monthly))
    write_symbol_sheet(ws_sym, all_rows)

    wb_new.save(output_path)

    final_balance = monthly[month_order[-1]]['end_balance'] if month_order else 0
    grand_trades  = sum(monthly[m]['total_trades'] for m in month_order)
    grand_net     = sum(monthly[m]['net_pl']       for m in month_order)
    grand_prof    = sum(monthly[m]['profitable']   for m in month_order)
    ov_wr = round(grand_prof / grand_trades * 100, 1) if grand_trades else 0

    # ── Compute running balance for data view (bottom-up) ─────────────────────
    rb_values = [0.0] * len(all_rows)
    for i in range(len(all_rows) - 1, -1, -1):
        p     = float(all_rows[i][14] or 0)
        c     = float(all_rows[i][11] or 0)
        below = rb_values[i+1] if i+1 < len(all_rows) else 0.0
        rb_values[i] = round(p + c + below, 2)

    # ── Build data for portal UI ───────────────────────────────────────────────
    tx_list = []
    for i, row in enumerate(all_rows):
        tx_list.append({
            'pos_id':          row[0],
            'type':            row[1],
            'ym':              get_ym(row[3]),
            'open_time':       row[3],
            'symbol':          row[4],
            'open_price':      row[5],
            'volume':          row[6],
            'close_time':      row[7],
            'close_price':     row[8],
            'sl':              row[9],
            'tp':              row[10],
            'commission':      row[11],
            'taxes':           row[12],
            'swap':            row[13],
            'profit':          row[14],
            'running_balance': rb_values[i],
        })

    summary_list = []
    for m in month_order:
        d  = monthly[m]
        wr = round(d['profitable']/d['total_trades']*100, 1) if d['total_trades'] else None
        summary_list.append({
            'month':        m,
            'carry_fwd':    round(d['carry_fwd'],     2),
            'deposit':      round(d['deposit'],        2),
            'withdrawal':   round(d['withdrawal'],     2),
            'total_trades': d['total_trades'],
            'buy':          d['buy'],
            'sell':         d['sell'],
            'profitable':   d['profitable'],
            'loss':         d['loss'],
            'fees':         round(d['fees'],           2),
            'gross_pl':     round(d['gross_pl'],       2),
            'total_profit': round(d['total_profit'],   2),
            'total_loss':   round(d['total_loss'],     2),
            'net_pl':       round(d['net_pl'],         2),
            'end_balance':  round(d['end_balance'],    2),
            'win_rate':     wr,
        })

    sym_agg = defaultdict(lambda: {'trades': 0, 'profit': 0.0, 'comm': 0.0})
    for row in all_rows:
        if str(row[1] or '').lower() == 'balance': continue
        sym = row[4]; p = float(row[14] or 0); c = float(row[11] or 0)
        sym_agg[sym]['profit'] += p; sym_agg[sym]['comm'] += c; sym_agg[sym]['trades'] += 1
    symbol_list = [{'symbol': s, 'trades': d['trades'],
                    'profit': round(d['profit'], 2), 'commission': round(d['comm'], 2)}
                   for s, d in sorted(sym_agg.items())]

    grand_profit = sum(monthly[m]['total_profit'] for m in month_order)
    grand_loss   = sum(monthly[m]['total_loss']   for m in month_order)

    return {
        'total_pdf_records': len(pdf_txs),
        'skipped_cancelled': skipped_cancelled,
        'skipped_existing':  skipped_existing,
        'new_records_added': len(new_added),
        'new_records': [{'pos_id': tx['pos_id'], 'type': tx['type'],
                          'open_time': tx['open_time'], 'symbol': tx.get('symbol',''),
                          'profit': tx.get('profit', 0)} for tx in new_added],
        'total_rows':     len(all_rows),
        'final_balance':  round(final_balance, 2),
        'total_trades':   grand_trades,
        'net_pl':         round(grand_net, 2),
        'win_rate':       ov_wr,
        'months':         len(month_order),
        # Full data for portal UI
        'summary_rows':   summary_list,
        'daily_rows':     build_daily_json(all_rows, month_order, monthly),
        'transactions':   tx_list,
        'symbol_rows':    symbol_list,
        'kpis': {
            'total_deposited':  round(sum(monthly[m]['deposit']     for m in month_order), 2),
            'total_withdrawn':  round(sum(monthly[m]['withdrawal']   for m in month_order), 2),
            'final_balance':    round(final_balance, 2),
            'total_trades':     grand_trades,
            'win_rate':         ov_wr,
            'total_fees':       round(sum(monthly[m]['fees']         for m in month_order), 2),
            'gross_pl':         round(sum(monthly[m]['gross_pl']     for m in month_order), 2),
            'net_pl':           round(grand_net, 2),
            'total_profit':     round(grand_profit, 2),
            'total_loss':       round(grand_loss,   2),
            'best_month':       max(month_order, key=lambda m: monthly[m]['net_pl']) if month_order else '',
            'best_month_pl':    round(monthly[max(month_order, key=lambda m: monthly[m]['net_pl'])]['net_pl'], 2) if month_order else 0,
            'worst_month':      min(month_order, key=lambda m: monthly[m]['net_pl']) if month_order else '',
            'worst_month_pl':   round(monthly[min(month_order, key=lambda m: monthly[m]['net_pl'])]['net_pl'], 2) if month_order else 0,
        },
    }


# ── Load data from an existing Excel file ─────────────────────────────────────
def load_excel_data(excel_path):
    """Read Closed Transactions sheet and recompute all stats — same output shape as run_pipeline."""
    wb       = load_workbook(excel_path, data_only=True)
    ws       = wb['Closed Transactions']
    all_rows = read_all_rows(ws)

    # Recompute running balance bottom-up (formulas are not evaluated by openpyxl)
    rb_values = [0.0] * len(all_rows)
    for i in range(len(all_rows) - 1, -1, -1):
        p     = float(all_rows[i][14] or 0)
        c     = float(all_rows[i][11] or 0)
        below = rb_values[i+1] if i+1 < len(all_rows) else 0.0
        rb_values[i] = round(p + c + below, 2)

    tx_list = []
    for i, row in enumerate(all_rows):
        tx_list.append({
            'pos_id':          row[0],
            'type':            row[1],
            'ym':              get_ym(row[3]),
            'open_time':       row[3],
            'symbol':          row[4],
            'open_price':      row[5],
            'volume':          row[6],
            'close_time':      row[7],
            'close_price':     row[8],
            'sl':              row[9],
            'tp':              row[10],
            'commission':      row[11],
            'taxes':           row[12],
            'swap':            row[13],
            'profit':          row[14],
            'running_balance': rb_values[i],
        })

    month_order, monthly = compute_monthly(all_rows)

    summary_list = []
    for m in month_order:
        d  = monthly[m]
        wr = round(d['profitable']/d['total_trades']*100, 1) if d['total_trades'] else None
        summary_list.append({
            'month': m, 'carry_fwd': round(d['carry_fwd'], 2),
            'deposit': round(d['deposit'], 2), 'withdrawal': round(d['withdrawal'], 2),
            'total_trades': d['total_trades'], 'buy': d['buy'], 'sell': d['sell'],
            'profitable': d['profitable'], 'loss': d['loss'],
            'fees': round(d['fees'], 2), 'gross_pl': round(d['gross_pl'], 2),
            'total_profit': round(d['total_profit'], 2), 'total_loss': round(d['total_loss'], 2),
            'net_pl': round(d['net_pl'], 2), 'end_balance': round(d['end_balance'], 2),
            'win_rate': wr,
        })

    sym_agg = defaultdict(lambda: {'trades': 0, 'profit': 0.0, 'comm': 0.0})
    for row in all_rows:
        if str(row[1] or '').lower() == 'balance': continue
        sym = row[4]; p = float(row[14] or 0); c = float(row[11] or 0)
        sym_agg[sym]['profit'] += p; sym_agg[sym]['comm'] += c; sym_agg[sym]['trades'] += 1
    symbol_list = [{'symbol': s, 'trades': d['trades'],
                    'profit': round(d['profit'], 2), 'commission': round(d['comm'], 2)}
                   for s, d in sorted(sym_agg.items())]

    final_balance = monthly[month_order[-1]]['end_balance'] if month_order else 0
    grand         = {k: sum(monthly[m][k] for m in month_order)
                     for k in ['total_trades','profitable','loss','fees','gross_pl',
                               'net_pl','deposit','withdrawal','total_profit','total_loss']}
    ov_wr   = round(grand['profitable']/grand['total_trades']*100, 1) if grand['total_trades'] else 0
    best_m  = max(month_order, key=lambda m: monthly[m]['net_pl']) if month_order else ''
    worst_m = min(month_order, key=lambda m: monthly[m]['net_pl']) if month_order else ''

    return {
        'found':         True,
        'total_rows':    len(all_rows),
        'months':        len(month_order),
        'transactions':  tx_list,
        'summary_rows':  summary_list,
        'daily_rows':    build_daily_json(all_rows, month_order, monthly),
        'symbol_rows':   symbol_list,
        'kpis': {
            'total_deposited': round(grand['deposit'],       2),
            'total_withdrawn': round(grand['withdrawal'],    2),
            'final_balance':   round(final_balance,          2),
            'total_trades':    grand['total_trades'],
            'win_rate':        ov_wr,
            'total_fees':      round(grand['fees'],          2),
            'gross_pl':        round(grand['gross_pl'],      2),
            'net_pl':          round(grand['net_pl'],        2),
            'total_profit':    round(grand['total_profit'],  2),
            'total_loss':      round(grand['total_loss'],    2),
            'best_month':      best_m,
            'best_month_pl':   round(monthly[best_m]['net_pl'],   2) if best_m  else 0,
            'worst_month':     worst_m,
            'worst_month_pl':  round(monthly[worst_m]['net_pl'],  2) if worst_m else 0,
        },
    }

# ── Latest output helper ───────────────────────────────────────────────────────
def get_latest_output():
    """Return the most recently modified Excel file in outputs/, or None."""
    files = sorted(
        OUTPUT_DIR.glob("statement_updated_*.xlsx"),
        key=lambda f: f.stat().st_mtime,
        reverse=True
    )
    return files[0] if files else None

# ── Flask routes ───────────────────────────────────────────────────────────────
@app.route('/')
def index():
    latest = get_latest_output()
    latest_name = latest.name if latest else None
    return render_template('index.html', latest_file=latest_name)

@app.route('/latest-info')
def latest_info():
    """Return info about the latest saved output file."""
    latest = get_latest_output()
    if not latest:
        return jsonify({'found': False})
    mtime = datetime.datetime.fromtimestamp(latest.stat().st_mtime)
    return jsonify({
        'found':    True,
        'filename': latest.name,
        'modified': mtime.strftime('%d %b %Y, %H:%M'),
        'size_kb':  round(latest.stat().st_size / 1024, 1),
    })

@app.route('/load-latest')
def load_latest():
    """Return full data from the latest Excel file for auto-display on page load."""
    latest = get_latest_output()
    if not latest:
        return jsonify({'found': False})
    try:
        data             = load_excel_data(str(latest))
        data['filename'] = latest.name
        mtime            = datetime.datetime.fromtimestamp(latest.stat().st_mtime)
        data['modified'] = mtime.strftime('%d %b %Y, %H:%M')
        return jsonify(data)
    except Exception as e:
        import traceback
        return jsonify({'found': False, 'error': str(e), 'trace': traceback.format_exc()})

@app.route('/process', methods=['POST'])
def process():
    if 'pdf_file' not in request.files:
        return jsonify({'error': 'PDF file is required.'}), 400

    pdf_file   = request.files['pdf_file']
    excel_file = request.files.get('excel_file')   # optional

    if not pdf_file.filename.lower().endswith('.pdf'):
        return jsonify({'error': 'First file must be a PDF.'}), 400

    ts       = datetime.datetime.now().strftime("%d%m%Y-%H%M%S")
    sid      = ts
    pdf_path = UPLOAD_DIR / f"{ts}_statement.pdf"
    out_path = OUTPUT_DIR / f"statement_updated_{ts}.xlsx"
    pdf_file.save(pdf_path)

    # Resolve Excel source: uploaded file → latest output → error
    excel_path      = UPLOAD_DIR / f"{ts}_existing.xlsx"
    excel_source    = 'uploaded'
    cleanup_excel   = False

    if excel_file and excel_file.filename.lower().endswith('.xlsx'):
        excel_file.save(excel_path)
        cleanup_excel = True
    else:
        latest = get_latest_output()
        if latest:
            import shutil
            shutil.copy(latest, excel_path)
            excel_source  = f'auto: {latest.name}'
            cleanup_excel = True
        else:
            pdf_path.unlink(missing_ok=True)
            return jsonify({
                'error': 'No Excel file uploaded and no previous output found. '
                         'Please upload an Excel file for the first run.'
            }), 400

    try:
        stats = run_pipeline(str(pdf_path), str(excel_path), str(out_path))
        stats['session_id']   = sid
        stats['excel_source'] = excel_source
        return jsonify(stats)
    except Exception as e:
        import traceback
        return jsonify({'error': str(e), 'trace': traceback.format_exc()}), 500
    finally:
        try: pdf_path.unlink()
        except: pass
        if cleanup_excel:
            try: excel_path.unlink()
            except: pass

@app.route('/download/<sid>')
def download(sid):
    sid  = re.sub(r'[^0-9\-]', '', sid)
    path = OUTPUT_DIR / f"statement_updated_{sid}.xlsx"
    if not path.exists():
        return "File not found.", 404
    return send_file(str(path), as_attachment=True,
                     download_name=f"statement_updated_{sid}.xlsx")

if __name__ == '__main__':
    print("\n" + "="*55)
    print("  Vanvest Trading Statement Portal")
    print("  Open your browser → http://localhost:5050")
    print("="*55 + "\n")
    app.run(debug=False, port=5050, host='0.0.0.0')
