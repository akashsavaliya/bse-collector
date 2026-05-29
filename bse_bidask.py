"""
BSE Bid/Ask Collector — 10 Minute Fast Version
===============================================
Optimized for speed: ~8-10 minutes for all 4301 BSE stocks
"""

import requests
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import pytz
import os
import csv
from datetime import datetime
import time as _time
import sys
from concurrent.futures import ThreadPoolExecutor, as_completed

IST         = pytz.timezone('Asia/Kolkata')
SAVE_FOLDER = os.path.join(os.path.expanduser('~'), 'BSE_Data')
os.makedirs(SAVE_FOLDER, exist_ok=True)

# ─────────────────────────────────────────────
# SPEED SETTINGS — Tuned for ~8-10 minutes
# ─────────────────────────────────────────────
MAX_WORKERS   = 10    # 10 parallel requests at once
BATCH_SIZE    = 500   # Process 500 stocks then pause
BATCH_DELAY   = 0.5   # Only 0.5 sec pause between batches
RETRY_DELAY   = 1.0   # 1 sec wait before retry
MAX_RETRIES   = 1     # Only 1 retry (saves time)
REQUEST_TIMEOUT = 6   # 6 sec timeout per request

# ─────────────────────────────────────────────
# SESSION SETUP
# ─────────────────────────────────────────────
SESSION = requests.Session()
SESSION.headers.update({
    'User-Agent'     : 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
    'Referer'        : 'https://www.bseindia.com/',
    'Accept'         : 'application/json, text/plain, */*',
    'Origin'         : 'https://www.bseindia.com',
    'Accept-Language': 'en-US,en;q=0.9',
})

# ─────────────────────────────────────────────
# LOAD STOCK LIST
# ─────────────────────────────────────────────
def get_all_bse_codes():
    search_paths = [
        'bse_stocks.csv',
        os.path.join(os.getcwd(), 'bse_stocks.csv'),
        os.path.join(os.path.dirname(__file__), 'bse_stocks.csv'),
    ]
    for p in search_paths:
        if os.path.exists(p):
            codes = []
            with open(p, newline='', encoding='utf-8-sig') as f:
                for row in csv.DictReader(f):
                    code = row.get('SC_CODE', '').strip()
                    if code and code.isdigit():
                        codes.append({
                            'code' : code,
                            'name' : row.get('SC_NAME',  '').strip(),
                            'group': row.get('SC_GROUP', '').strip(),
                        })
            print(f'  Loaded {len(codes)} stocks from {p}')
            return codes

    print('  bse_stocks.csv not found — using fallback')
    return [
        {'code':'500325','name':'RELIANCE', 'group':'A'},
        {'code':'532540','name':'TCS',      'group':'A'},
        {'code':'500180','name':'HDFCBANK', 'group':'A'},
        {'code':'500209','name':'INFOSYS',  'group':'A'},
        {'code':'500112','name':'SBIN',     'group':'A'},
    ]

# ─────────────────────────────────────────────
# FETCH ONE STOCK
# ─────────────────────────────────────────────
def fetch_one(stock, attempt=1):
    code = stock['code']
    url  = (
        f'https://api.bseindia.com/RealTimeBseIndiaAPI/api/MarketDepth/w'
        f'?flag=&quotetype=EQ&scripcode={code}&name='
    )
    try:
        r = SESSION.get(url, timeout=REQUEST_TIMEOUT)

        if r.status_code == 429:
            if attempt <= MAX_RETRIES:
                _time.sleep(RETRY_DELAY * attempt)
                return fetch_one(stock, attempt + 1)
            raise Exception('Rate limited')

        if r.status_code != 200:
            raise Exception(f'HTTP {r.status_code}')

        d = r.json()

        def clean(v):
            if v in ('--', '', None, '0', 0): return 0
            try: return int(str(v).replace(',', '').replace(' ', ''))
            except: return 0

        tb = clean(d.get('TotalBQty',  d.get('TotalBuyQty',  0)))
        ta = clean(d.get('TotalSQty',  d.get('TotalSellQty', 0)))

        return {
            **stock,
            'total_bid': tb,
            'total_ask': ta,
            'ratio'    : round(tb / ta, 2) if ta > 0 else 0,
            'best_bid' : d.get('BPrice1', '--'),
            'best_ask' : d.get('SPrice1', '--'),
            'timestamp': datetime.now(IST).strftime('%H:%M:%S'),
            'status'   : 'ok',
        }

    except Exception as e:
        if attempt <= MAX_RETRIES:
            _time.sleep(RETRY_DELAY)
            return fetch_one(stock, attempt + 1)
        return {
            **stock,
            'total_bid': 0, 'total_ask': 0, 'ratio': 0,
            'best_bid' : '--', 'best_ask': '--',
            'timestamp': datetime.now(IST).strftime('%H:%M:%S'),
            'status'   : f'error',
        }

# ─────────────────────────────────────────────
# COLLECT ALL — Fast Batched
# ─────────────────────────────────────────────
def collect_all_data():
    stocks  = get_all_bse_codes()
    total   = len(stocks)
    batches = [stocks[i:i+BATCH_SIZE] for i in range(0, total, BATCH_SIZE)]

    print(f'\n  Stocks  : {total}')
    print(f'  Workers : {MAX_WORKERS}')
    print(f'  Batches : {len(batches)} x {BATCH_SIZE} stocks')
    print(f'  Est time: ~8-10 minutes\n')

    all_results = []
    errors      = 0
    start_time  = _time.time()

    for batch_num, batch in enumerate(batches, 1):
        batch_results = [None] * len(batch)

        with ThreadPoolExecutor(max_workers=MAX_WORKERS) as ex:
            future_to_idx = {ex.submit(fetch_one, s): i for i, s in enumerate(batch)}
            for future in as_completed(future_to_idx):
                idx = future_to_idx[future]
                batch_results[idx] = future.result()

        for r in batch_results:
            if r:
                all_results.append(r)
                if r.get('status') != 'ok':
                    errors += 1

        done    = min(batch_num * BATCH_SIZE, total)
        elapsed = round((_time.time() - start_time) / 60, 1)
        pct     = round(done / total * 100, 1)
        live    = len([r for r in all_results if r['total_bid'] > 0 or r['total_ask'] > 0])
        print(f'  Batch {batch_num}/{len(batches)} | {done}/{total} ({pct}%) | Live: {live} | Err: {errors} | {elapsed} min')

        if batch_num < len(batches):
            _time.sleep(BATCH_DELAY)

    elapsed_total = round((_time.time() - start_time) / 60, 1)
    live_final    = len([r for r in all_results if r['total_bid'] > 0 or r['total_ask'] > 0])
    print(f'\n  DONE: {len(all_results)}/{total} | Live: {live_final} | Errors: {errors} | Time: {elapsed_total} min')
    return all_results

# ─────────────────────────────────────────────
# SAVE EXCEL
# ─────────────────────────────────────────────
def save_excel(results, run_label):
    now_ist  = datetime.now(IST)
    now_str  = now_ist.strftime('%d-%b-%Y  %H:%M:%S IST')
    filename = f'BSE_BidAsk_{now_ist.strftime("%Y%m%d")}_{run_label}.xlsx'
    filepath = os.path.join(SAVE_FOLDER, filename)

    wb = openpyxl.Workbook()
    BID='E2EFDA'; ASK='FCE4D6'; HDR='1F4E79'; TTL='D6E4F0'; UP='C6EFCE'
    th=Side(style='thin'); bdr=Border(left=th,right=th,top=th,bottom=th)
    ctr=Alignment(horizontal='center',vertical='center')

    def mkhdr(ws,r,c,t):
        x=ws.cell(row=r,column=c,value=t)
        x.font=Font(bold=True,color='FFFFFF',size=10,name='Arial')
        x.fill=PatternFill('solid',start_color=HDR)
        x.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
        x.border=bdr; ws.row_dimensions[r].height=34

    def mkdc(ws,r,c,v,bg=None,bold=False,fmt=None):
        x=ws.cell(row=r,column=c,value=v)
        x.font=Font(name='Arial',size=9,bold=bold)
        x.alignment=ctr; x.border=bdr
        if bg:  x.fill=PatternFill('solid',start_color=bg)
        if fmt: x.number_format=fmt

    def mktitle(ws,text,cols):
        ws.merge_cells(f'A1:{get_column_letter(cols)}1')
        t=ws['A1']; t.value=text
        t.font=Font(bold=True,size=12,color=HDR,name='Arial')
        t.alignment=Alignment(horizontal='center',vertical='center')
        t.fill=PatternFill('solid',start_color=TTL)
        ws.row_dimensions[1].height=28

    # Sheet 1 — All Stocks
    ws1=wb.active; ws1.title='All BSE Stocks'
    mktitle(ws1,f'BSE All Stocks — Bid & Ask  |  {now_str}  |  Run: {run_label}  |  Total: {len(results):,}',9)
    for c,h in enumerate(['BSE Code','Stock Name','Group','Total Bid Qty',
                           'Total Ask Qty','Bid/Ask Ratio','Best Bid (₹)','Best Ask (₹)','Time'],1):
        mkhdr(ws1,2,c,h)
    for ri,d in enumerate(results,3):
        code_val=d.get('scrip_code',d.get('code',''))
        rb=UP if d['ratio']>=1.5 else (BID if d['ratio']>=1 else ASK)
        mkdc(ws1,ri,1,code_val); mkdc(ws1,ri,2,d['name']); mkdc(ws1,ri,3,d['group'])
        mkdc(ws1,ri,4,d['total_bid'],bg=BID,bold=True,fmt='#,##0')
        mkdc(ws1,ri,5,d['total_ask'],bg=ASK,bold=True,fmt='#,##0')
        mkdc(ws1,ri,6,d['ratio'],bg=rb,bold=True,fmt='0.00')
        mkdc(ws1,ri,7,d['best_bid']); mkdc(ws1,ri,8,d['best_ask']); mkdc(ws1,ri,9,d['timestamp'])
    for i,w in enumerate([10,22,8,15,15,12,13,13,10],1):
        ws1.column_dimensions[get_column_letter(i)].width=w
    ws1.freeze_panes='A3'
    ws1.auto_filter.ref=f'A2:{get_column_letter(9)}2'

    # Sheet 2 & 3 — Pressure
    high_bid=sorted([d for d in results if d['ratio']>=1.5],key=lambda x:x['ratio'],reverse=True)
    high_ask=sorted([d for d in results if 0<d['ratio']<0.67],key=lambda x:x['ratio'])
    h2=['Rank','BSE Code','Stock Name','Group','Total Bid Qty','Total Ask Qty','Bid/Ask Ratio','Best Bid (₹)','Best Ask (₹)']

    for sname,data,ratio_bg in [('High Bid Pressure',high_bid,UP),('High Ask Pressure',high_ask,ASK)]:
        ws=wb.create_sheet(sname)
        mktitle(ws,f'{sname}  |  {now_str}  |  Count: {len(data):,}',9)
        for c,h in enumerate(h2,1): mkhdr(ws,2,c,h)
        for ri,d in enumerate(data,3):
            code_val=d.get('scrip_code',d.get('code',''))
            mkdc(ws,ri,1,ri-2); mkdc(ws,ri,2,code_val); mkdc(ws,ri,3,d['name']); mkdc(ws,ri,4,d['group'])
            mkdc(ws,ri,5,d['total_bid'],bg=BID,bold=True,fmt='#,##0')
            mkdc(ws,ri,6,d['total_ask'],bg=ASK,bold=True,fmt='#,##0')
            mkdc(ws,ri,7,d['ratio'],bg=ratio_bg,bold=True,fmt='0.00')
            mkdc(ws,ri,8,d['best_bid']); mkdc(ws,ri,9,d['best_ask'])
        ws.freeze_panes='A3'

    # Sheet 4 — Summary
    ws4=wb.create_sheet('Summary')
    ws4.column_dimensions['A'].width=38; ws4.column_dimensions['B'].width=24
    ws4.merge_cells('A1:B1'); s=ws4['A1']
    s.value=f'Market Summary  |  {now_str}'
    s.font=Font(bold=True,size=12,color=HDR,name='Arial')
    s.alignment=Alignment(horizontal='center',vertical='center')
    s.fill=PatternFill('solid',start_color=TTL)
    ws4.row_dimensions[1].height=28

    tba=sum(d['total_bid'] for d in results)
    tsa=sum(d['total_ask'] for d in results)
    mr=round(tba/tsa,2) if tsa>0 else 0
    live_count=len([d for d in results if d['total_bid']>0 or d['total_ask']>0])
    th2=Side(style='thin'); bdr2=Border(left=th2,right=th2,top=th2,bottom=th2)

    rows=[
        ('COLLECTION INFO',''),
        ('Run Label',run_label),
        ('Snapshot Time',now_str),
        ('Total BSE Stocks',f'{len(results):,}'),
        ('Stocks With Live Data',f'{live_count:,}'),
        ('',''),
        ('MARKET DEPTH TOTALS',''),
        ('Total Bid Qty',f'{tba:,}'),
        ('Total Ask Qty',f'{tsa:,}'),
        ('Overall Bid/Ask Ratio',f'{mr}'),
        ('Market Sentiment','Bullish' if mr>1 else 'Bearish'),
        ('',''),
        ('PRESSURE ANALYSIS',''),
        ('High Bid Pressure (≥1.5x)',f'{len(high_bid):,} stocks'),
        ('High Ask Pressure (<0.67x)',f'{len(high_ask):,} stocks'),
        ('Balanced Stocks',f'{len(results)-len(high_bid)-len(high_ask):,} stocks'),
    ]
    for ri,(label,val) in enumerate(rows,2):
        cl=ws4.cell(row=ri,column=1,value=label)
        cv=ws4.cell(row=ri,column=2,value=val)
        cl.font=Font(name='Arial',size=10); cv.font=Font(name='Arial',size=10,bold=True)
        cl.border=bdr2; cv.border=bdr2; cv.alignment=ctr
        ws4.row_dimensions[ri].height=22
        if label in('COLLECTION INFO','MARKET DEPTH TOTALS','PRESSURE ANALYSIS'):
            for c in[cl,cv]:
                c.font=Font(bold=True,color='FFFFFF',name='Arial',size=10)
                c.fill=PatternFill('solid',start_color=HDR)
                c.alignment=Alignment(horizontal='center',vertical='center')
        elif 'Bid Qty' in label:  cv.fill=PatternFill('solid',start_color=BID)
        elif 'Ask Qty' in label:  cv.fill=PatternFill('solid',start_color=ASK)
        elif 'Ratio' in label or 'Sentiment' in label: cv.fill=PatternFill('solid',start_color='FFF2CC')
        elif 'High Bid' in label: cv.fill=PatternFill('solid',start_color=UP)
        elif 'High Ask' in label: cv.fill=PatternFill('solid',start_color=ASK)

    wb.save(filepath)
    print(f'\n  Excel saved: {filepath}')
    return filepath

# ─────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────
def run_job(run_label='MANUAL'):
    now_ist=datetime.now(IST)
    print('\n'+'='*55)
    print(f'  BSE Bid/Ask Collector — 10 MIN VERSION')
    print(f'  Run   : {run_label}')
    print(f'  Time  : {now_ist.strftime("%d-%b-%Y %H:%M:%S IST")}')
    print('='*55)
    if now_ist.weekday()>=5:
        print('  Weekend — skipping.')
        return
    results=collect_all_data()
    save_excel(results,run_label)
    print(f'\n  Job complete: {run_label}')

if __name__=='__main__':
    label=sys.argv[1] if len(sys.argv)>1 else 'MANUAL'
    run_job(label)
