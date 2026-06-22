"""
BSE Bid/Ask Collector — 10 Minute Fast Version
===============================================
Optimized for speed: ~8-10 minutes for all 4301 BSE stocks
"""

import requests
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
# EXTRA CODES — scrips that don't trade every day
# and therefore never appear in the bhavcopy-based
# bse_stocks.csv. These 281 codes are merged in on
# every run so they always get a bid/ask attempt.
# ─────────────────────────────────────────────
EXTRA_CODES = [
    '500013','500059','500178','500234','500236','500358','500390','500399','500418','500467',
    '500890','501311','501351','502589','502893','503659','504346','504697','505703','505854',
    '506530','506543','506935','507265','507785','507817','508860','509026','509084','509423',
    '509953','511144','511194','511413','511507','511632','511634','511644','511660','511696',
    '511730','511734','511756','512024','512099','512169','512279','512297','512405','512481',
    '513119','513343','513401','513403','513509','514128','514140','514221','514460','515018',
    '515127','516096','517077','517230','517330','517423','517564','519031','519242','519279',
    '519353','519439','520121','521163','521167','521188','521242','522237','522245','523011',
    '523054','523113','523204','523222','523260','523277','523712','523896','524336','524396',
    '524654','524723','524727','526095','526439','526477','526504','526725','526795','526799',
    '526869','526901','530055','530065','530133','530291','530341','530361','530547','530565',
    '530581','530609','530611','530723','530771','530797','530853','530889','530899','530929',
    '530985','531168','531240','531259','531260','531262','531265','531283','531288','531300',
    '531323','531352','531387','531406','531409','531413','531433','531444','531496','531505',
    '531506','531515','531574','531609','531794','531847','531870','531902','531928','531929',
    '531960','532072','532078','532139','532216','532262','532304','532336','532456','532696',
    '532745','532776','532866','532887','533170','533260','533302','533336','533400','533499',
    '533605','534535','534920','535667','536965','537254','537582','538520','538537','538786',
    '538812','538881','538897','538902','539096','539098','539175','539206','539224','539291',
    '539384','539480','539486','539487','539561','539584','539621','539742','539854','539861',
    '539947','539982','539984','539985','540062','540146','540310','540782','540955','541161',
    '541302','541503','542025','542145','542376','542851','542866','542923','543194','543229',
    '543231','543239','543282','543289','543310','543438','543443','543451','543538','543543',
    '543579','543656','543668','543712','543743','543799','543848','543934','544059','544083',
    '544102','544156','544165','544169','544196','544219','544245','544251','544257','544269',
    '544313','544329','544337','544349','544368','544378','544388','544400','544412','544422',
    '544474','544505','544509','544529','544538','544549','544566','544575','544607','544618',
    '544627','544636','544686','544694','544698','544719','544761','544762','544763','590018',
    '890231',
]

# ─────────────────────────────────────────────
# LOAD STOCK LIST
# ─────────────────────────────────────────────
def get_all_bse_codes():
    search_paths = [
        'bse_stocks.csv',
        os.path.join(os.getcwd(), 'bse_stocks.csv'),
        os.path.join(os.path.dirname(__file__), 'bse_stocks.csv'),
    ]
    codes = []
    seen  = set()
    loaded_from_csv = False

    for p in search_paths:
        if os.path.exists(p):
            with open(p, newline='', encoding='utf-8-sig') as f:
                for row in csv.DictReader(f):
                    code = row.get('SC_CODE', '').strip()
                    if code and code.isdigit() and code not in seen:
                        codes.append({
                            'code' : code,
                            'name' : row.get('SC_NAME',  '').strip(),
                            'group': row.get('SC_GROUP', '').strip(),
                        })
                        seen.add(code)
            print(f'  Loaded {len(codes)} stocks from {p}')
            loaded_from_csv = True
            break

    if not loaded_from_csv:
        print('  bse_stocks.csv not found — using fallback')
        codes = [
            {'code':'500325','name':'RELIANCE', 'group':'A'},
            {'code':'532540','name':'TCS',      'group':'A'},
            {'code':'500180','name':'HDFCBANK', 'group':'A'},
            {'code':'500209','name':'INFOSYS',  'group':'A'},
            {'code':'500112','name':'SBIN',     'group':'A'},
        ]
        seen = {c['code'] for c in codes}

    # Merge in the extra, often-untraded codes (only if not already present)
    added = 0
    for code in EXTRA_CODES:
        if code not in seen:
            codes.append({'code': code, 'name': '', 'group': 'EXTRA'})
            seen.add(code)
            added += 1
    if added:
        print(f'  + Added {added} extra codes not present in bhavcopy CSV (total now {len(codes)})')

    return codes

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

        # For EXTRA codes (no name from CSV), try to pick up the company
        # name from whatever the API returns, so the Excel isn't blank.
        out_name = stock['name']
        if not out_name:
            for key in ('CompanyName', 'Comp_Name', 'ScripName', 'SLongName', 'LongName', 'Scrip_Name'):
                v = d.get(key)
                if v:
                    out_name = str(v).strip()
                    break

        return {
            **stock,
            'name'     : out_name,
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
# SAVE CSV  (3 files: all stocks, high bid, high ask)
# ─────────────────────────────────────────────
FIELDS = ['Date','BSE_Code','Stock_Name','Group','Total_Bid_Qty','Total_Ask_Qty',
          'Bid_Ask_Ratio','Best_Bid','Best_Ask','Timestamp','Status']

def _row(d, date_str):
    return [
        date_str,
        d.get('scrip_code', d.get('code','')),
        d.get('name',''),
        d.get('group',''),
        d['total_bid'],
        d['total_ask'],
        d['ratio'],
        d['best_bid'],
        d['best_ask'],
        d['timestamp'],
        d.get('status',''),
    ]

def save_csv(results, run_label):
    now_ist  = datetime.now(IST)
    date_str = now_ist.strftime('%d-%m-%Y')
    filename = f'BSE_BidAsk_{now_ist.strftime("%Y%m%d")}_{run_label}.csv'
    filepath = os.path.join(SAVE_FOLDER, filename)

    with open(filepath, 'w', newline='', encoding='utf-8-sig') as f:
        w = csv.writer(f)
        w.writerow(FIELDS)
        for d in results:
            w.writerow(_row(d, date_str))

    print(f'\n  CSV saved: {filepath}  ({len(results):,} rows)')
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
    save_csv(results,run_label)
    print(f'\n  Job complete: {run_label}')

if __name__=='__main__':
    label=sys.argv[1] if len(sys.argv)>1 else 'MANUAL'
    run_job(label)
