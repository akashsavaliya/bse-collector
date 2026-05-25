"""
BSE Bid/Ask Collector — Fast Version for GitHub Actions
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

SESSION = requests.Session()
SESSION.headers.update({
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36',
    'Referer':    'https://www.bseindia.com/',
    'Accept':     'application/json, text/plain, */*',
    'Origin':     'https://www.bseindia.com',
})

def get_all_bse_codes():
    for p in ['bse_stocks.csv', os.path.join(os.getcwd(), 'bse_stocks.csv')]:
        if os.path.exists(p):
            codes = []
            with open(p, newline='', encoding='utf-8-sig') as f:
                for row in csv.DictReader(f):
                    code = row.get('SC_CODE','').strip()
                    if code:
                        codes.append({
                            'code':  code,
                            'name':  row.get('SC_NAME','').strip(),
                            'group': row.get('SC_GROUP','').strip()
                        })
            print(f'  ✅ Loaded {len(codes)} stocks from {p}')
            return codes
    print('  ⚠️  bse_stocks.csv not found — using fallback')
    return [
        {'code':'500325','name':'RELIANCE', 'group':'A'},
        {'code':'532540','name':'TCS',      'group':'A'},
        {'code':'500180','name':'HDFCBANK', 'group':'A'},
        {'code':'500209','name':'INFOSYS',  'group':'A'},
        {'code':'500112','name':'SBIN',     'group':'A'},
    ]

def fetch_one(stock):
    code = stock['code']
    url  = (f'https://api.bseindia.com/RealTimeBseIndiaAPI/api/MarketDepth/w'
            f'?flag=&quotetype=EQ&scripcode={code}&name=')
    try:
        r = SESSION.get(url, timeout=4)
        if r.status_code != 200:
            raise Exception('bad status')
        d = r.json()
        def clean(v):
            if v in ('--','',None,'0'): return 0
            try: return int(str(v).replace(',',''))
            except: return 0
        tb = clean(d.get('TotalBQty', d.get('TotalBuyQty',  0)))
        ta = clean(d.get('TotalSQty', d.get('TotalSellQty', 0)))
        return {**stock,
                'total_bid': tb, 'total_ask': ta,
                'ratio':     round(tb/ta, 2) if ta > 0 else 0,
                'best_bid':  d.get('BPrice1','--'),
                'best_ask':  d.get('SPrice1','--'),
                'timestamp': datetime.now(IST).strftime('%H:%M:%S')}
    except:
        return {**stock, 'total_bid':0, 'total_ask':0, 'ratio':0,
                'best_bid':'--', 'best_ask':'--',
                'timestamp': datetime.now(IST).strftime('%H:%M:%S')}

def collect_all_data():
    stocks = get_all_bse_codes()
    total  = len(stocks)
    print(f'\n🔄 Fetching {total} stocks using 20 parallel workers...\n')
    results  = [None] * total
    done     = 0
    # Use 20 parallel threads — 20x faster than sequential
    with ThreadPoolExecutor(max_workers=20) as ex:
        future_to_idx = {ex.submit(fetch_one, s): i for i, s in enumerate(stocks)}
        for future in as_completed(future_to_idx):
            idx = future_to_idx[future]
            results[idx] = future.result()
            done += 1
            if done % 500 == 0:
                pct = round(done/total*100, 1)
                print(f'  ✅ {done}/{total} ({pct}%)')
    results = [r for r in results if r is not None]
    errors  = sum(1 for r in results if r['total_bid']==0 and r['total_ask']==0)
    print(f'\n  ✅ Done: {len(results)} stocks | No-data: {errors}')
    return results

def save_excel(results, run_label):
    now_ist  = datetime.now(IST)
    filename = f'BSE_BidAsk_{now_ist.strftime("%Y%m%d")}_{run_label}.xlsx'
    filepath = os.path.join(SAVE_FOLDER, filename)
    wb = openpyxl.Workbook()
    now_str  = now_ist.strftime('%d-%b-%Y  %H:%M:%S IST')
    BID='E2EFDA'; ASK='FCE4D6'; HDR='1F4E79'; TTL='D6E4F0'; UP='C6EFCE'
    th=Side(style='thin'); bdr=Border(left=th,right=th,top=th,bottom=th)
    ctr=Alignment(horizontal='center',vertical='center')

    def hdr(ws,r,c,t):
        x=ws.cell(row=r,column=c,value=t)
        x.font=Font(bold=True,color='FFFFFF',size=10,name='Arial')
        x.fill=PatternFill('solid',start_color=HDR)
        x.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
        x.border=bdr

    def dc(ws,r,c,v,bg=None,bold=False,fmt=None):
        x=ws.cell(row=r,column=c,value=v)
        x.font=Font(name='Arial',size=9,bold=bold)
        x.alignment=ctr; x.border=bdr
        if bg:  x.fill=PatternFill('solid',start_color=bg)
        if fmt: x.number_format=fmt

    # Sheet 1
    ws1=wb.active; ws1.title='All BSE Stocks'
    ws1.merge_cells('A1:I1'); t=ws1['A1']
    t.value=f'BSE All Stocks — Bid & Ask  |  {now_str}  |  Run: {run_label}'
    t.font=Font(bold=True,size=12,color=HDR,name='Arial')
    t.alignment=ctr; t.fill=PatternFill('solid',start_color=TTL)
    for c,h in enumerate(['BSE Code','Stock Name','Group','Total Bid Qty',
                          'Total Ask Qty','Bid/Ask Ratio','Best Bid (₹)','Best Ask (₹)','Time'],1):
        hdr(ws1,2,c,h)
    for ri,d in enumerate(results,3):
        rb=UP if d['ratio']>=1.5 else (BID if d['ratio']>=1 else ASK)
        dc(ws1,ri,1,d['scrip_code'] if 'scrip_code' in d else d['code'])
        dc(ws1,ri,2,d['name']); dc(ws1,ri,3,d['group'])
        dc(ws1,ri,4,d['total_bid'],bg=BID,bold=True,fmt='#,##0')
        dc(ws1,ri,5,d['total_ask'],bg=ASK,bold=True,fmt='#,##0')
        dc(ws1,ri,6,d['ratio'],bg=rb,bold=True,fmt='0.00')
        dc(ws1,ri,7,d['best_bid']); dc(ws1,ri,8,d['best_ask']); dc(ws1,ri,9,d['timestamp'])
    for i,w in enumerate([10,22,8,15,15,12,13,13,10],1):
        ws1.column_dimensions[get_column_letter(i)].width=w
    ws1.freeze_panes='A3'
    ws1.auto_filter.ref=f'A2:{get_column_letter(9)}2'

    high_bid=sorted([d for d in results if d['ratio']>=1.5],   key=lambda x:x['ratio'],reverse=True)
    high_ask=sorted([d for d in results if 0<d['ratio']<0.67], key=lambda x:x['ratio'])
    h2=['Rank','BSE Code','Stock Name','Group','Total Bid Qty','Total Ask Qty','Bid/Ask Ratio','Best Bid (₹)','Best Ask (₹)']

    for sheet_name, data, bg_title, ratio_bg in [
        ('High Bid Pressure', high_bid, TTL, UP),
        ('High Ask Pressure', high_ask, 'FCE4D6', ASK)]:
        ws=wb.create_sheet(sheet_name)
        ws.merge_cells('A1:I1'); t=ws['A1']
        t.value=f'{sheet_name}  |  {now_str}  |  Total: {len(data)}'
        t.font=Font(bold=True,size=12,color=HDR,name='Arial')
        t.alignment=ctr; t.fill=PatternFill('solid',start_color=bg_title)
        for c,h in enumerate(h2,1): hdr(ws,2,c,h)
        for ri,d in enumerate(data,3):
            code_val = d['scrip_code'] if 'scrip_code' in d else d['code']
            dc(ws,ri,1,ri-2); dc(ws,ri,2,code_val); dc(ws,ri,3,d['name']); dc(ws,ri,4,d['group'])
            dc(ws,ri,5,d['total_bid'],bg=BID,bold=True,fmt='#,##0')
            dc(ws,ri,6,d['total_ask'],bg=ASK,bold=True,fmt='#,##0')
            dc(ws,ri,7,d['ratio'],bg=ratio_bg,bold=True,fmt='0.00')
            dc(ws,ri,8,d['best_bid']); dc(ws,ri,9,d['best_ask'])
        ws.freeze_panes='A3'

    ws4=wb.create_sheet('Summary')
    ws4.column_dimensions['A'].width=35; ws4.column_dimensions['B'].width=22
    ws4.merge_cells('A1:B1'); s=ws4['A1']
    s.value=f'Market Summary  |  {now_str}'
    s.font=Font(bold=True,size=12,color=HDR,name='Arial')
    s.alignment=ctr; s.fill=PatternFill('solid',start_color=TTL)
    tba=sum(d['total_bid'] for d in results)
    tsa=sum(d['total_ask'] for d in results)
    mr=round(tba/tsa,2) if tsa>0 else 0
    rows=[('COLLECTION INFO',''),('Run Label',run_label),('Snapshot Time',now_str),
          ('Total BSE Stocks',f'{len(results):,}'),
          ('Stocks With Live Data',f'{len([d for d in results if d["total_bid"]>0 or d["total_ask"]>0]):,}'),
          ('',''),('MARKET DEPTH TOTALS',''),
          ('Total Bid Qty',f'{tba:,}'),('Total Ask Qty',f'{tsa:,}'),
          ('Overall Bid/Ask Ratio',f'{mr}'),
          ('Market Sentiment','Bullish 📈' if mr>1 else 'Bearish 📉'),
          ('',''),('PRESSURE ANALYSIS',''),
          ('High Bid Pressure (≥1.5x)',f'{len(high_bid):,}'),
          ('High Ask Pressure (<0.67x)',f'{len(high_ask):,}')]
    for ri,(label,val) in enumerate(rows,2):
        cl=ws4.cell(row=ri,column=1,value=label)
        cv=ws4.cell(row=ri,column=2,value=val)
        cl.font=Font(name='Arial',size=10); cv.font=Font(name='Arial',size=10,bold=True)
        cl.border=bdr; cv.border=bdr
        cv.alignment=ctr
        if label in ('COLLECTION INFO','MARKET DEPTH TOTALS','PRESSURE ANALYSIS'):
            for c in [cl,cv]:
                c.font=Font(bold=True,color='FFFFFF',name='Arial',size=10)
                c.fill=PatternFill('solid',start_color=HDR)
                c.alignment=ctr

    wb.save(filepath)
    print(f'\n✅ Excel saved: {filepath}')
    return filepath

def run_job(run_label='MANUAL'):
    now_ist=datetime.now(IST)
    print('\n'+'='*55)
    print(f'  🚀 BSE Bid/Ask Collector — FAST VERSION')
    print(f'  Run: {run_label}')
    print(f'  Time: {now_ist.strftime("%d-%b-%Y %H:%M:%S IST")}')
    print('='*55)
    if now_ist.weekday()>=5:
        print('  ⏸️  Weekend — skipping.')
        return
    results=collect_all_data()
    save_excel(results, run_label)
    print(f'\n  ✅ Job complete: {run_label}')

if __name__=='__main__':
    label=sys.argv[1] if len(sys.argv)>1 else 'MANUAL'
    run_job(label)
