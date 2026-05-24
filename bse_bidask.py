"""
BSE Bid/Ask Collector — GitHub Actions Edition
"""

import requests
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import pytz
import os
import io
import zipfile
import csv
from datetime import datetime, timedelta
import time as _time
import sys

IST         = pytz.timezone('Asia/Kolkata')
# GitHub Actions runner home is /home/runner
SAVE_FOLDER = os.path.join(os.path.expanduser('~'), 'BSE_Data')
os.makedirs(SAVE_FOLDER, exist_ok=True)

HEADERS = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36',
    'Referer':    'https://www.bseindia.com/',
    'Accept':     'application/json, text/plain, */*',
    'Accept-Language': 'en-US,en;q=0.9',
    'Origin':     'https://www.bseindia.com',
    'Connection': 'keep-alive',
}

def get_all_bse_codes():
    print('\n📥 Downloading BSE stock list...')
    now = datetime.now(IST)
    for days_back in range(0, 7):
        day = now - timedelta(days=days_back)
        if day.weekday() >= 5:
            continue
        date_str = day.strftime('%d%m%y')
        url = f'https://www.bseindia.com/download/BhavCopy/Equity/EQ{date_str}_CSV.ZIP'
        try:
            r = requests.get(url, headers=HEADERS, timeout=30)
            if r.status_code == 200:
                z = zipfile.ZipFile(io.BytesIO(r.content))
                csv_name = z.namelist()[0]
                with z.open(csv_name) as f:
                    reader = csv.DictReader(io.TextIOWrapper(f, encoding='utf-8'))
                    codes = []
                    for row in reader:
                        code  = row.get('SC_CODE',  row.get('Code',  '')).strip()
                        name  = row.get('SC_NAME',  row.get('Name',  '')).strip()
                        group = row.get('SC_GROUP', row.get('Group', '')).strip()
                        if code:
                            codes.append({'code': code, 'name': name, 'group': group})
                print(f'  ✅ Got {len(codes)} stocks from Bhavcopy ({day.strftime("%d-%b-%Y")})')
                return codes
        except Exception as e:
            print(f'  ⚠️  {date_str} failed: {e}')
    print('  ⚠️  Using fallback stock list')
    return get_fallback_codes()

def get_fallback_codes():
    return [
        {'code': '500325', 'name': 'RELIANCE',   'group': 'A'},
        {'code': '532540', 'name': 'TCS',         'group': 'A'},
        {'code': '500180', 'name': 'HDFCBANK',    'group': 'A'},
        {'code': '500209', 'name': 'INFOSYS',     'group': 'A'},
        {'code': '500112', 'name': 'SBIN',        'group': 'A'},
        {'code': '532921', 'name': 'ADANIPORTS',  'group': 'A'},
        {'code': '500820', 'name': 'ASIANPAINT',  'group': 'A'},
        {'code': '532215', 'name': 'AXISBANK',    'group': 'A'},
        {'code': '500034', 'name': 'BAJFINANCE',  'group': 'A'},
        {'code': '532978', 'name': 'BAJAJFINSV',  'group': 'A'},
    ]

def fetch_bid_ask(scrip_code):
    url = (
        f'https://api.bseindia.com/RealTimeBseIndiaAPI/api/MarketDepth/w'
        f'?flag=&quotetype=EQ&scripcode={scrip_code}&name='
    )
    try:
        r = requests.get(url, headers=HEADERS, timeout=8)
        if r.status_code != 200:
            return None
        d = r.json()
        total_bid = d.get('TotalBQty',   d.get('TotalBuyQty',  '--'))
        total_ask = d.get('TotalSQty',   d.get('TotalSellQty', '--'))
        def clean(v):
            if v in ('--', '', None, '0'): return 0
            try: return int(str(v).replace(',', ''))
            except: return 0
        tb = clean(total_bid)
        ta = clean(total_ask)
        ratio = round(tb / ta, 2) if ta > 0 else 0
        return {'total_bid': tb, 'total_ask': ta, 'ratio': ratio,
                'best_bid': d.get('BPrice1', '--'), 'best_ask': d.get('SPrice1', '--')}
    except:
        return None

def collect_all_data():
    stocks = get_all_bse_codes()
    total, results, errors = len(stocks), [], 0
    print(f'\n🔄 Fetching Bid/Ask for {total} stocks...\n')
    for i, stock in enumerate(stocks):
        code, name, group = stock['code'], stock['name'], stock['group']
        data = fetch_bid_ask(code)
        if data:
            results.append({'scrip_code': code, 'name': name, 'group': group,
                'total_bid': data['total_bid'], 'total_ask': data['total_ask'],
                'ratio': data['ratio'], 'best_bid': data['best_bid'],
                'best_ask': data['best_ask'],
                'timestamp': datetime.now(IST).strftime('%H:%M:%S')})
        else:
            errors += 1
            results.append({'scrip_code': code, 'name': name, 'group': group,
                'total_bid': 0, 'total_ask': 0, 'ratio': 0,
                'best_bid': '--', 'best_ask': '--',
                'timestamp': datetime.now(IST).strftime('%H:%M:%S')})
        if (i + 1) % 100 == 0:
            print(f'  ✅ {i+1}/{total} ({round((i+1)/total*100,1)}%) | Errors: {errors}')
        _time.sleep(0.3)
    print(f'\n  ✅ Done: {len(results)} stocks | Errors: {errors}')
    return results

def save_excel(results, run_label):
    now_ist  = datetime.now(IST)
    filename = f'BSE_BidAsk_{now_ist.strftime("%Y%m%d")}_{run_label}.xlsx'
    filepath = os.path.join(SAVE_FOLDER, filename)
    wb = openpyxl.Workbook()
    now_str = now_ist.strftime('%d-%b-%Y  %H:%M:%S IST')
    BID_CLR='E2EFDA'; ASK_CLR='FCE4D6'; HDR_CLR='1F4E79'
    TITLE_CLR='D6E4F0'; TOT_CLR='FFF2CC'; UP_CLR='C6EFCE'
    th=Side(style='thin'); border=Border(left=th,right=th,top=th,bottom=th)
    center=Alignment(horizontal='center',vertical='center')
    def hdr(ws,row,col,text):
        c=ws.cell(row=row,column=col,value=text)
        c.font=Font(bold=True,color='FFFFFF',size=10,name='Arial')
        c.fill=PatternFill('solid',start_color=HDR_CLR)
        c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True)
        c.border=border; return c
    def dc(ws,row,col,val,bg=None,bold=False,num_fmt=None):
        c=ws.cell(row=row,column=col,value=val)
        c.font=Font(name='Arial',size=9,bold=bold)
        c.alignment=center; c.border=border
        if bg: c.fill=PatternFill('solid',start_color=bg)
        if num_fmt: c.number_format=num_fmt
        return c

    ws1=wb.active; ws1.title='All BSE Stocks'
    ws1.merge_cells('A1:I1'); t=ws1['A1']
    t.value=f'BSE All Stocks — Bid & Ask Snapshot  |  {now_str}  |  Run: {run_label}'
    t.font=Font(bold=True,size=12,color=HDR_CLR,name='Arial')
    t.alignment=Alignment(horizontal='center',vertical='center')
    t.fill=PatternFill('solid',start_color=TITLE_CLR)
    for c,h in enumerate(['BSE Code','Stock Name','Group','Total Bid Qty','Total Ask Qty','Bid/Ask Ratio','Best Bid (₹)','Best Ask (₹)','Time'],1): hdr(ws1,2,c,h)
    for ri,d in enumerate(results,3):
        ratio=d['ratio']; ratio_bg=UP_CLR if ratio>=1.5 else (BID_CLR if ratio>=1 else ASK_CLR)
        dc(ws1,ri,1,d['scrip_code']); dc(ws1,ri,2,d['name']); dc(ws1,ri,3,d['group'])
        dc(ws1,ri,4,d['total_bid'],bg=BID_CLR,bold=True,num_fmt='#,##0')
        dc(ws1,ri,5,d['total_ask'],bg=ASK_CLR,bold=True,num_fmt='#,##0')
        dc(ws1,ri,6,ratio,bg=ratio_bg,bold=True,num_fmt='0.00')
        dc(ws1,ri,7,d['best_bid']); dc(ws1,ri,8,d['best_ask']); dc(ws1,ri,9,d['timestamp'])
    for i,w in enumerate([10,20,8,15,15,12,13,13,10],1): ws1.column_dimensions[get_column_letter(i)].width=w
    ws1.freeze_panes='A3'; ws1.auto_filter.ref=f'A2:{get_column_letter(9)}2'

    high_bid=sorted([d for d in results if d['ratio']>=1.5],key=lambda x:x['ratio'],reverse=True)
    high_ask=sorted([d for d in results if 0<d['ratio']<0.67],key=lambda x:x['ratio'])
    h2=['Rank','BSE Code','Stock Name','Group','Total Bid Qty','Total Ask Qty','Bid/Ask Ratio','Best Bid (₹)','Best Ask (₹)']

    ws2=wb.create_sheet('High Bid Pressure')
    ws2.merge_cells('A1:I1'); t2=ws2['A1']
    t2.value=f'High Buying Pressure (Bid/Ask ≥ 1.5)  |  {now_str}  |  Total: {len(high_bid)}'
    t2.font=Font(bold=True,size=12,color=HDR_CLR,name='Arial')
    t2.alignment=Alignment(horizontal='center',vertical='center')
    t2.fill=PatternFill('solid',start_color=TITLE_CLR)
    for c,h in enumerate(h2,1): hdr(ws2,2,c,h)
    for ri,d in enumerate(high_bid,3):
        dc(ws2,ri,1,ri-2); dc(ws2,ri,2,d['scrip_code']); dc(ws2,ri,3,d['name']); dc(ws2,ri,4,d['group'])
        dc(ws2,ri,5,d['total_bid'],bg=BID_CLR,bold=True,num_fmt='#,##0')
        dc(ws2,ri,6,d['total_ask'],bg=ASK_CLR,bold=True,num_fmt='#,##0')
        dc(ws2,ri,7,d['ratio'],bg=UP_CLR,bold=True,num_fmt='0.00')
        dc(ws2,ri,8,d['best_bid']); dc(ws2,ri,9,d['best_ask'])
    ws2.freeze_panes='A3'

    ws3=wb.create_sheet('High Ask Pressure')
    ws3.merge_cells('A1:I1'); t3=ws3['A1']
    t3.value=f'High Selling Pressure (Bid/Ask < 0.67)  |  {now_str}  |  Total: {len(high_ask)}'
    t3.font=Font(bold=True,size=12,color=HDR_CLR,name='Arial')
    t3.alignment=Alignment(horizontal='center',vertical='center')
    t3.fill=PatternFill('solid',start_color='FCE4D6')
    for c,h in enumerate(h2,1): hdr(ws3,2,c,h)
    for ri,d in enumerate(high_ask,3):
        dc(ws3,ri,1,ri-2); dc(ws3,ri,2,d['scrip_code']); dc(ws3,ri,3,d['name']); dc(ws3,ri,4,d['group'])
        dc(ws3,ri,5,d['total_bid'],bg=BID_CLR,bold=True,num_fmt='#,##0')
        dc(ws3,ri,6,d['total_ask'],bg=ASK_CLR,bold=True,num_fmt='#,##0')
        dc(ws3,ri,7,d['ratio'],bg=ASK_CLR,bold=True,num_fmt='0.00')
        dc(ws3,ri,8,d['best_bid']); dc(ws3,ri,9,d['best_ask'])
    ws3.freeze_panes='A3'

    ws4=wb.create_sheet('Summary')
    ws4.column_dimensions['A'].width=35; ws4.column_dimensions['B'].width=22
    ws4.merge_cells('A1:B1'); s=ws4['A1']
    s.value=f'Market Summary  |  {now_str}'
    s.font=Font(bold=True,size=12,color=HDR_CLR,name='Arial')
    s.alignment=Alignment(horizontal='center',vertical='center')
    s.fill=PatternFill('solid',start_color=TITLE_CLR)
    total_bid_all=sum(d['total_bid'] for d in results)
    total_ask_all=sum(d['total_ask'] for d in results)
    mkt_ratio=round(total_bid_all/total_ask_all,2) if total_ask_all>0 else 0
    sentiment='Bullish 📈' if mkt_ratio>1 else 'Bearish 📉'
    summary_rows=[
        ('COLLECTION INFO',''),('Run Label',run_label),('Snapshot Time',now_str),
        ('Total BSE Stocks',f'{len(results):,}'),
        ('Stocks With Live Data',f'{len([d for d in results if d["total_bid"]>0 or d["total_ask"]>0]):,}'),
        ('',''),('MARKET DEPTH TOTALS',''),
        ('Total Bid Qty (All)',f'{total_bid_all:,}'),('Total Ask Qty (All)',f'{total_ask_all:,}'),
        ('Overall Bid/Ask Ratio',f'{mkt_ratio}'),('Market Sentiment',sentiment),
        ('',''),('PRESSURE ANALYSIS',''),
        ('High Bid Pressure Stocks (≥1.5x)',f'{len(high_bid):,}'),
        ('High Ask Pressure Stocks (<0.67x)',f'{len(high_ask):,}'),
    ]
    for ri,(label,val) in enumerate(summary_rows,2):
        cl=ws4.cell(row=ri,column=1,value=label); cv=ws4.cell(row=ri,column=2,value=val)
        cl.font=Font(name='Arial',size=10); cv.font=Font(name='Arial',size=10,bold=True)
        cl.border=border; cv.border=border
        cv.alignment=Alignment(horizontal='center',vertical='center')
        if label in ('COLLECTION INFO','MARKET DEPTH TOTALS','PRESSURE ANALYSIS'):
            for c in [cl,cv]:
                c.font=Font(bold=True,color='FFFFFF',name='Arial',size=10)
                c.fill=PatternFill('solid',start_color=HDR_CLR)
                c.alignment=Alignment(horizontal='center',vertical='center')

    wb.save(filepath)
    print(f'\n✅ Excel saved: {filepath}')
    return filepath

def run_job(run_label='MANUAL', skip_weekend_check=False):
    now_ist = datetime.now(IST)
    print('\n' + '='*55)
    print(f'  🚀 BSE Bid/Ask Collection Started')
    print(f'  Run: {run_label}')
    print(f'  Time: {now_ist.strftime("%d-%b-%Y %H:%M:%S IST")}')
    print(f'  Save folder: {SAVE_FOLDER}')
    print('='*55)
    if not skip_weekend_check and now_ist.weekday() >= 5:
        print('  ⏸️  Weekend — market closed. Skipping.')
        return
    results = collect_all_data()
    save_excel(results, run_label)
    print(f'\n  ✅ Job complete: {run_label}')

if __name__ == '__main__':
    label = sys.argv[1] if len(sys.argv) > 1 else 'MANUAL'
    # Pass FORCE as second argument to skip weekend check
    force = len(sys.argv) > 2 and sys.argv[2] == 'FORCE'
    run_job(label, skip_weekend_check=force)
