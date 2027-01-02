"""股票分析網頁：python stock_web.py（開網頁）；加 --once 只做一次排程更新。"""
import csv, datetime as dt, glob, io, json, os, shutil, sys, threading, time, webbrowser
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from functools import partial
from urllib.parse import unquote
import re
import pandas as pd, requests, yfinance as yf, twstock

DIR = os.path.dirname(os.path.abspath(__file__))
IN, OUT = os.path.join(DIR, 'dataIn.txt'), os.path.join(DIR, 'dataOut.txt')
PORT, OZ = 8765, 31.1034768
# SEC 要求查詢者附上聯絡信箱，請改成您的 email
SEC_CONTACT = os.environ.get('SEC_CONTACT', 'your@email.com')
COLS = '名稱 代號 成交價 週線價 月線價 季高價 季低價 本益比 年化EPS 毛利率 風險 績效 低估值 高估值 半年低 半年低日期 來源 更新時間 年化依據 每股淨值 BB高 BB低 BBW 季低BBW 帶寬比'.split()
LOCK, FILE_LOCK = threading.Lock(), threading.Lock()
PROGRESS = {'pct': 0}
HEAD = ['名稱', '代號', '紀錄', '基價', '買賣', '本益比', '年化EPS', '毛利率']  # 後三欄：手動值

def parse_date(s):
    """接受 26-1201，也接受舊格式 2026-12-01。"""
    try:
        return dt.datetime.strptime(s, '%y-%m%d').date()
    except ValueError:
        return dt.date.fromisoformat(s)

def short(s):
    try:
        return parse_date(s).strftime('%y-%m%d')
    except ValueError:
        return s  # 無法辨識的內容原樣保留

def backup(src=None):
    """26-1201(1)_dataIn.txt.bak：日期 + 當日第幾份。"""
    src = src or IN
    day, n = dt.date.today().strftime('%y-%m%d'), 1
    while os.path.exists(path := os.path.join(DIR, f'{day}({n})_{os.path.basename(src)}.bak')):
        n += 1
    shutil.copy(src, path)

def read_rows(path=None):
    """每列：名稱、代號、紀錄(日期)、基價、買賣。買賣不明視為買。"""
    for enc in ('utf-8-sig', 'cp950'):
        try:
            with open(path or IN, encoding=enc) as f:
                lines = f.read().splitlines()
            break
        except UnicodeDecodeError:
            continue
    else:
        raise ValueError('檔案編碼須為 UTF-8 或 Big5')
    rows = []
    for line in lines[1:]:
        c = [x.strip() for x in line.split('\t')] if '\t' in line else line.split()
        if len(c) < 2 or not c[1]:
            continue
        c = (c + [''] * 6)[:8]
        c[1] = c[1].upper()
        c[2] = short(c[2])
        c[4] = '賣' if c[4] in ('賣', '賣出', 'sell') else '買'
        rows.append(c)
    return rows

def read_input():
    return [(r[0], r[1]) for r in read_rows()]

def save_mark(code, date, price, kind, pe='', eps='', gm=''):
    manual = []
    for label, v, positive in (('本益比', pe, True), ('年化EPS', eps, False), ('毛利率', gm, True)):
        if v != '' and not ((0 if positive else float('-inf')) < float(v) < float('inf')):
            raise ValueError(label + ' 數值不正確')
        manual.append('' if v == '' else str(float(v)))
    if price != '':
        price = float(price)
        date = parse_date(date).strftime('%y-%m%d')
        if not 0 < price < float('inf'):
            raise ValueError('基價必須大於 0')
    else:
        date = ''
    with FILE_LOCK:
        rows = read_rows()
        hit = [r for r in rows if r[1] == code]
        if not hit:
            raise ValueError('dataIn.txt 找不到代號 ' + code)
        for r in hit:
            r[2:] = [date, str(price), '賣' if kind == 'sell' else '買'] + manual
        backup()
        write_rows(IN, rows)

def write_rows(path, rows):
    with open(path + '.tmp', 'w', encoding='utf-8-sig') as f:
        f.write(''.join('\t'.join(r) + '\n' for r in [HEAD] + rows))
    os.replace(path + '.tmp', path)

def xlsx_rows(content, old):
    """讀第一個工作表的 名稱、代號、紀錄、基價、買賣；手動值依名稱沿用舊 txt。"""
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(content), data_only=True)
    table = list(wb.worksheets[0].iter_rows())
    for start, cells in enumerate(table):
        head = [str(c.value or '').strip() for c in cells]
        if '名稱' in head and '代號' in head:
            break
    else:
        raise ValueError('第一個工作表找不到「名稱」「代號」標題')
    by_name = {r[0]: r for r in old}
    rows = []
    for cells in table[start + 1:]:
        cell = {k: cells[i] for i, k in enumerate(head) if i < len(cells)}
        get = lambda k: cell[k].value if k in cell and cell[k].value is not None else ''
        name, code = str(get('名稱')).strip(), get('代號')
        if not name or code == '':
            continue
        prev = by_name.get(name)
        if isinstance(code, (int, float)):  # Excel 把代號存成數字會遺失前導 0
            n, fmt = int(code), cell['代號'].number_format
            if fmt and set(fmt) == {'0'}:
                code = str(n).zfill(len(fmt))
            elif prev and prev[1].isdigit() and int(prev[1]) == n:
                code = prev[1]
            else:
                code = str(n).zfill(4 if n < 100 else 5 if n < 1000 else 0)
        code = str(code).strip().upper()
        day = get('紀錄')
        day = day.strftime('%y-%m%d') if isinstance(day, dt.date) else short(str(day).strip())
        price = str(get('基價')).replace(',', '').strip()
        if price:
            price = str(float(price))
        kind = '賣' if str(get('買賣')).strip() in ('賣', '賣出', 'sell', 'L') else '買'
        rows.append([name, code, day, price, kind] + (prev[5:8] if prev else ['', '', '']))
    if not rows:
        raise ValueError('工作表沒有股票資料')
    return rows

def import_xlsx(content):
    """由 xlsx 建立新的 dataIn.txt；目前使用中的 txt 與既有 dataIn.txt 先備份。"""
    global IN
    target = os.path.join(DIR, 'dataIn.txt')
    with LOCK, FILE_LOCK:
        source = IN if os.path.exists(IN) else target
        old = read_rows(source) if os.path.exists(source) else []
        rows = xlsx_rows(content, old)  # 解析成功才動檔案
        for path in dict.fromkeys([source, target]):
            if os.path.exists(path):
                backup(path)
        write_rows(target, rows)
        IN = target

def use_file(name, content):
    """name 空白代表改回預設 dataIn.txt；否則把匯入檔存到程式資料夾並改用它。"""
    global IN
    name = os.path.basename(name) or 'dataIn.txt'
    if content and name.lower().endswith('.xlsx'):
        return import_xlsx(content)
    path = os.path.join(DIR, name)
    with LOCK, FILE_LOCK:
        if content:
            if not name.lower().endswith('.txt') or name.lower() == 'dataout.txt' or name.startswith('.'):
                raise ValueError('請選擇 .txt 輸入檔（不可為 dataOut.txt）')
            with open(path + '.tmp', 'wb') as f:
                f.write(content)
            try:
                if not read_rows(path + '.tmp'):
                    raise ValueError('檔案內沒有可讀取的股票資料')
                if os.path.exists(path):
                    with open(path, 'rb') as f:
                        if f.read() != content:
                            backup(path)
                os.replace(path + '.tmp', path)
            finally:
                if os.path.exists(path + '.tmp'):
                    os.remove(path + '.tmp')
        elif not os.path.exists(path):
            raise ValueError('找不到 ' + name)
        IN = path

def hist(symbol, period='2y'):  # 週線 BBand 至少需 32 週
    h = yf.Ticker(symbol).history(period=period, auto_adjust=False).dropna(subset=['Close'])
    if len(h):
        h.index = h.index.tz_localize(None).normalize()
    return h

def bot_buy(cur):
    """台銀牌告：本行即期買入。被防爬蟲擋下時回傳 None。"""
    try:
        r = requests.get('https://rate.bot.com.tw/xrt/flcsv/0/day', timeout=15,
                         headers={'User-Agent': 'Mozilla/5.0'})
        for row in csv.reader(io.StringIO(r.content.decode('utf-8-sig'))):
            if row and row[0] == cur:
                return float(row[3]) or None
    except Exception:
        return None

def gold_series():
    """沿用 DownLoad.py：國際金價換算 TWD/克 × 近3個月台銀買入價比值。"""
    s = (hist('GC=F')['Close'] / OZ * hist('TWD=X')['Close']).dropna()
    files = sorted(glob.glob(os.path.join(DIR, 'GoldPassbook*.csv')))
    if not files:
        return s, '國際金價換算(未校正)'
    df = pd.read_csv(files[-1], encoding='utf-8-sig')
    df.columns = [c.strip() for c in df.columns]
    bank = pd.Series(df['本行買入價格'].values,
                     index=pd.to_datetime(df['日期'].astype(str), format='%Y%m%d'))
    bank = bank[bank.index >= pd.Timestamp.today() - pd.Timedelta(days=93)]
    ratio = (bank / s).dropna()
    if ratio.empty:
        return s, '國際金價換算(存摺檔過舊)'
    return s * ratio.mean(), '台銀比值估算'

def annual_eps(sym):
    """年化EPS = 最新年度已公布各季EPS平均 × 4。"""
    try:
        q = yf.Ticker(sym).quarterly_income_stmt
        for key in ('Diluted EPS', 'Basic EPS'):
            if key in q.index:
                s = q.loc[key].dropna()
                if len(s):
                    year = s.index.max().year
                    y = s[s.index.year == year]
                    return float(y.mean()) * 4, f'{year}年{len(y)}季'
    except Exception as e:
        print(sym, '季報擷取失敗', e)
    return None, None

def finmind(dataset, code, days):
    params = {'dataset': dataset, 'data_id': code}
    if days:
        params['start_date'] = str(dt.date.today() - dt.timedelta(days=days))
    token = os.environ.get('FINMIND_TOKEN')  # 選用：提高請求上限
    r = requests.get('https://api.finmindtrade.com/api/v4/data', params=params, timeout=30,
                     headers={'Authorization': f'Bearer {token}'} if token else {})
    j = r.json()
    if r.status_code != 200:
        raise RuntimeError(f"FinMind {r.status_code} {j.get('msg')}")
    return pd.DataFrame(j.get('data', []))

def tw_financials(code, price):
    """台股個股：回傳 (本益比, 年化EPS, 毛利率%, 說明, 每股淨值)；只有金融股回傳每股淨值。"""
    pe = eps = gm = bvps = None
    bank = False
    notes = []
    try:
        info = finmind('TaiwanStockInfo', code, None)
        bank = info['industry_category'].str.contains('金融').any()
    except Exception as e:
        bank = code.startswith(('28', '58'))  # 查不到產業別時依代號判斷
    try:
        per = finmind('TaiwanStockPER', code, 30)
        if len(per):
            v = float(per.sort_values('date')['PER'].iloc[-1])
            pe = v if v > 0 else None
            pbr = float(per.sort_values('date')['PBR'].iloc[-1])
            if bank and pbr > 0:
                bvps = price / pbr  # 每股淨值 = 股價 ÷ 股價淨值比
    except Exception as e:
        notes.append(f'本益比失敗 {e}')
    try:
        fs = finmind('TaiwanStockFinancialStatements', code, 800)
        if fs.empty:
            notes.append('查無財報')
        else:
            t = fs.pivot_table(index='date', columns='type', values='value').sort_index()
            q = t['EPS'].dropna()
            year = q.index[-1][:4]
            y = q[q.index.str.startswith(year)]
            eps = float(y.mean()) * 4
            notes.append(f'{year}年{len(y)}季')
            if pe is None and len(q) >= 4 and q.tail(4).sum() > 0:
                pe = price / float(q.tail(4).sum())
            if not bank and {'GrossProfit', 'Revenue'} <= set(t.columns):
                g = t.loc[y.index, ['GrossProfit', 'Revenue']].dropna()
                if g['Revenue'].sum():
                    gm = float(g['GrossProfit'].sum() / g['Revenue'].sum()) * 100
            if bank:
                notes.append('金融股以每股淨值計算' if bvps else '查無股價淨值比')
            elif gm is None:
                notes.append('財報無毛利項目')
    except Exception as e:
        notes.append(f'財報失敗 {e}')
    return pe, eps, gm, '；'.join(notes), bvps

def sec_json(url):
    r = requests.get(url, headers={'User-Agent': f'stock-web {SEC_CONTACT}'}, timeout=30)
    r.raise_for_status()
    return r.json()

def sec_financials(ticker):
    """SEC 10-Q/10-K：回傳 (年化EPS, 近四季EPS, 毛利率%, 說明)。"""
    ticker = ticker.replace('.', '-')
    listing = sec_json('https://www.sec.gov/files/company_tickers.json').values()
    cik = next((x['cik_str'] for x in listing if x['ticker'] == ticker), None)
    if cik is None:
        raise LookupError('SEC 查無代號')
    facts = sec_json(f'https://data.sec.gov/api/xbrl/companyfacts/CIK{cik:010d}.json')['facts']['us-gaap']

    def series(*tags):
        """{(起日, 迄日): 值}；取資料最新的標籤。"""
        best = {}
        for tag in tags:
            items = [x for unit in facts.get(tag, {}).get('units', {}).values() for x in unit
                     if x.get('start') and x.get('form', '').startswith(('10-Q', '10-K'))]
            d = {(dt.date.fromisoformat(x['start']), dt.date.fromisoformat(x['end'])): x['val']
                 for x in sorted(items, key=lambda x: x['filed'])}
            if d and (not best or max(k[1] for k in d) > max(k[1] for k in best)):
                best = d
        return best

    eps = series('EarningsPerShareDiluted', 'EarningsPerShareBasicAndDiluted', 'EarningsPerShareBasic')
    if not eps:
        raise LookupError('SEC 無 EPS 資料')
    end = max(k[1] for k in eps)
    days = lambda k: (k[1] - k[0]).days
    cur = max((k for k in eps if k[1] == end and days(k) <= 380), key=days)  # 本年累計
    n = max(1, round(days(cur) / 91.3))
    annual = eps[cur] / n * 4
    ttm = eps[cur] if n == 4 else None
    if ttm is None:  # 近四季 = 上年度全年 + 今年累計 - 上年同期累計
        fy = [v for k, v in eps.items() if days(k) > 340 and 0 <= (cur[0] - k[1]).days <= 7]
        prev = [v for k, v in eps.items() if abs((end - k[1]).days - 365) <= 10
                and abs(days(k) - days(cur)) <= 10]
        if fy and prev:
            ttm = fy[-1] + eps[cur] - prev[-1]
    gm = None
    rev = series('Revenues', 'RevenueFromContractWithCustomerExcludingAssessedTax').get(cur)
    gross = series('GrossProfit').get(cur)
    if gross is None and rev:
        cost = series('CostOfRevenue', 'CostOfGoodsAndServicesSold').get(cur)
        gross = rev - cost if cost is not None else None
    if rev and gross is not None:
        gm = gross / rev * 100
    return annual, ttm, gm, f'{end.year}年{n}季(SEC)'

def us_financials(code, sym, price, info):
    ttm = gm = None
    try:
        eps, ttm, gm, basis = sec_financials(code)
    except Exception as e:
        eps, basis = annual_eps(sym)
        if eps is None:
            basis = f'年化EPS擷取失敗(SEC: {e}；Yahoo 無季報)'
    real = info.get('trailingEps') or ttm
    pe = info.get('trailingPE') or (price / real if real and real > 0 else None)
    if gm is None and info.get('grossMargins'):
        gm = info['grossMargins'] * 100
    if eps is not None and eps <= 0:
        basis += '；年化EPS為負，不估值'
    if pe is None:
        basis += '；無本益比(近四季虧損或缺資料)'
    if gm is None:
        basis += '；無毛利率'
    return pe, eps, gm, basis

def bband(close):
    """週線 BBand(20,2)：H(2)/L(2)=MA20±2σ；BBW%=(H-L)/MA；帶寬比=最新BBW÷近13週最低BBW。"""
    w = close.resample('W-FRI').last().dropna()
    ma, sd = w.rolling(20).mean(), w.rolling(20).std(ddof=0)
    bw = (4 * sd / ma * 100).dropna()
    if bw.empty:  # 不足 20 週
        return {}
    last, low = bw.iloc[-1], bw.tail(13).min()
    return {'BB高': ma.iloc[-1] + 2 * sd.iloc[-1], 'BB低': ma.iloc[-1] - 2 * sd.iloc[-1],
            'BBW': last, '季低BBW': low, '帶寬比': last / low if low > 0 else None}

def fetch(name, code):
    info, src = {}, 'Yahoo'
    if code == 'GOD':
        close, src = gold_series()
        high = low = close
    elif code == 'USD':
        close = hist('TWD=X')['Close']
        bank = bot_buy('USD')
        src = '台銀即期買入' if bank else 'Yahoo中價(非台銀)'
        if bank:  # 歷史值按今日台銀/市場比例換算
            close = close * (bank / close.iloc[-1])
        high = low = close
    elif code == 'JPY':  # 美金匯率 ÷ 日圓匯率 = 1 美元兌多少日圓
        close = hist('JPY=X')['Close']
        usd, jpy = bot_buy('USD'), bot_buy('JPY')
        src = '台銀美金÷日圓(即期買入)' if usd and jpy else 'Yahoo美元兌日圓(非台銀)'
        if usd and jpy:
            close = close * (usd / jpy / close.iloc[-1])
        high = low = close
    else:
        if code == 'POW00':
            symbols = ['^TWII']
        elif code[0].isdigit():
            symbols = [code + '.TW', code + '.TWO']
        else:
            symbols = [code.replace('.', '-')]
        for sym in symbols:
            h = hist(sym)
            if len(h):
                break
        if len(h):
            close, high, low = h['Close'], h['High'], h['Low']
            if code != 'POW00' and not code[0].isdigit():
                try:
                    info = yf.Ticker(sym).info
                except Exception:
                    pass
        else:  # 新上市商品 Yahoo 可能無資料
            q = twstock.realtime.get(code)
            p = q['realtime']['latest_trade_price']
            if p == '-':
                p = q['realtime']['best_bid_price'][0]
            close = high = low = pd.Series([float(p)], index=[pd.Timestamp.today().normalize()])
            src = 'twstock(僅成交價)'
    price = float(close.iloc[-1])
    PROGRESS['pct'] += PROGRESS.get('half', 0)  # 單一項目過半
    full = len(close) > 1
    d = {'名稱': name, '代號': code, '成交價': price, '來源': src,
         '週線價': close.tail(5).mean() if full else None,
         '月線價': close.tail(20).mean() if full else None,
         '季高價': high.tail(63).max() if full else None,
         '季低價': low.tail(63).min() if full else None}
    d.update(bband(close))
    bvps = None
    if code[0].isdigit():
        if code.startswith('00'):
            pe = eps = gm = None
            basis = 'ETF 無公司財報，不估值'
        else:
            pe, eps, gm, basis, bvps = tw_financials(code, price)
    else:
        pe = eps = gm = basis = None
        if code not in ('POW00', 'USD', 'JPY', 'GOD'):
            pe, eps, gm, basis = us_financials(code, sym, price, info)
    d.update({'本益比': pe, '年化EPS': eps, '毛利率': gm, '年化依據': basis, '每股淨值': bvps})
    base = bvps or gm  # 金融股用每股淨值，其他用毛利率
    if pe and eps and eps > 0 and base and base > 0:
        risk = pe / base
        n = max(1, int(risk + 0.5))  # 風險值四捨五入，最小為 1
        d.update({'風險': risk, '績效': eps / (price / pe),
                  '高估值': eps * base * (n + 0.5),
                  '低估值': eps * base * (0.5 if risk < 1 else n - 0.5)})
    if code == 'POW00':
        half = low[low.index >= low.index[-1] - pd.DateOffset(months=6)]
        d['半年低'], d['半年低日期'] = half.min(), half.idxmin().strftime('%y-%m%d')
    return d

def read_out():
    if not os.path.exists(OUT):
        return {}
    with open(OUT, encoding='utf-8-sig', newline='') as f:
        # 舊檔的「現價、收盤、收價」視為成交價
            alias = {'現價', '收盤', '收盤價', '收價'}
            return {r['代號']: {'成交價' if k in alias else k: v for k, v in r.items()}
                    for r in csv.DictReader(f, delimiter='\t')}

def tw_now():
    """台灣時間字串；雲端主機多為 UTC。"""
    return dt.datetime.now(dt.timezone(dt.timedelta(hours=8))).strftime('%y-%m%d %H:%M')

def to_row(d):
    return {k: '-' if d.get(k) is None or pd.isna(d[k]) else
            round(float(d[k]), 4) if not isinstance(d[k], str) else d[k] for k in COLS}

def fetch_one(code):
    """雲端單筆：只擷取一檔並寫成 dataOut_Update.txt，不需要既有的 dataOut.txt。"""
    item = next((x for x in read_input() if x[1] == code), None)
    if item is None:
        raise SystemExit('輸入檔找不到代號 ' + code)
    d = fetch(*item)  # 失敗直接丟出例外，workflow 即為失敗
    d['更新時間'] = tw_now()
    with open(os.path.join(DIR, 'dataOut_Update.txt'), 'w', encoding='utf-8-sig', newline='') as f:
        w = csv.DictWriter(f, COLS, delimiter='\t')
        w.writeheader()
        w.writerow(to_row(d))

def update(only=None):
    with LOCK:
        old, rows, errors = read_out(), [], []
        now = tw_now()
        items = read_input()
        if only and not any(c == only for _, c in items):
            raise ValueError('輸入檔找不到代號 ' + only)
        if not old:
            only = None  # 尚無 dataOut.txt 時整份擷取
        mtime = os.path.getmtime(OUT) if only else None
        total = 1 if only else max(len(items), 1)
        PROGRESS.update(pct=0, half=50 // total)
        for i, (name, code) in enumerate(items):
            if only and code != only:
                if code in old:
                    rows.append(old[code])
                continue
            PROGRESS['pct'] = 0 if only else int(i / total * 100)
            try:
                d = fetch(name, code)
                d['更新時間'] = now
                if '失敗' in (d.get('年化依據') or ''):
                    errors.append(f"{code}: {d['年化依據']}")
                rows.append(to_row(d))
            except Exception as e:
                errors.append(f'{code}: {e}')
                if code in old:  # 失敗時保留舊資料（更新時間不變）
                    rows.append(old[code])
        if os.path.exists(OUT):
            backup(OUT)
        with open(OUT, 'w', encoding='utf-8-sig', newline='') as f:
            w = csv.DictWriter(f, COLS, delimiter='\t')
            w.writeheader()
            w.writerows(rows)
        if only:  # 保留整體更新時間，避免 17:00 排程被略過
            os.utime(OUT, (mtime, mtime))
        PROGRESS['pct'] = 100
        print(now, '更新完成', errors or '')
        return errors

def due():
    """無 dataOut.txt，或 17:00 後、今日台股有開市且尚未更新。"""
    if not os.path.exists(OUT):
        return True
    now = dt.datetime.now()
    cut = now.replace(hour=17, minute=0, second=0, microsecond=0)
    if now < cut or dt.datetime.fromtimestamp(os.path.getmtime(OUT)) >= cut:
        return False
    h = hist('^TWII', '5d')
    return len(h) > 0 and h.index[-1].date() == now.date()

def schedule():
    while True:
        try:
            if due():
                update()
        except Exception as e:
            print('排程錯誤', e)
        time.sleep(600)

ME_DIR = os.path.join(DIR, 'dataMe')

def me_files():
    """dataMe 資料夾的 txt（主檔與備份），依（日期、序號）由舊到新。"""
    found = []
    for name in os.listdir(ME_DIR) if os.path.isdir(ME_DIR) else []:
        m = re.fullmatch(r'dataMe_(?:[0-9A-Z.]+_)?(\d\d-\d{4})(?:_(\d+))?\.txt', name)
        if m:
            found.append((m[1], int(m[2] or 0), name))
    out = []
    for *_, name in sorted(found):
        with open(os.path.join(ME_DIR, name), encoding='utf-8-sig') as f:
            out.append({'name': name, 'text': f.read()})
    return out

def me_free(stem, ext):
    i = 1
    while os.path.exists(os.path.join(ME_DIR, f'{stem}_{i}.{ext}')):
        i += 1
    return f'{stem}_{i}.{ext}'

def me_save(name, content, backup=True):
    """txt 主檔：舊檔先改名為 _序號 再寫入；單股備份一律加序號；xlsx 不覆蓋。回傳檔名。"""
    main = re.fullmatch(r'dataMe_\d\d-\d{4}\.txt', name)
    one = re.fullmatch(r'dataMe_[0-9A-Z.]+_\d\d-\d{4}\.txt', name)
    book = re.fullmatch(r'dataMe_(\d{4}|\d\d-\d{4})\.xlsx', name)
    if not (main or one or book):
        raise ValueError('檔名不合法')
    os.makedirs(ME_DIR, exist_ok=True)
    stem, ext = name.rsplit('.', 1)
    with FILE_LOCK:
        final = name
        if one:
            final = me_free(stem, ext)
        elif main and os.path.exists(os.path.join(ME_DIR, name)):
            if backup:
                os.replace(os.path.join(ME_DIR, name), os.path.join(ME_DIR, me_free(stem, ext)))
        elif book and os.path.exists(os.path.join(ME_DIR, name)):
            stem = 'dataMe_' + tw_now()[:7]
            final = f'{stem}.{ext}'
            if os.path.exists(os.path.join(ME_DIR, final)):
                final = me_free(stem, ext)
        with open(os.path.join(ME_DIR, final), 'wb') as f:
            f.write(content)
    return final

def merge_data_in(pairs):
    """dataMe 的名稱、股號與 dataIn.txt 不同時：先備份，再改名或新增（不刪除、保留標註）。"""
    with LOCK, FILE_LOCK:
        rows = read_rows()
        known = {r[1]: r for r in rows}
        changed = False
        for name, code in pairs:
            name, code = str(name).strip(), str(code).strip().upper()
            if not re.fullmatch(r'[0-9A-Z.\-]{1,12}', code) or '\t' in name or '\n' in name:
                continue
            if code not in known:
                known[code] = [name or code, code, '', '', '買', '', '', '']
                rows.append(known[code])
                changed = True
            elif name and known[code][0] != name:
                known[code][0] = name
                changed = True
        if changed:
            backup(IN)
            write_rows(IN, rows)
    return changed

class Handler(SimpleHTTPRequestHandler):
    def reply(self, body, kind='application/json'):
        data = body.encode('utf-8')
        self.send_response(200)
        self.send_header('Content-Type', kind + '; charset=utf-8')
        self.end_headers()
        self.wfile.write(data)

    def do_GET(self):
        if self.path == '/dataMe':
            self.reply(json.dumps(me_files()))
        elif self.path == '/progress':
            self.reply(json.dumps({**PROGRESS, 'file': os.path.basename(IN)}))
        elif self.path == '/marks':
            self.reply(json.dumps({r[1]: r[2:] for r in read_rows()}))
        else:
            super().do_GET()

    def do_POST(self):
        if self.headers.get('X-App') == 'stock' and self.path == '/dataIn':
            try:
                pairs = json.loads(self.rfile.read(int(self.headers['Content-Length'])))
                return self.reply('1' if merge_data_in(pairs) else '0', 'text/plain')
            except Exception:
                return self.send_error(400)
        if self.headers.get('X-App') == 'stock' and self.path == '/dataMe':
            size = int(self.headers.get('Content-Length') or 0)
            if size > 10_000_000:
                return self.send_error(413)
            try:
                return self.reply(me_save(unquote(self.headers.get('X-Name', '')), self.rfile.read(size),
                                          self.headers.get('X-Backup') != '0'), 'text/plain')
            except Exception:
                return self.send_error(400)
        if self.headers.get('X-App') != 'stock' or self.path not in ('/update', '/mark', '/import'):
            return self.send_error(403)
        try:
            if self.path == '/import':
                size = int(self.headers.get('Content-Length') or 0)
                if size > 5_000_000:
                    raise ValueError('檔案過大')
                use_file(unquote(self.headers.get('X-Name', '')), self.rfile.read(size))
                errors = []
            elif self.path == '/mark':
                m = json.loads(self.rfile.read(int(self.headers['Content-Length'])))
                save_mark(m['code'], m['date'], m['price'], m['type'], m['pe'], m['eps'], m['gm'])
                errors = []
            else:
                errors = update(unquote(self.headers.get('X-Code', '')) or None)
        except Exception as e:
            errors = [str(e)]
        self.reply('\n'.join(errors), 'text/plain')

    def end_headers(self):
        self.send_header('Cache-Control', 'no-store')
        super().end_headers()

if __name__ == '__main__':
    if '--fetch' in sys.argv:  # 雲端用：只擷取、產生 dataOut.txt 後結束
        if '--code' in sys.argv:
            fetch_one(sys.argv[sys.argv.index('--code') + 1].strip().upper())
            sys.exit(0)
        start = tw_now()
        update()
        # 至少一筆本次成功才算成功（沿用的舊資料不算）
        sys.exit(0 if any(r.get('更新時間', '') >= start for r in read_out().values()) else 1)
    elif '--once' in sys.argv:
        if due():
            update()
    else:
        server = ThreadingHTTPServer(('127.0.0.1', PORT), partial(Handler, directory=DIR))
        threading.Thread(target=schedule, daemon=True).start()
        webbrowser.open(f'http://127.0.0.1:{PORT}/index.html')
        server.serve_forever()
