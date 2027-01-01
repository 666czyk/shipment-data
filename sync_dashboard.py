#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
发货库存与线路天气看板 —— 自包含同步脚本（云端/本地均可运行，年份/月份动态识别）

特点：
  1. 仅用 Python 标准库，无需 openpyxl / pandas / requests；
  2. 自己下载 OneDrive 在线表格，按表头自动识别列布局并解析当月 sheet；
  3. 自己抓取 Open-Meteo 沿线天气；
  4. 内置 HTML 模板与静态配置（线路、ETA），生成完整看板；
  5. 单文件运行：python3 sync_dashboard.py，默认输出到脚本同目录。

环境变量（可选）：
  REREAD_TAG   覆盖“数据重读”时间戳，格式如 12-12 16:30
  SHEET_YEAR   指定年份（默认取北京时间当前年）
  SHEET_MONTH  指定月份（默认取北京时间当前月）
  SHEET_NAME   指定 sheet 名（默认 f'{MONTH}月'）
  XLSX_URL     指定 xlsx 中转/直链（逗号分隔多个，优先于 OneDrive 直连）
  LOCAL_XLSX   本地 xlsx 路径（离线重渲染用）
  OUT_NAME     输出文件名
"""
import os, re, json, sys, time, zipfile, shutil, calendar, urllib.request, urllib.parse, http.cookiejar
from xml.etree import ElementTree as ET
from datetime import datetime, timezone, timedelta

WK_BJ = timezone(timedelta(hours=8))
_now_bj = datetime.now(WK_BJ)
YEAR = int(os.environ.get('SHEET_YEAR') or _now_bj.year)
MONTH = int(os.environ.get('SHEET_MONTH') or _now_bj.month)
SHEET_NAME = os.environ.get('SHEET_NAME') or f'{MONTH}月'

# ---------------- 静态配置 ----------------
# 2027 发货计划表 OneDrive 分享链接与文件 UniqueId
SHARE_URL = os.environ.get('ONEDRIVE_SHARE_URL') or 'https://1drv.ms/x/c/1601d787f719f91b/IQAPncL0V44gQqvE08OQDT2PARr_xWyfGAmATAU_MI-ha-0'
DOWNLOAD_URL = (os.environ.get('ONEDRIVE_DOWNLOAD_URL') or
                'https://onedrive.live.com/personal/1601d787f719f91b/_layouts/15/download.aspx'
                '?UniqueId=f4c29d0f-8e57-4220-abc4-d3c3900d3d8f&Translate=false')
UA = ('Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) AppleWebKit/537.36 '
      '(KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36')

CITY_GEO = {
    '乌斯太': (39.63, 106.80), '乌海': (39.65, 106.79), '银川': (38.49, 106.23),
    '中卫': (37.51, 105.19), '鄂尔多斯': (39.82, 109.99), '榆林': (38.28, 109.73),
    '延安': (36.58, 109.48), '太原': (37.87, 112.55), '石家庄': (38.04, 114.51),
    '深泽': (38.13, 115.21), '济南': (36.67, 117.12), '临沂': (35.10, 118.36),
    '潍坊': (36.71, 119.11), '徐州': (34.26, 117.18), '淮安': (33.60, 119.02),
    '郑州': (34.75, 113.62),
}
ROUTES = {
    '临沂': ['乌斯太', '乌海', '鄂尔多斯', '榆林', '太原', '石家庄', '济南', '临沂'],
    '潍坊': ['乌斯太', '鄂尔多斯', '榆林', '太原', '石家庄', '济南', '潍坊'],
    '淮安': ['乌斯太', '乌海', '银川', '延安', '郑州', '徐州', '淮安'],
    '中卫': ['乌斯太', '乌海', '银川', '中卫'],
    '深泽': ['乌斯太', '鄂尔多斯', '榆林', '太原', '石家庄', '深泽'],
}
ETA = {
    '临沂': {'km': 1399, 'drive': 18.5, 'elapsed': '36–42 小时', 'days': '约 2 天', 'eta_days': 2},
    '潍坊': {'km': 1340, 'drive': 17.6, 'elapsed': '34–40 小时', 'days': '约 2 天', 'eta_days': 2},
    '淮安': {'km': 1590, 'drive': 20.8, 'elapsed': '40–46 小时', 'days': '约 2 天', 'eta_days': 2},
    '中卫': {'km': 321, 'drive': 4.4, 'elapsed': '5–6 小时', 'days': '当天可达', 'eta_days': 0},
    '深泽': {'km': 947, 'drive': 12.5, 'elapsed': '20–24 小时', 'days': '隔夜 1 天', 'eta_days': 1},
}
# 客户 -> 目的地映射（用户确认）：茂源→潍坊，春江→淮安，博泽→深泽，金象→中卫，金朗→临沂
# 不在映射内的客户（如赫腾，备注“发物流”）单列为“物流/其他”，不算线路到达时间
CUST_DEST = {
    '茂源': '潍坊', '春江': '淮安', '博泽': '深泽', '金象': '中卫', '金朗': '临沂',
}
DEFAULT_QTY = 30  # 每个客户默认发货量（吨）。表内 C 列是总数，通常 = 客户数×30 + 备注里的特殊值

def parse_special_qty(note):
    """从备注里解析「客户名+数值+单位」的特殊发货量，返回 {客户名: 吨数}。
    支持单位：吨/t = 原值，kg/公斤 = 数值/1000。必须带单位，避免把「30号送到」的日期误当成吨数。
    例：赫腾8.25吨 -> {'赫腾':8.25}；王泽50kg -> {'王泽':0.05}
    """
    out = {}
    for m in re.finditer(r'([\u4e00-\u9fa5]{1,4}?)\s*(\d+(?:\.\d+)?)\s*(吨|公斤|kg|t(?![\u4e00-\u9fa5]))', note or ''):
        name, num, unit = m.group(1), float(m.group(2)), m.group(3)
        if unit in ('kg', '公斤'):
            num = num / 1000.0
        out[name] = num
    return out

# ---------------- 工具 ----------------
def log(*a): print('[sync]', *a, flush=True)

def now_str():
    return datetime.now(WK_BJ).strftime('%m-%d %H:%M')

def http_get(opener, url, timeout=60):
    req = urllib.request.Request(url, headers={'User-Agent': UA})
    with opener.open(req, timeout=timeout) as r:
        return r.read()

# ---------------- 1. 下载在线表格 ----------------
def download_xlsx():
    # 本地离线数据源：设置 LOCAL_XLSX 指向已下载的 xlsx 时优先使用（仅本地重渲染用；线上定时任务不设该变量）
    local_path = os.environ.get('LOCAL_XLSX', '').strip()
    if local_path and os.path.exists(local_path):
        data = open(local_path, 'rb').read()
        if data.startswith(b'PK'):
            log('使用本地 xlsx:', local_path, len(data), 'bytes')
            return data
        log('本地 xlsx 非有效文件，回退在线下载')
    # 支持多个中转地址（逗号分隔）：任一成功即可；失败自动绕缓存重试，最后回退 OneDrive 直连
    proxy_raw = os.environ.get('XLSX_URL', '').strip()
    proxies = [p.strip() for p in proxy_raw.split(',') if p.strip()]
    stamp = str(int(time.time() * 1000))
    attempts = []
    for p in proxies:
        sep = '&' if '?' in p else '?'
        attempts.append(('中转', p))
        attempts.append(('中转(绕缓存)', p + sep + '_cb=' + stamp))
    attempts.append(('直连', None))
    last_err = None
    for i, (kind, url) in enumerate(attempts, 1):
        try:
            if url:
                log(f'第{i}次下载尝试 [{kind}]:', url[:100])
                data = http_get(urllib.request.build_opener(), url, timeout=120)
            else:
                cj = http.cookiejar.CookieJar()
                opener = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(cj))
                log(f'第{i}次下载尝试 [直连]: 访问分享链接建立会话…')
                try:
                    http_get(opener, SHARE_URL, timeout=60)
                except Exception as e:
                    log('分享页访问异常（继续尝试直链）:', e)
                log('下载 xlsx…')
                # 已登录会话下 ?download=1 可直接拿到 27 年表；否则再试 download.aspx 直链
                data = b''
                for dl_url in (SHARE_URL + '?download=1', DOWNLOAD_URL):
                    try:
                        data = http_get(opener, dl_url, timeout=120)
                        if data.startswith(b'PK'):
                            break
                    except Exception as e:
                        log('直连尝试失败:', dl_url[:90], str(e)[:120])
                if not data.startswith(b'PK'):
                    log('直链返回非 xlsx，重试分享会话…')
                    cj2 = http.cookiejar.CookieJar()
                    opener2 = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(cj2))
                    http_get(opener2, SHARE_URL, timeout=60)
                    data = http_get(opener2, DOWNLOAD_URL, timeout=120)
            if not data.startswith(b'PK'):
                raise RuntimeError('返回内容不是 xlsx（前 80 字节：' + repr(data[:80]) + '）')
            log(kind + '下载成功，', len(data), 'bytes')
            return data
        except Exception as e:
            last_err = e
            log(kind + '失败:', str(e)[:200])
    raise RuntimeError('所有下载方式均失败：' + str(last_err))

# ---------------- 2. 解析当月 sheet（按表头自动识别列布局） ----------------
NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
RNS = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'

def col_of(ref):
    m = re.match(r'([A-Z]+)', ref)
    return m.group(1) if m else ''

def col_letter(n):
    s = ''
    while n > 0:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s

HEADER_KEYS = {
    'date': '日期', 'cust': '客户', 'ship': '计划发货数量',
    'cap_real': '真实产能', 'cap_plan': '计划产能', 'transfer': '调货',
    'inv_real': '真实库存', 'inv': '预计库存', 'note': '备注', 'occupied': '占库不可发',
}

def parse_sheet(xlsx_bytes):
    global YEAR, MONTH
    z = zipfile.ZipFile(__import__('io').BytesIO(xlsx_bytes))
    ss = []
    if 'xl/sharedStrings.xml' in z.namelist():
        root = ET.fromstring(z.read('xl/sharedStrings.xml'))
        for si in root.findall(NS + 'si'):
            ss.append(''.join(t.text or '' for t in si.iter(NS + 't')))
    wb = ET.fromstring(z.read('xl/workbook.xml'))
    rels = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
    relmap = {r.get('Id'): r.get('Target') for r in rels}
    sheet_file = None
    sheet_names = []
    for s in wb.find(NS + 'sheets'):
        name = s.get('name')
        sheet_names.append(name)
        if name == SHEET_NAME:
            rid = s.get(RNS + 'id')
            tgt = relmap.get(rid, '')
            sheet_file = 'xl/' + tgt.lstrip('/').replace('xl/', '', 1)
            break
    if not sheet_file or sheet_file not in z.namelist():
        raise RuntimeError(f'未找到 {SHEET_NAME} sheet（可用：{sheet_names}）')
    sh = ET.fromstring(z.read(sheet_file))
    cells = {}
    for c in sh.iter(NS + 'c'):
        ref = c.get('r'); t = c.get('t')
        v = c.find(NS + 'v'); isel = c.find(NS + 'is')
        if t == 's' and v is not None:
            val = ss[int(v.text)]
        elif t == 'inlineStr' and isel is not None:
            val = ''.join(x.text or '' for x in isel.iter(NS + 't'))
        elif v is not None:
            val = v.text
        else:
            val = ''
        cells[ref] = val

    def cell(col, row):
        return str(cells.get(f'{col}{row}', '') or '').strip()

    def num(col, row):
        s = cell(col, row)
        if not s: return None
        try: return round(float(s), 3)
        except ValueError: return None

    # 按第 2 行表头自动定位列（兼容有无「调货」列的不同月份版式）
    header = {}
    cols = [col_of(ref) for ref in cells if re.match(r'^[A-Z]+2$', ref)]
    for c in cols:
        txt = re.sub(r'\s+', '', cell(c, 2))
        for key, kw in HEADER_KEYS.items():
            if kw in txt and key not in header:
                header[key] = c
    for must in ('date', 'cust', 'ship', 'note', 'occupied'):
        if must not in header:
            raise RuntimeError(f'表头缺少必要列 {HEADER_KEYS[must]}：{header}')
    inv_col = header.get('inv') or header.get('inv_real') or 'H'
    cap_col = header.get('cap_plan') or header.get('cap_real') or 'E'
    log('表头列映射:', header)

    # 年份/月份：优先表内标题与日期行，其次当前时间
    title = cell('A', 1)
    sm = re.search(r'(\d{1,2})月', SHEET_NAME)
    if sm: MONTH = int(sm.group(1))
    ym = re.search(r'(20\d{2})', title)
    title_year = int(ym.group(1)) if ym else None
    if title_year: YEAR = title_year
    days_in_month = calendar.monthrange(YEAR, MONTH)[1]
    carry = num(inv_col, 4) or 0
    carry_note = cell(header['note'], 4)

    rows = []
    max_row = max((int(re.search(r'\d+', ref).group()) for ref in cells), default=40)
    for r in range(5, max_row + 1):
        a = cell(header['date'], r)
        m = re.search(r'(\d{4})\.(\d{1,2})\.(\d{1,2})', a)
        if not m: continue
        yr, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if mo != MONTH or not (1 <= d <= days_in_month): continue
        if yr != YEAR:
            log(f'警告：{SHEET_NAME} 第{r}行日期年份 {yr} 与标题年份 {YEAR} 不一致，按标题年份处理')
        occ_raw = cell(header['occupied'], r)
        om = re.search(r'([\d.]+)\s*吨', occ_raw)
        occ = float(om.group(1)) if om else 0
        rows.append({
            'day': d, 'date': f'{MONTH}.{d}',
            'open_inv': 0, 'inv': num(inv_col, r) or 0,
            'ship': num(header['ship'], r), 'cap': num(cap_col, r) or 0,
            'cust': cell(header['cust'], r), 'note': cell(header['note'], r),
            'occupied': occ, 'occupied_text': occ_raw,
        })
    rows.sort(key=lambda x: x['day'])
    # 当日库存 = 前一日预计库存；本月 1 日取上月结转
    for i, r in enumerate(rows):
        r['open_inv'] = round(carry if i == 0 else rows[i-1]['inv'], 3)
        r['inv'] = round(r['inv'], 3)
        r['inv_alert'] = r['inv'] < 60
        r['inv_watch'] = 60 <= r['inv'] < 65
    assert len(rows) == days_in_month, f'{YEAR}年{MONTH}月应有{days_in_month}天，实际{len(rows)}'
    log(f'解析 {YEAR}年{MONTH}月 sheet：{len(rows)} 天；期初 {carry} t')
    return rows, carry, {'year': YEAR, 'month': MONTH, 'title': title,
                         'days_in_month': days_in_month, 'carry_note': carry_note,
                         'inv_col': inv_col}

# ---------------- 3. 天气 ----------------
def desc_code(c):
    if c in (71, 73, 75, 77, 85, 86): return '雪'
    if c in (95, 96, 99): return '雷暴'
    if 51 <= c <= 67 or 80 <= c <= 82: return '雨'
    if c in (0, 1): return '晴'
    if c == 2: return '多云'
    if c == 3: return '阴'
    return str(c)

def fetch_weather(rows=None):
    names = list(CITY_GEO)
    q = urllib.parse.urlencode({
        'latitude': ','.join(str(CITY_GEO[n][0]) for n in names),
        'longitude': ','.join(str(CITY_GEO[n][1]) for n in names),
        'daily': ('weather_code,temperature_2m_max,temperature_2m_min,'
                  'precipitation_sum,snowfall_sum,precipitation_probability_max,wind_speed_10m_max'),
        'timezone': 'Asia/Shanghai', 'forecast_days': 16,
    })
    url = 'https://api.open-meteo.com/v1/forecast?' + q
    req = urllib.request.Request(url, headers={'User-Agent': UA})
    # 容错：云端网络抖动时单次请求易超时，改为最多3次重试（每次45s），全部失败才抛错
    data, last_err = None, None
    for attempt in range(1, 4):
        try:
            with urllib.request.urlopen(req, timeout=45) as r:
                data = json.load(r)
            break
        except Exception as e:
            last_err = e
            log('天气抓取第' + str(attempt) + '次失败:', str(e)[:120])
    if data is None:
        raise RuntimeError('天气抓取3次均失败：' + str(last_err))
    if isinstance(data, dict): data = [data]
    daily = [d['daily'] for d in data]
    dates = daily[0]['time']
    W = {n: d for n, d in zip(names, daily)}
    log('天气抓取成功：', len(dates), '天，', len(names), '城市')

    def weather_on(city, date):
        i = dates.index(date); d = W[city]
        return {'code': d['weather_code'][i], 'desc': desc_code(d['weather_code'][i]),
                'snow': round(d['snowfall_sum'][i] or 0, 2),
                'rain': round(d['precipitation_sum'][i] or 0, 1),
                'tmax': d['temperature_2m_max'][i], 'tmin': d['temperature_2m_min'][i]}

    def level(events):
        if any(e['snow'] >= 1.0 for e in events): return 'high'
        if any(e['snow'] > 0 or e['rain'] >= 5 for e in events): return 'mid'
        if any(e['rain'] >= 1 for e in events): return 'low'
        return 'none'

    route_days = {}
    for dest, cities in ROUTES.items():
        arr = []
        for dt in dates[:10]:
            evs = []
            for c in cities:
                w = weather_on(c, dt)
                if w['snow'] > 0 or w['rain'] >= 1.0 or w['desc'] in ('雨', '雪', '雷暴'):
                    evs.append({'city': c, **w})
            arr.append({'date': dt, 'level': level(evs), 'events': evs})
        route_days[dest] = arr

    # 关键日期动态推导（不再写死）：
    # 在实时预报窗口内，凡「沿线有雨雪」或「对应库存预警日」或「表内天气备注含雪/雨」的日期都纳入。
    # 这样每天运行，关键日期对照表会随当天预报与当天库存/备注自动变化。
    def wx_events(dt):
        return [{'city': c, **weather_on(c, dt)} for c in names
                if weather_on(c, dt)['snow'] > 0 or weather_on(c, dt)['rain'] >= 1
                or weather_on(c, dt)['desc'] in ('雨', '雪', '雷暴')]

    # 从 rows 里建「月.日 -> 该日是否预警/天气备注」映射（无前导零，如 1.17）
    day_flag = {}
    for r in (rows or []):
        d = r.get('date', '')
        if not d: continue
        alert = bool(r.get('inv_alert')) or r.get('inv', 999) < 60
        note_wx = ('雪' in r.get('note', '')) or ('雨' in r.get('note', ''))
        if alert or note_wx:
            day_flag[d] = {'alert': alert, 'note_wx': note_wx}

    key_weather = {}
    for dt in dates:                              # 只遍历实时预报窗口（从今天起）
        md = f'{int(dt[5:7])}.{int(dt[8:10])}'    # 2027-01-17 -> 1.17
        evs = wx_events(dt)
        flag = day_flag.get(md)
        if evs or flag:                           # 有雨雪，或是预警日/天气备注日
            key_weather[dt] = evs
    fetch_date = datetime.now(WK_BJ).strftime('%Y-%m-%d')
    return route_days, key_weather, dates[:16], fetch_date

# ---------------- 3.5 发货追踪（客户→目的地→到达日） ----------------
def build_shipments(rows, route_days, weather_dates, today, year=None, month=None):
    """按客户映射拆分发货行，结合 ETA 算到达日，并用实时沿线天气标注延误风险。
    口径（用户确认）：到达日 = 发运日 + 目的地ETA天数；天气恶劣只标“可能延误”，不改天数。
    数量口径：每个客户默认 DEFAULT_QTY(30t)，表内 C 列只是总数；备注里「客户名+数值+单位」
    的特殊发货量覆盖该客户的默认值或作为额外客户追加（如赫腾8.25吨、王泽50kg=0.05t）。
    未映射客户（赫腾/王泽等）单列“物流/其他”。
    """
    # 目的地 -> {日期: 风险级别}，供发运后查询沿线天气
    dest_weather = {}
    for dest, arr in route_days.items():
        dest_weather[dest] = {a['date']: a['level'] for a in arr}

    year = year or YEAR
    month = month or MONTH
    today_dt = datetime(year, month, today)

    def risk_between(dest, ship_dt, arrive_dt):
        """发运日到到达日之间（含首尾）沿线的最高雨雪风险"""
        if dest not in dest_weather: return 'none'
        lv = {'none': 0, 'low': 1, 'mid': 2, 'high': 3}
        worst = 'none'
        cur = ship_dt
        while cur <= arrive_dt:
            ds = cur.strftime('%Y-%m-%d')
            l = dest_weather[dest].get(ds, 'none')
            if lv.get(l, 0) > lv.get(worst, 0): worst = l
            cur += timedelta(days=1)
        return worst

    ships = []
    for r in rows:
        raw = r.get('cust', '') or ''
        day = r.get('day')
        qty = r.get('ship')
        note = r.get('note', '') or ''
        if not raw and not qty: continue
        clients = [c.strip() for c in re.split(r'[/、]', raw) if c.strip()]
        if not clients: clients = ['']  # 有数量无客户名
        # 每客户数量：默认30t；备注里点名的特殊值覆盖该客户，或作为额外客户追加
        special = parse_special_qty(note)
        qty_map = {c: float(DEFAULT_QTY) for c in clients if c}
        for name, val in special.items():
            qty_map[name] = val  # 覆盖（赫腾8.25吨）或追加（王泽50kg）
        # 若整行只有1个客户且无特殊值，用表内总数兜底（避免默认30与实际不符）
        if len(clients) == 1 and clients[0] and not special and qty is not None:
            qty_map[clients[0]] = float(qty)
        # 客户列表 = 原客户 + 备注里额外出现的客户（如王泽不在 B 列）
        all_clients = [c for c in clients if c] + [n for n in special if n not in clients]
        multi = len(all_clients) > 1
        ship_dt = datetime(year, month, day)
        for c in all_clients or ['']:
            my_qty = qty_map.get(c, qty)
            dest = CUST_DEST.get(c)
            if dest:
                eta_days = ETA[dest]['eta_days']
                arrive_dt = ship_dt + timedelta(days=eta_days)
                risk = risk_between(dest, ship_dt, arrive_dt)
                ships.append({
                    'day': day, 'date': r['date'], 'client': c, 'dest': dest,
                    'qty': my_qty, 'eta_days': eta_days,
                    'eta_label': ETA[dest]['days'], 'elapsed': ETA[dest]['elapsed'],
                    'arrive_day': arrive_dt.day, 'arrive_date': f'{arrive_dt.month}.{arrive_dt.day}',
                    'risk': risk, 'multi': multi, 'note': note,
                    'special': c in special, 'abnormal': risk in ('mid', 'high'),
                })
            else:
                # 未映射客户（赫腾/王泽等）：物流/其他，不算到达日
                ships.append({
                    'day': day, 'date': r['date'], 'client': c or '未署名', 'dest': '物流/其他',
                    'qty': my_qty, 'eta_days': None, 'eta_label': '—', 'elapsed': '—',
                    'arrive_day': None, 'arrive_date': '—', 'risk': 'none',
                    'multi': multi, 'note': note, 'special': c in special,
                    'abnormal': False, 'logistics': True,
                })
    # 异常（天气风险）优先置顶，其次按发运日，物流/其他排后
    ships.sort(key=lambda s: (not s['abnormal'], s['day'], s['dest'] == '物流/其他', s['dest']))
    log('发货追踪：', len(ships), '条（含多客户拆分），异常', sum(1 for s in ships if s['abnormal']), '条')
    return ships

# ---------------- 4. 图表 SVG ----------------
def build_chart(rows, today=None, month=None):
    """生成库存趋势 SVG。today（当月日号）传入后，会在曲线上标出“今天”位置：
    未来区间淡底、曲线过去实线/未来虚线、今天竖线与标签、今天数据点加环、今天刻度加粗。"""
    inv = [r['inv'] for r in rows]
    month = month or MONTH
    n_days = max(1, len(rows) - 1)
    Wd, Hd = 1000, 330
    L, R, T, B = 56, 18, 18, 42
    xmax = 170
    sx = lambda i: L + i * (Wd - L - R) / n_days
    sy = lambda v: T + (xmax - v) * (Hd - T - B) / xmax
    ti = None
    try:
        if today is not None and 1 <= int(today) <= len(rows):
            ti = int(today) - 1
    except (ValueError, TypeError):
        ti = None
    tx = sx(ti) if ti is not None else None
    p = []
    # 未来区间淡底（今天位置到右侧），让“未发生”一眼可辨
    if tx is not None and tx < Wd - R:
        p.append(f'<rect x="{tx:.1f}" y="{T}" width="{Wd-R-tx:.1f}" height="{Hd-T-B}" fill="#f8fafc"/>')
    p.append(f'<rect x="{L}" y="{sy(60):.1f}" width="{Wd-L-R:.1f}" height="{Hd-B-sy(60):.1f}" fill="#fef2f2"/>')
    for val in (0, 30, 60, 90, 120, 150):
        y = sy(val)
        p.append(f'<line x1="{L}" y1="{y:.1f}" x2="{Wd-R}" y2="{y:.1f}" stroke="#e5e7eb" stroke-width="1"/>')
        p.append(f'<text x="{L-10}" y="{y+4:.1f}" text-anchor="end" class="ax">{val}</text>')
    p.append(f'<line x1="{L}" y1="{sy(60):.1f}" x2="{Wd-R}" y2="{sy(60):.1f}" stroke="#dc2626" stroke-width="2" stroke-dasharray="7 5"/>')
    p.append(f'<text x="{Wd-R-6}" y="{sy(60)-7:.1f}" text-anchor="end" class="thr">预警线 60 吨</text>')
    pts_all = [(sx(i), sy(v)) for i, v in enumerate(inv)]
    if ti is not None:
        past = ' '.join('%.1f,%.1f' % (x, y) for x, y in pts_all[:ti+1])
        future = ' '.join('%.1f,%.1f' % (x, y) for x, y in pts_all[ti:])
        p.append(f'<polyline points="{past}" fill="none" stroke="#2563eb" stroke-width="2.8" stroke-linejoin="round"/>')
        if future:
            p.append(f'<polyline points="{future}" fill="none" stroke="#2563eb" stroke-width="2.2" stroke-linejoin="round" stroke-dasharray="7 5" opacity="0.5"/>')
    else:
        pts = ' '.join('%.1f,%.1f' % (x, y) for x, y in pts_all)
        p.append(f'<polyline points="{pts}" fill="none" stroke="#2563eb" stroke-width="2.5" stroke-linejoin="round"/>')
    for i, v in enumerate(inv):
        cls = 'dot-red' if v < 60 else ('dot-amber' if v < 65 else 'dot-blue')
        tip = f'{month}.{rows[i]["day"]} 预计库存 {v:.2f} 吨' + (' · 低库存预警' if v < 60 else (' · 临界' if v < 65 else ''))
        p.append(f'<circle cx="{sx(i):.1f}" cy="{sy(v):.1f}" r="{5 if cls!="dot-blue" else 3}" class="{cls}"><title>{tip}</title></circle>')
        if i == ti:
            p.append(f'<circle cx="{sx(i):.1f}" cy="{sy(v):.1f}" r="9" fill="none" stroke="#2563eb" stroke-width="2" opacity="0.45"><title>今天 {month}.{today}</title></circle>')
        if rows[i]['day'] % 3 == 0 or rows[i]['day'] == 1 or i == ti:
            day_style = ' style="font-weight:700;fill:#2563eb"' if i == ti else ''
            p.append(f'<text x="{sx(i):.1f}" y="{Hd-14}" text-anchor="middle" class="ax"{day_style}>{rows[i]["day"]}</text>')
    # “今天”竖线与顶部标签（置于最上层，最醒目）
    if tx is not None:
        p.append(f'<line x1="{tx:.1f}" y1="{T}" x2="{tx:.1f}" y2="{Hd-B}" stroke="#2563eb" stroke-width="2" stroke-dasharray="5 4"/>')
        label = f'今天 {month}.{today}'
        tw = 68
        lx = max(tw / 2 + 2, min(Wd - tw / 2 - 2, tx))
        p.append(f'<rect x="{lx-tw/2:.1f}" y="2" width="{tw}" height="15" rx="7" fill="#2563eb"/>')
        p.append(f'<text x="{lx:.1f}" y="13" text-anchor="middle" fill="#ffffff" font-size="10.5" font-weight="600">{label}</text>')
    return ''.join(p)

# ---------------- 5. 渲染 ----------------
def localize_template(template, meta):
    """把模板里的示例文案（2026年12月）替换为当前表对应的年份/月份。"""
    y, m, pm, dim = meta['year'], meta['month'], meta['prev_month'], meta['days_in_month']
    reps = [
        ('2026年12月', f'{y}年{m}月'),
        ('2026 年 12 月', f'{y} 年 {m} 月'),
        ('2026发货计划表.xlsx', f'{y}发货计划表.xlsx'),
        ('12月', f'{m}月'),
        ('12.01 – 12.31', f'{m:02d}.01 – {m:02d}.{dim:02d}'),
        ('11月结转', f'{pm}月结转'),
        ('11 月结转', f'{pm} 月结转'),
        ('12.1 当日库存', f'{m}.1 当日库存'),
        ("const dstr = '12.'+r.day;", 'const dstr = meta.month + "." + r.day;'),
        ('2026', str(y)),
    ]
    for a, b in reps:
        template = template.replace(a, b)
    return template

def render(template, data, chart, meta=None):
    reread = os.environ.get('REREAD_TAG') or now_str()
    data = dict(data)
    meta = dict(meta or {})
    try:
        snap_day = int(os.environ.get('SNAPSHOT_DAY') or datetime.now(WK_BJ).day)
    except ValueError:
        snap_day = 1
    snap_day = max(1, min(meta.get('days_in_month', 31), snap_day))
    meta.update({'reread': reread, 'weather_date': data.pop('_weather_date'),
                 'carry_open': data.pop('_carry'), 'today': snap_day})
    data['meta'] = meta
    template = localize_template(template, meta)
    out = template.replace('__DATA__', json.dumps(data, ensure_ascii=False)).replace('__CHART__', chart)
    return out

def main():
    here = os.path.dirname(os.path.abspath(__file__))
    tpl_path = os.path.join(here, 'cloud_template.html')
    if not os.path.exists(tpl_path):
        raise SystemExit(f'缺少模板文件: {tpl_path}')
    template = open(tpl_path, encoding='utf-8').read()

    xlsx = download_xlsx()
    rows, carry, sheet_meta = parse_sheet(xlsx)
    route_days, key_weather, weather_dates, fetch_date = fetch_weather(rows)
    # 与 render 同逻辑确定今日快照日号（未设 SNAPSHOT_DAY 时取北京时间当天）
    try:
        today = int(os.environ.get('SNAPSHOT_DAY') or datetime.now(WK_BJ).day)
    except ValueError:
        today = 1
    today = max(1, min(sheet_meta['days_in_month'], today))
    shipments = build_shipments(rows, route_days, weather_dates, today,
                                sheet_meta['year'], sheet_meta['month'])

    carry_note = sheet_meta.get('carry_note') or ''
    cm = re.search(r'(\d+(?:\.\d+)?)\s*吨', carry_note)
    prior_text = (f'{carry_note}（上月结余行，不归属{sheet_meta["month"]}月具体日期）'
                  if carry_note else f'上月结余行（不归属{sheet_meta["month"]}月具体日期）')
    data = {
        'rows': rows, 'routes': ROUTES, 'route_days': route_days,
        'key_weather': key_weather, 'weather_dates': weather_dates, 'eta': ETA,
        'cust_dest': CUST_DEST, 'shipments': shipments,
        'occupancy': {'prior_carry': float(cm.group(1)) if cm else 30,
                      'prior_text': prior_text},
        '_carry': carry, '_weather_date': fetch_date,
    }
    chart = build_chart(rows, today, sheet_meta['month'])
    sheet_meta['prev_month'] = sheet_meta['month'] - 1 or 12
    out = render(template, data, chart, sheet_meta)

    out_name = os.environ.get('OUT_NAME') or f'{sheet_meta["month"]}月发货库存与线路天气看板.html'
    out_path = os.path.join(here, out_name)
    open(out_path, 'w', encoding='utf-8').write(out)
    log('已生成:', out_path, len(out), 'bytes')

    # 如果同目录存在 dashboard-share，则同步发布副本（可选）
    share_dir = os.environ.get('SHARE_DIR') or ''
    if share_dir and os.path.isdir(share_dir):
        analytics = '<script async src="https://cdn.jsdelivr.net/npm/@tencent-ai/workbuddy-analytics@latest/lib/analytics.global.js"></script>\n'
        s = out.replace('</title>\n', '</title>\n' + analytics, 1) if analytics not in out else out
        open(os.path.join(share_dir, 'index.html'), 'w', encoding='utf-8').write(s)
        log('已同步发布副本:', share_dir)

if __name__ == '__main__':
    main()
