"""Local-only web server. Public Google Drive XLSX is downloaded in memory on each page load.
Supports all 7 org columns plus dynamic year FYC columns (e.g., 2017年~2026年, 2027年...).
"""
import datetime, html, io, json, os, posixpath, re, urllib.request, urllib.error, webbrowser, zipfile
from pathlib import Path
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from xml.etree import ElementTree as ET
from collections import Counter

FILE_ID = os.environ.get('GDRIVE_FILE_ID', '').strip()
SOURCE_URLS = [
    f'https://drive.usercontent.google.com/download?id={FILE_ID}&export=download&confirm=t',
    f'https://drive.google.com/uc?export=download&id={FILE_ID}&confirm=t',
]
HTML_PATH = Path(__file__).with_name('組織圖展示.html')
NS = {'s': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
REL = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
HEADERS = [
    ('AGENT_NUMBER', '業務員代碼', '業務員編號'),
    ('職級',),
    ('姓名',),
    ('區域', '區域中心'),
    ('區部',),
    ('通訊處',),
    ('直屬主管', '直屬主管代碼'),
]
YEAR_RE = re.compile(r'^\s*(\d{4})\s*年?(?:\s*FYC)?\s*$', re.I)


def clean_text(v):
    if v is None:
        return ''
    return str(v).replace('\ufeff', '').replace('\u00a0', ' ').strip()


def normalize_id(v):
    s = clean_text(v)
    if s.upper() in ('NULL', 'NONE', 'N/A', 'NA', '-'):
        return ''
    m = re.match(r'^(\d+)\.0+$', s)
    if m:
        s = m.group(1)
    if s.isdigit():
        return s.zfill(8)
    return s


def parse_number(v):
    s = clean_text(v).replace(',', '')
    if not s or s.upper() in ('NULL', 'NONE', 'N/A', 'NA', '-'):
        return None
    try:
        num = float(s)
    except ValueError:
        return None
    if num != num:
        return None
    if num.is_integer():
        return int(num)
    return round(num, 2)


def fetch_public():
    if not FILE_ID:
        raise RuntimeError('請設定 GDRIVE_FILE_ID 環境變數，或於網頁匯入本機 Excel')
    errors = []
    for url in SOURCE_URLS:
        try:
            request = urllib.request.Request(
                url,
                headers={'User-Agent': 'Mozilla/5.0', 'Cache-Control': 'no-cache'},
            )
            with urllib.request.urlopen(request, timeout=60) as resp:
                data = resp.read(64 * 1024 * 1024 + 1)
            if len(data) > 64 * 1024 * 1024:
                raise ValueError('Excel 超過 64 MB')
            if not data.startswith(b'PK\x03\x04'):
                raise ValueError('Google 未回傳 Excel（可能不是公開下載、需登入或下載流量受限）')
            return data
        except Exception as e:
            errors.append(str(e))
    raise RuntimeError('無法取得 Google Drive 原始 Excel：' + '；'.join(errors))


def read_cell(c, shared):
    typ = c.get('t', '')
    if typ == 'inlineStr':
        return clean_text(''.join(t.text or '' for t in c.findall('.//s:t', NS)))
    v = c.find('s:v', NS)
    if v is None or v.text is None:
        return ''
    val = v.text
    if typ == 's':
        try:
            val = shared[int(val)]
        except (ValueError, IndexError):
            return ''
    return clean_text(val)


def parse_xlsx(data):
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        names = set(z.namelist())
        shared = []
        if 'xl/sharedStrings.xml' in names:
            ss = ET.fromstring(z.read('xl/sharedStrings.xml'))
            shared = [''.join(t.text or '' for t in si.findall('.//s:t', NS)) for si in ss.findall('s:si', NS)]
        w = ET.fromstring(z.read('xl/workbook.xml'))
        rels = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
        paths = {r.get('Id'): r.get('Target') for r in rels}
        for sheet in w.findall('s:sheets/s:sheet', NS):
            target = paths.get(sheet.get(REL), '')
            if not target:
                continue
            path = target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join('xl', target))
            if path not in names:
                continue
            tree = ET.fromstring(z.read(path))
            raw = []
            for row in tree.findall('s:sheetData/s:row', NS):
                cells = {}
                for c in row.findall('s:c', NS):
                    ref = c.get('r', '')
                    col = re.match(r'([A-Za-z]+)', ref)
                    if not col:
                        continue
                    cells[col.group(1).upper()] = read_cell(c, shared)
                if any(cells.values()):
                    raw.append(cells)
            for i, row in enumerate(raw[:20]):
                cols = [next((k for k, v in row.items() if v in aliases), None) for aliases in HEADERS]
                if any(x is None for x in cols):
                    continue
                year_cols = []
                for k, v in row.items():
                    if k in cols:
                        continue
                    m = YEAR_RE.match(v)
                    if m:
                        year_cols.append((m.group(1), k))
                year_cols.sort(key=lambda x: x[0], reverse=True)
                years = [y for y, _ in year_cols]

                records = []
                fyc_rows = {}
                for rec in raw[i + 1:]:
                    values = [rec.get(col, '') for col in cols]
                    if not any(values):
                        continue
                    values[0] = normalize_id(values[0])
                    values[6] = normalize_id(values[6])
                    if not values[0] or not all(values[j] for j in range(1, 6)):
                        raise ValueError(f'資料列缺少業務員代碼、職級、姓名或組織欄位：{values[:4]}')
                    records.append(values)
                    if year_cols:
                        fyc_vals = [parse_number(rec.get(k, '')) for _, k in year_cols]
                        if any(x is not None for x in fyc_vals):
                            fyc_rows[values[0]] = fyc_vals

                validate(records)
                return records, {'years': years, 'rows': fyc_rows}
    raise ValueError('找不到必要欄位：業務員代碼、職級、姓名、區域、區部、通訊處、直屬主管')


def validate(records):
    if not records:
        raise ValueError('來源沒有任何人員')
    ids = [r[0] for r in records]
    duplicates = [i for i, n in Counter(ids).items() if n > 1]
    if duplicates:
        raise ValueError(f'發現 {len(duplicates)} 個重複業務員代碼，停止更新避免誤算')
    parents = {r[0]: r[6] for r in records}
    missing = [r for r in records if r[6] and r[6] not in parents]
    if missing:
        raise ValueError(f'有 {len(missing)} 筆直屬主管無法對應，停止更新避免誤算')
    done = set()
    for ident in parents:
        seen = set()
        cur = ident
        while cur and cur not in done:
            if cur in seen:
                raise ValueError('來源具有循環主管關係，停止更新')
            seen.add(cur)
            cur = parents.get(cur, '')
        done.update(seen)
    return records


def render(records, fyc_obj):
    template = HTML_PATH.read_text(encoding='utf-8')
    now = datetime.datetime.now().astimezone().strftime('%Y-%m-%d %H:%M:%S')
    years = fyc_obj.get('years', [])
    fyc_count = len(fyc_obj.get('rows', {}))
    fyc_payload_obj = {
        'years': years,
        'rows': fyc_obj.get('rows', {}),
        'mode': 'gdrive',
        'loadedAt': now,
        'totalRows': len(records),
        'fycRows': fyc_count,
    }
    payload = json.dumps(records, ensure_ascii=False, separators=(',', ':')).replace('<', '\\u003c')
    fyc_payload = json.dumps(fyc_payload_obj, ensure_ascii=False, separators=(',', ':')).replace('<', '\\u003c')

    template, n1 = re.subn(
        r'(<script id="data" type="application/json">)[\s\S]*?(</script>)',
        lambda m: m.group(1) + payload + m.group(2),
        template,
        count=1,
    )
    if n1 != 1:
        raise ValueError('HTML 組織資料區找不到')

    template, n2 = re.subn(
        r'(<script id="fyc" type="application/json">)[\s\S]*?(</script>)',
        lambda m: m.group(1) + fyc_payload + m.group(2),
        template,
        count=1,
    )
    if n2 != 1:
        raise ValueError('HTML FYC 資料區找不到')

    yr_text = f'{years[-1]}–{years[0]} 年' if len(years) >= 2 else (f'{years[0]} 年' if years else '無年份欄位')
    status = f'已從 Google Drive 即時讀取｜{now}｜組織 {len(records):,} 筆｜FYC {fyc_count:,} / {len(records):,} 筆（{yr_text}）'
    template = re.sub(
        r'(<div class="syncstatus" id="syncstatus">)[\s\S]*?(</div>)',
        lambda m: m.group(1) + html.escape(status) + m.group(2),
        template,
        count=1,
    )
    return template.encode('utf-8')


class Handler(BaseHTTPRequestHandler):
    def log_message(self, format, *args):
        print('[sync]', format % args)

    def do_GET(self):
        if self.path.split('?')[0] != '/':
            self.send_error(404)
            return
        try:
            records, fyc_obj = parse_xlsx(fetch_public())
            data = render(records, fyc_obj)
            status = 200
        except Exception as e:
            status = 502
            data = (
                '<!doctype html><html lang="zh-Hant"><meta charset="utf-8"><title>同步失敗</title>'
                '<style>body{font:16px system-ui;margin:60px;background:#f5f7fa;color:#163249}'
                'main{max-width:700px;margin:auto;background:white;padding:30px;border-radius:12px;border:1px solid #dce5ec}'
                'a{color:#087e89;font-weight:700}</style>'
                '<main><h1>無法取得最新資料</h1><p>' + html.escape(str(e)) + '</p>'
                '<p>本頁不會自動改用舊資料，避免誤判。請確認網路及 Drive 分享設定允許任何人下載，再重新整理。</p>'
                '<p><a href="/">重新讀取 Google Drive</a></p></main></html>'
            ).encode('utf-8')
        try:
            self.send_response(status)
            self.send_header('Content-Type', 'text/html; charset=utf-8')
            self.send_header('Cache-Control', 'no-store, max-age=0')
            self.send_header('Content-Length', str(len(data)))
            self.end_headers()
            self.wfile.write(data)
        except (BrokenPipeError, ConnectionResetError):
            pass


if __name__ == '__main__':
    if not HTML_PATH.exists():
        raise SystemExit('找不到組織圖展示.html，請先將 ZIP 完整解壓縮。')
    server = ThreadingHTTPServer(('127.0.0.1', 0), Handler)
    url = 'http://127.0.0.1:' + str(server.server_port) + '/'
    print('組織圖與 2027 台積電駐廠遴選系統已啟動。')
    print('每次開啟／重新整理頁面都會讀取最新 Google Drive Excel（含歷年 FYC）。')
    print('瀏覽器網址：' + url)
    print('使用完畢可關閉這個視窗。')
    webbrowser.open(url)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        server.server_close()
