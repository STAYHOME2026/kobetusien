#!/usr/bin/env python3
"""
STAYHOME 個別支援計画 Web生成システム
標準ライブラリ + openpyxl + pdf2image のみで動作

起動方法: python3 app.py  （または start.py をダブルクリック）
アクセス: http://localhost:5050
"""
import json, os, sys, glob, shutil, cgi, io, base64, uuid, re, hashlib, secrets, time
from http.server import HTTPServer, BaseHTTPRequestHandler
from urllib.parse import urlparse, parse_qs
from datetime import date, timedelta
import openpyxl

# ─── パス設定（相対パス：このスクリプトの親フォルダを基準）─────────────
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
BASE_DIR   = os.path.normpath(os.path.join(SCRIPT_DIR, '..'))   # R7年度旧個別支援計画/

UPLOAD_DIR = os.path.join(SCRIPT_DIR, '_uploads')
OUTPUT_DIR = os.path.join(SCRIPT_DIR, '_outputs')
PORT = 5050

GH_FOLDERS = {
    '嵯峨嵐山':     os.path.join(BASE_DIR, '嵯峨嵐山'),
    '伏見稲荷駅前': os.path.join(BASE_DIR, '伏見稲荷駅前'),
    '千本北山':     os.path.join(BASE_DIR, '千本北山'),
}

os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)

# ─── パスワード認証設定 ───────────────────────────────────────────
# パスワードを変更する場合はここを編集してください
AUTH_PASSWORD = 'stayhome2025'
# セッション有効期限（秒）: 8時間
SESSION_EXPIRE = 8 * 60 * 60
# セッション管理（メモリ内: {token: expire_timestamp}）
_sessions: dict = {}

def new_session_token() -> str:
    token = secrets.token_hex(24)
    _sessions[token] = time.time() + SESSION_EXPIRE
    return token

def is_valid_session(token: str) -> bool:
    if not token: return False
    exp = _sessions.get(token)
    if exp is None: return False
    if time.time() > exp:
        del _sessions[token]; return False
    return True

def get_cookie_token(headers) -> str:
    raw = headers.get('Cookie', '')
    for part in raw.split(';'):
        part = part.strip()
        if part.startswith('sh_token='):
            return part[len('sh_token='):]
    return ''

# ─── 期間計算 ─────────────────────────────────────────────────

def last_day_of_month(y, m):
    if m == 12: return date(y+1, 1, 1) - timedelta(days=1)
    return date(y, m+1, 1) - timedelta(days=1)

def next_half_year_end(d):
    """入居日から見た次の暦末（2月末 or 8月末）"""
    if d.month <= 2:   return last_day_of_month(d.year, 2)
    elif d.month <= 8: return last_day_of_month(d.year, 8)
    else:              return last_day_of_month(d.year + 1, 2)

def calc_periods(entry: date, exit_d: date):
    periods = []
    s = entry
    while s <= exit_d:
        e = min(next_half_year_end(s), exit_d)
        periods.append({'start': s.isoformat(), 'end': e.isoformat()})
        if e >= exit_d: break
        s = e + timedelta(days=1)
    return periods

# ─── テンプレートファイル選択 ────────────────────────────────

def find_template(gh_name):
    folder = GH_FOLDERS.get(gh_name, '')
    if not folder or not os.path.isdir(folder):
        return None, f'フォルダが見つかりません: {folder}'
    files = glob.glob(os.path.join(folder, '*.xlsx'))
    if not files:
        return None, f'xlsxファイルがありません: {folder}'
    # _backup を優先、なければ最もシート数が多い（=8期揃っている）ファイルを選択
    def sheet_count(f):
        try: return len(openpyxl.load_workbook(f, read_only=True).sheetnames)
        except: return 0
    backups = [f for f in files if 'backup' in os.path.basename(f).lower()]
    if backups:
        return backups[0], None
    # シート数最大のファイルを使う（最も期が揃っているもの）
    best = max(files, key=sheet_count)
    return best, None

# ─── Excelジェネレーター ──────────────────────────────────────

def reiwa(y): return y - 2018
weekdays_ja = ['（月）','（火）','（水）','（木）','（金）','（土）','（日）']
def weekday_str(d): return weekdays_ja[d.weekday()]

def period_str(s, e):
    return f'R{reiwa(s.year)}年{s.month}月{s.day}日\n～\nR{reiwa(e.year)}年{e.month}月{e.day}日'

def month_count(s, e):
    return (e.year - s.year) * 12 + e.month - s.month + 1

def sc(ws, row, col, val):
    try: ws.cell(row=row, column=col).value = val
    except AttributeError: pass

# 全角括弧を含むシート名を正規化する
def normalize_sheetname(name: str) -> str:
    """
    '個別支援計画書 （2)' → '個別支援計画書 (2)'
    '個別支援計画書 (6）' → '個別支援計画書 (6)'
    など全角括弧を半角に統一
    """
    return name.replace('\uff08', '(').replace('\uff09', ')')

def normalize_wb_sheetnames(wb):
    """ワークブック内のシート名を全て正規化する"""
    for ws in wb.worksheets:
        norm = normalize_sheetname(ws.title)
        if norm != ws.title:
            ws.title = norm

# テンプレートが持っている期のシート一覧を取得
def get_template_sheet_map(wb):
    """
    戻り値: {
      'plan':  ['個別支援計画書', '個別支援計画書 (2)', ...],
      'draft': ['個別支援計画案', '個別支援計画案 (2)', ...],
      'mon':   ['モニタリング',   'モニタリング (2)',   ...],
      'kaigi': ['ケース会議(事業所内)', 'ケース会議(事業所内) (2)', ...],
    }
    """
    names = wb.sheetnames
    result = {'plan': [], 'draft': [], 'mon': [], 'kaigi': []}
    for n in names:
        if n == '個別支援計画書' or re.match(r'個別支援計画書 \(\d+\)', n):
            result['plan'].append(n)
        elif n == '個別支援計画案' or re.match(r'個別支援計画案 \(\d+\)', n):
            result['draft'].append(n)
        elif n == 'モニタリング' or re.match(r'モニタリング \(\d+\)', n):
            result['mon'].append(n)
        elif n == 'ケース会議(事業所内)' or re.match(r'ケース会議\(事業所内\) \(\d+\)', n):
            result['kaigi'].append(n)
    # 番号順ソート（①=base, ②=(2), ③=(3) ...）
    def sort_key(n):
        m = re.search(r'\((\d+)\)', n)
        return int(m.group(1)) if m else 1
    for k in result:
        result[k].sort(key=sort_key)
    return result

def ensure_period_sheets(wb, n, template_map):
    """
    n期分のシートが存在することを保証する。
    不足している場合は基底シートからコピーして追加。
    戻り値: {type: [sheet_name for each period]}
    """
    bases = {
        'plan':  '個別支援計画書',
        'draft': '個別支援計画案',
        'mon':   'モニタリング',
        'kaigi': 'ケース会議(事業所内)',
    }
    suffixes = [''] + [f' ({i})' for i in range(2, n+1)]  # '', ' (2)', ' (3)', ...
    result = {}
    for key, base in bases.items():
        existing = template_map[key]  # 正規化済みシート名リスト
        names_needed = [base + suffixes[i] for i in range(n)]
        result[key] = []
        for i, name in enumerate(names_needed):
            if name in wb.sheetnames:
                result[key].append(name)
            elif i < len(existing):
                # テンプレートにあるが名前が違う場合は rename
                old_name = existing[i]
                if old_name in wb.sheetnames and old_name != name:
                    wb[old_name].title = name
                result[key].append(name)
            else:
                # 新規コピー
                new_ws = wb.copy_worksheet(wb[base])
                new_ws.title = name
                result[key].append(name)
                print(f'  コピー: {name}')
    return result

def clear_period_sheets_beyond(wb, n, template_map):
    """
    n期より多い期のシートデータを空白にする（テンプレート人物の残データを消す）
    """
    clear_rows = {
        'plan':  [(3,1),(6,1),(9,1),(13,1),(16,4),(18,4),(18,19),(20,4),(21,19),
                  (22,4),(24,4),(24,19),(26,4),(27,19),(28,4),(30,4),(30,19),
                  (32,4),(33,19),(35,1),(50,6),(50,8),(50,10),(51,12),(55,6),(55,8),(55,10),(55,12)],
        'draft': [(3,1),(6,1),(9,1),(13,1),(16,4),(18,4),(18,19),(20,4),(21,19),
                  (22,4),(24,4),(24,19),(26,4),(27,19),(28,4),(30,4),(30,19),
                  (32,4),(33,19),(35,1),(50,6),(50,8),(50,10),(51,12)],
        'mon':   [(4,1),(6,1),(9,2),(9,10),(9,12),(9,20),(15,2),(15,10),(15,12),(15,20),
                  (21,2),(21,10),(21,12),(21,20),(30,2),(30,20),(39,7),(39,9),(39,11),(39,14)],
        'kaigi': [(4,1),(6,6),(6,8),(6,10),(6,12),(7,4),(8,4),(8,13),(9,4),(9,13),(10,4),(10,13),
                  (13,1),(13,4),(13,13),(20,1),(20,4),(20,13),(27,1),(27,4),(27,13),
                  (35,1),(42,7),(42,9),(42,11),(42,17)],
    }
    for key in ('plan', 'draft', 'mon', 'kaigi'):
        existing = template_map[key]
        for i in range(n, len(existing)):
            sheet_name = existing[i]
            if sheet_name not in wb.sheetnames:
                continue
            ws = wb[sheet_name]
            for (row, col) in clear_rows.get(key, []):
                sc(ws, row, col, None)

def write_period_data(wb, sheet_names_map, periods, raw_periods, gh_name, person_name, staff, honin, kazoku, hoshin):
    """全期分のデータをシートに書き込む"""
    gh_header  = (f'入居GH名：{gh_name}\u3000\u3000\u3000\u3000\u3000'
                  f'／\u3000利用者名：{person_name}\u3000\u3000\u3000\u3000\u3000\u3000\u3000様')
    mon_header = f'入居GH名：STAYHOME\u3000{gh_name}\u3000／\u3000利用者名：{person_name}\u3000様'
    num = '①②③④⑤⑥⑦⑧⑨⑩'

    for i, (p_data, (s, e)) in enumerate(zip(raw_periods, periods)):
        pl = p_data.get('plan', {})
        mo = p_data.get('monitoring', {})
        ka = p_data.get('meeting', {})

        # ── 個別支援計画書 ──────────────────────────
        ws = wb[sheet_names_map['plan'][i]]
        d = s  # 作成日 = 開始日
        sc(ws,3,1,gh_header); sc(ws,6,1,honin); sc(ws,9,1,kazoku); sc(ws,13,1,hoshin)
        sc(ws,16,4,pl.get('kadai1','')); sc(ws,18,4,pl.get('mokuhyo1',''))
        sc(ws,18,19,period_str(s,e)); sc(ws,20,4,pl.get('shien1',''))
        sc(ws,21,19,f'({month_count(s,e)}ヵ月)')
        sc(ws,22,4,pl.get('kadai2','')); sc(ws,24,4,pl.get('mokuhyo2',''))
        sc(ws,24,19,period_str(s,e)); sc(ws,26,4,pl.get('shien2',''))
        sc(ws,27,19,f'({month_count(s,e)}ヵ月)')
        sc(ws,28,4,pl.get('kadai3','')); sc(ws,30,4,pl.get('mokuhyo3',''))
        sc(ws,30,19,period_str(s,e) if pl.get('kadai3') else '')
        sc(ws,32,4,pl.get('shien3',''))
        sc(ws,33,19,f'({month_count(s,e)}ヵ月)' if pl.get('kadai3') else '')
        sc(ws,35,1,pl.get('ryui',''))
        sc(ws,50,6,reiwa(d.year)); sc(ws,50,8,d.month); sc(ws,50,10,d.day); sc(ws,51,12,staff)
        sc(ws,55,6,reiwa(d.year)); sc(ws,55,8,d.month); sc(ws,55,10,d.day); sc(ws,55,12,person_name)
        print(f'  計画書{num[i]} R{reiwa(d.year)}/{d.month}/{d.day}')

        # ── 個別支援計画案 ──────────────────────────
        ws = wb[sheet_names_map['draft'][i]]
        d2 = s if i == 0 else s - timedelta(days=1)
        sc(ws,3,1,gh_header); sc(ws,6,1,honin); sc(ws,9,1,kazoku); sc(ws,13,1,hoshin)
        sc(ws,16,4,pl.get('kadai1','')); sc(ws,18,4,pl.get('mokuhyo1',''))
        sc(ws,18,19,period_str(s,e)); sc(ws,20,4,pl.get('shien1',''))
        sc(ws,21,19,f'({month_count(s,e)}ヵ月)')
        sc(ws,22,4,pl.get('kadai2','')); sc(ws,24,4,pl.get('mokuhyo2',''))
        sc(ws,24,19,period_str(s,e)); sc(ws,26,4,pl.get('shien2',''))
        sc(ws,27,19,f'({month_count(s,e)}ヵ月)')
        sc(ws,28,4,pl.get('kadai3','')); sc(ws,30,4,pl.get('mokuhyo3',''))
        sc(ws,30,19,period_str(s,e) if pl.get('kadai3') else '')
        sc(ws,32,4,pl.get('shien3',''))
        sc(ws,33,19,f'({month_count(s,e)}ヵ月)' if pl.get('kadai3') else '')
        sc(ws,35,1,pl.get('ryui',''))
        sc(ws,50,6,reiwa(d2.year)); sc(ws,50,8,d2.month); sc(ws,50,10,d2.day); sc(ws,51,12,staff)
        print(f'  計画案{num[i]} R{reiwa(d2.year)}/{d2.month}/{d2.day}')

        # ── モニタリング ─────────────────────────────
        ws = wb[sheet_names_map['mon'][i]]
        d3 = e  # 作成日 = 期間終了日
        sc(ws,4,1,mon_header)
        sc(ws,6,1,(f'モニタリング期間：\u3000令和{reiwa(s.year)}年{s.month}月{s.day}日'
                   f'\u3000～\u3000令和{reiwa(e.year)}年{e.month}月{e.day}日\u3000まで'))
        sc(ws,9,2,mo.get('kadai1','')); sc(ws,9,10,mo.get('tasseid1','')); sc(ws,9,12,mo.get('shien1','')); sc(ws,9,20,mo.get('kekka1',''))
        sc(ws,15,2,mo.get('kadai2','')); sc(ws,15,10,mo.get('tasseid2','')); sc(ws,15,12,mo.get('shien2','')); sc(ws,15,20,mo.get('kekka2',''))
        sc(ws,21,2,mo.get('kadai3','')); sc(ws,21,10,mo.get('tasseid3','')); sc(ws,21,12,mo.get('shien3','')); sc(ws,21,20,mo.get('kekka3',''))
        sc(ws,30,2,mo.get('sonota1','')); sc(ws,30,20,mo.get('sonota1_jokyo','観察・対応'))
        sc(ws,39,7,reiwa(d3.year)); sc(ws,39,9,d3.month); sc(ws,39,11,d3.day)
        sc(ws,39,14,f'作成者氏名：{staff}')
        print(f'  モニタリング{num[i]} R{reiwa(d3.year)}/{d3.month}/{d3.day}')

        # ── ケース会議(事業所内) ──────────────────────
        ws = wb[sheet_names_map['kaigi'][i]]
        d4 = s if i == 0 else periods[i-1][1]  # 初回=開始日、②以降=前期終了日
        sh = ka.get('shusseki', [staff, 'サービス管理責任者', '', '', '', ''])
        sc(ws,4,1,gh_header)
        sc(ws,6,6,reiwa(d4.year)); sc(ws,6,8,d4.month); sc(ws,6,10,d4.day); sc(ws,6,12,weekday_str(d4))
        sc(ws,7,4,ka.get('basho',f'{gh_name}グループホーム'))
        sc(ws,8,4,sh[0] if len(sh)>0 else ''); sc(ws,8,13,sh[1] if len(sh)>1 else '')
        sc(ws,9,4,sh[2] if len(sh)>2 else ''); sc(ws,9,13,sh[3] if len(sh)>3 else '')
        it1=ka.get('item1',['','','']); it2=ka.get('item2',['','','']); it3=ka.get('item3',['','',''])
        sc(ws,13,1,it1[0] if len(it1)>0 else ''); sc(ws,13,4,it1[1] if len(it1)>1 else ''); sc(ws,13,13,it1[2] if len(it1)>2 else '')
        sc(ws,20,1,it2[0] if len(it2)>0 else ''); sc(ws,20,4,it2[1] if len(it2)>1 else ''); sc(ws,20,13,it2[2] if len(it2)>2 else '')
        sc(ws,27,1,it3[0] if len(it3)>0 else ''); sc(ws,27,4,it3[1] if len(it3)>1 else ''); sc(ws,27,13,it3[2] if len(it3)>2 else '')
        sc(ws,35,1,ka.get('sonota',''))
        sc(ws,42,7,reiwa(d4.year)); sc(ws,42,9,d4.month); sc(ws,42,11,d4.day); sc(ws,42,17,staff)
        print(f'  ケース会議{num[i]} R{reiwa(d4.year)}/{d4.month}/{d4.day}{weekday_str(d4)}')


def generate_excel(cfg, template_path, output_path):
    """設定JSONからExcelを生成（既存テンプレートの書式を維持）"""
    gh_name     = cfg['gh_name']
    person_name = cfg['person_name']
    staff       = cfg['staff']
    honin       = cfg['honin']
    kazoku      = cfg['kazoku']
    hoshin      = cfg['hoshin']
    raw_periods = cfg['periods']
    n = len(raw_periods)

    periods = [(date.fromisoformat(p['start']), date.fromisoformat(p['end'])) for p in raw_periods]

    print(f'\n=== {person_name}様 個別支援計画生成 ({n}期) ===')
    print(f'テンプレート: {os.path.basename(template_path)}')

    wb = openpyxl.load_workbook(template_path)

    # ① シート名を全角→半角に正規化
    normalize_wb_sheetnames(wb)

    # ② テンプレートのシートマップ取得
    template_map = get_template_sheet_map(wb)
    print(f'テンプレート期数: 計画書{len(template_map["plan"])}期 / モニタリング{len(template_map["mon"])}期')

    # ③ 必要数のシートを確保（不足分をコピー作成）
    sheet_names_map = ensure_period_sheets(wb, n, template_map)

    # ④ n期より多い期のシートを空白化（テンプレート人物の残データを削除）
    clear_period_sheets_beyond(wb, n, template_map)

    # ⑤ 全期分データを書き込む
    write_period_data(wb, sheet_names_map, periods, raw_periods,
                      gh_name, person_name, staff, honin, kazoku, hoshin)

    wb.save(output_path)
    print(f'完了 → {output_path}')

# ─── PDF変換 ────────────────────────────────────────────────

def pdf_to_images_b64(pdf_path, max_pages=8, dpi=120):
    try:
        from pdf2image import convert_from_path
        imgs = convert_from_path(pdf_path, dpi=dpi, first_page=1, last_page=max_pages)
        result = []
        for img in imgs:
            buf = io.BytesIO()
            img.save(buf, format='JPEG', quality=75)
            result.append(base64.b64encode(buf.getvalue()).decode())
        return result
    except Exception as e:
        print(f'PDF変換エラー: {e}')
        return []

# ─── ログインページHTML ──────────────────────────────────────
LOGIN_HTML = '''<!DOCTYPE html>
<html lang="ja">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>STAYHOME ログイン</title>
<style>
* { box-sizing: border-box; margin: 0; padding: 0; }
body {
  min-height: 100vh;
  background: linear-gradient(135deg, #1a5276 0%, #2e86c1 100%);
  display: flex; align-items: center; justify-content: center;
  font-family: 'Segoe UI', Meiryo, sans-serif;
}
.card {
  background: #fff;
  border-radius: 16px;
  box-shadow: 0 8px 32px rgba(0,0,0,.25);
  padding: 2.5rem 2rem;
  width: 360px;
  text-align: center;
}
.logo { font-size: 2rem; margin-bottom: .3rem; }
h1 { font-size: 1.1rem; color: #1a5276; margin-bottom: .2rem; font-weight: 700; }
.sub { font-size: .8rem; color: #888; margin-bottom: 1.8rem; }
label { display: block; text-align: left; font-size: .82rem; font-weight: 600; color: #444; margin-bottom: .3rem; }
input[type=password] {
  width: 100%; padding: .6rem .9rem;
  border: 1.5px solid #ccc; border-radius: 8px;
  font-size: .95rem; outline: none;
  transition: border-color .2s;
}
input[type=password]:focus { border-color: #2e86c1; }
.error {
  background: #fdecea; color: #c0392b;
  border-radius: 8px; padding: .5rem .8rem;
  font-size: .82rem; margin-bottom: 1rem;
}
button {
  width: 100%; margin-top: 1rem;
  background: #1a5276; color: #fff;
  border: none; border-radius: 8px;
  padding: .7rem; font-size: .95rem; font-weight: 700;
  cursor: pointer; transition: background .2s;
}
button:hover { background: #2e86c1; }
</style>
</head>
<body>
<div class="card">
  <div class="logo">🏠</div>
  <h1>STAYHOME</h1>
  <p class="sub">個別支援計画 生成システム</p>
  {error}
  <form method="POST" action="/login">
    <label>パスワード</label>
    <input type="password" name="password" autofocus placeholder="パスワードを入力" required>
    <button type="submit">ログイン</button>
  </form>
</div>
</body>
</html>'''

# ─── HTTPリクエストハンドラー ─────────────────────────────────

HTML_FILE = os.path.join(SCRIPT_DIR, 'templates', 'index.html')

class Handler(BaseHTTPRequestHandler):
    def log_message(self, fmt, *args):
        print(f'  [{self.address_string()}] {fmt % args}')

    def send_json(self, data, status=200):
        body = json.dumps(data, ensure_ascii=False).encode('utf-8')
        self.send_response(status)
        self.send_header('Content-Type', 'application/json; charset=utf-8')
        self.send_header('Content-Length', str(len(body)))
        self.send_header('Access-Control-Allow-Origin', '*')
        self.end_headers()
        self.wfile.write(body)

    def send_html(self, html_str):
        body = html_str.encode('utf-8')
        self.send_response(200)
        self.send_header('Content-Type', 'text/html; charset=utf-8')
        self.send_header('Content-Length', str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def send_login(self, error=''):
        err_html = f'<p class="error">{error}</p>' if error else ''
        body = LOGIN_HTML.replace('{error}', err_html).encode('utf-8')
        self.send_response(200)
        self.send_header('Content-Type', 'text/html; charset=utf-8')
        self.send_header('Content-Length', str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def redirect(self, location):
        self.send_response(302)
        self.send_header('Location', location)
        self.end_headers()

    def check_auth(self):
        """認証チェック。未認証の場合 False を返す（呼び出し元はすぐにreturnすること）"""
        token = get_cookie_token(self.headers)
        if is_valid_session(token):
            return True
        self.send_login()
        return False

    def do_OPTIONS(self):
        self.send_response(200)
        self.send_header('Access-Control-Allow-Origin', '*')
        self.send_header('Access-Control-Allow-Methods', 'GET, POST, OPTIONS')
        self.send_header('Access-Control-Allow-Headers', 'Content-Type')
        self.end_headers()

    def do_GET(self):
        path = urlparse(self.path).path

        if path == '/login':
            self.send_login(); return

        if path in ('/', '/index.html'):
            if not self.check_auth(): return
            with open(HTML_FILE, encoding='utf-8') as f:
                self.send_html(f.read())

        elif path.startswith('/download/'):
            if not self.check_auth(): return
            fname = path[len('/download/'):]
            fpath = os.path.join(OUTPUT_DIR, fname)
            if not os.path.exists(fpath):
                self.send_json({'error': 'ファイルが見つかりません'}, 404); return
            with open(fpath, 'rb') as f: body = f.read()
            self.send_response(200)
            self.send_header('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
            self.send_header('Content-Disposition', f"attachment; filename*=UTF-8''{fname}")
            self.send_header('Content-Length', str(len(body)))
            self.end_headers()
            self.wfile.write(body)

        elif path.startswith('/preview/'):
            if not self.check_auth(): return
            parts = path.split('/')
            if len(parts) >= 4:
                sid = parts[2]; page_idx = int(parts[3])
                imgs_path = os.path.join(UPLOAD_DIR, sid + '_imgs.json')
                if os.path.exists(imgs_path):
                    with open(imgs_path) as f: imgs = json.load(f)
                    if 0 <= page_idx < len(imgs):
                        body = base64.b64decode(imgs[page_idx])
                        self.send_response(200)
                        self.send_header('Content-Type', 'image/jpeg')
                        self.send_header('Content-Length', str(len(body)))
                        self.end_headers()
                        self.wfile.write(body); return
            self.send_json({'error': 'not found'}, 404)

        elif path == '/api/template-info':
            if not self.check_auth(): return
            qs = urlparse(self.path).query
            gh_name = ''
            for part in qs.split('&'):
                if part.startswith('gh='):
                    gh_name = part[3:]
            tmpl, err = find_template(gh_name)
            if err:
                self.send_json({'error': err}); return
            # テンプレートの期数情報を返す
            try:
                wb = openpyxl.load_workbook(tmpl, read_only=True)
                sheetnames = wb.sheetnames
                wb.close()
            except Exception as ex:
                self.send_json({'error': str(ex)}); return
            self.send_json({
                'template': os.path.basename(tmpl),
                'sheets': sheetnames,
            })

        else:
            self.send_json({'error': 'not found'}, 404)

    def do_POST(self):
        path = urlparse(self.path).path

        # ─── ログイン処理 ───────────────────────────────────────────
        if path == '/login':
            length = int(self.headers.get('Content-Length', 0))
            body = self.rfile.read(length).decode('utf-8')
            params = parse_qs(body)
            password = params.get('password', [''])[0]
            if password == AUTH_PASSWORD:
                token = new_session_token()
                self.send_response(302)
                self.send_header('Location', '/')
                self.send_header('Set-Cookie',
                    f'sh_token={token}; Path=/; HttpOnly; Max-Age={SESSION_EXPIRE}')
                self.end_headers()
            else:
                self.send_login('パスワードが違います。')
            return

        if path == '/api/calculate-periods':
            if not self.check_auth(): return
            length = int(self.headers.get('Content-Length', 0))
            body = self.rfile.read(length)
            data = json.loads(body.decode('utf-8'))
            entry = date.fromisoformat(data['entry'])
            exit_d = date.fromisoformat(data['exit']) if data.get('exit') else date(2025, 7, 31)
            periods = calc_periods(entry, exit_d)
            self.send_json({'periods': periods})

        elif path == '/api/upload-pdf':
            if not self.check_auth(): return
            content_type = self.headers.get('Content-Type', '')
            length = int(self.headers.get('Content-Length', 0))
            raw = self.rfile.read(length)
            environ = {'REQUEST_METHOD':'POST','CONTENT_TYPE':content_type,'CONTENT_LENGTH':str(length)}
            fs = cgi.FieldStorage(fp=io.BytesIO(raw), environ=environ)
            pdf_field = fs.getvalue('pdf')
            if pdf_field is None:
                self.send_json({'error': 'PDFが見つかりません'}, 400); return
            sid = uuid.uuid4().hex[:8]
            pdf_path = os.path.join(UPLOAD_DIR, sid + '.pdf')
            with open(pdf_path, 'wb') as f: f.write(pdf_field)
            imgs = pdf_to_images_b64(pdf_path, max_pages=8)
            with open(os.path.join(UPLOAD_DIR, sid + '_imgs.json'), 'w') as f: json.dump(imgs, f)
            self.send_json({
                'session_id': sid,
                'page_count': len(imgs),
                'pages': [f'/preview/{sid}/{i}' for i in range(len(imgs))]
            })

        elif path == '/api/generate':
            if not self.check_auth(): return
            length = int(self.headers.get('Content-Length', 0))
            body = self.rfile.read(length)
            cfg = json.loads(body.decode('utf-8'))

            gh_name = cfg.get('gh_name', '')
            person_name = re.sub(r'\s+', '', cfg.get('person_name', ''))
            if not gh_name: self.send_json({'error': 'GH名を選択してください'}, 400); return
            if not person_name: self.send_json({'error': '利用者名を入力してください'}, 400); return
            if not cfg.get('periods'): self.send_json({'error': '期間を1件以上追加してください'}, 400); return

            template, err = find_template(gh_name)
            if err: self.send_json({'error': err}, 400); return

            safe = re.sub(r'[\\/:*?"<>|]', '_', person_name)
            n = len(cfg['periods'])
            out_fname = f'【{gh_name}】{safe}様_{n}期.xlsx'
            out_path  = os.path.join(OUTPUT_DIR, out_fname)

            try:
                generate_excel(cfg, template, out_path)
                # GHフォルダにもコピー
                gh_folder = GH_FOLDERS.get(gh_name, '')
                dest_path = ''
                if gh_folder and os.path.isdir(gh_folder):
                    dest_path = os.path.join(gh_folder, out_fname)
                    shutil.copy(out_path, dest_path)
                self.send_json({
                    'success': True,
                    'filename': out_fname,
                    'download_url': f'/download/{out_fname}',
                    'n_periods': n,
                    'template_used': os.path.basename(template),
                    'saved_to': dest_path or '（GHフォルダ未設定）'
                })
            except Exception as ex:
                import traceback
                self.send_json({'error': str(ex), 'trace': traceback.format_exc()}, 500)

        else:
            self.send_json({'error': 'not found'}, 404)


# ─── 起動 ────────────────────────────────────────────────────

if __name__ == '__main__':
    print('=' * 55)
    print('  🏠 STAYHOME 個別支援計画 生成システム')
    print('=' * 55)
    print(f'  ベースフォルダ: {BASE_DIR}')
    for gh, path in GH_FOLDERS.items():
        exists = '✅' if os.path.isdir(path) else '❌'
        print(f'  {exists} {gh}: {path}')
    print(f'\n  🔐 パスワード: {AUTH_PASSWORD}')
    print(f'  🌐 http://localhost:{PORT} でアクセスしてください')
    print(f'  停止: Ctrl+C\n')
    server = HTTPServer(('0.0.0.0', PORT), Handler)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print('\n✅ サーバーを停止しました')
