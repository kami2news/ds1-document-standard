#!/usr/bin/env python3
"""見本と文書の文字の組みを調べる（D48）/ Typesetting lint for previews and print sources
使い方 / Usage: python3 tools/textcheck.py [files...]   （省略時は pdf/*.html）
- UNIT   数と単位・助数詞の間が普通の空白（改行してしまう）。改行しない空白 U+00A0 にする
- PRE    言葉と数の間（「第 8」「レポート 3」）が普通の空白。U+00A0 にする
- PCT    「%」の前に空白（KM1 は「40%」と詰める）
- JOIN   実行時に数とつながる文字列の端が普通の空白（「' 件'」「'残り約 '+n」）
- LEAD   主役の帯（.lead / appearance:'accent'）が 1 つの文書・画面に 2 つ以上
- COVER  主役の帯がある文書の表紙に紺の帯（紺の大きな面は 1 つだけ）
FAIL があると終了コード 1。 / Exits 1 on any FAIL."""
import glob, os, re, sys
ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
UNITS = r'(?:分|秒|時間|時|日|週間|週|か月|ヶ月|月|年|円|人|件|回|個|か所|倍|限|台|枚|冊|本|コマ|点|ページ|行|列|字|px|pt|mm|cm|MB|KB|GB|km|kg)'
JP = r'[぀-ヿ㐀-鿿]'
R_UNIT = re.compile(r'(\d) (' + UNITS + r')(?![A-Za-z])')
R_PRE = re.compile(r'(' + JP + r') (\d)')
R_PCT = re.compile(r'\d[  ]+%')

def texts(src):
    """見える文字だけを取り出す（コメント・style・属性名・クラス名を除く）/ visible text only"""
    s = re.sub(r'<!--.*?-->', '', src, flags=re.S)
    s = re.sub(r'<style.*?</style>', '', s, flags=re.S)
    out = []
    for m in re.finditer(r'<script[^>]*>(.*?)</script>', s, flags=re.S):
        js = re.sub(r'/\*.*?\*/', '', m.group(1), flags=re.S)
        js = re.sub(r'(?m)^\s*//.*$', '', js)
        out += re.findall(r"'((?:[^'\\\n]|\\.)*)'", js) + re.findall(r'"((?:[^"\\\n]|\\.)*)"', js)
    s = re.sub(r'<script.*?</script>', '', s, flags=re.S)
    out += [t for t in re.split(r'<[^>]+>', s) if t.strip()]
    for m in re.finditer(r'(?:aria-label|alt|title)="([^"]*)"', s): out.append(m.group(1))
    return [t.replace('\\u00a0', ' ').replace('&nbsp;', ' ') for t in out]

def check(path):
    src = open(path, encoding='utf-8').read(); bad = []
    for t in ([] if path.endswith('.js') else texts(src)):
        if re.fullmatch(r'[\w\-./:#%() ]*', t) and not re.search(JP, t): continue   # クラス名・URL など / identifiers
        for code, rx in (('UNIT', R_UNIT), ('PRE', R_PRE), ('PCT', R_PCT)):
            for m in rx.finditer(t): bad.append((code, t.strip()[:40]))
    raw = re.sub(r'/\*.*?\*/|<!--.*?-->|<style.*?</style>', '', src, flags=re.S)
    for rx in (re.compile(r"['\"] " + UNITS + r'(?![A-Za-z])'), re.compile(JP + r" ['\"]\s*\+")):
        for m in rx.finditer(raw): bad.append(('JOIN', m.group(0)))
    n_lead = len(re.findall(r'class="lead"|appearance:\s*\'accent\'', src))
    if n_lead > 1: bad.append(('LEAD', f'主役の帯が {n_lead} 個'))
    if n_lead and re.search(r'class="band"', src): bad.append(('COVER', '主役の帯と表紙の紺の帯が両方ある'))
    return bad

files = sys.argv[1:] or sorted(glob.glob(os.path.join(ROOT, 'pdf', '*.html')))
total = 0
for f in files:
    for code, t in check(f):
        total += 1; print(f'FAIL {code:5} {os.path.relpath(f, ROOT)}  「{t}」')
print(f'--- 文字の組み FAIL {total}（{len(files)} ファイル）/ typesetting lint')
sys.exit(1 if total else 0)
