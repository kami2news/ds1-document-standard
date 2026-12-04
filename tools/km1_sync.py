#!/usr/bin/env python3
"""DS1 の値が KM1 のトークンと合っているかを調べる / Check that DS1's values match KM1's tokens
使い方 / Usage: python3 tools/km1_sync.py   （KM1 は KM1_DIR、既定は隣の ../km1-design-system）

DS1 は色と余白の値を KM1 から借りる（README「KM1 との関係」）。道具に書き写した値が KM1 とずれたら落とす。
1. 名前の付いた色（ds1_pptx.js・ds1_docx.js の C）が、下の表の KM1 のトークン（ライト）と同じか
2. 余白（ds1_pptx.js の S）が KM1 の space-* と同じか
3. 道具・CSS・検査に出てくる色が、どれも KM1 の色のトークン（ライト）のどれかか（Office の既定の色を置き換える所は除く）
FAIL があると終了コード 1。 / Exits 1 on any FAIL.
"""
import json, os, re, sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
KM1 = os.path.abspath(os.environ.get('KM1_DIR') or os.path.join(ROOT, '..', 'km1-design-system'))
TOK = os.path.join(KM1, 'tokens.json')
if not os.path.exists(TOK):
    sys.exit(f'FAIL KM1 が見つからない / KM1 not found: {KM1}（kami2news/km1-design-system を隣に clone するか KM1_DIR を指定する）')

tokens = json.load(open(TOK, encoding='utf-8'))
raw = {t['name']: t['value'] for t in tokens['color']['tokens']}

def light(name, seen=()):
    v = raw[name]
    v = v['light'] if isinstance(v, dict) else v
    m = re.fullmatch(r'\{(.+)\}', v)
    if m:
        assert m.group(1) not in seen
        return light(m.group(1), seen + (name,))
    return v.lstrip('#').upper()

LIGHT = {n: light(n) for n in raw}
ALL = set(LIGHT.values()) | {'FFFFFF', '000000'}

# 名前の付いた色と KM1 のトークン / named DS1 colors → KM1 tokens
MAP = {
    'ink': 'ink', 'ink2': 'ink-secondary', 'ink3': 'ink-secondary', 'brand': 'brand',
    'line': 'stroke-subtle', 'tint': 'brand-tint', 'muted': 'surface-muted', 'rule': 'stroke', 'head': 'gray-94',
}
# Office の既定の色を KM1 の色に置き換える所（置き換え前の色なので、KM1 にないのが正しい）
# Office defaults that the tools replace with KM1 colors
OFFICE_DEFAULTS = {'888888', '0563C1', '2E74B5', '1F4D78'}
SOURCES = ['office/ds1_pptx.js', 'office/ds1_docx.js', 'office/officecheck.py', 'office/ds1_patterns.py', 'pdf/ds1-print.css']

fails = []
for f in ('office/ds1_pptx.js', 'office/ds1_docx.js'):
    s = open(os.path.join(ROOT, f), encoding='utf-8').read()
    m = re.search(r'^const C = \{(.*?)\};', s, re.M)
    for k, v in re.findall(r"(\w+): '([0-9A-Fa-f]{6})'", m.group(1)):
        if k not in MAP: fails.append(f'{f}: C.{k} の KM1 の対応がない / no KM1 token mapped（tools/km1_sync.py の MAP に足す）'); continue
        want = LIGHT[MAP[k]]
        if v.upper() != want: fails.append(f'{f}: C.{k} = #{v.upper()} だが KM1 の {MAP[k]} は #{want} / differs from KM1')

space = {t['name']: t['value'] for t in tokens['spacing']['tokens']}
s = open(os.path.join(ROOT, 'office/ds1_pptx.js'), encoding='utf-8').read()
for k, v in re.findall(r'(\w+): (\d+)', re.search(r'^const S = \{(.*?)\};', s, re.M).group(1)):
    want = space.get(f'space-{k}')
    if want is None or float(want.rstrip('px')) != float(v):
        fails.append(f'office/ds1_pptx.js: S.{k} = {v} だが KM1 の space-{k} は {want} / differs from KM1')

hexes = 0
for f in SOURCES:
    for i, line in enumerate(open(os.path.join(ROOT, f), encoding='utf-8'), 1):
        for h in re.findall(r'(?<![0-9A-Za-z_-])#?([0-9A-Fa-f]{6})(?![0-9A-Za-z])', line):
            if h.isdigit(): continue   # 数（100000 など）/ plain numbers
            hexes += 1
            u = h.upper()
            if u not in ALL and u not in OFFICE_DEFAULTS:
                fails.append(f'{f}:{i}: #{u} は KM1 の色にない / not a KM1 color')

for x in fails: print('FAIL', x)
print(f'--- KM1 との同期 FAIL {len(fails)}（色 {hexes} か所、KM1: {KM1}）/ KM1 sync')
sys.exit(1 if fails else 0)
