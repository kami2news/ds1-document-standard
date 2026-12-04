#!/usr/bin/env python3
"""数と単位・言葉と数の間を改行しない空白にする（D48）/ Insert no-break spaces around numbers
使い方 / Usage:
  python3 gen/nbsp.py FILE...            ファイルを書き換える（見本の HTML・bundle.js など）/ rewrite files in place
  from nbsp import fix_text              文字列を直す（PDF・サイトを作るときに使う）/ fix a text string
- 「3 日」「40 分」の数と単位の間 / number + unit
- 「第 8 回」「レポート 3」の言葉と数の間 / word + number
- 「' 件'」のように単位で始まる文字列の頭の空白、「'残り約 '+n」のように数がつながる文字列の終わりの空白 / string edges joined to a number at runtime
- 「40 %」は「40%」に詰める（KM1 の決まり）/ "40 %" becomes "40%"
<style>・コメントの中は変えない。 / Leaves <style> and comments alone."""
import re, sys
UNITS = r'(?:分|秒|時間|時|日|週間|週|か月|ヶ月|月|年|円|人|件|回|個|か所|倍|限|台|枚|冊|本|コマ|点|ページ|行|列|字|px|pt|mm|cm|MB|KB|GB|km|kg)'
JP = r'[぀-ヿ㐀-鿿]'
NB = "\u00a0"
R = [
    (re.compile(r'(\d) (' + UNITS + r')(?![A-Za-z])'), r'\1' + NB + r'\2'),
    (re.compile(r'(' + JP + r') (\d)'), r'\1' + NB + r'\2'),
    (re.compile(r"(['\"]) (" + UNITS + r')(?![A-Za-z])'), r'\1' + NB + r'\2'),
    # '残り約 '+n のように、実行時に後ろへ数がつながる文字列 / string end joined to a number at runtime
    (re.compile(r'(' + JP + r") (['\"]\s*\+)"), r'\1' + NB + r'\2'),
    (re.compile(r'(\d)[  ]+%'), r'\1%'),
]
def fix_text(s):
    for rx, rep in R: s = rx.sub(rep, s)
    return s
def fix_source(src):
    # <style> とコメントは触らない / keep <style> blocks and comments as they are
    parts = re.split(r'(<style.*?</style>|<!--.*?-->|/\*.*?\*/)', src, flags=re.S)
    return ''.join(p if i % 2 else fix_text(p) for i, p in enumerate(parts))
if __name__ == '__main__':
    n = 0
    for f in sys.argv[1:]:
        s = open(f, encoding='utf-8').read(); t = fix_source(s)
        if t != s: open(f, 'w', encoding='utf-8').write(t); n += 1
    print(f'{n} ファイルを直した / files changed')
