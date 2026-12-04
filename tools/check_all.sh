#!/usr/bin/env bash
# DS1 の検査をまとめて流す / Run every DS1 check from a clean clone
# 使い方 / Usage: bash tools/check_all.sh   （CI も同じものを流す / CI runs the same script）
# KM1 の値との同期の検査に KM1（kami2news/km1-design-system）が要る。隣に clone するか KM1_DIR で場所を指定する
# 前もって / Prerequisites: pip install -r requirements.txt、(cd office && npm ci)、Google Chrome（CHROME で場所を指定できる）、poppler-utils（pdffonts）
set -u
ROOT="$(cd "$(dirname "$0")/.." && pwd)"; cd "$ROOT"
WORK="$(mktemp -d)"; RESULTS=(); FAIL=0
step() { local name="$1"; shift; echo; echo "=== $name"; if "$@"; then RESULTS+=("OK   $name"); else RESULTS+=("FAIL $name"); FAIL=1; fi; }

step "KM1 の値との同期 / KM1 sync" python3 tools/km1_sync.py
step "文字の組み（数と単位）/ typesetting" python3 tools/textcheck.py pdf/*.html
# PDF の作った例（pdf/sample-*.html すべて）を作って調べる / build and check every sample PDF
sample() { local c="${CHROME:-$(command -v google-chrome || command -v chromium)}" r=0 f n t
  for f in pdf/sample-*.html; do n="$(basename "$f" .html)"; t="$(python3 -c "import re,sys;print(re.search(r'<title>(.*?)</title>',open(sys.argv[1],encoding='utf-8').read()).group(1))" "$f")"
    "$c" --headless=new --no-sandbox --disable-gpu --no-pdf-header-footer --generate-pdf-document-outline --export-tagged-pdf --print-to-pdf="$WORK/$n-raw.pdf" "file://$PWD/$f" 2>/dev/null &&
    python3 pdf/ds1_finish.py "$WORK/$n-raw.pdf" "$WORK/$n.pdf" --title "$t" --lang ja >/dev/null || { echo "FAIL $n: 書き出せない / export failed"; r=1; continue; }
    echo "$n: $(python3 pdf/pdfcheck.py "$WORK/$n.pdf" | tail -1)"; python3 pdf/pdfcheck.py "$WORK/$n.pdf" >/dev/null || r=1
  done; return $r; }
step "PDF の作った例（すべて）/ sample PDFs" sample
office() { mkdir -p "$WORK/office" && (cd office && node ds1_docx.js "$WORK/office" && node ds1_pptx.js "$WORK/office") >/dev/null && python3 office/officecheck.py "$WORK"/office/*; }
step "Office のひな形 / Office templates" office
step "Office の配布物 / Office files in dist" python3 office/officecheck.py dist/*.potx dist/*.pptx dist/*.dotx dist/*.docx

echo; echo "=== 結果 / Summary"; printf '%s\n' "${RESULTS[@]}"
rm -rf "$WORK"; exit $FAIL
