# 変更履歴 / Changelog

## 2026-12-04 — 表紙と区切りを「紺の筋と下の帯」に / Navy rule and band covers

- **スライド:** 表紙は題名を黒の太字にし、下に紺の 4 pt の筋、下に紺の帯（発表者・日付を白で）。区切りは白地に章の番号（68 pt・紺）と題名、題名の下に紺の筋。前の小さな紺のしるしと灰色の区切りはやめた（どの資料も同じ白い顔に見えたため。3 案を画像で比べて決めた）。
- **PDF:** `.cover` の題名の下の罫を紺の 3pt に、`.cover .meta` を紺の帯に。`.cover .mark` はなくした。短い文書の `.titleblock` の下の罫も紺に。
- **Word:** 表題を黒にし、下に紺の 3pt の罫。表紙のしるしの段落はなくした。
- `dist/` のひな形と見本を作り直した。KM1 D66（見出しの罫を紺に）と同じ考え。

## 2026-12-04 — 研究発表の見本 / Research talk sample

- `dist/DS1_研究発表見本.pptx` を足した。`office.md` 4.7「研究の進捗」の順番どおりの 8 枚（架空のデータ）。題名で結論を言い、途中結果は図 1 つと「暫定」、比べる中身はカード、今後の予定は状態を言葉で書いた表。`ds1_pptx.js` が作り、`officecheck.py` で FAIL・WARN 0。

## 2026-12-04 — KM1 との同期の検査・AI の入口 / KM1 sync check and AGENTS.md

- **`tools/km1_sync.py`:** 道具（`ds1_pptx.js`・`ds1_docx.js`・`officecheck.py`・`ds1_patterns.py`・`ds1-print.css`）に書いた色と余白が KM1 の `tokens.json` と同じかを調べ、ずれたら落とす。名前の付いた色（`C.ink` など）は対応する KM1 のトークンと、余白（`S`）は `space-*` と比べる。`check_all.sh` と CI（KM1 を取ってくる）で毎回流す。
- **`AGENTS.md`:** AI が DS1 で作るときの入口。対象、最初に決める 4 行、使える値（PowerPoint・Word・PDF）、やりがちな形と DS1 での形、作り方、検査、報告の形。`CLAUDE.md` から読む。
- **検査の番号:** `pdfcheck.py` の DS1 独自の項目を `KM-` から `DS-` に変えた（`DS-UNITBRK`・`DS-SPARSE` など）。

## 2026-12-04 — DS1 を作った / DS1 created

- KM1 デザインシステム（kami2news/km1-design-system）の文書の規定を切り出して、DS1 として独立させた。KM1 は画面（UI）専用、プロダクトデザインは KP1 に分けた。
- 規定の番号を変えた: KM1-DOC-001（PDF）→ DS1-001、KM1-DOC-002（Word）→ DS1-002、KM1-DOC-003（PowerPoint）→ DS1-003。`documents.md` は `pdf.md` に名前を変えた。
- ひな形と見本の名前を `KM1_文書.dotx` → `DS1_文書.dotx`、`KM1_スライド.potx` → `DS1_スライド.potx` などに変えた。道具の名前も `km1_*` → `ds1_*`。
- 色・文字・余白の値は今までどおり KM1 のトークンから取る。
