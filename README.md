# DS1 文書の標準 / DS1 Document Standard

DS1 は、自分が作る **PDF・Word・PowerPoint** の決まりをまとめた標準である。2026-12-04 に、それまで KM1 デザインシステムの中にあった文書の規定（KM1-DOC-001〜003）を切り出して作った。

**位置づけ:** DS1 は個人の標準で、特定の企業・団体の承認を受けたものではない。ライセンスは MIT（`LICENSE`）。

## 3 つの標準の分け方 / Scope

| 標準 | 扱うもの | 場所 |
|---|---|---|
| **KM1** | アプリと Web の画面（UI） | [kami2news/km1-design-system](https://github.com/kami2news/km1-design-system) |
| **DS1**（ここ） | PDF・Word・PowerPoint（研究発表のスライドを含む） | このリポジトリ |
| **KP1** | プロダクトデザイン（何を作るか、使う場面から決める） | [kami2news/kp1-kamiya-product](https://github.com/kami2news/kp1-kamiya-product) |

授業・研究のレポートは DS1 の対象外（研究レポートの標準 RS1 で扱う）。

## KM1 との関係 / Relation to KM1

- **値は KM1 から借りる。** 色と余白は KM1 の `tokens.json` が正本で、DS1 は新しい値を作らない。`tools/km1_sync.py` が、道具に書いた色と余白が KM1 と同じかを調べ、ずれたら落とす（CI は KM1 を取ってきて毎回流す）。KM1 の値が変わってこの検査が落ちたら、`office/ds1_pptx.js`・`office/ds1_docx.js`・`office/officecheck.py`・`pdf/ds1-print.css` の値を合わせる。
- 文中の判断の番号（D47〜D51 など）は、KM1 の `governance.md` の判断の記録を指す。
- 表示バッジ（「Designed with KM1」）は KM1 のロゴで、画像は `dist/logo/` に写しを置いている。

## 読むもの / What to read

**AI に作らせるとき:** `AGENTS.md`（使える値・やりがちな形と DS1 での形・検査を 1 枚にまとめた入口）から読む。

| 作るもの | 読む章 |
|---|---|
| PDF（報告書・手順書・請求書・紙の用紙） | `pdf.md`（DS1-001） |
| Word | `office.md` の 1〜3 章と 5〜6 章（DS1-002） |
| PowerPoint（研究発表を含む） | `office.md` の 1〜2 章と 4〜6 章（DS1-003） |

## すぐ使う / Quick start

- **Word・PowerPoint:** `dist/DS1_文書.dotx`・`dist/DS1_スライド.potx` から始める。見本は `dist/DS1_文書見本.docx`・`dist/DS1_スライド見本.pptx`、研究発表（中間発表）の見本は `dist/DS1_研究発表見本.pptx`。グラフの模様は `dist/KM1_グラフの模様.zip`。
- **PDF:** `pdf/template.html` と `pdf/ds1-print.css` で HTML を書き、Chrome で PDF に書き出して `python3 pdf/ds1_finish.py` で仕上げる（`pdf.md` 8 章）。
- **検査:** `python3 office/officecheck.py <ファイル>`、`python3 pdf/pdfcheck.py <ファイル>`。FAIL を 0 にする。全部まとめては `bash tools/check_all.sh`。

## ファイル / Files

| 場所 | 内容 |
|---|---|
| `pdf.md` / `office.md` | 規定の本文 |
| `pdf/` | 印刷用 CSS・ひな形・作った例（架空の報告書・請求書・手順書・申込書）・仕上げと検査の道具 |
| `office/` | Word・PowerPoint のひな形と見本を作る道具、グラフの模様、検査 |
| `dist/` | ひな形・見本・表示バッジの PowerPoint・グラフの模様 |
| `tools/` | 数と単位の空白を入れる `nbsp.py`、文字の組みの検査 `textcheck.py`、KM1 の値との同期の検査 `km1_sync.py`、全部の検査 `check_all.sh` |
| `AGENTS.md`・`CLAUDE.md` | AI が DS1 で作るときの入口 |
