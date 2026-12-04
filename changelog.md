# 変更履歴 / Changelog

## 2026-12-04 — DS1 を作った / DS1 created

- KM1 デザインシステム（kami2news/km1-design-system）の文書の規定を切り出して、DS1 として独立させた。KM1 は画面（UI）専用、プロダクトデザインは KP1 に分けた。
- 規定の番号を変えた: KM1-DOC-001（PDF）→ DS1-001、KM1-DOC-002（Word）→ DS1-002、KM1-DOC-003（PowerPoint）→ DS1-003。`documents.md` は `pdf.md` に名前を変えた。
- ひな形と見本の名前を `KM1_文書.dotx` → `DS1_文書.dotx`、`KM1_スライド.potx` → `DS1_スライド.potx` などに変えた。道具の名前も `km1_*` → `ds1_*`。
- 色・文字・余白の値は今までどおり KM1 のトークンから取る。
