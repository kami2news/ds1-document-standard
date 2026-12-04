// DS1-003 スライドのひな形と見本を作る / Build the DS1 slide template (.potx) and sample deck (.pptx)
// 使い方 / Usage: node ds1_pptx.js <出力フォルダ / out dir>
// 寸法は 1pt ＝ KM1 の 1px として、KM1 のトークンの値をそのまま使う（16:9、960 × 540pt）。
// Sizes use KM1 token values with 1pt = 1px on a 960 × 540pt (16:9) slide.
const pptxgen = require('pptxgenjs');
const fs = require('fs'), path = require('path'), JSZip = require(require.resolve('jszip', {paths: [path.dirname(require.resolve('pptxgenjs'))]}));
const OUT = process.argv[2] || '.';
const PT = v => v / 72;                       // pt → inch
const FONT = '游ゴシック';                      // 和文・英数字とも / both scripts (office.md §2)
// 文字の大きさと行送り（KM1 の型の表の値。行送りもトークンの lineHeight）/ sizes and line heights from the KM1 type ramp
const T = { display: 68, largeTitle: 40, title1: 32, body: 24, small: 20, caption: 14 };
const LH = { 68: 92, 40: 52, 32: 40, 24: 32, 20: 28, 14: 20 };
const S = { xs: 4, sm: 8, md: 12, lg: 16, xl: 20, xxl: 24, xxxl: 32 };   // spacing tokens
// 画面の割り付け（office.md §4.2）。1pt ＝ 1px、どれも 8 の倍数か KM1 の余白のトークン
// Slide grid (office.md §4.2); 1pt = 1px, every value is a multiple of 8 or a KM1 spacing token
const W = 960, H = 540;
const G = {
  side: 48,             // 左右の余白 / side margins = space-xxxl + space-lg
  top: 40,              // 上の余白 / top margin = space-xxxl + space-sm
  titleH: 40,           // 題名の行（32pt を 1 行）/ title row, one line of 32pt
  gap: S.xxl,           // 題名と本文、本文と柱の間、列の間 24 / title-body, body-footer and column gutter
  col: 50, cols: 12,    // 12 列。列 50 ＋ 溝 24 ＝ 74 / 12 columns of 50 with 24 gutters
  footH: 20, bottom: 24 // 柱の行（14pt を 1 行）と下の余白 / footer row and bottom margin
};
G.contentW = W - 2 * G.side;                       // 864
G.bodyTop = G.top + G.titleH + G.gap;              // 104
G.footTop = H - G.bottom - G.footH;                // 496
G.bodyBottom = G.footTop - G.gap;                  // 472
G.bodyH = G.bodyBottom - G.bodyTop;                // 368
G.rowH = (G.bodyH - G.gap) / 2;                    // 172（本文を上下 2 段にするとき / two body rows）
const colX = i => G.side + i * (G.col + G.gap);    // i 列目の左端 / left edge of column i (0-11)
const spanW = n => n * G.col + (n - 1) * G.gap;    // n 列ぶんの幅 / width of n columns
const M = G.side;
const THEME = { name: 'KM1', headFontFace: FONT, bodyFontFace: FONT, colors: {
  dk1: '242424', lt1: 'FFFFFF', dk2: '10218B', lt2: 'F5F5F5',
  accent1: '10218B', accent2: '0F6CBD', accent3: '038387', accent4: 'BC4B09', accent5: '5C2E91', accent6: '107C10',
  hlink: '10218B', folHlink: '5C2E91' } };
const C = { ink: '242424', ink2: '616161', ink3: '616161', brand: '10218B', line: 'E0E0E0', tint: 'ECEFFC', muted: 'F5F5F5' };
const LANG = 'ja-JP';
// KM1 の表記（notices 2.1・2.6）。ひな形は本文に入れず、ノートかファイルの説明に入れる（使う人の文書に写らないように）
// KM1 notices 2.1 and 2.6; templates carry them in notes or file properties, never in the body
const KM1_NOTICE_JA = 'DS1 は個人が作った文書の標準で、色と文字の値は KM1 デザインシステムに従います。DS1 も KM1 もどの企業・団体が作成・承認・推奨したものでもありません。製品名と商標は、それぞれの持ち主のものです。';
const KM1_NOTICE_EN = "DS1 is a personal document standard that takes its color and type values from the KM1 design system. Neither is created, approved or endorsed by any company or organization. Product names and trademarks belong to their owners.";


// 表示バッジとしるしのボタン（icons.md §10）。GitHub の正本へのリンク付きの画像。大きさは決まった値なので 12 列のグリッドの例外（名前は km1-badge で始める）
// Attribution badge and mark button (icons.md §10): pictures linked to the GitHub repository; fixed sizes, exempt from the grid (names start with km1-badge)
const KM1_URL = 'https://github.com/kami2news/km1-design-system';
const LOGO = f => path.join(__dirname, '..', 'dist', 'logo', f);
const BADGE = {
  en:   { file: 'designed-with-km1@3x.png', w: 144, h: 24, alt: 'Designed with KM1（KM1 デザインシステムの GitHub へのリンク）' },
  ja:   { file: 'km1-de-sekkei@3x.png',     w: 100, h: 24, alt: 'KM1 で設計（KM1 デザインシステムの GitHub へのリンク）' },
  mark: { file: 'km1-mark@3x.png',          w: 32,  h: 32, alt: 'KM1（KM1 デザインシステムの GitHub へのリンク）' },
};
function addBadge(s, kind, x, y, name) {
  const b = BADGE[kind];
  s.addImage({ path: LOGO(b.file), x: PT(x), y: PT(y), w: PT(b.w), h: PT(b.h), altText: b.alt, objectName: name || `km1-badge-${kind}`,
    hyperlink: { url: KM1_URL, tooltip: 'KM1 デザインシステム（GitHub）' } });
  return b;
}

function layouts(pres, docName) {
  const foot = [
    { text: { text: docName, options: { x: PT(G.side), y: PT(G.footTop), w: PT(spanW(8)), h: PT(G.footH), fontSize: T.caption, color: C.ink3, fontFace: FONT, margin: 0, valign: 'middle', lang: LANG } } },
  ];
  const num = { x: PT(colX(10)), y: PT(G.footTop), w: PT(spanW(2)), h: PT(G.footH), fontSize: T.caption, color: C.ink3, fontFace: FONT, align: 'right', valign: 'middle' };
  const body = (name, x, w, text) => ({ placeholder: { options: { name, type: 'body', x: PT(x), y: PT(G.bodyTop), w: PT(w), h: PT(G.bodyH), fontSize: T.body, lineSpacing: LH[T.body], paraSpaceAfter: S.md, color: C.ink, fontFace: FONT, valign: 'top', margin: 0, lang: LANG }, text } });
  // 表紙（2026-12-04「紺の筋と下の帯」。KM1 D66 の紺の筋と同じ考え）: 題名は黒の太字で、下に紺の太い罫。下に紺の帯を敷き、発表者・日付を白で入れる
  // Cover: ink title over a thick navy rule; a navy band at the bottom carries presenter and date in white
  const CV = { titleY: 128, titleH: 2 * LH[40], rule: 4, bandY: 432 };
  CV.ruleY = CV.titleY + CV.titleH + S.md;                 // 244
  CV.subY = CV.ruleY + CV.rule + S.xl;                     // 268
  pres.defineSlideMaster({ title: 'DS1 表紙 / Title', background: { color: 'FFFFFF' },
    objects: [
      { rect: { x: PT(G.side), y: PT(CV.ruleY), w: PT(G.contentW), h: PT(CV.rule), fill: { color: C.brand }, line: { type: 'none' } } },   // 題名の下の紺の筋 / navy rule
      { rect: { x: 0, y: PT(CV.bandY), w: PT(W), h: PT(H - CV.bandY), fill: { color: C.brand }, line: { type: 'none' } } },             // 下の紺の帯 / bottom band
      { placeholder: { options: { name: 'title', type: 'title', x: PT(G.side), y: PT(CV.titleY), w: PT(G.contentW), h: PT(CV.titleH), fontSize: T.largeTitle, lineSpacing: LH[40], bold: true, color: C.ink, fontFace: FONT, valign: 'bottom', align: 'left', margin: 0, lang: LANG }, text: '題名 / Title' } },
      { placeholder: { options: { name: 'subtitle', type: 'body', x: PT(G.side), y: PT(CV.subY), w: PT(G.contentW), h: PT(2 * LH[24]), fontSize: T.body, lineSpacing: LH[24], color: C.ink2, fontFace: FONT, valign: 'top', margin: 0, lang: LANG }, text: '副題 / Subtitle' } },
      { placeholder: { options: { name: 'meta', type: 'body', x: PT(G.side), y: PT(CV.bandY + S.md), w: PT(G.contentW), h: PT(3 * LH[20]), fontSize: T.small, lineSpacing: LH[20], color: 'FFFFFF', fontFace: FONT, valign: 'middle', margin: 0, lang: LANG }, text: '発表者・日付／文献紹介では著者・誌名・年（3 行まで）/ Presenter, date; or the cited paper (up to 3 lines)' } },   // 帯の中・12 列・3 行 / in the band, 12 columns, 3 lines
    ] });
  // 区切り: 白地に章の番号（68・紺）、題名（40・黒）、題名の下に紺の太い罫 / section: big navy number, ink title over a navy rule
  const SC = { numY: 156, titleY: 156 + LH[68] + S.sm };   // 番号 156〜248、題名 256〜308
  SC.ruleY = SC.titleY + LH[40] + S.md;                    // 320
  pres.defineSlideMaster({ title: 'DS1 区切り / Section', background: { color: 'FFFFFF' },
    objects: [
      { rect: { x: PT(G.side), y: PT(SC.ruleY), w: PT(G.contentW), h: PT(CV.rule), fill: { color: C.brand }, line: { type: 'none' } } },
      { placeholder: { options: { name: 'number', type: 'body', x: PT(G.side), y: PT(SC.numY), w: PT(spanW(4)), h: PT(LH[68]), fontSize: T.display, lineSpacing: LH[68], bold: true, color: C.brand, fontFace: FONT, valign: 'bottom', margin: 0, lang: LANG }, text: '01' } },
      { placeholder: { options: { name: 'title', type: 'title', x: PT(G.side), y: PT(SC.titleY), w: PT(G.contentW), h: PT(LH[40]), fontSize: T.largeTitle, lineSpacing: LH[40], bold: true, color: C.ink, fontFace: FONT, valign: 'top', align: 'left', margin: 0, lang: LANG }, text: '章の題名 / Section title' } },
      ...foot ], slideNumber: num });
  const titleBox = { name: 'title', type: 'title', x: PT(G.side), y: PT(G.top), w: PT(G.contentW), h: PT(G.titleH), fontSize: T.title1, lineSpacing: LH[32], bold: true, color: C.ink, fontFace: FONT, valign: 'top', align: 'left', margin: 0, lang: LANG };
  const title = { placeholder: { options: titleBox, text: 'スライドの題名 / Slide title' } };
  pres.defineSlideMaster({ title: 'DS1 題名と本文 / Title and content', background: { color: 'FFFFFF' },
    objects: [ title, body('body', G.side, G.contentW, '本文 / Body'), ...foot ], slideNumber: num });
  pres.defineSlideMaster({ title: 'DS1 2 段 / Two columns', background: { color: 'FFFFFF' },
    objects: [ title, body('left', colX(0), spanW(6), '左 / Left'), body('right', colX(6), spanW(6), '右 / Right'), ...foot ], slideNumber: num });
  pres.defineSlideMaster({ title: 'DS1 図と説明 / Figure and text', background: { color: 'FFFFFF' },
    objects: [ title, body('text', colX(7), spanW(5), '説明 / Text'), ...foot ], slideNumber: num });
  pres.defineSlideMaster({ title: 'DS1 題名だけ / Title only', background: { color: 'FFFFFF' },
    objects: [ title, ...foot ], slideNumber: num });
  return G;
}

async function save(z, file) {                    // フォルダの項目を入れずに書く / write without folder entries
  const o = new JSZip();
  for (const [n, f] of Object.entries(z.files)) if (!f.dir) o.file(n, await f.async('nodebuffer'), { createFolders: false });
  fs.writeFileSync(file, await o.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
}
async function toTemplate(file, potx) {             // .pptx → .potx（中身の種類を書き換える）/ change the main content type
  const z = await JSZip.loadAsync(fs.readFileSync(file));
  let ct = await z.file('[Content_Types].xml').async('string');
  ct = ct.replace('presentationml.presentation.main+xml', 'presentationml.template.main+xml');
  z.file('[Content_Types].xml', ct);
  await save(z, potx);
}
// 言語ごとの補助の書体もゴシック系にする（KM1-TYP-001）/ make the per-script theme fonts sans too
const SCRIPT_SANS = { Hant: 'Microsoft JhengHei', Arab: 'Segoe UI', Hebr: 'Segoe UI', Viet: 'Segoe UI', Thai: 'Leelawadee UI', Khmr: 'Leelawadee UI', Laoo: 'Leelawadee UI',
  Geor: 'Segoe UI', Armn: 'Segoe UI', Cher: 'Gadugi', Cans: 'Gadugi', Ethi: 'Ebrima', Thaa: 'Nirmala UI', Uigh: 'Segoe UI',
  Syrc: 'Segoe UI Historic', Syre: 'Segoe UI Historic', Syrj: 'Segoe UI Historic', Syrn: 'Segoe UI Historic',
  Deva: 'Nirmala UI', Beng: 'Nirmala UI', Gujr: 'Nirmala UI', Guru: 'Nirmala UI', Knda: 'Nirmala UI', Mlym: 'Nirmala UI', Orya: 'Nirmala UI', Taml: 'Nirmala UI', Telu: 'Nirmala UI', Sinh: 'Nirmala UI' };
function sansScripts(x) {
  return x.replace(/<a:font script="([A-Za-z]+)" typeface="[^"]*"\/>/g, (m, s) => SCRIPT_SANS[s] ? `<a:font script="${s}" typeface="${SCRIPT_SANS[s]}"/>` : m);
}
async function fixTheme(file) {                     // 和文の書体と言語を足す / add East Asian theme font and language
  const z = await JSZip.loadAsync(fs.readFileSync(file));
  for (const n of Object.keys(z.files).filter(n => /theme\/theme\d+\.xml$/.test(n))) {
    let x = await z.file(n).async('string');
    x = sansScripts(x.replace(/<a:ea typeface="[^"]*"\/>/g, `<a:ea typeface="${FONT}"/>`));
    z.file(n, x);
  }
  // 既定の文字の大きさを KM1 の型の表に合わせる / map pptxgenjs default sizes to the KM1 ramp
  const MAP = { 4400: 3200, 3200: 2400, 2800: 2000, 2400: 2000, 1800: 2000 };
  for (const n of Object.keys(z.files).filter(n => /slideMasters\/slideMaster\d+\.xml$/.test(n))) {
    let x = await z.file(n).async('string');
    x = x.replace(/sz="(4400|3200|2800|2400|1800)"/g, (m, v) => `sz="${MAP[v]}"`);
    z.file(n, x);
  }
  // グラフの系列に模様を付ける（KM1-COL-001、office.md §4.5）。Office の既定の模様（pattFill）は細かすぎて映すと
  // にごった色にしか見えないので、ds1_patterns.py で作った画像（間隔 12pt・線 4pt）を並べて塗る。
  // 系列 0 は塗り、1 は横線、2 は縦線、3 は斜線、4 は格子、5 は斜め格子、6 は点、7 は市松。
  // Pattern fills for chart series: picture tiles from ds1_patterns.py instead of the tiny Office presets.
  const ORDER = ['solid', 'horizontal', 'vertical', 'diagonal', 'grid', 'crosshatch', 'dots', 'checker'];
  const PATDIR = path.join(__dirname, 'patterns');
  let ct = await z.file('[Content_Types].xml').async('string');
  if (!/Extension="png"/.test(ct)) { ct = ct.replace('<Default ', '<Default Extension="png" ContentType="image/png"/><Default '); z.file('[Content_Types].xml', ct); }
  for (const n of Object.keys(z.files).filter(n => /charts\/chart\d+\.xml$/.test(n))) {
    let x = await z.file(n).async('string');
    const sers = x.match(/<c:ser>[\s\S]*?<\/c:ser>/g) || [];
    if (sers.length < 2) continue;
    const relN = n.replace(/charts\/(chart\d+\.xml)$/, 'charts/_rels/$1.rels');
    let rels = z.file(relN) ? await z.file(relN).async('string')
      : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>';
    sers.forEach((ser, i) => {
      const p = ORDER[i % ORDER.length]; if (p === 'solid') return;
      const m = ser.match(/<c:spPr><a:solidFill><a:srgbClr val="([0-9A-Fa-f]{6})"\/><\/a:solidFill>/); if (!m) return;
      const col = m[1].toUpperCase(), file = `km1-pattern-${ORDER.indexOf(p) + 1}-${p}-${col}.png`;
      const src = path.join(PATDIR, file);
      if (!fs.existsSync(src)) throw new Error(`模様の画像がない / missing tile ${file}（python3 ds1_patterns.py patterns）`);
      z.file(`ppt/media/${file}`, fs.readFileSync(src));
      const rid = `rIdKm1Pat${i}`;
      if (!rels.includes(`Id="${rid}"`)) rels = rels.replace('</Relationships>', `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${file}"/></Relationships>`);
      const fill = `<c:spPr><a:blipFill rotWithShape="0"><a:blip r:embed="${rid}"/><a:srcRect/><a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/></a:blipFill><a:ln w="9525"><a:solidFill><a:srgbClr val="616161"/></a:solidFill></a:ln>`;
      // 棒に画像を「積み重ね」で並べる（c:pictureOptions）。並べる指定（a:tile）だけだと、グラフの中では引き伸ばす表示アプリがある
      // stack the picture along the bar; some viewers ignore a:tile inside charts and stretch the image
      x = x.replace(ser, ser.replace(m[0], fill).replace('<c:invertIfNegative val="0"/>', '<c:invertIfNegative val="0"/><c:pictureOptions><c:pictureFormat val="stack"/></c:pictureOptions>'));
    });
    z.file(n, x); z.file(relN, rels);
  }
  for (const n of Object.keys(z.files).filter(n => /charts\/chart\d+\.xml$/.test(n))) {   // 軸の線を KM1 の色に / axis lines in a KM1 color
    z.file(n, (await z.file(n).async('string')).replace(/val="888888"/g, 'val="616161"'));
  }
  // 見本の模様の図形（名前が km1pat-<模様>-<色>）を画像の並べ塗りにする / tile-fill shapes named km1pat-*
  for (const n of Object.keys(z.files).filter(n => /slides\/slide\d+\.xml$/.test(n))) {
    let x = await z.file(n).async('string'); if (!x.includes('name="km1pat-')) continue;
    const relN = n.replace(/slides\/(slide\d+\.xml)$/, 'slides/_rels/$1.rels'); let rels = await z.file(relN).async('string'); let k = 0;
    x = x.replace(/(<p:sp>(?:(?!<\/p:sp>)[\s\S])*?name="km1pat-([a-z]+)-([0-9A-F]{6})"[\s\S]*?)<a:solidFill><a:srgbClr val="[0-9A-Fa-f]{6}"\/><\/a:solidFill>/g, (m, head, p, col) => {
      if (p === 'solid') return m;
      const file = `km1-pattern-${ORDER.indexOf(p) + 1}-${p}-${col}.png`, rid = `rIdKm1Sw${k++}`;
      z.file(`ppt/media/${file}`, fs.readFileSync(path.join(PATDIR, file)));
      rels = rels.replace('</Relationships>', `<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/${file}"/></Relationships>`);
      return `${head}<a:blipFill rotWithShape="0"><a:blip r:embed="${rid}"/><a:srcRect/><a:tile tx="0" ty="0" sx="100000" sy="100000" flip="none" algn="tl"/></a:blipFill>`;
    });
    z.file(n, x); z.file(relN, rels);
  }
  let p = await z.file('ppt/presentation.xml').async('string');
  z.file('ppt/presentation.xml', p.replace(/sz="1800"/g, 'sz="2400"'));
  // 表の 1 行目を見出しの行にする（読み上げで見出しとして扱われる）/ mark the first table row as header
  for (const n of Object.keys(z.files).filter(n => /slides\/slide\d+\.xml$/.test(n))) {
    let x = await z.file(n).async('string');
    x = x.replace(/<a:tblPr\/>/g, '<a:tblPr firstRow="1"/>').replace(/<a:tblPr(?![^>]*firstRow)([^>\/]*)>/g, '<a:tblPr firstRow="1"$1>');
    z.file(n, x);
  }
  await save(z, file);
}

function props(pres, title) {
  pres.layout = 'LAYOUT_WIDE';
  pres.theme = { headFontFace: FONT, bodyFontFace: FONT, lang: LANG };
  pres.title = title; pres.subject = 'DS1-003'; pres.author = ''; pres.company = '';
}

async function build() {
  // テーマの色と名前を書き込む（外部の道具は要らない）/ write theme colors and name (no external tool needed)
  const applyTheme = async (file, th) => {
    const z = await JSZip.loadAsync(fs.readFileSync(file));
    for (const n of Object.keys(z.files).filter(n => /theme\/theme\d+\.xml$/.test(n))) {
      let x = await z.file(n).async('string');
      x = x.replace(/(<a:theme\b[^>]*\bname=")[^"]*"/, `$1${th.name}"`).replace(/(<a:clrScheme\b[^>]*\bname=")[^"]*"/, `$1${th.name}"`).replace(/(<a:fontScheme\b[^>]*\bname=")[^"]*"/, `$1${th.name}"`);
      for (const [k, v] of Object.entries(th.colors)) {
        x = x.replace(new RegExp(`<a:${k}>[\\s\\S]*?</a:${k}>`), `<a:${k}><a:srgbClr val="${v}"/></a:${k}>`);
      }
      z.file(n, x);
    }
    fs.writeFileSync(file, await z.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' }));
  };
  // 1) ひな形 / template
  {
    const pres = new pptxgen(); props(pres, 'DS1 スライドのひな形 / DS1 slide template'); layouts(pres, '文書名 / Document name');
    const f = path.join(OUT, 'KM1_slides_template.pptx');
    pres.addSlide({ masterName: 'DS1 表紙 / Title' }).addText('DS1 スライドのひな形', { placeholder: 'title' }).addNotes(KM1_NOTICE_JA + '\n' + KM1_NOTICE_EN);
    await pres.writeFile({ fileName: f }); await applyTheme(f, THEME); await fixTheme(f);
    await toTemplate(f, path.join(OUT, 'DS1_スライド.potx')); fs.unlinkSync(f);
  }
  // 2) 見本 / sample deck
  const pres = new pptxgen(); props(pres, 'DS1 スライドの規定 見本 / DS1 slide rules sample');
  layouts(pres, 'DS1 スライドの規定 見本');
  const t = (s, o = {}) => ({ text: s, options: Object.assign({ lang: LANG }, o) });
  const en = (s, o = {}) => t(s, Object.assign({ fontSize: T.small, lineSpacing: LH[20], color: C.ink3, breakLine: true, lang: 'en-US' }, o));
  const li = (s, o = {}) => t(s, Object.assign({ bullet: true, breakLine: true, paraSpaceBefore: S.lg, paraSpaceAfter: 0 }, o));
  const card = (s, x, y, w, h, fill, name) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: PT(x), y: PT(y), w: PT(w), h: PT(h), fill: { color: fill }, line: { type: 'none' }, rectRadius: PT(8), objectName: name });
  const box = (s, text, x, y, w, h, o) => s.addText(text, Object.assign({ x: PT(x), y: PT(y), w: PT(w), h: PT(h), margin: 0, isTextBox: true, valign: 'top', fontFace: FONT, lang: LANG }, o));
  const PAD = S.xxl;                                  // カードの内側（spacious）/ card padding

  pres.addSection({ title: '表紙 / Cover' });
  let s = pres.addSlide({ masterName: 'DS1 表紙 / Title', sectionTitle: '表紙 / Cover' });
  s.addText('DS1 スライドの規定', { placeholder: 'title' });
  s.addText('ひな形の使い方の見本 / How to use the DS1 slide template', { placeholder: 'subtitle' });
  s.addText('2026-11-19・DS1', { placeholder: 'meta' });
  s.addNotes('表紙。題名は 40 pt・太字・黒で、下に紺の太い罫。下の紺の帯に発表者と日付を白で入れる。');

  pres.addSection({ title: '決まり / Rules' });
  s = pres.addSlide({ masterName: 'DS1 区切り / Section', sectionTitle: '決まり / Rules' });
  s.addText('01', { placeholder: 'number' }); s.addText('文字と余白の決まり', { placeholder: 'title' });

  s = pres.addSlide({ masterName: 'DS1 図と説明 / Figure and text', sectionTitle: '決まり / Rules' });
  s.addText('題名で主張し、本文で根拠を見せる', { placeholder: 'title' });
  {
    // スライドの模式図（左 7 列、16:9）。題名の帯と本文の面 / schematic of a slide: title band and body area
    const fw = spanW(7), fh = Math.round(fw * 9 / 16), fx = colX(0), fy = G.bodyTop;
    s.addShape(pres.shapes.RECTANGLE, { x: PT(fx), y: PT(fy), w: PT(fw), h: PT(fh), fill: { color: 'FFFFFF' }, line: { color: C.ink3, width: 0.75 }, objectName: 'slide-frame' });
    s.addShape(pres.shapes.RECTANGLE, { x: PT(fx + S.xxl), y: PT(fy + S.xxl), w: PT(fw - 2 * S.xxl), h: PT(LH[20] + 2 * S.md), fill: { color: C.tint }, line: { type: 'none' }, objectName: 'frame-title' });
    box(s, '題名＝主張の文（1行）', fx + S.xxl + S.lg, fy + S.xxl + S.md, fw - 2 * S.xxl - 2 * S.lg, LH[20], { fontSize: T.small, bold: true, color: C.ink, objectName: 'frame-title-text' });
    const by = fy + S.xxl + LH[20] + 2 * S.md + S.lg;
    s.addShape(pres.shapes.RECTANGLE, { x: PT(fx + S.xxl), y: PT(by), w: PT(fw - 2 * S.xxl), h: PT(fy + fh - S.xxl - by), fill: { color: C.muted }, line: { type: 'none' }, objectName: 'frame-body' });
    box(s, '本文＝根拠の図・グラフ・表', fx + S.xxl + S.lg, by + S.md, fw - 2 * S.xxl - 2 * S.lg, LH[20], { fontSize: T.small, color: C.ink, objectName: 'frame-body-text' });
  }
  s.addText([ t('題名は主張の文', { bullet: true, breakLine: true }), t('本文は図で根拠', { bullet: true, breakLine: true }),
    t('箇条書きは最後の手段', { bullet: true }) ], { placeholder: 'text' });
  s.addNotes('Assertion-evidence: a sentence headline supported by visual evidence. 英語の併記は話すためのスライドには載せず、ノートに書く（office.md §4.1）。');

  s = pres.addSlide({ masterName: 'DS1 題名だけ / Title only', sectionTitle: '決まり / Rules' });
  s.addText('余白と12列のグリッド', { placeholder: 'title' });
  for (let i = 0; i < G.cols; i++) card(s, colX(i), G.bodyTop, G.col, G.bodyH, C.tint, `col-${i + 1}`);
  const lh = 3 * LH[24], bh = lh + 2 * PAD, by = G.bodyTop + (G.bodyH - bh) / 2;   // 中の文字に合わせた白いカード / white card sized to its text
  card(s, colX(2), by, spanW(8), bh, 'FFFFFF', 'grid-card');
  box(s, [t('左右48・上40・題名40・間24', { breakLine: true, bold: true }), t('本文864 × 368、列50・溝24', { breakLine: true }), t('下は柱20・余白24')],
    colX(2) + PAD, by + PAD, spanW(8) - 2 * PAD, lh, { fontSize: T.body, lineSpacing: LH[24], color: C.ink, objectName: 'grid-label' });
  s.addNotes('薄い紺の帯が12列。図・表・カードの左右の端は、どれかの列の端にそろえる。');

  s = pres.addSlide({ masterName: 'DS1 2 段 / Two columns', sectionTitle: '決まり / Rules' });
  s.addText('使う形・使わない形', { placeholder: 'title' });
  s.addText([ t('使う', { bold: true, color: C.ink, breakLine: true, paraSpaceAfter: 0 }),
    li('文字はプレースホルダーに'),
    li('グラフはPowerPointで作る'),
    li('端を列の端にそろえる', { breakLine: false }) ], { placeholder: 'left' });
  s.addText([ t('使わない', { bold: true, color: C.ink, breakLine: true, paraSpaceAfter: 0 }),
    li('文字を画像にする'),
    li('色だけで区別する'),
    li('縮めて詰め込む', { breakLine: false }) ], { placeholder: 'right' });

  s = pres.addSlide({ masterName: 'DS1 題名だけ / Title only', sectionTitle: '決まり / Rules' });
  s.addText('本文の文字を前の版の1.2倍にした', { placeholder: 'title' });
  // 大きな数字の型: 68 pt の数字 1 つ（紺はここだけ）と、そのすぐ下に見出しと説明 / hero number type
  box(s, '24 pt', G.side, G.bodyTop, spanW(6), LH[68], { fontSize: T.display, bold: true, color: C.brand, objectName: 'hero-number' });
  box(s, [t('本文の大きさ', { bold: true, breakLine: true }), t('映す資料の指針の多くが求める最小の大きさ', { color: C.ink2 })],
    G.side, G.bodyTop + LH[68] + S.md, G.contentW, 2 * LH[24], { fontSize: T.body, lineSpacing: LH[24], color: C.ink, objectName: 'hero-label' });
  s.addNotes('大きな数字は1枚に1つ。数字のすぐ下（間12）に見出しと説明を置く。前の版の本文は20 pt。');

  s = pres.addSlide({ masterName: 'DS1 題名だけ / Title only', sectionTitle: '決まり / Rules' });
  s.addText('文字のカードは中身の高さに合わせる', { placeholder: 'title' });
  {
    // 6列のカード 2 枚。中は 24 pt で 1行 15字。高さ ＝ 上 24 ＋ 見出し 1行 ＋ 間 12 ＋ 説明 2行 ＋ 下 24
    const items = [['高さは中身に合わせる', '上下の余白は24 pt、説明は見出しのすぐ下に置く'], ['並べたら高さをそろえる', '一番高いカードに合わせ、余りは下に残す']];
    const ch = PAD + LH[24] + S.md + 2 * LH[24] + PAD;
    items.forEach(([h, d], i) => {
      const x = colX(i * 6), w = spanW(6);
      card(s, x, G.bodyTop, w, ch, C.muted, `card-${i + 1}`);
      box(s, [t(h, { bold: true, breakLine: true, paraSpaceAfter: S.md }), t(d, { color: C.ink2 })], x + PAD, G.bodyTop + PAD, w - 2 * PAD, ch - 2 * PAD,
        { fontSize: T.body, lineSpacing: LH[24], color: C.ink, objectName: `card-text-${i + 1}` });
    });
  }

  pres.addSection({ title: 'グラフと表 / Charts and tables' });
  const chartOpt = { barDir: 'col', showValue: true, dataLabelPosition: 'outEnd', dataLabelColor: C.ink, dataLabelFontSize: T.small, dataLabelFontFace: '+mn-lt',
    catAxisLabelColor: C.ink2, valAxisLabelColor: C.ink2, catAxisLabelFontSize: T.small, valAxisLabelFontSize: T.small, catAxisLabelFontFace: '+mn-lt', valAxisLabelFontFace: '+mn-lt',
    valGridLine: { color: 'E0E0E0', size: 1 }, catGridLine: { style: 'none' }, showTitle: false };
  s = pres.addSlide({ masterName: 'DS1 図と説明 / Figure and text', sectionTitle: 'グラフと表 / Charts and tables' });
  s.addText('4月は1月の2倍近くに増えた', { placeholder: 'title' });
  s.addChart(pres.charts.BAR, [{ name: '件数', labels: ['1月', '2月', '3月', '4月'], values: [12, 18, 15, 22] }], Object.assign({}, chartOpt, {
    x: PT(colX(0)), y: PT(G.bodyTop), w: PT(spanW(7)), h: PT(G.bodyH), chartColors: ['10218B'], showLegend: false,
    altText: '月ごとの件数の棒グラフ。1月12件、2月18件、3月15件、4月22件。' }));
  s.addText([ t('値は棒の上に書く', { bullet: true, breakLine: true }), t('主張は題名に書く', { bullet: true, breakLine: true }),
    t('図は7列、説明は5列', { bullet: true }) ], { placeholder: 'text' });

  s = pres.addSlide({ masterName: 'DS1 題名だけ / Title only', sectionTitle: 'グラフと表 / Charts and tables' });
  s.addText('模様は8つ、系列の順にこの順で使う', { placeholder: 'title' });
  [['solid', '1．塗り'], ['horizontal', '2．横線'], ['vertical', '3．縦線'], ['diagonal', '4．斜線'], ['grid', '5．格子'], ['crosshatch', '6．斜め格子'], ['dots', '7．点'], ['checker', '8．市松']].forEach(([p, l], i) => {
    const x = colX((i % 4) * 3), y = G.bodyTop + Math.floor(i / 4) * (G.rowH + G.gap), w = spanW(3), sh = G.rowH - LH[20] - S.sm;
    s.addShape(pres.shapes.RECTANGLE, { x: PT(x), y: PT(y), w: PT(w), h: PT(sh), fill: { color: C.brand }, line: { color: C.ink3, width: 0.75 }, objectName: `km1pat-${p}-${C.brand}` });
    box(s, l, x, y + sh + S.sm, w, LH[20], { fontSize: T.small, color: C.ink, objectName: `patlabel-${i + 1}` });
  });
  s.addNotes('模様の画像は office/patterns（ds1_patterns.py で作る）。グラフの系列は「塗りつぶし（図またはテクスチャ）› 画像をテクスチャとして並べる」で、拡大縮小100 %。');

  s = pres.addSlide({ masterName: 'DS1 題名だけ / Title only', sectionTitle: 'グラフと表 / Charts and tables' });
  s.addText('系列は色と模様の両方で分ける', { placeholder: 'title' });
  s.addChart(pres.charts.BAR, [
    { name: '授業', labels: ['1月', '2月', '3月'], values: [18, 16, 20] },
    { name: 'バイト', labels: ['1月', '2月', '3月'], values: [12, 14, 10] },
    { name: 'サークル', labels: ['1月', '2月', '3月'], values: [6, 8, 5] }], Object.assign({}, chartOpt, {
    x: PT(G.side), y: PT(G.bodyTop), w: PT(G.contentW), h: PT(G.bodyH), barGapWidthPct: 60,
    chartColors: ['10218B', 'BC4B09', '038387'], showLegend: true, legendPos: 'b', legendFontSize: T.small, legendColor: C.ink, legendFontFace: '+mn-lt',
    altText: '月ごとの時間の内訳の棒グラフ。授業は1月18・2月16・3月20時間、バイトは12・14・10時間、サークルは6・8・5時間。授業は塗り、バイトは横線、サークルは縦線の模様。' }));
  s.addNotes('系列の塗りは KM1-COL-001の順: 塗り → 横線 → 縦線。白黒で印刷しても区別できる。');

  s = pres.addSlide({ masterName: 'DS1 題名だけ / Title only', sectionTitle: 'グラフと表 / Charts and tables' });
  s.addText('表は見出しの行を付け、セルを結合しない', { placeholder: 'title' });
  const hd = o => Object.assign({ bold: true, fill: { color: 'F0F0F0' }, color: C.ink, fontSize: T.small }, o || {});
  const cell = (v, o) => ({ text: v, options: Object.assign({ fontSize: T.small, color: C.ink }, o || {}) });
  const rows = [
    [cell('役割', hd()), cell('大きさ', hd()), cell('使う場所', hd())],
    [cell('大きな数字'), cell('68 pt'), cell('1枚に1つ')],
    [cell('表紙・区切りの題名'), cell('40 pt'), cell('表紙と章の区切り')],
    [cell('スライドの題名'), cell('32 pt'), cell('すべてのスライド、1行')],
    [cell('本文'), cell('24 pt'), cell('箇条書き・説明')],
    [cell('補足・英語・表・グラフ'), cell('20 pt'), cell('内容の文字の最小')],
    [cell('柱・スライド番号'), cell('14 pt'), cell('下の柱の行だけ')],
  ];
  const rh = G.bodyH / 8;                              // 46 ＝ 本文の高さを 8行で割る / body height in 8 rows
  s.addTable(rows, { x: PT(G.side), y: PT(G.bodyTop), w: PT(G.contentW), colW: [PT(4 * (G.col + G.gap)), PT(2 * (G.col + G.gap)), PT(spanW(6))],   // 列の境目を列の頭にそろえる / boundaries on column starts
    border: { type: 'solid', pt: 1, color: 'D1D1D1' }, rowH: PT(rh), valign: 'middle', margin: [0, PT(S.lg), 0, PT(S.lg)], fontFace: FONT });

  pres.addSection({ title: 'まとめ / Summary' });
  s = pres.addSlide({ masterName: 'DS1 題名と本文 / Title and content', sectionTitle: 'まとめ / Summary' });
  s.addText('出す前に確かめること', { placeholder: 'title' });
  s.addText([
    li('officecheck.py で FAIL が0', { paraSpaceBefore: 0 }),
    li('PowerPoint の「アクセシビリティ チェック」で問題が0'),
    li('読み上げの順が見た目の順と同じ'),
    li('一覧を25 % で見ても題名が読める'),
    li('ファイルのプロパティに個人名が残っていない', { breakLine: false }),
  ], { placeholder: 'body' });
  // 最後のスライドの本文の領域の右下に表示バッジ（GitHub へのリンク）/ attribution badge, bottom-right of the body area on the last slide
  addBadge(s, 'en', G.side + G.contentW - BADGE.en.w, G.bodyBottom - BADGE.en.h);
  s.addNotes(KM1_NOTICE_JA + '\n' + KM1_NOTICE_EN + '\n右下の表示バッジは GitHub の KM1 へのリンク（icons.md §10）。');

  const f = path.join(OUT, 'DS1_スライド見本.pptx');
  await pres.writeFile({ fileName: f }); await applyTheme(f, THEME); await fixTheme(f);
  console.log('ok', f);

  // 2b) 研究発表の見本（研究の進捗、office.md §4.7）。データは架空 / research progress talk sample (fictional data)
  {
    const rp = new pptxgen(); props(rp, 'DS1 研究発表の見本（研究の進捗）/ DS1 research talk sample'); layouts(rp, '中間発表 見本（架空のデータ）');
    const NOTE = 'この見本のデータと名前は架空です（DS1 の見本）。';
    // 見出しと説明のカードを横に並べる（高さは一番高い中身に合わせる、office.md §4.3）/ a row of heading+text cards
    const cards = (sl, items, span, lines) => {
      const ch = PAD + LH[24] + S.md + lines * LH[24] + PAD;
      items.forEach(([h, d], i) => {
        const x = colX(i * span), w = spanW(span);
        card(sl, x, G.bodyTop, w, ch, C.muted, `card-${i + 1}`);
        box(sl, [t(h, { bold: true, breakLine: true, paraSpaceAfter: S.md }), t(d, { color: C.ink2 })], x + PAD, G.bodyTop + PAD, w - 2 * PAD, ch - 2 * PAD,
          { fontSize: T.body, lineSpacing: LH[24], color: C.ink, objectName: `card-text-${i + 1}` });
      });
    };
    let r = rp.addSlide({ masterName: 'DS1 表紙 / Title' });
    r.addText('A湖の結氷は40年で9日遅くなった', { placeholder: 'title' });
    r.addText('結氷日の記録の整理と気温との関係（中間発表）', { placeholder: 'subtitle' });
    r.addText('2026-12-10・環境地球科学ゼミ・DS1 作成者', { placeholder: 'meta' });
    r.addNotes('表紙。題名に結論を書く。' + NOTE);

    r = rp.addSlide({ masterName: 'DS1 題名と本文 / Title and content' });
    r.addText('要約: 遅れは12月の気温で半分ほど説明できる', { placeholder: 'title' });
    r.addText([
      li('目的: A湖の全面結氷日が遅くなった理由を調べる', { paraSpaceBefore: 0 }),
      li('分かったこと: 40年で9日遅れ、12月の平均気温と関係がある（暫定）'),
      li('次にすること: 風と積雪の記録を足して残りを調べる', { breakLine: false }),
    ], { placeholder: 'body' });
    r.addNotes('要約は3行。目的・いま分かったこと・次にすること（office.md §4.7）。' + NOTE);

    r = rp.addSlide({ masterName: 'DS1 題名だけ / Title only' });
    r.addText('前回から記録の欠けを埋め、気温と比べた', { placeholder: 'title' });
    cards(r, [['前回（11/12）', '1985〜2025年の記録を集めた。欠けが6年あった'], ['今回', '近くの観測所の記録で欠けを埋め、12月の平均気温と比べた']], 6, 2);
    r = rp.addSlide({ masterName: 'DS1 図と説明 / Figure and text' });
    r.addText('結氷日は1985年から9日遅くなった', { placeholder: 'title' });
    const years = ['1985', '1990', '1995', '2000', '2005', '2010', '2015', '2020', '2025'];
    r.addChart(rp.charts.LINE, [{ name: '全面結氷日（1月1日からの日数）', labels: years, values: [18, 19, 21, 20, 23, 24, 25, 26, 27] }], Object.assign({}, chartOpt, {
      x: PT(colX(0)), y: PT(G.bodyTop), w: PT(spanW(7)), h: PT(G.bodyH), chartColors: ['10218B'], showLegend: false, lineSize: 3, lineDataSymbolSize: 8,
      dataLabelPosition: 't', valAxisMinVal: 10, valAxisMaxVal: 30,
      altText: '全面結氷日の折れ線グラフ（架空）。1月1日からの日数で、1985年18日、1990年19日、1995年21日、2000年20日、2005年23日、2010年24日、2015年25日、2020年26日、2025年27日。' }));
    r.addText([ t('縦軸は1月1日からの日数', { bullet: true, breakLine: true }), t('5年おきの値（暫定）', { bullet: true, breakLine: true }),
      t('2000年だけ早い', { bullet: true }) ], { placeholder: 'text' });
    r.addNotes('途中結果は1枚に図1つ。暫定の値は「暫定」と書く。' + NOTE);

    r = rp.addSlide({ masterName: 'DS1 題名だけ / Title only' });
    r.addText('40年の遅れは9日、10年に約2日', { placeholder: 'title' });
    box(r, '9日', G.side, G.bodyTop, spanW(6), LH[68], { fontSize: T.display, bold: true, color: C.brand, objectName: 'hero-number' });
    box(r, [t('1985年から2025年の遅れ（暫定）', { bold: true, breakLine: true }), t('5年おきの値を直線に当てはめた傾きから', { color: C.ink2 })],
      G.side, G.bodyTop + LH[68] + S.md, G.contentW, 2 * LH[24], { fontSize: T.body, lineSpacing: LH[24], color: C.ink, objectName: 'hero-label' });

    r = rp.addSlide({ masterName: 'DS1 題名だけ / Title only' });
    r.addText('気温で説明できるのは遅れの半分ほど', { placeholder: 'title' });
    cards(r, [['分かったこと', '12月が暖かい年ほど遅い。相関は0.6（暫定）'], ['まだ言えないこと', '残りの半分の理由と、2000年だけ早い理由']], 6, 2);
    r = rp.addSlide({ masterName: 'DS1 題名と本文 / Title and content' });
    r.addText('相談したいこと', { placeholder: 'title' });
    r.addText([
      li('欠けた年を近くの観測所の記録で埋めてよいか', { paraSpaceBefore: 0 }),
      li('風の記録は日平均と最大のどちらを使うか'),
      li('5年おきでなく毎年の値で見るべきか', { breakLine: false }),
    ], { placeholder: 'body' });
    r = rp.addSlide({ masterName: 'DS1 題名だけ / Title only' });
    r.addText('今後の予定', { placeholder: 'title' });
    const hd2 = o => Object.assign({ bold: true, fill: { color: 'F0F0F0' }, color: C.ink, fontSize: T.small }, o || {});
    const c2 = (v, o) => ({ text: v, options: Object.assign({ fontSize: T.small, color: C.ink }, o || {}) });
    const plan = [
      [c2('やること', hd2()), c2('時期', hd2()), c2('状態', hd2())],
      [c2('欠けた年の埋め方を決める'), c2('12月'), c2('進行中')],
      [c2('風と積雪の記録を集める'), c2('12月〜1月'), c2('未着手')],
      [c2('毎年の値で傾きを出し直す'), c2('1月'), c2('未着手')],
      [c2('結氷日の記録の整理'), c2('11月'), c2('完了')],
    ];
    r.addTable(plan, { x: PT(G.side), y: PT(G.bodyTop), w: PT(G.contentW), colW: [PT(6 * (G.col + G.gap)), PT(3 * (G.col + G.gap)), PT(spanW(3))],
      border: { type: 'solid', pt: 1, color: 'D1D1D1' }, rowH: PT(G.bodyH / 8), valign: 'middle', margin: [0, PT(S.lg), 0, PT(S.lg)], fontFace: FONT });
    r.addNotes('状態は言葉で（未着手・進行中・完了）。' + NOTE + '\n' + KM1_NOTICE_JA);

    const rf = path.join(OUT, 'DS1_研究発表見本.pptx');
    await rp.writeFile({ fileName: rf }); await applyTheme(rf, THEME); await fixTheme(rf);
    console.log('ok', rf);
  }

  // 3) 表示バッジの部品 / attribution badge parts: コピーして自分のスライドに貼る（リンクも一緒に移る）
  {
    const pp = new pptxgen(); props(pp, 'KM1 表示バッジ（GitHub へのリンク付き）/ KM1 attribution badges'); layouts(pp, 'KM1 表示バッジ');
    const ps = pp.addSlide({ masterName: 'DS1 題名だけ / Title only' });
    ps.addText('コピーして貼ると、リンクも一緒に移る', { placeholder: 'title' });
    const rows = [['en', 'Designed with KM1（英語・英語まじりのスライド）'], ['ja', 'KM1 で設計（日本語のスライド）'], ['mark', 'しるしだけのボタン（狭い場所。32 pt より小さくしない）']];
    const rowH = 2 * LH[20] + S.xxl;                   // 説明 2 行 ＋ 間 / two caption lines + gap
    rows.forEach(([k, label], i) => {
      const y = G.bodyTop + i * (rowH + S.lg);
      addBadge(ps, k, colX(0), y + (LH[20] - BADGE[k].h) / 2);   // 説明の 1 行目の高さの中央 / centred on the first caption line
      ps.addText([{ text: label, options: { breakLine: true, bold: true, lang: LANG } }, { text: 'リンク先: ' + KM1_URL, options: { color: C.ink2, lang: LANG } }],
        { x: PT(colX(3)), y: PT(y), w: PT(spanW(9)), h: PT(2 * LH[20]), fontSize: T.small, lineSpacing: LH[20], color: C.ink, fontFace: FONT, margin: 0, valign: 'top', isTextBox: true, objectName: `caption-${k}` });
    });
    ps.addNotes([
      '使い方: 使いたいバッジをクリックしてコピー（Ctrl＋C）し、自分のスライドに貼る（Ctrl＋V）。GitHub へのリンクと代替テキストも一緒に移る。',
      '置き場所: 最後のスライドの本文の領域の右下（右の余白 48 pt・柱の行の上 24 pt）。大きさは変えない（バッジは高さ 24 pt、しるしは 32 pt）。',
      '暗い背景のスライドには dist/logo の designed-with-km1-dark@3x.png を使う。決まりは icons.md §10。',
      'How to use: copy a badge and paste it into your slide; the GitHub link and alt text travel with it. Place it bottom-right of the body area on the last slide; do not resize.',
      KM1_NOTICE_JA, KM1_NOTICE_EN ].join('\n'));
    const pf = path.join(OUT, 'KM1_表示バッジ.pptx');
    await pp.writeFile({ fileName: pf }); await applyTheme(pf, THEME); await fixTheme(pf);
    console.log('ok', pf);
  }
}
build().catch(e => { console.error(e); process.exit(1); });
