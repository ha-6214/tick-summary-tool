/*
 * 信用残の取り込み（ブラウザ版）
 * 入力：東証「銘柄別信用取引残高」のPDF（複数可）、これまでの信用残CSV（なくてもよい）、銘柄マスタ（なくてもよい）
 * 出力：信用残CSV（申込み日の月ごと。2026年10〜12月は1つのファイル）と、信用需給の4列を書き換えた銘柄マスタ
 * ファイルはこのパソコンのブラウザの中だけで処理し、どこにも送信しない
 */
'use strict';

const APP_VERSION = 'v1.0';
const CSV_FORMAT = '形式1.0（14列）';
const CSV_HEAD = ['申込み日', 'コード', '銘柄名', '銘柄種別',
  '売残_一般_株数', '売残_一般_金額', '売残_制度_株数', '売残_制度_金額',
  '買残_一般_株数', '買残_一般_金額', '買残_制度_株数', '買残_制度_金額', '売残_上場比', '買残_上場比'];
const NUM_COLS = CSV_HEAD.slice(4, 12);

// 東証の休業日（土日以外）。出典：日本取引所グループ「営業時間・休業日一覧」。年末に翌年分を足す
const HOLIDAYS = new Set([
  '2026-01-01', '2026-01-02', '2026-01-03', '2026-01-12', '2026-02-11', '2026-02-23', '2026-03-20', '2026-04-29',
  '2026-05-03', '2026-05-04', '2026-05-05', '2026-05-06', '2026-07-20', '2026-08-11', '2026-09-21', '2026-09-22',
  '2026-09-23', '2026-10-12', '2026-11-03', '2026-11-23', '2026-12-31',
  '2027-01-01', '2027-01-02', '2027-01-03', '2027-01-11', '2027-02-11', '2027-02-23', '2027-03-21', '2027-03-22',
  '2027-04-29', '2027-05-03', '2027-05-04', '2027-05-05', '2027-07-19', '2027-08-11', '2027-09-20', '2027-09-23',
  '2027-10-11', '2027-11-03', '2027-11-23', '2027-12-31',
]);
const HOLIDAY_LAST_YEAR = 2027;

/* ======================= PDFの読み取り（PARSER-BEGIN） ======================= */
// 1銘柄は2行（株数の行と金額の行）。どちらの行にも新証券コード（5けた）とISINがある。
// 数値は14個：売残 前日比 上場比 買残 前日比 上場比 | 売一般 前日比 売制度 前日比 | 買一般 前日比 買制度 前日比
const MARKETS = new Set(['プライム', 'スタンダード', 'グロース', '投信等', 'TOKYO PRO Market', 'ＴＯＫＹＯ ＰＲＯ Ｍａｒｋｅｔ']);
const SUFFIX = new Set(['普通株式', '受益証券', '投資証券', '優先出資証券', '優先株式', '出資証券']);
const RE_NUM = /^(?:▲\s?[\d,]+|[\d,]+\.\d+%|[\d,]+|-|\*)$/;
const RE_CODE = /^[0-9][0-9A-Z]{3}0$/;
const RE_ISIN = /JP[0-9A-Z]{10}/;

function toNum(t) {
  if (t === '-' || t === '*') return null;
  if (t.endsWith('%')) return t.slice(0, -1);
  const v = parseInt(t.replace(/[▲,\s]/g, ''), 10);
  return t.includes('▲') ? -v : v;
}

// 1ページの文字の並び（pdf.js の getTextContent の items）を、行ごとに分ける
function pageLines(items, pageHeight) {
  const its = [];
  items.forEach((it, idx) => {
    const s = it.str;
    if (!s || !s.trim()) return;
    const t = it.transform;
    const rot = Math.abs(t[1]) > Math.abs(t[0]);       // このPDFは横向きのページを90度回して描いている
    its.push({ s: s.trim(), idx, r: rot ? t[4] : pageHeight - t[5], c: rot ? t[5] : t[4] });
  });
  its.sort((a, b) => a.r - b.r || a.c - b.c);
  const lines = [];
  for (const x of its) {
    const L = lines[lines.length - 1];
    if (L && x.r - L.r0 < 1.0) L.items.push(x); else lines.push({ r0: x.r, items: [x] });
  }
  lines.forEach((L) => L.items.sort((a, b) => a.c - b.c));
  return lines;
}

function parseLines(lines, out) {
  for (const L of lines) {
    const it = L.items;
    const isinIt = it.find((x) => x.c >= 190 && x.c < 220 && RE_ISIN.test(x.s));
    if (!isinIt) continue;
    const isin = isinIt.s.match(RE_ISIN)[0];
    const text = it.map((x) => x.s).join(' ');
    const kind = text.includes('株数') ? 'shs' : text.includes('金額') ? 'val' : null;
    if (!kind) continue;
    let codeIt = it.find((x) => x.c >= 170 && x.c < 200 && RE_CODE.test(x.s));
    let code5 = codeIt ? codeIt.s : null;
    if (!code5) {
      const m = text.match(/(?<![0-9A-Z])([0-9][0-9A-Z]{3}0)(?:[^\x00-\x7F]|\s)*JP[0-9A-Z]{10}/);
      if (m) code5 = m[1];
    }
    if (code5) out.codeOf.set(isin, code5);
    const nums = it.filter((x) => x.c >= 255 && RE_NUM.test(x.s));
    const rec = out.byIsin.get(isin) || { isin, name: '', kind: '', shs: null, val: null };
    out.byIsin.set(isin, rec);
    if (nums.length >= 14) rec[kind] = nums.slice(0, 14).map((x) => toNum(x.s));
    if (kind === 'shs') {
      const kindIt = it.find((x) => x.c >= 150 && x.c < 165 && (x.s === '貸' || x.s === '制' || x.s === '他'));
      if (kindIt) rec.kind = kindIt.s;
      // 銘柄名：単位の記号・市場・銘柄種別・コード・ISIN・数値・証券の種類を除いた文字を、描かれた順につなぐ
      const used = new Set([isinIt, codeIt, kindIt, ...nums].filter(Boolean));
      const parts = it.filter((x) => !used.has(x) && x.c >= 46 && !(x.c < 46 && x.s.length === 1)
        && !MARKETS.has(x.s) && !SUFFIX.has(x.s)).sort((a, b) => a.idx - b.idx).map((x) => x.s);
      const name = cleanName(parts.join(' '));
      if (name) rec.name = name;
    }
  }
}

// 後ろに付いた証券の種類と市場の名前（「受益証券 投信等」のように1つの文字列になっている場合も）を外す
const TAIL = [...SUFFIX, ...MARKETS].map((w) => w.normalize('NFKC'));
const SUFFIX_N = new Set([...SUFFIX].map((w) => w.normalize('NFKC')));
function cleanName(s) {
  let n = s.normalize('NFKC').replace(/\s+/g, ' ').trim();
  for (let again = true; again;) {
    again = false;
    for (const w of TAIL) {
      // 市場の名前は、前に空白があるときだけ外す（「タカラスタンダード」のような社名を削らないため）
      const glued = SUFFIX_N.has(w) && n.length > w.length && n.endsWith(w);
      if (n.endsWith(' ' + w) || glued) { n = n.slice(0, -w.length).trim(); again = true; }
    }
  }
  return n;
}

// PDF 1件を読み、申込み日と銘柄ごとの値を返す
async function parsePdf(pdfjsLib, data) {
  const task = pdfjsLib.getDocument({ data, verbosity: 0 });
  const doc = await task.promise;
  const out = { date: null, byIsin: new Map(), codeOf: new Map(), pages: doc.numPages };
  for (let p = 1; p <= doc.numPages; p++) {
    const page = await doc.getPage(p);
    const tc = await page.getTextContent();
    if (!out.date) {
      for (const x of tc.items) {
        const m = x.str.match(/(\d{4})\/(\d{1,2})\/(\d{1,2})\s*申込み現在/);
        if (m) { out.date = `${m[1]}-${String(m[2]).padStart(2, '0')}-${String(m[3]).padStart(2, '0')}`; break; }
      }
    }
    parseLines(pageLines(tc.items, page.getViewport({ scale: 1 }).height), out);
    page.cleanup();
  }
  await task.destroy();
  return finishPdf(out);
}

function finishPdf(out) {
  const recs = new Map(), bad = [], noName = [], noKind = [], sumNg = [];
  for (const r of out.byIsin.values()) {
    const c5 = out.codeOf.get(r.isin);
    if (!c5) continue;
    const code = c5.slice(0, 4);
    if (!r.shs || !r.val) { bad.push(code); continue; }
    const ok = [r.shs, r.val].every((a) => (a[0] || 0) === (a[6] || 0) + (a[8] || 0) && (a[3] || 0) === (a[10] || 0) + (a[12] || 0));
    if (!ok) sumNg.push(code);
    if (!r.name) noName.push(code);
    if (!r.kind) noKind.push(code);
    recs.set(code, { code, name: r.name, kind: r.kind, shs: r.shs, val: r.val });
  }
  return { date: out.date, pages: out.pages, issues: out.codeOf.size, recs, bad: bad.sort(), noName: noName.sort(), noKind: noKind.sort(), sumNg: sumNg.sort() };
}

// PDFの1銘柄をCSVの1行（14列）にする
function recToRow(date, r) {
  const s = r.shs, v = r.val, e = (x) => (x == null ? '' : x);
  return [date, r.code, r.name, r.kind, e(s[6]), e(v[6]), e(s[8]), e(v[8]), e(s[10]), e(v[10]), e(s[12]), e(v[12]), e(s[2]), e(s[5])];
}
/* ======================= PDFの読み取り（PARSER-END） ======================= */

/* ---------- CSV ---------- */
function csvLine(a) {
  return a.map((x) => { const s = String(x); return /[",\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s; }).join(',');
}
function parseCsv(text) {
  const rows = []; let row = [], f = '', q = false;
  text = text.replace(/^﻿/, '');
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (q) {
      if (ch === '"') { if (text[i + 1] === '"') { f += '"'; i++; } else q = false; } else f += ch;
    } else if (ch === '"') q = true;
    else if (ch === ',') { row.push(f); f = ''; }
    else if (ch === '\n' || ch === '\r') { if (ch === '\r' && text[i + 1] === '\n') i++; row.push(f); rows.push(row); row = []; f = ''; }
    else f += ch;
  }
  if (f !== '' || row.length) { row.push(f); rows.push(row); }
  return rows.filter((r) => r.length > 1 || r[0] !== '');
}

// 申込み日からファイル名を決める（2026年10〜12月は1つのファイル、2027年1月からは月ごと）
function fileOf(date) {
  const ym = date.slice(0, 4) + date.slice(5, 7);
  if (ym >= '202610' && ym <= '202612') return '信用残_202610-202612.csv';
  return `信用残_${ym}.csv`;
}

/* ---------- 営業日 ---------- */
function isBizDay(d) {
  const dt = new Date(d + 'T00:00:00Z'), w = dt.getUTCDay();
  return w !== 0 && w !== 6 && !HOLIDAYS.has(d);
}
function bizDaysBetween(a, b) {
  const out = [];
  for (let t = Date.parse(a + 'T00:00:00Z'); t <= Date.parse(b + 'T00:00:00Z'); t += 864e5) {
    const d = new Date(t).toISOString().slice(0, 10);
    if (isBizDay(d)) out.push(d);
  }
  return out;
}

/* ---------- 銘柄マスタ ---------- */
function parseMaster(text) {
  const lines = text.split(/\r?\n/);
  const vm = text.match(/^master_version:\s*v?(\d+)\.(\d+)\s*$/m);
  let head = -1;
  for (let i = 0; i < lines.length; i++) {
    if (lines[i].trim().startsWith('|') && lines[i].includes('銘柄コード')) { head = i; break; }
  }
  if (head < 0) throw new Error('銘柄マスタに「銘柄コード」の見出しの表が見つかりません');
  const cells = (l) => l.replace(/^\s*\||\|\s*$/g, '').split('|');
  const h = cells(lines[head]).map((c) => c.trim());
  const need = ['銘柄コード', '信用売れ残', '信用買い残', '信用倍率', '備考'];
  const miss = need.filter((k) => !h.includes(k));
  if (miss.length) throw new Error(`銘柄マスタの表に次の列がありません：${miss.join('、')}`);
  const col = Object.fromEntries(h.map((k, i) => [k, i]));
  const align = cells(lines[head + 1]).map((c) => c.trim().endsWith(':'));
  const rows = [];
  for (let i = head + 2; i < lines.length; i++) {
    if (!lines[i].trim().startsWith('|')) break;
    rows.push({ i, code: cells(lines[i])[col['銘柄コード']].trim() });
  }
  return { lines, vm, col, align, rows, cells, version: vm ? `v${vm[1]}.${vm[2]}` : '（版の記載なし）' };
}
function bumpVersion(vm) {
  const minorLen = vm[2].length;
  let major = parseInt(vm[1], 10), minor = parseInt(vm[2], 10) + 1;
  if (String(minor).length > minorLen) { major++; minor = 0; }
  return `v${major}.${String(minor).padStart(minorLen, '0')}`;
}
function ratio(sell, buy) {
  if (!(sell > 0)) return '';
  return (Math.round((buy / sell) * 100 + 1e-9) / 100).toFixed(2);
}
function today() {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}
// 4列だけを書き換える。セルの幅は元の幅に合わせ、足りなければ広げる
function updateMaster(m, date, totals) {
  const lines = m.lines.slice();
  const notFound = [], zero = [];
  let changed = 0;
  const setCell = (arr, k, v) => {
    const i = m.col[k], old = arr[i], w = Math.max(old.length - 2, String(v).length);
    const s = String(v);
    arr[i] = ' ' + (m.align[i] ? s.padStart(w) : s.padEnd(w)) + ' ';
  };
  for (const r of m.rows) {
    const t = totals.get(r.code);
    if (!t) { notFound.push(r.code); continue; }
    const arr = m.cells(lines[r.i]);
    setCell(arr, '信用売れ残', t.sell);
    setCell(arr, '信用買い残', t.buy);
    const q = ratio(t.sell, t.buy);
    if (q === '') zero.push(r.code);
    setCell(arr, '信用倍率', q);
    setCell(arr, '備考', `信用残${date}時点`);
    lines[r.i] = '|' + arr.join('|') + '|';
    changed++;
  }
  const newVer = m.vm ? bumpVersion(m.vm) : null;
  let text = lines.join('\n');
  if (newVer) text = text.replace(/^master_version:\s*v?\d+\.\d+\s*$/m, `master_version: ${newVer}`);
  text = text.replace(/^updated:\s*\S+\s*$/m, `updated: ${today()}`);
  return { text, newVer: newVer || m.version, notFound, zero, changed };
}

/* ======================= 画面 ======================= */
const S = { pdfs: [], csvRows: [], csvNames: [], master: null, masterName: '', result: null };
const $ = (id) => document.getElementById(id);
const sleep = () => new Promise((r) => setTimeout(r, 0));
let PDFJS = null;
function el(tag, attrs, text) {
  const e = document.createElement(tag);
  if (attrs) for (const [k, v] of Object.entries(attrs)) e.setAttribute(k, v);
  if (text != null) e.textContent = text;
  return e;
}
function setStatus(t, cls) { const s = $('status'); s.textContent = t; s.className = 'status' + (cls ? ' ' + cls : ''); }
const md = (d) => `${d.slice(5, 7)}/${d.slice(8, 10)}`;
const fmt = (n) => n.toLocaleString('ja-JP');
const shortList = (a, n = 12) => (a.length > n ? a.slice(0, n).join('、') + ` ほか${a.length - n}件` : a.join('、'));

async function loadPdfjs() {
  if (PDFJS) return PDFJS;
  PDFJS = await import('./lib/pdf.min.mjs');
  PDFJS.GlobalWorkerOptions.workerSrc = new URL('./lib/pdf.worker.min.mjs', location.href).href;
  return PDFJS;
}

function renderVersions() {
  $('vApp').textContent = APP_VERSION;
  $('vPdf').textContent = PDFJS ? `pdf.js ${PDFJS.version}` : '読み込み中…';
  $('vCsv').textContent = CSV_FORMAT;
  const r = S.result;
  $('vMaster').textContent = !S.master ? '未選択' : r && r.master ? `${S.master.version} → ${r.master.newVer}` : S.master.version;
}

async function onPdfs(files) {
  if (!files.length) return;
  $('pdfName').textContent = [...files].map((f) => f.name).join('、');
  S.pdfs = [];
  try {
    const lib = await loadPdfjs();
    renderVersions();
    for (let k = 0; k < files.length; k++) {
      setStatus(`PDFを読み込んでいます（${k + 1} / ${files.length}）：${files[k].name}…`);
      await sleep();
      const p = await parsePdf(lib, new Uint8Array(await files[k].arrayBuffer()));
      if (!p.date) throw new Error(`${files[k].name}：申込み日（「〇〇〇〇/〇/〇 申込み現在」）が見つかりません`);
      if (!p.recs.size) throw new Error(`${files[k].name}：銘柄の行を読み取れませんでした`);
      p.file = files[k].name;
      S.pdfs.push(p);
    }
    setStatus(`PDFを読み込みました（${S.pdfs.length}件）。`, 'ok');
    build();
  } catch (e) {
    console.error(e); S.pdfs = []; build(); setStatus('PDFを読み込めませんでした：' + e.message, 'err');
  }
}
async function onCsvs(files) {
  if (!files.length) return;
  $('csvName').textContent = [...files].map((f) => f.name).join('、');
  S.csvRows = []; S.csvNames = [];
  try {
    for (const f of files) {
      const rows = parseCsv(await f.text());
      if (!rows.length || rows[0].join(',') !== CSV_HEAD.join(',')) throw new Error(`${f.name}：見出しが信用残CSVの${CSV_FORMAT}と合いません`);
      rows.slice(1).forEach((r) => S.csvRows.push(r));
      S.csvNames.push(f.name);
    }
    setStatus(`信用残CSVを読み込みました（${S.csvNames.length}件・${fmt(S.csvRows.length)}行）。`, 'ok');
    build();
  } catch (e) {
    console.error(e); S.csvRows = []; S.csvNames = []; build(); setStatus('信用残CSVを読み込めませんでした：' + e.message, 'err');
  }
}
async function onMaster(file) {
  if (!file) return;
  $('masterName').textContent = file.name;
  try {
    S.master = parseMaster(await file.text()); S.masterName = file.name;
    setStatus(`銘柄マスタを読み込みました（${S.master.version}・${S.master.rows.length}銘柄）。`, 'ok');
  } catch (e) {
    console.error(e); S.master = null; setStatus('銘柄マスタを読み込めませんでした：' + e.message, 'err');
  }
  build();
}

function build() {
  renderVersions();
  const box = $('result'), outBox = $('output');
  if (!S.pdfs.length) {
    S.result = null;
    box.replaceChildren(el('p', { class: 'empty' }, 'PDFを選ぶと、ここに結果が出ます。'));
    outBox.replaceChildren(el('p', { class: 'empty' }, 'PDFを選ぶと、ここに保存のボタンが出ます。'));
    renderVersions();
    return;
  }
  // これまでのCSVを申込み日ごとにまとめ、PDFの申込み日は入れ替える
  const byDate = new Map();
  for (const r of S.csvRows) {
    if (!byDate.has(r[0])) byDate.set(r[0], []);
    byDate.get(r[0]).push(r);
  }
  const csvDates = new Set(byDate.keys());
  const notices = [], days = [];
  const pdfDates = new Map();
  [...S.pdfs].sort((a, b) => (a.date < b.date ? -1 : 1)).forEach((p) => {
    if (pdfDates.has(p.date)) notices.push(`${p.file} と ${pdfDates.get(p.date)} は同じ申込み日（${p.date}）です。後から選んだほうを使いました`);
    pdfDates.set(p.date, p.file);
    const rows = [...p.recs.values()].sort((a, b) => (a.code < b.code ? -1 : a.code > b.code ? 1 : 0)).map((r) => recToRow(p.date, r));
    days.push({ date: p.date, file: p.file, n: rows.length, issues: p.issues, bad: p.bad, sumNg: p.sumNg, noName: p.noName, noKind: p.noKind, replaced: csvDates.has(p.date) });
    byDate.set(p.date, rows);
  });
  const dates = [...byDate.keys()].sort();
  dates.forEach((d, i) => {
    const day = days.find((x) => x.date === d);
    if (day) day.diff = i > 0 ? day.n - byDate.get(dates[i - 1]).length : null;
  });
  // 抜けている営業日・休業日の一覧の期限
  const missing = bizDaysBetween(dates[0], dates[dates.length - 1]).filter((d) => !byDate.has(d));
  const offDays = dates.filter((d) => !isBizDay(d));
  if (dates[dates.length - 1].slice(0, 4) > String(HOLIDAY_LAST_YEAR)) notices.push(`休業日の一覧は${HOLIDAY_LAST_YEAR}年までです。画面のプログラム（app.js）に翌年の休業日を足してください`);

  // 最新の申込み日の合計（一般＋制度）でマスタを書き換える
  const last = dates[dates.length - 1];
  const totals = new Map();
  for (const r of byDate.get(last)) {
    const n = (k) => parseInt(r[CSV_HEAD.indexOf(k)] || '0', 10) || 0;
    totals.set(r[1], { sell: n('売残_一般_株数') + n('売残_制度_株数'), buy: n('買残_一般_株数') + n('買残_制度_株数') });
  }
  const master = S.master ? updateMaster(S.master, last, totals) : null;

  // ファイルごとに分ける
  const files = new Map();
  for (const d of dates) {
    const f = fileOf(d);
    if (!files.has(f)) files.set(f, []);
    files.get(f).push(d);
  }
  S.result = { byDate, dates, days, missing, offDays, master, files, notices, last };
  renderResult();
  renderOutput();
  renderVersions();
}

function renderResult() {
  const R = S.result, box = $('result');
  box.innerHTML = '';
  const pd = R.days.map((d) => d.date).sort();
  const stats = el('div', { class: 'stats' });
  [['今回取り込んだ申込み日', pd.length === 1 ? pd[0] : `${md(pd[0])}〜${md(pd[pd.length - 1])}（${pd.length}日）`],
    ['CSVに入っている期間', `${md(R.dates[0])}〜${md(R.dates[R.dates.length - 1])}（${R.dates.length}日）`]].forEach(([a, b]) => {
    const s = el('div', { class: 'stat' }); s.append(el('p', { class: 'note' }, a), el('p', { class: 'v' }, b)); stats.appendChild(s);
  });
  box.appendChild(stats);
  // 問題のあった日だけを表に出す
  const prob = R.days.filter((d) => d.bad.length || d.sumNg.length || d.replaced || d.noName.length || d.noKind.length).sort((a, b) => (a.date < b.date ? -1 : 1));
  const okDays = R.days.length - R.days.filter((d) => d.bad.length || d.sumNg.length).length;
  box.appendChild(el('p', { class: 'note' }, `${R.days.length}日分を取り込みました。検算（一般＋制度＝合計）が全銘柄で合っている日：${okDays}日。`));
  if (prob.length) {
    const tb = el('table');
    const hr = el('tr');
    ['申込み日', '銘柄数', '前の日との差', '検算', '扱い', 'お知らせ'].forEach((t) => hr.appendChild(el('th', null, t)));
    tb.appendChild(hr);
    prob.forEach((d) => {
      const tr = el('tr');
      const msg = [];
      if (d.bad.length) msg.push(`読み取れなかった銘柄 ${d.bad.length}件（${shortList(d.bad, 6)}）`);
      if (d.noName.length) msg.push(`銘柄名なし ${d.noName.length}件（${shortList(d.noName, 6)}）`);
      if (d.noKind.length) msg.push(`銘柄種別なし ${d.noKind.length}件（${shortList(d.noKind, 6)}）`);
      [md(d.date), fmt(d.n), d.diff == null ? '―' : (d.diff >= 0 ? '+' : '') + d.diff,
        d.sumNg.length ? `合わない ${d.sumNg.length}件` : '合っている', d.replaced ? '入れ替え' : '新しく追加', msg.join('／') || '―']
        .forEach((t, k) => { const td = el('td', null, t); if (k === 3 && d.sumNg.length) td.className = 'ng'; tr.appendChild(td); });
      tb.appendChild(tr);
    });
    box.appendChild(tb);
  }
  const nb = el('div', { class: 'notices' });
  const add = (t) => nb.appendChild(el('p', null, '⚠ ' + t));
  const allBad = [...new Set(R.days.flatMap((d) => d.bad))];
  add(`読み取れなかった銘柄：${allBad.length ? shortList(allBad) : 'なし'}`);
  add(`抜けている営業日：${R.missing.length ? R.missing.map(md).join('、') + '（PDFを取り込んでいません）' : 'なし'}`);
  if (R.offDays.length) add(`休業日の申込み日があります：${R.offDays.join('、')}（休業日の一覧を確かめてください）`);
  const replaced = R.days.filter((d) => d.replaced).map((d) => md(d.date));
  if (replaced.length) add(`入れ替えた日（CSVにあった日をPDFの値で入れ替え）：${replaced.join('、')}`);
  if (R.master) add(`マスタで見つからなかった銘柄：${R.master.notFound.length ? shortList(R.master.notFound) : 'なし'}`);
  R.notices.forEach(add);
  box.appendChild(nb);
}

function renderOutput() {
  const R = S.result, box = $('output');
  box.innerHTML = '';
  for (const [name, ds] of R.files) {
    const n = ds.reduce((s, d) => s + R.byDate.get(d).length, 0);
    const row = el('div', { class: 'outrow' });
    const info = el('span');
    info.append(el('strong', null, name), el('br'), el('span', { class: 'note' }, `${md(ds[0])}〜${md(ds[ds.length - 1])}・${ds.length}日・${fmt(n)}行・${CSV_FORMAT}`));
    const b = el('button', null, 'CSVを保存');
    b.onclick = () => saveCsv(name, ds);
    row.append(info, b);
    box.appendChild(row);
  }
  if (R.master) {
    const M = R.master;
    const row = el('div', { class: 'outrow' });
    const info = el('span');
    info.append(el('strong', null, 'master-stocks.md'), el('br'),
      el('span', { class: 'note' }, `${S.master.version} → ${M.newVer}・信用残${md(R.last)}時点・書き換え${M.changed}銘柄・売残0で倍率空欄 ${M.zero.length}件`));
    const b = el('button', null, 'マスタを保存');
    b.onclick = () => { download(new Blob([M.text], { type: 'text/markdown' }), 'master-stocks.md'); setStatus(`master-stocks.md（${M.newVer}）を保存しました`, 'ok'); };
    row.append(info, b);
    box.appendChild(row);
  } else {
    box.appendChild(el('p', { class: 'note' }, '銘柄マスタを選ぶと、信用需給を書き換えたマスタも保存できます。'));
  }
}

function saveCsv(name, ds) {
  const lines = [csvLine(CSV_HEAD)];
  for (const d of ds) for (const r of S.result.byDate.get(d)) lines.push(csvLine(r));
  download(new Blob(['﻿' + lines.join('\r\n') + '\r\n'], { type: 'text/csv' }), name);
  setStatus(`${name} を保存しました`, 'ok');
}
function download(blob, name) {
  const a = el('a', { href: URL.createObjectURL(blob), download: name });
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 60000);
}

function init() {
  renderVersions();
  loadPdfjs().then(renderVersions).catch((e) => { console.error(e); $('vPdf').textContent = '読み込めません'; setStatus('shinyou/lib に pdf.min.mjs と pdf.worker.min.mjs があるか確かめてください', 'err'); });
  $('pdfs').addEventListener('change', (e) => onPdfs(e.target.files));
  $('csvs').addEventListener('change', (e) => onCsvs(e.target.files));
  $('master').addEventListener('change', (e) => onMaster(e.target.files[0]));
  $('clear1').addEventListener('click', () => {
    S.pdfs = []; S.csvRows = []; S.csvNames = []; S.master = null; S.result = null;
    ['pdfs', 'csvs', 'master'].forEach((id) => { $(id).value = ''; });
    ['pdfName', 'csvName', 'masterName'].forEach((id) => { $(id).textContent = '未選択'; });
    build(); setStatus('①をクリアしました。');
  });
  build();
}
if (typeof document !== 'undefined') init();
