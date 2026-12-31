/*
 * EMAバンド画像作成（ブラウザ版）
 * 入力：歩み値集計表（xlsx、複数可。記録シートと判定シートだけを読む）と銘柄リスト（md）
 *       v1.5から、2027年の記録ファイル（記録_歩み値_2027.xlsx）と判定ファイル（判定_歩み値_2027.xlsx）も読む。
 *       ファイルの名前ではなく中身（シートと列の名前）で見分ける
 * 出力：全銘柄のPDF（A4横・1ページ1銘柄・リストの順）と、PNG出力に○の銘柄のPNG（zip）
 * 表示の仕様は Python の試作（ema_band_chart.py の dark 表示）に合わせている
 */
'use strict';

const APP_VERSION = 'v1.5';
// v1.1：判定シートの値が空の行を「合わない行」と数えない
// v1.2：記録が途中から始まる銘柄は横軸を最初の記録日から／中段の説明と凡例を枠の外へ／▼が切れないよう余白／PDFを小さく
// v1.5：記録ファイル・判定ファイル（2027年から）に対応。判定ファイルの判定は日付とコードで結び付ける。
//       日足の情報ファイル（全銘柄・1ファイル。デイトレのページが読む）を書き出す
// v1.4：信用残CSV（なくてもよい）を読み、信用買い・売りの平均単価の線と、信用倍率・残高の増減を描く
// v1.3：需給の帯（直近120件の売買代金を価格帯に割り振った帯と、右側の価格帯ごとの代金の欄）を追加。②で表示を切り替え
const PDF_SCALE = 1.6;     // PDFに貼る画像：2240×1600（A4横で約200dpi）
const PDF_QUALITY = 0.85;
const DEF_DAYS = 60;
const RATIOS = [2, 3, 4, 5, 10, 20, 25, 50, 100];
const MISSING_WARN = 5;          // 表示期間に欠けた営業日がこの日数以上ならお知らせ
const FONT = '"Noto Sans JP","Noto Sans CJK JP","Hiragino Sans","Yu Gothic UI","Yu Gothic","Meiryo",sans-serif';

const REC_COLS = {
  date: '日付', code: 'コード', name: '銘柄名', open: '当日始値', close: '当日終値', high: '当日高値',
  low: '当日安値', poc: '最大出来高価格帯', total: '合計金額',
  ihb: '機関高_買い', imb: '機関中_買い', ihs: '機関高_売り', ims: '機関中_売り', rb: '個人_買い', rs: '個人_売り',
  vaL: '7割範囲_下端', vaH: '7割範囲_上端',   // Ver4.17から。ない古いブックは安値〜高値に均等に割り振る
  cover: '約定のあった1分間の割合', vwap: 'VWAP', zpoc: 'ザラバ最大出来高価格帯',   // v1.5：記録ファイルから（日足の情報に使う）
  bigNet: '大口ネット率',
};
const REC_NEED = ['date', 'code', 'close', 'high', 'low', 'poc', 'total', 'ihb', 'imb', 'ihs', 'ims', 'rb', 'rs'];
const JUD_COLS = {
  date: '日付', code: 'コード',
  U: '新押し目（下落×大口買い×個人売り）', V: '要注意（安値引け×TWAP）', W: '逆行吸収（補助）',
  X: '機関吸収型押し目（補助）', AA: '上昇×大口買い（補助）', F: '見送り判定',
};
// v1.5：判定ファイル（判定シート・旧ルールシート）の列の名前。判定の種類の列があれば判定ファイルとみなす
const JUD2_COLS = {
  date: '日付', code: 'コード', kind: '判定の種類',
  U: '新押し目', V: '要注意', W: '逆行吸収', X: '機関吸収型押し目', AA: '上昇×大口買い', E: '押し目判定',
};
const OLD2_COLS = { date: '日付', code: 'コード', F: '見送り判定' };
const JKEYS = ['U', 'V', 'W', 'X', 'AA', 'F'];

// dark 表示の色（試作と同じ）
const C = {
  bg: '#3a3a3a', ax: '#000000', fg: '#ffffff', sub: '#dddddd', grid: '#262626', spine: '#666666',
  band20: '#b8860b', band5: '#2aa1b3', ema20: '#f5d000', ema5: '#5fd3f3',
  green: '#2fd04a', red: '#ff3b52', up: '#33dd33', dn: '#e8303f', poc: '#9d4edd', spike: '#ffd84d',
  u: '#7CFC00', aux: '#cfcfcf', v: '#ffa500', f: '#9a9a9a',
  vin: '#4da3ff', vout: '#7a5560', ma: '#f5d000', inst: '#4da3ff', ret: '#ff9f43',
  zero: '#666666', a20: 0.35, a5: 0.35, agap: 0.75, axleg: '#1a1a1a',
};
const PT = 1.389;               // 試作の1ポイントを、この図の座標（1400×1000）に直す倍率

const S = {
  margin: null,     // 信用残CSV {code: Map(date→値)}
  books: [],        // 読み込んだブック {name, rows, first, last, judgeOk, mismatch}
  bookNames: '',
  list: null,       // [{code, name, png}]
  merged: null,     // {byCode: Map, cal: [], notices: []}
  charts: [],       // 作成できた銘柄 [{code, name, png, d}]
  notices: [],
  idx: 0,
};

const $ = (id) => document.getElementById(id);
const sleep = () => new Promise((r) => setTimeout(r, 0));

/* ---------- 値の読み取り ---------- */
function num(v) {
  if (typeof v === 'number') return Number.isFinite(v) ? v : NaN;
  if (typeof v === 'string' && v.trim() !== '') {
    const x = parseFloat(v.replace(/[,，]/g, ''));
    return Number.isFinite(x) ? x : NaN;
  }
  return NaN;
}
function pad2(n) { return String(n).padStart(2, '0'); }
function toDate(v) {
  if (typeof v === 'number' && v > 20000 && v < 80000) {
    const d = new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 864e5);
    return d.toISOString().slice(0, 10);
  }
  if (v instanceof Date && !isNaN(v)) return `${v.getFullYear()}-${pad2(v.getMonth() + 1)}-${pad2(v.getDate())}`;
  if (typeof v === 'string') {
    const m = v.match(/(\d{4})[\/\-.年](\d{1,2})[\/\-.月](\d{1,2})/);
    if (m) return `${m[1]}-${pad2(m[2])}-${pad2(m[3])}`;
  }
  return null;
}
function codeStr(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'number') return String(Math.round(v));
  return String(v).trim();
}
const md = (d) => `${d.slice(5, 7)}/${d.slice(8, 10)}`;
const ymdSlash = (d) => d.replace(/-/g, '/');
const ymd8 = (d) => d.replace(/-/g, '');
const has = (s, w) => typeof s === 'string' && s.includes(w);

function headerMap(rows, cols) {
  for (let r = 0; r < Math.min(rows.length, 6); r++) {
    const row = rows[r] || [];
    const idx = {};
    row.forEach((c, i) => { if (typeof c === 'string') idx[c.trim()] = i; });
    if ('日付' in idx && 'コード' in idx) {
      const map = {};
      for (const [k, name] of Object.entries(cols)) map[k] = name in idx ? idx[name] : -1;
      return { hr: r, map };
    }
  }
  return null;
}

/* ---------- ブックの読み込み ---------- */
async function readBook(file) {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, {
    type: 'array', sheets: ['記録', '判定', '旧ルール'], dense: true,
    cellFormula: false, cellHTML: false, cellText: false, cellStyles: false,
  });
  const opt = { header: 1, raw: true, defval: null, blankrows: true };
  if (!wb.Sheets['記録']) {
    // v1.5：判定ファイル（記録シートがなく、判定シートに「判定の種類」の列がある）
    const jd = wb.Sheets['判定'] ? XLSX.utils.sheet_to_json(wb.Sheets['判定'], opt) : null;
    const h2 = jd ? headerMap(jd, JUD2_COLS) : null;
    if (h2 && h2.map.kind >= 0) return readJudgeFile(file.name, jd, h2, wb.Sheets['旧ルール'] ? XLSX.utils.sheet_to_json(wb.Sheets['旧ルール'], opt) : null);
    throw new Error(`${file.name}：記録シートが見つかりません（歩み値集計表・記録ファイル・判定ファイルのどれでもありません）`);
  }
  const rec = XLSX.utils.sheet_to_json(wb.Sheets['記録'], opt);
  const jud = wb.Sheets['判定'] ? XLSX.utils.sheet_to_json(wb.Sheets['判定'], opt) : null;

  const hR = headerMap(rec, REC_COLS);
  if (!hR) throw new Error(`${file.name}：記録シートの見出し（日付・コード）が見つかりません`);
  const miss = REC_NEED.filter((k) => hR.map[k] < 0).map((k) => REC_COLS[k]);
  if (miss.length) throw new Error(`${file.name}：記録シートに次の列がありません：${miss.join('、')}`);
  const hJ = jud ? headerMap(jud, JUD_COLS) : null;

  const R = hR.map, J = hJ ? hJ.map : null;
  const rows = [];
  let mismatch = 0, judgeFilled = 0;
  for (let i = hR.hr + 1; i < rec.length; i++) {
    const r = rec[i];
    if (!r) continue;
    const code = codeStr(r[R.code]);
    const date = toDate(r[R.date]);
    if (!code || !date) continue;
    const o = {
      date, code, name: R.name >= 0 && r[R.name] != null ? String(r[R.name]) : '',
      open: R.open >= 0 ? num(r[R.open]) : NaN,
      close: num(r[R.close]), high: num(r[R.high]), low: num(r[R.low]), poc: num(r[R.poc]),
      turnover: num(r[R.total]) / 1e8,
      inst: num(r[R.ihb]) + num(r[R.imb]) - num(r[R.ihs]) - num(r[R.ims]),
      instAny: [R.ihb, R.imb, R.ihs, R.ims].some((c) => { const v = num(r[c]); return Number.isFinite(v) && v !== 0; }),
      vaL: R.vaL >= 0 ? num(r[R.vaL]) : NaN, vaH: R.vaH >= 0 ? num(r[R.vaH]) : NaN,
      cover: R.cover >= 0 ? num(r[R.cover]) : NaN, vwap: R.vwap >= 0 ? num(r[R.vwap]) : NaN,
      zpoc: R.zpoc >= 0 ? num(r[R.zpoc]) : NaN, bigNet: R.bigNet >= 0 ? num(r[R.bigNet]) : NaN, kind: '',
      ret: num(r[R.rb]) - num(r[R.rs]),
      U: '', V: '', W: '', X: '', AA: '', F: '',
    };
    if (J) {
      // 判定シートは記録シートと同じ行番号で対応する。日付とコードが合わない行は判定を使わない
      const j = jud[i - hR.hr + hJ.hr];
      const jd = j ? toDate(j[J.date]) : null, jc = j ? codeStr(j[J.code]) : '';
      if (!jd && !jc) {
        // 判定シートの値がまだ計算されていない行（開いて保存する前のファイルなど）。ずれとは数えない
      } else if (jd === date && jc === code) {
        for (const k of ['U', 'V', 'W', 'X', 'AA', 'F']) {
          const v = J[k] >= 0 ? j[J[k]] : null;
          o[k] = v == null ? '' : String(v);
        }
        if (o.U || o.V || o.F || o.W || o.X || o.AA) judgeFilled++;
      } else {
        mismatch++;
      }
    }
    rows.push(o);
  }
  if (!rows.length) throw new Error(`${file.name}：記録シートにデータがありません`);
  const dates = rows.map((x) => x.date).sort();
  return {
    type: hJ ? 'book' : 'kiroku',
    name: file.name, rows, first: dates[0], last: dates[dates.length - 1],
    hasJudge: !!hJ, judgeFilled, mismatch, hasVA: R.vaL >= 0 && R.vaH >= 0,
  };
}

// v1.5：判定ファイル。判定は日付＋コードで記録の行に結び付ける（行の順番に関係しない）
function readJudgeFile(name, jd, h2, old) {
  const J = h2.map, judge = new Map();
  for (let i = h2.hr + 1; i < jd.length; i++) {
    const j = jd[i];
    if (!j) continue;
    const date = toDate(j[J.date]), code = codeStr(j[J.code]);
    if (!date || !code) continue;
    const o = { F: '' };
    for (const k of ['U', 'V', 'W', 'X', 'AA', 'kind']) o[k] = J[k] >= 0 && j[J[k]] != null ? String(j[J[k]]) : '';
    judge.set(date + '|' + code, o);
  }
  if (old) {
    const ho = headerMap(old, OLD2_COLS);
    if (ho && ho.map.F >= 0) {
      for (let i = ho.hr + 1; i < old.length; i++) {
        const j = old[i];
        if (!j) continue;
        const key = toDate(j[ho.map.date]) + '|' + codeStr(j[ho.map.code]);
        const o = judge.get(key);
        if (o && j[ho.map.F] != null) o.F = String(j[ho.map.F]);
      }
    }
  }
  if (!judge.size) throw new Error(`${name}：判定シートにデータがありません`);
  const dates = [...judge.keys()].map((k) => k.slice(0, 10)).sort();
  return { type: 'judge', name, rows: [], judge, first: dates[0], last: dates[dates.length - 1], hasJudge: true, judgeFilled: judge.size, mismatch: 0, hasVA: true };
}

/* ---------- 銘柄リスト ---------- */
function parseList(text) {
  const lines = text.split(/\r?\n/).map((l) => l.trim()).filter((l) => l.startsWith('|'));
  const cells = lines.map((l) => l.replace(/^\||\|$/g, '').split('|').map((c) => c.trim()));
  const hi = cells.findIndex((c) => c.includes('銘柄コード'));
  if (hi < 0) throw new Error('銘柄リストに「銘柄コード」の見出しがありません');
  const h = cells[hi];
  const ic = h.indexOf('銘柄コード'), iname = h.indexOf('銘柄名称'), ipng = h.indexOf('PNG出力');
  const out = [], seen = new Set();
  for (const c of cells.slice(hi + 1)) {
    if (/^[-:\s]*$/.test(c.join(''))) continue;
    const code = (c[ic] || '').trim();
    if (!code || code === '-' || seen.has(code)) continue;
    seen.add(code);
    out.push({ code, name: iname >= 0 ? (c[iname] || '').trim() : '', png: ipng >= 0 && (c[ipng] || '').includes('○') });
  }
  if (!out.length) throw new Error('銘柄リストに銘柄がありません');
  return out;
}

/* ---------- 複数ブックの結合 ---------- */
function mergeBooks(books) {
  const notices = [];
  // 最新データの日が新しいファイルを後にする（同じ日なら、歩み値集計表より記録ファイルを後にして優先する）
  const rank = { book: 0, kiroku: 1, judge: 2 };
  const order = [...books].sort((a, b) => (a.last < b.last ? -1 : a.last > b.last ? 1 : rank[a.type] - rank[b.type]));
  const map = new Map();
  const diffs = new Map();
  for (const b of order) {
    if (b.type === 'judge') continue;
    for (const r of b.rows) {
      const key = r.date + '|' + r.code;
      const old = map.get(key);
      if (old && old.src !== b.name) {
        const same = ['close', 'high', 'low'].every((k) => (isNaN(old[k]) && isNaN(r[k])) || Math.abs(old[k] - r[k]) < 1e-9);
        if (!same) {
          const dk = `${old.src}→${b.name}`;
          diffs.set(dk, (diffs.get(dk) || 0) + 1);
        }
      }
      const nr = { ...r, src: b.name };     // 最新データの日が新しいブックの行を使う
      // v1.5：記録ファイルの行には判定がないため、前のブックの判定を控えておく（判定ファイルに行がなければこれを使う）
      if (old && b.type === 'kiroku') nr.prevJ = old.prevJ || Object.fromEntries(JKEYS.map((k) => [k, old[k] || '']));
      map.set(key, nr);
    }
  }
  for (const [k, n] of diffs) {
    const [a, b] = k.split('→');
    notices.push(`${a} と ${b} で、同じ銘柄・同じ日の値が違う行が ${n} 件あります（新しいほうの ${b} の値を使いました）`);
  }
  // v1.5：判定ファイルの判定を、日付とコードが同じ行に入れる（判定ファイルが複数なら新しいほうを優先）
  let applied = 0, orphan = 0;
  for (const b of order.filter((x) => x.type === 'judge')) {
    for (const [key, j] of b.judge) {
      const r = map.get(key);
      if (!r) { orphan++; continue; }
      for (const k of JKEYS) r[k] = j[k] || '';
      r.kind = j.kind || '';
      r.judged = true;
      applied++;
    }
  }
  for (const r of map.values()) if (r.prevJ && !r.judged) for (const k of JKEYS) r[k] = r.prevJ[k];
  if (orphan) notices.push(`判定ファイルの ${orphan} 行は、記録に同じ日付・コードの行がないため使いませんでした`);
  const kir = order.filter((x) => x.type === 'kiroku');
  if (kir.length && !order.some((x) => x.type === 'judge')) notices.push('記録ファイルの日の判定のマークは出ません（判定ファイルもいっしょに選ぶと出ます）');
  const byCode = new Map();
  const calSet = new Set();
  for (const r of map.values()) {
    calSet.add(r.date);
    if (!byCode.has(r.code)) byCode.set(r.code, []);
    byCode.get(r.code).push(r);
  }
  for (const a of byCode.values()) a.sort((x, y) => (x.date < y.date ? -1 : 1));
  const cal = [...calSet].sort();
  return { byCode, cal, notices };
}

/* ---------- 銘柄ごとの計算 ---------- */
function emaArr(a, n) {
  const k = 2 / (n + 1);
  let e = NaN;
  return a.map((x) => {
    if (isNaN(x)) return e;
    e = isNaN(e) ? x : x * k + e * (1 - k);
    return e;
  });
}
function rollMean(a, n, minp) {
  return a.map((_, i) => {
    let s = 0, c = 0;
    for (let j = Math.max(0, i - n + 1); j <= i; j++) if (!isNaN(a[j])) { s += a[j]; c++; }
    return c >= minp ? s / c : NaN;
  });
}

function prepare(code, name, src, notices) {
  let rows = src.filter((r) => r.close > 0 && !isNaN(r.high) && !isNaN(r.low)).map((r) => ({ ...r }));
  if (!rows.length) return null;
  // 分割・併合：終値が前の記録の約1/k（または約k倍）なら、それより前の株価をkで割る（掛ける）
  const P = ['open', 'close', 'high', 'low', 'poc', 'vaL', 'vaH'];
  const splits = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i].close / rows[i - 1].close;
    if (r >= 0.6 && r <= 1.7) continue;
    const split = r < 0.6;
    const raw = split ? 1 / r : r;
    const k = RATIOS.reduce((b, c) => (Math.abs(raw - c) / c < Math.abs(raw - b) / b ? c : b));
    if (Math.abs(raw - k) / k < 0.15) {
      for (let j = 0; j < i; j++) for (const p of P) if (!isNaN(rows[j][p])) rows[j][p] = split ? rows[j][p] / k : rows[j][p] * k;
      splits.push({ date: rows[i].date, f: split ? 1 / k : k });   // この日より前の値に掛ける倍率
      notices.push(`${code}：${md(rows[i].date)}に終値が約${split ? '1/' + k : k + '倍'}。${split ? '分割' : '併合'}として補正しました`);
    } else {
      notices.push(`${code}：${md(rows[i].date)}の値動き（前の記録の${r.toFixed(2)}倍）が標準の比率に合いません。補正せず表示します`);
    }
  }
  for (let i = 0; i < rows.length; i++) {
    const prev = i > 0 ? rows[i - 1].close : rows[i].close;
    if (isNaN(rows[i].open) || rows[i].open <= 0) rows[i].open = prev;
  }
  const col = (k) => rows.map((r) => r[k]);
  const out = { hi5: emaArr(col('high'), 5), lo5: emaArr(col('low'), 5), cl5: emaArr(col('close'), 5),
    hi20: emaArr(col('high'), 20), lo20: emaArr(col('low'), 20), cl20: emaArr(col('close'), 20),
    ma20: rollMean(col('turnover'), 20, 5) };
  rows.forEach((r, i) => {
    for (const k of Object.keys(out)) r[k] = out[k][i];
    r.gap = r.lo5 > r.hi20 ? 1 : r.hi5 < r.lo20 ? -1 : 0;
  });
  return { code, name: name || rows[rows.length - 1].name, rows, zones: calcZones(rows), margin: calcMargin(code, splits) };
}

/* ---------- 信用需給（信用残CSV） ---------- */
const MG = { minSell: 10000, back: 5 };    // 売りの平均は売残1万株以上の日だけ描く／増減は5回前の申込み日と比べる
const MCOL = { buy: '#ff8fd0', sell: '#f2f2f2' };
function parseMarginCsv(text) {
  const lines = text.replace(/^\uFEFF/, '').split(/\r?\n/).filter((l) => l.trim());
  const head = splitCsv(lines[0]);
  const need = ['申込み日', 'コード', '売残_一般_株数', '売残_一般_金額', '売残_制度_株数', '売残_制度_金額', '買残_一般_株数', '買残_一般_金額', '買残_制度_株数', '買残_制度_金額'];
  const ix = Object.fromEntries(need.map((k) => [k, head.indexOf(k)]));
  const miss = need.filter((k) => ix[k] < 0);
  if (miss.length) throw new Error(`信用残CSVに次の列がありません：${miss.join('、')}`);
  const out = new Map();
  for (const l of lines.slice(1)) {
    const c = splitCsv(l), n = (k) => parseFloat(c[ix[k]] || '0') || 0;
    const r = { date: c[ix['申込み日']], sS: n('売残_一般_株数') + n('売残_制度_株数'), sV: n('売残_一般_金額') + n('売残_制度_金額'),
      bS: n('買残_一般_株数') + n('買残_制度_株数'), bV: n('買残_一般_金額') + n('買残_制度_金額') };
    const code = c[ix['コード']];
    if (!out.has(code)) out.set(code, new Map());
    out.get(code).set(r.date, r);
  }
  return out;
}
function splitCsv(l) {
  const out = []; let f = '', q = false;
  for (let i = 0; i < l.length; i++) {
    const ch = l[i];
    if (q) { if (ch === '"') { if (l[i + 1] === '"') { f += '"'; i++; } else q = false; } else f += ch; }
    else if (ch === '"') q = true; else if (ch === ',') { out.push(f); f = ''; } else f += ch;
  }
  out.push(f); return out;
}
function calcMargin(code, splits) {
  const m = S.margin && S.margin.get(code);
  if (!m) return null;
  const days = [...m.values()].sort((a, b) => (a.date < b.date ? -1 : 1)).map((r) => {
    let f = 1;
    splits.forEach((s) => { if (r.date < s.date) f *= s.f; });      // 分割の前の日の単価は、株価と同じ倍率で直す
    return { ...r, buyAvg: r.bS > 0 ? (r.bV / r.bS) * f : NaN, sellAvg: r.sS >= MG.minSell ? (r.sV / r.sS) * f : NaN };
  });
  return { days, byDate: new Map(days.map((d) => [d.date, d])) };
}

/* ---------- 需給の帯（Python参照版 zones_ref.py v1.0 と同じ計算） ---------- */
const Z = { period: 120, nbins: 60, k: 1.3, maxz: 4, minShare: 0.02, net: 3, vaShare: 0.7 };
const ZWORD = { buy: '機関買い優勢', sell: '機関売り優勢', even: '拮抗' };
const ZCOL = { buy: '#4da3ff', sell: '#ff3b52' };
const ZEDGE = { buy: '#4da3ff', sell: '#ff3b52', even: '#cfcfcf' };
const fmtNet = (v) => `${v >= 0 ? '+' : '−'}${Math.abs(v).toFixed(1)}pt`;
function calcZones(rows) {
  const p = rows.slice(-Z.period);
  const out = { n: p.length, vaDays: 0, hasNet: p.some((r) => r.instAny), zones: [], shares: null, lo: NaN, hi: NaN };
  if (!p.length) return out;
  const lo = Math.min(...p.map((r) => r.low)), hi = Math.max(...p.map((r) => r.high));
  out.lo = lo; out.hi = hi;
  if (!(hi > lo)) return out;
  const NB = Z.nbins;
  const edges = Array.from({ length: NB + 1 }, (_, i) => lo + ((hi - lo) * i) / NB);
  const amt = new Float64Array(NB), net = new Float64Array(NB);
  const spread = (a, b, money, n) => {
    if (b <= a) {
      let i = 0;
      while (i < NB && edges[i + 1] <= a) i++;      // a を含む区切り（右端は最後の区切り）
      i = Math.min(NB - 1, i);
      amt[i] += money; net[i] += money * n; return;
    }
    for (let i = 0; i < NB; i++) {
      const ov = Math.min(edges[i + 1], b) - Math.max(edges[i], a);
      if (ov > 0) { const m = (money * ov) / (b - a); amt[i] += m; net[i] += m * n; }
    }
  };
  for (const r of p) {
    const money = r.turnover;
    if (!(money > 0)) continue;
    const n = Number.isFinite(r.inst) ? r.inst : 0;
    if (Number.isFinite(r.vaL) && Number.isFinite(r.vaH) && r.vaL > 0 && r.vaH >= r.vaL) {
      out.vaDays++;
      spread(r.vaL, r.vaH, money * Z.vaShare, n);
      spread(r.low, r.high, money * (1 - Z.vaShare), n);
    } else {
      spread(r.low, r.high, money, n);
    }
  }
  let total = 0;
  for (let i = 0; i < NB; i++) total += amt[i];
  if (!(total > 0)) return out;
  const mean = total / NB;
  const zs = [];
  for (let i = 0; i < NB;) {
    if (amt[i] > mean * Z.k) {
      let j = i;
      while (j + 1 < NB && amt[j + 1] > mean * Z.k) j++;
      let a = 0, nn = 0;
      for (let t = i; t <= j; t++) { a += amt[t]; nn += net[t]; }
      nn /= a;
      const kind = !out.hasNet ? 'even' : nn >= Z.net ? 'buy' : nn <= -Z.net ? 'sell' : 'even';
      zs.push({ lo: edges[i], hi: edges[j + 1], share: a / total, net: nn, kind, b0: i, b1: j });
      i = j + 1;
    } else i++;
  }
  const close = p[p.length - 1].close;
  out.zones = zs.filter((z) => z.share >= Z.minShare).sort((x, y) => y.share - x.share).slice(0, Z.maxz);
  out.zones.forEach((z) => { z.pos = z.lo > close ? '上値' : z.hi < close ? '下値' : '現在値'; });
  out.shares = Array.from(amt, (v) => v / total);
  out.edges = edges;
  return out;
}
function fmtPrice(v) {
  return v < 1000 ? v.toLocaleString('ja-JP', { minimumFractionDigits: 1, maximumFractionDigits: 1 }) : Math.round(v).toLocaleString('ja-JP');
}

/* ---------- 描画 ---------- */
function niceTicks(lo, hi, maxN) {
  const span = hi - lo;
  if (!(span > 0)) return [lo];
  const raw = span / maxN;
  const p = Math.pow(10, Math.floor(Math.log10(raw)));
  const step = [1, 2, 2.5, 5, 10].map((m) => m * p).find((s) => span / s <= maxN) || 10 * p;
  const out = [];
  for (let v = Math.ceil(lo / step) * step; v <= hi + step * 1e-9; v += step) out.push(Math.round(v / step) * step);
  return out;
}
function fmtTick(v) {
  const a = Math.abs(v);
  if (a >= 100 || Number.isInteger(v)) return String(Math.round(v));
  return String(+v.toFixed(a >= 10 ? 1 : 2));
}

function drawChart(stock, cal, days, scale, showZones) {
  const ZN = showZones && stock.zones ? stock.zones : null;   // 需給の帯を描くときは、右に欄を足し、下に説明を足す
  const MGN = stock.margin && stock.margin.days.length ? stock.margin : null;   // 信用需給を描くときは、下に1行足す
  const W = ZN ? 1660 : 1400, H = (ZN ? 1032 : 1000) + (MGN ? 20 : 0), SC = scale || 2;
  const cv = document.createElement('canvas');
  cv.width = W * SC; cv.height = H * SC;
  const g = cv.getContext('2d');
  g.scale(SC, SC);
  g.fillStyle = C.bg; g.fillRect(0, 0, W, H);

  // 記録が表示期間の途中から始まる銘柄は、横軸をその銘柄の最初の記録日から始める
  let win = cal.slice(-days);
  const first = stock.rows.length ? stock.rows[0].date : win[0];
  if (first > win[0]) win = win.filter((d) => d >= first);
  const pos = new Map(win.map((d, i) => [d, i]));
  const n = win.length;
  const pts = [];
  stock.rows.forEach((r) => { if (pos.has(r.date)) pts.push({ ...r, i: pos.get(r.date) }); });
  const fullLen = stock.rows.length;

  const PL = 82, PR = 1385;
  const P = { main: [76, 588], vol: [618, 778], net: [800, 962] };
  const X = (i) => PL + ((i + 1) / (n + 1)) * (PR - PL);
  const U = (PR - PL) / (n + 1);
  const font = (s, w) => { g.font = `${w || 400} ${s}px ${FONT}`; };

  function frame(key, lo, hi, nt) {
    const [t, b] = P[key];
    g.fillStyle = C.ax; g.fillRect(PL, t, PR - PL, b - t);
    const Y = (v) => b - ((v - lo) / (hi - lo)) * (b - t);
    const ticks = niceTicks(lo, hi, nt).filter((v) => v >= lo && v <= hi);
    g.strokeStyle = C.grid; g.lineWidth = 1;
    font(13); g.fillStyle = C.sub; g.textAlign = 'right'; g.textBaseline = 'middle';
    ticks.forEach((v) => {
      const y = Y(v);
      g.beginPath(); g.moveTo(PL, y); g.lineTo(PR, y); g.stroke();
      g.beginPath(); g.moveTo(PL - 5, y); g.lineTo(PL, y); g.strokeStyle = C.sub; g.stroke(); g.strokeStyle = C.grid;
      g.fillText(fmtTick(v), PL - 8, y);
    });
    return { t, b, Y };
  }
  function spine(key) {
    const [t, b] = P[key];
    g.strokeStyle = C.spine; g.lineWidth = 1; g.strokeRect(PL, t, PR - PL, b - t);
  }
  function clip(key) { const [t, b] = P[key]; g.save(); g.beginPath(); g.rect(PL, t, PR - PL, b - t); g.clip(); }
  function poly(xy, color, alpha) {
    if (xy.length < 3) return;
    g.globalAlpha = alpha; g.fillStyle = color; g.beginPath();
    xy.forEach(([x, y], k) => (k ? g.lineTo(x, y) : g.moveTo(x, y)));
    g.closePath(); g.fill(); g.globalAlpha = 1;
  }
  function band(Y, top, bot, color, alpha) {
    const ok = pts.filter((p) => !isNaN(p[top]) && !isNaN(p[bot]));
    poly(ok.map((p) => [X(p.i), Y(p[top])]).concat(ok.slice().reverse().map((p) => [X(p.i), Y(p[bot])])), color, alpha);
  }
  function fillWhere(Y, top, bot, color, alpha) {   // top>bot の所だけ塗る（境目は直線で補う）
    for (let k = 1; k < pts.length; k++) {
      const a = pts[k - 1], b = pts[k];
      const da = a[top] - a[bot], db = b[top] - b[bot];
      if (isNaN(da) || isNaN(db) || (da <= 0 && db <= 0)) continue;
      const xa = X(a.i), xb = X(b.i);
      if (da > 0 && db > 0) {
        poly([[xa, Y(a[top])], [xb, Y(b[top])], [xb, Y(b[bot])], [xa, Y(a[bot])]], color, alpha);
      } else {
        const t = da / (da - db), xc = xa + (xb - xa) * t, yc = Y(a[bot] + (b[bot] - a[bot]) * t);
        if (da > 0) poly([[xa, Y(a[top])], [xc, yc], [xa, Y(a[bot])]], color, alpha);
        else poly([[xc, yc], [xb, Y(b[top])], [xb, Y(b[bot])]], color, alpha);
      }
    }
  }
  function line(Y, key, color, lw, dash) {
    g.strokeStyle = color; g.lineWidth = lw * PT; g.setLineDash(dash ? [5 * lw * PT, 2.5 * lw * PT] : []);
    g.beginPath();
    let s = false;
    pts.forEach((p) => { if (isNaN(p[key])) return; const x = X(p.i), y = Y(p[key]); s ? g.lineTo(x, y) : g.moveTo(x, y); s = true; });
    g.stroke(); g.setLineDash([]);
  }
  function marker(type, x, y, size, color, filled) {
    const r = size / 2;
    g.beginPath();
    if (type === '^') { g.moveTo(x, y - r); g.lineTo(x + r, y + r * 0.8); g.lineTo(x - r, y + r * 0.8); g.closePath(); }
    if (type === 'v') { g.moveTo(x - r, y - r * 0.8); g.lineTo(x + r, y - r * 0.8); g.lineTo(x, y + r); g.closePath(); }
    if (type === 'D') { g.moveTo(x, y - r); g.lineTo(x + r * 0.75, y); g.lineTo(x, y + r); g.lineTo(x - r * 0.75, y); g.closePath(); }
    if (type === 'x') { g.moveTo(x - r * 0.7, y - r * 0.7); g.lineTo(x + r * 0.7, y + r * 0.7); g.moveTo(x + r * 0.7, y - r * 0.7); g.lineTo(x - r * 0.7, y + r * 0.7); }
    if (type === 'x') { g.strokeStyle = color; g.lineWidth = 2; g.stroke(); return; }
    if (filled) { g.fillStyle = color; g.fill(); } else { g.strokeStyle = color; g.lineWidth = 1.4; g.stroke(); }
  }
  const msz = (s) => Math.sqrt(s) * PT;    // 試作の点の大きさ（面積）を直径に直す

  // ---- 上段：値の範囲
  const rngs = pts.map((p) => p.high - p.low).sort((a, b) => a - b);
  const rng = rngs.length ? rngs[Math.floor(rngs.length / 2)] : 0;
  const vals = [];
  pts.forEach((p) => {
    vals.push(p.high, p.low, p.hi5, p.lo5, p.hi20, p.lo20, p.poc);
    const mU = has(p.U, '○'), mA = has(p.W, '○') || has(p.X, '○') || has(p.AA, '○');
    if (mU || mA) vals.push(p.low - rng * 0.6);
    if (has(p.V, '要注意')) vals.push(p.low - rng * 1.3);
    if (has(p.F, '見送り')) vals.push(p.high + rng * 0.6);
  });
  const fin = vals.filter((v) => Number.isFinite(v));
  let lo = Math.min(...fin), hi = Math.max(...fin);
  if (!(hi > lo)) { lo -= 1; hi += 1; }
  const m5 = (hi - lo) * 0.05; lo -= m5; hi += m5;

  // ---- 目盛りの位置（最終日＋売買代金が多い日を中心に）
  const ratioAt = new Map(pts.map((p) => [p.i, p.ma20 > 0 ? p.turnover / p.ma20 : 0]));
  const spikes = [...ratioAt.entries()].filter(([, v]) => v >= 1.5).sort((a, b) => b[1] - a[1]).map(([i]) => i);
  const ticks = [n - 1];
  const spikeSet = new Set((ratioAt.get(n - 1) || 0) >= 1.5 ? [n - 1] : []);
  const minGap = Math.max(2, Math.floor(n / 20));
  for (const i of spikes) {
    if (ticks.length >= 12) break;
    if (ticks.every((t) => Math.abs(i - t) >= minGap)) { ticks.push(i); spikeSet.add(i); }
  }
  for (let i = 0; i < n; i += Math.max(1, Math.floor(n / 8))) if (ticks.every((t) => Math.abs(i - t) >= minGap + 1)) ticks.push(i);
  ticks.sort((a, b) => a - b);

  // ---- 上段
  const M = frame('main', lo, hi, 8);
  const vgrid = (key) => { const [t, b] = P[key]; g.strokeStyle = C.grid; g.lineWidth = 1; ticks.forEach((i) => { g.beginPath(); g.moveTo(X(i), t); g.lineTo(X(i), b); g.stroke(); g.beginPath(); g.moveTo(X(i), b); g.lineTo(X(i), b + 5); g.strokeStyle = C.sub; g.stroke(); g.strokeStyle = C.grid; }); };
  vgrid('main');
  clip('main');
  const zIn = [], zOut = [];
  if (ZN) {
    ZN.zones.forEach((z, k) => ((z.hi < lo || z.lo > hi) ? zOut : zIn).push({ ...z, k }));
    zIn.forEach((z) => {
      const y1 = M.Y(Math.min(z.hi, hi)), y2 = M.Y(Math.max(z.lo, lo));
      if (z.kind === 'even') { g.globalAlpha = 0.55; g.fillStyle = hatch(); g.fillRect(PL, y1, PR - PL, y2 - y1); g.globalAlpha = 1; }
      else { g.globalAlpha = 0.18; g.fillStyle = ZCOL[z.kind]; g.fillRect(PL, y1, PR - PL, y2 - y1); g.globalAlpha = 1; }
      g.globalAlpha = 0.8; g.strokeStyle = ZEDGE[z.kind]; g.lineWidth = 0.9 * PT;
      [z.lo, z.hi].forEach((v) => { if (v >= lo && v <= hi) { g.beginPath(); g.moveTo(PL, M.Y(v)); g.lineTo(PR, M.Y(v)); g.stroke(); } });
      g.globalAlpha = 1;
    });
  }
  band(M.Y, 'hi20', 'lo20', C.band20, C.a20);
  band(M.Y, 'hi5', 'lo5', C.band5, C.a5);
  line(M.Y, 'cl20', C.ema20, 1.6, true);
  line(M.Y, 'cl5', C.ema5, 1.5, true);
  fillWhere(M.Y, 'lo5', 'hi20', C.green, C.agap);
  fillWhere(M.Y, 'lo20', 'hi5', C.red, C.agap);
  const meanClose = pts.reduce((s, p) => s + p.close, 0) / Math.max(1, pts.length);
  pts.forEach((p) => {
    const x = X(p.i), color = p.close >= p.open ? C.up : C.dn;
    g.strokeStyle = color; g.lineWidth = 1 * PT;
    g.beginPath(); g.moveTo(x, M.Y(p.high)); g.lineTo(x, M.Y(p.low)); g.stroke();
    const h = Math.max(Math.abs(p.close - p.open), meanClose * 0.0005);
    const bot = Math.min(p.open, p.close);
    g.fillStyle = color; g.fillRect(x - U * 0.31, M.Y(bot + h), U * 0.62, M.Y(bot) - M.Y(bot + h));
  });
  // 信用買い・売りの平均単価（申込み日ごと）。表示の範囲を外れた分は描かず、下の行で知らせる
  const mgOut = [];
  if (MGN) {
    for (const [key, col] of [['buyAvg', MCOL.buy], ['sellAvg', MCOL.sell]]) {
      const xy = pts.map((p) => { const d = MGN.byDate.get(p.date); return d && Number.isFinite(d[key]) ? [X(p.i), d[key]] : null; });
      g.strokeStyle = col; g.lineWidth = 1.6 * PT; g.setLineDash(key === 'buyAvg' ? [2, 3] : [6, 3, 1.5, 3]);
      g.beginPath(); let on = false;
      // 信用残CSVに抜けている日は、前後の日を線でつなぐ
      xy.forEach((q) => { if (!q) return; const y = M.Y(q[1]); on ? g.lineTo(q[0], y) : g.moveTo(q[0], y); on = true; });
      g.stroke(); g.setLineDash([]);
      const lastQ = [...xy].reverse().find(Boolean);
      if (lastQ) {
        if (lastQ[1] > hi || lastQ[1] < lo) mgOut.push(`${key === 'buyAvg' ? '信用買い' : '信用売り'}の平均は表示範囲の${lastQ[1] > hi ? '上' : '下'}`);
        else {
          font(11, 700); const t = key === 'buyAvg' ? '信用買い平均' : '信用売り平均', tw = g.measureText(t).width;
          const ty = M.Y(lastQ[1]);
          g.globalAlpha = 0.75; g.fillStyle = '#000000'; g.fillRect(PR - tw - 10, ty - 8, tw + 8, 16); g.globalAlpha = 1;
          g.fillStyle = col; g.textAlign = 'right'; g.textBaseline = 'middle'; g.fillText(t, PR - 6, ty);
        }
      }
    }
  }
  pts.forEach((p) => {
    if (isNaN(p.poc)) return;
    g.strokeStyle = C.poc; g.lineWidth = 2.6 * PT;
    g.beginPath(); g.moveTo(X(p.i) - U * 0.42, M.Y(p.poc)); g.lineTo(X(p.i) + U * 0.42, M.Y(p.poc)); g.stroke();
  });
  pts.forEach((p) => {
    const x = X(p.i), yl = M.Y(p.low - rng * 0.6);
    const mU = has(p.U, '○');
    if (mU) marker('^', x, yl, msz(90), C.u, true);
    else if (has(p.W, '○') || has(p.X, '○') || has(p.AA, '○')) marker('^', x, yl, msz(60), C.aux, false);
    if (has(p.V, '要注意')) marker('D', x, M.Y(p.low - rng * 1.3), msz(40), C.v, true);
    if (has(p.F, '見送り')) marker('x', x, M.Y(p.high + rng * 0.6), msz(50), C.f);
  });
  g.restore();
  spine('main');
  if (ZN) zonePanel();

  // ---- 中段：売買代金
  const vmax = Math.max(1e-9, ...pts.map((p) => (isNaN(p.turnover) ? 0 : p.turnover * 1.04)), ...pts.map((p) => (isNaN(p.ma20) ? 0 : p.ma20)));
  const V = frame('vol', 0, vmax * 1.16, 4);   // 上に余白を取り、いちばん高い棒の▼が切れないようにする
  vgrid('vol');
  clip('vol');
  pts.forEach((p) => {
    if (isNaN(p.turnover)) return;
    g.fillStyle = p.inst > 0 ? C.vin : C.vout;
    g.fillRect(X(p.i) - U * 0.31, V.Y(p.turnover), U * 0.62, V.Y(0) - V.Y(p.turnover));
  });
  line(V.Y, 'ma20', C.ma, 1.1, false);
  pts.forEach((p) => { if ((ratioAt.get(p.i) || 0) >= 1.5) marker('v', X(p.i), V.Y(p.turnover * 1.04) - 4, msz(22), C.spike, true); });
  g.restore();
  spine('vol');
  // 説明と凡例は中段の枠の外（上段との間）に置き、棒に重ならないようにする
  {
    const yy = V.t - 11;
    font(11); g.textBaseline = 'middle'; g.textAlign = 'left'; g.fillStyle = C.sub;
    const t1 = '青＝機関買い越し　薄色＝機関売り越し';
    g.fillText(t1, PL + 2, yy);
    const lx = PL + 2 + g.measureText(t1).width + 18;
    g.strokeStyle = C.ma; g.lineWidth = 1.1 * PT; g.beginPath(); g.moveTo(lx, yy); g.lineTo(lx + 24, yy); g.stroke();
    font(11); g.fillStyle = C.sub; g.textAlign = 'left'; g.textBaseline = 'middle'; g.fillText('20日平均', lx + 30, yy);
    g.textAlign = 'right'; g.fillStyle = C.spike;
    g.fillText('▼・強調色の日付＝売買代金が20日平均の1.5倍以上の日', PR - 2, yy);
  }

  // ---- 下段：ネット率
  const nv = [0];
  pts.forEach((p) => { if (!isNaN(p.inst)) nv.push(p.inst); if (!isNaN(p.ret)) nv.push(p.ret); });
  let nlo = Math.min(...nv), nhi = Math.max(...nv);
  if (!(nhi > nlo)) { nlo -= 1; nhi += 1; }
  const nm = (nhi - nlo) * 0.05;
  const N = frame('net', nlo - nm, nhi + nm, 5);
  vgrid('net');
  clip('net');
  pts.forEach((p) => {
    const x = X(p.i);
    if (!isNaN(p.inst)) { g.fillStyle = C.inst; const y1 = N.Y(Math.max(0, p.inst)), y2 = N.Y(Math.min(0, p.inst)); g.fillRect(x - U * 0.4, y1, U * 0.4, y2 - y1); }
    if (!isNaN(p.ret)) { g.fillStyle = C.ret; const y1 = N.Y(Math.max(0, p.ret)), y2 = N.Y(Math.min(0, p.ret)); g.fillRect(x, y1, U * 0.4, y2 - y1); }
  });
  g.strokeStyle = C.zero; g.lineWidth = 0.8 * PT; g.beginPath(); g.moveTo(PL, N.Y(0)); g.lineTo(PR, N.Y(0)); g.stroke();
  g.restore();
  spine('net');
  legendBox(PL + 8, N.t + 6, [['patch', C.inst, '機関ネット率'], ['patch', C.ret, '個人ネット率']], 'left');

  // ---- 日付の目盛り
  font(13); g.textAlign = 'center'; g.textBaseline = 'top';
  ticks.forEach((i) => {
    const sp = spikeSet.has(i);
    font(13, sp ? 700 : 400); g.fillStyle = sp ? C.spike : C.sub;
    g.fillText(md(win[i]), X(i), P.net[1] + 9);
  });

  // ---- 縦軸の名前
  font(13); g.fillStyle = C.sub; g.textAlign = 'center'; g.textBaseline = 'middle';
  [['vol', '売買代金（億円）'], ['net', '買い−売り（pt）']].forEach(([k, t]) => {
    g.save(); g.translate(22, (P[k][0] + P[k][1]) / 2); g.rotate(-Math.PI / 2); g.fillText(t, 0, 0); g.restore();
  });

  // ---- 表題と凡例
  const last = pts.length ? pts[pts.length - 1] : null;
  const state = last ? ({ 1: '緑', '-1': '赤', 0: 'なし' })[last.gap] : 'なし';
  const warm = fullLen >= 60 ? '' : `　※記録${fullLen}日のため20EMA${ZN ? 'と帯' : ''}は参考値`;
  const stale = last && last.date < win[n - 1] ? `　※この銘柄の最終データ ${md(last.date)}` : '';
  font(18); g.fillStyle = C.fg; g.textAlign = 'center'; g.textBaseline = 'middle';
  let title = `${stock.code} ${stock.name}　日足EMAバンド　${ymdSlash(win[0])}〜${ymdSlash(win[n - 1])}　最新の隙間：${state}${warm}${stale}`;
  while (g.measureText(title).width > W - 40 && title.length > 10) title = title.slice(0, -2) + '…';
  g.fillText(title, W / 2, 24);
  legendRow(PL, 55, [
    ['dash', C.ema20, '終値20EMA'], ['dash', C.ema5, '終値5EMA'], ['patch', C.green, '隙間：緑'], ['patch', C.red, '隙間：赤'],
    ['poc', C.poc, '最大出来高価格帯'], ['^f', C.u, '新押し目（U）'], ['^o', C.aux, '補助（W・X・AA）'], ['D', C.v, '要注意（V）'], ['x', C.f, '見送り（F）'],
  ].concat(ZN ? [['zbuy', ZCOL.buy, '帯：機関買い優勢'], ['zsell', ZCOL.sell, '帯：機関売り優勢'], ['zeven', '', '帯：拮抗']] : []), ZN ? 13 : 22);
  if (MGN) {
    const L = MGN.days[MGN.days.length - 1], P0 = MGN.days[Math.max(0, MGN.days.length - 1 - MG.back)];
    const lastClose = stock.rows[stock.rows.length - 1].close;
    const pct = (a, b) => (b > 0 ? `${a >= b ? '+' : '−'}${Math.abs((a / b - 1) * 100).toFixed(1)}%` : '―');
    const y = 1000;
    let x = 14;
    font(11); g.textBaseline = 'middle'; g.textAlign = 'left';
    const seg = (t, c) => { g.fillStyle = c; g.fillText(t, x, y); x += g.measureText(t).width; };
    const dash = (c, pat) => { g.strokeStyle = c; g.lineWidth = 1.6 * PT; g.setLineDash(pat); g.beginPath(); g.moveTo(x, y); g.lineTo(x + 22, y); g.stroke(); g.setLineDash([]); x += 26; };
    seg(`信用需給（${md(L.date)}申込み）：`, '#dddddd');
    dash(MCOL.buy, [2, 3]);
    seg(Number.isFinite(L.buyAvg) ? `信用買い平均 ${fmtPrice(L.buyAvg)}円（終値は平均より${pct(lastClose, L.buyAvg)}）　` : '信用買い平均 ―　', MCOL.buy);
    dash(MCOL.sell, [6, 3, 1.5, 3]);
    seg(Number.isFinite(L.sellAvg) ? `信用売り平均 ${fmtPrice(L.sellAvg)}円　` : `信用売り平均 ―（売残${MG.minSell.toLocaleString()}株未満）　`, MCOL.sell);
    seg(`信用倍率 ${L.sS > 0 ? (L.bS / L.sS).toFixed(2) + '倍' : '―'}　${MG.back}回前（${md(P0.date)}）からの増減：買残 ${pct(L.bS, P0.bS)}・売残 ${pct(L.sS, P0.sS)}`, '#dddddd');
    if (mgOut.length) seg('　※' + mgOut.join('・'), C.spike);
  }
  if (ZN) {
    font(11); g.textAlign = 'left'; g.textBaseline = 'middle';
    if (zOut.length) {
      g.fillStyle = C.spike;
      g.fillText('範囲外の帯：' + zOut.map((z) => `${z.lo > hi ? '▲' : '▼'}${fmtPrice(z.lo)}〜${fmtPrice(z.hi)} ${ZWORD[z.kind]} ${fmtNet(z.net)} 代金${Math.round(z.share * 100)}%`).join('　'), 14, 1000 + (MGN ? 20 : 0));
    }
    g.fillStyle = '#bbbbbb';
    let note = `需給の帯：直近${ZN.n}営業日（うち7割範囲のある日${ZN.vaDays}日）の売買代金を60の価格帯に割り振り、平均の1.3倍を超える価格帯をつなげた帯（最大4本・代金2%以上）。`
      + '色は帯の中の機関ネット率（+3pt以上＝機関買い優勢／−3pt以下＝機関売り優勢／その間＝拮抗）';
    if (!ZN.hasNet) note += '。この銘柄は機関の約定がないため、帯はすべて拮抗';
    if (!ZN.zones.length) note += '。帯の基準に届く価格帯はありません';
    g.fillText(note, 14, 1019 + (MGN ? 20 : 0));
  }
  return cv;

  // 右側の欄：価格帯ごとの代金の割合（横向きの棒）と帯のラベル。縦軸は上段とそろえる
  function zonePanel() {
    const [t, b] = P.main, x0 = PR + 40, x1 = W - 60;
    g.fillStyle = C.ax; g.fillRect(x0, t, x1 - x0, b - t);
    font(14); g.fillStyle = C.fg; g.textAlign = 'center'; g.textBaseline = 'middle';
    g.fillText('需給の帯', (x0 + x1) / 2, t - 12);
    const sh = ZN.shares || [], ed = ZN.edges || [];
    const smax = Math.max(1e-9, ...sh) * 100, xmax = smax * 2.35;
    const XS = (v) => x0 + (v / xmax) * (x1 - x0);
    // 縦軸の目盛り（右側）と横の目盛り
    font(12); g.fillStyle = C.sub; g.textAlign = 'left'; g.textBaseline = 'middle';
    niceTicks(lo, hi, 8).filter((v) => v >= lo && v <= hi).forEach((v) => {
      const y = M.Y(v);
      g.strokeStyle = C.grid; g.lineWidth = 1; g.beginPath(); g.moveTo(x0, y); g.lineTo(x1, y); g.stroke();
      g.strokeStyle = C.sub; g.beginPath(); g.moveTo(x1, y); g.lineTo(x1 + 4, y); g.stroke();
      g.fillText(fmtTick(v), x1 + 6, y);
    });
    g.textAlign = 'center'; g.textBaseline = 'top';
    niceTicks(0, xmax, 4).filter((v) => v <= xmax).forEach((v) => {
      const x = XS(v);
      g.strokeStyle = C.grid; g.beginPath(); g.moveTo(x, t); g.lineTo(x, b); g.stroke();
      g.fillStyle = C.sub; g.fillText(fmtTick(v), x, b + 4);
    });
    font(11); g.fillText('価格帯ごとの代金の割合（%）', (x0 + x1) / 2, b + 19);
    g.save(); g.beginPath(); g.rect(x0, t, x1 - x0, b - t); g.clip();
    const kindAt = new Array(sh.length).fill('');
    ZN.zones.forEach((z) => { for (let i = z.b0; i <= z.b1; i++) kindAt[i] = z.kind; });
    for (let i = 0; i < sh.length; i++) {
      const bh = ed[i + 1] - ed[i], ya = M.Y(ed[i + 1] - bh * 0.06), yb = M.Y(ed[i] + bh * 0.06);
      const w = XS(sh[i] * 100) - x0, k = kindAt[i];
      if (k === 'even') { g.fillStyle = '#555555'; g.fillRect(x0, ya, w, yb - ya); g.fillStyle = hatch(); g.fillRect(x0, ya, w, yb - ya); }
      else { g.globalAlpha = k ? 0.85 : 1; g.fillStyle = k ? ZCOL[k] : '#4a4a4a'; g.fillRect(x0, ya, w, yb - ya); g.globalAlpha = 1; }
    }
    const lastClose = stock.rows[stock.rows.length - 1].close;
    if (lastClose >= lo && lastClose <= hi) {
      g.strokeStyle = C.spike; g.lineWidth = 1; g.setLineDash([2, 3]);
      g.beginPath(); g.moveTo(x0, M.Y(lastClose)); g.lineTo(x1, M.Y(lastClose)); g.stroke(); g.setLineDash([]);
    }
    g.restore();
    g.strokeStyle = C.spine; g.lineWidth = 1; g.strokeRect(x0, t, x1 - x0, b - t);
    // ラベル：帯の高さに置き、重なるときは少しずつずらす
    const LH = 13, BH = LH * 3 + 8, GAP = BH + 4;
    const items = zIn.map((z) => ({ z, y: (M.Y(Math.min(z.hi, hi)) + M.Y(Math.max(z.lo, lo))) / 2 })).sort((a, c) => a.y - c.y);
    items.forEach((it, j) => { it.y = Math.max(it.y, t + BH / 2 + 2); if (j && it.y - items[j - 1].y < GAP) it.y = items[j - 1].y + GAP; });
    const over = items.length ? items[items.length - 1].y - (b - BH / 2 - 2) : 0;
    if (over > 0) items.forEach((it) => { it.y -= over; });
    font(10.5);
    items.forEach(({ z, y }) => {
      const lines = [`${ZWORD[z.kind]} ${fmtNet(z.net)}`, `代金${Math.round(z.share * 100)}%｜${z.pos}`, `${fmtPrice(z.lo)}〜${fmtPrice(z.hi)}`];
      const bw = Math.max(...lines.map((l) => g.measureText(l).width)) + 10;
      const bx = x1 - 4 - bw, by = y - BH / 2;
      g.globalAlpha = 0.8; g.fillStyle = '#000000'; g.fillRect(bx, by, bw, BH); g.globalAlpha = 1;
      g.strokeStyle = ZEDGE[z.kind]; g.lineWidth = 1.2; g.strokeRect(bx, by, bw, BH);
      g.fillStyle = C.fg; g.textAlign = 'right'; g.textBaseline = 'middle';
      lines.forEach((l, j) => g.fillText(l, x1 - 9, by + 4 + LH / 2 + j * LH + 1));
    });
    if (zOut.length) {
      font(10.5); g.fillStyle = C.spike; g.textAlign = 'right';
      if (zOut.some((z) => z.lo > hi)) { g.textBaseline = 'top'; g.fillText('▲範囲外の帯あり（下に記載）', x1 - 4, t + 3); }
      if (zOut.some((z) => z.hi < lo)) { g.textBaseline = 'bottom'; g.fillText('▼範囲外の帯あり（下に記載）', x1 - 4, b - 3); }
    }
  }
  function hatch() {
    if (!hatch.p) {
      const pc = document.createElement('canvas'); pc.width = 8; pc.height = 8;
      const q = pc.getContext('2d'); q.strokeStyle = ZEDGE.even; q.lineWidth = 1;
      q.beginPath(); q.moveTo(0, 8); q.lineTo(8, 0); q.moveTo(-2, 2); q.lineTo(2, -2); q.moveTo(6, 10); q.lineTo(10, 6); q.stroke();
      hatch.p = g.createPattern(pc, 'repeat');
    }
    return hatch.p;
  }

  function sample(kind, color, x, y) {
    if (kind === 'line' || kind === 'dash' || kind === 'poc') {
      g.strokeStyle = color; g.lineWidth = kind === 'poc' ? 2.6 * PT : 1.6 * PT;
      g.setLineDash(kind === 'dash' ? [6, 3] : []);
      g.beginPath(); g.moveTo(x, y); g.lineTo(x + 26, y); g.stroke(); g.setLineDash([]);
    } else if (kind === 'patch') {
      g.globalAlpha = color === C.green || color === C.red ? C.agap : 1; g.fillStyle = color; g.fillRect(x, y - 6, 26, 12); g.globalAlpha = 1;
    } else if (kind === 'zbuy' || kind === 'zsell') {
      g.globalAlpha = 0.45; g.fillStyle = color; g.fillRect(x, y - 6, 26, 12); g.globalAlpha = 1;
    } else if (kind === 'zeven') {
      g.fillStyle = hatch(); g.fillRect(x, y - 6, 26, 12); g.strokeStyle = ZEDGE.even; g.lineWidth = 1; g.strokeRect(x, y - 6, 26, 12);
    } else if (kind === '^f') marker('^', x + 13, y, msz(90), color, true);
    else if (kind === '^o') marker('^', x + 13, y, msz(60), color, false);
    else if (kind === 'D') marker('D', x + 13, y, msz(40), color, true);
    else if (kind === 'x') marker('x', x + 13, y, msz(50), color);
  }
  function legendRow(x, y, items, gap) {
    font(11); g.textAlign = 'left'; g.textBaseline = 'middle';
    items.forEach(([k, c, t]) => { sample(k, c, x, y); g.fillStyle = C.fg; g.fillText(t, x + 32, y); x += 32 + g.measureText(t).width + (gap || 22); });
  }
  function legendBox(x, y, items, align) {
    font(11);
    const w = Math.max(...items.map(([, , t]) => g.measureText(t).width)) + 48, h = items.length * 18 + 8;
    const x0 = align === 'right' ? x - w : x;
    g.fillStyle = C.axleg; g.fillRect(x0, y, w, h); g.strokeStyle = '#888'; g.lineWidth = 0.8; g.strokeRect(x0, y, w, h);
    items.forEach(([k, c, t], j) => {
      const yy = y + 13 + j * 18;
      sample(k, c, x0 + 8, yy);
      font(11); g.fillStyle = C.fg; g.textAlign = 'left'; g.textBaseline = 'middle'; g.fillText(t, x0 + 40, yy);
    });
  }
}

/* ---------- 画面 ---------- */
function setStatus(t, cls) { const s = $('status'); s.textContent = t; s.className = 'status' + (cls ? ' ' + cls : ''); }
function el(tag, attrs, text) {
  const e = document.createElement(tag);
  if (attrs) for (const [k, v] of Object.entries(attrs)) e.setAttribute(k, v);
  if (text != null) e.textContent = text;
  return e;
}
function emptyBox(id, t) { const b = $(id); b.innerHTML = ''; b.appendChild(el('p', { class: 'empty' }, t)); }
function zonesOn() { const z = $('zones'); return !z || z.checked; }
function getDays() {
  const v = Math.round(num($('days').value));
  return Number.isFinite(v) && v >= 10 ? Math.min(v, 500) : DEF_DAYS;
}

function build() {
  if (!S.books.length || !S.list) return;
  S.merged = mergeBooks(S.books);
  const notices = [...S.merged.notices];
  if (!S.books.some((b) => b.type !== 'judge')) { setStatus('判定ファイルだけでは画像を作れません。記録ファイルか歩み値集計表もいっしょに選んでください', 'err'); return; }
  S.books.forEach((b) => {
    if (b.type === 'judge' || b.type === 'kiroku') { if (zonesOn() && !b.hasVA) notices.push(`${b.name}：7割範囲の列がありません`); return; }
    if (!b.hasJudge) notices.push(`${b.name}：判定シートがないため、判定のマークは出しません`);
    else if (b.judgeFilled === 0) notices.push(`${b.name}：判定シートに値がありません。Excelで開いて保存し直すと、判定のマークが出ます`);
    if (zonesOn() && !b.hasVA) notices.push(`${b.name}：7割範囲の列がないため、このブックの日は、需給の帯の計算で安値〜高値に均等に割り振ります`);
    if (b.mismatch > 0) notices.push(`${b.name}：判定シートの ${b.mismatch} 行が記録シートと日付・コードが合わないため、その行の判定のマークは出しません`);
  });
  const cal = S.merged.cal;
  if (S.margin) {
    let mlast = '';
    for (const mp of S.margin.values()) for (const d of mp.keys()) if (d > mlast) mlast = d;
    if (mlast && mlast < cal[cal.length - 1]) notices.push(`信用残CSVの最新の申込み日は ${ymdSlash(mlast)} で、歩み値集計表の最新データの日（${ymdSlash(cal[cal.length - 1])}）より前です`);
  }
  const days = getDays();
  const winStart = cal[Math.max(0, cal.length - days)];
  S.charts = [];
  const noMargin = [];
  for (const t of S.list) {
    const src = S.merged.byCode.get(t.code);
    if (!src) { notices.push(`${t.code}：データがありません（作成しません）`); continue; }
    const st = prepare(t.code, t.name, src, notices);
    if (!st) { notices.push(`${t.code}：株価のある行がありません（作成しません）`); continue; }
    const inWin = st.rows.filter((r) => r.date >= winStart);
    if (!inWin.length) { notices.push(`${t.code}：表示する期間にデータがありません（最終データ ${ymdSlash(st.rows[st.rows.length - 1].date)}。作成しません）`); continue; }
    const from = st.rows[0].date > winStart ? st.rows[0].date : winStart;
    const expect = cal.filter((d) => d >= from).length;
    const missing = expect - inWin.length;
    if (missing >= MISSING_WARN) notices.push(`${t.code}：表示する期間に、データのない営業日が ${missing} 日あります`);
    if (S.margin && !st.margin) noMargin.push(t.code);
    S.charts.push({ code: t.code, name: st.name, png: t.png, stock: st });
  }
  if (noMargin.length) notices.push(`信用残CSVに次の銘柄がないため、信用需給は描きません：${noMargin.join('、')}`);
  S.notices = notices;
  S.idx = Math.min(S.idx, Math.max(0, S.charts.length - 1));
  renderResult();
  renderPreview();
}

function renderResult() {
  const box = $('result'); box.innerHTML = '';
  const cal = S.merged.cal;
  const stats = el('div', { class: 'stats' });
  [['最新データの日', ymdSlash(cal[cal.length - 1])], ['作成できる銘柄', `${S.charts.length} / ${S.list.length}`]].forEach(([a, b]) => {
    const s = el('div', { class: 'stat' }); s.appendChild(el('p', { class: 'note' }, a)); s.appendChild(el('p', { class: 'v' }, b)); stats.appendChild(s);
  });
  box.appendChild(stats);
  const tb = el('table');
  const hr = el('tr'); ['読み込んだファイル', '種類', 'データの期間', '行数'].forEach((t) => hr.appendChild(el('th', null, t))); tb.appendChild(hr);
  const TYPE = { book: '歩み値集計表（記録＋判定）', kiroku: '記録ファイル', judge: '判定ファイル' };
  [...S.books].sort((a, b) => (a.first < b.first ? -1 : a.first > b.first ? 1 : a.type < b.type ? 1 : -1)).forEach((b) => {
    const tr = el('tr');
    tr.appendChild(el('td', null, b.name));
    tr.appendChild(el('td', null, TYPE[b.type] || ''));
    tr.appendChild(el('td', null, `${ymdSlash(b.first)}〜${ymdSlash(b.last)}`));
    tr.appendChild(el('td', null, (b.type === 'judge' ? b.judge.size : b.rows.length).toLocaleString()));
    tb.appendChild(tr);
  });
  box.appendChild(tb);
  const da = el('div', { class: 'actions' });
  const db = el('button', null, '日足の情報を保存（デイトレ用・全銘柄）');
  db.onclick = () => run(makeDaily);
  da.appendChild(db);
  da.appendChild(el('span', { class: 'note' }, `読み込んだ全銘柄（${S.merged.byCode.size}銘柄）の、最新の日の値・EMA・需給の帯・信用の平均単価を1つのファイルにします。`));
  box.appendChild(da);
  if (S.notices.length) {
    const nb = el('div', { class: 'notices' });
    S.notices.forEach((t) => nb.appendChild(el('p', null, '⚠ ' + t)));
    box.appendChild(nb);
  } else {
    box.appendChild(el('p', { class: 'note' }, 'お知らせはありません。'));
  }
}

// プレビューの枠（画像・送りボタン・出力ボタン）は一度だけ作り、中身だけを差し替える
// （期間を書き換えた直後にボタンを押しても、押した操作が消えないようにするため）
let PV = null;
function previewFrame() {
  const box = $('preview');
  if (PV && box.contains(PV.img)) return PV;
  box.innerHTML = '';
  PV = { img: el('div'), label: el('span'), act: el('div', { class: 'actions' }), pdf: el('button', null, 'PDFを作る'),
    png: el('button', null, 'PNGをまとめて保存'), hint: el('p', { class: 'note' }, '②の出力で、PDFかPNGにチェックを入れると、ここにボタンが出ます。') };
  const nav = el('div', { class: 'nav' });
  const prev = el('button', { class: 'small', 'aria-label': '前の銘柄' }, '‹ 前');
  const next = el('button', { class: 'small', 'aria-label': '次の銘柄' }, '次 ›');
  prev.onclick = () => { S.idx = (S.idx - 1 + S.charts.length) % S.charts.length; renderPreview(); };
  next.onclick = () => { S.idx = (S.idx + 1) % S.charts.length; renderPreview(); };
  PV.pdf.onclick = () => run(makePdf);
  PV.png.onclick = () => run(makePng);
  nav.append(prev, PV.label, next);
  PV.act.append(PV.pdf, PV.png, PV.hint);
  box.append(PV.img, nav, PV.act);
  return PV;
}
function renderPreview() {
  if (!S.charts.length) { PV = null; emptyBox('preview', '作成できる銘柄がありません。'); return; }
  const f = previewFrame();
  const c = S.charts[S.idx];
  f.img.replaceChildren(drawChart(c.stock, S.merged.cal, getDays(), 2, zonesOn()));
  f.label.textContent = `${S.idx + 1} / ${S.charts.length}　${c.code} ${c.name}${c.png ? '（PNGも出力）' : ''}`;
  f.pdf.style.display = $('outPdf').checked ? '' : 'none';
  f.png.style.display = $('outPng').checked ? '' : 'none';
  f.hint.style.display = $('outPdf').checked || $('outPng').checked ? 'none' : '';
}

async function run(fn) {
  try { await fn(); } catch (e) { console.error(e); setStatus('出力できませんでした：' + e.message, 'err'); }
}
function download(blob, name) {
  const a = el('a', { href: URL.createObjectURL(blob), download: name });
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 60000);
}
const latestTag = () => ymd8(S.merged.cal[S.merged.cal.length - 1]);

async function makePdf() {
  const doc = new window.jspdf.jsPDF({ orientation: 'landscape', unit: 'mm', format: 'a4' });
  const days = getDays();
  for (let k = 0; k < S.charts.length; k++) {
    setStatus(`PDFを作っています（${k + 1} / ${S.charts.length}）…`);
    await sleep();
    // PDFは約200dpi（試作と同じ）・画質0.85で貼り、ファイルを小さくする。PNGは今までどおり2800×2000
    const cv = drawChart(S.charts[k].stock, S.merged.cal, days, PDF_SCALE, zonesOn());
    if (k > 0) doc.addPage();
    doc.setFillColor(58, 58, 58); doc.rect(0, 0, 297, 210, 'F');
    // 帯の欄で横に広がった画像も、縦横の比を保ってA4横に収める
    const iw = Math.min(287, 205 * cv.width / cv.height), ih = iw * cv.height / cv.width;
    doc.addImage(cv.toDataURL('image/jpeg', PDF_QUALITY), 'JPEG', (297 - iw) / 2, (210 - ih) / 2, iw, ih);
  }
  const name = `EMAバンド_${latestTag()}.pdf`;
  doc.save(name);
  setStatus(`${name} を保存しました（${S.charts.length}銘柄）`, 'ok');
}

async function makePng() {
  const list = S.charts.filter((c) => c.png);
  if (!list.length) { setStatus('銘柄リストの「PNG出力」に○の銘柄がありません', 'err'); return; }
  const zip = new JSZip();
  const days = getDays();
  for (let k = 0; k < list.length; k++) {
    setStatus(`PNGを作っています（${k + 1} / ${list.length}）…`);
    await sleep();
    const cv = drawChart(list[k].stock, S.merged.cal, days, 2, zonesOn());
    const blob = await new Promise((r) => cv.toBlob(r, 'image/png'));
    zip.file(`${list[k].code}_${latestTag()}.png`, blob);
  }
  const name = `EMAバンド_PNG_${latestTag()}.zip`;
  download(await zip.generateAsync({ type: 'blob' }), name);
  setStatus(`${name} を保存しました（${list.length}銘柄）`, 'ok');
}

/* ---------- v1.5：日足の情報ファイル（デイトレのページが読む） ---------- */
const DAILY_FORMAT = '1.0';
const LIQ = { use: 99, care: 95 };   // 前日の約定のあった1分間の割合：99%以上＝使う／95%以上＝注意／それ未満＝外す
const r2 = (v) => (Number.isFinite(v) ? Math.round(v * 100) / 100 : null);
function dailyInfo() {
  const cal = S.merged.cal, last = cal[cal.length - 1];
  const stocks = {};
  let n = 0, stale = 0;
  for (const [code, src] of S.merged.byCode) {
    const st = prepare(code, '', src, []);
    if (!st) continue;
    const rows = st.rows, r = rows[rows.length - 1];
    if (r.date !== last) stale++;
    const z = st.zones || {};
    let mg = null;
    if (st.margin && st.margin.days.length) {
      const d = st.margin.days[st.margin.days.length - 1];
      mg = { date: d.date, buy_avg: r2(d.buyAvg), sell_avg: r2(d.sellAvg), buy_shares: d.bS, sell_shares: d.sS,
        ratio: d.sS > 0 ? r2(d.bS / d.sS) : null };
    }
    const cover = Number.isFinite(r.cover) ? r.cover : null;
    stocks[code] = {
      name: st.name, date: r.date,
      day: { open: r2(r.open), high: r2(r.high), low: r2(r.low), close: r2(r.close), vwap: r2(r.vwap), poc: r2(r.poc), zaraba_poc: r2(r.zpoc),
        va_low: r2(r.vaL), va_high: r2(r.vaH), turnover_oku: r2(r.turnover), big_net: r2(r.bigNet), inst_net: r2(r.inst), ret_net: r2(r.ret) },
      band: { hi5: r2(r.hi5), lo5: r2(r.lo5), cl5: r2(r.cl5), hi20: r2(r.hi20), lo20: r2(r.lo20), cl20: r2(r.cl20), gap: r.gap },
      zones: (z.zones || []).map((q) => ({ lo: r2(q.lo), hi: r2(q.hi), share: r2(q.share * 100), net: r2(q.net), kind: q.kind, pos: q.pos })),
      zone_days: z.n || 0,
      margin: mg,
      judge: { kind: r.kind || '', new_dip: r.U || '', caution: r.V || '' },
      cover_pct: cover,
      liquidity: cover == null ? '不明' : cover >= LIQ.use ? '使う' : cover >= LIQ.care ? '注意' : '外す',
      split_adjusted: rows.some((x, i) => i > 0 && x.close / rows[i - 1].close < 0.6),
    };
    n++;
  }
  return { format: '日足の情報', format_version: DAILY_FORMAT, made_by: `EMAバンド画像作成 ${APP_VERSION}`,
    made_at: new Date().toISOString(), last_date: last, stock_count: n, stale_count: stale,
    files: S.books.map((b) => b.name), margin_loaded: !!S.margin,
    notes: '値は分割・併合を補正したあとの値。band はその日のEMA（5・20）。zones は直近120営業日の需給の帯。liquidity は前日の約定のあった1分間の割合による1分足の使いどころ。',
    stocks };
}
async function makeDaily() {
  setStatus('日足の情報を作っています…');
  await sleep();
  const d = dailyInfo();
  const name = `日足の情報_${latestTag()}.json`;
  download(new Blob([JSON.stringify(d)], { type: 'application/json' }), name);
  setStatus(`${name} を保存しました（${d.stock_count}銘柄${d.stale_count ? `。うち ${d.stale_count} 銘柄は最新の日のデータがありません` : ''}）`, 'ok');
}

function resetOut() { PV = null; S.merged = null; S.charts = []; S.notices = []; S.idx = 0; emptyBox('result', 'ファイルを選ぶと、ここに結果が出ます。'); emptyBox('preview', 'ファイルを選ぶと、ここに画像が出ます。'); }

async function onBooks(files) {
  if (!files.length) return;
  resetOut();
  S.books = [];
  $('booksName').textContent = [...files].map((f) => f.name).join('、');
  try {
    for (let k = 0; k < files.length; k++) {
      setStatus(`歩み値集計表を読み込んでいます（${k + 1} / ${files.length}）：${files[k].name}…`);
      await sleep();
      const t0 = performance.now();
      S.books.push(await readBook(files[k]));
      console.log(`${files[k].name} 読み込み ${Math.round(performance.now() - t0)} ms`);
    }
    setStatus(S.list ? '読み込みました。' : '読み込みました。続けて銘柄リストを選んでください。', 'ok');
    build();
  } catch (e) {
    console.error(e); S.books = []; setStatus('読み込めませんでした：' + e.message, 'err');
  }
}
async function onMargin(files) {
  if (!files.length) return;
  $('marginName').textContent = [...files].map((f) => f.name).join('、');
  try {
    const all = new Map();
    for (const f of files) {
      const m = parseMarginCsv(await f.text());
      for (const [code, mp] of m) { if (!all.has(code)) all.set(code, new Map()); for (const [d, r] of mp) all.get(code).set(d, r); }
    }
    S.margin = all;
    setStatus(`信用残CSVを読み込みました（${all.size.toLocaleString()}銘柄）。`, 'ok');
    if (S.books.length && S.list) build();
  } catch (e) {
    console.error(e); S.margin = null; setStatus('信用残CSVを読み込めませんでした：' + e.message, 'err');
  }
}
async function onList(file) {
  if (!file) return;
  $('listName').textContent = file.name;
  try {
    S.list = parseList(await file.text());
    setStatus(S.books.length ? `銘柄リストを読み込みました（${S.list.length}銘柄）。` : `銘柄リストを読み込みました（${S.list.length}銘柄）。続けて歩み値集計表を選んでください。`, 'ok');
    build();
  } catch (e) {
    S.list = null; resetOut(); setStatus('銘柄リストを読み込めませんでした：' + e.message, 'err');
  }
}

function init() {
  $('ver').textContent = `EMAバンド画像作成 ${APP_VERSION}`;
  const libs = [['XLSX', 'xlsx.full.min.js'], ['jspdf', 'jspdf.umd.min.js'], ['JSZip', 'jszip.min.js']].filter(([g]) => !window[g]).map(([, f]) => f);
  if (libs.length) setStatus(`ema/lib に次のファイルが見つかりません：${libs.join('、')}`, 'err');
  $('books').addEventListener('change', (e) => onBooks(e.target.files));
  $('list').addEventListener('change', (e) => onList(e.target.files[0]));
  $('margin').addEventListener('change', (e) => onMargin(e.target.files));
  $('days').addEventListener('change', () => { if (S.books.length && S.list) build(); });
  $('outPdf').addEventListener('change', () => { if (S.charts.length) renderPreview(); });
  $('zones').addEventListener('change', () => { if (S.books.length && S.list) build(); });
  $('outPng').addEventListener('change', () => { if (S.charts.length) renderPreview(); });
  $('clear1').addEventListener('click', () => {
    S.books = []; S.list = null; S.margin = null;
    $('books').value = ''; $('list').value = ''; $('margin').value = '';
    $('booksName').textContent = '未選択'; $('listName').textContent = '未選択'; $('marginName').textContent = '未選択';
    resetOut(); setStatus('①をクリアしました。');
  });
  $('clear2').addEventListener('click', () => {
    $('days').value = DEF_DAYS; $('outPdf').checked = true; $('outPng').checked = true; $('zones').checked = true;
    if (S.books.length && S.list) build();
    setStatus('②を初期値に戻しました。');
  });
}
init();
