/*
 * デイトレ 1分足 EMAバンド（ブラウザ版・パソコン用）
 * 入力：歩み値CSV（qr-銘柄コード-日付.csv、複数の銘柄・複数の日をまとめて）と、日足の情報（EMAページが書き出すJSON）
 * 表示：銘柄ごとに、前日の後場＋当日の1分足、15本・60本の帯、合図、MACD、右に日足の位置
 * ファイルはブラウザの中だけで処理し、どこにも送らない。画像は保存しない（画面で見るだけ）
 */
'use strict';

const APP_VERSION = 'v1.2';
// v1.1：日足の位置の欄で、今の値段を白い線と「今 値段」の札にした
// v1.2：前日の判定の札・前日のVWAP・前日の7割範囲とザラバ最多価格・前日の大口ネット率・当日のVWAPを表示。
//       VWAPの合図・MACDの合図・重なりの星を追加（VWAPの合図と星は足の下の吹き出し）。機関の向きから板寄せを除く（合図の条件 v1.1）。
//       横軸：前日の後場を左の約2割、当日を右の約8割（今の時刻＋15分まで）。前日の後場には合図を出さない。
//       横幅を3,000にし、当日の目盛りを15分ごとにした。右端の値段の札が重ならないように並べ直す
// 合図の条件の版。条件を変えたら上げる（画面の見出しに出す）
const SIGNAL_VERSION = 'v1.1';
// v1.1：機関の向き（塗りつぶし・白抜き）を、寄り付き・後場寄りの板寄せを除いて数える。交差の決め方は v1.0 と同じ
const SIG = {
  short: 15, long: 60,            // 帯と終値EMAの本数（1分足）
  noSignalMin: 10,                // 9:00〜9:09は合図を出さない（9:00〜9:09の交差は、9:10でも同じ向きなら9:10に出す）
  bigAmount: 5_000_000,           // 機関の向き：1回500万円以上の約定の買い−売り
  instBars: 5,                    // 機関の向きを見る本数（直近5本）
  macd: [12, 26, 9],
};
const LIQ = { use: 99, care: 95 };   // 前日の約定のあった1分間の割合：99%以上＝使う／95%以上＝注意／それ未満＝候補外
const SLOTS = [...Array(150).keys(), ...Array.from({ length: 175 }, (_, i) => 210 + i)];   // 9:00〜11:29、12:30〜15:24（325本）
const FONT = '"Noto Sans JP","Noto Sans CJK JP","Hiragino Sans","Yu Gothic UI","Yu Gothic","Meiryo",sans-serif';
const C = {
  bg: '#3a3a3a', ax: '#000000', fg: '#ffffff', sub: '#dddddd', grid: '#262626', spine: '#666666',
  bl: '#b8860b', bs: '#2aa1b3', el: '#f5d000', es: '#5fd3f3', green: '#2fd04a', red: '#ff3b52',
  up: '#33dd33', dn: '#e8303f', off: '#777777', hi: '#ffd27a', sq: '#e6ff00', zone: '#8a8a8a',
};

const $ = (id) => document.getElementById(id);
const S = { info: null, infoName: '', files: [], stocks: [], idx: 0, notices: [] };

/* ---------- 小道具 ---------- */
const pad2 = (n) => String(n).padStart(2, '0');
const md = (d) => `${+d.slice(4, 6)}/${+d.slice(6, 8)}`;           // 'YYYYMMDD' → 'M/D'
const iso = (d) => `${d.slice(0, 4)}-${d.slice(4, 6)}-${d.slice(6, 8)}`;
const lab = (k) => { const m = 540 + k; return `${Math.floor(m / 60)}:${pad2(m % 60)}`; };
const fmt = (v, d = 0) => (Number.isFinite(v) ? v.toLocaleString('ja-JP', { minimumFractionDigits: d, maximumFractionDigits: d }) : '―');
const secStr = (s) => `${pad2(Math.floor(s / 3600))}:${pad2(Math.floor(s / 60) % 60)}:${pad2(s % 60)}`;
function emaSeq(xs, n) {                // pandas の ewm(span=n, adjust=False) と同じ
  const a = 2 / (n + 1); let e = NaN;
  return xs.map((x) => (e = Number.isNaN(e) ? x : a * x + (1 - a) * e));
}

/* ---------- 歩み値CSV ---------- */
function nameInfo(name) {
  const m = name.match(/qr-([0-9A-Za-z]{4})-(\d{8})/);
  return m ? { code: m[1].toUpperCase(), date: m[2] } : null;
}
function parseTicks(text) {
  const lines = text.replace(/^\uFEFF/, '').split(/\r?\n/).filter((l) => l.trim());
  const h = lines[0].split(',').map((x) => x.trim());
  const ip = h.indexOf('値段'), ia = h.indexOf('金額'), it = h.indexOf('時刻'), iv = h.indexOf('株数');
  if (ip < 0 || ia < 0 || it < 0) throw new Error('見出しに 値段・金額・時刻 がありません');
  let s = [], px = [], amt = [], vol = [];
  for (let i = 1; i < lines.length; i++) {
    const c = lines[i].split(',');
    const t = (c[it] || '').trim().split(':');
    if (t.length < 2) continue;
    const p = parseFloat(c[ip]), a = parseFloat(c[ia]);
    if (!Number.isFinite(p)) continue;
    s.push(+t[0] * 3600 + +t[1] * 60 + +(t[2] || 0)); px.push(p); amt.push(Number.isFinite(a) ? a : 0); vol.push(iv >= 0 ? parseFloat(c[iv]) || 0 : 0);
  }
  if (s.length > 1 && s[0] > s[s.length - 1]) { s.reverse(); px.reverse(); amt.reverse(); vol.reverse(); }   // 新しい順のCSVは古い順に直す
  return { s, px, amt, vol };
}
// 1日分の約定を1分足にする。向きは値段の上げ下げ（同じ値段なら直前の向き）。15:30の大引けは除く
function dayBars(t) {
  const bars = new Map();
  let dir = 0;
  // 板寄せ（寄り付き＝最初の約定の時刻・同じ値段、後場寄り＝12:30以降の最初の約定の時刻・同じ値段）には向きを付けない
  const auc = new Set();
  if (t.s.length) {
    for (let i = 0; i < t.s.length && t.s[i] === t.s[0]; i++) if (t.px[i] === t.px[0]) auc.add(i);
    const j0 = t.s.findIndex((v) => v >= 45000);
    if (j0 >= 0) for (let i = j0; i < t.s.length && t.s[i] === t.s[j0]; i++) if (t.px[i] === t.px[j0]) auc.add(i);
  }
  for (let i = 0; i < t.s.length; i++) {
    if (i > 0) { const d = Math.sign(t.px[i] - t.px[i - 1]); if (d !== 0) dir = d; }
    if (t.s[i] === 55800) continue;                          // 15:30:00
    let k = Math.floor((t.s[i] - 32400) / 60);
    if (k === 150) k = 149;                                  // 11:30:00 は 11:29 の足に入れる
    if (!((k >= 0 && k <= 149) || (k >= 210 && k <= 384))) continue;
    const p = t.px[i], a = t.amt[i];
    let b = bars.get(k);
    if (!b) { b = { o: p, h: p, l: p, c: p, a: 0, ia: 0, v: 0 }; bars.set(k, b); }
    b.h = Math.max(b.h, p); b.l = Math.min(b.l, p); b.c = p; b.a += a; b.v += t.vol[i];
    if (a >= SIG.bigAmount && !auc.has(i)) b.ia += a * dir;
  }
  return bars;
}

/* ---------- 1銘柄の計算（前日の後場＋当日を返す） ---------- */
function buildStock(code, days) {
  // days: [{date, bars(Map), last(秒), rows}] 古い順
  const today = days[days.length - 1];
  let lastK = Math.floor((today.last - 32400) / 60);
  if (lastK >= 150 && lastK < 210) lastK = 149;
  if (lastK > 384) lastK = 384;
  const G = [];
  for (const d of days) {
    for (const k of SLOTS) {
      if (d === today && k > lastK) break;
      const b = d.bars.get(k);
      G.push({ d: d.date, k, traded: !!b, o: b ? b.o : NaN, h: b ? b.h : NaN, l: b ? b.l : NaN, c: b ? b.c : NaN, a: b ? b.a : 0, ia: b ? b.ia : 0, v: b ? b.v : 0 });
    }
  }
  // 帯と終値EMA：約定のあった足だけで計算し、約定のない足は直前の値を引き継ぐ
  const tr = G.filter((g) => g.traded);
  const cols = [['ls', 'l', SIG.short], ['hs', 'h', SIG.short], ['ll', 'l', SIG.long], ['hl', 'h', SIG.long], ['cs', 'c', SIG.short], ['cl', 'c', SIG.long]];
  for (const [col, src, n] of cols) {
    const e = emaSeq(tr.map((g) => g[src]), n);
    tr.forEach((g, i) => { g[col] = e[i]; });
  }
  let prev = null, lastC = NaN;
  for (const g of G) {
    if (!g.traded && prev) for (const [col] of cols) g[col] = prev[col];
    if (g.traded) prev = g;
    if (g.traded) lastC = g.c; else g.c = lastC;
    if (!g.traded) { g.o = g.h = g.l = g.c; }
  }
  // 合図（案1）：15本と60本の終値EMAの交差。各日の最初の足の交差（前日からの持ち越し）は数えない
  const up = G.map((g) => g.cs > g.cl);
  G.forEach((g, i) => {
    const first = i === 0 || G[i - 1].d !== g.d;
    g.xb = !first && up[i] && !up[i - 1];
    g.xs = !first && !up[i] && up[i - 1];
  });
  for (const d of days) {
    const ii = []; G.forEach((g, i) => { if (g.d === d.date) ii.push(i); });
    const e10 = ii.slice(0, SIG.noSignalMin);
    if (ii.length > SIG.noSignalMin) {
      const i10 = ii[SIG.noSignalMin];
      if (e10.some((i) => G[i].xb) && up[i10] && !G[i10].xb) G[i10].xb = true;
      if (e10.some((i) => G[i].xs) && !up[i10] && !G[i10].xs) G[i10].xs = true;
    }
    e10.forEach((i) => { G[i].xb = false; G[i].xs = false; });
  }
  // 機関の向き（直近5本の500万円以上の買い−売り）、すき間、帯を抜けた足
  G.forEach((g, i) => {
    if (i >= SIG.instBars - 1) {
      let s1 = 0, s2 = 0;
      for (let j = i - SIG.instBars + 1; j <= i; j++) { s1 += G[j].ia; s2 += G[j].a; }
      const r = s2 > 0 ? s1 / s2 : NaN;
      g.ib = r > 0; g.isl = r < 0;
    } else { g.ib = false; g.isl = false; }
    g.green = g.ls > g.hl; g.red = g.hs < g.ll;
    const ab = g.c > g.hl, be = g.c < g.ll;
    const p = G[i - 1];
    const late = g.k >= SIG.noSignalMin;
    g.bb = ab && !(p ? p.c > p.hl : true) && late;
    g.bsl = be && !(p ? p.c < p.ll : false) && late;
    g.gs = g.green && !(p ? p.green : false) && late;
    g.rs = g.red && !(p ? p.red : false) && late;
  });
  // 当日のVWAP
  let ca = 0, cv = 0, cd = null;
  for (const g of G) { if (g.d !== cd) { cd = g.d; ca = 0; cv = 0; } ca += g.a; cv += g.v; g.vwap = cv > 0 ? ca / cv : NaN; }
  // MACD（約定のない足は終値を引き継いだ値で計算）
  const [m1, m2, m3] = SIG.macd;
  const e1 = emaSeq(G.map((g) => g.c), m1), e2 = emaSeq(G.map((g) => g.c), m2);
  const mc = e1.map((v, i) => v - e2[i]), sg = emaSeq(mc, m3);
  G.forEach((g, i) => { g.macd = mc[i]; g.sg = sg[i]; });
  // VWAPの合図：終値が当日のVWAPを上（買い）・下（売り）に抜けた足。9:10より前は出さない
  // MACDの合図：水色（MACD）がオレンジ（シグナル）を上・下に抜けた足。9:10より前と、各日の最初の足は出さない
  // 重なり：VWAPの合図とMACDの合図が同じ向きで3分以内に出た。あとに出たほうの足に付ける
  const NEAR = 3;
  G.forEach((g, i) => {
    const p = G[i - 1], first = !p || p.d !== g.d, late = g.k >= SIG.noSignalMin;
    const ab = g.c > g.vwap, pab = p && p.c > p.vwap;
    g.vb = late && !first && ab && !pab && Number.isFinite(p.vwap);
    g.vs = late && !first && !ab && pab && Number.isFinite(g.vwap);
    const mu = g.macd > g.sg, pmu = p && p.macd > p.sg;
    g.mb = late && !first && mu && !pmu;
    g.ms = late && !first && !mu && pmu;
  });
  G.forEach((g, i) => {
    g.wb = false; g.ws = false;
    for (const [a, b, out] of [['vb', 'mb', 'wb'], ['vs', 'ms', 'ws']]) {
      if (!(g[a] || g[b])) continue;
      const other = g[a] ? b : a;
      for (let j = Math.max(0, i - NEAR); j <= i; j++) if (G[j].d === g.d && G[j][other]) { g[out] = true; break; }
    }
  });

  const prevDay = days.length > 1 ? days[days.length - 2] : null;
  const show = G.filter((g) => g.d === today.date || (prevDay && g.d === prevDay.date && g.k >= 210));
  const cover = prevDay ? (prevDay.bars.size / 325) * 100 : NaN;
  return { code, G: show, today: today.date, prev: prevDay ? prevDay.date : null, last: today.last, cover, nDays: days.length };
}

/* ---------- 日足の情報 ---------- */
function dailyOf(code, st) {
  const I = S.info && S.info.stocks ? S.info.stocks[code] : null;
  if (!I) return null;
  const dd = I.date.replace(/-/g, '');
  // 日足の情報の日が、表示している前日なら「前日の」、それ以外は日付を付けて呼ぶ
  const word = st.prev && dd === st.prev ? '前日の' : `${md(dd)}の`;
  const D = I.day || {}, B = I.band || {}, M = I.margin || {};
  const LV = [
    [`${word}高値`, D.high, '#ffffff', [6, 4]], [`${word}終値`, D.close, '#bbbbbb', [1.5, 3]],
    [`${word}安値`, D.low, '#ffffff', [6, 4]], ['信用買いの平均', M.buy_avg, '#ff8fd0', [1.5, 2]],
    ['信用売りの平均', M.sell_avg, '#f2f2f2', [7, 3, 1.5, 3]], [`${word}最多価格`, D.poc, '#ff9f40', [11, 4]],
    [`${word}VWAP`, D.vwap, '#c39bff', [8, 4]], [`${word}ザラバ最多価格`, D.zaraba_poc, '#ffd0a0', [2, 3]],
  ].filter((x) => Number.isFinite(x[1]));
  const VA = Number.isFinite(D.va_low) && Number.isFinite(D.va_high) ? [D.va_low, D.va_high] : null;
  const BANDS = [['日足5日の帯', B.lo5, B.hi5, C.bs], ['日足20日の帯', B.lo20, B.hi20, C.bl]].filter((x) => Number.isFinite(x[1]) && Number.isFinite(x[2]));
  return { I, dd, word, LV, BANDS, VA, zones: (I.zones || []).filter((z) => Number.isFinite(z.lo) && Number.isFinite(z.hi)) };
}

/* ---------- 描画 ---------- */
// 横幅：3,000。ページでは横にスクロールし、ブラウザの拡大・縮小で見る
const W = 3000, H = 1000;
const P = { L: 80, R: 1740, T: 235, B: 660, mT: 715, mB: 915, lL: 1790, lR: 1915, lT: 225, lB: 610 };
P.R = W - 260; P.lL = W - 210; P.lR = W - 85;
function drawStock(st) {
  const cv = document.createElement('canvas');
  const sc = Math.max(1, Math.min(2, window.devicePixelRatio || 1));
  cv.width = W * sc; cv.height = H * sc; cv.style.width = W + 'px';
  const g = cv.getContext('2d'); g.scale(sc, sc);
  const F = (s, w) => `${w || ''} ${s}px ${FONT}`;
  g.fillStyle = C.bg; g.fillRect(0, 0, W, H);
  const G = st.G, n = G.length, Dy = dailyOf(st.code, st);
  const today = G.filter((x) => x.d === st.today);
  // 値段の範囲
  let lo = Infinity, hi = -Infinity;
  for (const x of G) { lo = Math.min(lo, x.l); hi = Math.max(hi, x.h); }
  const rng = hi - lo || hi * 0.01 || 1;
  const ylo = lo - rng * 0.12, yhi = hi + rng * 0.12;
  // 横軸：前日の後場は左の約2割に縮め、当日は右の約8割に、今の時刻＋15分までを広げて描く（時間がたつと少しずつ縮む）
  const it0 = G.findIndex((x) => x.d === st.today), nPrev = it0 < 0 ? 0 : it0;
  const PREV_W = nPrev ? 0.2 : 0, GAP = nPrev ? 0.012 : 0;
  const nToday = n - nPrev, span = Math.min(SLOTS.length, Math.max(60, nToday + 15));
  const xT0 = P.L + (P.R - P.L) * (PREV_W + GAP), slotW = (P.R - xT0) / (span + 1), prevW = nPrev ? ((P.R - P.L) * PREV_W) / (nPrev + 1) : 0;
  const SI = new Map(SLOTS.map((k, j) => [k, j]));
  const XK = (k) => xT0 + (SI.get(k) + 1) * slotW;                       // 当日の時刻の位置
  const X = (i) => (i < nPrev ? P.L + (i + 0.5) * prevW : XK(G[i].k));
  const BW = (i) => Math.max(1, (i < nPrev ? prevW : slotW) * 0.75);
  const Y = (v) => P.B - ((v - ylo) / (yhi - ylo)) * (P.B - P.T);

  // 枠
  const frame = (t, b) => { g.fillStyle = C.ax; g.fillRect(P.L, t, P.R - P.L, b - t); };
  frame(P.T, P.B); frame(P.mT, P.mB);
  // 目盛り（横）
  const li = n - 1;
  const tk = [];                                                         // [x, 文字, 最後の足か]
  G.forEach((x, i) => { if (i < nPrev && [210, 270, 330].includes(x.k)) tk.push([X(i), lab(x.k), false]); });
  const lastX = X(li);
  for (const k of [0, 15, 30, 45, 60, 75, 90, 105, 120, 135, 210, 225, 240, 255, 270, 285, 300, 315, 330, 345, 360, 375, 384]) { if (SI.get(k) >= span) continue; const xx = XK(k); if (Math.abs(xx - lastX) > 40) tk.push([xx, k === 384 ? '15:25' : lab(k), false]); }
  tk.push([lastX, lab(G[li].k), true]);
  // 横の目盛り（値段）
  const nice = (a, b, m) => { const s0 = (b - a) / m, p = 10 ** Math.floor(Math.log10(s0)), q = s0 / p, st2 = (q < 1.5 ? 1 : q < 3 ? 2 : q < 7 ? 5 : 10) * p; const r = []; for (let v = Math.ceil(a / st2) * st2; v <= b; v += st2) r.push(+v.toFixed(6)); return r; };
  g.font = F(13); g.textAlign = 'right'; g.textBaseline = 'middle';
  for (const v of nice(ylo, yhi, 7)) {
    g.strokeStyle = C.grid; g.lineWidth = 1; g.beginPath(); g.moveTo(P.L, Y(v)); g.lineTo(P.R, Y(v)); g.stroke();
    g.fillStyle = C.sub; g.fillText(fmt(v, v % 1 ? 1 : 0), P.L - 6, Y(v));
  }
  for (const [xx] of tk) { g.strokeStyle = C.grid; for (const [t, b] of [[P.T, P.B], [P.mT, P.mB]]) { g.beginPath(); g.moveTo(xx, t); g.lineTo(xx, b); g.stroke(); } }
  // 前日の後場の背景を少し明るくして、参考の欄だとわかるようにする
  if (nPrev) { g.fillStyle = '#161616'; g.fillRect(P.L, P.T, xT0 - P.L - 2, P.B - P.T); g.fillRect(P.L, P.mT, xT0 - P.L - 2, P.mB - P.mT); }
  g.save(); g.beginPath(); g.rect(P.L, P.T, P.R - P.L, P.B - P.T); g.clip();
  // 需給の帯（範囲内だけ、背景に薄く）
  if (Dy) for (const z of Dy.zones) if (z.hi > ylo && z.lo < yhi) { g.fillStyle = 'rgba(138,138,138,0.13)'; g.fillRect(P.L, Y(Math.min(z.hi, yhi)), P.R - P.L, Y(Math.max(z.lo, ylo)) - Y(Math.min(z.hi, yhi))); }
  // 前日の7割範囲（薄い青の帯と点線の縁）
  if (Dy && Dy.VA && Dy.VA[1] > ylo && Dy.VA[0] < yhi) {
    const y1 = Y(Math.min(Dy.VA[1], yhi)), y0 = Y(Math.max(Dy.VA[0], ylo));
    g.fillStyle = 'rgba(111,168,220,0.13)'; g.fillRect(P.L, y1, P.R - P.L, y0 - y1);
    g.strokeStyle = 'rgba(111,168,220,0.7)'; g.lineWidth = 1; g.setLineDash([3, 3]);
    for (const yy of [y0, y1]) { g.beginPath(); g.moveTo(P.L, yy); g.lineTo(P.R, yy); g.stroke(); }
    g.setLineDash([]);
  }
  // 帯
  const band = (a, b, color, alpha, where) => {
    g.fillStyle = color; g.globalAlpha = alpha;
    let i = 0;
    while (i < n) {
      if (where && !where(G[i])) { i++; continue; }
      let j = i; while (j + 1 < n && j + 1 !== nPrev && (!where || where(G[j + 1]))) j++;
      g.beginPath(); g.moveTo(X(i), Y(G[i][a]));
      for (let t = i; t <= j; t++) g.lineTo(X(t), Y(G[t][a]));
      for (let t = j; t >= i; t--) g.lineTo(X(t), Y(G[t][b]));
      g.closePath(); g.fill(); i = j + 1;
    }
    g.globalAlpha = 1;
  };
  band('ll', 'hl', C.bl, 0.35); band('ls', 'hs', C.bs, 0.35);
  band('hl', 'ls', C.green, 0.7, (x) => x.green); band('hs', 'll', C.red, 0.7, (x) => x.red);
  const line = (key, color, lw) => { g.strokeStyle = color; g.lineWidth = lw; g.beginPath(); G.forEach((x, i) => (i && i !== nPrev ? g.lineTo(X(i), Y(x[key])) : g.moveTo(X(i), Y(x[key])))); g.stroke(); };
  line('cl', C.el, 1.6); line('cs', C.es, 1.3);
  // 当日のVWAP（当日の部分だけ）
  g.strokeStyle = '#c39bff'; g.lineWidth = 2.2; g.beginPath();
  { let st0 = false; G.forEach((x, i) => { if (x.d !== st.today || !Number.isFinite(x.vwap)) return; if (!st0) { g.moveTo(X(i), Y(x.vwap)); st0 = true; } else g.lineTo(X(i), Y(x.vwap)); }); }
  g.stroke();
  // ローソク足
  for (let i = 0; i < n; i++) {
    const x = G[i], col = !x.traded ? C.off : x.c >= x.o ? C.up : C.dn;
    g.strokeStyle = col; g.lineWidth = 0.8; g.beginPath(); g.moveTo(X(i), Y(x.h)); g.lineTo(X(i), Y(x.l)); g.stroke();
    const top = Y(Math.max(x.o, x.c)), bh = Math.max(1, Y(Math.min(x.o, x.c)) - top);
    g.fillStyle = col; g.fillRect(X(i) - BW(i) / 2, top, BW(i), bh);
  }
  // 日足の帯の端・日足の値段（範囲内なら横線、範囲外なら上下の端に値段）
  const above = [], below = [], used = [];
  const tag = (txt, x, y, color, align) => {
    g.font = F(13); const w = g.measureText(txt).width;
    const x0 = align === 'right' ? x - w : x;
    g.fillStyle = 'rgba(0,0,0,0.75)'; g.fillRect(x0 - 3, y - 17, w + 6, 17);
    g.fillStyle = color; g.textAlign = 'left'; g.textBaseline = 'bottom'; g.fillText(txt, x0, y - 2);
  };
  if (Dy) {
    for (const [nm, b0, b1, cc] of Dy.BANDS) {
      for (const [v, w] of [[b0, '下端'], [b1, '上端']]) {
        if (v > ylo && v < yhi) {
          g.strokeStyle = cc; g.lineWidth = 2; g.setLineDash([9, 3]); g.beginPath(); g.moveTo(P.L, Y(v)); g.lineTo(P.R, Y(v)); g.stroke(); g.setLineDash([]);
          // 上下の端（▲▼の欄）に重ならないよう、端に近い線は線の下に書く
          tag(`${nm}${w} ${fmt(v)}`, P.L + (P.R - P.L) * (nm.includes('20') ? 0.62 : 0.42), Y(v) - P.T < 40 ? Y(v) + 19 : Y(v), cc, 'right');
        }
      }
      if (b1 <= ylo) below.push([nm, (b0 + b1) / 2]); else if (b0 >= yhi) above.push([nm, (b0 + b1) / 2]);
    }
    for (const [nm, v, cc, dash] of Dy.LV) {
      if (v > ylo && v < yhi) {
        g.strokeStyle = cc; g.lineWidth = 1.3; g.setLineDash(dash); g.beginPath(); g.moveTo(P.L, Y(v)); g.lineTo(P.R, Y(v)); g.stroke(); g.setLineDash([]);
        used.push([Y(v) - P.T < 40 ? Y(v) + 19 : Y(v), `${nm} ${fmt(v)}`, cc]);
      } else if (v >= yhi) above.push([nm, v]); else below.push([nm, v]);
    }
    // 右端の値段の札：上から順に並べ、重なる札は下へずらす
    used.sort((p1, p2) => p1[0] - p2[0]);
    let lastY = -Infinity; const pos = [];
    for (const [y] of used) { const yy = Math.max(y, lastY + 17); pos.push(yy); lastY = yy; }
    // 下の端（▼の欄）にかかるときは、下から上へ詰め直す
    let lim = P.B - 30;
    for (let i = pos.length - 1; i >= 0; i--) { if (pos[i] > lim) pos[i] = lim; lim = pos[i] - 17; }
    used.forEach(([, t, cc], i) => tag(t, P.R - 6, pos[i], cc, 'right'));
  }
  // 合図と参考の印
  const off = (Y(lo) - Y(lo + rng * 0.04));
  const tri = (x, y, upw, color, filled, size) => {
    g.beginPath();
    if (upw) { g.moveTo(x, y - size); g.lineTo(x - size * 0.9, y + size * 0.7); g.lineTo(x + size * 0.9, y + size * 0.7); }
    else { g.moveTo(x, y + size); g.lineTo(x - size * 0.9, y - size * 0.7); g.lineTo(x + size * 0.9, y - size * 0.7); }
    g.closePath();
    if (filled) { g.fillStyle = color; g.fill(); g.strokeStyle = '#ffffff'; g.lineWidth = 1.2; g.stroke(); }
    else { g.strokeStyle = color; g.lineWidth = 1.8; g.stroke(); }
  };
  const dot = (x, y, color, r) => { g.beginPath(); g.arc(x, y, r, 0, Math.PI * 2); g.fillStyle = color; g.fill(); g.strokeStyle = '#000'; g.lineWidth = 0.5; g.stroke(); };
  const dia = (x, y, color, upw) => { g.beginPath(); g.moveTo(x, y - 8); g.lineTo(x + 7, y); g.lineTo(x, y + 8); g.lineTo(x - 7, y); g.closePath(); g.fillStyle = color; g.fill(); g.strokeStyle = upw ? '#2fd04a' : '#ff3b52'; g.lineWidth = 2; g.stroke(); };
  const star = (x, y, color, upw) => { g.beginPath(); for (let t = 0; t < 10; t++) { const r = t % 2 ? 5 : 12, a = -Math.PI / 2 + (t * Math.PI) / 5; g.lineTo(x + r * Math.cos(a), y + r * Math.sin(a)); } g.closePath(); g.fillStyle = color; g.fill(); g.strokeStyle = upw ? '#2fd04a' : '#ff3b52'; g.lineWidth = 2; g.stroke(); };
  const sq = (x, y) => { g.fillStyle = C.sq; g.fillRect(x - 4.5, y - 4.5, 9, 9); g.strokeStyle = '#000'; g.lineWidth = 0.6; g.strokeRect(x - 4.5, y - 4.5, 9, 9); };
  G.forEach((x, i) => {
    if (i < nPrev) return;                                               // 前日の後場は帯と足だけ
    if (x.bb) dot(X(i), Y(x.hl), '#9dff9d', 3.2);
    if (x.bsl) dot(X(i), Y(x.ll), '#ffa0a8', 3.2);
    if (x.gs) sq(X(i), Y(x.l) + off * 2.2);
    if (x.rs) sq(X(i), Y(x.h) - off * 2.2);
    if (x.xb) tri(X(i), Y(x.l) + off, true, C.green, x.ib, x.ib ? 9 : 8);
    if (x.xs) tri(X(i), Y(x.h) - off, false, C.red, x.isl, x.isl ? 9 : 8);
  });
  // 吹き出し：VWAPの合図（ひし形）と重なり（星）を、足の下に離して置き、同じ色の点線で足とつなぐ
  //    吹き出しはチャートの下の方にそろえ、点線は足（と▲の印）の少し下から引きはじめる。近くに吹き出しが続くときは、3段に高さをずらす
  {
    const items = [];
    G.forEach((x, i) => {
      if (i < nPrev || x.d !== st.today) return;
      if (x.wb || x.ws) items.push({ i, kind: 'star', up: x.wb, color: '#ffd700' });
      else if (x.vb || x.vs) items.push({ i, kind: 'dia', up: x.vb, color: '#c39bff' });
    });
    let lastX = -1e9, tier = 0;
    for (const it of items) {
      const x = G[it.i], xx = X(it.i);
      tier = xx - lastX < 34 ? (tier + 1) % 3 : 0; lastX = xx;
      const start = Y(x.l) + (x.xb ? off + 16 : 7);                      // 足（と▲）から少し離す
      const ym = Math.min(P.B - 14, Math.max(start + 30, P.B - 78 + tier * 24));   // チャートの下の方（はみ出さない位置）にそろえる
      g.strokeStyle = it.color; g.lineWidth = 1.4; g.setLineDash([2, 3]);
      g.beginPath(); g.moveTo(xx, start); g.lineTo(xx, ym - (it.kind === 'star' ? 12 : 9)); g.stroke(); g.setLineDash([]);
      if (it.kind === 'star') star(xx, ym, it.color, it.up); else dia(xx, ym, it.color, it.up);
    }
  }
  g.restore();
  // 日の区切り・昼休み
  for (let i = 1; i < n; i++) {
    if (G[i].d !== G[i - 1].d || G[i].k === 210) {
      const dayLine = G[i].d !== G[i - 1].d, xx = dayLine ? xT0 - 1 : (X(i) + X(i - 1)) / 2;
      g.strokeStyle = dayLine ? '#dddddd' : '#777777'; g.lineWidth = dayLine ? 1.8 : 1; g.setLineDash([2, 3]);
      for (const [t, b] of [[P.T, P.B], [P.mT, P.mB]]) { g.beginPath(); g.moveTo(xx, t); g.lineTo(xx, b); g.stroke(); }
      g.setLineDash([]);
    }
  }
  g.font = F(14); g.fillStyle = C.sub; g.textAlign = 'left'; g.textBaseline = 'top';
  const dayTag = (t, x) => { const w = g.measureText(t).width; g.fillStyle = 'rgba(0,0,0,0.8)'; g.fillRect(x - 4, P.T + 5, w + 8, 21); g.fillStyle = C.sub; g.fillText(t, x, P.T + 8); };
  if (st.prev) dayTag(`${md(st.prev)} 前日の後場（参考）`, P.L + 6);
  const it = G.findIndex((x) => x.d === st.today);
  dayTag(`${md(st.today)} 当日`, xT0 + 8);
  // 範囲外の値段（▲▼）
  const outBox = (lst, top) => {
    if (!lst.length) return;
    const txt = lst.map(([nm, v]) => `${top ? '▲' : '▼'}${nm} ${fmt(v)}`).join('　');
    g.font = F(13); const w = g.measureText(txt).width;
    const x0 = P.R - 8 - w, y0 = top ? P.T + 6 : P.B - 26;
    g.fillStyle = 'rgba(26,26,26,0.9)'; g.fillRect(x0 - 5, y0, w + 10, 20); g.strokeStyle = '#555'; g.strokeRect(x0 - 5, y0, w + 10, 20);
    g.fillStyle = C.hi; g.textBaseline = 'middle'; g.fillText(txt, x0, y0 + 10);
  };
  outBox(above.sort((a, b) => a[1] - b[1]), true); outBox(below.sort((a, b) => b[1] - a[1]), false);
  // MACD
  let mlo = Infinity, mhi = -Infinity;
  for (const x of G) { mlo = Math.min(mlo, x.macd, x.sg, x.macd - x.sg); mhi = Math.max(mhi, x.macd, x.sg, x.macd - x.sg); }
  const mp = (mhi - mlo) * 0.08 || 1; mlo -= mp; mhi += mp;
  const MY = (v) => P.mB - ((v - mlo) / (mhi - mlo)) * (P.mB - P.mT);
  g.save(); g.beginPath(); g.rect(P.L, P.mT, P.R - P.L, P.mB - P.mT); g.clip();
  for (const v of nice(mlo, mhi, 5)) { g.strokeStyle = C.grid; g.beginPath(); g.moveTo(P.L, MY(v)); g.lineTo(P.R, MY(v)); g.stroke(); }
  G.forEach((x, i) => { const h2 = x.macd - x.sg; g.fillStyle = h2 >= 0 ? '#4a7a4a' : '#7a4a4a'; const y0 = MY(0), y1 = MY(h2); g.fillRect(X(i) - BW(i) / 2, Math.min(y0, y1), BW(i), Math.abs(y1 - y0)); });
  g.strokeStyle = C.spine; g.beginPath(); g.moveTo(P.L, MY(0)); g.lineTo(P.R, MY(0)); g.stroke();
  const mline = (key, color) => { g.strokeStyle = color; g.lineWidth = 1.4; g.beginPath(); G.forEach((x, i) => (i && i !== nPrev ? g.lineTo(X(i), MY(x[key])) : g.moveTo(X(i), MY(x[key])))); g.stroke(); };
  mline('macd', C.es); mline('sg', '#ffa500');
  G.forEach((x, i) => {
    if (i < nPrev || !(x.mb || x.ms)) return;
    const y = MY(x.macd), up2 = x.mb, sz = 6;
    g.beginPath();
    if (up2) { g.moveTo(X(i), y + 4); g.lineTo(X(i) - sz, y + 4 + sz * 1.6); g.lineTo(X(i) + sz, y + 4 + sz * 1.6); }
    else { g.moveTo(X(i), y - 4); g.lineTo(X(i) - sz, y - 4 - sz * 1.6); g.lineTo(X(i) + sz, y - 4 - sz * 1.6); }
    g.closePath(); g.fillStyle = up2 ? '#7dff9a' : '#ff8a96'; g.fill();
  });
  g.restore();
  g.font = F(13); g.fillStyle = C.sub; g.textAlign = 'left'; g.textBaseline = 'top'; g.fillText(`MACD（${SIG.macd.join('・')}）　水色＝MACD（12本と26本の差）・オレンジ＝シグナル（9本）・棒＝その差　｜　MACDの合図：緑の▲＝水色がオレンジを上に抜けた・赤の▼＝下に抜けた`, P.L + 8, P.mT + 6);
  g.textAlign = 'right'; g.textBaseline = 'middle';
  for (const v of nice(mlo, mhi, 5)) g.fillText(fmt(v, Math.abs(mhi - mlo) < 5 ? 2 : 0), P.L - 6, MY(v));
  // 枠線と横軸の時刻（最後の足の時刻を黄色で）
  g.strokeStyle = C.spine; g.lineWidth = 1; g.strokeRect(P.L, P.T, P.R - P.L, P.B - P.T); g.strokeRect(P.L, P.mT, P.R - P.L, P.mB - P.mT);
  g.textAlign = 'center'; g.textBaseline = 'top';
  for (const [xx, t, last] of tk) {
    g.font = F(13, last ? 'bold' : ''); g.fillStyle = last ? C.hi : C.sub;
    g.fillText(t, xx, P.B + 6); g.fillText(t, xx, P.mB + 6);
  }
  // 右：日足の位置
  if (Dy) drawLadder(g, F, Dy, today, G[n - 1].c);
  // 見出し
  const dd = st.today;
  const cov = st.cover;
  const liq = !Number.isFinite(cov) ? '' : cov >= LIQ.use ? '' : cov >= LIQ.care ? '　注意：99%未満' : '　候補外：95%未満';
  const nb = today.filter((x) => x.xb).length, ns = today.filter((x) => x.xs).length;
  const mg = Dy && Dy.I.margin && Number.isFinite(Dy.I.margin.ratio) ? `信用倍率 ${Dy.I.margin.ratio.toFixed(2)}倍（${Dy.I.margin.date.slice(5).replace('-', '/')} 時点）` : '信用倍率 ―';
  g.font = F(26, 'bold'); g.fillStyle = C.fg; g.textAlign = 'left'; g.textBaseline = 'alphabetic';
  g.fillText(`${st.code} ${st.name}　1分足 EMAバンド（15分・1時間）`, P.L, 44);
  // 前日の判定の種類（色付きの札）
  if (Dy && Dy.I.judge && Dy.I.judge.kind) {
    const k = Dy.I.judge.kind, col = { 両方: ['#ffc94d', '#5a3b00'], 新押し目: ['#bfe0ff', '#123e6b'], 押し目判定: ['#c9efcf', '#0b5d1e'] }[k];
    const txt = `${Dy.word}判定：${k}${Dy.I.judge.caution === '要注意' ? '（要注意）' : ''}`;
    g.font = F(17, 'bold'); const tw = g.measureText(txt).width, x0 = 1280;
    g.fillStyle = col[0]; g.fillRect(x0, 22, tw + 20, 30); g.fillStyle = col[1]; g.fillText(txt, x0 + 10, 44);
  }
  g.font = F(16); g.fillStyle = C.sub;
  const bn = Dy && Number.isFinite(Dy.I.day.big_net) ? `${Dy.word}大口ネット率 ${Dy.I.day.big_net >= 0 ? '+' : '−'}${Math.abs(Dy.I.day.big_net).toFixed(1)}pt` : '';
  g.fillText(`${dd.slice(0, 4)}/${md(dd)} ${secStr(st.last)} までのCSVを反映　｜　前日の約定のあった1分間 ${Number.isFinite(cov) ? cov.toFixed(0) + '%' : '―（前日のCSVなし）'}${liq}　｜　${mg}　｜　${bn}　｜　当日の合図 ▲${nb}・▼${ns}　VWAP ${today.filter((x) => x.vb || x.vs).length}　MACD ${today.filter((x) => x.mb || x.ms).length}　★${today.filter((x) => x.wb || x.ws).length}　｜　合図の条件 ${SIGNAL_VERSION}`, P.L, 76);
  // 凡例（上段）
  drawLegend(g, F);
  // 注記
  g.font = F(12.5); g.fillStyle = '#bbbbbb'; g.textAlign = 'left'; g.textBaseline = 'alphabetic';
  const iw = Dy ? `日足の情報：${md(Dy.dd)} の値（${S.infoName}）` : '日足の情報：なし（日足の値段・帯・信用は出ません）';
  g.fillText(`右の「日足の位置」は、日足の帯・需給の帯・前日の値段・信用の平均値段と、当日の値段の範囲（黄色の枠）の関係。画面の範囲外の値段は、上下の端に▲▼と値段で表示。　${iw}`, P.L, H - 30);
  return cv;
}
function drawLegend(g, F) {
  const items = [
    ['band', C.bl, '1時間の帯（60本）'], ['band', C.green, '緑のすき間'], ['line', C.el, '60本の終値EMA'], ['band', 'rgba(138,138,138,0.35)', '需給の帯（範囲内）'],
    ['triO', C.green, '買い：交差（機関は逆か中立）'], ['triO', C.red, '売り：交差（機関は逆か中立）'], ['dot', '#ffa0a8', '参考：60本の帯を下に抜けた'],
    ['band', C.bs, '15分の帯（15本）'], ['band', C.red, '赤のすき間'], ['line', C.es, '15本の終値EMA'], ['none', '', ''],
    ['triF', C.green, '買い：交差（機関も同じ向き）'], ['triF', C.red, '売り：交差（機関も同じ向き）'], ['dot', '#9dff9d', '参考：60本の帯を上に抜けた'], ['sq', C.sq, '参考：すき間の出始め（足の下＝緑、上＝赤）'],
    ['line', '#c39bff', '当日のVWAP'], ['dash', '#c39bff', '前日のVWAP'], ['band', 'rgba(111,168,220,0.5)', '前日の7割範囲'], ['dash', '#ffd0a0', '前日のザラバ最多価格'],
    ['none', '', '機関の向きは、寄り付き・後場寄りの板寄せを除いて数える'],
  ];
  const extra = [['dia', '#c39bff', 'VWAPの合図（足の下の吹き出し。点線で足とつなぐ。縁が緑＝上に抜けた・赤＝下に抜けた）'], ['star', '#ffd700', '重なり（VWAPとMACDが同じ向きで3分以内。吹き出し・縁の色は同じ）']];
  const x0 = P.L, y0 = 92, colW = [165, 130, 160, 170, 240, 240, 225, 330];
  g.fillStyle = 'rgba(26,26,26,0.95)'; g.fillRect(x0, y0, 1700, 108); g.strokeStyle = C.spine; g.strokeRect(x0, y0, 1700, 108);
  const row1 = items.slice(0, 7), row2 = items.slice(7);
  const put = (it, x, y) => {
    const [k, c, t] = it; if (k === 'none') return;
    g.globalAlpha = k === 'band' ? 0.8 : 1;
    if (k === 'band') { g.fillStyle = c; g.fillRect(x, y - 6, 26, 12); }
    if (k === 'line') { g.strokeStyle = c; g.lineWidth = 2; g.beginPath(); g.moveTo(x, y); g.lineTo(x + 26, y); g.stroke(); }
    if (k === 'dash') { g.strokeStyle = c; g.lineWidth = 1.6; g.setLineDash([5, 3]); g.beginPath(); g.moveTo(x, y); g.lineTo(x + 26, y); g.stroke(); g.setLineDash([]); }
    g.globalAlpha = 1;
    if (k === 'triO' || k === 'triF') {
      const upw = c === C.green; g.beginPath();
      if (upw) { g.moveTo(x + 13, y - 7); g.lineTo(x + 5, y + 6); g.lineTo(x + 21, y + 6); } else { g.moveTo(x + 13, y + 7); g.lineTo(x + 5, y - 6); g.lineTo(x + 21, y - 6); }
      g.closePath(); if (k === 'triF') { g.fillStyle = c; g.fill(); g.strokeStyle = '#fff'; g.lineWidth = 1; g.stroke(); } else { g.strokeStyle = c; g.lineWidth = 1.8; g.stroke(); }
    }
    if (k === 'dot') { g.beginPath(); g.arc(x + 13, y, 4, 0, Math.PI * 2); g.fillStyle = c; g.fill(); }
    if (k === 'sq') { g.fillStyle = c; g.fillRect(x + 8, y - 5, 10, 10); }
    g.font = F(13); g.fillStyle = C.sub; g.textAlign = 'left'; g.textBaseline = 'middle'; g.fillText(t, x + 34, y);
  };
  let x = x0 + 12; row1.forEach((it, i) => { put(it, x, y0 + 16); x += colW[i]; });
  const r2 = row2.slice(0, 8), r3 = row2.slice(8);
  x = x0 + 12; r2.forEach((it, i) => { put(it, x, y0 + 42); x += colW[i]; });
  x = x0 + 12; r3.forEach((it, i) => { put(it, x, y0 + 68); x += [165, 165, 170, 230][i] || 0; });
  x = x0 + 12 + 165 + 165 + 170 + 230 + 10;
  for (const [k, c, t] of extra) {
    if (k === 'dia') { g.beginPath(); g.moveTo(x + 13, y0 + 61); g.lineTo(x + 19, y0 + 68); g.lineTo(x + 13, y0 + 75); g.lineTo(x + 7, y0 + 68); g.closePath(); g.fillStyle = c; g.fill(); }
    if (k === 'star') { g.beginPath(); for (let t2 = 0; t2 < 10; t2++) { const r = t2 % 2 ? 3.5 : 8, a = -Math.PI / 2 + (t2 * Math.PI) / 5; g.lineTo(x + 13 + r * Math.cos(a), y0 + 68 + r * Math.sin(a)); } g.closePath(); g.fillStyle = c; g.fill(); }
    g.font = F(13); g.fillStyle = C.sub; g.textAlign = 'left'; g.textBaseline = 'middle'; g.fillText(t, x + 30, y0 + 68); x += g.measureText(t).width + 50;
  }
  g.font = F(12); g.fillStyle = '#ffd27a'; g.fillText(r3[4][2], x0 + 12, y0 + 94);
}
function drawLadder(g, F, Dy, today, now) {
  let lo = Infinity, hi = -Infinity;
  for (const x of today) { lo = Math.min(lo, x.l); hi = Math.max(hi, x.h); }
  const vals = [lo, hi, ...(Dy.VA || []), ...Dy.LV.map((x) => x[1]), ...Dy.BANDS.flatMap((b) => [b[1], b[2]]), ...Dy.zones.flatMap((z) => [z.lo, z.hi])].filter(Number.isFinite);
  const L0 = Math.min(...vals), L1 = Math.max(...vals), pd = (L1 - L0) * 0.04 || 1;
  const Y = (v) => P.lB - ((v - (L0 - pd)) / (L1 + pd - (L0 - pd))) * (P.lB - P.lT);
  const XL = (f) => P.lL + f * (P.lR - P.lL);
  g.fillStyle = C.ax; g.fillRect(P.lL, P.lT, P.lR - P.lL, P.lB - P.lT);
  for (const z of Dy.zones) { g.fillStyle = 'rgba(138,138,138,0.6)'; g.fillRect(XL(0.02), Y(z.hi), XL(0.27) - XL(0.02), Y(z.lo) - Y(z.hi)); }
  const B20 = Dy.BANDS.find((b) => b[0].includes('20')), B5 = Dy.BANDS.find((b) => b[0].includes('5日'));
  if (B20) { g.fillStyle = 'rgba(184,134,11,0.75)'; g.fillRect(XL(0.30), Y(B20[2]), XL(0.50) - XL(0.30), Y(B20[1]) - Y(B20[2])); }
  if (B5) { g.fillStyle = 'rgba(42,161,179,0.75)'; g.fillRect(XL(0.52), Y(B5[2]), XL(0.72) - XL(0.52), Y(B5[1]) - Y(B5[2])); }
  for (const [, v, cc, dash] of Dy.LV) { g.strokeStyle = cc; g.lineWidth = 1.4; g.setLineDash(dash); g.beginPath(); g.moveTo(XL(0), Y(v)); g.lineTo(XL(1), Y(v)); g.stroke(); }
  g.setLineDash([]);
  if (Dy.VA) { g.fillStyle = 'rgba(111,168,220,0.75)'; g.fillRect(XL(0.74), Y(Dy.VA[1]), XL(0.80) - XL(0.74), Math.max(2, Y(Dy.VA[0]) - Y(Dy.VA[1]))); }
  if (Number.isFinite(lo)) { g.strokeStyle = C.hi; g.lineWidth = 2; g.strokeRect(XL(0), Y(hi), XL(1) - XL(0), Math.max(2, Y(lo) - Y(hi))); }
  if (Number.isFinite(now)) { g.strokeStyle = '#ffffff'; g.lineWidth = 3; g.beginPath(); g.moveTo(XL(0.83), Y(now)); g.lineTo(XL(0.98), Y(now)); g.stroke(); }
  g.strokeStyle = C.spine; g.lineWidth = 1; g.strokeRect(P.lL, P.lT, P.lR - P.lL, P.lB - P.lT);
  g.font = F(13); g.fillStyle = C.sub; g.textAlign = 'center'; g.textBaseline = 'bottom'; g.fillText('日足の位置', (P.lL + P.lR) / 2, P.lT - 6);
  g.font = F(12); g.textBaseline = 'top';
  [['需給', 0.145], ['20日', 0.40], ['5日', 0.62]].forEach(([t, f]) => g.fillText(t, XL(f), P.lB + 4));
  // 右の目盛り
  const step = (() => { const s0 = (L1 - L0 + 2 * pd) / 6, p = 10 ** Math.floor(Math.log10(s0)), q = s0 / p; return (q < 1.5 ? 1 : q < 3 ? 2 : q < 7 ? 5 : 10) * p; })();
  g.font = F(11); g.textAlign = 'left'; g.textBaseline = 'middle'; g.fillStyle = C.sub;
  for (let v = Math.ceil((L0 - pd) / step) * step; v <= L1 + pd; v += step) g.fillText(fmt(v), P.lR + 4, Y(v));
  if (Number.isFinite(now)) {
    const t = `今 ${fmt(now, now % 1 ? 1 : 0)}`; g.font = F(12, 'bold'); const w = g.measureText(t).width;
    g.fillStyle = '#ffffff'; g.fillRect(P.lR + 2, Y(now) - 9, w + 8, 18);
    g.beginPath(); g.moveTo(P.lR - 4, Y(now)); g.lineTo(P.lR + 2, Y(now) - 6); g.lineTo(P.lR + 2, Y(now) + 6); g.closePath(); g.fill();
    g.fillStyle = '#000000'; g.textAlign = 'left'; g.textBaseline = 'middle'; g.fillText(t, P.lR + 6, Y(now) + 0.5);
  }
  // 見方
  const hd0 = [['rect', 'rgba(138,138,138,0.6)', '需給の帯'], ['rect', 'rgba(184,134,11,0.75)', '日足20日の帯'], ['rect', 'rgba(42,161,179,0.75)', '日足5日の帯'],
    ...Dy.LV.map(([nm, , cc, dash]) => ['line', cc, nm, dash]), ['box', C.hi, '当日の値段の範囲'], ['now', '#ffffff', '今の値段（白・右に値段）']];
  hd0.splice(3, 0, ['rect', 'rgba(111,168,220,0.75)', '前日の7割範囲']);
  const hd = hd0;
  const bx = W - 235, by = 640, bh = 22 + hd.length * 18;
  g.fillStyle = 'rgba(26,26,26,0.95)'; g.fillRect(bx, by, 215, bh); g.strokeStyle = C.spine; g.strokeRect(bx, by, 215, bh);
  g.font = F(12, 'bold'); g.fillStyle = C.sub; g.textAlign = 'left'; g.textBaseline = 'middle'; g.fillText('日足の位置の見方', bx + 8, by + 12);
  hd.forEach(([k, c, t, dash], i) => {
    const y = by + 30 + i * 18, x = bx + 8;
    if (k === 'rect') { g.fillStyle = c; g.fillRect(x, y - 6, 22, 12); }
    if (k === 'line') { g.strokeStyle = c; g.lineWidth = 1.5; g.setLineDash(dash); g.beginPath(); g.moveTo(x, y); g.lineTo(x + 22, y); g.stroke(); g.setLineDash([]); }
    if (k === 'box') { g.strokeStyle = c; g.lineWidth = 1.6; g.strokeRect(x, y - 6, 22, 12); }
    if (k === 'now') { g.strokeStyle = c; g.lineWidth = 3; g.beginPath(); g.moveTo(x, y); g.lineTo(x + 22, y); g.stroke(); }
    g.font = F(12.5); g.fillStyle = C.sub; g.fillText(t, x + 30, y);
  });
}

/* ---------- 読み込みと画面 ---------- */
function setStatus(t, cls) { const s = $('status'); s.textContent = t; s.className = 'status' + (cls ? ' ' + cls : ''); }
const sleep = () => new Promise((r) => setTimeout(r, 0));

async function rebuild() {
  S.stocks = []; S.notices = [];
  if (!S.files.length) { render(); return; }
  setStatus('読み込んでいます…');
  await sleep();
  // 銘柄・日付ごとに分ける。同じ銘柄・同じ日が2つあれば、約定の多いほう（新しいCSV）を使う
  const by = new Map(), order = [];
  const bad = [];
  for (const f of S.files) {
    const ni = nameInfo(f.name);
    if (!ni) { bad.push(f.name); continue; }
    let t;
    try { t = parseTicks(await f.text()); } catch (e) { bad.push(`${f.name}（${e.message}）`); continue; }
    if (!t.s.length) { bad.push(`${f.name}（約定がありません）`); continue; }
    if (!by.has(ni.code)) { by.set(ni.code, new Map()); order.push(ni.code); }
    const m = by.get(ni.code), old = m.get(ni.date);
    if (!old || t.s.length > old.n) m.set(ni.date, { date: ni.date, bars: dayBars(t), last: t.s.filter((s) => s !== 55800).reduce((a, b) => Math.max(a, b), 0) || t.s[t.s.length - 1], n: t.s.length });
  }
  if (bad.length) S.notices.push(`読めなかったファイル：${bad.join('、')}`);
  for (const code of order) {
    const days = [...by.get(code).values()].sort((a, b) => (a.date < b.date ? -1 : 1));
    const st = buildStock(code, days);
    const I = S.info && S.info.stocks ? S.info.stocks[code] : null;
    st.name = I ? I.name : '';
    const notes = [];
    if (days.length < 2) notes.push('前日のCSVがないため、帯と合図は当日の足だけで計算しています（9時台は参考値）');
    if (!S.info) notes.push('日足の情報を選んでいないため、日足の値段・帯・信用は出ません');
    else if (!I) notes.push('日足の情報にこの銘柄がありません');
    else if (st.prev && I.date.replace(/-/g, '') !== st.prev) notes.push(`日足の情報は ${md(I.date.replace(/-/g, ''))} の値です（表示している前日 ${md(st.prev)} と違います）`);
    else if (!st.prev && I.date.replace(/-/g, '') >= st.today) notes.push(`日足の情報（${md(I.date.replace(/-/g, ''))}）が当日と同じか後の日です`);
    if (Number.isFinite(st.cover) && st.cover < LIQ.care) notes.push(`前日の約定のあった1分間が ${st.cover.toFixed(0)}% のため、デイトレの候補外です`);
    st.notes = notes;
    S.stocks.push(st);
  }
  S.idx = Math.min(S.idx, Math.max(0, S.stocks.length - 1));
  setStatus(S.stocks.length ? `${S.stocks.length}銘柄を読み込みました。` : '歩み値CSVを選んでください。', S.stocks.length ? 'ok' : '');
  render();
}

function render() {
  const tabs = $('tabs'); tabs.innerHTML = '';
  S.stocks.forEach((st, i) => {
    const b = document.createElement('button');
    const cov = st.cover;
    const mark = !Number.isFinite(cov) ? '' : cov >= LIQ.use ? '' : cov >= LIQ.care ? ' △' : ' ×';
    b.textContent = `${st.code} ${st.name || ''}${mark}`;
    b.className = 'tab' + (i === S.idx ? ' on' : '') + (mark === ' ×' ? ' out' : '');
    b.onclick = () => { S.idx = i; render(); };
    tabs.appendChild(b);
  });
  const box = $('chart'); box.innerHTML = '';
  const nb = $('notes'); nb.innerHTML = '';
  if (!S.stocks.length) { box.innerHTML = '<p class="empty">歩み値CSVを選ぶと、ここに1分足が出ます。</p>'; return; }
  const st = S.stocks[S.idx];
  box.appendChild(drawStock(st));
  for (const t of [...S.notices, ...st.notes]) { const p = document.createElement('p'); p.textContent = '⚠ ' + t; nb.appendChild(p); }
  nb.style.display = nb.children.length ? '' : 'none';
}

async function onInfo(file) {
  if (!file) return;
  $('infoName').textContent = file.name;
  try {
    const d = JSON.parse(await file.text());
    if (d.format !== '日足の情報' || !d.stocks) throw new Error('日足の情報のファイルではありません');
    S.info = d; S.infoName = file.name;
    setStatus(`日足の情報を読み込みました（${d.last_date.replace(/-/g, '/')}・${d.stock_count}銘柄）。`, 'ok');
  } catch (e) { S.info = null; S.infoName = ''; setStatus('日足の情報を読み込めませんでした：' + e.message, 'err'); }
  await rebuild();
}
async function onCsv(files) {
  S.files = [...files];
  $('csvName').textContent = S.files.length ? `${S.files.length}件` : '未選択';
  await rebuild();
}
function init() {
  $('ver').textContent = `デイトレ 1分足 ${APP_VERSION} ／ 合図の条件 ${SIGNAL_VERSION}`;
  $('info').addEventListener('change', (e) => onInfo(e.target.files[0]));
  $('csv').addEventListener('change', (e) => onCsv(e.target.files));
  $('clear').addEventListener('click', () => {
    S.info = null; S.infoName = ''; S.files = []; $('info').value = ''; $('csv').value = '';
    $('infoName').textContent = '未選択'; $('csvName').textContent = '未選択'; setStatus('クリアしました。'); rebuild();
  });
  document.addEventListener('keydown', (e) => {
    if (!S.stocks.length || e.target.tagName === 'INPUT') return;
    if (e.key === 'ArrowRight') { S.idx = (S.idx + 1) % S.stocks.length; render(); }
    if (e.key === 'ArrowLeft') { S.idx = (S.idx - 1 + S.stocks.length) % S.stocks.length; render(); }
  });
  render();
}
init();
