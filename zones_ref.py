"""需給の帯 Python参照版 v1.0（工程6・仕様の確認用。EMAページ ema/app.js v1.3 と同じ計算）

使い方: python zones_ref.py 出力JSON 集計ブック(古い順)... -- 銘柄リスト.md

仕様（工程4-1・4-2・5で確定）
  ・計算期間：銘柄ごとに、株価のある記録の直近120件（足りなければあるだけ）
  ・株式分割：EMAページと同じ補正を、安値・高値と7割範囲（下端・上端）にもかける
  ・1日の売買代金の割り振り：7割範囲（下端>0 かつ 上端>=下端）があれば70%を7割範囲・30%を安値〜高値に、
    なければ100%を安値〜高値に、価格の幅に比例して割り振る（幅が0の日は、その値段の区切りに全部）
  ・計算期間の安値〜高値を60に区切って足す。機関ネット率は割り振った代金で重み付けする（空欄は0）
  ・帯：平均の1.3倍を超える区切りが隣り合えば1本にまとめる。代金2%未満は描かない。多い順に最大4本
  ・色：機関ネット率 +3pt以上＝機関買い優勢（青）、−3pt以下＝機関売り優勢（赤）、その間＝拮抗（斜線）
    計算期間に機関の約定（機関高・機関中の買い売り）がまったくない銘柄は、すべて拮抗
  ・上値／下値：帯の下端が最新の終値より上なら上値、上端が下なら下値、それ以外は現在値
"""
import json
import sys
import numpy as np
import pandas as pd
sys.path.insert(0, '/home/claude')
import split_adjust
import ema_band_chart as E

VERSION = 'v1.0'
PERIOD, NBINS, K, MAXZ, MINSHARE, NET, VA_SHARE = 120, 60, 1.3, 4, 0.02, 3.0, 0.7
VA_COLS = ['7割範囲_下端', '7割範囲_上端']
INST = ['機関高_買い', '機関中_買い', '機関高_売り', '機関中_売り']
# 分割の補正を7割範囲にもかける
for c in VA_COLS:
    if c not in split_adjust.PRICE_COLS:
        split_adjust.PRICE_COLS.append(c)


def zones(d):
    p = d.tail(PERIOD)
    out = dict(n=len(p), va_days=0, has_net=False, zones=[], shares=[], lo=None, hi=None)
    if not len(p):
        return out
    lo, hi = float(p['low'].min()), float(p['high'].max())
    out['lo'], out['hi'] = lo, hi
    out['has_net'] = bool((p[INST].fillna(0).abs().sum(axis=1) > 0).any())
    if not hi > lo:
        return out
    edges = np.linspace(lo, hi, NBINS + 1)
    amt = np.zeros(NBINS)
    net = np.zeros(NBINS)

    def spread(a, b, money, n):
        if b <= a:
            i = min(NBINS - 1, max(0, int(np.searchsorted(edges, a, side='right')) - 1))
            amt[i] += money
            net[i] += money * n
            return
        ov = np.clip(np.minimum(edges[1:], b) - np.maximum(edges[:-1], a), 0, None) / (b - a)
        amt[:] += money * ov
        net[:] += money * ov * n

    for _, r in p.iterrows():
        money = r['turnover']
        if not (money > 0):
            continue
        n = r['inst_net'] if pd.notna(r['inst_net']) else 0.0
        vl, vh = r.get(VA_COLS[0]), r.get(VA_COLS[1])
        if pd.notna(vl) and pd.notna(vh) and vl > 0 and vh >= vl:
            out['va_days'] += 1
            spread(vl, vh, money * VA_SHARE, n)
            spread(r['low'], r['high'], money * (1 - VA_SHARE), n)
        else:
            spread(r['low'], r['high'], money, n)
    total = amt.sum()
    if not total > 0:
        return out
    over = amt > amt.mean() * K
    zs, i = [], 0
    while i < NBINS:
        if over[i]:
            j = i
            while j + 1 < NBINS and over[j + 1]:
                j += 1
            a = amt[i:j + 1].sum()
            nn = net[i:j + 1].sum() / a
            kind = 'even' if not out['has_net'] else ('buy' if nn >= NET else 'sell' if nn <= -NET else 'even')
            zs.append(dict(lo=float(edges[i]), hi=float(edges[j + 1]), share=float(a / total), net=float(nn), kind=kind, b0=i, b1=j))
            i = j + 1
        else:
            i += 1
    zs = [z for z in zs if z['share'] >= MINSHARE]
    zs = sorted(zs, key=lambda z: -z['share'])[:MAXZ]   # 同じ割合なら価格の低い順（安定な並べ替え）
    close = float(p['close'].iloc[-1])
    for z in zs:
        z['pos'] = '上値' if z['lo'] > close else '下値' if z['hi'] < close else '現在値'
    out['zones'] = zs
    out['shares'] = (amt / total).tolist()
    return out


def load(paths):
    books = [E.load_book(x) for x in paths]
    for b in books:
        for c in VA_COLS:
            if c not in b:
                b[c] = np.nan
    return books


if __name__ == '__main__':
    args = sys.argv[1:]
    sep = args.index('--')
    books = load(args[1:sep])
    codes = [l.split('|')[1].strip() for l in open(args[sep + 1], encoding='utf-8') if l.startswith('|')][2:]
    res = {}
    for code in codes:
        d = E.prepare(books, code)
        if not len(d):
            continue
        res[code] = zones(d)
    json.dump(res, open(args[0], 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    for c, r in res.items():
        print(c, r['n'], '日', '7割', r['va_days'], [(round(z['lo'], 1), round(z['hi'], 1), z['kind'], round(z['net'], 1), round(z['share'] * 100, 1)) for z in r['zones']])
