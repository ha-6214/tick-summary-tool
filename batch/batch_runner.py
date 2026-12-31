#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
歩み値 一括集計 呼び出し係 v1.8
──────────────────────────────────
集計の計算そのものは一切持たない。原本 tick_value_summary.py を
1銘柄ずつそのまま実行し、その出力を集めて表にするだけの係である。

画面（index.html）からは、次の順に呼ぶ。

  load_engine(原本のテキスト)          … 原本を読み込む
  load_master(銘柄マスタMDのテキスト)   … 銘柄マスタを読み込む
  load_kiroku(記録ファイルの行のJSON)   … v1.8：記録ファイル（xlsx）の中身を読み込む
                                          前日の値・確かめ用の大口の基準・判定ファイルの元になる
  load_prev([{name, text}, ...])       … 前日データ（JSON/MD）を読み込む（記録ファイルがないときの予備）
  check([CSVファイル名, ...])          … 事前検証だけを行う
  run_one(CSVファイル名, CSVのテキスト) … 1銘柄を集計する
  finalize()                           … 記録用CSV・判定ファイル（xlsx）・JSON・MD一式を作る

原本には手を入れない。ルールの改定は原本だけを直す。
"""

import io
import json
import re
import sys
import zipfile
from datetime import datetime, timezone, timedelta

RUNNER_VERSION = "v1.8"
SCHEMA_VERSION = "1.0"

# 集計ルールの互換の区分。判定に使う数値の意味が変わる改定のときだけ、
# ここの記号を変える（例 "A" → "B"）。同じ記号どうしなら前日比を判定する。
RULE_COMPAT = {
    "v1.13": "A",
    "v1.14": "A",
    # v1.15 で判定と買いスコアを見直したが、貼り付け15項目の中身は変えていない。
    # そのため前日データはv1.14のものをそのまま使える。
    "v1.15": "A",
    # v1.16 はザラバの価格帯を出力に足しただけで、貼り付け15項目と判定は変えていない。
    "v1.16": "A",
    # v1.17 は新しい分類を「３．貼り付け用」として足しただけで、貼り付け15項目・6項目と判定は変えていない。
    "v1.17": "A",
}
DEFAULT_COMPAT = "A"

_ENGINE_SRC = None
_ENGINE_VERSION = ""
_MASTER = {}          # code -> dict
_MASTER_ORDER = []    # 銘柄コード順
_MASTER_VERSION = ""
_PREV = {}            # code -> dict(date, row15, rule_version, compat, source)
_RESULTS = {}         # code -> dict
_TODAY = ""
_KIROKU = []          # v1.8：記録ファイルの行（列名→値）
_KIROKU_INFO = {}


# ============================================================
# 共通の小道具
# ============================================================
def _num(s, default=None):
    if s is None:
        return default
    t = str(s).strip()
    for ch in [',', '円', '株', '倍', '%', '％', ' ', '　']:
        t = t.replace(ch, '')
    if t in ('', '-', 'ー', '―'):
        return default
    try:
        v = float(t)
    except ValueError:
        return default
    return int(v) if v == int(v) else v


def _norm_date(s):
    if not s:
        return ''
    t = re.sub(r'[年月/.\-]', ' ', str(s)).replace('日', ' ')
    p = [x for x in t.split() if x.isdigit()]
    if len(p) < 3:
        return ''
    return '%04d-%02d-%02d' % (int(p[0]), int(p[1]), int(p[2]))


def _compat_of(rule_version):
    rule_version = str(rule_version or '').rstrip('+')
    return RULE_COMPAT.get(str(rule_version).strip(), DEFAULT_COMPAT)


def _code_from_name(fname):
    """CSVのファイル名から銘柄コードと日付を取り出す。
    英字を含むコード（194A など）と、連番付きの名前にも対応する。"""
    m = re.search(r'qr[-_]([0-9][0-9A-Za-z]{2,4})[-_](\d{8}|\d{4}[-/.]\d{1,2}[-/.]\d{1,2})',
                  fname, re.IGNORECASE)
    if not m:
        return '', ''
    code = m.group(1)
    d = m.group(2)
    if len(d) == 8 and d.isdigit():
        d = '%s-%s-%s' % (d[0:4], d[4:6], d[6:8])
    return code, _norm_date(d)


# ============================================================
# 原本と銘柄マスタの読み込み
# ============================================================
def load_engine(src_text):
    global _ENGINE_SRC, _ENGINE_VERSION
    _ENGINE_SRC = src_text
    m = re.search(r'RULE_VERSION\s*=\s*["\']([^"\']+)["\']', src_text)
    _ENGINE_VERSION = m.group(1) if m else ''
    return {"rule_version": _ENGINE_VERSION, "compat": _compat_of(_ENGINE_VERSION),
            "runner_version": RUNNER_VERSION}


def load_master(md_text):
    """銘柄マスタMDの表を読み取る。列は位置ではなく見出しの名前で見分ける。"""
    global _MASTER, _MASTER_ORDER, _MASTER_VERSION
    _MASTER, _MASTER_ORDER = {}, []
    m = re.search(r'master_version:\s*(\S+)', md_text)
    _MASTER_VERSION = m.group(1) if m else ''

    alias = {
        '銘柄コード': 'code', 'コード': 'code', '証券コード': 'code',
        '銘柄名称': 'name', '銘柄名': 'name', '名称': 'name',
        '年初来高値': 'year_high',
        '年初来高値日付': 'year_high_date', '年初来高値の日付': 'year_high_date',
        '信用売れ残': 'margin_sell', '信用売残': 'margin_sell',
        '信用買い残': 'margin_buy', '信用買残': 'margin_buy',
        '信用倍率': 'margin_ratio',
        '備考': 'note',
    }

    header, dup = None, []
    for line in md_text.splitlines():
        line = line.strip()
        if not line.startswith('|'):
            continue
        cells = [c.strip() for c in line.strip('|').split('|')]
        if header is None:
            keys = [alias.get(c.replace(' ', '').replace('　', ''), '') for c in cells]
            if 'code' in keys and 'name' in keys:
                header = keys
            continue
        if all(set(c) <= set('-: ') for c in cells):
            continue
        rec = {}
        for k, v in zip(header, cells):
            if k:
                rec[k] = v
        code = str(rec.get('code', '')).strip()
        if not code:
            continue
        if code in _MASTER:
            dup.append(code)
            continue
        _MASTER[code] = {
            'code': code,
            'name': rec.get('name', ''),
            'year_high': _num(rec.get('year_high')),
            'year_high_date': _norm_date(rec.get('year_high_date')),
            'margin_sell': _num(rec.get('margin_sell')),
            'margin_buy': _num(rec.get('margin_buy')),
            'margin_ratio': _num(rec.get('margin_ratio')),
            'note': rec.get('note', ''),
        }
        _MASTER_ORDER.append(code)
    _MASTER_ORDER.sort()
    no_high = [c for c in _MASTER_ORDER if _MASTER[c]['year_high'] is None]
    return {"count": len(_MASTER), "duplicated": dup, "no_year_high": no_high,
            "master_version": _MASTER_VERSION}


# ============================================================
# 前日データの読み込み（JSONを正とし、MDも受け付ける）
# ============================================================
def _prev_from_json(text, source):
    got = {}
    data = json.loads(text)
    rv = data.get('rule_version', '')
    for st in data.get('stocks', []):
        row = st.get('paste1')
        if not row or len(row) != 15:
            continue
        row2 = st.get('paste2')
        row2 = [float(x) for x in row2] if row2 and len(row2) == 6 else None
        got[str(st.get('code'))] = {
            'date': data.get('date', ''),
            'row15': [float(x) for x in row],
            'row6': row2,
            'rule_version': st.get('rule_version', rv),
            'source': source,
            'kind': 'JSON',
        }
    return got


def _prev_from_md(text, source):
    head = {}
    lines = text.splitlines()
    if lines and lines[0].strip() == '---':
        for line in lines[1:]:
            if line.strip() == '---':
                break
            if ':' in line:
                k, v = line.split(':', 1)
                head[k.strip()] = v.strip().strip('\'"')
    def _nums(line, n):
        parts = line.replace('\t', ' ').split()
        if len(parts) != n:
            return None
        try:
            return [float(p.replace(',', '')) for p in parts]
        except ValueError:
            return None

    row = None
    row2 = None
    for i, line in enumerate(lines):
        if '貼り付け' in line:
            for cand in lines[i + 1:i + 6]:
                if row is None:
                    got15 = _nums(cand, 15)
                    if got15:
                        row = got15
                        break
                if row2 is None:
                    got6 = _nums(cand, 6)
                    if got6:
                        row2 = got6
                        break
        if row is not None and row2 is not None:
            break
    code = str(head.get('code') or head.get('ticker') or '').strip()
    if not code:
        m = re.search(r'銘柄[^0-9A-Za-z]{0,8}([0-9][0-9A-Za-z]{3})', text)
        code = m.group(1) if m else ''
    if not code or row is None:
        return {}
    return {code: {'date': _norm_date(head.get('date', '')), 'row15': row,
                   'row6': row2,
                   'rule_version': head.get('rule_version', ''),
                   'source': source, 'kind': 'MD'}}


def load_prev(files):
    """files: [{'name': ファイル名, 'text': 中身}, ...]"""
    global _PREV
    _PREV = {}
    conflicts, bad = [], []
    for f in files or []:
        name, text = f.get('name', ''), f.get('text', '')
        try:
            got = _prev_from_json(text, name) if text.lstrip().startswith('{') \
                else _prev_from_md(text, name)
        except Exception as e:                      # noqa: BLE001
            bad.append('%s（%s）' % (name, e))
            continue
        if not got:
            bad.append('%s（前日の値を読み取れませんでした）' % name)
            continue
        for code, v in got.items():
            old = _PREV.get(code)
            if old is None:
                _PREV[code] = v
            elif old['kind'] == 'JSON' and v['kind'] == 'MD':
                if old['row15'] != v['row15']:
                    conflicts.append(code)
                elif old.get('row6') and v.get('row6') and old['row6'] != v['row6']:
                    conflicts.append(code)
                if not old.get('row6') and v.get('row6'):
                    old['row6'] = v['row6']
            else:
                if old['kind'] == 'MD' and v['kind'] == 'JSON':
                    if old['row15'] != v['row15']:
                        conflicts.append(code)
                    elif old.get('row6') and v.get('row6') and old['row6'] != v['row6']:
                        conflicts.append(code)
                    if not v.get('row6') and old.get('row6'):
                        v['row6'] = old['row6']
                    _PREV[code] = v
    no_close = sorted(c for c, v in _PREV.items() if not v.get('row6'))
    return {"count": len(_PREV), "conflicts": sorted(set(conflicts)),
            "unreadable": bad, "no_close": no_close}


# ============================================================
# v1.8：記録ファイルの読み込み
# ============================================================
def load_kiroku(rows_json, file_name=''):
    """rows_json：記録シートの中身（行の並び。各行はセルの値の並び）をJSONにしたもの。
    画面が SheetJS で xlsx を読み、そのまま渡す。見出しの行（「日付」「コード」がある行）を
    先頭6行から探し、その下を記録の行として受け取る。"""
    import hantei as H
    global _KIROKU, _KIROKU_INFO
    rows = json.loads(rows_json) if isinstance(rows_json, str) else rows_json
    hi = None
    for i, r in enumerate(rows[:6]):
        cells = [str(x).strip() if x is not None else '' for x in r]
        if '日付' in cells and 'コード' in cells:
            hi = i
            break
    if hi is None:
        _KIROKU, _KIROKU_INFO = [], {'error': '見出しの行（日付・コード）が見つかりません。記録ファイルの「記録」シートか確かめてください'}
        return _KIROKU_INFO
    names = [str(x).strip() if x is not None else '' for x in rows[hi]]
    out, bad = [], 0
    for r in rows[hi + 1:]:
        d = {}
        for k, v in zip(names, r):
            if k and v is not None and v != '':
                d[k] = v
        dd, cc = H.to_date(d.get('日付')), H.code_of(d.get('コード'))
        if not dd or not cc:
            if any(v not in (None, '') for v in r):
                bad += 1
            continue
        d['日付'], d['コード'] = dd, cc
        out.append(d)
    _KIROKU = out
    dates = sorted({d['日付'] for d in out})
    missing = [c for c in ('機関高_買い', '当日終値', '合計金額', '集計ルールの版') if c not in names]
    _KIROKU_INFO = {'file_name': file_name, 'rows': len(out), 'codes': len({d['コード'] for d in out}),
                    'first': dates[0].isoformat() if dates else '', 'last': dates[-1].isoformat() if dates else '',
                    'unreadable_rows': bad, 'missing_columns': missing}
    return _KIROKU_INFO


_P15 = ['機関高_金額', '機関高_比率', '機関高_買い', '機関高_売り', '機関中_金額', '機関中_比率', '機関中_買い', '機関中_売り',
        '個人_金額', '個人_比率', '個人_買い', '個人_売り', '合計金額', '買い合計', '売り合計']
_P6 = ['当日終値', '当日高値', '当日安値', '最大出来高価格帯', 'ザラバ機関買い', 'TWAP検出件数']


def _prev_from_kiroku(today):
    """記録ファイルから、銘柄ごとに当日より前の最後の行を前日データにする"""
    import hantei as H
    t = H.to_date(today)
    last = {}
    for d in _KIROKU:
        if t and d['日付'] >= t:
            continue
        o = last.get(d['コード'])
        if o is None or d['日付'] > o['日付']:
            last[d['コード']] = d
    got = {}
    for c, d in last.items():
        try:
            row15 = [float(d[k]) for k in _P15]
        except (KeyError, TypeError, ValueError):
            continue
        try:
            row6 = [float(d[k]) for k in _P6]
        except (KeyError, TypeError, ValueError):
            row6 = None
        got[c] = {'date': d['日付'].isoformat(), 'row15': row15, 'row6': row6,
                  'rule_version': str(d.get('集計ルールの版') or ''), 'source': '記録ファイル', 'kind': '記録'}
    return got


def _alt_threshold_for(code, today):
    """確かめ用の大口の基準：当日の月の初めより前の20営業日（記録の行）の平均売買代金で決める（5行未満なら空欄）"""
    import hantei as H
    import layout as L
    t = H.to_date(today)
    if not t:
        return None, None
    m0 = t.replace(day=1)
    vals = sorted(((d['日付'], d.get('合計金額')) for d in _KIROKU
                   if d['コード'] == code and d['日付'] < m0 and H.is_num(d.get('合計金額'))))[-20:]
    if len(vals) < 5:
        return None, len(vals)
    avg = sum(v for _, v in vals) / len(vals)
    return L.alt_threshold(avg), len(vals)


def sort_csv_names(csv_names):
    """CSVのファイル名を銘柄コード順に並べ替えて返す。
    並べ方は転記用CSV・JSONと同じで、コードの文字列をそのまま昇順に比べる。
    英字を含むコード（141A など）も数値に直さず、文字のまま比べる。
    そのため 1418 → 141A の順になり、数字が英字より先にくる。
    コードを読み取れなかったファイルは、順番を変えずに末尾へ回す。"""
    withcode, nocode = [], []
    for i, n in enumerate(csv_names):
        code, _ = _code_from_name(n)
        (withcode if code else nocode).append((code, i, n))
    withcode.sort(key=lambda t: (t[0], t[2]))
    return [t[2] for t in withcode] + [t[2] for t in nocode]


# ============================================================
# 事前検証
# ============================================================
def check(csv_names):
    global _TODAY
    seen, dup, unknown, dates, unmatched = {}, [], [], {}, []
    for n in csv_names:
        code, d = _code_from_name(n)
        if not code:
            unmatched.append(n)
            continue
        if code in seen:
            dup.append(code)
        seen[code] = n
        if d:
            dates.setdefault(d, []).append(code)
        if code not in _MASTER:
            unknown.append(code)
    _TODAY = max(dates.keys()) if dates else ''
    # v1.8：記録ファイルがあれば、前日データは記録ファイルから作る（JSON/MDは記録にない銘柄だけの予備）
    prev_from = 'JSON/MD'
    if _KIROKU and _TODAY:
        kp = _prev_from_kiroku(_TODAY)
        for c, v in kp.items():
            _PREV[c] = v
        prev_from = '記録ファイル'
    kiroku_today = sorted({d['コード'] for d in _KIROKU if _TODAY and d['日付'].isoformat() == _TODAY})
    # マスタに登録があるのに、当日の歩み値CSVが渡されていない銘柄
    csv_missing = [{"code": c, "name": _MASTER[c].get('name', '')}
                   for c in sorted(_MASTER) if c not in seen]
    no_prev = [c for c in seen if c not in _PREV]
    mismatch = []
    for c in seen:
        p = _PREV.get(c)
        if p and _compat_of(p.get('rule_version')) != _compat_of(_ENGINE_VERSION):
            mismatch.append(c)
    return {
        "files": len(csv_names),
        "codes": len(seen),
        "duplicated": sorted(set(dup)),
        "not_in_master": sorted(set(unknown)),
        "csv_missing": csv_missing,
        "name_unreadable": unmatched,
        "dates": {k: len(v) for k, v in sorted(dates.items())},
        "today": _TODAY,
        "prev_found": len(seen) - len(no_prev),
        "prev_missing": sorted(no_prev),
        "prev_no_close": sorted(c for c in seen
                                if _PREV.get(c) and not _PREV[c].get('row6')),
        "rule_mismatch": sorted(mismatch),
        "master_count": len(_MASTER),
        "prev_from": prev_from,
        "kiroku": _KIROKU_INFO,
        "kiroku_has_today": kiroku_today,
    }


# ============================================================
# 原本の実行（1銘柄）
# ============================================================
def _run_engine(csv_name, csv_text, info, prev):
    """原本をそのまま実行し、標準出力を受け取る。
    原本は途中で処理を終了させる作りのため、それを受け止めてエラーとして返す。"""
    import os
    tmp = '/tmp/tick%d' % os.getpid()
    os.makedirs(tmp, exist_ok=True)
    csv_path = tmp + '/' + re.sub(r'[^0-9A-Za-z._-]', '_', csv_name)
    with open(csv_path, 'w', encoding='utf-8') as f:
        f.write(csv_text)

    meta_path = tmp + '/meta.txt'
    meta_lines = [
        '日付: %s' % info.get('date', ''),
        '銘柄コード: %s' % info.get('code', ''),
        '銘柄名称: %s' % info.get('name', ''),
        '年初来高値: %s' % ('' if info.get('year_high') is None else info['year_high']),
        '年初来高値の日付: %s' % info.get('year_high_date', ''),
        '信用売れ残: %s' % ('' if info.get('margin_sell') is None else info['margin_sell']),
        '信用買い残: %s' % ('' if info.get('margin_buy') is None else info['margin_buy']),
        '信用倍率: %s' % ('' if info.get('margin_ratio') is None else info['margin_ratio']),
    ]
    with open(meta_path, 'w', encoding='utf-8') as f:
        f.write('\n'.join(meta_lines))

    argv = ['tick_value_summary.py', csv_path, '--meta=' + meta_path,
            '--csv_name=' + csv_name, '--markers']
    if info.get('alt_threshold'):
        argv.append('--alt_threshold=%d' % info['alt_threshold'])
    if prev:
        _row = list(prev['row15']) + list(prev.get('row6') or [])
        argv.append('--prev_row=' + '\t'.join(
            ('%d' % v) if float(v) == int(v) else ('%.1f' % v) for v in _row))
        if prev.get('date'):
            argv.append('--prev_date=' + prev['date'])
            argv.append('--prev_code=' + info.get('code', ''))
        argv.append('--prev_name=' + str(prev.get('source', '')))

    old_argv, old_stdout = sys.argv, sys.stdout
    buf = io.StringIO()
    sys.argv, sys.stdout = argv, buf
    ok = True
    try:
        ns = {'__name__': '__main__', '__file__': 'tick_value_summary.py'}
        exec(compile(_ENGINE_SRC, 'tick_value_summary.py', 'exec'), ns)   # noqa: S102
    except SystemExit:
        ok = False
    except Exception as e:                                               # noqa: BLE001
        sys.argv, sys.stdout = old_argv, old_stdout
        return False, '', '', '集計の途中で止まりました（%s: %s）' % (type(e).__name__, e)
    finally:
        sys.argv, sys.stdout = old_argv, old_stdout

    out = buf.getvalue()
    # 正常に終わったときだけ、3つの目印が順に出てくる。
    # 改行の違いに左右されないよう、正規表現ではなく位置を探して切り分ける。
    i1 = out.find('<<<FILENAME>>>')
    i2 = out.find('<<<READBACK>>>')
    i3 = out.find('<<<BODY>>>')
    if ok and 0 <= i1 < i2 < i3:
        fname = out[i1 + len('<<<FILENAME>>>'):i2].strip()
        readback = out[i2 + len('<<<READBACK>>>'):i3].strip('\r\n')
        body = out[i3 + len('<<<BODY>>>'):].lstrip('\r\n')
        return True, body, readback, fname
    msg = re.sub(r'<<<[^>]*>>>', ' ', out).strip().splitlines()
    return False, '', '', (' '.join(msg)[:300] if msg else '集計を中止しました')


# ============================================================
# 出力テキストの読み取り（JSON化のため）
# ============================================================
def _pick(pat, text, cast=_num, default=None, group=1):
    m = re.search(pat, text)
    return cast(m.group(group)) if m else default


def _parse_body(text):
    d = {}
    d['basic'] = {
        'total_rows': _pick(r'総約定件数:\s*([\d,]+)', text),
        'opening_price': _pick(r'始値:\s*([\d,.]+)円', text),
        'closing_price': _pick(r'終値:\s*([\d,.]+)円', text),
        'has_closing_auction': '引け約定あり' in text,
        'vwap': _pick(r'日中VWAP:\s*([\d.]+)円', text),
        'volume': _pick(r'出来高合計:\s*([\d,]+)株', text),
        'amount': _pick(r'売買代金合計:\s*([\d,]+)円', text),
        'day_high': _pick(r'当日高値:\s*([\d,.]+)円', text),
        'day_low': _pick(r'当日安値:\s*([\d,.]+)円', text),
    }
    d['session'] = {
        'am_volume': _pick(r'前場出来高:\s*([\d,]+)株', text),
        'am_vwap': _pick(r'前場VWAP:\s*([\d.]+)円', text),
        'pm_volume': _pick(r'後場出来高:\s*([\d,]+)株', text),
        'pm_volume_ratio': _pick(r'後場出来高比率:\s*([\d.]+)%', text),
        'pm_vwap_zaraba': _pick(r'後場VWAP（ザラバのみ）:\s*([\d.]+)円', text),
        'pm_vwap_over_am': bool(re.search(r'後場VWAP > 前場VWAP:\s*はい', text)),
    }
    m = re.search(r'【引け約定[^】]*】\n株数:\s*([\d,]+)株\n金額:\s*([\d,]+)円\n方向:\s*(\S+)', text)
    d['closing_auction'] = {
        'volume': _num(m.group(1)) if m else None,
        'amount': _num(m.group(2)) if m else None,
        'direction': m.group(3) if m else None,
    }
    m = re.search(r'【最大出来高価格帯】\n価格:\s*([\d,.]+)円（([\d,]+)株）', text)
    d['max_volume_band'] = {
        'price': _num(m.group(1)) if m else None,
        'shares': _num(m.group(2)) if m else None,
    }
    # v1.7：原本 v1.16 のザラバの価格帯（大引けを除く）。古い原本では空欄になる
    d['zaraba_band'] = {
        'price': _pick(r'ザラバ最大出来高価格帯:\s*([\d,.]+)円', text),
        'va_low': _pick(r'7割範囲:\s*([\d,.]+)円〜', text),
        'va_high': _pick(r'7割範囲:\s*[\d,.]+円〜([\d,.]+)円', text),
        'closing_share_pct': _pick(r'大引け出来高の割合:\s*([\d.]+)%', text),
    }

    def _items(head, pat):
        out = []
        block = re.search(head + r'\n(.*?)\n\n', text, re.S)
        if not block:
            return out
        for line in block.group(1).splitlines():
            m2 = re.match(pat, line)
            if m2:
                out.append({'no': int(m2.group(1)),
                            'hit': m2.group(2) == '該当',
                            'detail': (m2.group(3) or '').strip(),
                            'points': _num(m2.group(4), 0)})
        return out

    d['buy_score'] = {
        'items': _items(r'【買いスコア項目別】',
                        r'項目(\d)（.*?）:\s*(該当|非該当)（(.*?)）→\s*([+\-\d]+)点'),
        'base': _pick(r'【買いスコア合計】基本(\d+)', text),
        'extra': _pick(r'【買いスコア合計】基本\d+ \+ 追加(\d+)', text),
        'counter_total': _pick(r'- 反証(\d+)', text),
        'total': _pick(r'=\s*(-?\d+)/([78])点', text),
        'max': _pick(r'=\s*-?\d+/([78])点', text),
        'judgment': _pick(r'【買い判定】(.+)', text, cast=lambda s: s.strip(), default=''),
    }
    d['counters'] = _items(r'【反証条件】',
                           r'反証(\d)（.*?）:\s*(該当|非該当)（(.*?)）→\s*([+\-\d]+)点')
    d['sell_score'] = {
        'items': _items(r'【売りスコア項目別】',
                        r'項目(\d)（.*?）:\s*(該当|非該当)(?:（(.*?)）)?\s*→\s*([+\-\d]+)点'),
        'total': _pick(r'【売りスコア合計】(\d+)/5点', text),
        'max': 5,
        'judgment': _pick(r'【売り判定】(.+)', text, cast=lambda s: s.strip(), default=''),
    }
    hb = {'exists': '【重点時間帯】\nなし' not in text, 'bands': [], 'detail': []}
    b = re.search(r'【重点時間帯】\n(.*?)\n\n', text, re.S)
    if b:
        lines = b.group(1).splitlines()
        m2 = re.match(r'あり（(.*?)）', lines[0]) if lines else None
        if m2:
            hb['bands'] = [t.strip() for t in m2.group(1).split(',')]
        for line in lines[1:]:
            m3 = re.match(r'\s*(\d{2}:\d{2}):\s*([\d,]+)円（([\d.]+)%）', line)
            if m3:
                hb['detail'].append({'time': m3.group(1), 'amount': _num(m3.group(2)),
                                     'pct': _num(m3.group(3)),
                                     'heavy': '★' in line})
    d['heavy_bands'] = hb

    inv = {}
    for key, label in [('inst_high', '機関確度・高'), ('inst_mid', '機関確度・中'),
                       ('retail', '個人')]:
        m = re.search(label + r'[^:]*:\s*件数([\d,]+)件 ／ 株数([\d,]+)株 ／ 金額([\d,]+)円'
                              r' ／ 比率([\d.]+)% ／ 買い主導（全体比）([\d.]+)%'
                              r'・売り主導（全体比）([\d.]+)%', text)
        inv[key] = {'count': _num(m.group(1)), 'volume': _num(m.group(2)),
                    'amount': _num(m.group(3)), 'ratio': _num(m.group(4)),
                    'buy_pct': _num(m.group(5)), 'sell_pct': _num(m.group(6))} if m else None
    inv['inst_total'] = {
        'buy_pct': _pick(r'機関500万円以上合算: 買い主導（全体比）([\d.]+)%', text),
        'sell_pct': _pick(r'機関500万円以上合算: 買い主導（全体比）[\d.]+%・売り主導（全体比）([\d.]+)%', text),
    }
    inv['inst_buy_pct_zaraba'] = _pick(
        r'機関500万円以上・買い主導（ザラバのみ・引け約定を除く／全体比）:\s*([\d.]+)%', text)
    d['investors'] = inv

    def _row(head, n):
        m2 = re.search(head + r'.*?\n((?:（.*?\n)?)([-\d.\t ,]+)\n', text, re.S)
        if not m2:
            return None
        parts = m2.group(2).replace('\t', ' ').split()
        if len(parts) != n:
            return None
        return [_num(p) for p in parts]

    d['paste1'] = _row(r'【１．貼り付け用（タブ区切り）】', 15)
    d['paste2'] = _row(r'【２．貼り付け用（タブ区切り）】', 6)
    d['compare_values'] = {
        'inst_buy': _pick(r'機関500万円以上・買い主導（全体比）:\s*([\d.]+)%', text),
        'inst_buy_zaraba': _pick(r'機関500万円以上・買い主導（ザラバのみ・引け除く／全体比）:\s*([\d.]+)%', text),
        'inst_sell': _pick(r'機関500万円以上・売り主導（全体比）:\s*([\d.]+)%', text),
        'ind_buy': _pick(r'個人・買い主導（全体比）:\s*([\d.]+)%', text),
        'ind_sell': _pick(r'個人・売り主導（全体比）:\s*([\d.]+)%', text),
    }
    blocks = []
    b = re.search(r'【30分ブロック別VWAP・出来高（参考）】\n(.*?)\n\n', text, re.S)
    if b:
        for line in b.group(1).splitlines():
            m2 = re.match(r'\s*(\d{2}:\d{2})\s+出来高=([\d,]+)\s+VWAP=([\d.]+)', line)
            if m2:
                blocks.append({'time': m2.group(1), 'volume': _num(m2.group(2)),
                               'vwap': _num(m2.group(3))})
    d['blocks_30min'] = blocks
    d['price_zone'] = {
        'year_high': _pick(r'年初来高値:\s*([\d,]+)円', text),
        'zone_90': _pick(r'年初来高値の90%:\s*([\d,]+)円', text),
        'zone_85': _pick(r'年初来高値の85%:\s*([\d,]+)円', text),
    }
    d['net_values'] = {
        'inst_net': _pick(r'機関ネット率:\s*([+\-\d.]+)pt', text),
        'ind_net': _pick(r'個人ネット率:\s*([+\-\d.]+)pt', text),
        'close_position': _pick(r'終値位置:\s*([\d.]+)', text),
        'twap_count': _pick(r'TWAP検出件数:\s*(\d+)件', text),
    }
    d['judgments'] = {
        'dip_buy': _pick(r'押し目買い判定：(.+)', text, cast=lambda s: s.strip(), default=''),
        'dip_new': _pick(r'新押し目判定：(.+)', text, cast=lambda s: s.strip(), default=''),
        'caution': _pick(r'要注意判定：(.+)', text, cast=lambda s: s.strip(), default=''),
        'absorb_reverse': _pick(r'逆行吸収判定（補助）：(.+)', text,
                                cast=lambda s: s.strip(), default=''),
        'absorb_inst': _pick(r'機関吸収型押し目判定（補助）：(.+)', text,
                             cast=lambda s: s.strip(), default=''),
        'day_total': _pick(r'総合：(.+)', text, cast=lambda s: s.strip(), default=''),
        'reverse_signal': _pick(r'注意逆シグナル判定：(.+)', text,
                                cast=lambda s: s.strip(), default=''),
    }
    return d


# ============================================================
# 1銘柄の集計
# ============================================================
def run_one(csv_name, csv_text):
    code, date_from_name = _code_from_name(csv_name)
    if not code:
        return {"code": "", "name": "", "status": "エラー",
                "error": "ファイル名から銘柄コードを読み取れませんでした（%s）" % csv_name}
    info = dict(_MASTER.get(code) or {})
    if not info:
        r = {"code": code, "name": "", "status": "エラー",
             "error": "銘柄マスタに登録がありません"}
        _RESULTS[code] = r
        return r
    info['date'] = date_from_name or _TODAY
    if _KIROKU:
        info['alt_threshold'], _ = _alt_threshold_for(code, info['date'])

    prev = _PREV.get(code)
    prev_used, prev_note = prev, None
    if prev and _compat_of(prev.get('rule_version')) != _compat_of(_ENGINE_VERSION):
        prev_used = None
        prev_note = '前日データの集計ルールの版が違うため、前日比の判定は行いませんでした' \
                    '（前日 %s ／ 当日 %s）' % (prev.get('rule_version') or '不明', _ENGINE_VERSION)
    elif not prev:
        prev_note = '前日データがないため、前日比の判定は行いませんでした'

    ok, body, readback, fname = _run_engine(csv_name, csv_text, info, prev_used)
    if not ok:
        r = {"code": code, "name": info.get('name', ''), "status": "エラー", "error": fname}
        _RESULTS[code] = r
        return r

    parsed = _parse_body(body)
    # v1.8：原本 v1.17 の「３．貼り付け用」（34項目）。古い原本では空
    parsed['paste3'] = None
    j = body.find('【３．貼り付け用（タブ区切り）】')
    if j >= 0:
        ls = body[j:].split('\n')
        if len(ls) > 2 and len(ls[2].split('\t')) == 34:
            parsed['paste3'] = ls[2].split('\t')
    parsed['alt_threshold'] = info.get('alt_threshold')
    parsed.update({
        'code': code, 'name': info.get('name', ''), 'status': '完了', 'error': None,
        'master': {k: info.get(k) for k in
                   ('year_high', 'year_high_date', 'margin_sell', 'margin_buy', 'margin_ratio')},
        'source': {'csv_file': csv_name, 'date': info['date']},
        'rule_version': _ENGINE_VERSION,
        'prev_source': {
            'available': bool(prev_used),
            'from': (prev_used or {}).get('source'),
            'date': (prev_used or {}).get('date'),
            'kind': (prev_used or {}).get('kind'),
            'rule_version': (prev or {}).get('rule_version'),
            'note': prev_note,
        },
        'md_name': fname or ('summary-%s-%s.md' % (code, info['date'].replace('-', ''))),
        'md_body': body,
        'readback': readback,
    })
    _RESULTS[code] = parsed
    return {"code": code, "name": parsed['name'], "status": "完了", "error": None,
            "dip_buy": parsed['judgments']['dip_buy'],
            "dip_new": parsed['judgments']['dip_new'],
            "caution": parsed['judgments']['caution'],
            "inst_net": parsed['net_values']['inst_net'],
            "ind_net": parsed['net_values']['ind_net'],
            "buy_score": parsed['buy_score']['total'],
            "sell_score": parsed['sell_score']['total']}


def reset_results():
    _RESULTS.clear()


# ============================================================
# 書き出し
# ============================================================
_G1 = ['機関高_金額', '機関高_比率', '機関高_買い', '機関高_売り',
       '機関中_金額', '機関中_比率', '機関中_買い', '機関中_売り',
       '個人_金額', '個人_比率', '個人_買い', '個人_売り',
       '合計_金額', '合計_買い', '合計_売り']
_G2 = ['当日終値', '当日高値', '当日安値', '最大出来高価格帯',
       'ザラバ機関買い比率', 'TWAP検出件数']
_G3 = ['基本', '追加', '反証（減点）']
# v1.6：原本がすでに計算している始値と出来高合計（株数）を、CSVの末尾に足す。
# 集計ブック Ver4.16 の記録シート AD列（当日始値）・AE列（当日出来高）にそろえてある。
_G4 = ['当日始値', '当日出来高']
# v1.7：原本 v1.16 のザラバの価格帯を、さらに末尾に足す（35列）。
# 集計ブック Ver4.17 の記録シート AF〜AI列にそろえてある。
_G5 = ['ザラバ最大出来高価格帯', '7割範囲_下端', '7割範囲_上端', '大引け出来高割合']


def _csv_text(codes):
    import csv as _csv
    buf = io.StringIO()
    w = _csv.writer(buf, lineterminator='\n')
    w.writerow(['', '', ''] + ['①機関・個人の売買'] + [''] * (len(_G1) - 1)
               + [''] + ['②価格と執行'] + [''] * (len(_G2) - 1) + ['']
               + ['③買いスコアの内訳'] + [''] * (len(_G3) - 1)
               + ['④始値と出来高'] + [''] * (len(_G4) - 1)
               + ['⑤ザラバ価格帯'] + [''] * (len(_G5) - 1))
    w.writerow(['日付', '銘柄コード', '銘柄名'] + ['①_' + c for c in _G1]
               + [''] + ['②_' + c for c in _G2] + ['状態']
               + ['③_' + c for c in _G3]
               + ['④_' + c for c in _G4]
               + ['⑤_' + c for c in _G5])
    for code in codes:
        r = _RESULTS.get(code)
        if not r:
            continue
        head = [_TODAY, code, r.get('name', '')]
        if r.get('status') != '完了':
            w.writerow(head + [''] * 15 + [''] + [''] * 6
                       + ['エラー: ' + str(r.get('error', ''))] + [''] * len(_G3)
                       + [''] * len(_G4) + [''] * len(_G5))
            continue
        p1 = r.get('paste1') or [''] * 15
        p2 = r.get('paste2') or [''] * 6
        bs = r.get('buy_score') or {}
        p3 = [bs.get(k) if bs.get(k) is not None else ''
              for k in ('base', 'extra', 'counter_total')]
        bb = r.get('basic') or {}
        p4 = [bb.get(k) if bb.get(k) is not None else ''
              for k in ('opening_price', 'volume')]
        zb = r.get('zaraba_band') or {}
        p5 = [zb.get(k) if zb.get(k) is not None else ''
              for k in ('price', 'va_low', 'va_high', 'closing_share_pct')]
        w.writerow(head + list(p1) + [''] + list(p2) + ['完了'] + p3 + p4 + p5)
    return buf.getvalue()


# ============================================================
# v1.8：記録用CSV（記録ファイルの列の並び）と判定ファイル
# ============================================================
_P3 = []
for _lb in ('大口分割', '大口単発', '中口', '小口'):
    _P3 += ['%s_金額' % _lb, '%s_比率' % _lb, '%s_買い' % _lb, '%s_売り' % _lb]
_P3 += ['大口ネット率', '確かめ用_大口ネット率']
for _lb in ('寄り付き', '後場寄り', '大引け'):
    _P3 += ['%s_金額' % _lb, '%s_比率' % _lb, '%s_値段' % _lb]
_P3 += ['大引け_直前との比較', 'VWAP', '終値とVWAPの差', '日中の値動き', '引け前30分の大口ネット', '約定の件数', '約定のあった1分間の割合']


def _v(x):
    if x is None:
        return ''
    if isinstance(x, (int, float)):
        return x
    t = str(x).strip()
    n = _num(t)
    return t if n is None else (int(n) if float(n).is_integer() and '.' not in t else n)


def kiroku_row(code, r, today):
    """1銘柄の集計結果を、記録ファイルの列名→値にする"""
    import hantei as H
    d = {'日付': H.to_date(today), 'コード': code, '銘柄名': r.get('name', '')}
    if r.get('status') != '完了':
        d['状態'] = 'エラー'
        d['備考'] = re.sub(r'\s+', ' ', str(r.get('error', '')))
        d['集計ルールの版'] = _ENGINE_VERSION
        return d
    p1 = r.get('paste1') or [None] * 15
    p2 = r.get('paste2') or [None] * 6
    for k, v in zip(_P15, p1):
        d[k] = _v(v)
    for k, v in zip(_P6, p2):
        d[k] = _v(v)
    p3 = r.get('paste3')
    if p3:
        for k, v in zip(_P3, p3):
            d[k] = _v(v) if k != '大引け_直前との比較' else v
    bb = r.get('basic') or {}
    d['当日始値'] = _v(bb.get('opening_price'))
    d['当日出来高'] = _v(bb.get('volume'))
    zb = r.get('zaraba_band') or {}
    d['ザラバ最大出来高価格帯'] = _v(zb.get('price'))
    d['7割範囲_下端'] = _v(zb.get('va_low'))
    d['7割範囲_上端'] = _v(zb.get('va_high'))
    d['大引け出来高割合'] = _v(zb.get('closing_share_pct'))
    bs = r.get('buy_score') or {}
    d['買いスコア_基本'] = _v(bs.get('base'))
    d['買いスコア_追加'] = _v(bs.get('extra'))
    d['買いスコア_反証'] = _v(bs.get('counter_total'))
    d['状態'] = '完了'
    d['集計ルールの版'] = _ENGINE_VERSION
    return d


def _kiroku_csv(rows):
    import csv as _csv
    import layout as L
    buf = io.StringIO()
    w = _csv.writer(buf, lineterminator='\n')
    w.writerow(L.REC_COLS)
    for d in rows:
        vals = []
        for c in L.REC_COLS:
            v = d.get(c, '')
            if c == '日付' and v:
                v = v.strftime('%Y/%m/%d')
            vals.append(v)
        w.writerow(vals)
    return buf.getvalue()


def build_outputs(codes):
    """記録用CSVと判定ファイル（記録ファイルの全期間＋当日）を作る"""
    import layout as L
    today_rows = [kiroku_row(c, _RESULTS[c], _TODAY) for c in codes if c in _RESULTS]
    csv_text = _kiroku_csv(today_rows)
    # 貼り付け用（見出しなし・タブ区切り）。Googleスプレッドシートにそのまま貼れる
    tsv = '\n'.join('\t'.join(str(x) for x in row) for row in __import__('csv').reader(io.StringIO(csv_text)))
    tsv = tsv.split('\n', 1)[1] if '\n' in tsv else ''
    res = {'kiroku_csv': csv_text, 'kiroku_tsv': tsv, 'kiroku_rows': len(today_rows)}
    if not _KIROKU:
        res['hantei_note'] = '記録ファイルを読み込んでいないため、判定ファイルは作りませんでした'
        return res
    # 記録ファイルにすでに当日の行があれば、今回の集計で置き換える（重なりは日付とコードで除く）
    import hantei as H
    t = H.to_date(_TODAY)
    base = [d for d in _KIROKU if d['日付'] != t]
    all_rows = base + [d for d in today_rows if d.get('状態') == '完了']
    first = min(d['日付'] for d in all_rows)
    data, summ, out = L.build_hantei_xlsx(all_rows, first_date=first)
    # 判定ファイルの名前：記録ファイルの名前の「記録」を「判定」に置き換える（例：記録_歩み値_2027.xlsx → 判定_歩み値_2027.xlsx）
    fn = re.sub(r'\s*\(\d+\)(?=\.xlsx$)', '', str(_KIROKU_INFO.get('file_name') or ''))
    if fn.startswith('記録') and fn.endswith('.xlsx'):
        hname = '判定' + fn[2:]
    else:
        hname = '判定_歩み値_%d.xlsx' % max(t.year if t else 2027, 2027)
    res.update({'hantei_name': hname,
                'hantei_b64': __import__('base64').b64encode(data).decode('ascii'),
                'hantei_summary': summ})
    return res


def finalize():
    codes = sorted(_RESULTS.keys())
    done = [c for c in codes if _RESULTS[c].get('status') == '完了']
    err = [c for c in codes if _RESULTS[c].get('status') != '完了']
    jst = timezone(timedelta(hours=9))

    stocks = []
    for c in codes:
        r = dict(_RESULTS[c])
        r.pop('md_body', None)
        r.pop('readback', None)
        stocks.append(r)

    payload = {
        'schema_version': SCHEMA_VERSION,
        'runner_version': RUNNER_VERSION,
        'rule_version': _ENGINE_VERSION,
        'rule_compat_key': _compat_of(_ENGINE_VERSION),
        'date': _TODAY,
        'generated_at': datetime.now(jst).isoformat(timespec='seconds'),
        'master_version': _MASTER_VERSION,
        'stock_count': len(codes),
        'codes': codes,
        'stocks': stocks,
        'summary': {
            'target': len(codes),
            'done': len(done),
            'error': len(err),
            'error_codes': err,
            'dip_buy_candidates': [c for c in done
                                   if '構図あり' in (_RESULTS[c]['judgments']['dip_buy'] or '')],
            'dip_new_candidates': [c for c in done
                                   if '構図あり' in (_RESULTS[c]['judgments']['dip_new'] or '')],
            'caution': [c for c in done
                        if '要注意' == (_RESULTS[c]['judgments']['caution'] or '')[:3]],
            'absorb_reverse': [c for c in done
                               if (_RESULTS[c]['judgments']['absorb_reverse'] or '').startswith('○')],
            'absorb_inst': [c for c in done
                            if (_RESULTS[c]['judgments']['absorb_inst'] or '').startswith('○')],
            'prev_no_close': [c for c in done
                              if '終値がないため判定不能' in (_RESULTS[c]['judgments']['dip_new'] or '')],
            'reverse_signal': [c for c in done
                               if '該当なし' not in (_RESULTS[c]['judgments']['reverse_signal'] or '')],
            'prev_missing': [c for c in done if not _RESULTS[c]['prev_source']['available']],
        },
    }
    day = _TODAY.replace('-', '')
    mem = io.BytesIO()
    with zipfile.ZipFile(mem, 'w', zipfile.ZIP_DEFLATED) as z:
        for c in done:
            z.writestr(_RESULTS[c]['md_name'], _RESULTS[c]['md_body'])
    outs = build_outputs(codes)
    return {
        'kiroku_csv_name': '記録用-%s.csv' % day,
        'kiroku_csv': outs['kiroku_csv'],
        'kiroku_tsv': outs['kiroku_tsv'],
        'kiroku_rows': outs['kiroku_rows'],
        'hantei_name': outs.get('hantei_name'),
        'hantei_b64': outs.get('hantei_b64'),
        'hantei_summary': outs.get('hantei_summary'),
        'hantei_note': outs.get('hantei_note'),
        'csv_name': 'paste-%s.csv' % day,
        'csv': _csv_text(codes),
        'json_name': 'summary-%s.json' % day,
        'json': json.dumps(payload, ensure_ascii=False, indent=1),
        'zip_name': 'md-%s.zip' % day,
        'zip_b64': __import__('base64').b64encode(mem.getvalue()).decode('ascii'),
        'summary': payload['summary'],
    }
