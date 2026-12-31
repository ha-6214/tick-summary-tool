"""判定の計算（判定ルール v2.0）
旧ブック（歩み値集計表 Ver4.17）の判定シートの式を、そのままPythonに置き換えたもの。
記録を「コード→日付」の順に並べ、上下の行（同じ銘柄の前の日・後の日）を見て判定する。
式で行番号を ±k して見ていた所は、並べた順番で ±k 行を見る（同じ作り）。

入力の1行は、記録の列名をキーにした辞書（互換の列の名前）。
  機関高_買い F / 機関高_売り G / 機関中_買い J / 機関中_売り K / 個人_買い N / 個人_売り O
  合計金額 P / 買い合計 Q / 売り合計 R / 当日終値 T / 当日高値 U / 当日安値 V
  最大出来高価格帯 W / ザラバ機関買い X / TWAP検出件数 Y / 当日始値 AD / 7割範囲_下端 AG / 7割範囲_上端 AH
  翌日始値（手入力）AJ / 5営業日終値（手入力）AK  … 新しい記録ファイルにはない（旧ブックの確認用）
"""
import datetime as _dt
from decimal import Decimal, ROUND_HALF_UP

RULE_VERSION = 'v2.0'
HIT_LINE = 0.0          # 的中の基準（旧ブックの 検証!B2）
COLS_OLD = {  # 旧ブックの記録シートの列記号 → 列名
    'A': '日付', 'B': 'コード', 'C': '銘柄名', 'F': '機関高_買い', 'G': '機関高_売り', 'J': '機関中_買い', 'K': '機関中_売り',
    'N': '個人_買い', 'O': '個人_売り', 'P': '合計金額', 'Q': '買い合計', 'R': '売り合計', 'T': '当日終値', 'U': '当日高値',
    'V': '当日安値', 'W': '最大出来高価格帯', 'X': 'ザラバ機関買い', 'Y': 'TWAP検出件数', 'AD': '当日始値',
    'AG': '7割範囲_下端', 'AH': '7割範囲_上端', 'AJ': '翌日始値', 'AK': '5営業日終値'}


def is_num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool) and v == v


def N(v):
    """Excel の N()。数値でなければ0"""
    return v if is_num(v) else 0


def V(v):
    """比較や計算に使う値。空欄は0として扱う（Excel と同じ）"""
    return v if is_num(v) else 0


def xround(x, d):
    """Excel の ROUND（0.5は0から遠い方へ。15けたで丸めてから判断する）"""
    q = Decimal(1).scaleb(-d)
    return float(Decimal(format(x, '.15g')).quantize(q, rounding=ROUND_HALF_UP))


def R(x):
    """計算結果を15けたにそろえる（表計算ソフトと同じく、2進数の端数で境界の判定がずれないようにする）"""
    return float(format(x, '.15g'))


def div(a, b, err):
    try:
        return a / b
    except ZeroDivisionError:
        return err


def code_of(v):
    if v is None:
        return ''
    if isinstance(v, float):
        return str(int(v)) if v == int(v) else str(v)
    return str(v).strip()


def to_date(v):
    if isinstance(v, _dt.datetime):
        return v.date()
    if isinstance(v, _dt.date):
        return v
    if is_num(v):
        return _dt.date(1899, 12, 30) + _dt.timedelta(days=int(v))
    s = str(v).strip().replace('/', '-')
    try:
        y, m, d = s[:10].split('-')
        return _dt.date(int(y), int(m), int(d))
    except Exception:
        return None


def networkdays(a, b, hol):
    if a is None or b is None:
        return None
    sgn = 1
    if b < a:
        a, b, sgn = b, a, -1
    n, d = 0, a
    while d <= b:
        if d.weekday() < 5 and d not in hol:
            n += 1
        d += _dt.timedelta(days=1)
    return n * sgn


def judge(rows, holidays, hit_line=HIT_LINE):
    """rows：コード→日付の順に並べた記録の行（辞書）。戻り値：同じ順の判定の行（辞書）"""
    hol = set(holidays)
    n = len(rows)
    code = [code_of(r.get('コード')) for r in rows]
    date = [to_date(r.get('日付')) for r in rows]
    g = lambda i, k: rows[i].get(k) if 0 <= i < n else None
    c = lambda i: code[i] if 0 <= i < n else ''
    out = []
    for i, r in enumerate(rows):
        F, G, J, K = V(r.get('機関高_買い')), V(r.get('機関高_売り')), V(r.get('機関中_買い')), V(r.get('機関中_売り'))
        Nn, O = V(r.get('個人_買い')), V(r.get('個人_売り'))
        T, U, Vv, Y, X, W = V(r.get('当日終値')), V(r.get('当日高値')), V(r.get('当日安値')), V(r.get('TWAP検出件数')), V(r.get('ザラバ機関買い')), V(r.get('最大出来高価格帯'))
        same1 = c(i) == c(i - 1)
        p = (lambda k: V(g(i - 1, k)))
        pos = R(div(T - Vv, U - Vv, 1))          # 終値位置（高値＝安値なら1）
        o = {'日付': r.get('日付'), 'コード': code[i], '銘柄名': r.get('銘柄名', '')}
        # D 当日判定
        o['当日判定'] = '−' if not same1 else ('○' if (F >= 5 and R(O - Nn) >= 8 and G <= p('機関高_売り')) else '−')
        # E 押し目判定（合算）
        o['押し目判定'] = '−' if not same1 else ('○' if (R(xround(F + J, 1) - xround(p('機関高_買い') + p('機関中_買い'), 1)) >= 5 and O > p('個人_売り')) else '−')
        # F 見送り判定
        o['見送り判定'] = '見送り' if (xround(F + J, 1) <= 2 and Nn > 30) else '−'
        # AB 翌日始値（自動）
        ab = ''
        if c(i + 1) == c(i) and N(g(i + 1, '当日始値')) > 0 and networkdays(date[i], date[i + 1], hol) == 2:
            ab = g(i + 1, '当日始値')
        # 間の値動きが分割・併合らしいか（AC・AD 共通）
        def jump():
            for k in (1, 2, 3, 4):
                q = div(V(g(i + k + 1, '当日終値')), V(g(i + k, '当日終値')), 0)
                if q < 0.6 or q > 1.7:
                    return True
            return False
        same5 = c(i + 5) == c(i)
        ac = ''
        if same5 and N(g(i + 5, '当日終値')) > 0 and networkdays(date[i], date[i + 5], hol) == 6 and not jump():
            ac = g(i + 5, '当日終値')
        o['翌日始値'] = ab
        o['5営業日終値'] = ac
        # G 崩落率（手入力があれば優先。新しい記録ファイルには手入力の列はない）
        mo = r.get('翌日始値') if r.get('翌日始値') not in (None, '') else ab
        mc = r.get('5営業日終値') if r.get('5営業日終値') not in (None, '') else ac
        gg = ''
        if not (N(mo) == 0 or N(mc) == 0):
            gg = (mc - mo) / mo
        o['崩落率'] = gg
        # H 的中
        o['的中'] = '' if o['押し目判定'] != '○' else ('待ち' if gg == '' else ('○' if gg >= hit_line else '×'))
        # I 機関売り撤収
        o['機関売り撤収'] = '−' if not same1 else ('○' if (R(p('機関高_売り') - G) >= 10 and F >= p('機関高_買い')) else '−')
        # J 連続吸収
        if not same1 or c(i - 1) != c(i - 2):
            o['連続吸収'] = '−'
        else:
            o['連続吸収'] = '○' if (F >= p('機関高_買い') and p('機関高_買い') >= V(g(i - 2, '機関高_買い')) and F > O) else '−'
        # K 符号転換
        o['符号転換'] = '−' if not same1 else ('○' if (R(p('買い合計') - p('売り合計')) < 0 and R(V(r.get('買い合計')) - V(r.get('売り合計'))) >= 0) else '−')
        # L ザラバ機関買い比率
        o['ザラバ機関買い比率'] = '−' if not same1 else ('○' if (X >= 25 and R(F - X) <= 15) else '−')
        # M TWAP検出連続性
        o['TWAP検出連続性'] = '−' if not same1 else ('○' if (Y >= 3 and p('TWAP検出件数') >= 3) else '−')
        # N 1日最大出来高の位置
        o['1日最大出来高の位置'] = '○' if T >= W else '−'
        # O 2日最大出来高の位置
        o['2日最大出来高の位置'] = '−' if not same1 else ('○' if (T >= W and p('当日終値') >= p('最大出来高価格帯')) else '−')
        # P 符号の反転 / Q 減速 / R 買いと売りの差
        o['符号の反転'] = '' if not same1 else ('反転' if (p('機関高_買い') > p('機関高_売り') and G > F) else '')
        o['減速'] = '' if not same1 else ('減速' if R(p('機関高_買い') - F) >= 10 else '')
        o['買いと売りの差'] = '' if not same1 else ('転換' if (R(p('機関高_買い') - p('機関高_売り')) > 0 and R(F - G) < 0) else '')
        # S 判定A（機関高のみ）
        o['判定A'] = '−' if not same1 else ('○' if (R(F - p('機関高_買い')) >= 5 and O > p('個人_売り')) else '−')
        # T 結果あり
        o['結果あり'] = 1 if is_num(gg) else 0
        # U 新押し目
        down = T > 0 and p('当日終値') > 0 and T < p('当日終値')
        o['新押し目'] = '−' if not same1 else ('○' if (down and R((F + J) - (G + K)) > 10 and R(Nn - O) < 0) else '−')
        # V 要注意
        o['要注意'] = '−' if o['新押し目'] != '○' else ('要注意' if (pos < 0.3 and Y >= 3) else '−')
        # W 逆行吸収（補助）
        o['逆行吸収'] = '−' if not same1 else ('○' if (down and R((F - G) - (p('機関高_買い') - p('機関高_売り'))) >= 10) else '−')
        # X 機関吸収型押し目（補助）
        o['機関吸収型押し目'] = '−' if not same1 else ('○' if (down and o['機関売り撤収'] == '○' and R(Nn - O) < 0) else '−')
        # Y・Z ネット率
        o['機関ネット率'] = xround((F + J) - (G + K), 1) if is_num(r.get('機関高_買い')) else ''
        o['個人ネット率'] = xround(Nn - O, 1) if is_num(r.get('個人_買い')) else ''
        # AA 上昇×大口買い（補助）
        up = T > 0 and p('当日終値') > 0 and T > p('当日終値')
        Pp, Pq = r.get('合計金額'), g(i - 1, '合計金額')
        o['上昇×大口買い'] = '−' if not same1 else ('○' if (up and xround((F + J) - (G + K), 1) > 10 and pos >= 0.7
                                                           and is_num(Pp) and is_num(Pq) and Pp > Pq) else '−')
        # AD 自動値の確認
        st = '−'
        if same5 and any(N(g(i + k, '当日終値')) == 0 for k in (1, 2, 3, 4, 5)):
            st = '欠け'
        elif same5 and jump():
            st = '分割'
        elif (c(i + 1) == c(i) and networkdays(date[i], date[i + 1], hol) != 2) or (same5 and networkdays(date[i], date[i + 5], hol) != 6):
            st = '抜け'
        elif is_num(gg) and abs(gg) > 0.3:
            st = '要確認'
        o['自動値の確認'] = st
        # AG・AH 価格帯の位置
        lo, hi = N(r.get('7割範囲_下端')), N(r.get('7割範囲_上端'))
        if N(T) <= 0 or lo <= 0 or hi <= lo:
            o['価格帯の位置'] = ''
        else:
            o['価格帯の位置'] = xround((T - lo) / (hi - lo), 2)
        if N(T) <= 0 or lo <= 0 or hi <= 0:
            o['価格帯の区分'] = ''
        else:
            o['価格帯の区分'] = '上で引け' if T > hi else ('下で引け' if T < lo else ('上半分' if T >= (lo + hi) / 2 else '下半分'))
        # 判定の種類（新押し目・押し目判定・両方）
        a, b = o['新押し目'] == '○', o['押し目判定'] == '○'
        o['判定の種類'] = '両方' if (a and b) else ('新押し目' if a else ('押し目判定' if b else ''))
        out.append(o)
    return out
