"""記録ファイル・判定ファイルの形（列の並び・見出し・色）と、xlsx の組み立て
一括集計の係（batch_runner.py）から使う。最初の記録ファイルを作るときにも同じものを使う。
"""
import datetime as _dt
import hantei as H
from xlsxwrite import Styles, write_xlsx, col_letter

LAYOUT_VERSION = '1.0'

# 東証の休業日（土日以外）。出典：日本取引所グループ「営業時間・休業日一覧」。年末に翌年分を足す
HOLIDAYS = [_dt.date(*map(int, d.split('-'))) for d in [
    '2026-01-01', '2026-01-02', '2026-01-03', '2026-01-12', '2026-02-11', '2026-02-23', '2026-03-20', '2026-04-29',
    '2026-05-03', '2026-05-04', '2026-05-05', '2026-05-06', '2026-07-20', '2026-08-11', '2026-09-21', '2026-09-22',
    '2026-09-23', '2026-10-12', '2026-11-03', '2026-11-23', '2026-12-31',
    '2027-01-01', '2027-01-02', '2027-01-03', '2027-01-11', '2027-02-11', '2027-02-23', '2027-03-21', '2027-03-22',
    '2027-04-29', '2027-05-03', '2027-05-04', '2027-05-05', '2027-07-19', '2027-08-11', '2027-09-20', '2027-09-23',
    '2027-10-11', '2027-11-03', '2027-11-23', '2027-12-31']]
HOLIDAY_LAST_YEAR = 2027


def cat4(label):
    return ['%s_金額' % label, '%s_比率' % label, '%s_買い' % label, '%s_売り' % label]


# （まとまり, 見出しの色, 区分の中身, 列の名前の並び, 折りたたむか）
REC_GROUPS = [
    ('基本', '3B4A5A', '', ['日付', 'コード', '銘柄名'], False),
    ('値段・出来高', '2A4F6E', '合計金額＝売買代金（比率の分母）',
     ['当日始値', '当日高値', '当日安値', '当日終値', '当日出来高', '合計金額', 'VWAP', '終値とVWAPの差', '日中の値動き'], False),
    ('ザラバ：大口・分割', '2E5D3A', '1回500万円以上・連続/TWAPの形', cat4('大口分割'), False),
    ('ザラバ：大口・単発', '2E5D3A', '1回500万円以上・形なし', cat4('大口単発'), False),
    ('ザラバ：中口', '4F6B2E', '1回100万〜500万円', cat4('中口'), False),
    ('ザラバ：小口', '6B5A2E', '1回100万円未満', cat4('小口'), False),
    ('大口の向き', '2E5D3A', '分割＋単発の買い−売り（pt）', ['大口ネット率', '確かめ用_大口ネット率'], False),
    ('板寄せ：寄り付き', '5A3A6B', '最初の約定の時刻・同じ値段', ['寄り付き_金額', '寄り付き_比率', '寄り付き_値段'], False),
    ('板寄せ：後場寄り', '5A3A6B', '12:30以降の最初の約定の時刻', ['後場寄り_金額', '後場寄り_比率', '後場寄り_値段'], False),
    ('板寄せ：大引け', '5A3A6B', '15:30の約定', ['大引け_金額', '大引け_比率', '大引け_値段', '大引け_直前との比較'], False),
    ('値段帯', '4B3A6B', '', ['最大出来高価格帯', 'ザラバ最大出来高価格帯', '7割範囲_下端', '7割範囲_上端'], False),
    ('時間帯', '6B4A2A', '', ['引け前30分の大口ネット', 'TWAP検出件数'], False),
    ('約定', '2A6B66', '1分足の目安（325分のうち）', ['約定の件数', '約定のあった1分間の割合'], False),
    ('買いスコア', '5A2E4A', '', ['買いスコア_基本', '買いスコア_追加', '買いスコア_反証'], False),
    ('管理', '3A3A3A', '', ['状態', '集計ルールの版', '備考'], False),
    ('互換（今の定義）', '777777', '寄り付き・大引けを含む・500万円で区切る（判定と需給の帯が使う）',
     cat4('機関高') + cat4('機関中') + cat4('個人') + ['買い合計', '売り合計', 'ザラバ機関買い', '大引け出来高割合'], True),
]
REC_COLS = [c for g in REC_GROUPS for c in g[3]]
NEW_COLS = set(['VWAP', '終値とVWAPの差', '日中の値動き'] + cat4('大口分割') + cat4('大口単発') + cat4('中口') + cat4('小口')
               + ['大口ネット率', '確かめ用_大口ネット率', '寄り付き_金額', '寄り付き_比率', '寄り付き_値段', '後場寄り_金額',
                  '後場寄り_比率', '後場寄り_値段', '大引け_金額', '大引け_比率', '大引け_値段', '大引け_直前との比較',
                  '引け前30分の大口ネット', '約定の件数', '約定のあった1分間の割合', '集計ルールの版'])
REC_TITLE = ('このファイルは【記録】です。毎日、一括集計の「記録用CSV」の行を、最後の行の下に「値のみ貼り付け」します（手で貼るのはこのファイルだけ）。'
             '並べ替えは不要です。2行目＝まとまり、3行目＝区分の中身、4行目＝列の名前。黄色の見出し＝v1.17で加えた列。')
REC_HEAD_ROWS = 4      # データは5行目から

# 判定ファイル
JUD_COLS = ['日付', 'コード', '銘柄名', '判定の種類', '新押し目', '押し目判定', '要注意', '逆行吸収', '機関吸収型押し目', '上昇×大口買い',
            '機関ネット率', '個人ネット率', '価格帯の位置', '価格帯の区分', '5営業日後の日付', '翌日始値', '5営業日終値', '崩落率', '的中',
            '結果の状態', '自動値の確認', '判定ルールの版']
JUD_GROUPS = [('基本', '3B4A5A', 3), ('判定', '2E5D3A', 4), ('補助の判定', '55606B', 3), ('強さ', '2A4F6E', 4), ('結果（自動）', '6B4A2A', 7),
              ('管理', '3A3A3A', 1)]
OLD_COLS = ['日付', 'コード', '銘柄名', '当日判定', '見送り判定', '機関売り撤収', '連続吸収', '符号転換', 'ザラバ機関買い比率', 'TWAP検出連続性',
            '1日最大出来高の位置', '2日最大出来高の位置', '符号の反転', '減速', '買いと売りの差', '判定A', '結果あり', '的中（押し目判定・旧）']
LIST_COLS = ['判定日', 'コード', '銘柄名', '判定の種類', '要注意', '機関ネット率', '個人ネット率', '価格帯の区分', '5営業日後の日付', '結果の状態',
             '崩落率', '的中']
KIND_COLOR = {'両方': ('FFC94D', '5A3B00'), '新押し目': ('BFE0FF', '123E6B'), '押し目判定': ('C9EFCF', '0B5D1E')}


def is_bday(d):
    return d.weekday() < 5 and d not in HOLIDAYS


def add_bdays(d, k):
    while k > 0:
        d += _dt.timedelta(days=1)
        if is_bday(d):
            k -= 1
    return d


def bdays_between(a, b):
    """a より後で b 以前の営業日の数"""
    n, d = 0, a
    while d < b:
        d += _dt.timedelta(days=1)
        if is_bday(d):
            n += 1
    return n


def alt_threshold(avg_turnover):
    """確かめ用の大口の基準（過去20営業日の平均売買代金による段階表）"""
    if not (avg_turnover and avg_turnover > 0):
        return None
    if avg_turnover < 1e9:
        return 3_000_000
    if avg_turnover < 1e10:
        return 5_000_000
    if avg_turnover < 1e11:
        return 20_000_000
    return 50_000_000


def _date_obj(v):
    return H.to_date(v)


def _excel_date(d):
    return (d - _dt.date(1899, 12, 30)).days


# ------------------------------------------------------------------ 記録ファイル
def rec_styles():
    st = Styles()
    return st


def build_kiroku_xlsx(rows, title_extra=''):
    """rows：列名→値の辞書の並び（コード→日付の順）。最初の記録ファイルを作るときに使う"""
    st = Styles()
    hdr_title = st.get(fill='1F2933', color='FFFFFF', bold=True, size=11)
    sheet_rows, styles = [], []
    sheet_rows.append([REC_TITLE + title_extra] + [''] * (len(REC_COLS) - 1))
    styles.append([hdr_title] * len(REC_COLS))
    g_row, d_row, n_row, g_sty, d_sty, n_sty, merges = [], [], [], [], [], [], []
    ci = 0
    for label, color, desc, cols, _ in REC_GROUPS:
        gs = st.get(fill=color, color='FFFFFF', bold=True, align='center')
        ds = st.get(fill='F3F0E6', color='5A4A20', align='center', wrap=True, size=9)
        for k, c in enumerate(cols):
            g_row.append(label if k == 0 else '')
            d_row.append(desc if k == 0 else '')
            n_row.append(c)
            g_sty.append(gs)
            d_sty.append(ds)
            n_sty.append(st.get(fill='FFF3C4' if c in NEW_COLS else 'DFE6EE', bold=True, align='center', wrap=True, size=9))
        if len(cols) > 1:
            merges.append('%s2:%s2' % (col_letter(ci), col_letter(ci + len(cols) - 1)))
            merges.append('%s3:%s3' % (col_letter(ci), col_letter(ci + len(cols) - 1)))
        ci += len(cols)
    merges.append('A1:%s1' % col_letter(len(REC_COLS) - 1))
    sheet_rows += [g_row, d_row, n_row]
    styles += [g_sty, d_sty, n_sty]
    fmt = {}
    for c in REC_COLS:
        if c == '日付':
            fmt[c] = st.get(fmt='yyyy/mm/dd', align='center')
        elif c.endswith('_金額') or c in ('合計金額', '当日出来高', '約定の件数'):
            fmt[c] = st.get(fmt='#,##0')
        elif c in ('コード', '状態', '集計ルールの版', '大引け_直前との比較'):
            fmt[c] = st.get(align='center')
        else:
            fmt[c] = 0
    for r in rows:
        vals = []
        for c in REC_COLS:
            v = r.get(c, '')
            if c == '日付':
                d = _date_obj(v)
                v = _excel_date(d) if d else v
            vals.append(v)
        sheet_rows.append(vals)
        styles.append([fmt[c] for c in REC_COLS])
    widths = []
    for c in REC_COLS:
        widths.append(11 if c == '日付' else 7 if c == 'コード' else 20 if c == '銘柄名' else 30 if c == '備考' else 13 if c.endswith('_金額') or c == '合計金額' else 9)
    outline = [i for i, c in enumerate(REC_COLS) if c in REC_GROUPS[-1][3]]
    sheet = dict(name='記録', rows=sheet_rows, styles=styles, widths=widths, freeze=(REC_HEAD_ROWS, 3), merges=merges,
                 outline=outline, outline_hidden=True, heights={0: 30, 2: 36, 3: 42}, tab='2A4F6E')
    return write_xlsx([sheet, explain_sheet(st, 'kiroku')], st)


# ------------------------------------------------------------------ 判定ファイル
def explain_sheet(st, kind):
    h = st.get(fill='2A4F6E', color='FFFFFF', bold=True)
    b = st.get(wrap=True)
    lines = []
    if kind == 'kiroku':
        lines = [
            ('このファイル', '【記録】一括集計で作った値を毎日貼り付けて、ためていくファイル。判定の値は持たない（判定は判定ファイル）。'),
            ('貼り付け方', '一括集計の「記録用CSV」を開き、2行目から下（見出しの行を除く）をコピーし、このシートの最後の行の下に「値のみ貼り付け」（Ctrl＋Shift＋V）。'),
            ('並べ替え', '不要。判定ファイルは日付とコードで結び付けるため、行の順番に関係なく作れる。見やすくしたいときは、5行目から下だけを並べ替える。'),
            ('ザラバ：大口・分割', '板寄せ以外の約定のうち、1回500万円以上で、同じ30分の中で同じ向きに3件以上続いたもの、または後場のTWAPの形（5分おき・同程度の株数・3回以上）。大きな注文を分けて出していると考えられる。'),
            ('ザラバ：大口・単発', '板寄せ以外の約定のうち、1回500万円以上で、分割の形に当てはまらないもの。'),
            ('ザラバ：中口・小口', '板寄せ以外の約定のうち、1回100万円以上500万円未満が中口、100万円未満が小口。'),
            ('板寄せ', '寄り付き＝その日の最初の約定の時刻に、最初の値段と同じ値段で決まった約定（寄り付きが遅れた日も同じ決め方）。後場寄り＝12:30以降の最初の約定の時刻に、同じ値段で決まった約定。大引け＝15:30の約定。板寄せには買い・売りの向きを付けない。大引けの直前との比較＝大引けの値段が直前の約定より上・下・同じ。'),
            ('比率・買い・売り', '分母はその日の売買代金（合計金額）。7区分（大口・分割、大口・単発、中口、小口、寄り付き、後場寄り、大引け）の金額を足すと合計金額になる。買い・売りの向きは値段の上げ下げから推定（ティックルール）。'),
            ('大口ネット率', '（大口・分割と大口・単発の買い）−（同じく売り）。売買代金に対する割合（pt）。寄り付き・大引けを含まない。'),
            ('確かめ用_大口ネット率', '銘柄ごとの基準で計算した大口ネット率。基準は月の初めに、それより前の20営業日の平均売買代金で決め、その月は変えない（10億円未満＝300万円、100億円未満＝500万円、1000億円未満＝2000万円、それ以上＝5000万円）。効き目を確かめるための列。'),
            ('VWAP・日中の値動き', 'VWAP＝売買代金÷出来高。終値とVWAPの差＝（終値÷VWAP−1）×100（%）。日中の値動き＝5分ごとの高値−安値の合計÷始値×100（%、大引けを除く）。'),
            ('引け前30分の大口ネット', '14:55〜15:25の500万円以上の約定の買い−売り。売買代金に対する割合（pt）。'),
            ('約定', '約定の件数＝大引けを除いた約定の件数。約定のあった1分間の割合＝9:00〜11:30と12:30〜15:25の325分のうち、約定が1件以上あった分の割合（%）。99%以上ならデイトレの1分足が使える目安。'),
            ('互換（今の定義）', '機関高・機関中・個人などの17列は、v1.16までと同じ定義（寄り付き・大引けを含み、500万円で区切る）。判定（新押し目など）とEMAページの需給の帯はこの列を使う。ふだんは折りたたんである（列の上の＋で開く）。'),
            ('集計ルールの版', 'その行を集計した原本（tick_value_summary.py）の版。2026年12月の引き継ぎ行は v1.16 の値に v1.17 の新しい列を足したもの（v1.16+）。'),
        ]
    else:
        lines = [
            ('このファイル', '【判定】記録ファイルから毎日作り直すファイル。手で編集しない。毎日、一括集計が出した新しいファイルで差し替える（Googleドライブでは「新しい版をアップロード」）。'),
            ('判定の種類', '両方＝新押し目と押し目判定の両方が○（濃い黄）。新押し目＝新押し目だけ（水色）。押し目判定＝押し目判定だけ（薄い緑）。'),
            ('新押し目', '同じ銘柄で、終値が前日より下がり、機関ネット率が10ptより大きく、個人ネット率がマイナスの日に○。'),
            ('押し目判定', '機関の買い（機関高＋機関中）が前日より5pt以上増え、個人の売りも前日より増えた日に○（旧ブックの「押し目判定（合算）」）。'),
            ('要注意', '新押し目の日のうち、安値引け（終値位置0.3未満）でTWAP検出が3件以上の日。'),
            ('補助の判定', '逆行吸収・機関吸収型押し目・上昇×大口買い。新押し目の取りこぼしを拾う補助。単独では使わない。'),
            ('5営業日後の日付', '判定日から5営業日後（休業日を除く）。'),
            ('翌日始値・5営業日終値', '同じ銘柄の次の行がちょうど1営業日後ならその始値、5行後がちょうど5営業日後ならその終値（間に分割・併合らしい動きがあれば空欄）。旧ブックの手入力・フィルターでの転記は不要。'),
            ('崩落率', '（5営業日終値−翌日始値）÷翌日始値。'),
            ('的中', '判定の種類がある行で、崩落率が0以上なら○、マイナスなら×、まだ出ていなければ待ち（v2.0から新押し目の行にも付ける）。旧ブックの的中（押し目判定の行だけ）は「旧ルール」シートにある。'),
            ('結果の状態', '待ち（あと○日）＝5営業日後がまだ来ていない。確定＝崩落率が出た。欠け・分割・抜け＝自動の値を作れなかった理由。'),
            ('判定に使う列', '記録ファイルの互換（今の定義）の列を使う。新しい分類の列での判定は、効き目を確かめてから判定ルールの版を上げて切り替える。'),
            ('判定ルールの版', '%s。旧ブック Ver4.17 の判定シートの式と同じ計算（2026/10/19〜12/30の全行・約62万セルで一致を確認）。' % H.RULE_VERSION),
        ]
    rows = [['項目', '説明']] + [list(x) for x in lines]
    styles = [[h, h]] + [[st.get(bold=True, wrap=True), b] for _ in lines]
    return dict(name='説明', rows=rows, styles=styles, widths=[24, 120], freeze=(1, 0))


def result_state(o, last_date):
    d = _date_obj(o['日付'])
    d5 = add_bdays(d, 5) if d else None
    if d5 and last_date and d5 > last_date:
        return d5, '待ち（あと%d日）' % bdays_between(last_date, d5)
    if H.is_num(o['崩落率']):
        return d5, '確定'
    st = o['自動値の確認']
    return d5, (st if st not in ('−', '要確認') else '欠け')


def hit_v2(o):
    if not o['判定の種類']:
        return ''
    if not H.is_num(o['崩落率']):
        return '待ち'
    return '○' if o['崩落率'] >= H.HIT_LINE else '×'


def build_hantei_xlsx(rec_rows, holidays=None, first_date=None):
    """rec_rows：記録の行（列名→値）。日付とコードで重なりを除き、コード→日付に並べて判定する"""
    dedup = {}
    for r in rec_rows:
        d, c = _date_obj(r.get('日付')), H.code_of(r.get('コード'))
        if d and c:
            dedup[(c, d)] = r
    keys = sorted(dedup)
    rows = [dedup[k] for k in keys]
    out = H.judge(rows, holidays or HOLIDAYS)
    # 記録ファイルの最初の日は前日の値がないため判定しない（前日用の行）
    if first_date:
        out = [o for o in out if _date_obj(o['日付']) != first_date]
    last_date = max(k[1] for k in keys) if keys else None
    st = Styles()
    hdr = st.get(fill='1F2933', color='FFFFFF', bold=True, size=11)
    date_s = st.get(fmt='yyyy/mm/dd', align='center')
    cen = st.get(align='center')
    dim = st.get(color='AAAAAA', align='center')
    pct1 = st.get(fmt='0.0%')
    num1 = st.get(fmt='0.0')
    num2 = st.get(fmt='0.00')
    kind_s = {k: st.get(fill=f, color=t, bold=True, align='center') for k, (f, t) in KIND_COLOR.items()}
    caution = st.get(fill='FFC7CE', color='9C0006', bold=True, align='center')
    wait_s = st.get(fill='FFF3C4', color='6B5500', align='center')
    hit_s = {'○': st.get(fill='CFE3FF', color='1D3F73', bold=True, align='center'), '×': st.get(fill='EEEEEE', color='555555', align='center'),
             '待ち': st.get(color='6B5500', align='center')}
    title = ('このファイルは【判定】です。記録ファイルから毎日作り直します（手で編集しない）｜判定ルール %s｜元にした記録の最終日 %s｜行数 %d%s'
             % (H.RULE_VERSION, last_date.strftime('%Y/%m/%d') if last_date else '―', len(out),
                '｜%s は前日用のため判定なし' % first_date.strftime('%Y/%m/%d') if first_date else ''))

    def head(cols, groups):
        g, s, merges, ci = [], [], [], 0
        for label, color, n in groups:
            gs = st.get(fill=color, color='FFFFFF', bold=True, align='center')
            g += [label] + [''] * (n - 1)
            s += [gs] * n
            if n > 1:
                merges.append('%s2:%s2' % (col_letter(ci), col_letter(ci + n - 1)))
            ci += n
        names_s = [st.get(fill='DFE6EE', bold=True, align='center', wrap=True, size=9)] * len(cols)
        return [[title] + [''] * (len(cols) - 1), g, list(cols)], [[hdr] * len(cols), s, names_s], merges + ['A1:%s1' % col_letter(len(cols) - 1)]

    # 判定シート
    rows_j, sty_j, merges = None, None, None
    rows_j, sty_j, merges = head(JUD_COLS, JUD_GROUPS)
    flags = ('新押し目', '押し目判定', '要注意', '逆行吸収', '機関吸収型押し目', '上昇×大口買い')
    listed = []
    for o in out:
        d5, state = result_state(o, last_date)
        hit = hit_v2(o)
        d = _date_obj(o['日付'])
        vals = {'日付': _excel_date(d), 'コード': o['コード'], '銘柄名': o['銘柄名'], '判定の種類': o['判定の種類'],
                '5営業日後の日付': _excel_date(d5) if d5 else '', '的中': hit, '結果の状態': state, '判定ルールの版': H.RULE_VERSION}
        for k in ('新押し目', '押し目判定', '要注意', '逆行吸収', '機関吸収型押し目', '上昇×大口買い', '機関ネット率', '個人ネット率',
                  '価格帯の位置', '価格帯の区分', '翌日始値', '5営業日終値', '崩落率', '自動値の確認'):
            vals[k] = o[k]
        row, sty = [], []
        for c in JUD_COLS:
            v = vals.get(c, '')
            s = 0
            if c in ('日付', '5営業日後の日付'):
                s = date_s
            elif c == '判定の種類':
                s = kind_s.get(v, cen)
            elif c in ('新押し目', '押し目判定'):
                s = kind_s.get(o['判定の種類'], cen) if v == '○' else dim
            elif c == '要注意':
                s = caution if v == '要注意' else dim
            elif c in flags:
                s = cen if v == '○' else dim
            elif c == '崩落率':
                s = pct1
            elif c in ('機関ネット率', '個人ネット率'):
                s = num1
            elif c == '価格帯の位置':
                s = num2
            elif c == '的中':
                s = hit_s.get(v, cen)
            elif c == '結果の状態':
                s = wait_s if str(v).startswith('待ち') else cen
            elif c in ('コード', '価格帯の区分', '自動値の確認', '判定ルールの版'):
                s = cen
            row.append(v)
            sty.append(s)
        rows_j.append(row)
        sty_j.append(sty)
        if o['判定の種類']:
            listed.append((d, o, vals))
    widths_j = [11, 7, 20, 11, 8, 10, 8, 8, 12, 11, 10, 10, 9, 10, 12, 10, 11, 9, 7, 14, 10, 9]
    sheet_j = dict(name='判定', rows=rows_j, styles=sty_j, widths=widths_j, freeze=(3, 3), merges=merges,
                   autofilter='A3:%s%d' % (col_letter(len(JUD_COLS) - 1), len(rows_j)), heights={0: 22, 2: 30}, tab='2E5D3A')

    # 押し目の一覧
    order = {'両方': 0, '新押し目': 1, '押し目判定': 2}
    listed.sort(key=lambda t: (-t[0].toordinal(), order[t[1]['判定の種類']], t[1]['コード']))
    rows_l, sty_l, merges_l = head(LIST_COLS, [('判定', '2E5D3A', 5), ('強さ', '2A4F6E', 3), ('結果（自動）', '6B4A2A', 4)])
    for d, o, vals in listed:
        v = [vals['日付'], o['コード'], o['銘柄名'], o['判定の種類'], o['要注意'], o['機関ネット率'], o['個人ネット率'], o['価格帯の区分'],
             vals['5営業日後の日付'], vals['結果の状態'], o['崩落率'], vals['的中']]
        s = [date_s, cen, 0, kind_s[o['判定の種類']], caution if o['要注意'] == '要注意' else dim, num1, num1, cen, date_s,
             wait_s if str(vals['結果の状態']).startswith('待ち') else cen, pct1, hit_s.get(vals['的中'], cen)]
        rows_l.append(v)
        sty_l.append(s)
    sheet_l = dict(name='押し目の一覧', rows=rows_l, styles=sty_l, widths=[11, 7, 20, 11, 8, 11, 11, 11, 13, 14, 9, 7],
                   freeze=(3, 3), merges=merges_l, autofilter='A3:L%d' % len(rows_l), heights={0: 22, 2: 30}, tab='FFC94D')

    # 旧ルール
    rows_o = [[('旧ブック Ver4.17 の判定シートのうち、今は使っていない列（記録として残す）。' + title)] + [''] * (len(OLD_COLS) - 1), list(OLD_COLS)]
    sty_o = [[hdr] * len(OLD_COLS), [st.get(fill='DFE6EE', bold=True, align='center', wrap=True, size=9)] * len(OLD_COLS)]
    for o in out:
        d = _date_obj(o['日付'])
        rows_o.append([_excel_date(d), o['コード'], o['銘柄名'], o['当日判定'], o['見送り判定'], o['機関売り撤収'], o['連続吸収'], o['符号転換'],
                       o['ザラバ機関買い比率'], o['TWAP検出連続性'], o['1日最大出来高の位置'], o['2日最大出来高の位置'], o['符号の反転'], o['減速'],
                       o['買いと売りの差'], o['判定A'], o['結果あり'], o['的中']])
        sty_o.append([date_s, cen, 0] + [cen] * (len(OLD_COLS) - 3))
    sheet_o = dict(name='旧ルール', rows=rows_o, styles=sty_o, widths=[11, 7, 20] + [10] * (len(OLD_COLS) - 3), freeze=(2, 3),
                   merges=['A1:%s1' % col_letter(len(OLD_COLS) - 1)], tab='999999')

    # 変更の履歴
    hh = st.get(fill='2A4F6E', color='FFFFFF', bold=True)
    sheet_h = dict(name='変更の履歴', rows=[['日付', '判定ルールの版', '変更点'],
                                       ['2026-12-31', 'v2.0', '判定ファイルを記録ファイルから分けた。旧ブック Ver4.17 の判定シートの式をそのまま計算（全行で一致を確認）。'
                                        '判定の種類（両方・新押し目・押し目判定）・5営業日後の日付・結果の状態を追加。的中を新押し目の行にも付けた（旧の的中は旧ルールのシート）。'
                                        '手入力（翌日始値・5営業日終値）とその一致の列は廃止。']],
                   styles=[[hh] * 3, [0, st.get(align='center'), st.get(wrap=True)]], widths=[12, 14, 120])
    data = write_xlsx([sheet_j, sheet_l, sheet_o, explain_sheet(st, 'hantei'), sheet_h], st)
    summary = {'rows': len(out), 'last_date': last_date.isoformat() if last_date else '', 'listed': len(listed),
               'today': {}}
    if last_date:
        for d, o, vals in listed:
            if d == last_date:
                summary['today'][o['判定の種類']] = summary['today'].get(o['判定の種類'], 0) + 1
    return data, summary, out
