"""xlsx を書き出す小さな部品（標準ライブラリだけ。ブラウザの一括集計でも動く）
文字はセルの中に直接書く（inlineStr）。色・太字・数値の形式・列の幅・先頭の固定・セルの結合・列のグループ化に対応。
"""
import io
import zipfile
from xml.sax.saxutils import escape

FONT_NAME = 'Meiryo'


def col_letter(i):
    s = ''
    i += 1
    while i:
        i, m = divmod(i - 1, 26)
        s = chr(65 + m) + s
    return s


class Styles:
    """スタイルの組み合わせ（fill色, 文字色, 太字, 数値の形式, 横位置, 折り返し）に番号を振る"""

    def __init__(self):
        self.fonts = [('000000', False, 10)]
        self.fills = [None, 'gray125']
        self.numfmts = {}
        self.xfs = [(0, 0, 0, None, False)]
        self.index = {}

    def get(self, fill=None, color='000000', bold=False, fmt=None, align=None, wrap=False, size=10):
        key = (fill, color, bold, fmt, align, wrap, size)
        if key in self.index:
            return self.index[key]
        f = (color, bold, size)
        if f not in self.fonts:
            self.fonts.append(f)
        fi = self.fonts.index(f)
        if fill and fill not in self.fills:
            self.fills.append(fill)
        fl = self.fills.index(fill) if fill else 0
        nf = 0
        if fmt:
            builtin = {'0': 1, '0.00': 2, '#,##0': 3, '#,##0.00': 4, '0%': 9, '0.00%': 10}
            if fmt in builtin:
                nf = builtin[fmt]
            else:
                if fmt not in self.numfmts:
                    self.numfmts[fmt] = 164 + len(self.numfmts)
                nf = self.numfmts[fmt]
        self.xfs.append((fi, fl, nf, align, wrap))
        self.index[key] = len(self.xfs) - 1
        return self.index[key]

    def xml(self):
        o = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
             '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">']
        if self.numfmts:
            o.append('<numFmts count="%d">' % len(self.numfmts))
            for k, v in self.numfmts.items():
                o.append('<numFmt numFmtId="%d" formatCode="%s"/>' % (v, escape(k, {'"': '&quot;'})))
            o.append('</numFmts>')
        o.append('<fonts count="%d">' % len(self.fonts))
        for c, b, sz in self.fonts:
            o.append('<font>%s<sz val="%s"/><color rgb="FF%s"/><name val="%s"/></font>' % ('<b/>' if b else '', sz, c, FONT_NAME))
        o.append('</fonts><fills count="%d">' % len(self.fills))
        for f in self.fills:
            if f is None:
                o.append('<fill><patternFill patternType="none"/></fill>')
            elif f == 'gray125':
                o.append('<fill><patternFill patternType="gray125"/></fill>')
            else:
                o.append('<fill><patternFill patternType="solid"><fgColor rgb="FF%s"/><bgColor indexed="64"/></patternFill></fill>' % f)
        o.append('</fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border>'
                 '<border><left style="thin"><color rgb="FFD0D0D0"/></left><right style="thin"><color rgb="FFD0D0D0"/></right>'
                 '<top style="thin"><color rgb="FFD0D0D0"/></top><bottom style="thin"><color rgb="FFD0D0D0"/></bottom><diagonal/></border></borders>')
        o.append('<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>')
        o.append('<cellXfs count="%d">' % len(self.xfs))
        for k, (fi, fl, nf, al, wr) in enumerate(self.xfs):
            attrs = 'numFmtId="%d" fontId="%d" fillId="%d" borderId="%d" xfId="0"' % (nf, fi, fl, 0 if k == 0 else 1)
            attrs += ' applyFont="1"' + (' applyFill="1"' if fl else '') + (' applyNumberFormat="1"' if nf else '')
            if al or wr:
                o.append('<xf %s applyAlignment="1"><alignment%s%s vertical="center"/></xf>'
                         % (attrs, ' horizontal="%s"' % al if al else '', ' wrapText="1"' if wr else ''))
            else:
                o.append('<xf %s/>' % attrs)
        o.append('</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>')
        return ''.join(o)


def _cell(ref, v, s):
    st = ' s="%d"' % s if s else ''
    if v is None or v == '':
        return '<c r="%s"%s/>' % (ref, st) if s else ''
    if isinstance(v, bool):
        v = 'TRUE' if v else 'FALSE'
    if isinstance(v, (int, float)):
        if v != v:
            return '<c r="%s"%s/>' % (ref, st) if s else ''
        return '<c r="%s"%s><v>%s</v></c>' % (ref, st, repr(float(v)) if isinstance(v, float) else v)
    t = escape(str(v))
    return '<c r="%s"%s t="inlineStr"><is><t xml:space="preserve">%s</t></is></c>' % (ref, st, t)


def sheet_xml(sh):
    rows, styles = sh['rows'], sh.get('styles')
    o = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
         '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
         'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">']
    o.append('<sheetPr>%s</sheetPr>' % ('<tabColor rgb="FF%s"/>' % sh['tab'] if sh.get('tab') else ''))
    fr = sh.get('freeze')
    if fr:
        r, c = fr
        cell = col_letter(c) + str(r + 1)
        pane = 'bottomRight' if (r and c) else ('bottomLeft' if r else 'topRight')
        o.append('<sheetViews><sheetView workbookViewId="0"><pane %s%stopLeftCell="%s" activePane="%s" state="frozen"/>'
                 '<selection pane="%s"/></sheetView></sheetViews>'
                 % ('xSplit="%d" ' % c if c else '', 'ySplit="%d" ' % r if r else '', cell, pane, pane))
    o.append('<sheetFormatPr defaultRowHeight="15" outlineLevelCol="%d"/>' % (1 if sh.get('outline') else 0))
    widths = sh.get('widths') or []
    outline = set(sh.get('outline') or [])
    hidden = sh.get('outline_hidden', False)
    if widths:
        o.append('<cols>')
        for i, w in enumerate(widths):
            extra = ''
            if i in outline:
                extra = ' outlineLevel="1"' + (' hidden="1"' if hidden else '')
            o.append('<col min="%d" max="%d" width="%s" customWidth="1"%s/>' % (i + 1, i + 1, w, extra))
        if outline and hidden:
            nxt = max(outline) + 1
            o.append('<col min="%d" max="%d" width="9" collapsed="1"/>' % (nxt + 1, nxt + 1))
        o.append('</cols>')
    o.append('<sheetData>')
    heights = sh.get('heights') or {}
    for ri, row in enumerate(rows):
        cells = []
        srow = styles[ri] if styles and ri < len(styles) else None
        for ci, v in enumerate(row):
            s = srow[ci] if srow and ci < len(srow) else 0
            cells.append(_cell(col_letter(ci) + str(ri + 1), v, s))
        ht = heights.get(ri)
        o.append('<row r="%d"%s>%s</row>' % (ri + 1, ' ht="%s" customHeight="1"' % ht if ht else '', ''.join(cells)))
    o.append('</sheetData>')
    if sh.get('autofilter'):
        o.append('<autoFilter ref="%s"/>' % sh['autofilter'])
    merges = sh.get('merges') or []
    if merges:
        o.append('<mergeCells count="%d">%s</mergeCells>' % (len(merges), ''.join('<mergeCell ref="%s"/>' % m for m in merges)))
    o.append('</worksheet>')
    return ''.join(o)


def write_xlsx(sheets, styles, active=0):
    mem = io.BytesIO()
    with zipfile.ZipFile(mem, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml',
                   '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                   '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
                   '<Default Extension="xml" ContentType="application/xml"/>'
                   '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                   '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
                   + ''.join('<Override PartName="/xl/worksheets/sheet%d.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' % (i + 1) for i in range(len(sheets)))
                   + '</Types>')
        z.writestr('_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
                   '</Relationships>')
        z.writestr('xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                   'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                   '<bookViews><workbookView activeTab="%d"/></bookViews><sheets>' % active
                   + ''.join('<sheet name="%s" sheetId="%d" r:id="rId%d"/>' % (escape(s['name']), i + 1, i + 1) for i, s in enumerate(sheets))
                   + '</sheets></workbook>')
        z.writestr('xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
                   '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                   + ''.join('<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet%d.xml"/>' % (i + 1, i + 1) for i in range(len(sheets)))
                   + '<Relationship Id="rId%d" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' % (len(sheets) + 1)
                   + '</Relationships>')
        z.writestr('xl/styles.xml', styles.xml())
        for i, s in enumerate(sheets):
            z.writestr('xl/worksheets/sheet%d.xml' % (i + 1), sheet_xml(s))
    return mem.getvalue()
