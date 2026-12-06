#!/usr/bin/env python3
"""Extract the feasibility-study workbook into the app model (app/model.json).

Usage: python3 tools/extract.py <workbook.xlsx> <out_model.json> [<out_cached.json>]

The workbook itself is never committed. The model holds only the template
structure (labels, formulas, formatting, layout) - the workbook is an empty
template with no client data.
"""
import json, re, sys, zipfile, colorsys
import xml.etree.ElementTree as ET
import openpyxl
from openpyxl.formula.tokenizer import Tokenizer, Token
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries

SRC, OUT = sys.argv[1], sys.argv[2]
CACHED_OUT = sys.argv[3] if len(sys.argv) > 3 else None

wb = openpyxl.load_workbook(SRC)
wbv = openpyxl.load_workbook(SRC, data_only=True)
zf = zipfile.ZipFile(SRC)
NS = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main',
      'a': 'http://schemas.openxmlformats.org/drawingml/2006/main',
      'r': 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
      'xdr': 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing',
      'c': 'http://schemas.openxmlformats.org/drawingml/2006/chart',
      'rel': 'http://schemas.openxmlformats.org/package/2006/relationships'}

# ---------------- theme colours ----------------
theme = ET.fromstring(zf.read('xl/theme/theme1.xml'))
cs = theme.find('.//a:clrScheme', NS)
order = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink']
# Excel theme index order: 0 lt1,1 dk1,2 lt2,3 dk2 (dk/lt swapped vs XML order dk1,lt1,dk2,lt2)
theme_rgb = []
for name in order:
    el = cs.find('a:' + name, NS)
    srgb = el.find('a:srgbClr', NS)
    sysc = el.find('a:sysClr', NS)
    theme_rgb.append((srgb.get('val') if srgb is not None else sysc.get('lastClr')).upper())

INDEXED = ['000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF', '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080', '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF', '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF', '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99', '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696', '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333']


def apply_tint(hexrgb, tint):
    if not tint:
        return hexrgb
    r, g, b = (int(hexrgb[i:i + 2], 16) / 255 for i in (0, 2, 4))
    h, l, s = colorsys.rgb_to_hls(r, g, b)
    l = l * (1 + tint) if tint < 0 else l * (1 - tint) + tint
    r, g, b = colorsys.hls_to_rgb(h, l, s)
    return '%02X%02X%02X' % (round(r * 255), round(g * 255), round(b * 255))


def color(c, default=None):
    try:
        if c is None:
            return default
        t = c.type
        if t == 'rgb':
            v = c.rgb
            if not isinstance(v, str):
                return default
            if len(v) == 8:
                if v[:2] == '00' and v != '00000000':
                    pass
                v = v[2:]
            return '#' + apply_tint(v.upper(), c.tint)
        if t == 'theme':
            return '#' + apply_tint(theme_rgb[c.theme], c.tint)
        if t == 'indexed':
            if c.indexed in (64, 65):
                return default
            return '#' + apply_tint(INDEXED[c.indexed], c.tint)
    except Exception:
        return default
    return default


# ---------------- style table ----------------
styles, style_idx = [], {}


def border_side(s):
    if s is None or s.style is None:
        return None
    return [s.style, color(s.color, '#000000')]


def style_of(cell):
    f, fl, al, b = cell.font, cell.fill, cell.alignment, cell.border
    fill = None
    if fl is not None and fl.fill_type == 'solid':
        fill = color(fl.fgColor, None)
    elif fl is not None and fl.fill_type not in (None, 'none'):
        fill = color(fl.fgColor, None) or color(fl.bgColor, None)
    st = {
        'fn': f.name, 'sz': f.sz, 'b': bool(f.b), 'i': bool(f.i), 'u': f.u,
        'fc': color(f.color, None), 'bg': fill,
        'h': al.horizontal, 'v': al.vertical, 'w': bool(al.wrap_text), 'rot': al.textRotation or 0,
        'ind': al.indent or 0, 'shr': bool(al.shrink_to_fit),
        'bl': border_side(b.left), 'br': border_side(b.right), 'bt': border_side(b.top), 'bb': border_side(b.bottom),
        'nf': cell.number_format,
    }
    st = {k: v for k, v in st.items() if v not in (None, False, 0, '')}
    key = json.dumps(st, sort_keys=True, ensure_ascii=False)
    if key not in style_idx:
        style_idx[key] = len(styles)
        styles.append(st)
    return style_idx[key]


def style_of_xf(xf_id):
    from openpyxl.cell.cell import Cell
    from copy import copy
    cell = Cell(wb.worksheets[0])
    cell._style = copy(wb._cell_styles[xf_id])
    return style_of(cell)


# Reserve style index 0 for the workbook default (Normal) style, used by unstyled cells.
_df = wb._fonts[0]
_default = {k: v for k, v in {'fn': _df.name, 'sz': _df.sz, 'fc': color(_df.color, None), 'nf': 'General'}.items()
            if v not in (None, False, 0, '')}
style_idx[json.dumps(_default, sort_keys=True, ensure_ascii=False)] = 0
styles.append(_default)


# ---------------- formula templates (relative R1C1) ----------------
templates, template_idx = [], {}
REF_RE = re.compile(r"^(?:(?P<sheet>'(?:[^']|'')+'|[^'!]+)!)?(?P<a>\$?[A-Z]{1,3}\$?\d+)(?::(?P<b>\$?[A-Z]{1,3}\$?\d+))?$")
CELL_RE = re.compile(r'^(\$?)([A-Z]{1,3})(\$?)(\d+)$')


def rc(ref, row, col):
    m = CELL_RE.match(ref)
    ca, cl, ra, rw = m.groups()
    c = column_index_from_string(cl)
    r = int(rw)
    rs = 'R%d' % r if ra else 'R[%d]' % (r - row)
    cs_ = 'C%d' % c if ca else 'C[%d]' % (c - col)
    return rs + cs_


def to_template(formula, row, col):
    tok = Tokenizer(formula)
    out = []
    for t in tok.items:
        if t.type == Token.OPERAND and t.subtype == Token.RANGE:
            m = REF_RE.match(t.value)
            if not m:
                raise ValueError('unsupported ref %r in %r' % (t.value, formula))
            sh = m.group('sheet')
            s = (sh + '!') if sh else ''
            s += rc(m.group('a'), row, col)
            if m.group('b'):
                s += ':' + rc(m.group('b'), row, col)
            out.append('{' + s + '}')
        elif t.type == Token.OPERAND and t.subtype == Token.TEXT:
            out.append(t.value)
        elif t.type == Token.FUNC and t.subtype == Token.OPEN:
            out.append(t.value)
        elif t.type == Token.WSPACE:
            out.append(' ')
        else:
            out.append(t.value)
    return ''.join(out)


def template_id(formula, row, col):
    t = to_template(formula, row, col)
    if t not in template_idx:
        template_idx[t] = len(templates)
        templates.append(t)
    return template_idx[t]


# ---------------- raw sheet xml helpers ----------------
wbxml = ET.fromstring(zf.read('xl/workbook.xml'))
wbrels = ET.fromstring(zf.read('xl/_rels/workbook.xml.rels'))
relmap = {r.get('Id'): r.get('Target') for r in wbrels}
sheet_files = []
for s in wbxml.find('m:sheets', NS):
    tgt = relmap[s.get('{%s}id' % NS['r'])]
    sheet_files.append('xl/' + tgt.lstrip('/').replace('xl/', ''))


def rels_of(path):
    d, f = path.rsplit('/', 1)
    p = d + '/_rels/' + f + '.rels'
    try:
        x = ET.fromstring(zf.read(p))
    except KeyError:
        return {}
    out = {}
    for r in x:
        tgt = r.get('Target')
        full = tgt.replace('../', 'xl/') if tgt.startswith('../') else d + '/' + tgt
        out[r.get('Id')] = full
    return out


EMU_PER_PX = 9525


def drawings_for(sheet_path, sheet_idx):
    rels = rels_of(sheet_path)
    sx = ET.fromstring(zf.read(sheet_path))
    dr = sx.find('m:drawing', NS)
    out = []
    if dr is None:
        return out
    dpath = rels[dr.get('{%s}id' % NS['r'])]
    drels = rels_of(dpath)
    dx = ET.fromstring(zf.read(dpath))
    for anc in list(dx):
        fr, to = anc.find('xdr:from', NS), anc.find('xdr:to', NS)
        if fr is None:
            continue

        def pos(e):
            return {'c': int(e.find('xdr:col', NS).text), 'co': int(e.find('xdr:colOff', NS).text) / EMU_PER_PX,
                    'r': int(e.find('xdr:row', NS).text), 'ro': int(e.find('xdr:rowOff', NS).text) / EMU_PER_PX}
        item = {'from': pos(fr), 'to': pos(to) if to is not None else None}
        pic = anc.find('.//xdr:pic', NS)
        gf = anc.find('.//xdr:graphicFrame', NS)
        if pic is not None:
            blip = pic.find('.//a:blip', NS)
            target = drels[blip.get('{%s}embed' % NS['r'])]
            item['kind'] = 'image'
            item['src'] = target.rsplit('/', 1)[1]
        elif gf is not None:
            ch = gf.find('.//c:chart', NS)
            if ch is None:
                continue
            cpath = drels[ch.get('{%s}id' % NS['r'])]
            item['kind'] = 'chart'
            item['chart'] = parse_chart(cpath)
        else:
            continue
        out.append(item)
    return out


from chartprops import chart_props  # noqa: E402


def parse_chart(cpath):
    cx = ET.fromstring(zf.read(cpath))
    plot = cx.find('.//c:plotArea', NS)
    kind = None
    for k in ('bar3DChart', 'barChart', 'lineChart', 'line3DChart', 'pieChart', 'pie3DChart', 'areaChart'):
        if plot.find('c:' + k, NS) is not None:
            kind = k
            ce = plot.find('c:' + k, NS)
            break
    bd = ce.find('c:barDir', NS)
    series = []
    for s in ce.findall('c:ser', NS):
        def f(path):
            e = s.find(path, NS)
            return e.text if e is not None else None
        col = s.find('c:spPr/a:solidFill/a:srgbClr', NS)
        series.append({'name': f('c:tx/c:strRef/c:f'), 'cat': f('c:cat//c:f'), 'val': f('c:val//c:f'),
                       'color': ('#' + col.get('val')) if col is not None else None})
    title = ''.join(t.text or '' for t in cx.findall('.//c:title//a:t', NS))
    return {'type': kind, 'dir': bd.get('val') if bd is not None else None, 'series': series, 'title': title, 'props': chart_props(cx)}


def raw_page_setup(sheet_path):
    sx = ET.fromstring(zf.read(sheet_path))
    ps = sx.find('m:pageSetup', NS)
    pr = sx.find('m:sheetPr/m:pageSetUpPr', NS)
    pm = sx.find('m:pageMargins', NS)
    po = sx.find('m:printOptions', NS)
    d = dict(ps.attrib) if ps is not None else {}
    d = {k: v for k, v in d.items() if not k.startswith('{')}
    d['fitToPage'] = pr is not None and pr.get('fitToPage') == '1'
    if pm is not None:
        d['margins'] = {k: float(v) for k, v in pm.attrib.items()}
    if po is not None:
        d['hCentered'] = po.get('horizontalCentered') == '1'
        d['vCentered'] = po.get('verticalCentered') == '1'
    # hidden columns / widths straight from xml (openpyxl merges ranges oddly)
    cols = []
    ce = sx.find('m:cols', NS)
    if ce is not None:
        for c in ce:
            col = {'min': int(c.get('min')), 'max': int(c.get('max')),
                   'w': float(c.get('width')) if c.get('width') else None,
                   'hidden': c.get('hidden') == '1'}
            if c.get('style') and int(c.get('style')):
                sid = style_of_xf(int(c.get('style')))
                if sid:
                    col['s'] = sid
            cols.append(col)
    fmt = sx.find('m:sheetFormatPr', NS)
    dflt = {'rowH': float(fmt.get('defaultRowHeight', 15)), 'colW': float(fmt.get('defaultColWidth')) if fmt is not None and fmt.get('defaultColWidth') else None,
            'base': int(fmt.get('baseColWidth', 8)) if fmt is not None else 8} if fmt is not None else {'rowH': 15, 'colW': None, 'base': 8}
    pane = sx.find('m:sheetViews/m:sheetView/m:pane', NS)
    freeze = None
    if pane is not None and pane.get('state') in ('frozen', 'frozenSplit'):
        freeze = {'cols': int(float(pane.get('xSplit', 0))), 'rows': int(float(pane.get('ySplit', 0)))}
    dflt['freeze'] = freeze
    # row-level formats (<row s=.. customFormat=1>) apply to cells of the row without a record
    row_style = {}
    sd = sx.find('m:sheetData', NS)
    for row in sd.findall('m:row', NS):
        if row.get('customFormat') == '1' and row.get('s'):
            sid = style_of_xf(int(row.get('s')))
            row_style[int(row.get('r'))] = sid
    dflt['rowStyle'] = row_style
    hf = sx.find('m:headerFooter', NS)
    footer = None
    if hf is not None and hf.find('m:oddFooter', NS) is not None:
        footer = hf.find('m:oddFooter', NS).text
    return d, cols, dflt, footer


# ---------------- conditional formatting ----------------
def dxf_style(dxf):
    if dxf is None:
        return {}
    st = {}
    try:
        if dxf.font is not None:
            if dxf.font.color is not None:
                c = color(dxf.font.color, None)
                if c:
                    st['fc'] = c
            if dxf.font.b:
                st['b'] = True
    except Exception:
        pass
    try:
        if dxf.fill is not None:
            c = color(dxf.fill.bgColor, None) or color(dxf.fill.fgColor, None)
            if c:
                st['bg'] = c
    except Exception:
        pass
    return st


def cf_rules(ws):
    out = []
    for cf in ws.conditional_formatting:
        ranges = str(cf.sqref).split()
        b = range_boundaries(ranges[0])
        r0, c0 = b[1], b[0]
        for rule in cf.rules:
            r = {'ranges': ranges, 'type': rule.type, 'op': rule.operator, 'pri': rule.priority,
                 'stop': bool(rule.stopIfTrue), 'style': dxf_style(rule.dxf), 'text': rule.text}
            fs = []
            for f in (rule.formula or []):
                fs.append(to_template('=' + f, r0, c0)[1:])
            r['f'] = fs
            r['anchor'] = [r0, c0]
            out.append(r)
    return out


# ---------------- main loop ----------------
model = {'sheets': [], 'styles': styles, 'templates': templates}
cached = {}
for si, ws in enumerate(wb.worksheets):
    wsv = wbv.worksheets[si]
    path = sheet_files[si]
    page, cols_raw, dflt, footer = raw_page_setup(path)
    min_c, min_r, max_c, max_r = 1, 1, ws.max_column, ws.max_row
    cells = []
    cache = {}
    for row in ws.iter_rows(min_row=1, max_row=max_r, max_col=max_c):
        for c in row:
            v = c.value
            sid = style_of(c) if c.has_style else 0
            if v is None and sid == 0:
                continue
            entry = [c.row, c.column, sid]
            if c.data_type == 'f':
                entry.append({'t': template_id(v, c.row, c.column)})
                cv = wsv.cell(c.row, c.column).value
                cache[c.coordinate] = cv
            elif v is not None:
                if isinstance(v, bool):
                    entry.append({'b': v})
                elif isinstance(v, (int, float)):
                    entry.append(v)
                else:
                    entry.append(str(v))
            cells.append(entry)
    row_h = {}
    hidden_rows = []
    for r, d in ws.row_dimensions.items():
        if d.ht is not None:
            row_h[r] = d.ht
        if d.hidden:
            hidden_rows.append(r)
    dv = []
    for d in ws.data_validations.dataValidation:
        dv.append({'type': d.type, 'op': d.operator, 'f1': d.formula1, 'f2': d.formula2, 'sqref': str(d.sqref).split(),
                   'blank': bool(d.allow_blank), 'err': d.error, 'errTitle': d.errorTitle, 'prompt': d.prompt})
    af = None
    if ws.auto_filter.ref:
        af = {'ref': ws.auto_filter.ref, 'cols': []}
        for fc in ws.auto_filter.filterColumn:
            af['cols'].append({'id': fc.colId, 'vals': list(fc.filters.filter) if fc.filters else None})
    pa = ws.print_area
    if pa:
        pa = pa.split('!')[-1].replace('$', '')
    sheet = {
        'rowStyle': dflt.pop('rowStyle'),
        'name': ws.title, 'dim': [max_r, max_c], 'rtl': bool(ws.sheet_view.rightToLeft),
        'zoom': ws.sheet_view.zoomScale, 'freeze': dflt.pop('freeze'), 'grid': ws.sheet_view.showGridLines is not False,
        'cells': cells, 'rowH': row_h, 'hiddenRows': hidden_rows, 'cols': cols_raw, 'dflt': dflt,
        'merges': [str(m) for m in ws.merged_cells.ranges], 'cf': cf_rules(ws), 'dv': dv, 'filter': af,
        'printArea': pa, 'page': page, 'rowBreaks': [b.id for b in ws.row_breaks.brk],
        'colBreaks': [b.id for b in ws.col_breaks.brk], 'footer': footer,
        'printTitleRows': ws.print_title_rows, 'drawings': drawings_for(path, si),
    }
    model['sheets'].append(sheet)
    cached[ws.title] = cache

# Do not ship third-party logos: drop the SAMA image (image2.png); keep the plain rule (image1.png)
for s in model['sheets']:
    s['drawings'] = [d for d in s['drawings'] if not (d['kind'] == 'image' and d['src'] == 'image2.png')]

with open(OUT, 'w', encoding='utf-8') as fh:
    json.dump(model, fh, ensure_ascii=False, separators=(',', ':'))
if CACHED_OUT:
    with open(CACHED_OUT, 'w', encoding='utf-8') as fh:
        json.dump(cached, fh, ensure_ascii=False, default=str)
print('sheets', len(model['sheets']), 'styles', len(styles), 'templates', len(templates),
      'cells', sum(len(s['cells']) for s in model['sheets']),
      'formulas', sum(1 for s in model['sheets'] for c in s['cells'] if len(c) > 3 and isinstance(c[3], dict) and 't' in c[3]))
