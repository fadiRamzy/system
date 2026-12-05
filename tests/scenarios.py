#!/usr/bin/env python3
"""Generate synthetic input scenarios, recalculate them in LibreOffice (an
independent spreadsheet engine), and store the reference results.

Usage:
  python3 -I tests/scenarios.py <workbook.xlsx> <inputs.json> <outdir> [count]

Writes <outdir>/scenario_NN.json = {"inputs": {sheet: {addr: value}},
                                    "ref":    {sheet: {addr: value}}}
No real business data is involved: every value is synthetic.
"""
import json, os, random, re, shutil, subprocess, sys, tempfile
import openpyxl
from openpyxl.utils import column_index_from_string, get_column_letter

SRC, INPUTS, OUT = sys.argv[1], sys.argv[2], sys.argv[3]
COUNT = int(sys.argv[4]) if len(sys.argv) > 4 else 12
os.makedirs(OUT, exist_ok=True)
inputs = json.load(open(INPUTS, encoding='utf-8'))
TECH = 'الدراسة الفنية1'
NATS = ['سعودي', 'مصري', 'هندي', 'باكستاني', 'سوداني']


def split(addr):
    m = re.match(r'([A-Z]+)(\d+)$', addr)
    return column_index_from_string(m.group(1)), int(m.group(2))


def is_nat_cell(sheet, addr):
    if sheet != TECH:
        return False
    c, r = split(addr)
    return c == 5 and (1651 <= r <= 1700 or 1806 <= r <= 1855 or 1798 <= r <= 1802)


KINDS = ['dense_positive', 'dense_mixed', 'sparse', 'zeros', 'negatives', 'fractions',
         'small_ints', 'large', 'text_injection', 'realistic', 'realistic_sparse', 'decimals']


def gen_value(kind, rnd, orig):
    if kind == 'dense_positive':
        return round(rnd.uniform(0, 100000), 2) if rnd.random() < 0.8 else orig
    if kind == 'dense_mixed':
        return rnd.choice([round(rnd.uniform(-50000, 150000), 3), rnd.randint(0, 500), orig, None])
    if kind == 'sparse':
        return rnd.randint(1, 20000) if rnd.random() < 0.1 else orig
    if kind == 'zeros':
        return 0 if orig is None or isinstance(orig, (int, float)) else orig
    if kind == 'negatives':
        return -rnd.randint(1, 90000) if rnd.random() < 0.6 else orig
    if kind == 'fractions':
        return round(rnd.random(), 4) if rnd.random() < 0.7 else orig
    if kind == 'small_ints':
        return rnd.randint(0, 3) if rnd.random() < 0.7 else orig
    if kind == 'large':
        return rnd.choice([1e9, 123456789.123, 9.87e11, 5e6]) if rnd.random() < 0.5 else orig
    if kind == 'decimals':
        return round(rnd.uniform(0, 999), 6) if rnd.random() < 0.6 else orig
    return orig


def build(i):
    rnd = random.Random(1000 + i)
    kind = KINDS[i % len(KINDS)]
    sc = {}
    for sheet, cells in inputs.items():
        d = {}
        for addr, orig in cells.items():
            if is_nat_cell(sheet, addr):
                if rnd.random() < 0.85:
                    d[addr] = rnd.choice(NATS)
                continue
            if isinstance(orig, str):
                # labels stay, except occasional text injection into numeric paths
                continue
            if kind == 'text_injection':
                v = rnd.choice(['abc', None, rnd.randint(1, 900), 'نص']) if rnd.random() < 0.05 else (rnd.randint(1, 5000) if rnd.random() < 0.5 else orig)
            elif kind.startswith('realistic'):
                p = 0.35 if kind == 'realistic' else 0.08
                if orig is None and rnd.random() < p:
                    v = rnd.choice([rnd.randint(1, 50), rnd.randint(100, 9000), rnd.randint(10000, 2000000), round(rnd.uniform(0, 1), 2)])
                else:
                    v = orig
            else:
                v = gen_value(kind, rnd, orig)
            if v != orig:
                d[addr] = v
        sc[sheet] = d
    return kind, sc


LO_PIPE = 'lo_verify_pipe'
_desktop = None


def desktop(profile):
    """Start a headless LibreOffice and connect over UNO (full-precision values)."""
    global _desktop
    if _desktop is not None:
        return _desktop
    import time, uno
    subprocess.Popen(['soffice', '-env:UserInstallation=file://' + profile, '--headless', '--norestore', '--nologo',
                      '--accept=pipe,name=%s;urp;' % LO_PIPE], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    local = uno.getComponentContext()
    resolver = local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver', local)
    for _ in range(120):
        try:
            ctx = resolver.resolve('uno:pipe,name=%s;urp;StarOffice.ComponentContext' % LO_PIPE)
            break
        except Exception:
            time.sleep(0.5)
    smgr = ctx.ServiceManager
    _desktop = smgr.createInstanceWithContext('com.sun.star.frame.Desktop', ctx)
    return _desktop


def recalc_values(xlsx_path, formula_cells, profile, bool_candidates):
    """Load in LibreOffice, force a full recalculation, return exact values of formula cells."""
    import uno
    from com.sun.star.beans import PropertyValue
    from com.sun.star.table.CellContentType import FORMULA
    d = desktop(profile)
    pv = PropertyValue(); pv.Name = 'Hidden'; pv.Value = True
    doc = d.loadComponentFromURL(uno.systemPathToFileUrl(os.path.abspath(xlsx_path)), '_blank', 0, (pv,))
    doc.calculateAll()
    fmts = doc.getNumberFormats()
    out = {}
    for sheet, addrs in formula_cells.items():
        sh = doc.Sheets.getByName(sheet)
        cur = sh.createCursor(); cur.gotoEndOfUsedArea(False)
        ra = cur.getRangeAddress()
        data = sh.getCellRangeByPosition(0, 0, ra.EndColumn, ra.EndRow).getDataArray()
        res = {}
        for a in addrs:
            col, row = split(a)
            res[a] = data[row - 1][col - 1]
        # error cells, located in one query (FormulaResult.ERROR = 4)
        ranges = sh.queryFormulaCells(4)
        for i in range(ranges.getCount()):
            rg = ranges.getByIndex(i).getRangeAddress()
            for rr in range(rg.StartRow, rg.EndRow + 1):
                for cc in range(rg.StartColumn, rg.EndColumn + 1):
                    cell = sh.getCellByPosition(cc, rr)
                    a = get_column_letter(cc + 1) + str(rr + 1)
                    if a in res:
                        res[a] = {'err': cell.getError(), 'text': cell.getString()}
        # boolean results: numbers 0/1 carrying a logical number format
        for a in bool_candidates.get(sheet, ()):
            v = res.get(a)
            if isinstance(v, float) and v in (0.0, 1.0):
                col, row = split(a)
                cell = sh.getCellByPosition(col - 1, row - 1)
                if fmts.getByKey(cell.NumberFormat).Type & 1024:
                    res[a] = {'bool': v != 0}
        out[sheet] = res
    doc.close(True)
    return out


def make_profile():
    prof = tempfile.mkdtemp(prefix='lo_prof_')
    user = os.path.join(prof, 'user')
    os.makedirs(user)
    with open(os.path.join(user, 'registrymodifications.xcu'), 'w') as f:
        f.write('''<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry" xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse"><value>0</value></prop></item>
</oor:items>''')
    return prof


def main():
    prof = make_profile()
    base = openpyxl.load_workbook(SRC)
    # cells whose formula can return a logical value: outermost comparison, AND(), or IF without an else branch
    bool_candidates = {}
    for ws in base.worksheets:
        lst = []
        for row in ws.iter_rows():
            for c in row:
                if c.data_type == 'f':
                    f = c.value
                    if re.search(r'(?<![<>])(=|<>|<=|>=|<|>)', f[1:]) or 'AND(' in f:
                        lst.append(c.coordinate)
        bool_candidates[ws.title] = lst
    formula_cells = {ws.title: [c.coordinate for row in ws.iter_rows() for c in row if c.data_type == 'f'] for ws in base.worksheets}
    for i in range(COUNT):
        kind, sc = build(i)
        wb = openpyxl.load_workbook(SRC)
        n = 0
        for sheet, d in sc.items():
            ws = wb[sheet]
            for addr, v in list(d.items()):
                cell = ws[addr]
                if type(cell).__name__ == 'MergedCell':
                    del d[addr]  # Excel does not accept input inside a merged area
                    continue
                cell.value = v
                n += 1
        tmp = tempfile.mkdtemp(prefix='scn_')
        src = os.path.join(tmp, 'in.xlsx')
        wb.save(src)
        ref = recalc_values(src, formula_cells, prof, bool_candidates)
        path = os.path.join(OUT, 'scenario_%02d.json' % i)
        json.dump({'kind': kind, 'inputs': sc, 'ref': ref}, open(path, 'w', encoding='utf-8'), ensure_ascii=False, default=str)
        print('scenario', i, kind, 'changed inputs', n, '->', path, flush=True)
        shutil.rmtree(tmp)
    try:
        desktop(prof).terminate()
    except Exception:
        pass


main()
