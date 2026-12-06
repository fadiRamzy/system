"""End-to-end browser tests (Playwright/Chromium) against a local static server serving app/.

Usage: JADWA_PW=... python3 tests/e2e.py [base_url]   (default http://localhost:8765/)
Covers: password gate, editing -> recalculation, data validation, undo/redo, autosave,
reload + full browser restart persistence, session expiry (12 h), logout keeps data,
study management, backup export/restore, print rendering (PDF) per sheet and all sheets.
"""
import asyncio, json, os, re, shutil, sys, tempfile
from playwright.async_api import async_playwright

BASE = sys.argv[1] if len(sys.argv) > 1 else 'http://localhost:8765/'
PW = os.environ.get('JADWA_PW', '')
if not PW:
    sys.exit('set JADWA_PW to the access password')
S0 = 'الدراسة الفنية1'
fails = []


def check(cond, name):
    print(('PASS ' if cond else 'FAIL ') + name)
    if not cond:
        fails.append(name)


async def login(pg):
    await pg.goto(BASE + 'index.html')
    await pg.wait_for_selector('#gate:not([hidden]), #app:not([hidden])', timeout=60000)
    if await pg.is_visible('#gate'):
        await pg.fill('#gate-pw', PW)
        await pg.click('.gate-card button')
    await pg.wait_for_selector('#app:not([hidden])', timeout=60000)
    await pg.wait_for_function('window.__app && window.__app.ctx && window.__app.grid')


async def val(pg, sheet, addr):
    return await pg.evaluate("""([s,a]) => { const A = window.__app, wb = A.ctx.wb, si = wb.sheetIndex(s);
      const m = a.match(/([A-Z]+)(\\d+)/); let c = 0; for (const ch of m[1]) c = c*26 + ch.charCodeAt(0) - 64;
      const v = wb.get(si, +m[2], c); return v && typeof v === 'object' ? String(v.code || v) : v; }""", [sheet, addr])


async def type_into(pg, sheet, addr, text):
    await pg.evaluate("""([s,a]) => { const A = window.__app, si = A.ctx.wb.sheetIndex(s); A.showSheet(si);
      const m = a.match(/([A-Z]+)(\\d+)/); let c = 0; for (const ch of m[1]) c = c*26 + ch.charCodeAt(0) - 64;
      A.grid.select(+m[2], c); A.grid.main.focus(); }""", [sheet, addr])
    await pg.wait_for_timeout(150)
    await pg.keyboard.type(text)
    await pg.keyboard.press('Enter')
    await pg.wait_for_timeout(200)


async def main():
    udir = tempfile.mkdtemp(prefix='jadwa-e2e-')
    dl = tempfile.mkdtemp(prefix='jadwa-dl-')
    async with async_playwright() as p:
        async def launch():
            ctx = await p.chromium.launch_persistent_context(udir, viewport={'width': 1440, 'height': 900}, accept_downloads=True)
            pg = ctx.pages[0] if ctx.pages else await ctx.new_page()
            errs = []
            pg.on('pageerror', lambda e: errs.append(str(e)))
            return ctx, pg, errs

        ctx, pg, errs = await launch()
        # ---- gate
        await pg.goto(BASE + 'index.html')
        await pg.wait_for_selector('#gate-pw')
        check(not await pg.is_visible('#app'), 'app hidden before login')
        await pg.fill('#gate-pw', '0000')
        await pg.click('.gate-card button')
        await pg.wait_for_timeout(1500)
        check(await pg.is_visible('.gate-err') and not await pg.is_visible('#app'), 'wrong password rejected')
        await login(pg)
        sess = await pg.evaluate("JSON.parse(localStorage.getItem('jadwa.session.v1'))")
        check(sess and abs((sess['exp'] - sess['start']) - 43200000) < 5, 'session length is 12 h')
        n = await pg.evaluate("document.querySelectorAll('#sheet-nav button').length")
        check(n == 14, 'all 14 sheets listed')
        for i in range(14):
            await pg.evaluate(f"window.__app.showSheet({i})")
            await pg.wait_for_timeout(120)
        check(not errs, 'all sheets render without errors ' + '; '.join(errs[:3]))

        # ---- editing -> recalculation
        await type_into(pg, S0, 'AL19', '3')
        await type_into(pg, S0, 'AM19', '250')
        check(await val(pg, S0, 'AN19') == 750, 'edit inputs: AN19 = AL19*AM19 = 750')
        check(await val(pg, S0, 'AN69') == 750, 'dependent total AN69 = SUM = 750')
        # full-workbook consistency: in-app values == fresh engine built from saved inputs
        same = await pg.evaluate("""async () => { const A = window.__app; const { Workbook } = await import('./js/engine.js');
          const { parseAddr } = await import('./js/layout.js');
          const wb2 = new Workbook(A.ctx.model); const inp = A.study.inputs;
          wb2.setInputs(A.ctx.model.sheets.map((s, si) => { const m = new Map();
            for (const [a, v] of Object.entries(inp[s.name] || {})) { const p = parseAddr(a); m.set(wb2.pos(si, p.r, p.c), v === null ? undefined : v); }
            return m; })); wb2.recalc();
          let diff = 0; A.ctx.wb.vals.forEach((arr, si) => arr.forEach((v, i) => { const w = wb2.vals[si][i];
            if (!(v === w || (v && w && typeof v === 'object' && v.code === w.code))) diff++; }));
          return diff; }""")
        check(same == 0, f'in-app state equals fresh recalculation of stored inputs (diffs={same})')
        # formula cells are protected
        await type_into(pg, S0, 'AN19', '1')
        check(await val(pg, S0, 'AN19') == 750, 'formula cell cannot be overwritten')
        # data validation (whole number = 1)
        f1708 = await val(pg, S0, 'F1708')
        await type_into(pg, S0, 'F1708', '5')
        dv_alert = await pg.is_visible('#dialog:not([hidden])')
        if dv_alert:
            await pg.click('#dialog .btn')
        await pg.wait_for_timeout(200)
        check(dv_alert and await val(pg, S0, 'F1708') == f1708, 'data validation rejects invalid value')
        await pg.keyboard.press('Escape')
        # list validation options
        opts = await pg.evaluate("""() => { const A = window.__app, si = A.ctx.wb.sheetIndex('%s'), R = A.ctx.rules[si];
          const d = R.validationAt(1651, 5); return d ? R.listOptions(d) : null; }""" % S0)
        check(bool(opts) and len(opts) >= 1, f'list validation options available ({opts})')
        # undo / redo
        await pg.evaluate("window.__app.grid.main.focus()")
        await pg.keyboard.press('Control+z')
        await pg.wait_for_timeout(200)
        u = await val(pg, S0, 'AN19')
        await pg.keyboard.press('Control+y')
        await pg.wait_for_timeout(200)
        check(u in (0, None) and await val(pg, S0, 'AN19') == 750, 'undo / redo')

        # ---- three-dot menu, sidebar labels and toggle
        items = await pg.evaluate("[...document.querySelectorAll('#study-menu button')].map(b => b.textContent.trim())")
        check(items == ['دراسة جديدة', 'حذف الدراسة'], f'study menu has only new/delete ({items})')
        labels = await pg.evaluate("[...document.querySelectorAll('#sheet-nav button')].map(b => b.textContent.trim())")
        check(len(labels) == 14 and not any(re.search(r'[0-9٠-٩]', l) for l in labels), f'sidebar labels have no numbers ({labels[:3]})')
        check('الدراسة الفنية' in labels and 'النسب والمؤشرات' in labels, 'sidebar labels keep their names')
        w0 = await pg.evaluate("document.querySelector('.sheets').getBoundingClientRect().width")
        await pg.click('#nav-toggle')
        await pg.wait_for_timeout(200)
        w1 = await pg.evaluate("document.querySelector('.sheets').getBoundingClientRect().width")
        await pg.click('#nav-toggle')
        await pg.wait_for_timeout(200)
        w2 = await pg.evaluate("document.querySelector('.sheets').getBoundingClientRect().width")
        check(w0 > 50 and w1 == 0 and abs(w2 - w0) < 1, 'sidebar hides and shows')

        # ---- built-in formulas hidden; user formulas
        await pg.evaluate("""([s]) => { const A = window.__app, si = A.ctx.wb.sheetIndex(s); A.showSheet(si); A.grid.select(19, 40); A.grid.main.focus(); }""", [S0])
        await pg.wait_for_timeout(150)
        fb = await pg.evaluate("document.getElementById('fbar-val').textContent")
        check(fb == '', f'built-in formula not shown in formula bar ({fb!r})')
        await pg.keyboard.press('F2')
        await pg.wait_for_timeout(150)
        check(await pg.is_visible('#dialog:not([hidden])') is False, 'no dialog on F2 over a built-in formula')
        await pg.keyboard.press('Escape')
        free = await pg.evaluate("""([s]) => { const A = window.__app, wb = A.ctx.wb, si = wb.sheetIndex(s), L = A.ctx.layouts[si]; const out = [];
          for (let r = 2; r < 400 && out.length < 3; r++) for (let c = 2; c < 30 && out.length < 3; c++)
            if (!wb.isFormula(si, r, c) && !L.covered(r, c) && wb.get(si, r, c) === undefined && !A.ctx.rules[si].validationAt(r, c)) out.push([r, c]);
          return out; }""", [S0])
        def a1(rc):
            c = rc[1]; n = ''
            while c: c, m = divmod(c - 1, 26); n = chr(65 + m) + n
            return n + str(rc[0])
        X, Y = a1(free[0]), a1(free[1])
        await type_into(pg, S0, X, '10')
        await type_into(pg, S0, Y, '=' + X + '*2+SUM(AL19:AM19)')
        check(await val(pg, S0, Y) == 273, f'user formula calculates ({await val(pg, S0, Y)})')
        await type_into(pg, S0, X, '20')
        check(await val(pg, S0, Y) == 293, 'user formula recalculates when inputs change')
        shown = await pg.evaluate("([s,a]) => { const A = window.__app, wb = A.ctx.wb, si = wb.sheetIndex(s); A.showSheet(si); const [r,c]=a; A.grid.select(r,c); return document.getElementById('fbar-val').textContent; }", [S0, free[1]])
        check(shown == '=' + X + '*2+SUM(AL19:AM19)', f'user formula visible in formula bar ({shown})')
        await type_into(pg, S0, Y, '=' + X + '*3')
        check(await val(pg, S0, Y) == 60, 'user formula can be edited')
        for f, exp in [('=IF(' + X + '>5,"a","b")', 'a'), ('=ROUND(2.675,2)', 2.68), ('=IFERROR(1/0,7)', 7), ('=COUNTIF(' + X + ':' + X + ',">10")', 1), ('=1/0', '#DIV/0!'), ('=NOPE(1)', '#NAME?')]:
            await type_into(pg, S0, Y, f)
            got = await val(pg, S0, Y)
            check(got == exp, f'{f} -> {got}')
        await type_into(pg, S0, Y, '=' + Y)
        circ = await pg.is_visible('#dialog:not([hidden])')
        if circ: await pg.click('#dialog .btn')
        await pg.keyboard.press('Escape')
        check(circ, 'circular reference rejected')
        await type_into(pg, S0, Y, '=1+')
        bad = await pg.evaluate("document.getElementById('status-msg') ? document.getElementById('status-msg').textContent : ''")
        await pg.keyboard.press('Escape')
        # user formula feeding a built-in calculation
        await type_into(pg, S0, 'AL19', '=2+2')
        check(await val(pg, S0, 'AN19') == 1000, 'built-in cell recalculates from a user formula input')
        await pg.evaluate("window.__app.grid.select(19, 38); window.__app.grid.main.focus()")
        await pg.keyboard.press('Delete')
        await pg.wait_for_timeout(200)
        check(await val(pg, S0, 'AL19') in (0, None) and await val(pg, S0, 'AN19') in (0, None), 'deleting a user formula removes it')
        await type_into(pg, S0, 'AL19', '3')
        check(await val(pg, S0, 'AN19') == 750, 'built-in value restored')
        await type_into(pg, S0, Y, '=' + X + '+1')
        await pg.wait_for_timeout(1200)
        await pg.reload(); await login(pg)
        check(await val(pg, S0, Y) == 21, 'user formula persists after reload')
        await pg.evaluate("([s,a]) => { const A = window.__app, si = A.ctx.wb.sheetIndex(s); A.showSheet(si); A.grid.select(a[0][0], a[0][1]); A.grid.main.focus(); }", [S0, [free[0]]])
        for rc in (free[0], free[1]):
            await pg.evaluate("([r,c]) => { window.__app.grid.select(r, c); window.__app.grid.main.focus(); }", rc)
            await pg.keyboard.press('Delete')
        await pg.wait_for_timeout(300)
        check(await val(pg, S0, Y) in (0, None), 'cleanup')

        # ---- charts: both workbook charts render live as 3D clustered cylinders and follow the data
        names = await pg.evaluate("window.__app.ctx.model.sheets.map(s => s.name)")
        for si, label in ((9, 'جدول التمويل'), (3, 'مسودة التسليم')):
            await pg.evaluate(f"window.__app.showSheet({si})")
            await pg.wait_for_timeout(400)
            cnt = await pg.evaluate("document.querySelectorAll('.pane-main .drw svg').length")
            check(cnt == 1, f'chart present on sheet {label}')
        await pg.evaluate("window.__app.showSheet(9)")
        await pg.wait_for_timeout(400)
        svg0 = await pg.evaluate("document.querySelector('.pane-main .drw svg').outerHTML")
        check('linearGradient' in svg0 and '<legend' not in svg0 and svg0.count('<ellipse') == 0, 'chart is empty of bars before data (no legend)')
        await type_into(pg, names[2], 'B16', '100000')
        await pg.evaluate("window.__app.showSheet(9)")
        await pg.wait_for_timeout(400)
        svg1 = await pg.evaluate("document.querySelector('.pane-main .drw svg').outerHTML")
        b5 = await val(pg, names[9], 'B5')
        check(svg1 != svg0 and svg1.count('<ellipse') >= 1 and isinstance(b5, (int, float)) and b5 > 0, f'chart updates with data (B5={b5}, cylinders={svg1.count("<ellipse")})')
        await pg.evaluate("([s]) => { const A = window.__app; A.showSheet(2); A.grid.select(16, 2); A.grid.main.focus(); }", [names[2]])
        await pg.keyboard.press('Delete')
        await pg.wait_for_timeout(300)
        check(await val(pg, names[9], 'B5') in (0, None), 'chart input cleaned up')

        # ---- autosave -> reload
        await pg.wait_for_timeout(1200)
        await pg.reload()
        await login(pg)
        check(await pg.is_visible('#app') and await val(pg, S0, 'AN19') == 750, 'data + session survive reload')
        await ctx.close()

        # ---- full browser restart
        ctx, pg, errs = await launch()
        await pg.goto(BASE + 'index.html')
        await pg.wait_for_selector('#app:not([hidden])', timeout=60000)
        await pg.wait_for_function('window.__app && window.__app.grid')
        check(await val(pg, S0, 'AN19') == 750, 'data + session survive browser restart')

        # ---- logout keeps data
        await pg.click('#logout-btn')
        await pg.wait_for_selector('#gate:not([hidden])')
        check(await pg.evaluate("localStorage.getItem('jadwa.session.v1')") is None, 'logout ends session')
        await login(pg)
        check(await val(pg, S0, 'AN19') == 750, 'logout keeps saved data')

        # ---- session expiry
        await pg.evaluate("""() => { const s = JSON.parse(localStorage.getItem('jadwa.session.v1'));
          s.exp = Date.now() - 1000; s.start = s.exp - 43200000; localStorage.setItem('jadwa.session.v1', JSON.stringify(s)); }""")
        await pg.wait_for_selector('#gate:not([hidden])', timeout=20000)
        check(True, 'expired session locks the app automatically')
        await pg.reload()
        await pg.wait_for_selector('#gate:not([hidden])')
        check(not await pg.is_visible('#app'), 'expired session requires password after reload')
        await login(pg)
        check(await val(pg, S0, 'AN19') == 750, 'expiry keeps saved data')
        tampered = await pg.evaluate("""() => { const s = JSON.parse(localStorage.getItem('jadwa.session.v1'));
          s.exp = Date.now() + 999 * 3600e3; localStorage.setItem('jadwa.session.v1', JSON.stringify(s)); return 1; }""")
        await pg.reload()
        await pg.wait_for_selector('#gate:not([hidden]), #app:not([hidden])')
        check(await pg.is_visible('#gate'), 'session longer than 12 h is rejected')
        await login(pg)

        # ---- backup export / restore
        async with pg.expect_download() as d:
            await pg.evaluate("window.__app.exportBackup()")
        f = await (await d.value).path()
        bk = json.load(open(f, encoding='utf-8'))
        check(bk.get('format') == 'jadwa-backup' and len(bk['studies']) >= 1 and bk.get('checksum'), 'backup exported with checksum')
        await type_into(pg, S0, 'AM19', '100')
        check(await val(pg, S0, 'AN19') == 300, 'changed after backup')
        await pg.set_input_files('#file-backup', f)
        await pg.wait_for_selector('#dialog:not([hidden])')
        await pg.click('#dialog .btn-primary')
        await pg.wait_for_timeout(1500)
        check(await val(pg, S0, 'AN19') == 750, 'backup restored')
        bad = os.path.join(dl, 'bad.json')
        bk2 = dict(bk); bk2['studies'] = json.loads(json.dumps(bk['studies'])); bk2['studies'][0]['name'] = 'x'
        json.dump(bk2, open(bad, 'w', encoding='utf-8'))
        await pg.set_input_files('#file-backup', bad)
        await pg.wait_for_selector('#dialog:not([hidden])')
        txt = await pg.inner_text('#dialog')
        check('تالف' in txt, 'tampered backup rejected by checksum')
        await pg.click('#dialog .btn')

        # ---- study management: new study is independent
        n0 = await pg.evaluate("window.__app.studies.length")
        await pg.evaluate("""async () => { const A = window.__app; await A.flushSave(); const st = await import('./js/storage.js');
          const s = st.newStudy('اختبار'); await A.persistNew(s); await A.switchStudy(s.id); }""")
        check(await val(pg, S0, 'AN19') == 0 and await pg.evaluate("window.__app.studies.length") == n0 + 1, 'new study starts from template')

        # ---- offline: reload with the network cut uses the cached app; data still there
        await pg.wait_for_function("navigator.serviceWorker && navigator.serviceWorker.controller !== null", timeout=30000)
        await ctx.set_offline(True)
        await pg.reload()
        await pg.wait_for_selector('#app:not([hidden])', timeout=60000)
        await pg.wait_for_function('window.__app && window.__app.grid')
        await type_into(pg, S0, 'AL19', '3')
        await type_into(pg, S0, 'AM19', '10')
        check(await val(pg, S0, 'AN19') == 30, 'offline reload: app loads from cache and recalculates')
        await ctx.set_offline(False)

        # ---- printing: dialog -> print DOM -> window.print()
        await pg.evaluate("() => { window.print = () => { window.__printed = document.querySelectorAll('#print-root .ppage').length; }; }")
        await pg.click('#print-btn')
        await pg.wait_for_selector('#dialog:not([hidden])')
        await pg.check('[name=pr-what][value=all]')
        cnt = int(re.search(r'\d+', await pg.inner_text('#pr-count')).group())
        await pg.click('#dialog .btn-primary')
        await pg.wait_for_function('window.__printed !== undefined', timeout=120000)
        printed = await pg.evaluate('window.__printed')
        check(printed == cnt and cnt > 0, f'print-all renders {printed} pages (dialog says {cnt})')
        # actual PDF output per sheet (Chromium print engine): page count, paper size, no app chrome
        sizes = {'A4': (595, 842), 'A3': (842, 1191), 'letter': (612, 792)}
        import pypdf
        for si in range(14):
            info = await pg.evaluate("""async (si) => { const P = await import('./js/print.js'); const A = window.__app;
              const n = P.printSheets(A.ctx, [si], {}); const ps = P.pageSetup(A.ctx.model.sheets[si], {});
              return [n, ps.orient, ps.paper]; }""", si)
            await pg.emulate_media(media='print')
            out = os.path.join(dl, f'sheet{si}.pdf')
            await pg.pdf(path=out, prefer_css_page_size=True, print_background=True)
            await pg.emulate_media(media='screen')
            r = pypdf.PdfReader(out)
            w, h = (round(float(x)) for x in r.pages[0].mediabox[2:])
            land = w > h
            txt = ''.join((p.extract_text() or '') for p in r.pages[:3])
            check(len(r.pages) == info[0] and land == (info[1] == 'landscape') and 'خروج' not in txt and 'طباعة' not in txt,
                  f'sheet {si} PDF: {len(r.pages)} pages (expected {info[0]}), {w}x{h} {info[1]}')
        await ctx.close()
    shutil.rmtree(udir, ignore_errors=True)
    print('\n%d failures' % len(fails))
    sys.exit(1 if fails else 0)

asyncio.run(main())
