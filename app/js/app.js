import { Workbook, isErr, textToNumber, numToText } from './engine.js';
import { SheetLayout, colName, parseAddr, buildStyleCss } from './layout.js';
import { SheetRules } from './cf.js';
import { Grid, isEditable } from './grid.js';
import { compileUser } from './userformula.js';
import { isDateFormat, isPercentFormat, serialToDate, dateToSerial, formatGeneral } from './format.js';
import * as store from './storage.js';
import { checkPassword, startSession, currentSession, endSession } from './auth.js';
import { readWorkbookValues } from './xlsx-import.js';
import { printSheets, countPages } from './print.js';

const $ = (id) => document.getElementById(id);
const ZOOMS = [0.5, 0.6, 0.7, 0.8, 0.9, 1, 1.1, 1.25, 1.5, 1.75, 2];

const App = {
  ctx: null, grid: null, study: null, studies: [], si: 0,
  views: new Map(), undoStack: [], redoStack: [],
  saveTimer: 0, dirty: false, sessionTimer: 0,

  // ------------------------------------------------------------ boot
  async boot() {
    if (currentSession()) await this.enter();
    else this.showGate();
  },
  showGate() {
    $('app').hidden = true;
    $('gate').hidden = false;
    const form = $('gate').querySelector('form');
    const pw = $('gate-pw');
    pw.value = '';
    $('gate').querySelector('.gate-err').hidden = true;
    setTimeout(() => pw.focus(), 30);
    form.onsubmit = async (e) => {
      e.preventDefault();
      const btn = form.querySelector('button');
      btn.disabled = true;
      const ok = await checkPassword(pw.value);
      btn.disabled = false;
      if (!ok) { $('gate').querySelector('.gate-err').hidden = false; pw.select(); return; }
      startSession();
      $('gate').hidden = true;
      await this.enter();
    };
  },
  async enter() {
    $('gate').hidden = true;
    if (!this.ctx) {
      $('loading').hidden = false;
      try { await this.loadModel(); await this.loadStudies(); }
      catch (e) { $('loading').hidden = true; this.alert('خطأ', 'تعذر تحميل التطبيق: ' + e.message); throw e; }
      $('loading').hidden = true;
      this.bindUi();
    }
    $('app').hidden = false;
    this.showSheet(this.si, true);
    clearInterval(this.sessionTimer);
    this.sessionTimer = setInterval(() => { if (!currentSession()) this.lock(); }, 15000);
    store.requestPersistence();
  },
  async lock() {
    clearInterval(this.sessionTimer);
    this.grid && this.grid.commitEditor();
    await this.flushSave();
    endSession(); // saved data is kept
    this.showGate();
  },

  async loadModel() {
    const res = await fetch('model.json', { cache: 'no-cache' });
    if (!res.ok) throw new Error('model ' + res.status);
    const model = await res.json();
    const wb = new Workbook(model);
    const layouts = model.sheets.map((s, i) => new SheetLayout(s, i));
    const rules = model.sheets.map((s, i) => new SheetRules(wb, i, s));
    this.ctx = { model, wb, layouts, rules };
    const tag = document.createElement('style');
    tag.textContent = buildStyleCss(model.styles, '');
    document.head.appendChild(tag);
    this.grid = new Grid($('grid'), this);
  },

  // ------------------------------------------------------------ studies
  async loadStudies() {
    try {
      this.studies = await store.listStudies();
      if (!this.studies.length) {
        const s = store.newStudy('دراسة 1');
        await store.putStudy(s);
        this.studies = [s];
      }
      const cur = await store.getMeta('current');
      this.study = this.studies.find(s => s.id === cur) || this.studies[0];
      const si = await store.getMeta('sheet');
      this.si = typeof si === 'number' && si < this.ctx.model.sheets.length ? si : 0;
    } catch (e) {
      // storage unavailable: work in memory and warn
      this.studies = [store.newStudy('دراسة 1')];
      this.study = this.studies[0];
      this.storageBroken = true;
      this.setSave('err', 'التخزين المحلي غير متاح');
    }
    this.applyStudy();
    this.renderStudySelect();
  },
  applyStudy() {
    const { wb, model, layouts, rules } = this.ctx;
    const inputs = model.sheets.map(() => new Map());
    wb.clearAllUserFormulas();
    for (const [sheet, cells] of Object.entries(this.study.inputs || {})) {
      let si;
      try { si = wb.sheetIndex(sheet); } catch (e) { continue; }
      for (const [addr, v] of Object.entries(cells)) {
        const p = parseAddr(addr);
        if (!p || wb.isFormula(si, p.r, p.c)) continue;
        if (typeof v === 'string' && v[0] === '=') {   // user-defined formula
          const comp = this._compileUser(si, v);
          if (comp) wb.setUserFormula(si, p.r, p.c, comp);
          continue;
        }
        inputs[si].set(wb.pos(si, p.r, p.c), v === null ? undefined : v);
      }
    }
    wb.setInputs(inputs);
    wb.recalc();
    if (wb.cyclic.length) {   // a stored formula set that is circular is dropped rather than shown as zeros
      wb.clearAllUserFormulas(); wb.setInputs(inputs); wb.recalc();
    }
    rules.forEach(r => r.invalidate());
    layouts.forEach((L, si) => this.applyFilters(si, false));
    this.undoStack = []; this.redoStack = [];
    this.updateUndo();
  },
  renderStudySelect() {
    const sel = $('study-select');
    sel.innerHTML = '';
    for (const s of this.studies) {
      const o = document.createElement('option');
      o.value = s.id; o.textContent = s.name;
      if (s.id === this.study.id) o.selected = true;
      sel.appendChild(o);
    }
  },
  async switchStudy(id) {
    await this.flushSave();
    this.study = this.studies.find(s => s.id === id) || this.study;
    this.views.clear();
    this.applyStudy();
    this.renderStudySelect();
    this.showSheet(this.si, true);
    this.saveMeta();
  },
  saveMeta() {
    if (this.storageBroken) return;
    store.setMeta('current', this.study.id).catch(() => {});
    store.setMeta('sheet', this.si).catch(() => {});
  },

  // ------------------------------------------------------------ saving
  scheduleSave() {
    this.dirty = true;
    this.setSave('busy', 'جارٍ الحفظ…');
    clearTimeout(this.saveTimer);
    this.saveTimer = setTimeout(() => this.flushSave(), 350);
  },
  async flushSave() {
    clearTimeout(this.saveTimer);
    if (!this.dirty || this.storageBroken) return;
    this.dirty = false;
    this.study.updated = new Date().toISOString();
    try {
      await store.putStudy(this.study);
      this.setSave('ok', 'محفوظ');
    } catch (e) {
      this.dirty = true;
      this.setSave('err', 'تعذر الحفظ');
      this.status('تعذر حفظ البيانات محلياً — صدّر نسخة احتياطية', true);
    }
  },
  setSave(kind, text) {
    const el = $('save-state');
    el.textContent = text;
    el.classList.toggle('err', kind === 'err');
  },

  // ------------------------------------------------------------ UI wiring
  bindUi() {
    const nav = $('sheet-nav');
    nav.innerHTML = '';
    this.ctx.model.sheets.forEach((s, i) => {
      const b = document.createElement('button');
      b.innerHTML = `<span class="t"></span>`;
      b.querySelector('.t').textContent = navLabel(s.name);
      b.title = navLabel(s.name);
      b.onclick = () => this.showSheet(i);
      nav.appendChild(b);
    });
    const setNav = (hidden) => {
      document.querySelector('.body').classList.toggle('nav-hidden', hidden);
      const t = $('nav-toggle'), label = hidden ? 'إظهار القائمة' : 'إخفاء القائمة';
      t.title = label; t.setAttribute('aria-label', label); t.setAttribute('aria-expanded', String(!hidden));
      try { localStorage.setItem('jadwa.nav.hidden', hidden ? '1' : '0'); } catch (e) { /* storage unavailable */ }
    };
    let navHidden = false;
    try { navHidden = localStorage.getItem('jadwa.nav.hidden') === '1'; } catch (e) { /* storage unavailable */ }
    setNav(navHidden);
    $('nav-toggle').onclick = () => setNav(!document.querySelector('.body').classList.contains('nav-hidden'));
    $('study-select').onchange = (e) => this.switchStudy(e.target.value);
    const menu = $('study-menu');
    $('study-menu-btn').onclick = (e) => { e.stopPropagation(); menu.hidden = !menu.hidden; };
    document.addEventListener('click', (e) => { if (!e.target.closest('.menu-wrap')) menu.hidden = true; });
    menu.onclick = (e) => {
      const act = e.target.dataset.act;
      if (!act) return;
      menu.hidden = true;
      ({ new: () => this.newStudy(), dup: () => this.duplicateStudy(), rename: () => this.renameStudy(), delete: () => this.deleteStudy(),
        import: () => $('file-xlsx').click(), backup: () => this.exportBackup(), restore: () => $('file-backup').click() })[act]();
    };
    $('file-xlsx').onchange = (e) => { const f = e.target.files[0]; e.target.value = ''; if (f) this.importXlsx(f); };
    $('file-backup').onchange = (e) => { const f = e.target.files[0]; e.target.value = ''; if (f) this.restoreBackup(f); };
    $('print-btn').onclick = () => this.openPrint();
    $('logout-btn').onclick = () => this.lock();
    $('undo-btn').onclick = () => this.undo();
    $('redo-btn').onclick = () => this.redo();
    $('zoom-in').onclick = () => this.stepZoom(1);
    $('zoom-out').onclick = () => this.stepZoom(-1);
    window.addEventListener('pagehide', () => this.flushSave());
    document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'hidden') this.flushSave(); });
    window.addEventListener('beforeunload', (e) => { if (this.dirty) { this.flushSave(); e.preventDefault(); e.returnValue = ''; } });
    window.addEventListener('afterprint', () => { $('print-root').innerHTML = ''; });
  },

  showSheet(si, force) {
    if (si === this.si && !force && this.grid.si === si) return;
    this.grid.saveView();
    this.si = si;
    [...$('sheet-nav').children].forEach((b, i) => b.classList.toggle('on', i === si));
    const nb = $('sheet-nav').children[si];
    if (nb) nb.scrollIntoView({ block: 'nearest', inline: 'nearest' });
    this.grid.show(si);
    $('zoom-val').textContent = Math.round(this.grid.zoom * 100) + '%';
    this.saveMeta();
  },
  viewState(si, v) {
    if (v) { this.views.set(si, v); return; }
    if (!this.views.has(si)) {
      const z = this.ctx.model.sheets[si].zoom;
      return { zoom: z ? Math.max(0.5, Math.min(1, z / 100)) : 1 };
    }
    return this.views.get(si);
  },
  stepZoom(d) {
    const z = this.grid.zoom;
    let i = ZOOMS.findIndex(x => x >= z - 1e-9);
    if (i < 0) i = ZOOMS.length - 1;
    if (ZOOMS[i] > z + 1e-9 && d > 0) i--;
    i = Math.max(0, Math.min(ZOOMS.length - 1, i + d));
    this.grid.setZoom(ZOOMS[i]);
    $('zoom-val').textContent = Math.round(ZOOMS[i] * 100) + '%';
  },

  onSelect(sel) {
    const { wb } = this.ctx;
    const si = this.si, r = sel.r, c = sel.c;
    $('fbar-addr').textContent = colName(c) + r;
    const el = $('fbar-val');
    // built-in formulas are never shown; only user-entered formulas and plain values are
    if (wb.isFormula(si, r, c)) { el.textContent = ''; el.classList.remove('f'); }
    else {
      const uf = wb.userFormulaText(si, r, c);
      el.textContent = uf !== null ? uf : this.rawInput(si, r, c);
      el.classList.toggle('f', uf !== null);
    }
    // quick sum of a multi-cell selection
    const r1 = Math.min(sel.r, sel.r2), r2 = Math.max(sel.r, sel.r2), c1 = Math.min(sel.c, sel.c2), c2 = Math.max(sel.c, sel.c2);
    let sum = 0, n = 0, cnt = 0;
    if (r1 !== r2 || c1 !== c2) {
      for (let rr = r1; rr <= r2 && cnt < 200000; rr++) for (let cc = c1; cc <= c2; cc++, cnt++) {
        const v = wb.get(si, rr, cc);
        if (typeof v === 'number') { sum += v; n++; }
      }
    }
    $('status-sum').textContent = n ? `${formatGeneral(sum)} :المجموع   ${n} :العدد` : '';
  },

  // ------------------------------------------------------------ editing
  styleOf(si, r, c) {
    const { wb, model } = this.ctx;
    return model.styles[wb.styleId(si, r, c)] || {};
  },
  rawInput(si, r, c) {
    const uf = this.ctx.wb.userFormulaText(si, r, c);
    if (uf !== null) return uf;
    const v = this.ctx.wb.get(si, r, c);
    if (v === undefined || v === null) return '';
    if (isErr(v)) return v.code;
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    if (typeof v === 'number') {
      const st = this.styleOf(si, r, c);
      if (isPercentFormat(st.nf)) return numToText(v * 100) + '%';
      if (isDateFormat(st.nf)) { const d = serialToDate(v); return `${d.getUTCFullYear()}/${String(d.getUTCMonth() + 1).padStart(2, '0')}/${String(d.getUTCDate()).padStart(2, '0')}`; }
      return numToText(v);
    }
    return v;
  },
  // Convert typed text to a cell value the way Excel does on entry.
  parseInput(si, r, c, raw) {
    const st = this.styleOf(si, r, c);
    const t = raw.trim();
    if (raw === '' || t === '') return { v: undefined };
    if (t[0] === '=') {
      try { compileUser(t, si, this.ctx.wb); } catch (e) { return { error: 'صيغة غير صالحة: ' + (e.message || '') }; }
      return { v: t, formula: true };
    }
    if (/^(true|false)$/i.test(t)) return { v: t.toUpperCase() === 'TRUE' };
    if (isDateFormat(st.nf)) {
      let m = /^(\d{4})[/\-.](\d{1,2})[/\-.](\d{1,2})$/.exec(t);
      if (m) return { v: dateToSerial(+m[1], +m[2], +m[3]) };
      m = /^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{4})$/.exec(t);
      if (m) return { v: dateToSerial(+m[3], +m[2], +m[1]) };
    }
    const n = textToNumber(t.replace(/[٠-٩]/g, d => String('٠١٢٣٤٥٦٧٨٩'.indexOf(d))).replace(/٫/g, '.').replace(/٬/g, ','));
    if (n !== null) {
      if (isPercentFormat(st.nf) && !t.includes('%') && Math.abs(n) >= 1) return { v: n / 100 };
      return { v: n };
    }
    return { v: raw };
  },
  // Write a value into the study + engine (no recalc). Returns previous value.
  _compileUser(si, text) {
    try { return compileUser(text, si, this.ctx.wb); } catch (e) { return null; }
  },
  _put(si, r, c, v) {
    const { wb } = this.ctx;
    const ufBefore = wb.userFormulaText(si, r, c);
    const before = ufBefore !== null ? ufBefore : wb.get(si, r, c);
    if (typeof v === 'string' && v[0] === '=') {
      const comp = this._compileUser(si, v);
      if (comp) {
        wb.setUserFormula(si, r, c, comp);
        const sh = this.ctx.model.sheets[si].name;
        this.study.inputs[sh] = this.study.inputs[sh] || {};
        this.study.inputs[sh][colName(c) + r] = comp.text;
        return before;
      }
    }
    wb.clearUserFormula(si, r, c);
    wb.setInput(si, r, c, v);
    const sheet = this.ctx.model.sheets[si].name;
    const addr = colName(c) + r;
    const base = wb.base[si][wb.pos(si, r, c)];
    this.study.inputs[sheet] = this.study.inputs[sheet] || {};
    const same = (base === v) || ((base === undefined || base === null) && (v === undefined || v === null));
    if (same) delete this.study.inputs[sheet][addr];
    else this.study.inputs[sheet][addr] = v === undefined ? null : v;
    return before;
  },
  _afterChange() {
    const { wb, rules } = this.ctx;
    wb.recalc();
    rules.forEach(r => r.invalidate());
    this.ctx.layouts.forEach((L, si) => this.applyFilters(si, false));
    this.grid._sizePanes();
    this.grid.refresh();
    this.onSelect(this.grid.sel);
    this.scheduleSave();
    this.updateUndo();
  },
  commitEdit(si, r, c, raw) {
    const p = this.parseInput(si, r, c, raw);
    if (p.error) { this.status(p.error, true); return false; }
    const rules = this.ctx.rules[si];
    const dv = rules.validationAt(r, c);
    if (!p.formula && dv && rules.check(dv, p.v)) {
      this._pendingDialog = this.alert('قيمة غير صالحة', dv.err || 'القيمة المدخلة لا تطابق قيود التحقق المحددة لهذه الخلية.');
      return false;
    }
    const wb0 = this.ctx.wb;
    const uf = wb0.userFormulaText(si, r, c);
    if (p.formula ? uf === compileUser(p.v, si, wb0).text : (uf === null && wb0.get(si, r, c) === p.v)) return true;
    const before = this._put(si, r, c, p.v);
    if (p.formula) {
      wb0.recalc();
      if (wb0.cyclic.length) {
        this._put(si, r, c, before); wb0.recalc();
        this._pendingDialog = this.alert('مرجع دائري', 'لا يمكن إدخال هذه الصيغة لأنها تشير إلى نفسها بشكل مباشر أو غير مباشر.');
        return false;
      }
    }
    this.undoStack.push({ si, changes: [{ r, c, before, after: p.v }] });
    this.redoStack = [];
    this._afterChange();
    this.status('');
    return true;
  },
  clearRange(si, g) {
    const { wb } = this.ctx;
    const changes = [];
    for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) {
      if (!isEditable(wb, this.ctx.layouts[si], si, r, c)) continue;
      const v = wb.get(si, r, c);
      if (v === undefined && wb.userFormulaText(si, r, c) === null) continue;
      changes.push({ r, c, before: this._put(si, r, c, undefined), after: undefined });
    }
    if (!changes.length) { if (g.r1 === g.r2 && g.c1 === g.c2 && wb.isFormula(si, g.r1, g.c1)) this.flash('locked'); return; }
    this.undoStack.push({ si, changes }); this.redoStack = [];
    this._afterChange();
  },
  pasteBlock(si, r0, c0, rows) {
    const { wb } = this.ctx;
    const L = this.ctx.layouts[si];
    const changes = [];
    let skipped = 0, invalid = 0;
    let r = r0;
    for (const row of rows) {
      while (r <= L.nrows && !L.rowVisible(r)) r++;
      let c = c0;
      for (const cell of row) {
        while (c <= L.ncols && !L.colVisible(c)) c++;
        if (!isEditable(wb, L, si, r, c)) { skipped++; c++; continue; }
        const p = this.parseInput(si, r, c, cell);
        const dv = this.ctx.rules[si].validationAt(r, c);
        if (p.error || (!p.formula && dv && this.ctx.rules[si].check(dv, p.v))) { invalid++; c++; continue; }
        changes.push({ r, c, before: this._put(si, r, c, p.v), after: p.v });
        c++;
      }
      r++;
    }
    if (changes.length && wb.hasUserFormulas()) {
      wb.recalc();
      if (wb.cyclic.length) {
        for (const ch of [...changes].reverse()) this._put(si, ch.r, ch.c, ch.before);
        wb.recalc(); changes.length = 0; invalid++;
      }
    }
    if (changes.length) { this.undoStack.push({ si, changes }); this.redoStack = []; this._afterChange(); }
    if (skipped || invalid) this.status(`تم تجاوز ${skipped + invalid} خلية (صيغ أو قيم غير صالحة)`, true);
  },
  undo() { this._replay(this.undoStack, this.redoStack, 'before'); },
  redo() { this._replay(this.redoStack, this.undoStack, 'after'); },
  _replay(from, to, key) {
    const op = from.pop();
    if (!op) return;
    for (const ch of [...op.changes].reverse()) this._put(op.si, ch.r, ch.c, ch[key]);
    to.push(op);
    if (op.si !== this.si) this.showSheet(op.si);
    const ch = op.changes[0];
    this.grid.select(ch.r, ch.c);
    this._afterChange();
  },
  updateUndo() {
    $('undo-btn').disabled = !this.undoStack.length;
    $('redo-btn').disabled = !this.redoStack.length;
  },

  // ------------------------------------------------------------ filters
  filterState(si) {
    const name = this.ctx.model.sheets[si].name;
    return (this.study.filters || {})[name];
  },
  setFilter(si, c, excluded) {
    const name = this.ctx.model.sheets[si].name;
    this.study.filters = this.study.filters || {};
    const f = this.study.filters[name] = this.study.filters[name] || {};
    if (excluded.length) f[c] = excluded; else delete f[c];
    if (!Object.keys(f).length) delete this.study.filters[name];
    this.applyFilters(si, true);
    this.scheduleSave();
  },
  applyFilters(si, redraw) {
    const sheet = this.ctx.model.sheets[si], L = this.ctx.layouts[si];
    if (!sheet.filter) return;
    const F = parseRangeLocal(sheet.filter.ref);
    const st = this.filterState(si) || {};
    const active = Object.entries(st).map(([c, ex]) => [+c, new Set(ex)]);
    L.rowFiltered.fill(0);
    if (active.length) {
      for (let r = F.r1 + 1; r <= F.r2; r++) {
        for (const [c, ex] of active) {
          const look = displayText(this.ctx, si, r, c);
          if (ex.has(look.trim())) { L.rowFiltered[r] = 1; break; }
        }
      }
    }
    L.recompute();
    if (redraw && si === this.si) { this.grid._sizePanes(); this.grid.refresh(); }
  },

  // ------------------------------------------------------------ study management
  async newStudy() {
    const name = await this.prompt('دراسة جديدة', 'اسم الدراسة', `دراسة ${this.studies.length + 1}`);
    if (!name) return;
    await this.flushSave();
    const s = store.newStudy(name);
    await this.persistNew(s);
    await this.switchStudy(s.id);
  },
  async duplicateStudy() {
    const name = await this.prompt('نسخ الدراسة', 'اسم النسخة', this.study.name + ' (نسخة)');
    if (!name) return;
    await this.flushSave();
    const s = store.newStudy(name);
    s.inputs = JSON.parse(JSON.stringify(this.study.inputs));
    s.filters = JSON.parse(JSON.stringify(this.study.filters || {}));
    await this.persistNew(s);
    await this.switchStudy(s.id);
  },
  async persistNew(s) {
    this.studies.push(s);
    if (!this.storageBroken) await store.putStudy(s).catch(() => this.setSave('err', 'تعذر الحفظ'));
  },
  async renameStudy() {
    const name = await this.prompt('إعادة تسمية', 'اسم الدراسة', this.study.name);
    if (!name) return;
    this.study.name = name;
    this.renderStudySelect();
    this.scheduleSave();
  },
  async deleteStudy() {
    const ok = await this.confirm('حذف الدراسة', `سيتم حذف «${this.study.name}» من هذا المتصفح نهائياً. يُنصح بتصدير نسخة احتياطية أولاً.`, 'حذف');
    if (!ok) return;
    const id = this.study.id;
    if (!this.storageBroken) await store.deleteStudy(id);
    this.studies = this.studies.filter(s => s.id !== id);
    if (!this.studies.length) { const s = store.newStudy('دراسة 1'); await this.persistNew(s); }
    this.dirty = false;
    this.study = this.studies[0];
    await this.switchStudy(this.study.id);
  },

  // ------------------------------------------------------------ backup / import
  async exportBackup() {
    await this.flushSave();
    const studies = this.storageBroken ? this.studies : await store.listStudies();
    const text = await store.exportBackup(studies);
    const d = new Date();
    const stamp = `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}_${String(d.getHours()).padStart(2, '0')}${String(d.getMinutes()).padStart(2, '0')}`;
    download(new Blob([text], { type: 'application/json' }), `jadwa-backup_${stamp}.json`);
    this.status(`تم تصدير ${studies.length} دراسة`);
  },
  async restoreBackup(file) {
    let studies;
    try { studies = await store.parseBackup(await file.text()); }
    catch (e) { this.alert('استعادة', e.message === 'checksum' ? 'الملف تالف (فشل التحقق من سلامة البيانات).' : e.message === 'newer' ? 'النسخة الاحتياطية من إصدار أحدث.' : 'الملف ليس نسخة احتياطية صالحة.'); return; }
    const existing = new Set(this.studies.map(s => s.id));
    const clash = studies.filter(s => existing.has(s.id)).length;
    const ok = await this.confirm('استعادة نسخة احتياطية', `تحتوي النسخة على ${studies.length} دراسة` + (clash ? `، منها ${clash} موجودة وسيتم استبدالها بالنسخة المستعادة.` : '.'), 'استعادة');
    if (!ok) return;
    await this.flushSave();
    for (const s of studies) {
      if (!this.storageBroken) await store.putStudy(s);
      const i = this.studies.findIndex(x => x.id === s.id);
      if (i >= 0) this.studies[i] = s; else this.studies.push(s);
    }
    await this.switchStudy(studies[0].id);
    this.status('تمت الاستعادة');
  },
  async importXlsx(file) {
    $('loading').hidden = false;
    let data;
    try { data = await readWorkbookValues(file); }
    catch (e) { $('loading').hidden = true; this.alert('استيراد', 'تعذر قراءة الملف.'); return; }
    $('loading').hidden = true;
    const { wb, model } = this.ctx;
    const inputs = {};
    let matched = 0, n = 0;
    model.sheets.forEach((sh, si) => {
      const cells = data[sh.name];
      if (!cells) return;
      matched++;
      const L = this.ctx.layouts[si];
      const out = {};
      const seen = new Set();
      for (const [addr, v] of Object.entries(cells)) {
        const p = parseAddr(addr);
        if (!p || p.r > L.nrows + 1 || p.c > L.ncols + 1) continue;
        if (wb.isFormula(si, p.r, p.c) || L.covered(p.r, p.c) || isErr(v)) continue;
        seen.add(addr);
        const base = wb.base[si][wb.pos(si, p.r, p.c)];
        if (base !== v) { out[addr] = v; n++; }
      }
      // template constants missing from the file were cleared by the user
      for (const cell of sh.cells) {
        const [r, c, , v] = cell;
        if (v === undefined || v === null || typeof v === 'object') continue;
        const addr = colName(c) + r;
        if (!seen.has(addr) && !L.covered(r, c)) { out[addr] = null; n++; }
      }
      if (Object.keys(out).length) inputs[sh.name] = out;
    });
    if (!matched) { this.alert('استيراد', 'الملف لا يحتوي على أوراق هذا المصنف.'); return; }
    const s = store.newStudy(file.name.replace(/\.xlsx$/i, ''));
    s.inputs = inputs;
    await this.flushSave();
    await this.persistNew(s);
    await this.switchStudy(s.id);
    this.status(`تم استيراد ${n} قيمة من ${matched} ورقة`);
  },

  // ------------------------------------------------------------ printing
  async openPrint() {
    this.grid.commitEditor();
    const cur = this.ctx.model.sheets[this.si].name.trim();
    const body = `
      <div class="row"><label>النطاق</label>
        <label class="opt"><input type="radio" name="pr-what" value="one" checked> الورقة الحالية: ${escHtml(cur)}</label>
        <label class="opt"><input type="radio" name="pr-what" value="all"> كل الأوراق (${this.ctx.model.sheets.length})</label></div>
      <div class="row"><label>إعداد الصفحة</label>
        <label class="opt"><input type="radio" name="pr-fit" value="wb" checked> حسب إعداد المصنف</label>
        <label class="opt"><input type="radio" name="pr-fit" value="width"> ملاءمة عرض الصفحة</label></div>
      <p id="pr-count" style="color:var(--muted);font-size:13px"></p>`;
    const dlg = this.dialog('طباعة', body, [['طباعة', 'ok', true], ['إلغاء', 'cancel']]);
    const card = $('dialog');
    const opts = () => ({
      sheets: card.querySelector('[name=pr-what]:checked').value === 'all' ? this.ctx.model.sheets.map((s, i) => i) : [this.si],
      fitWidth: card.querySelector('[name=pr-fit]:checked').value === 'width',
    });
    const upd = () => { const o = opts(); $('pr-count').textContent = `${countPages(this.ctx, o.sheets, o)} صفحة`; };
    card.querySelectorAll('input[type=radio]').forEach(i => (i.onchange = upd));
    upd();
    const res = await dlg;
    if (res !== 'ok') return;
    const o = opts();
    $('loading').hidden = false;
    await new Promise(r => setTimeout(r, 30));
    printSheets(this.ctx, o.sheets, o);
    $('loading').hidden = true;
    await document.fonts.ready;
    await new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)));
    window.print();
  },

  // ------------------------------------------------------------ small UI helpers
  status(msg, err) {
    const el = $('status-msg');
    el.textContent = msg || '';
    el.classList.toggle('err', !!err);
    clearTimeout(this._st);
    if (msg) this._st = setTimeout(() => { el.textContent = ''; }, 6000);
  },
  flash(kind) { if (kind === 'locked') this.status('خلية محسوبة بصيغة — غير قابلة للتعديل', true); },
  dialog(title, html, buttons) {
    $('dialog-title').textContent = title;
    $('dialog-body').innerHTML = html;
    const acts = $('dialog-actions');
    acts.innerHTML = '';
    $('dialog').hidden = false;
    return new Promise((resolve) => {
      const done = (v) => { $('dialog').hidden = true; document.removeEventListener('keydown', key); resolve(v); };
      const key = (e) => { if (e.key === 'Escape') done('cancel'); };
      document.addEventListener('keydown', key);
      for (const [label, val, primary] of buttons) {
        const b = document.createElement('button');
        b.className = 'btn' + (primary ? ' btn-primary' : '');
        b.textContent = label;
        b.onclick = () => done(val);
        acts.appendChild(b);
      }
      const first = $('dialog-body').querySelector('input') || acts.querySelector('.btn-primary');
      if (first) setTimeout(() => first.focus(), 20);
    });
  },
  async prompt(title, label, value) {
    const p = this.dialog(title, `<div class="row"><label>${escHtml(label)}</label><input type="text" id="dlg-in" value="${escHtml(value || '')}"></div>`, [['حفظ', 'ok', true], ['إلغاء', 'cancel']]);
    const inp = $('dlg-in');
    inp.onkeydown = (e) => { if (e.key === 'Enter') { e.preventDefault(); $('dialog-actions').querySelector('.btn-primary').click(); } };
    const v = inp.value;
    const res = await p;
    return res === 'ok' ? (inp.value.trim() || v).slice(0, 120) : null;
  },
  async confirm(title, text, okLabel) {
    return (await this.dialog(title, `<p>${escHtml(text)}</p>`, [[okLabel, 'ok', true], ['إلغاء', 'cancel']])) === 'ok';
  },
  alert(title, text) { return this.dialog(title, `<p>${escHtml(text)}</p>`, [['موافق', 'ok', true]]); },
};

import { cellLook } from './grid.js';
import { parseRange as parseRangeLocal } from './layout.js';
function displayText(ctx, si, r, c) { return cellLook(ctx, si, r, c).text; }
function escHtml(s) { return String(s).replace(/[&<>"]/g, ch => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[ch])); }
function download(blob, name) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = name;
  document.body.appendChild(a);
  a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
}

// Render a relative R1C1 template as an A1 formula for the cell at (r, c).
export function templateToA1(src, r, c, curSheet) {
  return src.replace(/\{([^}]*)\}/g, (_, body) => {
    let sheet = null, ref = body;
    const bang = body.lastIndexOf('!');
    if (bang >= 0) { sheet = body.slice(0, bang); ref = body.slice(bang + 1); }
    const one = (rc) => {
      const m = /^R(\[-?\d+\]|\d+)C(\[-?\d+\]|\d+)$/.exec(rc);
      const rr = m[1][0] === '[' ? r + parseInt(m[1].slice(1, -1), 10) : parseInt(m[1], 10);
      const cc = m[2][0] === '[' ? c + parseInt(m[2].slice(1, -1), 10) : parseInt(m[2], 10);
      return (m[2][0] === '[' ? '' : '$') + colName(cc) + (m[1][0] === '[' ? '' : '$') + rr;
    };
    const a1 = ref.split(':').map(one).join(':');
    return sheet ? sheet + '!' + a1 : a1;
  });
}

// Sheet name as shown in the navigation: without sheet/page numbers.
function navLabel(name) {
  return name.replace(/صفح[ةه]\s*\(?\s*[0-9٠-٩]+\s*\)?/g, ' ')
    .replace(/[0-9٠-٩]+/g, ' ')
    .replace(/\(\s*\)/g, ' ')
    .replace(/\s+/g, ' ').trim();
}

window.__app = App;
if ('serviceWorker' in navigator && (location.protocol === 'https:' || location.hostname === 'localhost')) {
  navigator.serviceWorker.register('sw.js').catch(() => {});
}
App.boot();
