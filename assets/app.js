/* =====================================================================
   app.js — интерфейс дашборда: вкладки, таблицы, загрузка файлов, настройки.
   Все данные обрабатываются в браузере, никуда не отправляются.
   ===================================================================== */
(function () {
  'use strict';
  const C = window.VuzCore, Ch = window.Charts, esc = Ch.esc, fmtN = Ch.fmtN, fmt1 = Ch.fmt1;
  const $ = (s, r) => (r || document).querySelector(s);
  const $$ = (s, r) => Array.from((r || document).querySelectorAll(s));
  const LS = 'vuzdash.v1', LS_THEME = 'vuzdash.theme';
  const BUNDLE = window.VUZ_BUNDLE || null;
  // опубликованные настройки: data/settings.js или настройки внутри bundle.js — берётся более свежий вариант
  const PUB_SETTINGS = (() => {
    const a = window.VUZ_SETTINGS || null, b = BUNDLE && BUNDLE.settings ? Object.assign({}, BUNDLE.settings, { _updated: BUNDLE.settings._updated || BUNDLE.generated }) : null;
    if (a && b) return (a._updated || '') >= (b._updated || '') ? a : b;
    return a || b;
  })();
  // режим настроек: кнопка «Настройки» в шапке (запоминается в браузере) или адрес с «?edit» / «#edit»
  const LS_EDIT = 'vuzdash.edit';
  let EDIT = /[?&]edit(=1|=true)?(&|$)/.test(location.search) || location.hash === '#edit';
  try { EDIT = EDIT || localStorage.getItem(LS_EDIT) === '1'; } catch (e) { /* ignore */ }
  const TABS = [['overview', 'Обзор'], ['unified', 'Сводный рейтинг ошибок'], ['vuz', 'ОВПО']];
  // служебные вкладки: видны в режиме настроек
  const EDIT_TABS = [['data', 'Данные и настройки'], ['scope', 'Учитываемые показатели'], ['rating', 'Рейтинг по качеству'], ['dynamics', 'Динамика']];
  const CRIT_COLORS = ['#4e79a7', '#f28e2b', '#b07aa1'];

  const state = {
    snaps: [], settings: C.withRules(C.defaultSettings()), tab: 'overview', cur: null, cmp: 'auto', vuz: null,
    sort: { rating: { col: 'total', dir: -1 }, unified: { col: 'total', dir: -1 } },
    search: { rating: '', unified: '' }, open: {}, det: null, allSnaps: false, compOpen: false, dynMetric: '__total', cache: null, unifiedView: 'both', sug: { list: [], idx: 0 }, scopeOpen: {}, scopeQ: '', idsOpen: {}, exportIds: false, locked: false,
  };

  /* ------------------------------------------------------------ утилиты */
  const LEGAL = /^(Некоммерческое\s+акционерное\s+общество|Акционерное\s+общество|Товарищество\s+с\s+ограниченной\s+ответственностью|Республиканское\s+государственное\s+учреждение|Автономная\s+организация\s+образования|Организация\s+образования|Негосударственное\s+учреждение|Частное\s+учреждение|Государственное\s+учреждение|Учреждение|высшего\s+образования|Образования|образования)\s*/i;
  const shortName = (n) => {
    let s = n.replace(/["«»“”]/g, '').trim();
    for (let i = 0; i < 3 && LEGAL.test(s); i++) s = s.replace(LEGAL, '');
    return s || n;
  };
  const sgn = (v, f) => (v > 0 ? '+' : v < 0 ? '−' : '') + (f || fmt1)(Math.abs(v));
  const heatStyle = (s) => (s === null || s === undefined ? '' : ` style="background:hsla(${Math.max(0, 120 - s * 1.2)},70%,48%,.30)"`);
  const toast = (msg) => { const t = $('#toast'); t.textContent = msg; t.classList.add('show'); clearTimeout(toast.t); toast.t = setTimeout(() => t.classList.remove('show'), 3800); };
  const lockedMsg = () => { if (!state.locked) return false; toast('Настройки закреплены владельцем дашборда и одинаковы для всех. Чтобы изменить у себя, нажмите «Настройки» в шапке.'); return true; };
  const tick = () => new Promise((r) => setTimeout(r, 30));
  const loading = (on, msg) => { const l = $('#loading'); l.textContent = msg || 'Обработка…'; l.classList.toggle('show', !!on); };
  function download(name, content, mime) {
    const blob = content instanceof Blob ? content : new Blob([content], { type: mime || 'text/plain' });
    const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = name; document.body.appendChild(a); a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 500);
  }
  function exportXlsx(name, aoa, sheet, widths) {
    const ws = XLSX.utils.aoa_to_sheet(aoa); if (widths) ws['!cols'] = widths; const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, sheet || 'Данные'); XLSX.writeFile(wb, name);
  }
  const sortedSnaps = () => state.snaps.slice().sort((a, b) => (a.date || '9999').localeCompare(b.date || '9999') || a.added.localeCompare(b.added));
  const curSnap = () => state.snaps.find((s) => s.id === state.cur) || null;
  function cmpSnap() {
    if (state.cmp === 'none') return null;
    const cur = curSnap(); if (!cur) return null;
    if (state.cmp !== 'auto') return state.snaps.find((s) => s.id === state.cmp && s.id !== cur.id) || null;
    const all = sortedSnaps(); const i = all.findIndex((s) => s.id === cur.id);
    return i > 0 ? all[i - 1] : null;
  }

  /* ------------------------------------------------------------ хранилище */
  function mergeSettings(s) {
    const d = C.defaultSettings(); if (!s) return C.withRules(d);
    const ex = Object.assign({ sheets: [], tables: [], fields: {} }, s.excl || {});
    return C.withRules(Object.assign(d, s, { excl: ex, critWeights: Object.assign(d.critWeights, s.critWeights), indWeights: Object.assign(d.indWeights, s.indWeights), ucolOn: Object.assign(d.ucolOn, s.ucolOn) }));
  }
  // Списки ID бывают больше памяти localStorage (около 5 МБ), поэтому хранятся отдельно, в IndexedDB
  const LS_IDS = 'vuzdash.exportIds';
  const hasIds = (s) => !!(s.ids && Object.keys(s.ids).some((t) => Object.keys(s.ids[t]).length));
  const pubIds = (s) => { const b = BUNDLE && (BUNDLE.snapshots || []).find((x) => x.id === s.id); return b && hasIds(b) ? b.ids : null; };
  const IDS = {
    db: null, ok: false, saved: new Map(),
    open() {
      return new Promise((res) => {
        try {
          const q = indexedDB.open('vuzdash', 1);
          q.onupgradeneeded = () => q.result.createObjectStore('ids');
          q.onsuccess = () => { this.db = q.result; this.ok = true; res(true); };
          q.onerror = q.onblocked = () => res(false);
        } catch (e) { res(false); }
      });
    },
    run(mode, fn) {
      return new Promise((res, rej) => { const t = this.db.transaction('ids', mode), q = fn(t.objectStore('ids')); t.oncomplete = () => res(q && q.result); t.onerror = t.onabort = () => rej(t.error || new Error('IndexedDB')); });
    },
    async sync() {
      if (!this.ok) return;
      try {
        const live = new Set(state.snaps.map((s) => s.id));
        for (const k of await this.run('readonly', (o) => o.getAllKeys())) if (!live.has(k)) { await this.run('readwrite', (o) => o.delete(k)); this.saved.delete(k); }
        for (const s of state.snaps) {
          if (!hasIds(s) || this.saved.get(s.id) === s.ids || pubIds(s)) continue;   // ID из bundle.js повторно не сохраняем
          await this.run('readwrite', (o) => o.put(s.ids, s.id)); this.saved.set(s.id, s.ids);
        }
      } catch (e) { console.error(e); this.ok = false; save(); toast('Не удалось сохранить ID в браузере: они доступны до обновления страницы'); }
    },
    async restore() {
      if (!(await this.open())) return;
      let n = 0;
      for (const s of state.snaps.slice()) {
        if (hasIds(s)) continue;
        const ids = await this.run('readonly', (o) => o.get(s.id)).catch(() => null);
        if (ids && state.snaps.includes(s)) { this.saved.set(s.id, ids); touchSnap(s, { ids, idsOmitted: undefined }); n++; }
      }
      save();
      if (n) { invalidate(); const a = document.activeElement; if (!(a && /^(INPUT|TEXTAREA)$/.test(a.tagName) && a.type !== 'checkbox')) render(); }
    },
  };
  // «Срез 1.xlsx», «Срез_1.xlsx» и «Срез_1 (2).xlsx» — один и тот же файл
  const fileKey = (n) => String(n || '').toLowerCase().replace(/\s*\(\d+\)(?=\.\w+$)/, '').replace(/[\s_]+/g, '_');
  const sameFile = (a, b) => !!a && fileKey(a) === fileKey(b);
  const countIds = (s) => Object.values(s.ids || {}).reduce((a, by) => a + Object.values(by).reduce((b, l) => b + l.reduce((c, e) => c + e.v.split(',').length, 0), 0), 0);
  function save() {
    IDS.sync();
    // ступенчатое сжатие при нехватке памяти браузера: сначала ID чужих срезов, затем ID всех, затем таблицы чужих срезов
    const pack = (lvl) => JSON.stringify({ basedOn: BUNDLE ? BUNDLE.generated : null, settings: state.settings, cur: state.cur,
      snaps: state.snaps.map((s) => {
        const cur = s.id === state.cur, o = Object.assign({}, s);
        if (IDS.ok || pubIds(s)) o.ids = undefined;
        if (lvl >= 1 && !cur) o.ids = undefined;
        if (lvl >= 2) o.ids = undefined;
        if (lvl >= 3 && !cur) o.tables = undefined;
        return o;
      }) });
    const notes = ['', 'ID записей сохранены только для текущего среза', 'ID записей не сохраняются в браузере (хранилище ограничено)', 'Детализация и ID сохранены только для текущего среза'];
    for (let lvl = 0; lvl <= 3; lvl++) {
      try { localStorage.setItem(LS, pack(lvl)); if (lvl && !(IDS.ok && lvl < 3)) toast('Память браузера ограничена: ' + notes[lvl]); return; } catch (e) { /* пробуем сжать сильнее */ }
    }
    toast('Не удалось сохранить данные в браузере (хранилище переполнено)');
  }
  function load() {
    let loc = null; try { loc = JSON.parse(localStorage.getItem(LS) || 'null'); } catch (e) { loc = null; }
    if (BUNDLE && (!loc || loc.basedOn !== BUNDLE.generated)) {
      state.snaps = BUNDLE.snapshots || []; state.settings = mergeSettings(BUNDLE.settings); state.published = true;
    } else if (loc) { state.snaps = loc.snaps || []; state.settings = mergeSettings(loc.settings); state.cur = loc.cur; }
    // ID опубликованных срезов всегда берём из bundle.js: в памяти браузера их копии нет
    state.snaps = state.snaps.map((s) => { const ids = hasIds(s) ? null : pubIds(s); return ids ? Object.assign({}, s, { ids, idsOmitted: undefined }) : s; });
    try { state.exportIds = localStorage.getItem(LS_IDS) === '1'; } catch (e) { /* ignore */ }
    state.published = !!BUNDLE;
    state.locked = !!PUB_SETTINGS && !EDIT;
    if (state.locked) state.settings = mergeSettings(PUB_SETTINGS);          // у всех посетителей — настройки владельца
    else if (PUB_SETTINGS && EDIT && !(loc && loc.settings)) state.settings = mergeSettings(PUB_SETTINGS);
    const all = sortedSnaps(); if (!state.snaps.find((s) => s.id === state.cur)) state.cur = all.length ? all[all.length - 1].id : null;
    try { if (EDIT && localStorage.getItem(LS_THEME) === 'dark') document.documentElement.dataset.theme = 'dark'; } catch (e) { /* ignore */ }
  }
  const invalidate = () => { state.cache = null; };

  /* ------------------------------------------------------------ расчёты */
  function derive() {
    if (state.cache) return state.cache;
    const cs = curSnap(); if (!cs) return null;
    const S = state.settings, snap = C.withActiveNames(cs, S), keys = C.includedKeys(snap, S);
    const rated = C.rate(snap, keys, S), uni = C.unified(snap, keys, S);
    const D = { H: C.scopeHelpers(S, snap.tables), snap, keys, rated, uni, byKey: new Map(rated.rows.map((r) => [r.key, r])), uByKey: new Map(uni.rows.map((r) => [r.key, r])), cmp: cmpSnap(), delta: null };
    if (D.cmp) D.cx = C.compare(cs, D.cmp, S);
    if (D.cmp) {
      const [rc, rn] = C.rateAll([D.cmp, snap], S);
      const mc = new Map(rc.rows.map((r) => [r.key, r])); D.delta = new Map();
      for (const r of rn.rows) { const o = mc.get(r.key); if (o) D.delta.set(r.key, { d: r.total - o.total, prev: o.rank, cur: r.rank, dK: r.K - o.K, dZ: r.Z - o.Z, dI: r.I - o.I }); }
    }
    state.cache = D; return D;
  }
  const avg = (a) => (a.length ? a.reduce((x, y) => x + y, 0) / a.length : 0);
  function trendTag(d) {
    if (d === null || d === undefined) return '<span class="tag flat">—</span>';
    const t = state.settings.trend;
    if (d <= -t) return '<span class="tag good">▼ улучшение</span>';
    if (d >= t) return '<span class="tag bad">▲ ухудшение</span>';
    return '<span class="tag flat">без изменений</span>';
  }
  const deltaHtml = (d, f) => (d === null || d === undefined ? '' : `<span class="${d > 0.05 ? 'up' : d < -0.05 ? 'down' : 'flat'}">${sgn(d, f)}</span>`);

  /* ------------------------------------------------------------ шапка */
  function renderTop() {
    const all = sortedSnaps(), cur = curSnap(), cmp = cmpSnap();
    const opts = (sel, extra) => (extra || '') + all.map((s) => `<option value="${s.id}"${s.id === sel ? ' selected' : ''}>${esc(s.label)}</option>`).join('');
    $('#snapSel').innerHTML = opts(state.cur) || '<option>— нет срезов —</option>';
    $('#cmpSel').innerHTML = all.filter((s) => !cur || s.id !== cur.id).map((s) => `<option value="${s.id}"${cmp && cmp.id === s.id ? ' selected' : ''}>${esc(s.label)}</option>`).join('') + `<option value="none"${cmp ? '' : ' selected'}>не сравнивать</option>`;
    const service = EDIT_TABS.some(([id]) => id === state.tab);
    $('#snapBox').hidden = !all.length || state.tab === 'data'; $('#cmpBox').hidden = all.length < 2 || state.tab === 'unified' || state.tab === 'data' || state.tab === 'scope';
    $('#uploadBtn').hidden = $('#themeBtn').hidden = !EDIT; $('#editBtn').textContent = EDIT ? 'Выйти из настроек' : 'Настройки'; $('#editBtn').setAttribute('aria-pressed', EDIT);
    const btn = ([id, t]) => `<button data-tab="${id}" class="${state.tab === id ? 'on' : ''}"${state.tab === id ? ' aria-current="page"' : ''}>${t}</button>`;
    $('#tabs').innerHTML = TABS.map(btn).join('') + (EDIT ? '<span class="tsep">Настройки</span>' + EDIT_TABS.map(btn).join('') : '');
    document.body.classList.toggle('service', service);
  }

  /* ------------------------------------------------------------ пустое состояние */
  function emptyHtml() {
    return `<div class="empty"><div class="drop" id="dropEmpty"><div class="big">Перетащите сюда Excel-файл среза</div>
      <div class="muted">или <a href="#" id="pickLink">выберите файл</a>. Можно сразу несколько срезов — тогда появится динамика.</div></div>
      <p class="muted">Файл разбирается прямо в браузере и никуда не отправляется.<br>Ожидается тот же формат, что и в «Не корректные данные»: листы ГБД ФЛ, ОСМС, Генерация номеров дипломов, Дублирование записей по ИИН, Оцифровка дипломов, GPA, Полнота данных ППС, МТБ, Госуслуги, Административный отчёт.</p></div>`;
  }

  /* ------------------------------------------------------------ общие элементы нового интерфейса */
  const DASH = '—', NODATA = '<span class="st">Нет данных</span>', NA = '<span class="st">Не применяется</span>';
  const plural = (n, a, b, c) => { const x = Math.abs(n) % 100, y = x % 10; return x > 10 && x < 20 ? c : y === 1 ? a : y > 1 && y < 5 ? b : c; };
  const errs = (n) => `${fmtN(n)} ${plural(n, 'ошибка', 'ошибки', 'ошибок')}`;
  const cls = (d) => (d > 0 ? 'up' : d < 0 ? 'down' : 'flat');
  const chgN = (d) => (d === null || d === undefined ? DASH : `<span class="${cls(d)}">${sgn(d, fmtN)}</span>`);
  const chgP = (p, d) => { if (p === null || p === undefined) return DASH; const z = Math.abs(p) < 0.05; return `<span class="${cls(d === undefined ? p : d)}">${z ? (p ? '<0,1' : '0') : sgn(p, fmt1)}%</span>`; };
  const kpiCard = (l, v, d) => `<div class="card kpi"><div class="l">${l}</div><div class="v">${v}</div><div class="d">${d || ''}</div></div>`;
  const ulabel = (id) => (C.UCOLS.find((u) => u.id === id) || {}).label || id;
  // Направления = листы выгрузки; в них складываются источники сводного рейтинга
  function directions(statusOf, valOf, cmp, prevOf) {
    return SECTIONS.map(([id, title]) => {
      const us = C.UCOLS.filter((u) => u.sheet === id), on = us.filter((u) => statusOf(u) !== 'off');
      const ok = on.filter((u) => statusOf(u) === 'ok');
      const x = { id, title, hidden: !on.length || on.every((u) => statusOf(u) === 'excluded'), cur: ok.length ? ok.reduce((s, u) => s + valOf(u), 0) : null, prev: null, d: null, pct: null };
      const both = cmp ? us.filter((u) => cmp.ids.includes(u.id)) : [];
      if (both.length) { const c = both.reduce((s, u) => s + valOf(u), 0); x.prev = both.reduce((s, u) => s + prevOf(u), 0); x.d = c - x.prev; x.pct = C.pctChange(x.prev, c); }
      return x;
    }).filter((x) => !x.hidden).sort((a, b) => (b.cur === null ? -1 : b.cur) - (a.cur === null ? -1 : a.cur));
  }
  // Что не попало в сравнение, словами
  function cmpNote(D) {
    if (!D.cx) return '';
    const names = (ids) => Array.from(new Set(ids.map((id) => C.UCOLS.find((u) => u.id === id).src))).join(', ');
    const a = D.cx.onlyCur, b = D.cx.onlyPrev, out = [];
    if (b.length) out.push(`${esc(names(b))}: нет данных за ${esc(D.snap.label)}`);
    if (a.length) out.push(`${esc(names(a))}: нет данных за ${esc(D.cmp.label)}`);
    return `<div class="info"><b>Сравнение выполнено только по сопоставимым данным</b>${out.length ? `<span>Не участвуют в сравнении. ${out.join('. ')}.</span>` : ''}</div>`;
  }
  // Доля полей с ошибками: числитель и знаменатель задаются для среза на вкладке «Данные и настройки»
  function fieldShare(s) {
    const a = s.fieldsBad, b = s.fieldsChecked;
    return typeof a === 'number' && typeof b === 'number' && b > 0 && a >= 0 && a <= b ? (a / b) * 100 : null;
  }
  // График: срезы от даты сравнения до текущей, все точки по одной выборке
  function trendChart(points) {
    const W = 860, H = 400, L = 86, R = 60, T = 34, B = 40, vals = points.map((p) => p.v).filter((v) => v !== null);
    if (!vals.length) return '<div class="muted">Нет данных</div>';
    let lo = Math.min(...vals), hi = Math.max(...vals); if (hi === lo) { hi = lo + Math.max(1, lo * 0.02); lo = Math.max(0, lo - Math.max(1, lo * 0.02)); }
    const raw = (hi - lo) / 3, p10 = Math.pow(10, Math.floor(Math.log10(raw))), st = Math.max(1, [1, 2, 5, 10].map((k) => k * p10).find((x) => x >= raw));
    const y0 = Math.max(0, Math.floor(lo / st) * st), y1 = Math.ceil(hi / st) * st;
    const n = points.length, pad = n > 1 ? 90 : 0, x = (i) => (n === 1 ? (L + W - R) / 2 : L + pad + (i * (W - L - R - pad * 2)) / (n - 1)), y = (v) => H - B - ((v - y0) / (y1 - y0 || 1)) * (H - T - B);
    let s = `<svg class="chart trend" viewBox="0 0 ${W} ${H}" role="img" aria-label="Динамика общего количества ошибок">`;
    for (let v = y0; v <= y1 + st / 2; v += st) s += `<line class="grid" x1="${L}" x2="${W - R}" y1="${y(v)}" y2="${y(v)}"/><text class="axis" x="${L - 14}" y="${y(v) + 4}" text-anchor="end">${fmtN(v)}</text>`;
    let d = '', pen = false; points.forEach((p, i) => { if (p.v === null) { pen = false; return; } d += `${pen ? 'L' : 'M'}${x(i)} ${y(p.v)}`; pen = true; });
    s += `<path d="${d}" class="tl"/>`;
    const skip = Math.ceil(n / 7);
    points.forEach((p, i) => {
      const lab = i === n - 1 || (i % skip === 0 && n - 1 - i >= skip);
      if (lab) s += `<text class="axis" x="${x(i)}" y="${H - 12}" text-anchor="middle">${esc(p.label)}</text>`;
      if (p.v !== null) s += `<circle class="tp" cx="${x(i)}" cy="${y(p.v)}" r="5"><title>${esc(p.label)}: ${fmtN(p.v)}</title></circle>${lab ? `<text class="tv" x="${x(i)}" y="${y(p.v) - 13}" text-anchor="middle">${fmtN(p.v)}</text>` : ''}`;
    });
    return s + '</svg>';
  }
  const excludedList = () => {
    const ex = state.settings.excl, T = Object.fromEntries(C.SECTION_DEFS.flatMap((s) => s.tables.map(([id, t]) => [id, `${s.title}, ${t.toLowerCase()}`])));
    return ex.sheets.map((id) => (C.SECTION_DEFS.find((s) => s.id === id) || {}).title).concat(ex.tables.map((id) => T[id]),
      Object.entries(ex.fields).flatMap(([t, f]) => f.map((x) => `${T[t] || t}: «${x}»`))).filter(Boolean);
  };

  /* ------------------------------------------------------------ ОБЗОР */
  function viewOverview(D) {
    const S = state.settings, X = D.cx, cur = esc(D.snap.label), prev = D.cmp ? esc(D.cmp.label) : '';
    const stat = {}; C.UCOLS.forEach((u) => { stat[u.id] = C.sourceStatus(D.snap, u, S); });
    const tot = (get) => (u) => get.reduce((s, r) => s + (r[u.id] || 0), 0);
    const dirs = directions((u) => stat[u.id], tot(D.uni.rows.map((r) => r.parts)), X, X ? tot(X.rows.map((r) => r.prevParts)) : null);
    const fs = fieldShare(D.snap);
    const share = fs === null ? `<span title="В срезе не указано общее число проверенных полей">— полей с ошибками</span>` : `${fmt1(fs)}% полей с ошибками`;
    let pts = [{ label: D.snap.label, v: D.uni.grand }];
    if (X && X.ids.length) {
      const all = sortedSnaps(), i = all.findIndex((s) => s.id === D.cmp.id), j = all.findIndex((s) => s.id === D.snap.id);
      pts = all.slice(Math.min(i, j), Math.max(i, j) + 1).map((s) => ({ label: s.label, v: C.totalFor(s, S, X.ids, X.keys) }));
    }
    const top = D.uni.rows.filter((r) => r.total > 0).slice(0, 10), mx = top.length ? top[0].total : 1, worst = X ? C.worst(X, 10) : [];
    const same = !X || X.grand === D.uni.grand;
    return `${cmpNote(D)}
    <div class="grid k3">
      ${kpiCard('ОВПО в расчёте', fmtN(D.uni.rows.length))}
      ${kpiCard('Всего ошибок', fmtN(D.uni.grand), share)}
      ${kpiCard('Изменение числа ошибок', X && X.ids.length ? chgN(X.d) : DASH, X && X.ids.length ? `${chgP(X.pct, X.d)} к ${prev}` : 'Нет среза для сравнения')}
    </div>
    <div class="grid o2">
      <section class="card"><h2>Динамика общего количества ошибок</h2><div class="sub">Количество ошибок${same ? '' : ' · только сопоставимые источники'}</div>${trendChart(pts)}</section>
      <section class="card"><h2>Ошибки по направлениям</h2>
        <table class="plain"><thead><tr><th class="l">Направление</th><th>Количество</th><th>Изменение</th></tr></thead><tbody>
        ${dirs.map((x) => `<tr><td class="l">${esc(x.title)}</td><td><b>${x.cur === null ? NODATA : fmtN(x.cur)}</b></td><td>${x.d === null ? (x.cur === null ? DASH : NODATA) : x.pct === null ? `${chgN(x.d)} · ${DASH}` : chgP(x.pct, x.d)}</td></tr>`).join('')}</tbody>
        <tfoot><tr><td class="l">Итого</td><td>${fmtN(D.uni.grand)}</td><td>${X && X.ids.length ? chgP(X.pct, X.d) : DASH}</td></tr></tfoot></table></section>
      <section class="card"><h2>Топ-10 ОВПО по количеству ошибок</h2><div class="sub">Срез ${cur}</div>
        <table class="plain rate"><thead><tr><th class="n">№</th><th class="l">Наименование ОВПО</th><th class="l barh">Количество ошибок</th><th>Ошибок</th></tr></thead><tbody>
        ${top.map((r) => `<tr class="clk-row" data-vuz="${esc(r.key)}"><td class="n">${r.rank}</td><td class="l nm" title="${esc(r.name)}">${esc(shortName(r.name))}</td><td class="barh"><div class="bar"><i style="width:${(r.total / mx) * 100}%"></i></div></td><td><b>${fmtN(r.total)}</b></td></tr>`).join('') || '<tr><td colspan="4" class="l">Ошибок нет</td></tr>'}</tbody></table></section>
      <section class="card"><h2>Топ-10 ОВПО с худшей динамикой</h2><div class="sub">${X ? `${cur} к ${prev} · только сопоставимые данные` : 'Выберите срез для сравнения'}</div>
        ${X ? `<table class="plain"><thead><tr><th class="n">№</th><th class="l">ОВПО</th><th>Изм., ошибок</th><th>Изм., % ↓</th></tr></thead><tbody>
        ${worst.map((r, i) => `<tr class="clk-row" data-vuz="${esc(r.key)}"><td class="n">${i + 1}</td><td class="l nm" title="${esc(r.name)} · было ${fmtN(r.prev)}, стало ${fmtN(r.cur)}">${esc(shortName(r.name))}</td><td>${chgN(r.d)}</td><td>${chgP(r.pct, r.d)}</td></tr>`).join('') || '<tr><td colspan="4" class="l">Роста числа ошибок нет ни у одного ОВПО</td></tr>'}</tbody></table>` : ''}</section>
    </div>
    <div class="info foot"><b>Как читать данные</b><span>«0»: ошибок нет. «Нет данных»: значение отсутствует в срезе. «Не применяется»: показатель неприменим.</span>
      ${excludedList().length ? `<span>Не учитываются как ошибки: ${excludedList().map(esc).join('; ')}.</span>` : ''}</div>`;
  }

  /* ------------------------------------------------------------ универсальная таблица */
  function sortRows(rows, cols, st) {
    const c = cols.find((x) => x.id === st.col) || cols[0]; const g = c.sortVal || c.get;
    return rows.slice().sort((a, b) => {
      const x = g(a), y = g(b);
      if (x === null || x === undefined) return 1; if (y === null || y === undefined) return -1;
      if (typeof x === 'string') return st.dir * x.localeCompare(y, 'ru');
      return st.dir * (x - y) || a.name.localeCompare(b.name, 'ru');
    });
  }
  function tableHtml(cols, rows, st, id) {
    const th = cols.map((c) => `<th class="${c.cls || ''}${st.col === c.id ? ' sorted' : ''}" data-sort="${id}:${c.id}" ${st.col === c.id ? `data-dir="${st.dir > 0 ? '▲' : '▼'}"` : ''} title="${esc(c.title || c.label)}">${c.label}</th>`).join('');
    const body = rows.map((r) => `<tr class="clk-row" data-vuz="${esc(r.key)}">${cols.map((c) => c.html(r)).join('')}</tr>`).join('');
    return `<table><thead><tr>${th}</tr></thead><tbody>${body}</tbody></table>`;
  }
  const nameCell = (r) => `<td class="name" title="${esc(r.name)}"><b>${esc(shortName(r.name))}</b></td>`;
  const filterRows = (rows, q) => { q = C.key(q || ''); return q ? rows.filter((r) => C.key(r.name).includes(q)) : rows; };

  /* ------------------------------------------------------------ РЕЙТИНГ ПО КАЧЕСТВУ */
  function ratingCols(D) {
    const cols = [
      { id: 'rank', label: '№', cls: 'rank', get: (r) => r.rank, html: (r) => `<td class="rank">${r.rank}</td>` },
      { id: 'name', label: 'ОВПО', cls: 'name', get: (r) => r.name, html: nameCell },
      { id: 'K', label: 'Корректность', get: (r) => r.K, html: (r) => `<td${heatStyle(r.K)}>${fmt1(r.K)}</td>` },
      { id: 'Z', label: 'Заполненность', get: (r) => r.Z, html: (r) => `<td${heatStyle(r.Z)}>${fmt1(r.Z)}</td>` },
      { id: 'I', label: 'Исполнение', get: (r) => r.I, html: (r) => `<td${heatStyle(r.I)}>${fmt1(r.I)}</td>` },
      { id: 'total', label: 'ИТОГО (балл)', get: (r) => r.total, html: (r) => `<td${heatStyle(r.total)}><b>${fmt1(r.total)}</b></td>` },
      { id: 'rankK', label: 'Ранг: корректн.', title: 'Место по корректности (1 — худшее)', get: (r) => r.rankK, html: (r) => `<td>${r.rankK}</td>` },
      { id: 'rankZ', label: 'Ранг: заполн.', get: (r) => r.rankZ, html: (r) => `<td>${r.rankZ}</td>` },
      { id: 'rankI', label: 'Ранг: исполн.', get: (r) => r.rankI, html: (r) => `<td>${r.rankI}</td>` },
    ];
    if (D.delta) {
      const dl = (r) => { const x = D.delta.get(r.key); return x ? x.d : null; };
      cols.push({ id: 'delta', label: `Δ балла к ${esc(D.cmp.label)}`, title: 'Изменение итогового балла на общей шкале двух срезов (минус — лучше)', get: dl, html: (r) => `<td>${deltaHtml(dl(r)) || '—'}</td>` });
      cols.push({ id: 'prevRank', label: 'Место в прошлом срезе', get: (r) => { const x = D.delta.get(r.key); return x ? x.prev : null; }, html: (r) => { const x = D.delta.get(r.key); return `<td>${x ? x.prev : '—'}</td>`; } });
      cols.push({ id: 'trend', label: 'Тренд', sortVal: dl, get: dl, html: (r) => `<td>${trendTag(dl(r))}</td>` });
    }
    return cols;
  }
  function viewRating(D) {
    const cols = ratingCols(D);
    return `<div class="toolbar"><input type="text" id="q-rating" placeholder="Поиск по названию…" value="${esc(state.search.rating)}">
      <button class="btn ghost" id="exp-rating">Скачать Excel</button>
      <span class="mini">Баллы 0–100: чем выше, тем хуже. Ранг 1 — худший. Клик по заголовку — сортировка, по строке — карточка ОВПО. Веса критериев — на вкладке «Данные и настройки».</span></div>
      <div class="tbl-wrap" id="tbl-rating"></div>`;
  }
  function fillRating(D) {
    const cols = ratingCols(D), rows = sortRows(filterRows(D.rated.rows, state.search.rating), cols, state.sort.rating);
    $('#tbl-rating').innerHTML = tableHtml(cols, rows, state.sort.rating, 'rating');
  }
  function exportRating(D) {
    const aoa = [['№', 'ОВПО', 'Корректность', 'Заполненность', 'Исполнение', 'ИТОГО (балл)', 'Ранг: корректность', 'Ранг: заполненность', 'Ранг: исполнение', D.delta ? 'Δ балла к ' + D.cmp.label : null].filter((x) => x !== null)];
    D.rated.rows.forEach((r) => { const row = [r.rank, r.name, +r.K.toFixed(2), +r.Z.toFixed(2), +r.I.toFixed(2), +r.total.toFixed(2), r.rankK, r.rankZ, r.rankI]; if (D.delta) { const x = D.delta.get(r.key); row.push(x ? +x.d.toFixed(2) : null); } aoa.push(row); });
    exportXlsx(`Рейтинг_по_качеству_${D.snap.label.replace(/[^\d.]/g, '')}.xlsx`, aoa, 'Рейтинг');
  }

  /* ------------------------------------------------------------ СВОДНЫЙ РЕЙТИНГ ОШИБОК */
  const BASE_LBL = { stud: 'обучающихся', grad: 'выпускников', pps: 'ППС' };
  const nfp = new Intl.NumberFormat('ru-RU', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const fmtPct = (v) => (v >= 100 ? fmt1(v) : nfp.format(v)) + '%';
  const ST_LBL = { ok: 'Учитывается', off: 'Исключено', excluded: 'Исключено', nodata: 'Нет данных' };
  const srcStatus = (D) => (D.srcSt = D.srcSt || Object.fromEntries(C.UCOLS.map((u) => [u.id, C.sourceStatus(D.snap, u, state.settings)])));
  // контингент под значением: «из 11 978»
  const ofN = (n) => (n === null || n === undefined ? '' : `<small class="of">из ${fmtN(n)}</small>`);
  const baseN = (r, u) => (r.cont && u.base ? r.cont[u.base] || 0 : null);
  function unifiedCols(D) {
    const hasC = !!D.uni.contingent, mode = hasC ? state.unifiedView : 'count', st = srcStatus(D);
    const cols = [
      { id: 'rank', label: '№', cls: 's1', get: (r) => r.rank, html: (r) => `<td class="s1">${r.rank}</td>` },
      { id: 'name', label: 'ОВПО', cls: 's2', get: (r) => shortName(r.name), html: (r) => `<td class="s2" title="${esc(r.name)}">${esc(shortName(r.name))}</td>` },
      { id: 'total', label: 'Общее количество ошибок', cls: 's3', get: (r) => r.total, html: (r) => `<td class="s3"><b>${fmtN(r.total)}</b></td>` },
      { id: 'share', label: '% от общего числа ошибок', cls: 's4', title: 'Ошибки ОВПО ÷ ошибки всех ОВПО × 100%', get: (r) => r.share, html: (r) => `<td class="s4">${fmt1(r.share)}%</td>` },
    ];
    if (hasC) cols.push({ id: 'contPct', label: '% от контингента ОВПО', cls: 's5', title: 'Все ошибки ОВПО ÷ (обучающиеся + выпускники + ППС этого ОВПО) × 100%', get: (r) => r.contPct,
      html: (r) => `<td class="s5"${r.contPct === null ? '' : ` title="${fmtN(r.total)} ÷ ${fmtN(r.contAll)} (обучающиеся ${fmtN(r.cont.stud || 0)}, выпускники ${fmtN(r.cont.grad || 0)}, ППС ${fmtN(r.cont.pps || 0)})"`}>${r.contPct === null ? DASH : fmtPct(r.contPct)}${ofN(r.cont ? r.contAll : null)}</td>` });
    C.UCOLS.forEach((u) => {
      if (st[u.id] === 'off' || st[u.id] === 'excluded') return;
      if (mode !== 'pct' || !u.base) cols.push({ id: u.id, label: esc(u.label), title: u.label, get: (r) => r.parts[u.id], html: (r) => `<td>${r.parts[u.id] === null ? NODATA : fmtN(r.parts[u.id])}${hasC && mode === 'count' ? ofN(baseN(r, u)) : ''}</td>` });
      if (hasC && u.base && mode !== 'count') cols.push({ id: 'p_' + u.id, label: `${esc(u.label)}, % от числа ${BASE_LBL[u.base]}`, title: `${u.label}: ошибок ÷ число ${BASE_LBL[u.base]} × 100`,
        get: (r) => r.pct[u.id], html: (r) => `<td>${r.pct[u.id] === null || r.pct[u.id] === undefined ? DASH : fmtPct(r.pct[u.id])}${ofN(baseN(r, u))}</td>` });
    });
    return cols;
  }
  // Состав расчёта: какие источники входят в сумму и какие случаи не считаются ошибкой
  function compositionHtml(D) {
    const st = srcStatus(D), H = D.H;
    const applied = C.RULES.filter((r) => r.f && H.isField(r.f[0], r.f[1])), wait = C.RULES.filter((r) => r.need), off = C.RULES.filter((r) => r.f && !H.isField(r.f[0], r.f[1]));
    const nOn = C.UCOLS.filter((u) => st[u.id] === 'ok').length;
    return `<details class="comp" id="comp"${state.compOpen ? ' open' : ''}><summary>Состав расчёта: учитывается источников ${nOn} из ${C.UCOLS.length}</summary>
      <div class="complist">${C.UCOLS.map((u) => `<button type="button" class="src ${st[u.id]}" ${state.locked ? 'disabled' : `data-ucol="${u.id}"`}><span>${esc(u.label)}</span><em>${ST_LBL[st[u.id]]}</em></button>`).join('')}</div>
      <h3>Не считаются ошибкой</h3>
      <ul>${applied.map((r) => `<li>${esc(r.title)}</li>`).join('') || '<li>Правила отключены владельцем</li>'}</ul>
      ${EDIT ? `${off.length ? `<h3>Отключённые правила</h3><ul>${off.map((r) => `<li>${esc(r.title)}</li>`).join('')}</ul>` : ''}<h3>Правила, для которых в выгрузке не хватает данных</h3><ul>${wait.map((r) => `<li>${esc(r.title)}. Нужно: ${esc(r.need)}.</li>`).join('')}</ul>` : ''}</details>`;
  }
  function viewUnified(D) {
    const n = D.uni.rows.length;
    return `<section class="card"><h2 class="big">Сводный рейтинг ошибок</h2><div class="sub">${errs(D.uni.grand)} по ${fmtN(n)} ОВПО · срез ${esc(D.snap.label)}${D.uni.contPct === null ? '' : ` · ${fmtPct(D.uni.contPct)} от контингента (${fmtN(D.uni.contAll)} чел.)`}</div>
      ${D.uni.contingent ? '' : '<div class="note warn">Контингент не загружен, поэтому проценты от контингента не показаны.</div>'}
      <div class="toolbar"><input type="text" id="q-unified" placeholder="Поиск по названию ОВПО" aria-label="Поиск по названию ОВПО" value="${esc(state.search.unified)}">
      ${D.uni.contingent ? `<select id="unifiedView" aria-label="Что показывать">${[['both', 'Количество и %'], ['count', 'Только количество'], ['pct', 'Только %']].map(([v, t]) => `<option value="${v}"${state.unifiedView === v ? ' selected' : ''}>${t}</option>`).join('')}</select>` : ''}
      <span class="grow"></span><button class="btn soft" id="exp-unified">Скачать Excel</button></div>
      <div class="tbl-wrap uni" id="tbl-unified" tabindex="0"></div><div class="sub" id="uni-count"></div>${compositionHtml(D)}</section>`;
  }
  function fillUnified(D) {
    const cols = unifiedCols(D); if (!cols.some((c) => c.id === state.sort.unified.col)) state.sort.unified = { col: 'total', dir: -1 };
    const rows = sortRows(filterRows(D.uni.rows, state.search.unified), cols, state.sort.unified);
    $('#tbl-unified').innerHTML = rows.length ? tableHtml(cols, rows, state.sort.unified, 'unified') : '<div class="none">Ничего не найдено. Измените запрос.</div>';
    $('#uni-count').textContent = `Показано ${fmtN(rows.length)} из ${fmtN(D.uni.rows.length)} ОВПО`;
  }
  function exportUnified(D) {
    const hasC = !!D.uni.contingent, st = srcStatus(D), us = C.UCOLS.filter((u) => st[u.id] === 'ok' || st[u.id] === 'nodata');
    const head = ['№', 'ОВПО', 'Общее количество ошибок', '% от общего числа ошибок'];
    if (hasC) head.push('Контингент ОВПО, всего', '% от контингента ОВПО');
    us.forEach((u) => { head.push(u.label); if (hasC && u.base) head.push(`${u.label}: число ${BASE_LBL[u.base]}`, `${u.label}: % от числа ${BASE_LBL[u.base]}`); });
    const aoa = [head];
    D.uni.rows.forEach((r) => {
      const row = [r.rank, r.name, r.total, +r.share.toFixed(2)]; if (hasC) row.push(r.cont ? r.contAll : null, r.contPct === null ? null : +r.contPct.toFixed(3));
      us.forEach((u) => { row.push(r.parts[u.id] === null ? 'Нет данных' : r.parts[u.id]); if (hasC && u.base) row.push(baseN(r, u), r.pct[u.id] === null || r.pct[u.id] === undefined ? null : +r.pct[u.id].toFixed(3)); });
      aoa.push(row);
    });
    exportXlsx(`Сводный_рейтинг_ошибок_${D.snap.label.replace(/[^\d.]/g, '')}.xlsx`, aoa, 'Сводный рейтинг', [{ wch: 5 }, { wch: 70 }].concat(head.slice(2).map(() => ({ wch: 18 }))));
  }

  /* ------------------------------------------------------------ ДИНАМИКА */
  function viewDynamics(D) {
    const all = sortedSnaps(), S = state.settings;
    if (all.length < 2) return `<div class="card"><h2>Динамика</h2><p class="muted">Для динамики нужно минимум два среза. Загрузите ещё один файл на вкладке «Данные и настройки».</p></div>`;
    const RA = C.rateAll(all, S), labels = all.map((s) => s.label);
    const UA = all.map((s) => C.unified(s, C.includedKeys(s, S), S));
    const colSum = (u, i) => ((all[i].missing || []).includes(u.sheet) || UA[i].rows.every((r) => r.parts[u.id] === null) ? null : UA[i].rows.reduce((a, r) => a + (r.parts[u.id] || 0), 0));
    const metric = state.dynMetric;
    const series = metric === '__total' ? [{ name: 'Всего ошибок (по включённым источникам)', color: '#4e79a7', values: UA.map((u) => u.grand) }]
      : [{ name: (C.UCOLS.find((u) => u.id === metric) || {}).label, color: '#e15759', values: UA.map((_, i) => colSum(C.UCOLS.find((u) => u.id === metric), i)) }];
    const rowsT = C.UCOLS.map((u) => ({ u, v: all.map((_, i) => colSum(u, i)) }));
    const pc = (a, b) => (a && b !== null && a !== null ? (b / a - 1) * 100 : null);
    const pcHtml = (p) => (p === null ? '—' : deltaHtml(p, (x) => fmt1(x) + '%'));
    const tbl = `<table><thead><tr><th class="name">Источник ошибок (сумма по ОВПО)</th>${labels.map((l) => `<th>${esc(l)}</th>`).join('')}<th>Δ к пред. срезу</th><th>Δ к первому</th></tr></thead><tbody>` +
      rowsT.map(({ u, v }) => `<tr><td class="name">${esc(u.label)}${S.ucolOn[u.id] ? '' : ' <span class="muted">(не в сумме)</span>'}</td>${v.map((x) => `<td>${x === null ? '—' : fmtN(x)}</td>`).join('')}<td>${pcHtml(pc(v[v.length - 2], v[v.length - 1]))}</td><td>${pcHtml(pc(v[0], v[v.length - 1]))}</td></tr>`).join('') +
      `<tr><td class="name"><b>ВСЕГО (по включённым источникам)</b></td>${UA.map((u) => `<td><b>${fmtN(u.grand)}</b></td>`).join('')}<td>${pcHtml(pc(UA[UA.length - 2].grand, UA[UA.length - 1].grand))}</td><td>${pcHtml(pc(UA[0].grand, UA[UA.length - 1].grand))}</td></tr></tbody></table>`;
    let movers = '';
    if (D.delta) {
      const arr = Array.from(D.delta.entries()).map(([k, x]) => Object.assign({ key: k, name: D.snap.names[k] }, x));
      const best = arr.slice().sort((a, b) => a.d - b.d).slice(0, 10), worst = arr.slice().sort((a, b) => b.d - a.d).slice(0, 10);
      const list = (xs) => `<table><thead><tr><th class="name">ОВПО</th><th>Δ балла</th><th>Место: было → стало</th></tr></thead><tbody>${xs.map((x) => `<tr class="clk-row" data-vuz="${esc(x.key)}"><td class="name" title="${esc(x.name)}">${esc(shortName(x.name))}</td><td>${deltaHtml(x.d)}</td><td>${x.prev} → ${x.cur}</td></tr>`).join('')}</tbody></table>`;
      movers = `<div class="grid g2" style="margin-top:16px"><div class="card"><h2>Лучшая динамика (к ${esc(D.cmp.label)})</h2><div class="tbl-wrap" style="max-height:none">${list(best)}</div></div>
        <div class="card"><h2>Ухудшение (к ${esc(D.cmp.label)})</h2><div class="tbl-wrap" style="max-height:none">${list(worst)}</div></div></div>`;
    } else movers = '<div class="note" style="margin-top:12px">Выберите срез для сравнения в шапке страницы — здесь появятся ОВПО с лучшей и худшей динамикой.</div>';
    return `<div class="grid g2">
      <div class="card"><h2>Средний балл по критериям</h2><div class="sub">Единая шкала по всем срезам · чем ниже, тем лучше</div>${Ch.line([
        { name: 'Корректность', color: CRIT_COLORS[0], values: RA.map((r) => avg(r.rows.map((x) => x.K))) },
        { name: 'Заполненность', color: CRIT_COLORS[1], values: RA.map((r) => avg(r.rows.map((x) => x.Z))) },
        { name: 'Исполнение', color: CRIT_COLORS[2], values: RA.map((r) => avg(r.rows.map((x) => x.I))) },
        { name: 'Итого', color: '#222', values: RA.map((r) => avg(r.rows.map((x) => x.total))) }], labels, { fmt: fmt1 })}</div>
      <div class="card"><h2>Число ошибок по срезам</h2><div class="sub"><select id="dynMetric"><option value="__total">Всего (включённые источники)</option>${C.UCOLS.map((u) => `<option value="${u.id}"${metric === u.id ? ' selected' : ''}>${esc(u.label)}</option>`).join('')}</select></div>${Ch.line(series, labels, { legend: false })}</div>
    </div>${movers}
    <div class="card" style="margin-top:16px"><h2>Ошибки по источникам и срезам</h2><div class="sub">«—» — в этом срезе нет соответствующего листа. Срезы в старом формате (до 30.10) устроены иначе (например, в оцифровке считалось меньше полей), поэтому сравнение с ними ориентировочное.</div><div class="tbl-wrap" style="max-height:none">${tbl}</div></div>`;
  }

  /* ------------------------------------------------------------ КАРТОЧКА ОВПО */
  const SECTIONS = [['gbd', 'ГБД ФЛ'], ['osms', 'ОСМС'], ['gen', 'Генерация номеров дипломов'], ['dup', 'Дубли ИИН'], ['dig', 'Оцифровка дипломов'],
    ['gpa', 'GPA'], ['pps', 'Полнота данных ППС'], ['mtb', 'Материально-техническая база'], ['gos', 'Государственные услуги'], ['admin', 'Административные отчёты']];
  // несколько строк одного ОВПО в таблице-списке складываем в одну
  function collapse(t, rows) {
    const out = t.cols.map((c) => (c.t === 's' ? [] : 0));
    rows.forEach((r) => r.forEach((v, i) => { const c = t.cols[i]; if (c.t === 's') { if (v) out[i].push(v); } else out[i] += (v || 0); }));
    return out.map((v) => (Array.isArray(v) ? v.join('\n') : v));
  }
  // суммы по каждому столбцу по всем ОВПО в расчёте (для колонок «всего» и «доля ОВПО»)
  function colTotals(D, t) {
    D.ct = D.ct || {}; if (D.ct[t.id]) return D.ct[t.id];
    const sums = t.cols.map(() => 0);
    D.keys.forEach((k) => { const rows = t.rows[k]; if (!rows) return; const v = collapse(t, rows); t.cols.forEach((c, i) => { if (c.t === 'n') sums[i] += v[i]; }); });
    return (D.ct[t.id] = { sums });
  }
  const noRows = '<div class="muted">По этой таблице у ОВПО записей нет — ошибок не выявлено.</div>';

  function partnersHtml(label, text) {
    const lines = text.split('\n').map((x) => x.trim()).filter(Boolean).map((x) => { const m = /^(.*?)\s+—\s+(\d+)$/.exec(x); return m ? { n: m[1].replace(/["«»]/g, ''), c: +m[2] } : { n: x, c: null }; })
      .sort((p, q) => (q.c || 0) - (p.c || 0));
    return `<details open style="margin-top:8px"><summary>${esc(label)} — ${lines.length}</summary><div class="tbl-wrap" style="max-height:300px;margin-top:6px"><table class="fieldtbl"><tbody>${lines.map((l) => `<tr><td class="lbl">${esc(l.n)}</td><td>${l.c === null ? '' : fmtN(l.c)}</td></tr>`).join('')}</tbody></table></div></details>`;
  }
  const statusCls = (s) => (/^данные заполнены/i.test(s) ? 'good' : /^нет/i.test(s) ? 'bad' : 'warn');
  function adminHtml(D, t, rows) {
    const counts = {}; rows.forEach((r) => { const s = t.stat[r[3]]; counts[s] = (counts[s] || 0) + 1; });
    const list = rows.filter((r) => statusCls(t.stat[r[3]]) !== 'good');
    const exR = (code) => D.H.isField('admin', code);
    return `<div class="chips" style="margin-bottom:8px">${Object.entries(counts).map(([s, n]) => `<span class="tag ${statusCls(s)}">${esc(s)}: ${n}</span>`).join('')}</div>
      <div class="tbl-wrap" style="max-height:420px"><table class="fieldtbl"><thead><tr><th class="static lbl">Отчёт</th><th class="static lbl">Статус</th><th class="static">Таблиц</th><th class="static">С данными</th><th class="static">Без данных</th></tr></thead><tbody>
      ${list.map((r) => `<tr class="${exR(r[0]) ? 'exc' : ''}"><td class="lbl"><b>${esc(r[0])}</b> ${esc(t.names[r[0]] || '')}${exR(r[0]) ? ' <span class="tag flat">не учитывается</span>' : ''}</td><td class="lbl"><span class="tag ${statusCls(t.stat[r[3]])}">${esc(t.stat[r[3]])}</span></td><td>${fmtN(r[1])}</td><td>${fmtN(r[2])}</td><td>${fmtN(r[4])}</td></tr>`).join('')}</tbody></table></div>
      ${list.length < rows.length ? `<div class="mini" style="margin-top:4px">Скрыто полностью заполненных отчётов: ${rows.length - list.length}</div>` : ''}`;
  }
  // таблица-сетка: строки (степени, общежития, категории) × столбцы (годы, поля)
  function gridTableHtml(D, t, key) {
    const rows = t.rows[key]; if (!rows || !rows.length) return noRows;
    if (t.id === 'admin') return adminHtml(D, t, rows);
    const exC = (c) => (c.t === 'n' && !c.total) || (t.id === 'mtb_bldg') ? D.H.isField(t.id, c.h) : false;
    const cell = (c, v) => {
      const cls = exC(c) ? ' exc' : '';
      if (c.t === 's') { const x = String(v || ''); return `<td class="lbl${cls}">${/^нет данных$/i.test(x) ? '<span class="tag bad">нет данных</span>' : /^есть$/i.test(x) ? '<span class="tag good">есть</span>' : esc(x) || '—'}</td>`; }
      return `<td class="${cls.trim()}">${v === null || v === undefined ? '—' : fmtN(v)}</td>`;
    };
    const hasTotals = rows.length > 1 && t.cols.some((c) => c.t === 'n');
    const sums = t.cols.map((c, i) => (c.t === 'n' ? rows.reduce((s, r) => s + (r[i] || 0), 0) : null));
    const anyExC = t.cols.some(exC);
    return `<div class="tbl-wrap" style="max-height:none"><table class="fieldtbl"><thead><tr>${t.cols.map((c) => `<th class="static${c.t === 's' ? ' lbl' : ''}${exC(c) ? ' exc' : ''}">${esc(c.h)}${exC(c) ? '<br><span class="tag flat">не учитывается</span>' : ''}</th>`).join('')}</tr></thead>
      <tbody>${rows.map((r) => `<tr>${t.cols.map((c, i) => cell(c, r[i])).join('')}</tr>`).join('')}</tbody>
      ${hasTotals ? `<tfoot><tr>${t.cols.map((c, i) => (i === 0 ? '<td class="lbl"><b>Итого</b></td>' : sums[i] === null ? '<td></td>' : `<td${exC(c) ? ' class="exc"' : ''}><b>${fmtN(sums[i])}</b></td>`)).join('')}</tr></tfoot>` : ''}</table></div>${anyExC ? '<div class="mini" style="margin-top:4px">Колонки с пометкой «не учитывается» не входят в итоги рейтингов.</div>' : ''}`;
  }
  // Детализация может показывать другой срез, чем шапка страницы
  function detCtx(D) {
    const s = state.det && state.snaps.find((x) => x.id === state.det);
    if (!s || s.id === state.cur) return D;
    D.det = D.det || {}; if (D.det[s.id]) return D.det[s.id];
    const S = state.settings, snap = C.withActiveNames(s, S), keys = C.includedKeys(snap, S), uni = C.unified(snap, keys, S);
    return (D.det[s.id] = { H: C.scopeHelpers(S, snap.tables), snap, keys, uni, uByKey: new Map(uni.rows.map((r) => [r.key, r])) });
  }
  // Поля одной таблицы: сначала самые частые ошибки, остальное раскрывается
  function fieldTable(D, t, key, moreLabel) {
    const rows = t && t.rows[key]; if (!rows || !rows.length) return '<p class="muted">Ошибок нет.</p>';
    const v = collapse(t, rows), ct = colTotals(D, t);
    const f = t.cols.map((c, i) => ({ c, i, val: v[i], ex: D.H.isField(t.id, c.h) })).filter((e) => e.c.t === 'n' && !e.c.total).sort((a, b) => a.ex - b.ex || b.val - a.val);
    const total = f.reduce((s, e) => s + (e.ex ? 0 : e.val), 0), main = f.filter((e) => !e.ex && e.val > 0).slice(0, 5), rest = f.filter((e) => !main.includes(e));
    const tr = (e) => `<tr><td class="l"${e.c.o ? ` title="Как в исходном файле: ${esc(e.c.o)}"` : ''}>${esc(e.c.h)}</td>${e.ex ? `<td title="В выгрузке: ${fmtN(e.val)}">${NA}</td><td>${DASH}</td><td>${DASH}</td><td>${DASH}</td>`
      : `<td><b>${fmtN(e.val)}</b></td><td>${total ? fmt1((e.val / total) * 100) + '%' : DASH}</td><td>${fmtN(ct.sums[e.i])}</td><td>${ct.sums[e.i] ? fmt1((e.val / ct.sums[e.i]) * 100) + '%' : DASH}</td>`}</tr>`;
    const tbl = (list) => `<div class="tscroll"><table class="fields"><thead><tr><th class="l">Поле или тип ошибки</th><th>Ошибок в ОВПО</th><th>% внутри группы</th><th>Ошибок по всем ОВПО</th><th>Доля ОВПО по этому полю</th></tr></thead><tbody>${list.map(tr).join('')}</tbody></table></div>`;
    const texts = t.cols.map((c, i) => ({ c, val: v[i] })).filter((e) => e.c.t === 's' && e.val);
    const id = 'f-' + t.id;
    return `${main.length ? tbl(main) : '<p class="muted">Ошибок нет.</p>'}${rest.length ? `<details class="more" data-k="${id}"${state.open[id] ? ' open' : ''}><summary>${moreLabel || 'Остальные поля'} (${rest.length})</summary>${tbl(rest)}</details>` : ''}${texts.map((e) => partnersHtml(e.c.h, e.val)).join('')}`;
  }
  const groupTotal = (D, key, uid) => { const r = D.uByKey.get(key); return r ? r.parts[uid] : null; };
  function sectionHtml(D, key, id) {
    const S = state.settings, T = D.snap.tables || {}, title = id === 'gbd_pps' ? 'ГБД ФЛ: ППС' : SEC_TITLE[id], sheet = id === 'gbd_pps' ? 'gbd' : id;
    const us = C.UCOLS.filter((u) => (id === 'gbd_pps' ? u.id === 'u_gbd_pps' : u.sheet === id) && S.ucolOn[u.id]);
    if (!us.length) return '';
    const st = us.map((u) => C.sourceStatus(D.snap, u, S)), ok = us.filter((u, i) => st[i] === 'ok');
    if (!ok.length) return `<div class="acc flat"><span class="acct">${esc(title)}</span>${st.includes('nodata') ? NODATA : NA}</div>`;
    const tot = ok.reduce((s, u) => s + (groupTotal(D, key, u.id) || 0), 0), g = (tid, uid, ttl, more) => {
      const n = groupTotal(D, key, uid); return `<h3>${ttl} · ${n === null ? 'нет данных' : errs(n)}</h3>${D.H.isTable(tid) ? `<p>${NA}</p>` : fieldTable(D, T[tid], key, more)}`; };
    const sub = (tid) => (T[tid] ? `<h3>${esc(T[tid].title)}</h3>${D.H.isTable(tid) ? `<p>${NA}</p>` : T[tid].layout === 'list' ? fieldTable(D, T[tid], key) : gridTableHtml(D, T[tid], key)}` : '');
    let body = '';
    if (!Object.keys(T).length) body = '<p class="muted">Для этого среза нет детализации по полям.</p>';
    else if (id === 'gbd') body = g('gbd_stud', 'u_gbd_stud', 'Обучающиеся', 'Остальные поля обучающихся') + g('gbd_grad', 'u_gbd_grad', 'Выпускники', 'Остальные поля выпускников');
    else if (id === 'gbd_pps') body = fieldTable(D, T.gbd_pps, key, 'Остальные поля ППС');
    else if (id === 'osms') {
      const cats = [['u_osms_stud', 'Обучающиеся · назначение', 'обучающиеся (назначение)', 'osms_stud', 'Обучающиеся'], ['u_osms_exp', 'Отчисленные · снятие', 'отчисленные (снятие)', 'osms_exp', 'Отчисленные'], ['u_osms_grad', 'Выпускники · снятие', 'выпускники (снятие)', 'osms_grad', 'Выпускники']]
        .filter(([uid]) => ok.some((u) => u.id === uid)), src = ((T.osms_cat && T.osms_cat.rows[key]) || []);
      const rec = (nm) => { const rr = src.filter((r) => String(r[0]).toLowerCase() === nm); return rr.some((r) => r[1] === null) ? null : rr.reduce((s, r) => s + r[1], 0); };
      const recs = cats.map((c) => rec(c[2]));
      body = `<div class="tscroll"><table class="fields"><thead><tr><th class="l">Категория</th><th>Записей</th><th>Ошибок</th></tr></thead><tbody>${cats.map((c, i) => `<tr><td class="l">${c[1]}</td><td><b>${recs[i] === null ? NODATA : fmtN(recs[i])}</b></td><td>${fmtN(groupTotal(D, key, c[0]) || 0)}</td></tr>`).join('')}</tbody>
        <tfoot><tr><td class="l">Итого</td><td>${recs.includes(null) ? DASH : fmtN(recs.reduce((a, b) => a + b, 0))}</td><td>${fmtN(tot)}</td></tr></tfoot></table></div>
        <details class="more" data-k="osmsf"${state.open.osmsf ? ' open' : ''}><summary>Ошибки ОСМС по полям</summary>${cats.map((c) => g(c[3], c[0], c[4])).join('')}</details>`;
    } else body = Object.values(T).filter((t) => t.sec === id).map((t) => sub(t.id)).join('');
    const k = 'sec-' + id, open = k in state.open ? state.open[k] : (id === 'gbd' || id === 'osms') && tot > 0;
    return `<div class="secbox" data-secbox="${id}"><div class="acch"><details class="acc" data-k="${k}"${open ? ' open' : ''}><summary><span class="acct">${esc(title)}${id === 'gbd_pps' ? ' <small>входит в итог ГБД ФЛ</small>' : ''}</span><span class="accn">${errs(tot)}</span></summary><div class="accb">${body}</div></details>${id === 'gbd_pps' ? '' : idsBtnHtml(D, key, sheet)}</div>${id === 'gbd_pps' ? '' : idsBlockHtml(D, key, sheet)}</div>`;
  }
  const DET_ORDER = ['gbd', 'gbd_pps', 'osms', 'gen', 'dup', 'dig', 'gpa', 'pps', 'mtb', 'gos', 'admin'];

  function viewVuz(D) {
    const S = state.settings, X = D.cx, rows = D.uni.rows;
    if (!state.vuz || !D.uByKey.has(state.vuz)) state.vuz = rows.length ? rows[0].key : null;
    const key = state.vuz, r = D.uByKey.get(key); if (!r) return '<div class="card">Нет данных</div>';
    const all = sortedSnaps(), cur = esc(D.snap.label), prev = D.cmp ? esc(D.cmp.label) : '', x = X ? X.byKey.get(key) : null, has = !!(x && X.ids.length);
    const byName = rows.slice().sort((a, b) => shortName(a.name).localeCompare(shortName(b.name), 'ru'));
    const days = D.cmp && D.cmp.date && D.snap.date ? Math.round((new Date(D.snap.date) - new Date(D.cmp.date)) / 864e5) : null;
    const auto = D.cmp && all.findIndex((s) => s.id === D.cmp.id) === all.findIndex((s) => s.id === D.snap.id) - 1;
    const stOf = (s) => { const m = {}; C.UCOLS.forEach((u) => { m[u.id] = C.sourceStatus(s, u, S); }); return m; };
    const st = stOf(D.snap), dirs = directions((u) => st[u.id], (u) => r.parts[u.id] || 0, X, x ? (u) => x.prevParts[u.id] || 0 : null);
    let table;
    if (state.allSnaps && all.length > 1) {
      const cols = all.map((s) => { const m = stOf(s), q = C.unified(C.withActiveNames(s, S), C.includedKeys(s, S).filter((k) => k === key), S).rows[0]; return directions((u) => m[u.id], (u) => (q ? q.parts[u.id] || 0 : 0)); });
      table = `<table class="fields"><thead><tr><th class="l">Направление</th>${all.map((s) => `<th>${esc(s.label)}</th>`).join('')}</tr></thead><tbody>${dirs.map((d) => `<tr><td class="l">${esc(d.title)}</td>${cols.map((c) => { const y = c.find((z) => z.id === d.id); return `<td>${!y || y.cur === null ? NODATA : fmtN(y.cur)}</td>`; }).join('')}</tr>`).join('')}</tbody></table>`;
    } else {
      const pv = D.cmp ? stOf(D.cmp) : {}, pr = D.cmp ? C.unified(C.withActiveNames(D.cmp, S), C.includedKeys(D.cmp, S).filter((k) => k === key), S).rows[0] : null;
      const pd = D.cmp ? directions((u) => pv[u.id], (u) => (pr ? pr.parts[u.id] || 0 : 0)) : [];
      table = `<table class="fields"><thead><tr><th class="l">Направление</th>${D.cmp ? `<th>${prev}</th>` : ''}<th>${cur}</th>${D.cmp ? '<th>Изменение</th>' : ''}</tr></thead><tbody>${dirs.map((d) => { const p = pd.find((z) => z.id === d.id);
        return `<tr><td class="l">${esc(d.title)}</td>${D.cmp ? `<td>${!p || p.cur === null ? NODATA : fmtN(p.cur)}</td>` : ''}<td>${d.cur === null ? NODATA : fmtN(d.cur)}</td>${D.cmp ? `<td><b>${chgN(d.d)}</b></td>` : ''}</tr>`; }).join('')}</tbody></table>`;
    }
    const DC = detCtx(D), extra = has && x.cur !== r.total ? `Всего в срезе ${fmtN(r.total)}` : '';
    return `<div class="vpick"><label class="pick">Выберите ОВПО<select id="vuzSel">${byName.map((v) => `<option value="${esc(v.key)}"${v.key === key ? ' selected' : ''}>${esc(shortName(v.name))}</option>`).join('')}</select></label>
        <div class="vsearch"><input type="text" id="vq" placeholder="Поиск по названию" aria-label="Поиск ОВПО по названию" autocomplete="off"><div id="vsug" class="suggest" hidden></div></div></div>
      <div class="vhead"><h2 class="big">Изменение числа ошибок${days !== null && days >= 6 && days <= 8 ? ' за неделю' : ''}</h2><div class="sub">${D.cmp ? `${auto ? 'Сравнение с предыдущим доступным срезом' : 'Сравнение с выбранным срезом'} · ${prev} → ${cur}` : 'Срез для сравнения не выбран'} · место в рейтинге ошибок: ${r.rank} из ${rows.length}</div></div>
      ${X && (X.onlyCur.length || X.onlyPrev.length) ? cmpNote(D) : ''}
      <div class="grid k3">${kpiCard(D.cmp ? `Ошибок на ${prev}` : 'Срез для сравнения', has ? fmtN(x.prev) : DASH)}${kpiCard(`Ошибок на ${cur}`, fmtN(has ? x.cur : r.total), extra)}${kpiCard(D.cmp ? `Изменение к ${prev}` : 'Изменение', has ? chgN(x.d) : DASH, has ? chgP(x.pct, x.d) : '')}</div>
      <section class="card"><div class="ch"><h2>Ошибки по направлениям</h2>${all.length > 2 ? `<label class="tog"><input type="checkbox" id="allSnaps"${state.allSnaps ? ' checked' : ''}> Все срезы</label>` : ''}</div><div class="tscroll">${table}</div></section>
      <section class="card"><div class="ch"><h2>Подробно по листам и полям</h2><label class="tog">Срез детализации <select id="detSel">${all.map((s) => `<option value="${s.id}"${s.id === DC.snap.id ? ' selected' : ''}>${esc(s.label)}</option>`).join('')}</select></label></div>
      ${hasIds(DC.snap) ? '' : `<div class="note${EDIT ? ' warn' : ''}" id="idsNote">${EDIT ? `В срезе ${esc(DC.snap.label)} нет списков ID, поэтому кнопок «Показать ID» нет. Загрузите исходный Excel этого среза ещё раз: «Данные и настройки» → «Загрузка срезов».` : `Списки ID записей для среза ${esc(DC.snap.label)} не опубликованы.`}</div>`}
      ${DET_ORDER.map((id) => sectionHtml(DC, key, id)).join('')}
      </section>`;
  }


  /* ------------------------------------------------------------ ID записей (студенты / выпускники / ППС) */
  const SEC_TITLE = Object.fromEntries(SECTIONS.map(([id, t]) => [id, t]));
  function idEntries(D, key, sec) {
    const out = [], ids = D.snap.ids || {};
    Object.entries(ids).forEach(([tid, byKey]) => {
      if (C.SHEET_OF[tid] !== sec) return;
      (byKey[key] || []).forEach((e) => out.push({ tid, table: (D.snap.tables && D.snap.tables[tid] ? D.snap.tables[tid].title : tid), c: e.c, r: e.r, list: e.v.split(',') }));
    });
    return out;
  }
  const uniqIds = (entries) => Array.from(new Set(entries.flatMap((e) => e.list)));
  const idTitle = (e) => { const m = /(20\d\d)/.exec(e.c); return /^(айди|id) студент/i.test(e.c) && m ? `ID студентов за ${m[1]} год` : e.c + (e.r ? ' · ' + e.r : ''); };
  function idsPanelHtml(entries, sec) {
    return `<div class="idpanel"><div class="idrow"><b>Всего уникальных ID: ${fmtN(uniqIds(entries).length)}</b><span><button class="btn line" data-idscopy="${sec}:all">Копировать все ID</button><button class="btn line" data-idsdl="${sec}">Скачать CSV</button></span></div>
      ${entries.map((e, i) => `<div class="idrow"><div class="idl"><b>${esc(idTitle(e))} · ${fmtN(e.list.length)} ID</b><textarea readonly rows="2" aria-label="${esc(idTitle(e))}">${esc(e.list.join(', '))}</textarea></div><button class="btn line" data-idscopy="${sec}:${i}">Копировать</button></div>`).join('')}</div>`;
  }
  function idsBtnHtml(D, key, sec) {
    const n = uniqIds(idEntries(D, key, sec)).length; if (!n) return '';
    const open = !!state.idsOpen[key + '|' + sec];
    return `<button class="btn line idb" data-idstoggle="${sec}" aria-expanded="${open}">${open ? 'Скрыть' : 'Показать'} ID (${fmtN(n)})</button>`;
  }
  function idsBlockHtml(D, key, sec) {
    const entries = idEntries(D, key, sec);
    return entries.length && state.idsOpen[key + '|' + sec] ? idsPanelHtml(entries, sec) : '';
  }
  function copyText(txt) {
    const done = () => toast('ID скопированы в буфер обмена');
    if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(txt).then(done, () => fallbackCopy(txt, done));
    else fallbackCopy(txt, done);
  }
  function fallbackCopy(txt, done) {
    const ta = document.createElement('textarea'); ta.value = txt; ta.style.position = 'fixed'; ta.style.opacity = '0'; document.body.appendChild(ta); ta.select();
    try { document.execCommand('copy'); done(); } catch (e) { toast('Не удалось скопировать — выделите текст вручную'); }
    ta.remove();
  }
  function idsDownload(D, sec) {
    const entries = idEntries(D, state.vuz, sec), vname = D.snap.names[state.vuz] || '';
    const q = (x) => '"' + String(x).replace(/"/g, '""') + '"';
    const lines = [['ОВПО', 'Раздел', 'Таблица', 'Поле', 'Подгруппа', 'ID'].map(q).join(';')];
    entries.forEach((e) => e.list.forEach((id) => lines.push([vname, SEC_TITLE[sec], e.table, e.c, e.r, id].map(q).join(';'))));
    download(`ID_${SEC_TITLE[sec]}_${shortName(vname)}`.replace(/[\\/:*?"<>|\s]+/g, '_').slice(0, 100) + '.csv', '\ufeff' + lines.join('\r\n'), 'text/csv;charset=utf-8');
  }

  /* ------------------------------------------------------------ закрепление настроек */
  function lockBanner() {
    if (state.locked) return `<div class="note">🔒 <b>Настройки закреплены владельцем дашборда</b> (учитываемые показатели, веса, список ОВПО, исключения) и одинаковы для всех посетителей${PUB_SETTINGS && PUB_SETTINGS._updated ? ' · опубликовано ' + esc(PUB_SETTINGS._updated.slice(0, 10)) : ''}. Изменить их здесь нельзя.</div>`;
    if (PUB_SETTINGS && EDIT) return '<div class="note warn">✏️ <b>Режим редактирования.</b> Изменения видны только вам, пока вы не опубликуете их: «Скачать settings.js» (только настройки) или «Скачать bundle.js» (данные и настройки) → замените файл в папке <code>data/</code> → commit.</div>';
    return '';
  }
  function exportSettings() {
    const st = Object.assign({}, state.settings, { _updated: new Date().toISOString() });
    download('settings.js', '/* Настройки дашборда ОВПО (учитываемые показатели, веса, список ОВПО). Положите файл в папку data/ и отправьте на GitHub — настройки применятся у всех посетителей. */\nwindow.VUZ_SETTINGS = ' + JSON.stringify(st) + ';\n', 'text/javascript');
    toast('settings.js скачан — положите его в папку data/ и отправьте на GitHub');
  }

  /* ------------------------------------------------------------ УЧИТЫВАЕМЫЕ ПОКАЗАТЕЛИ */
  function fieldSums(D, t) {
    D.fs = D.fs || {}; if (D.fs[t.id]) return D.fs[t.id];
    const out = {};
    D.keys.forEach((k) => {
      const rows = t.rows[k]; if (!rows) return;
      if (t.id === 'admin') rows.forEach((r) => { const st = String(t.stat[r[3]] || '').toUpperCase(); if (st.startsWith('НЕТ') || st.includes('ЧАСТИЧНО')) out[r[0]] = (out[r[0]] || 0) + 1; });
      else if (t.id === 'mtb_bldg') rows.forEach((r) => t.cols.forEach((c, i) => { if (String(r[i] || '').trim().toLowerCase() === 'нет данных') out[c.h] = (out[c.h] || 0) + 1; }));
      else { const v = collapse(t, rows); t.cols.forEach((c, i) => { if (c.t === 'n' && !c.total) out[c.h] = (out[c.h] || 0) + v[i]; }); }
    });
    return (D.fs[t.id] = out);
  }
  const exclCount = () => { const ex = state.settings.excl; return ex.sheets.length + ex.tables.length + Object.values(ex.fields).reduce((s, f) => s + f.length, 0); };
  function viewScope(D) {
    return `${lockBanner()}<div class="card"><h2>Что учитывать в дашборде</h2>
      <div class="sub">Снимите флажок у раздела (листа Excel), таблицы или отдельного поля (столбца) — оно перестанет учитываться в рейтингах, баллах, сводных суммах, динамике и на обзоре. Изменения применяются сразу, настройка сохраняется в браузере и попадает в bundle.js при публикации.</div>
      <div class="toolbar"><input type="text" id="scopeQ" placeholder="Найти поле, например «фамилия»…" value="${esc(state.scopeQ)}">
        <button class="btn ghost" id="scopeAll"${state.locked ? ' disabled' : ''}>Учитывать всё</button><button class="btn ghost" id="scopeExpand">Развернуть всё</button>${state.locked ? '' : '<button class="btn" id="exportSettings">Скачать settings.js</button>'}<button class="btn ghost" id="scopeCollapse">Свернуть всё</button></div>
      <div id="scopeSummary"></div></div>
      <div id="scopeTree" style="margin-top:14px"></div>`;
  }
  function fillScope() {
    const D = derive(); if (!D) return;
    const S = state.settings, H = C.scopeHelpers(S, D.snap.tables), T = D.snap.tables || {}, q = C.key(state.scopeQ || '');
    // сводка: с учётом настроек и без исключений
    const S0 = Object.assign({}, S, { excl: { sheets: [], tables: [], fields: {} } });
    const U0 = C.unified(D.snap, D.keys, S0), U1 = C.unified(D.snap, D.keys, S);
    const act = (R) => C.INDICATORS.filter((i) => R.rows.some((r) => r.scores[i.id] !== null)).length;
    const R1 = C.rate(D.snap, D.keys, S);
    const n = exclCount();
    $('#scopeSummary').innerHTML = `<div class="note ${n ? 'warn' : ''}"><b>Всего ошибок в расчёте: ${fmtN(U1.grand)}</b> · без исключений было бы ${fmtN(U0.grand)}${n ? ` (исключено ${fmtN(U0.grand - U1.grand)}, ${fmt1((1 - U1.grand / (U0.grand || 1)) * 100)}%)` : ''}.
      Показателей рейтинга по качеству в расчёте: <b>${act(R1)} из ${C.INDICATORS.length}</b>. ${n ? `Исключено элементов: <b>${n}</b>.` : 'Исключений нет.'}</div>`;
    const hasTables = Object.keys(T).length > 0;
    const secsHtml = C.SECTION_DEFS.map((sec) => {
      const tabsHtml = sec.tables.map(([tid, ttl]) => {
        const t = T[tid], all = hasTables ? C.errorFields(t) : [], sums = t ? fieldSums(D, t) : {};
        const tex = H.isTable(tid), fx = H.fields[tid] || new Set();
        const inclCnt = tex ? 0 : all.filter((f) => !fx.has(f)).length;
        const partial = !tex && fx.size > 0 && inclCnt > 0;
        let fl = all.map((f) => ({ f, lbl: tid === 'admin' ? `${f} — ${(t.names || {})[f] || ''}` : f }));
        if (q) fl = fl.filter((x) => C.key(x.lbl).includes(q));
        if (q && !fl.length && !C.key(ttl + ' ' + sec.title).includes(q)) return '';
        const fields = fl.map((x) => `<label class="scope-f${H.isField(tid, x.f) ? ' off' : ''}"><input type="checkbox" data-ft="${tid}" data-fl="${encodeURIComponent(x.f)}" ${H.isField(tid, x.f) ? '' : 'checked'}${state.locked ? ' disabled' : ''}><span>${esc(x.lbl)}</span><em>${sums[x.f] ? fmtN(sums[x.f]) : '0'}</em></label>`).join('');
        return `<div class="scope-tab"><label class="scope-t"><input type="checkbox" data-tx="${tid}" ${tex ? '' : 'checked'}${partial ? ' data-ind="1"' : ''}${state.locked ? ' disabled' : ''}> <b>${esc(ttl)}</b>
          <span class="mini">${all.length ? `учитывается полей: ${inclCnt} из ${all.length}` : (tex ? 'исключена' : 'учитывается целиком')}</span></label>
          ${fields ? `<div class="scope-fields">${fields}</div>` : ''}</div>`;
      }).join('');
      if (!tabsHtml.trim()) return '';
      const sx = H.isSheet(sec.id), part = !sx && sec.tables.some(([tid]) => H.isTable(tid) || (H.fields[tid] && H.fields[tid].size));
      const open = state.scopeOpen[sec.id] || !!q;
      return `<details class="scope-sec card" data-sec="${sec.id}" ${open ? 'open' : ''}><summary><input type="checkbox" data-sx="${sec.id}" ${sx ? '' : 'checked'}${part ? ' data-ind="1"' : ''}${state.locked ? ' disabled' : ''}> <b>${esc(sec.title)}</b>
        ${sx ? '<span class="tag flat">не учитывается</span>' : part ? '<span class="tag warn">учитывается частично</span>' : '<span class="tag good">учитывается</span>'}</summary>${tabsHtml}</details>`;
    }).join('');
    $('#scopeTree').innerHTML = (hasTables ? '' : '<div class="note warn">В текущем срезе нет детализации по полям (он сохранён старой версией сайта), поэтому доступно исключение только целых разделов и таблиц. Для исключения отдельных полей загрузите Excel-файл заново.</div>') + (secsHtml || '<div class="muted">Ничего не найдено.</div>') ;
    $$('#scopeTree [data-ind]').forEach((el) => { el.indeterminate = true; });
  }
  // изменение настроек исключений
  function includeTable(tid) {
    const ex = state.settings.excl, sh = C.SHEET_OF[tid];
    if (ex.sheets.includes(sh)) {
      ex.sheets = ex.sheets.filter((x) => x !== sh);
      C.SECTION_DEFS.find((x) => x.id === sh).tables.forEach(([id]) => { if (id !== tid && !ex.tables.includes(id)) ex.tables.push(id); });
    }
    ex.tables = ex.tables.filter((x) => x !== tid);
  }
  function scopeChange(t) {
    if (lockedMsg()) { fillScope(); return; }
    const ex = state.settings.excl, D = derive(), H = C.scopeHelpers(state.settings, D ? D.snap.tables : null);
    if (t.dataset.sx) {
      const id = t.dataset.sx, tids = C.SECTION_DEFS.find((x) => x.id === id).tables.map((x) => x[0]);
      const any = H.isSheet(id) || tids.some((x) => H.isTable(x) || (H.fields[x] && H.fields[x].size));
      if (any) { ex.sheets = ex.sheets.filter((x) => x !== id); ex.tables = ex.tables.filter((x) => !tids.includes(x)); tids.forEach((x) => { delete ex.fields[x]; }); }
      else ex.sheets.push(id);
    } else if (t.dataset.tx) {
      const tid = t.dataset.tx;
      if (H.isTable(tid)) { includeTable(tid); delete ex.fields[tid]; }
      else if (H.fields[tid] && H.fields[tid].size) delete ex.fields[tid];
      else ex.tables.push(tid);
    } else if (t.dataset.ft) {
      const tid = t.dataset.ft, label = decodeURIComponent(t.dataset.fl);
      if (H.isTable(tid)) { const all = H.errF(tid); includeTable(tid); ex.fields[tid] = all.filter((x) => x !== label); }
      else { const f = new Set(ex.fields[tid] || []); if (f.has(label)) f.delete(label); else f.add(label); ex.fields[tid] = Array.from(f); }
    }
    Object.keys(ex.fields).forEach((k) => { if (!ex.fields[k].length) delete ex.fields[k]; });
    invalidate(); save(); fillScope();
  }

  /* ------------------------------------------------------------ контингент */
  async function loadContingent(file) {
    if (lockedMsg()) return;
    try {
      const pc = C.parseContingent(XLSX, new Uint8Array(await file.arrayBuffer()));
      if (!pc) { toast('Не нашёл столбцы «обучающихся / выпускников / ППС» — проверьте заголовки файла'); return; }
      state.settings.contingent = { label: file.name, updated: new Date().toISOString(), rows: pc.rows };
      invalidate(); save(); render();
      const D = derive(), CM = D && D.uni.contingent;
      toast(`Контингент загружен: ${pc.rows.length} строк${CM ? `, сопоставлено ${CM.matched}` : ''}`);
    } catch (e) { console.error(e); toast('Ошибка чтения файла контингента: ' + e.message); }
  }
  function contingentTemplate(D) {
    const have = new Map(); (state.settings.contingent ? state.settings.contingent.rows : []).forEach((r) => have.set(C.key(r.name), r));
    const aoa = [['ВУЗ (наименование)', 'Количество обучающихся', 'Количество выпускников', 'Количество ППС']];
    D.rated.rows.slice().sort((x, y) => x.name.localeCompare(y.name, 'ru')).forEach((r) => { const c = (D.uni.rows.find((u) => u.key === r.key) || {}).cont || have.get(r.key) || {}; aoa.push([r.name, c.stud === undefined ? null : c.stud, c.grad === undefined ? null : c.grad, c.pps === undefined ? null : c.pps]); });
    exportXlsx('Шаблон_контингент.xlsx', aoa, 'Контингент');
  }

  /* ------------------------------------------------------------ ДАННЫЕ И НАСТРОЙКИ */
  function viewData() {
    const all = sortedSnaps(), S = state.settings;
    const D = derive();
    const snapRows = all.map((s) => {
      const warn = s.diag && s.diag.warnings.length;
      return `<tr><td><input type="text" data-lbl="${s.id}" value="${esc(s.label)}"></td><td><input type="date" data-date="${s.id}" value="${s.date || ''}"></td>
        <td class="mini">${esc(s.fileName)}</td><td>${fmtN(Object.keys(s.names).length)}</td><td class="fin"><input type="number" min="0" data-fbad="${s.id}" value="${s.fieldsBad === undefined ? '' : s.fieldsBad}" aria-label="Полей с ошибками"> / <input type="number" min="0" data-fall="${s.id}" value="${s.fieldsChecked === undefined ? '' : s.fieldsChecked}" aria-label="Проверено полей"></td>
        <td>${warn ? `<span class="tag bad">${warn} предупр.</span>` : '<span class="tag good">ок</span>'}${s.missing && s.missing.length ? ' <span class="tag flat">нет листов: ' + s.missing.length + '</span>' : ''}${!s.tables ? ' <span class="tag warn">нет детализации по полям</span>' : ''} <span class="tag idst ${hasIds(s) ? 'good' : 'warn'}">${hasIds(s) ? 'ID: ' + fmtN(countIds(s)) : 'нет ID'}</span>
          <details><summary>листы</summary><div class="mini">${(s.diag ? s.diag.sheets : []).map((x) => `${x.found ? '✓' : '✗'} ${esc(x.label)} — ${x.rows} строк`).join('<br>')}${s.diag && s.diag.warnings.length ? '<br><b>' + s.diag.warnings.map(esc).join('<br>') + '</b>' : ''}</div></details></td>
        <td><button class="btn danger sm" data-del="${s.id}">Удалить</button></td></tr>`;
    }).join('');
    let contInfo = '<div class="note warn">Контингент не загружен — проценты в сводном рейтинге не считаются.</div>';
    if (S.contingent && D) {
      const CM = D.uni.contingent, lack = D.uni.rows.filter((r) => !r.cont);
      contInfo = `<div class="note">Загружено строк: <b>${S.contingent.rows.length}</b> · файл ${esc(S.contingent.label || '')}${S.contingent.updated ? ' · ' + esc(S.contingent.updated.slice(0, 10)) : ''}. Сопоставлено с ОВПО в расчёте: <b>${CM ? CM.matched : 0}</b>.</div>`
        + (CM && CM.unmatched.length ? `<details open><summary>Строки файла, которых нет среди ОВПО среза (${CM.unmatched.length})</summary><div class="mini">${CM.unmatched.map(esc).join('<br>')}</div></details>` : '')
        + (lack.length ? `<details><summary>ОВПО в расчёте без контингента (${lack.length})</summary><div class="mini">${lack.map((r) => esc(r.name)).join('<br>')}</div></details>` : '');
    }
    let activeInfo = 'Сейчас в расчёт входят все ОВПО из файла.';
    if (S.activeNames && S.activeNames.length && D) {
      const bs = D.snap.baseSnap || D.snap;
      const miss = S.activeNames.filter((nm) => { const k = C.key(nm); return !(k in bs.names) && !(bs.alias && bs.alias[k] && bs.alias[k] in bs.names); });
      activeInfo = `Загружен список действующих ОВПО: <b>${S.activeNames.length}</b>. Найдено в текущем срезе: <b>${S.activeNames.length - miss.length}</b>.` + (miss.length ? `<details><summary>Нет в файле среза — считаются ОВПО без ошибок (${miss.length})</summary><div class="mini">${miss.map(esc).join('<br>')}</div></details>` : '');
    }
    const crit = ['К', 'З', 'И'].map((c) => `<label>${C.CRIT[c]}<input type="number" min="0" step="0.5" style="width:90px" data-cw="${c}" value="${S.critWeights[c]}"${state.locked ? ' disabled' : ''}></label>`).join('');
    const indW = C.INDICATORS.map((i) => `<tr><td class="name" style="position:static;min-width:0">${i.id} · ${esc(i.label)}</td><td style="text-align:left">${C.CRIT[i.crit]}</td><td><input type="number" min="0" step="0.5" style="width:80px" data-iw="${i.id}" value="${S.indWeights[i.id]}"${state.locked ? ' disabled' : ''}></td></tr>`).join('');
    const methRows = C.INDICATORS.map((i) => `<tr><td class="name" style="position:static;min-width:0">${i.id}</td><td style="text-align:left">${esc(i.label)}</td><td style="text-align:left">${C.CRIT[i.crit]}</td><td style="text-align:left">${i.kind === 'lin' ? 'сам процент (0–100)' : 'логарифмическая шкала'}</td></tr>`).join('');
    const methodology = `<div class="card" style="margin-top:16px"><h2>Методика расчёта</h2>
      <details><summary>Как считаются баллы и рейтинги</summary><div class="mini" style="line-height:1.65;margin-top:8px">
      <p><b>Балл показателя (0–100).</b> Для счётных показателей: LN(1 + значение) / LN(1 + максимум среди ОВПО) × 100. Логарифм нужен, чтобы несколько ОВПО-выбросов (например, 150 тыс. ошибок оцифровки) не «обнуляли» различия между остальными. Для процентных показателей балл равен самому проценту. 0 — проблем нет, 100 — худший.</p>
      <p><b>Критерий</b> — взвешенное среднее баллов его показателей (если показатель к ОВПО неприменим — он исключается, веса перенормируются). <b>Итоговый балл</b> — взвешенное среднее трёх критериев. Ранг 1 — худшее ОВПО; одинаковые баллы получают одинаковый ранг.</p>
      <p><b>Критерии:</b> корректность — данные есть, но неверные; заполненность — данных нет; исполнение — заявки по госуслугам с истёкшим сроком обработки.</p>
      <p><b>Сводный рейтинг ошибок</b> — простая сумма ошибок по выбранным источникам; «% от общего» — доля ОВПО в сумме по всем ОВПО в расчёте. «% от контингента ОВПО» — все ошибки ОВПО, делённые на его обучающихся, выпускников и ППС вместе; у отдельных источников — делённые на соответствующую группу. Единицы в источниках разные (записи, поля, дипломы, отчёты), поэтому это объём проблем.</p>
      <p><b>Динамика</b> считается на единой шкале всех срезов, чтобы изменения баллов были сопоставимы. Срезы в старом формате (до 30.10) устроены иначе — для них сравнение ориентировочное.</p>
      <p><b>Ограничение:</b> балл рейтинга по качеству не учитывает численность студентов и ППС, поэтому показатели абсолютные — крупные ВУЗы в невыгодном положении.</p></div>
      <div class="tbl-wrap" style="max-height:360px;margin-top:8px"><table><thead><tr><th class="name" style="position:static">Код</th><th style="text-align:left">Показатель</th><th style="text-align:left">Критерий</th><th style="text-align:left">Шкала</th></tr></thead><tbody>${methRows}</tbody></table></div></details></div>`;
    return `${lockBanner()}
    <div class="card"><h2>Загрузка срезов</h2><div class="sub">Файлы разбираются в браузере и никуда не отправляются. Можно загрузить несколько срезов сразу.</div>
      <div class="drop" id="dropMain"><div class="big">Перетащите Excel-файлы сюда</div><div class="muted">или <a href="#" id="pickLink">выберите файлы</a> (.xlsx). Здесь же можно загрузить сохранённый <code>bundle.js</code>.</div></div>
      ${all.length ? `<div class="tbl-wrap" style="max-height:none;margin-top:14px"><table class="snap-table"><thead><tr><th>Название среза</th><th>Дата</th><th>Файл</th><th>ОВПО</th><th title="Для доли полей с ошибками на обзоре. Поле с несколькими ошибками считается один раз.">Полей с ошибками / проверено полей</th><th>Проверка разбора</th><th></th></tr></thead><tbody>${snapRows}</tbody></table></div>` : ''}
    </div>
    <div class="card" style="margin-top:16px"><h2>Скачивание bundle.js и settings.js, публикация</h2>
      <div class="sub">${state.published ? '<span class="tag pub">данные загружены из data/bundle.js</span>' : 'Сейчас данные хранятся только в вашем браузере.'} ${PUB_SETTINGS ? '<span class="tag pub">настройки опубликованы' + (PUB_SETTINGS._updated ? ' ' + esc(PUB_SETTINGS._updated.slice(0, 10)) : '') + '</span>' : ''}</div>
      <ol class="mini" style="line-height:1.7">
        <li><b>Данные + настройки:</b> «Скачать bundle.js» → замените файл <code>data/bundle.js</code> в репозитории → commit. В файл попадают срезы и настройки.</li>
        <li><b>Только настройки</b> (учитываемые показатели, веса, список ОВПО): «Скачать settings.js» → замените <code>data/settings.js</code> → commit. Данные перезаливать не нужно. Побеждает более свежий из двух файлов.</li>
        <li>Опубликованные настройки <b>закреплены для всех посетителей</b> — они не могут менять их у себя. Вы правите настройки, нажав «Настройки» в шапке сайта.</li></ol>
      <label class="chip"><input type="checkbox" id="exportIds" ${state.exportIds ? 'checked' : ''}> включить ID записей (студентов / выпускников / ППС) в bundle.js</label>
      <div class="note warn" style="margin-top:8px">ID-списки заметно увеличивают размер файла, а после публикации доступны всем, у кого есть ссылка на сайт. По умолчанию ID в bundle.js не включаются: данные остаются только агрегатами по ОВПО. ID берутся из исходного Excel: если у среза в таблице выше стоит «нет ID», загрузите его Excel ещё раз — срез обновится на месте. Сайт на GitHub Pages общедоступен по ссылке — для служебных данных используйте закрытый доступ или внутренний хостинг.</div>
      <div class="form-row"><button class="btn" id="exportBundle">Скачать bundle.js</button><button class="btn" id="exportSettings">Скачать settings.js</button><button class="btn danger" id="wipe">Очистить данные в браузере</button></div></div>
    <div class="card" style="margin-top:16px"><h2>Контингент для расчёта % ошибок</h2>
      <div class="sub">Файл Excel со столбцами: ВУЗ (наименование), количество обучающихся, количество выпускников, количество ППС. Загружается один раз, хранится в настройках и публикуется вместе с ними (settings.js / bundle.js) — у всех посетителей проценты одинаковые.</div>
      ${contInfo}
      <div class="form-row"><button class="btn ghost" id="pickCont"${state.locked ? ' disabled' : ''}>Загрузить файл контингента (xlsx)</button><button class="btn ghost" id="contTemplate">Скачать шаблон</button><button class="btn danger" id="contClear"${state.locked || !S.contingent ? ' disabled' : ''}>Удалить контингент</button></div>
      <div class="mini">Столбцы ищутся по названиям («…обучающихся», «…выпускников», «…ППС»), порядок и лишние столбцы не важны; название ВУЗа должно совпадать с названием в срезе (допускается без «Акционерное общество» и т. п.). Файл можно и просто перетащить в окно сайта.</div></div>
    <div class="grid g2" style="margin-top:16px">
      <div class="card"><h2>Какие ОВПО учитывать</h2><div class="sub">Например, только действующие организации</div>
        <div class="note ${S.activeNames ? '' : 'warn'}">${activeInfo}</div>
        <div class="form-row"><button class="btn ghost" id="pickActive"${state.locked ? ' disabled' : ''}>Загрузить список ОВПО (xlsx)</button><button class="btn ghost" id="clearActive"${state.locked ? ' disabled' : ''}>Сбросить список</button></div>
        <div class="mini">В списке названия должны быть в первом столбце (первая строка — заголовок «ОВПО»). Файл можно также перетащить в зону загрузки выше — он распознается автоматически.</div>
        <div class="form-row"><label>Исключить ОВПО, в названии которых есть (через запятую)<input type="text" id="excl" style="width:340px" value="${esc((S.exclude || []).join(', '))}"${state.locked ? ' disabled' : ''}></label></div></div>
      <div class="card"><h2>Веса критериев</h2><div class="sub">Итоговый балл — взвешенное среднее трёх критериев</div>
        <div class="form-row">${crit}</div>
        <div class="form-row"><label>Порог «существенного» изменения балла<input type="number" min="0" step="0.5" style="width:90px" id="trendT" value="${S.trend}"${state.locked ? ' disabled' : ''}></label></div>
        <details><summary>Веса отдельных показателей</summary><div class="tbl-wrap" style="max-height:340px;margin-top:6px"><table><thead><tr><th class="name" style="position:static">Показатель</th><th style="text-align:left">Критерий</th><th>Вес</th></tr></thead><tbody>${indW}</tbody></table></div></details>
        <div class="form-row"><button class="btn ghost" id="resetSettings"${state.locked ? ' disabled' : ''}>Вернуть настройки по умолчанию</button></div></div>
    </div>${methodology}`;
  }

  /* ------------------------------------------------------------ загрузка файлов */
  function parseBundleText(txt) {
    let t = txt.trim(); const i = t.indexOf('{'); const j = t.lastIndexOf('}');
    if (i < 0 || j < 0) throw new Error('не найден JSON');
    return JSON.parse(t.slice(i, j + 1));
  }
  function readNamesList(buf) {
    const wb = XLSX.read(buf, { type: 'array' });
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1, defval: null });
    return rows.map((r) => r[0]).filter((v) => typeof v === 'string' && v.trim()).map((v) => C.norm(v)).filter((v) => !/^(овпо|вуз|организация|наименование)$/i.test(v));
  }
  async function handleFiles(files) {
    const list = Array.from(files);   // копия: поле выбора файла очищается сразу после события
    loading(true, 'Обработка файлов…'); await tick();
    let added = 0, back = 0, upd = null;
    for (const f of list) {
      try {
        if (/\.(js|json)$/i.test(f.name)) {
          const b = parseBundleText(await f.text());
          const have = new Set(state.snaps.map((s) => s.id));
          (b.snapshots || []).forEach((s) => {
            if (!have.has(s.id)) { state.snaps.push(s); added++; return; }
            const o = state.snaps.find((x) => x.id === s.id); if (hasIds(s) && !hasIds(o)) { touchSnap(o, { ids: s.ids, idsOmitted: undefined }); back++; }   // тот же срез, но с ID
          });
          if (b.settings) state.settings = mergeSettings(b.settings);
          toast(`Импортировано срезов: ${added}${back ? `, ID добавлены в срезы: ${back}` : ''}`);
        } else if (/\.xlsx?$/i.test(f.name)) {
          loading(true, `Разбираю «${f.name}»…`); await tick();
          const buf = new Uint8Array(await f.arrayBuffer());
          const snap = C.parseSnapshot(XLSX, buf, f.name);
          if (snap.diag.sheets.every((x) => !x.found)) {
            const pc = C.parseContingent(XLSX, buf);
            if (pc) { if (!lockedMsg()) { state.settings.contingent = { label: f.name, updated: new Date().toISOString(), rows: pc.rows }; toast(`Загружен контингент: ${pc.rows.length} строк`); } continue; }
            const names = readNamesList(buf);
            if (names.length) { state.settings.activeNames = names; toast(`Загружен список ОВПО: ${names.length}`); continue; }
          }
          // тот же файл, а у сохранённого среза нет ID: обновляем срез на месте, без дубля
          const old = hasIds(snap) && state.snaps.find((x) => !hasIds(x) && (sameFile(x.fileName, snap.fileName) || (snap.date && x.date === snap.date)));
          if (old) {
            upd = old.id; state.snaps = state.snaps.map((x) => (x === old ? Object.assign({}, snap, { id: old.id, label: old.label, date: old.date, fieldsBad: old.fieldsBad, fieldsChecked: old.fieldsChecked }) : x));
            toast(`Срез ${old.label} обновлён: добавлено ID — ${fmtN(countIds(snap))}`);
          } else { state.snaps.push(snap); added++; }
          if (snap.diag.warnings.length) toast(`«${f.name}»: ${snap.diag.warnings.length} предупр. — см. «Данные и настройки»`);
        } else toast(`Неподдерживаемый файл: ${f.name}`);
      } catch (e) { console.error(e); toast(`Ошибка при чтении «${f.name}»: ${e.message}`); }
    }
    if (added) { const all = sortedSnaps(); state.cur = all[all.length - 1].id; } else if (upd) state.cur = upd;
    invalidate(); save(); loading(false); render();
  }

  /* ------------------------------------------------------------ рендер и события */
  function render() {
    renderTop();
    const view = $('#view'), D = derive();
    if (!D && state.tab !== 'data') { view.innerHTML = emptyHtml(); bindDrop(); return; }
    const t = state.tab;
    view.innerHTML = t === 'overview' ? viewOverview(D) : t === 'rating' ? viewRating(D) : t === 'unified' ? viewUnified(D) : t === 'dynamics' ? viewDynamics(D) : t === 'vuz' ? viewVuz(D) : t === 'scope' ? viewScope(D) : viewData();
    if (D && (t === 'rating' || t === 'dynamics') && D.H.any) view.insertAdjacentHTML('afterbegin', `<div class="note warn" style="margin-bottom:12px">Часть показателей исключена из расчёта (элементов: ${exclCount()}). Итоги и рейтинги на этой вкладке учитывают настройку. <a href="#" data-tab="scope"><b>Изменить</b></a></div>`);
    if (t === 'scope' && D) fillScope();
    if (t === 'rating') fillRating(D);
    if (t === 'unified') fillUnified(D);
    bindDrop();
  }
  function bindDrop() {
    $$('.drop').forEach((el) => {
      ['dragenter', 'dragover'].forEach((ev) => el.addEventListener(ev, (e) => { e.preventDefault(); el.classList.add('over'); }));
      ['dragleave', 'drop'].forEach((ev) => el.addEventListener(ev, (e) => { e.preventDefault(); el.classList.remove('over'); }));
      el.addEventListener('drop', (e) => handleFiles(e.dataTransfer.files));
    });
  }
  // правка среза создаёт новый объект, чтобы не брались закэшированные расчёты
  const touchSnap = (s, ch) => { state.snaps = state.snaps.map((x) => (x === s ? Object.assign({}, s, ch) : x)); };
  function toggleEdit() {
    if (EDIT) {
      const pub = PUB_SETTINGS ? mergeSettings(PUB_SETTINGS) : null, changed = pub && JSON.stringify(pub) !== JSON.stringify(mergeSettings(state.settings));
      if (changed && !confirm('Есть неопубликованные изменения настроек. При выходе вернутся опубликованные настройки. Чтобы сохранить свои, сначала скачайте settings.js или bundle.js. Выйти?')) return;
      EDIT = false; if (pub) state.settings = pub; if (EDIT_TABS.some(([id]) => id === state.tab)) state.tab = 'overview';
      if (/^#edit$/.test(location.hash) || /[?&]edit/.test(location.search)) { try { history.replaceState(null, '', location.pathname); } catch (e) { /* file:// */ } }
    } else { EDIT = true; state.tab = 'data'; }
    state.locked = !!PUB_SETTINGS && !EDIT;
    try { if (EDIT) localStorage.setItem(LS_EDIT, '1'); else localStorage.removeItem(LS_EDIT); } catch (e) { /* ignore */ }
    if (!EDIT) document.documentElement.dataset.theme = '';
    invalidate(); save(); render(); window.scrollTo(0, 0);
  }
  function changeSettings() { invalidate(); save(); render(); }

  document.addEventListener('click', (e) => {
    const t = e.target.closest('[data-tab],[data-vuz],[data-pick],[data-goto],[data-sort],[data-ucol],[data-del],#pickLink,#pickActive,#clearActive,#exportBundle,#wipe,#resetSettings,#exp-rating,#exp-unified,#themeBtn,#editBtn,#uploadBtn,#scopeAll,#scopeExpand,#scopeCollapse,#pickCont,#contTemplate,#contClear,[data-idstoggle],[data-idsdl],[data-idscopy],#exportSettings');
    if (!e.target.closest('.vsearch')) { const sg = $('#vsug'); if (sg) sg.hidden = true; }
    if (!t) return;
    const D = derive();
    if (t.dataset.tab) { state.tab = t.dataset.tab; render(); window.scrollTo(0, 0); }
    else if (t.dataset.pick) { state.vuz = t.dataset.pick; state.tab = 'vuz'; render(); window.scrollTo(0, 0); }
    else if (t.dataset.goto) { const el = document.getElementById(t.dataset.goto); if (el) el.scrollIntoView({ behavior: 'smooth', block: 'start' }); }
    else if (t.dataset.vuz) { state.vuz = t.dataset.vuz; state.tab = 'vuz'; render(); window.scrollTo(0, 0); }
    else if (t.dataset.sort) {
      const [tb, col] = t.dataset.sort.split(':'), st = state.sort[tb];
      if (st.col === col) st.dir *= -1; else { st.col = col; st.dir = col === 'name' ? 1 : -1; }
      if (D) (tb === 'rating' ? fillRating : fillUnified)(D);
    }
    else if (t.dataset.ucol) { if (lockedMsg()) return; state.settings.ucolOn[t.dataset.ucol] = state.settings.ucolOn[t.dataset.ucol] ? 0 : 1; changeSettings(); }
    else if (t.dataset.del) { state.snaps = state.snaps.filter((s) => s.id !== t.dataset.del); const all = sortedSnaps(); if (state.cur === t.dataset.del) state.cur = all.length ? all[all.length - 1].id : null; changeSettings(); }
    else if (t.id === 'pickLink' || t.id === 'uploadBtn') { e.preventDefault(); $('#fileInput').click(); }
    else if (t.id === 'pickActive') { if (lockedMsg()) return; $('#activeInput').click(); }
    else if (t.id === 'clearActive') { if (lockedMsg()) return; state.settings.activeNames = null; changeSettings(); }
    else if (t.id === 'exportBundle') {
      const withIds = state.exportIds, noIds = withIds ? state.snaps.filter((s) => !hasIds(s)).map((s) => s.label) : [];
      if (noIds.length && !confirm(`${noIds.length === state.snaps.length ? 'Ни в одном срезе нет списков ID' : 'Нет списков ID в срезах'}: ${noIds.join(', ')}. В bundle.js по ним ID не попадут. Чтобы добавить ID, сначала загрузите исходный Excel этих срезов ещё раз. Всё равно скачать?`)) return;
      const snaps = state.snaps.map((s) => { if (withIds) return hasIds(s) ? Object.assign({}, s, { idsOmitted: undefined }) : s; const o = Object.assign({}, s); if (s.ids) { o.idsOmitted = true; o.ids = undefined; } return o; });
      const b = { version: 2, generated: new Date().toISOString(), settings: Object.assign({}, state.settings, { _updated: new Date().toISOString() }), snapshots: snaps };
      download('bundle.js', '/* Данные дашборда ОВПО' + (withIds ? ' (включая ID записей)' : ': только агрегаты по ОВПО, без ID записей') + '. Положите файл в папку data/ */\nwindow.VUZ_BUNDLE = ' + JSON.stringify(b) + ';\n', 'text/javascript');
      toast('bundle.js скачан — положите его в папку data/ и отправьте на GitHub');
    }
    else if (t.id === 'wipe') { if (confirm('Удалить все загруженные срезы и настройки из браузера?')) { try { localStorage.removeItem(LS); } catch (x) { /* ignore */ } state.snaps = []; state.cur = null; state.settings = mergeSettings(null); changeSettings(); } }
    else if (t.id === 'resetSettings') { if (lockedMsg()) return; state.settings = Object.assign(mergeSettings(null), { activeNames: state.settings.activeNames }); changeSettings(); }
    else if (t.dataset.idstoggle) {
      const k = state.vuz + '|' + t.dataset.idstoggle; state.idsOpen[k] = !state.idsOpen[k];
      const box = t.closest('[data-secbox]'); if (box && D) { box.outerHTML = sectionHtml(detCtx(D), state.vuz, box.dataset.secbox); const b = $(`[data-idstoggle="${t.dataset.idstoggle}"]`); if (b) b.focus(); }
    }
    else if (t.dataset.idsdl && D) idsDownload(detCtx(D), t.dataset.idsdl);
    else if (t.dataset.idscopy && D) {
      const [sec, which] = t.dataset.idscopy.split(':'), entries = idEntries(detCtx(D), state.vuz, sec);
      const list = which === 'all' ? Array.from(new Set(entries.flatMap((e) => e.list))) : (entries[+which] || { list: [] }).list;
      copyText(list.join(', '));
    }
    else if (t.id === 'exportSettings') exportSettings();
    else if (t.id === 'pickCont') { if (lockedMsg()) return; $('#contInput').click(); }
    else if (t.id === 'contClear') { if (lockedMsg()) return; state.settings.contingent = null; changeSettings(); }
    else if (t.id === 'contTemplate' && D) contingentTemplate(D);
    else if (t.id === 'scopeAll') {
      if (lockedMsg()) return; state.settings.excl = { sheets: [], tables: [], fields: {} }; invalidate(); save(); fillScope(); }
    else if (t.id === 'scopeExpand' || t.id === 'scopeCollapse') { C.SECTION_DEFS.forEach((s) => { state.scopeOpen[s.id] = t.id === 'scopeExpand'; }); fillScope(); }
    else if (t.id === 'exp-rating' && D) exportRating(D);
    else if (t.id === 'exp-unified' && D) exportUnified(D);
    else if (t.id === 'editBtn') toggleEdit();
    else if (t.id === 'themeBtn') {
      const dark = document.documentElement.dataset.theme !== 'dark';
      document.documentElement.dataset.theme = dark ? 'dark' : ''; try { localStorage.setItem(LS_THEME, dark ? 'dark' : 'light'); } catch (x) { /* ignore */ }
    }
  });
  document.addEventListener('input', (e) => {
    const t = e.target;
    if (t.id === 'q-rating') { state.search.rating = t.value; const D = derive(); if (D) fillRating(D); }
    else if (t.id === 'q-unified') { state.search.unified = t.value; const D = derive(); if (D) fillUnified(D); }
    else if (t.id === 'vq') suggest(t.value);
    else if (t.id === 'scopeQ') { state.scopeQ = t.value; fillScope(); }
  });
  document.addEventListener('change', (e) => {
    const t = e.target;
    if (t.dataset && (t.dataset.sx || t.dataset.tx || t.dataset.ft)) { scopeChange(t); return; }
    if (t.id === 'snapSel') { state.cur = t.value; state.cmp = 'auto'; state.det = null; invalidate(); save(); render(); }
    else if (t.id === 'cmpSel') { state.cmp = t.value; invalidate(); render(); }
    else if (t.id === 'fileInput') { handleFiles(Array.from(t.files)); t.value = ''; }
    else if (t.id === 'activeInput') {
      const f = t.files[0]; if (!f) return;
      if (lockedMsg()) return;
      f.arrayBuffer().then((b) => { const names = readNamesList(new Uint8Array(b)); state.settings.activeNames = names; toast(`Загружен список ОВПО: ${names.length}`); changeSettings(); }); t.value = '';
    }
    else if (t.id === 'exportIds') { state.exportIds = t.checked; try { localStorage.setItem(LS_IDS, t.checked ? '1' : '0'); } catch (x) { /* ignore */ } }
    else if (t.id === 'unifiedView') { state.unifiedView = t.value; const D = derive(); if (D) fillUnified(D); }
    else if (t.id === 'contInput') { const f = t.files[0]; t.value = ''; if (f) loadContingent(f); }
    else if (t.id === 'dynMetric') { state.dynMetric = t.value; render(); }
    else if (t.id === 'vuzSel') { state.vuz = t.value; render(); }
    else if (t.id === 'detSel') { state.det = t.value; render(); }
    else if (t.id === 'allSnaps') { state.allSnaps = t.checked; render(); }
    else if (t.dataset.fbad || t.dataset.fall) { const s = state.snaps.find((x) => x.id === (t.dataset.fbad || t.dataset.fall)), n = t.value === '' ? undefined : Math.max(0, Math.round(Number(t.value) || 0)); if (s) { touchSnap(s, { [t.dataset.fbad ? 'fieldsBad' : 'fieldsChecked']: n }); changeSettings(); } }
    else if (t.id === 'excl') { if (lockedMsg()) { render(); return; } state.settings.exclude = t.value.split(',').map((x) => x.trim()).filter(Boolean); changeSettings(); }
    else if (t.id === 'trendT') { if (lockedMsg()) { render(); return; } state.settings.trend = Math.max(0, Number(t.value) || 0); changeSettings(); }
    else if (t.dataset.cw) { if (lockedMsg()) { render(); return; } state.settings.critWeights[t.dataset.cw] = Math.max(0, Number(t.value) || 0); changeSettings(); }
    else if (t.dataset.iw) { if (lockedMsg()) { render(); return; } state.settings.indWeights[t.dataset.iw] = Math.max(0, Number(t.value) || 0); changeSettings(); }
    else if (t.dataset.lbl) { const s = state.snaps.find((x) => x.id === t.dataset.lbl); if (s) { touchSnap(s, { label: t.value || s.label }); changeSettings(); } }
    else if (t.dataset.date) { const s = state.snaps.find((x) => x.id === t.dataset.date); if (s) { touchSnap(s, { date: t.value || null }); changeSettings(); } }
  });
  function suggest(q) {
    const D = derive(), box = $('#vsug'); if (!D || !box) return;
    const toks = C.key(q).split(' ').filter(Boolean);
    if (!toks.length) { box.hidden = true; state.sug = { list: [], idx: 0 }; return; }
    const list = D.uni.rows.filter((r) => { const k = C.key(r.name); return toks.every((t) => k.includes(t)); });
    state.sug = { list: list.slice(0, 12).map((r) => r.key), idx: 0 };
    box.innerHTML = list.length
      ? list.slice(0, 12).map((r, i) => `<div class="sug-item${i === 0 ? ' on' : ''}" data-pick="${esc(r.key)}"><span>${esc(shortName(r.name))}</span><span class="muted">№${r.rank}</span></div>`).join('') + (list.length > 12 ? `<div class="sug-item muted">…и ещё ${list.length - 12}. Уточните запрос</div>` : '')
      : '<div class="sug-item muted">Ничего не найдено</div>';
    box.hidden = false;
  }
  document.addEventListener('keydown', (e) => {
    if (e.target.id !== 'vq') return;
    const box = $('#vsug'), n = state.sug.list.length;
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      e.preventDefault(); if (!n) return;
      state.sug.idx = (state.sug.idx + (e.key === 'ArrowDown' ? 1 : -1) + n) % n;
      $$('.sug-item', box).forEach((el, i) => el.classList.toggle('on', i === state.sug.idx));
    } else if (e.key === 'Enter') {
      e.preventDefault(); if (n) { state.vuz = state.sug.list[state.sug.idx]; render(); window.scrollTo(0, 0); }
    } else if (e.key === 'Escape') box.hidden = true;
  });
  document.addEventListener('toggle', (e) => { const el = e.target; if (!el.matches) return; if (el.matches('details.scope-sec')) state.scopeOpen[el.dataset.sec] = el.open; else if (el.id === 'comp') state.compOpen = el.open; else if (el.dataset.k) state.open[el.dataset.k] = el.open; }, true);
  // перетаскивание файла в любое место окна
  window.addEventListener('dragover', (e) => e.preventDefault());
  window.addEventListener('drop', (e) => { if (!e.target.closest('.drop')) { e.preventDefault(); if (e.dataTransfer.files.length) handleFiles(e.dataTransfer.files); } });

  /* ------------------------------------------------------------ старт */
  load(); render(); IDS.restore();
  window.__vuzdash = { state, derive, handleFiles, shortName };   // для отладки и тестов
})();
