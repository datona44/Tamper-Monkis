// ==UserScript==
// @name         FCLM Roster Dashboard (Turnos N/D)
// @namespace    https://fclm-portal.amazon.com/
// @version      1.13.0
// @description  Panel flotante con el roster por turno (NA/NB/NJ/NR/NX/N5 y DA/DB/DJ/DR/DX/D5): foto, login, nombre, manager y check-in. HC de Operaciones (Inbound/Outbound) separado de Support, filtro multi-manager, resumen por manager, AA nuevos, copiar logins y CSV.
// @author       datonat
// @match        https://fclm-portal.amazon.com/*
// @match        https://fclm-portal-iad.iad.proxy.amazon.com/*
// @match        https://fclm-portal-dub.dub.proxy.amazon.com/*
// @match        https://fclm-portal-nrt.nrt.proxy.amazon.com/*
// @grant        GM_getValue
// @grant        GM_setValue
// @grant        GM_xmlhttpRequest
// @connect      raw.githubusercontent.com
// @run-at       document-idle
// @homepageURL  https://github.com/datona44/Tamper-Monkis
// @updateURL    https://raw.githubusercontent.com/datona44/Tamper-Monkis/main/FCLM_Roster_Dashboard.user.js
// @downloadURL  https://raw.githubusercontent.com/datona44/Tamper-Monkis/main/FCLM_Roster_Dashboard.user.js
// @noframes
// ==/UserScript==
// CHANGELOG v1.13.0: Modo Zone RA: copiar un login ya no lo marca como usado; la selección, el área y las ✓ solo funcionan en Modo Zone RA. Shift+clic selecciona un rango de AA de una sola vez.
// CHANGELOG v1.12.0: Interfaz simplificada: vistas rápidas (Faltas, Disponibles, TE, Nuevos), 4 indicadores fijos y alertas solo cuando hay; calendario oficial incluido para todos; TE desde Excel; menú Copiar único; botón ❓ Ayuda; tolerancia 10 min.
// CHANGELOG v1.11.0: TE por día (cargar logins para mañana u otra fecha), botón para copiar Badges, detección de descanso ponderada por HC de la letra y etiqueta NH (New Hire, 0–2 días).
// CHANGELOG v1.10.2: Botones en la parte inferior para quitar todas las palomitas ✓ del turno (o solo las de la lista visible).
// CHANGELOG v1.10.1: Cada AA muestra su Badge (en lugar del Employee ID) y se copia con un clic.
// CHANGELOG v1.10.0: Búsqueda múltiple: pega varios logins / IDs (o una columna de Excel) o carga un .xlsx / .csv y verás exactamente esos AA, con la lista de no encontrados.
// CHANGELOG v1.9.0: Tiempo extra: calendario por letra, detección automática de letras en descanso y lista de TE confirmado (no shows). Las faltas solo cuentan el HC programado.
// CHANGELOG v1.8.0: Controles compactos (⚙ Más), barra de filtros activos con Restablecer, agrupar tarjetas y nombre de área en cada grupo copiado (plan Zone RA + CSV).
// CHANGELOG v1.7.1: Funciona también en las URLs regionales de FCLM (iad / dub / nrt).
// CHANGELOG v1.7.0: Modo Seleccionar para copiar varios logins (Zone RA) y palomita ✓ de "ya usado" por turno.
// CHANGELOG v1.6.0: Nuevos: ordenar por antigüedad (menos días ↔ más días) con un clic.
// CHANGELOG v1.5.0: Banner de actualización cuando hay una versión nueva en GitHub · botón "Buscar actualización".
// CHANGELOG v1.4.1: Actualización automática desde GitHub.
// CHANGELOG v1.4.0: Support (1393, 1299070) fuera del HC de Operaciones · filtro de varios managers.
// CHANGELOG v1.3.0: Búsqueda por nombre/login/ID con Enter o botón.

(function () {
  'use strict';
  if (window.top !== window.self) return;

  /* ============================== CONFIG ============================== */
  const VERSION = '1.13.0';
  const WH = (new URLSearchParams(location.search).get('warehouseId') || 'TLC1').toUpperCase();
  const DEFAULT_LETTERS = ['A', 'B', 'J', 'R', 'X', '5'];   // NA NB NJ NR NX N5 / DA DB DJ DR DX D5
  const ROSTER_TTL_H = 12;                                   // el roster se descarga 1 vez cada 12 h
  const ATT_CACHE_MIN = 3;                                   // reusar checadas si tienen < 3 min
  const AUTO_REFRESH_MIN = 5;
  // Departamentos (Dept ID del Employee Roster)
  // Dept ID -> grupo. Operaciones = Inbound + Outbound. Support NO cuenta en el HC de Operaciones.
  const DEPT_MAP = {
    '1299010': 'ib',   // Inbound
    '1299040': 'ob',   // Outbound
    '1393': 'sup',     // FC Support
    '1299070': 'sup',  // FC Support
  };
  const GROUPS = {
    ib:  { label: 'Inbound',  short: 'IB',  cls: 'ib',  ops: true },
    ob:  { label: 'Outbound', short: 'OB',  cls: 'ob',  ops: true },
    sup: { label: 'Support',  short: 'SUP', cls: 'sup', ops: false },
  };
  const DEPT_KEYS = ['ops', 'ib', 'ob', 'sup', 'other'];
  const GROUP_BY = { none: 'Sin agrupar', prog: 'Programado / TE', mgr: 'Manager', status: 'Estado', shift: 'Turno', dept: 'Departamento', area: 'Área Zone RA' };
  const NEW_DAYS = 30;
  // Tiempo extra (TE)
  // Detección automática de descanso, ponderada por HC de la letra: en letras chicas, pocos TE suben mucho el %
  const AUTO_REST_STEPS = [[20, 0.55], [40, 0.45], [80, 0.35], [Infinity, 0.25]];   // [HC máximo, umbral]
  const AUTO_REL = 0.60;          // ...y además por debajo del 60% de la asistencia de la letra más completa del turno
  const restThr = n => AUTO_REST_STEPS.find(([m]) => n <= m)[1];
  const NH_DAYS = 2;              // New Hire: 0 a 2 días desde su ingreso
  const AUTO_MIN_N = 5;           // ...y al menos 5 AA en roster
  const AUTO_AFTER_MIN = 60;      // ...y solo después de 60 min de iniciado el turno
  const DEDUCE_DAYS = 14;         // historial para deducir el calendario
  const DEDUCE_THR = 0.40;        // un día cuenta como laboral si asistió >= 40% de la letra
  const DOW = ['Dom', 'Lun', 'Mar', 'Mié', 'Jue', 'Vie', 'Sáb'];
  // Calendario OFICIAL por letra (día en que INICIA el turno · 0=Dom … 6=Sáb).
  // TLC1: deducido de la asistencia real del 06 al 19 dic 2026. Llega a todos con la actualización de GitHub;
  // si alguien lo cambia en 📅 Calendario, el ajuste queda solo en su navegador.
  const OFFICIAL_CAL = {
    TLC1: {
      NA: [0, 1, 2, 3], NB: [3, 4, 5, 6], NJ: [0, 1, 2, 4], NR: [0, 1, 2, 5], NX: [1, 4, 5, 6], N5: [2, 4, 5, 6], NC: [1, 2, 4, 5],
      DA: [0, 1, 2, 3], DB: [3, 4, 5, 6], DJ: [0, 1, 2, 4], DR: [0, 1, 2, 5], DX: [1, 4, 5, 6], D5: [2, 4, 5, 6], DC: [1, 2, 4, 5], DE: [1, 2, 3, 4, 5],
    },
  };                                       // AA "Nuevo" si ingresó hace menos de N días
  // [offsetDía, hora, minuto] relativo a la FECHA DE INICIO del turno
  const SHIFTS = {
    D: { label: 'Día',   end: [0, 19, 0], qs: [0, 5, 30],  qe: [0, 19, 30] },
    N: { label: 'Noche', end: [1, 5, 30], qs: [0, 17, 30], qe: [1, 7, 0] },
  };
  const UPDATE_URL = 'https://raw.githubusercontent.com/datona44/Tamper-Monkis/main/FCLM_Roster_Dashboard.user.js';
  const UPDATE_CHECK_MIN = 30;                               // revisar GitHub como máximo cada 30 min
  const PHOTO = id => `https://badgephotos.corp.amazon.com/?employeeid=${encodeURIComponent(id)}`;

  /* ============================== STORAGE ============================== */
  /*STORE_START*/
  const hasGM = typeof GM_getValue === 'function' && typeof GM_setValue === 'function';
  const store = {
    get(k, d) {
      try {
        const raw = hasGM ? GM_getValue(k) : window.localStorage.getItem('frd_' + k);
        return raw == null ? d : JSON.parse(raw);
      } catch (e) { return d; }
    },
    set(k, v) {
      try {
        const s = JSON.stringify(v);
        if (hasGM) GM_setValue(k, s); else window.localStorage.setItem('frd_' + k, s);
      } catch (e) { console.warn('[FRD] no se pudo guardar', k, e); }
    },
  };
  /*STORE_END*/

  /* ============================== STATE ============================== */
  const DEF = {
    min: false, x: null, y: 70, w: 1080, h: 700,
    letters: DEFAULT_LETTERS.slice(), status: 'all', sort: 'name', view: 'grid',
    others: false, auto: true, tol: 10, dept: 'ops', hideUsed: false, sep: 'nl', group: 'none', more: false, area: '',
  };
  const S = Object.assign({}, DEF, store.get('ui', {}), { type: 'D', date: new Date(), manual: false, mgrs: [], q: '', selMode: false, sel: new Set(), collapsed: new Set() });
  { // Migración a v1.12: tolerancia 10 min, sin vista Mgr (ahora "Agrupar por manager"), sin "otros turnos"
    const u = store.get('ui', {});
    if (Object.keys(u).length && (u.cfgV || 0) < 2) { if (S.tol === 5) S.tol = 10; if (S.view === 'mgr') { S.view = 'grid'; S.group = 'mgr'; } }
    S.cfgV = 2; S.others = false; if (S.copyKind !== 'badge') S.copyKind = 'login';
  }
  const save = () => store.set('ui', {
    min: S.min, x: S.x, y: S.y, w: S.w, h: S.h, letters: S.letters, status: S.status,
    sort: S.sort, view: S.view, others: S.others, auto: S.auto, tol: S.tol, dept: S.dept, hideUsed: S.hideUsed, sep: S.sep, group: S.group, more: S.more, area: S.area, cfgV: S.cfgV, copyKind: S.copyKind,
  });
  const D = { roster: [], rosterTs: 0, byId: new Map(), att: null, attMap: new Map(), loaded: false, reqId: 0 };

  /* ============================== UTILS ============================== */
  const pad = n => String(n).padStart(2, '0');
  const ymd = d => `${d.getFullYear()}/${pad(d.getMonth() + 1)}/${pad(d.getDate())}`;
  const iso = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  const hm = d => `${pad(d.getHours())}:${pad(d.getMinutes())}`;
  const dt = d => `${iso(d)} ${hm(d)}`;
  const sod = d => { const x = new Date(d); x.setHours(0, 0, 0, 0); return x; };
  const addDays = (d, n) => { const x = new Date(d); x.setDate(x.getDate() + n); return x; };
  const at = (date, arr) => { const x = addDays(sod(date), arr[0]); x.setHours(arr[1], arr[2], 0, 0); return x; };
  const clamp = (v, a, b) => Math.max(a, Math.min(b, v));
  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const fmtName = s => (s || '').replace(/\s*,\s*/, ', ');
  const initials = s => (s || '?').split(/[,\s]+/).filter(Boolean).slice(0, 2).map(w => w[0]).join('').toUpperCase();
  const parseISO = s => { const p = s.split('-').map(Number); return new Date(p[0], p[1] - 1, p[2]); };
  const fmtTs = ts => { const d = new Date(ts); return `${pad(d.getDate())}/${pad(d.getMonth() + 1)} ${hm(d)}`; };
  const code2 = e => (e.shift || '').slice(0, 2).toUpperCase();
  const parseYMD = s => { const m = /(\d{4})\D(\d{1,2})\D(\d{1,2})/.exec(s || ''); return m ? new Date(+m[1], +m[2] - 1, +m[3]) : null; };
  const grpOf = e => DEPT_MAP[String(e.dept || '').trim()] || 'other';
  const deptInfo = e => GROUPS[grpOf(e)] || null;
  const deptLabel = e => (deptInfo(e) || {}).label || (e.dept ? 'Otro' : '');
  const matchDept = e => { const g = grpOf(e); return S.dept === 'ops' ? !!(GROUPS[g] && GROUPS[g].ops) : g === S.dept; };
  const deptName = () => S.dept === 'ops' ? 'Operaciones (IB+OB)' : S.dept === 'other' ? 'Otros deptos' : GROUPS[S.dept].label;
  const deptShort = () => S.dept === 'ops' ? 'Ops' : S.dept === 'other' ? 'Otros' : GROUPS[S.dept].label;
  const codesOf = g => Object.keys(DEPT_MAP).filter(k => DEPT_MAP[k] === g).join(', ');
  function normDept() {
    const legacy = { all: 'ops', '1299010': 'ib', '1299040': 'ob' };   // valores guardados por v1.2/v1.3
    if (legacy[S.dept]) S.dept = legacy[S.dept];
    if (!DEPT_KEYS.includes(S.dept)) S.dept = 'ops';
  }
  // Managers (selección múltiple; vacío = todos)
  const mgrSet = () => S.mgrs.length ? new Set(S.mgrs) : null;
  const byMgr = list => { const m = mgrSet(); return m ? list.filter(x => m.has(x.e.mgr)) : list; };
  const csvq = v => { v = v == null ? '' : String(v); return /[",\n\r]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; };
  const tdLink = id => `/employee/timeDetails?employeeId=${encodeURIComponent(id)}&warehouseId=${WH}&spanType=Day&startDateDay=${encodeURIComponent(ymd(S.date))}`;

  // Día 05:30–19:00 · Noche 19:00–05:30 (la noche usa la fecha en que inicia)
  function detectShift(now = new Date()) {
    const m = now.getHours() * 60 + now.getMinutes();
    if (m >= 19 * 60) return { type: 'N', date: sod(now) };
    if (m < 5 * 60 + 30) return { type: 'N', date: addDays(sod(now), -1) };
    return { type: 'D', date: sod(now) };
  }

  // Fecha de inicio más reciente para el tipo de turno elegido manualmente
  function defaultDate(type, now = new Date()) {
    const m = now.getHours() * 60 + now.getMinutes();
    if (type === 'N') return m < 5 * 60 + 30 ? addDays(sod(now), -1) : sod(now);
    return sod(now);
  }

  function parseCSV(text) {
    const rows = []; let row = [], f = '', q = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (q) {
        if (ch === '"') { if (text[i + 1] === '"') { f += '"'; i++; } else q = false; }
        else f += ch;
      } else if (ch === '"') q = true;
      else if (ch === ',') { row.push(f); f = ''; }
      else if (ch === '\n' || ch === '\r') {
        if (ch === '\r' && text[i + 1] === '\n') i++;
        row.push(f); if (row.length > 1 || row[0] !== '') rows.push(row); row = []; f = '';
      } else f += ch;
    }
    if (f !== '' || row.length) { row.push(f); rows.push(row); }
    return rows;
  }

  // "11/26/26, 3:00 PM" (con U+202F) -> Date local
  function parsePunch(s) {
    s = String(s).replace(/[\u202f\u00a0]/g, ' ').trim();
    const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4}),?\s+(\d{1,2}):(\d{2})(?::\d{2})?\s*([AaPp])?/);
    if (!m) return null;
    let y = +m[3]; if (y < 100) y += 2000;
    let h = +m[4];
    if (m[6]) { const p = m[6].toUpperCase(); if (p === 'P' && h < 12) h += 12; if (p === 'A' && h === 12) h = 0; }
    return new Date(y, +m[1] - 1, +m[2], h, +m[5]);
  }

  /* ============================== DATA ============================== */
  // Reintenta fallas de red momentáneas (no errores HTTP)
  async function getRetry(url, tries = 3) {
    for (let i = 1; ; i++) {
      try { return await fetch(url, { credentials: 'include' }); }
      catch (e) {
        if (i >= tries) throw new Error('Sin conexión con FCLM (' + e.message + '). Usa ⟳ Actualizar o recarga la página.');
        await new Promise(r => setTimeout(r, 1200 * i));
      }
    }
  }
  async function fetchRoster() {
    const q = new URLSearchParams({
      warehouseId: WH, employeeStatusActive: 'true', _employeeStatusActive: 'on',
      _employeeStatusLeaveOfAbsence: 'on', _employeeStatusExempt: 'on',
      employeeTypeAmzn: 'true', _employeeTypeAmzn: 'on', employeeTypeTemp: 'true', _employeeTypeTemp: 'on',
      employeeType3Pty: 'true', _employeeType3Pty: 'on', hideColumns: '', submit: 'true',
    });
    const r = await getRetry('/employee/employeeRoster?' + q.toString());
    if (!r.ok) throw new Error('Roster HTTP ' + r.status);
    const doc = new DOMParser().parseFromString(await r.text(), 'text/html');
    const t = doc.querySelector('table.employeeList');
    if (!t || !t.tHead) throw new Error('No se encontró la tabla del Employee Roster (¿sesión de Midway expirada? recarga la página)');
    const heads = [...t.tHead.rows[0].cells].map(c => c.textContent.trim());
    const ix = n => heads.indexOf(n);
    const I = {
      id: ix('Employee ID'), login: ix('User ID'), name: ix('Employee Name'), badge: ix('Badge Barcode ID'),
      start: ix('Employment Start Date'), type: ix('Employment Type'), mgr: ix('Manager Name'),
      job: ix('Job Title'), shift: ix('Shift Pattern'), dept: ix('Department ID'),
    };
    const list = [];
    for (const tr of t.tBodies[0].rows) {
      const c = k => (I[k] >= 0 && tr.cells[I[k]]) ? tr.cells[I[k]].textContent.trim() : '';
      const id = c('id'); if (!id) continue;
      list.push({ id, login: c('login'), name: c('name'), badge: c('badge'), start: c('start'), type: c('type'), mgr: c('mgr'), job: c('job'), shift: c('shift'), dept: c('dept') });
    }
    if (!list.length) throw new Error('El roster regresó vacío');
    return list;
  }

  async function fetchAttendance(type, date) {
    const s = SHIFTS[type], a = at(date, s.qs), b = at(date, s.qe);
    const q = new URLSearchParams({
      reportFormat: 'CSV', warehouseId: WH, spanType: 'Intraday', startDateDay: ymd(a), maxIntradayDays: '30',
      startDateIntraday: ymd(a), startHourIntraday: String(a.getHours()), startMinuteIntraday: String(a.getMinutes()),
      endDateIntraday: ymd(b), endHourIntraday: String(b.getHours()), endMinuteIntraday: String(b.getMinutes()),
    });
    const r = await getRetry('/reports/employeeAttendance?' + q.toString());
    if (!r.ok) throw new Error('Attendance HTTP ' + r.status);
    const txt = await r.text();
    if (/^\s*</.test(txt)) throw new Error('Attendance no devolvió CSV (¿sesión de Midway expirada? recarga la página)');
    const rows = parseCSV(txt);
    const h = (rows.shift() || []).map(x => x.trim().toLowerCase());
    const I = { id: h.indexOf('employee id'), name: h.indexOf('employee name'), mgr: h.indexOf('manager'), shift: h.indexOf('shift'), type: h.indexOf('punch type'), time: h.indexOf('punch time') };
    if (I.id < 0 || I.time < 0 || I.type < 0) throw new Error('Formato de CSV inesperado: ' + h.join(' | '));
    const out = [];
    for (const row of rows) {
      const t = parsePunch(row[I.time] || ''); if (!t) continue;
      out.push([row[I.id], row[I.name] || '', row[I.mgr] || '', row[I.shift] || '', /^\s*in/i.test(row[I.type]) ? 'In' : 'Out', t.getTime()]);
    }
    return { key: `${type}_${iso(date)}`, ts: Date.now(), from: a.getTime(), to: b.getTime(), rows: out };
  }

  function buildAttMap(att) {
    const m = new Map();
    for (const [id, name, mgr, shift, type, ms] of att.rows) {
      let e = m.get(id);
      if (!e) { e = { name, mgr, shift, punches: [] }; m.set(id, e); }
      e.punches.push({ type, t: new Date(ms) });
    }
    for (const e of m.values()) e.punches.sort((x, y) => x.t - y.t);
    return m;
  }

  function setRoster(o) { D.roster = o.list; D.rosterTs = o.ts; D.byId = new Map(o.list.map(e => [e.id, e])); }

  async function loadRoster(force) {
    const c = store.get('roster_' + WH, null);
    if (!force && c && c.list && c.list.length && 'dept' in c.list[0] && Date.now() - c.ts < ROSTER_TTL_H * 3600e3) { setRoster(c); return; }
    busy('Cargando roster de ' + WH + ' (solo una vez)…');
    try {
      const list = await fetchRoster();
      const obj = { ts: Date.now(), list };
      store.set('roster_' + WH, obj); setRoster(obj); setErr('');
      toast(`Roster cargado: ${list.length} AA`);
    } catch (e) { setErr(e.message); if (c && c.list) setRoster(c); }
    finally { busy(false); }
  }

  async function loadAtt(force) {
    const key = `${S.type}_${iso(S.date)}`;
    const c = store.get('att_' + WH, null);
    if (!force && c && c.key === key && Date.now() - c.ts < ATT_CACHE_MIN * 60000) {
      D.att = c; D.attMap = buildAttMap(c); render(); return;
    }
    const my = ++D.reqId;
    busy('Cargando checadas del turno…');
    try {
      const a = await fetchAttendance(S.type, S.date);
      if (my !== D.reqId) return;
      D.att = a; D.attMap = buildAttMap(a); store.set('att_' + WH, a); setErr('');
    } catch (e) { if (my === D.reqId) setErr(e.message); }
    finally { if (my === D.reqId) { busy(false); render(); } }
  }

  async function ensureLoaded() {
    if (D.loaded) return;
    D.loaded = true;
    await loadRoster(false);
    await loadAtt(false);
  }

  /* ============================== LÓGICA ============================== */
  const ST = {
    none: { label: 'Sin check-in', cls: 'red' },
    in:   { label: 'En piso', cls: 'green' },
    out:  { label: 'Fuera / break', cls: 'amber' },
    left: { label: 'Salió', cls: 'gray' },
  };
  const ST_ORDER = { none: 0, out: 1, in: 2, left: 3 };

  function evalEmp(e, a, end, other) {
    const ps = a ? a.punches : [];
    const fi = ps.find(p => p.type === 'In') || null;
    const last = ps.length ? ps[ps.length - 1] : null;
    const noIn = ps.length > 0 && ps[0].type === 'Out';   // primera checada es Out -> falta el In de entrada
    let st = 'none';
    if (last) st = last.type === 'In' ? 'in' : (last.t.getTime() >= end.getTime() - 45 * 60000 ? 'left' : 'out');
    let late = null;
    const m = /X(\d{2})(\d{2})/.exec(e.shift || '');
    if (!other && fi && m && !noIn) {
      const start = new Date(S.date); start.setHours(+m[1], +m[2], 0, 0);
      late = Math.round((fi.t - start) / 60000);
    }
    const sd = parseYMD(e.start);
    const tenure = sd ? Math.round((sod(S.date) - sd) / 86400000) : null;
    return {
      e, other, ps, noIn, firstIn: fi ? fi.t : (noIn ? ps[0].t : null), last, st, late, isLate: late != null && late > S.tol,
      tenure, isNew: tenure != null && tenure < NEW_DAYS, isNH: tenure != null && tenure <= NH_DAYS,
    };
  }

  /* ---------- Tiempo extra: calendario por letra + detección automática ---------- */
  const lc = v => String(v || '').trim().toLowerCase();
  const offCal = () => OFFICIAL_CAL[WH] || {};
  function getCal() {
    if (!D.cal) { D.calLocal = store.get('cal_' + WH, {}); D.cal = Object.assign({}, offCal(), D.calLocal); }
    return D.cal;
  }
  function saveCal(local) { store.set('cal_' + WH, local); D.cal = null; getCal(); }
  const calSrc = c => (getCal(), D.calLocal && c in D.calLocal) ? 'local' : (c in offCal() ? 'oficial' : 'auto');
  function letterStat() {
    const key = `${S.type}_${iso(S.date)}_${D.att ? D.att.ts : 0}_${D.rosterTs}`;
    if (D._lsKey === key) return D._ls;
    const m = {};
    for (const e of D.roster) {
      const c = code2(e); if (!c[1]) continue;
      const r = m[c] || (m[c] = { t: 0, k: 0 });
      r.t++;
      const a = D.attMap.get(e.id);
      if (a && a.punches.some(p => p.type === 'In')) r.k++;
    }
    D._lsKey = key; D._ls = m;
    return m;
  }
  // ¿La letra trabaja hoy? cal = calendario guardado · auto = deducido de la asistencia actual
  function schedInfo(code) {
    const cal = getCal(), dow = S.date.getDay();
    if (Array.isArray(cal[code])) return { sched: cal[code].includes(dow), src: 'cal' };
    const all = letterStat(), ls = all[code];
    const st = new Date(S.date); st.setHours(code[0] === 'N' ? 19 : 7, 0, 0, 0);
    if (ls && ls.t >= AUTO_MIN_N && Date.now() >= st.getTime() + AUTO_AFTER_MIN * 60000) {
      // Referencia: la letra con mejor asistencia del mismo turno (con al menos 20 AA)
      let ref = 0;
      for (const c in all) if (c[0] === code[0] && all[c].t >= 20) ref = Math.max(ref, all[c].k / all[c].t);
      const pct = ls.k / ls.t, thr = restThr(ls.t);
      if (pct < thr && (!ref || pct < ref * AUTO_REL))
        return { sched: false, src: 'auto', pct: Math.round(pct * 100), thr: Math.round(thr * 100), ref: Math.round(ref * 100), n: ls.t };
      return { sched: true, src: 'auto', pct: Math.round(pct * 100), thr: Math.round(thr * 100), ref: Math.round(ref * 100), n: ls.t };
    }
    return { sched: true, src: 'auto' };
  }

  /* ---------- Lista de TE confirmado (por turno) ---------- */
  const teKeyOf = (type, date) => `${type}_${iso(date)}`;
  const teKey = () => teKeyOf(S.type, S.date);
  const teListFor = key => (store.get('te_' + WH, {})[key]) || [];
  function refreshTE() { D.teList = teListFor(teKey()); D.teSet = new Set(D.teList.map(lc)); }
  // Listas guardadas para hoy en adelante (para mostrarlas en el calendario de TE)
  function teUpcoming() {
    const all = store.get('te_' + WH, {}), today = sod(new Date()).getTime() - 86400000;
    return Object.keys(all).map(k => ({ k, t: k[0], d: parseISO(k.split('_')[1] || ''), n: (all[k] || []).length }))
      .filter(x => x.d && x.d.getTime() >= today && x.n).sort((a, b) => a.d - b.d || a.t.localeCompare(b.t));
  }
  function setTE(list, key) {
    key = key || teKey();
    const all = store.get('te_' + WH, {});
    if (list.length) all[key] = list; else delete all[key];
    const lim = Date.now() - 7 * 86400000;
    for (const k of Object.keys(all)) { const dd = parseISO(k.split('_')[1] || ''); if (!dd || dd.getTime() < lim) delete all[k]; }
    store.set('te_' + WH, all);
    refreshTE();
  }

  function compute() {
    const sel = new Set(S.letters.map(l => S.type + l));
    const end = at(S.date, SHIFTS[S.type].end);
    const att = D.attMap, rows = [], seen = new Set();
    if (!D.teSet) refreshTE();
    const teSet = D.teSet, siCache = {};
    for (const e of D.roster) {
      const c = code2(e), inSel = sel.has(c), conf = teSet.size > 0 && teSet.has(lc(e.login));
      if (!inSel && !conf) continue;
      if (!matchDept(e)) continue;
      const a = att.get(e.id);
      const si = inSel ? (siCache[c] || (siCache[c] = schedInfo(c))) : { sched: false, src: 'te' };
      const checked = !!(a && a.punches.some(p => p.type === 'In'));
      if (!si.sched && !checked && !conf) continue;        // letra en descanso y no vino: no es falta
      seen.add(e.id);
      const x = evalEmp(e, a, end, !inSel);
      x.other = false;
      x.sched = si.sched; x.te = !si.sched; x.teConf = x.te && conf; x.teNoShow = x.teConf && !x.firstIn;
      rows.push(x);
    }
    if (S.others) {
      for (const [id, a] of att) {
        if (seen.has(id) || !a.punches.some(p => p.type === 'In')) continue;
        const e = D.byId.get(id) || { id, login: '', name: a.name, mgr: a.mgr, shift: a.shift, type: '', job: '', badge: '', dept: '' };
        if (!matchDept(e)) continue;
        const x = evalEmp(e, a, end, true);
        x.sched = false; x.te = false;
        rows.push(x);
      }
    }
    return rows;
  }

  /* ---------- Marcas "ya usado" (Zone RA), por turno: tipo + fecha de inicio ---------- */
  const usedKey = () => `${S.type}_${iso(S.date)}`;
  function refreshUsed() { D.used = (store.get('used_' + WH, {})[usedKey()]) || {}; refreshTE(); }
  const isUsedRaw = id => !!(D.used && D.used[id]);
  const isUsed = id => !!S.selMode && isUsedRaw(id);          // las ✓ solo se ven y cuentan en Modo Zone RA
  // Valor guardado: { t: timestamp, a: área Zone RA } (versiones anteriores guardaban solo el número)
  const usedInfo = id => { const v = D.used && D.used[id]; if (!v) return null; return typeof v === 'number' ? { t: v, a: '' } : { t: v.t || 0, a: v.a || '' }; };
  function knownAreas() {
    const all = store.get('used_' + WH, {}), set = new Set();
    for (const k in all) for (const id in all[k]) { const v = all[k][id]; if (v && typeof v === 'object' && v.a) set.add(v.a); }
    return [...set].sort((a, b) => a.localeCompare(b));
  }
  function setUsed(ids, on, area) {
    const all = store.get('used_' + WH, {}), k = usedKey(), m = all[k] || {};
    for (const id of ids) { if (!id) continue; if (on) m[id] = { t: Date.now(), a: String(area || '').trim() }; else delete m[id]; }
    all[k] = m;
    const lim = Date.now() - 7 * 86400000;                      // conserva solo los últimos 7 días
    for (const key of Object.keys(all)) { const dd = parseISO(key.split('_')[1] || ''); if (!dd || dd.getTime() < lim) delete all[key]; }
    store.set('used_' + WH, all);
    refreshUsed();
  }
  const SEPS = { nl: { j: '\n', l: 'Una por línea' }, comma: { j: ', ', l: 'Coma' }, space: { j: ' ', l: 'Espacio' } };

  /* ---------- Búsqueda: solo nombre / login / Employee ID / badge ---------- */
  const norm = v => String(v == null ? '' : v).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim();
  const nameWords = v => norm(v).split(/[\s,.\-]+/).filter(Boolean);

  /* ---------- Búsqueda múltiple (lista pegada / archivo) ---------- */
  const qkey = v => { let t = norm(v); if (/^\d+(\.\d+)?e\+?\d+$/.test(t)) t = Number(t).toFixed(0); return t.replace(/\.0+$/, ''); };
  const nameKeys = n => {
    const p = String(n || '').split(','), a = norm(p[0]).replace(/[^a-z0-9]/g, ''), b = norm(p.slice(1).join(' ')).replace(/[^a-z0-9]/g, '');
    return b ? [a + b, b + a] : (a ? [a] : []);
  };
  function getIdx() {
    if (D._idx && D._idxTs === D.rosterTs) return D._idx;
    const m = new Map(), put = (k, e) => { if (k && !m.has(k)) m.set(k, e); };
    for (const e of D.roster) {
      put(qkey(e.login), e); put(qkey(e.id), e); put(qkey(e.id).replace(/^0+/, ''), e); put(qkey(e.badge), e);
      for (const nk of nameKeys(e.name)) put('n:' + nk, e);
    }
    D._idx = m; D._idxTs = D.rosterTs;
    return m;
  }
  // Token exacto -> AA (login, Employee ID, badge; con allowName también "Apellido,Nombre" completo)
  function lookup(tok, allowName) {
    const k = qkey(tok); if (!k) return null;
    const idx = getIdx();
    let e = idx.get(k) || idx.get(k.replace(/^0+/, '')) || (allowName ? idx.get('n:' + k.replace(/[^a-z0-9]/g, '')) : null);
    if (!e) {
      const raw = String(tok).trim(), a = D.attMap.get(raw);
      if (a) e = { id: raw, login: '', name: a.name, mgr: a.mgr, shift: a.shift, type: '', job: '', badge: '', dept: '' };
    }
    return e || null;
  }
  // Una línea / celda: completa primero (nombre "Apellido,Nombre"), si no, pieza por pieza
  function matchLine(line) {
    const e = lookup(line, true); if (e) return { hits: [e], miss: [] };
    const pcs = line.split(/[,\s]+/).filter(Boolean);
    if (pcs.length < 2) return { hits: [], miss: [line], single: true };
    const hits = [], miss = [];
    for (const pc of pcs) { const x = lookup(pc, false); if (x) hits.push(x); else miss.push(pc); }
    return { hits, miss, single: false };
  }
  const STOP = new Set(['login', 'logins', 'user', 'userid', 'usuario', 'alias', 'nombre', 'name', 'employee', 'empleado', 'manager', 'badge', 'turno', 'shift', 'area', 'id', 'dept', 'puesto', 'estado']);
  // En archivos solo se reportan como 'no encontrados' las celdas con forma de login (minúsculas) o de Employee ID / badge
  const plausible = t => (/^[a-z][a-z0-9]{2,11}$/.test(t) && !STOP.has(t)) || /^\d{6,10}$/.test(t);
  const shortTxt = (v, n) => { v = String(v || ''); return v.length > n ? v.slice(0, n - 1) + '…' : v; };

  function searchList() {
    const raw = String(S.q || '').trim();
    if (!raw && !S.qFile) return [];
    const sel = new Set(S.letters.map(l => S.type + l));
    const end = at(S.date, SHIFTS[S.type].end);
    const mk = e => evalEmp(e, D.attMap.get(e.id), end, !sel.has(code2(e)));

    // 1) Modo lista: archivo, o texto con separadores (salto de línea, tab, ; o ,)
    const listMode = !!S.qFile || /[\r\n\t;,]/.test(raw);
    const order = [], seenIds = new Set(); let miss = [];
    const add = e => { if (!seenIds.has(e.id)) { seenIds.add(e.id); order.push(e); } };
    let useList = false;
    if (listMode) {
      const lines = S.qFile ? S.qFile.lines : raw.split(/[\r\n\t;]+/).map(x => x.trim()).filter(Boolean);
      for (const ln of lines) {
        const r = matchLine(ln);
        r.hits.forEach(add);
        if (!S.qFile) miss.push(...r.miss);
        else if (r.single) miss.push(...r.miss.filter(plausible));       // en archivos solo celdas que parecen login / ID
      }
      useList = !!S.qFile || order.length > 0;
    } else {
      // Texto con espacios: es lista si las piezas son logins / IDs exactos
      const pcs = raw.split(/\s+/).filter(Boolean), hits = pcs.map(pc => lookup(pc, false)), n = hits.filter(Boolean).length;
      if (n && (n === pcs.length || n >= 2)) { hits.forEach(e => e && add(e)); miss = pcs.filter((pc, k) => !hits[k]); useList = true; }
    }
    if (useList) {
      D.lastSearch = { mode: 'list', miss: [...new Set(miss)], file: S.qFile ? S.qFile.name : '' };
      return order.map(mk);                                  // en el orden de tu lista
    }

    // 2) Modo nombre: cada palabra es el INICIO de una palabra del nombre ("dan mart" -> Martinez,Daniel)
    //    Con una sola palabra también acepta login / ID que empiecen igual ("tata" -> tataleja)
    D.lastSearch = { mode: 'name', miss: [] };
    const words = norm(raw).split(/[\s,;]+/).filter(Boolean);
    if (!words.length) return [];
    const pool = D.roster.slice();
    for (const [id, a] of D.attMap) if (!D.byId.has(id)) pool.push({ id, login: '', name: a.name, mgr: a.mgr, shift: a.shift, type: '', job: '', badge: '', dept: '' });
    const ids = e => [norm(e.login), norm(e.id), norm(e.badge)].filter(Boolean);
    const hits = pool.filter(e => {
      const nw = nameWords(e.name);
      if (words.every(w => nw.some(x => x.startsWith(w)))) return true;
      return words.length === 1 && ids(e).some(x => x.startsWith(words[0]));
    });
    const rows = hits.map(mk);
    const st = S.status; S.status = 'all';
    try { return applyFilters(rows); } finally { S.status = st; }
  }

  /* ---------- Leer Excel (.xlsx) / CSV / TXT sin librerías ---------- */
  async function readXlsx(buf) {
    const u8 = new Uint8Array(buf), dv = new DataView(buf);
    let eocd = -1;
    for (let i = u8.length - 22; i >= Math.max(0, u8.length - 65557); i--) if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    if (eocd < 0) throw new Error('el archivo no parece un .xlsx válido');
    const cnt = dv.getUint16(eocd + 10, true); let off = dv.getUint32(eocd + 16, true);
    const files = {}, td = new TextDecoder();
    for (let k = 0; k < cnt; k++) {
      if (dv.getUint32(off, true) !== 0x02014b50) break;
      const method = dv.getUint16(off + 10, true), csize = dv.getUint32(off + 20, true);
      const nlen = dv.getUint16(off + 28, true), xlen = dv.getUint16(off + 30, true), clen = dv.getUint16(off + 32, true), lho = dv.getUint32(off + 42, true);
      files[td.decode(u8.subarray(off + 46, off + 46 + nlen))] = { method, csize, lho };
      off += 46 + nlen + xlen + clen;
    }
    const read = async name => {
      const f = files[name]; if (!f) return null;
      const st = f.lho + 30 + dv.getUint16(f.lho + 26, true) + dv.getUint16(f.lho + 28, true);
      const data = u8.subarray(st, st + f.csize);
      if (f.method === 0) return td.decode(data);
      if (f.method !== 8) throw new Error('compresión no soportada');
      if (typeof DecompressionStream !== 'function') throw new Error('este navegador no puede leer .xlsx; guárdalo como .csv');
      const out = await new Response(new Blob([data]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).arrayBuffer();
      return td.decode(out);
    };
    const xml = t => new DOMParser().parseFromString(t, 'application/xml');
    const ssT = await read('xl/sharedStrings.xml');
    const ss = ssT ? [...xml(ssT).getElementsByTagName('si')].map(si => [...si.getElementsByTagName('t')].map(t => t.textContent).join('')) : [];
    const sheets = Object.keys(files).filter(n => /^xl\/worksheets\/sheet\d+\.xml$/.test(n)).sort((a, b) => parseInt(a.replace(/\D/g, ''), 10) - parseInt(b.replace(/\D/g, ''), 10));
    if (!sheets.length) throw new Error('no se encontraron hojas en el archivo');
    const cells = [];
    for (const sn of sheets) {
      const d = xml(await read(sn));
      for (const c of d.getElementsByTagName('c')) {
        const t = c.getAttribute('t'); let v;
        if (t === 'inlineStr') v = [...c.getElementsByTagName('t')].map(x => x.textContent).join('');
        else { const ve = c.getElementsByTagName('v')[0]; if (!ve) continue; v = ve.textContent; if (t === 's') v = ss[+v] || ''; }
        v = String(v || '').trim();
        if (v) cells.push(v);
      }
    }
    return cells;
  }

  async function loadListFile(f) {
    if (!f) return;
    const n = f.name.toLowerCase();
    try {
      busy('Leyendo ' + f.name + '…');
      let lines;
      if (/\.(xlsx|xlsm)$/.test(n)) lines = await readXlsx(await f.arrayBuffer());
      else if (/\.xls$/.test(n)) throw new Error('el formato .xls antiguo no es compatible: guárdalo como .xlsx o .csv');
      else if (/\.csv$/.test(n)) lines = parseCSV((await f.text()).replace(/^\ufeff/, '')).flat().map(x => String(x).trim()).filter(Boolean);
      else lines = (await f.text()).split(/[\r\n\t;]+/).map(x => x.trim()).filter(Boolean);
      if (!lines.length) throw new Error('el archivo está vacío');
      S.qFile = { name: f.name, lines };
      S.q = '📂 ' + f.name;
      $('#qI').value = S.q;
      if (S.view === 'mgr') S.view = S.prevView || 'grid';
      render();
      $('#body').scrollTop = 0;
      const L = D.lastSearch || {};
      toast(`${f.name}: ${(D.lastList || []).length} AA encontrados${L.miss && L.miss.length ? ' · ' + L.miss.length + ' no encontrados' : ''}`);
    } catch (e) { toast('No se pudo leer el archivo: ' + e.message); }
    finally { busy(false); const fi = $('#qFileI'); if (fi) fi.value = ''; }
  }

  function applySearch() {
    const v = $('#qI').value.trim();
    if (!v) { clearSearch(); return; }
    if (!(S.qFile && v === S.q)) S.qFile = null;
    S.q = v;
    if (S.view === 'mgr') S.view = S.prevView || 'grid';
    render();
    $('#body').scrollTop = 0;
    const n = (D.lastList || []).length, L = D.lastSearch || {};
    if (L.mode === 'list') toast(`${n} AA encontrados${L.miss.length ? ' · ' + L.miss.length + ' no encontrados' : ''}`);
    else toast(n ? `${n} coincidencia${n === 1 ? '' : 's'}` : 'Sin coincidencias');
  }

  function clearSearch(silent) {
    S.q = ''; S.qFile = null;
    if (root && $('#qI')) $('#qI').value = '';
    if (!silent) render();
  }

  function applyFilters(rows) {
    const s = S.status;
    const r = rows.filter(x => {
      if (s === 'checked' && !x.firstIn) return false;
      if ((s === 'none' || s === 'in' || s === 'out' || s === 'left') && x.st !== s) return false;
      if ((s === 'none' || s === 'checked') && x.te) return false;          // faltas/asistencia = solo HC programado
      if (s === 'te' && !(x.te && x.firstIn)) return false;
      if (s === 'tens' && !x.teNoShow) return false;
      if (s === 'tenc' && !(x.te && x.firstIn && !x.teConf)) return false;
      if (s === 'late' && !x.isLate) return false;
      if (s === 'noin' && !x.noIn) return false;
      if (s === 'new' && !x.isNew) return false;
      if (s === 'nh' && !x.isNH) return false;
      if (s === 'avail' && !(x.st === 'in' && !isUsed(x.e.id))) return false;
      if (s === 'teall' && !x.te) return false;
      if (s === 'other' && !x.other) return false;
      if (s === 'used' && !isUsed(x.e.id)) return false;
      if (S.hideUsed && s !== 'used' && !S.q && isUsed(x.e.id)) return false;
      return true;
    });
    const nm = (a, b) => a.e.name.localeCompare(b.e.name);
    const by = {
      name: nm,
      mgr: (a, b) => (a.e.mgr || '').localeCompare(b.e.mgr || '') || nm(a, b),
      checkin: (a, b) => ((a.firstIn ? a.firstIn.getTime() : 9e15) - (b.firstIn ? b.firstIn.getTime() : 9e15)) || nm(a, b),
      status: (a, b) => (ST_ORDER[a.st] - ST_ORDER[b.st]) || (b.isLate - a.isLate) || nm(a, b),
      shift: (a, b) => (a.e.shift || '').localeCompare(b.e.shift || '') || nm(a, b),
      tenAsc: (a, b) => ((a.tenure == null ? 9e9 : a.tenure) - (b.tenure == null ? 9e9 : b.tenure)) || nm(a, b),
      tenDesc: (a, b) => ((b.tenure == null ? -9e9 : b.tenure) - (a.tenure == null ? -9e9 : a.tenure)) || nm(a, b),
    };
    return r.sort(by[S.sort] || nm);
  }

  /* ============================== CSV ============================== */
  function currentList() {
    refreshUsed();
    if (S.q) return searchList();
    const all = compute();
    return applyFilters(byMgr(all));
  }

  function download(lines, prefix) {
    const blob = new Blob(['\ufeff' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob);
    a.download = `${prefix}_${WH}_${S.type === 'N' ? 'Noche' : 'Dia'}_${iso(S.date)}_${hm(new Date()).replace(':', '')}.csv`;
    document.body.appendChild(a); a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1500);
  }

  function copyText(txt, msg) {
    const fallback = () => {
      const ta = document.createElement('textarea');
      ta.value = txt; ta.style.cssText = 'position:fixed;left:-9999px;top:0';
      document.body.appendChild(ta); ta.select();
      let ok = false; try { ok = document.execCommand('copy'); } catch (e) { ok = false; }
      ta.remove(); toast(ok ? msg : 'No se pudo copiar');
    };
    if (navigator.clipboard && window.isSecureContext) navigator.clipboard.writeText(txt).then(() => toast(msg), fallback);
    else fallback();
  }

  // Clic = un login por línea · Shift+clic = separados por coma
  function copyLogins(comma) {
    const ls = [...new Set(currentList().map(x => x.e.login).filter(Boolean))];
    if (!ls.length) { toast('No hay logins para copiar'); return; }
    copyText(ls.join(comma ? ', ' : '\n'), `${ls.length} logins copiados${comma ? ' (con comas)' : ''}`);
  }

  function copyBadges(comma) {
    const list = currentList(), bs = [...new Set(list.map(x => x.e.badge).filter(Boolean))];
    if (!bs.length) { toast('No hay badges para copiar'); return; }
    const sin = list.filter(x => !x.e.badge).length;
    copyText(bs.join(comma ? ', ' : '\n'), `${bs.length} badges copiados${comma ? ' (con comas)' : ''}${sin ? ` · ${sin} AA sin badge` : ''}`);
  }

  function pickVisible() {
    const vis = currentList().filter(x => x.e.login && !isUsed(x.e.id));
    vis.forEach(x => S.sel.add(x.e.id));
    toast(vis.length ? `${vis.length} seleccionados` : 'No hay AA disponibles para seleccionar');
  }

  function copySelected() {
    if (!S.sel.size) { toast('Selecciona AA primero'); return; }
    const order = currentList().map(x => x.e.id).filter(id => S.sel.has(id));
    const ids = [...new Set(order.concat([...S.sel]))];
    const logins = ids.map(id => (D.byId.get(id) || {}).login).filter(Boolean);
    if (!logins.length) { toast('Los seleccionados no tienen login'); return; }
    const ai = $('#areaI'); if (ai) { S.area = ai.value.trim(); save(); }
    copyText(logins.join(SEPS[S.sep].j), `${logins.length} logins copiados${S.area ? ' → ' + S.area : ' y marcados ✓'}`);
    setUsed(ids, true, S.area);
    S.sel.clear();
    render();
  }

  const copyLabel = () => `⧉ Copiar ${S.sel.size || ''} ${S.area ? '→ ' + S.area : 'y marcar ✓'}`;

  function renderSelBar(list) {
    const bar = $('#selbar');
    const used = Object.keys(D.used || {}).length;
    bar.classList.toggle('hide', !S.selMode);
    if (!S.selMode) return;
    const ae = root.activeElement, keep = ae && ae.id === 'areaI' ? [ae.selectionStart, ae.selectionEnd] : null;
    const avail = list.filter(x => x.e.login && !isUsed(x.e.id)).length;
    bar.innerHTML = `
      <span class="cnt">☑ <b>${S.sel.size}</b> seleccionados</span>
      <span class="muted">· ✓ ${used} usados · ${avail} disponibles · <b>Shift+clic</b> = rango</span>
      <label class="areaL" title="Nombre del área o estación en Zone RA (ej. Estiba, CtC). Se guarda en la ✓ de cada AA que copies">📍 Área
        <input id="areaI" list="areaDL" value="${esc(S.area)}" placeholder="ej. Estiba" autocomplete="off" spellcheck="false">
        <datalist id="areaDL">${knownAreas().map(a => `<option value="${esc(a)}">`).join('')}</datalist></label>
      <label title="Formato al copiar">Pegar como <select id="sepS">${Object.entries(SEPS).map(([k, v]) => `<option value="${k}" ${S.sep === k ? 'selected' : ''}>${v.l}</option>`).join('')}</select></label>
      <span class="sp"></span>
      <button class="ib sm ${S.hideUsed ? 'on' : ''}" data-act="hideUsed" title="Ocultar de la lista a los AA ya usados">${S.hideUsed ? '👁 Mostrar usados' : '🙈 Ocultar usados'}</button>
      <button class="ib sm" data-act="pickVis" title="Seleccionar todos los de la lista que no están usados">☑ Visibles</button>
      <button class="ib sm" data-act="selClear" ${S.sel.size ? '' : 'disabled'} title="Limpiar selección">✕ Limpiar</button>
      <button class="ib sm" data-act="planCsv" ${used ? '' : 'disabled'} title="Exportar el plan de este turno: a qué área fue cada AA y a qué hora">📋 CSV del plan</button>
      <button class="ib pri" data-act="selCopy" ${S.sel.size ? '' : 'disabled'} title="Enter en el campo Área también copia">${esc(copyLabel())}</button>`;
    if (keep) { const i = $('#areaI'); i.focus(); try { i.setSelectionRange(keep[0], keep[1]); } catch (e) { /* ok */ } }
  }

  function exportPlanCSV() {
    refreshUsed();
    const ids = Object.keys(D.used || {});
    if (!ids.length) { toast('Todavía no hay AA asignados en este turno'); return; }
    const end = at(S.date, SHIFTS[S.type].end);
    const byId = new Map(compute().map(x => [x.e.id, x]));
    const rows = ids.map(id => {
      const x = byId.get(id) || evalEmp(D.byId.get(id) || { id, login: '', name: '', mgr: '', shift: '', dept: '' }, D.attMap.get(id), end, true);
      return { x, u: usedInfo(id) };
    }).sort((a, b) => ((a.u.a ? 0 : 1) - (b.u.a ? 0 : 1)) || a.u.a.localeCompare(b.u.a) || (a.u.t - b.u.t));
    const lines = [['Fecha inicio turno', 'Turno', 'Area Zone RA', 'Hora asignacion', 'Login', 'Nombre', 'Employee ID', 'Manager', 'Shift Pattern', 'Departamento', 'Estado actual', 'Check-in'].join(',')];
    for (const { x, u } of rows) lines.push([ymd(S.date), SHIFTS[S.type].label, u.a || '(Sin área)', u.t ? hm(new Date(u.t)) : '', x.e.login, x.e.name, x.e.id, x.e.mgr,
      x.e.shift, deptLabel(x.e), ST[x.st].label, x.noIn ? 'FALTA IN' : x.firstIn ? hm(x.firstIn) : ''].map(csvq).join(','));
    download(lines, 'Plan_ZoneRA');
    const areas = new Set(rows.map(r => r.u.a || '(Sin área)'));
    toast(`Plan exportado: ${rows.length} AA en ${areas.size} área${areas.size === 1 ? '' : 's'}`);
  }

  function mgrStats(all) {
    const m = new Map();
    for (const x of all) {
      if (x.other) continue;
      const k = x.e.mgr || '';
      let r = m.get(k);
      if (!r) { r = { mgr: k, t: 0, ck: 0, none: 0, inn: 0, out: 0, late: 0, nw: 0, te: 0 }; m.set(k, r); }
      if (x.te) { if (x.firstIn) r.te++; continue; }           // TE no cuenta en el HC programado
      r.t++;
      if (x.firstIn) r.ck++;
      if (x.st === 'none') r.none++;
      if (x.st === 'in') r.inn++;
      if (x.st === 'out') r.out++;
      if (x.isLate) r.late++;
      if (x.isNew) r.nw++;
    }
    const list = [...m.values()].filter(r => r.t || r.te).map(r => Object.assign(r, { pct: r.t ? Math.round(r.ck * 100 / r.t) : 0 }));
    return list.sort((a, b) => (a.pct - b.pct) || (b.t - a.t) || a.mgr.localeCompare(b.mgr));
  }

  function exportMgrCSV() {
    const list = mgrStats(compute());
    if (!list.length) { toast('No hay managers para exportar'); return; }
    const lines = [['Fecha inicio turno', 'Turno', 'Turnos seleccionados', 'Departamento', 'Manager', 'HC programado', 'Con check-in', 'Faltas', 'En piso', 'Fuera / break', 'Tarde', 'Nuevos', 'TE presentes', '% Asistencia'].join(',')];
    const sel = S.letters.map(l => S.type + l).join(' ');
    for (const r of list) lines.push([ymd(S.date), SHIFTS[S.type].label, sel, deptName(), r.mgr || '(Sin manager)', r.t, r.ck, r.none, r.inn, r.out, r.late, r.nw, r.te, r.pct].map(csvq).join(','));
    download(lines, 'Managers_' + deptShort());
    toast(`CSV exportado: ${list.length} managers`);
  }

  function exportCSV() {
    if (S.view === 'mgr' && !S.q) return exportMgrCSV();
    const rows = currentList();
    if (!rows.length) { toast('No hay filas para exportar'); return; }
    const H = ['Fecha inicio turno', 'Turno', 'Shift Pattern', 'Employee ID', 'Login', 'Nombre', 'Manager', 'Tipo empleo', 'Puesto',
      'Estado', 'Check-in', 'Ultima checada', 'Tipo ultima', 'Min vs inicio', 'Tarde', 'Num checadas', 'Checadas', 'Origen', 'Fecha ingreso', 'Dias antiguedad', 'Nuevo', 'Departamento', 'Dept ID', 'Usado Zone RA', 'Area Zone RA', 'Programado', 'Tiempo extra', 'TE confirmado', 'New Hire', 'Badge'];
    const q = csvq;
    const lines = [H.join(',')];
    for (const x of rows) {
      lines.push([
        ymd(S.date), SHIFTS[S.type].label, x.e.shift, x.e.id, x.e.login, x.e.name, x.e.mgr, x.e.type, x.e.job,
        ST[x.st].label, x.noIn ? 'FALTA IN' : x.firstIn ? dt(x.firstIn) : '', x.last ? dt(x.last.t) : '', x.last ? x.last.type : '',
        x.late == null ? '' : x.late, x.isLate ? 'Si' : (x.noIn ? 'Falta In' : 'No'), x.ps.length,
        x.ps.map(p => `${p.type} ${hm(p.t)}`).join(' | '), x.other ? 'Otro turno' : 'Roster',
        x.e.start || '', x.tenure == null ? '' : x.tenure, x.isNew ? 'Si' : 'No', deptLabel(x.e), x.e.dept || '', isUsedRaw(x.e.id) ? 'Si' : 'No', (usedInfo(x.e.id) || {}).a || '',
        x.sched === false ? 'No' : 'Si', x.te ? 'Si' : 'No', x.teConf ? (x.teNoShow ? 'No show' : 'Si') : '', x.isNH ? 'Si' : 'No', x.e.badge || '',
      ].map(q).join(','));
    }
    download(lines, S.q ? 'Busqueda' : 'Roster_' + deptShort());
    toast(`CSV exportado: ${rows.length} filas`);
  }

  /* ============================== ACTUALIZACIONES ============================== */
  const cmpVer = (a, b) => {
    const x = String(a).split('.').map(n => parseInt(n, 10) || 0), y = String(b).split('.').map(n => parseInt(n, 10) || 0);
    for (let i = 0; i < Math.max(x.length, y.length); i++) { const d = (x[i] || 0) - (y[i] || 0); if (d) return d > 0 ? 1 : -1; }
    return 0;
  };

  // Lee el archivo de GitHub (GM_xmlhttpRequest evita bloqueos de CSP de FCLM)
  function getRemote() {
    const url = UPDATE_URL + '?t=' + Date.now();
    if (typeof GM_xmlhttpRequest === 'function') {
      return new Promise((res, rej) => GM_xmlhttpRequest({
        method: 'GET', url, timeout: 15000, headers: { 'Cache-Control': 'no-cache' },
        onload: r => (r.status >= 200 && r.status < 300) ? res(r.responseText) : rej(new Error('HTTP ' + r.status)),
        onerror: () => rej(new Error('red')), ontimeout: () => rej(new Error('timeout')),
      }));
    }
    return fetch(url, { cache: 'no-store' }).then(r => { if (!r.ok) throw new Error('HTTP ' + r.status); return r.text(); });
  }

  function parseRemote(txt) {
    const head = (txt.match(/\/\/ ==UserScript==([\s\S]*?)\/\/ ==\/UserScript==/) || [])[1] || '';
    const ver = (head.match(/@version\s+([\d.]+)/) || [])[1];
    const notes = [];
    const re = /^\/\/\s*CHANGELOG\s+v?([\d.]+)\s*:\s*(.+)$/gm;
    let m;
    while ((m = re.exec(txt))) notes.push({ v: m[1], t: m[2].trim() });
    return ver ? { ver, notes } : null;
  }

  async function checkUpdate(manual) {
    const st = store.get('upd', {});
    if (!manual && st.ts && Date.now() - st.ts < UPDATE_CHECK_MIN * 60000) {
      if (st.ver && cmpVer(st.ver, VERSION) > 0 && st.dismissed !== st.ver) showUpdate(st);
      return;
    }
    try {
      const r = parseRemote(await getRemote());
      if (!r) throw new Error('no se encontró @version en GitHub');
      const nst = { ts: Date.now(), ver: r.ver, notes: r.notes, dismissed: st.dismissed || '' };
      store.set('upd', nst);
      if (cmpVer(r.ver, VERSION) > 0) { if (manual || nst.dismissed !== r.ver) showUpdate(nst); }
      else if (manual) toast(`Ya tienes la última versión (v${VERSION})`);
    } catch (e) {
      store.set('upd', Object.assign({}, st, { ts: Date.now() }));   // no reintentar en cada página si GitHub falla
      if (manual) toast('No se pudo revisar GitHub: ' + e.message);
    }
  }

  function notesBetween(notes, from, to) {
    return (notes || []).filter(n => cmpVer(n.v, from) > 0 && cmpVer(n.v, to) <= 0)
      .sort((a, b) => cmpVer(b.v, a.v)).slice(0, 4);
  }

  function showBanner(html, kind, autoHideMs) {
    const b = $('#upd');
    b.className = 'upd ' + kind;
    b.innerHTML = html;
    placeBanner();
    clearTimeout(b._t);
    if (autoHideMs) b._t = setTimeout(hideBanner, autoHideMs);
  }
  function hideBanner() { const b = $('#upd'); if (b) { b.className = 'upd hide'; b.innerHTML = ''; } }

  // Abajo a la derecha, crece hacia arriba; encima de la pastilla si está visible
  function placeBanner() {
    const b = $('#upd'), f = $('#fab');
    b.style.bottom = (f && !f.classList.contains('hide')) ? (22 + f.offsetHeight + 10) + 'px' : '22px';
  }

  function showUpdate(st) {
    const list = notesBetween(st.notes, VERSION, st.ver);
    showBanner(`
      <div class="uh"><span class="ui">⬆</span><b>Nueva versión v${esc(st.ver)}</b><span class="uv">tienes v${esc(VERSION)}</span><button class="ux" data-act="updLater" title="Recordar con la próxima versión">✕</button></div>
      ${list.length ? `<ul>${list.map(n => `<li><b>v${esc(n.v)}</b> ${esc(n.t)}</li>`).join('')}</ul>` : ''}
      <div class="ua"><button class="ib pri sm" data-act="updNow">Actualizar</button><button class="ib sm" data-act="updLater">Después</button></div>`, 'new');
  }

  // Tras instalar una versión nueva: aviso breve de "Actualizado"
  function showUpdatedNotice() {
    const seen = store.get('seenVer', null);
    store.set('seenVer', VERSION);
    if (!seen || cmpVer(VERSION, seen) <= 0) return;
    // Notas guardadas en la última revisión de GitHub
    const list = notesBetween(store.get('upd', {}).notes, seen, VERSION);
    showBanner(`
      <div class="uh"><span class="ui">✓</span><b>Actualizado a v${esc(VERSION)}</b><span class="uv">antes v${esc(seen)}</span><button class="ux" data-act="updClose">✕</button></div>
      ${list.length ? `<ul>${list.map(n => `<li><b>v${esc(n.v)}</b> ${esc(n.t)}</li>`).join('')}</ul>` : ''}`, 'done', 9000);
  }

  /* ============================== AYUDA ============================== */
  const HELP = [
    ['1 · Elige turno y área', `Arriba eliges <b>☀ Día / ☾ Noche</b> y la fecha (<b>⏱ Auto</b> pone el turno actual), y el departamento: <b>Operaciones</b> = Inbound + Outbound.<br>Los botones <b>NA, NB…</b> prenden o apagan letras. Las que <b>descansan hoy</b> se ven punteadas 🛌: no cuentan como faltas.`],
    ['2 · Vistas rápidas e indicadores', `Con un clic: <b>👥 Todos · ❌ Faltas · ✅ Disponibles · ⏱ TE · 🆕 Nuevos</b>.<br>A la derecha: <b>HC programado, Presentes, Faltas y % de asistencia</b>. Las <b>alertas</b> en color (Tarde, Falta In, No show TE…) solo aparecen cuando hay alguna; un clic las filtra.`],
    ['3 · Busca a quien sea', `Escribe <b>nombre, login o badge</b> y Enter. Para varios: <b>pega una columna de Excel</b> o <b>arrastra un .xlsx / .csv</b> al buscador (o 📂). Verás solo esos AA y cuáles no se encontraron.<br><b>👤 Managers</b> filtra por uno o varios managers. La barra de <b>Filtros</b> muestra lo activo y <b>↺ Restablecer</b> lo limpia.`],
    ['4 · Arma tu plan en Zone RA', `Activa <b>📍 Modo Zone RA</b>, da clic en las tarjetas (<b>Shift+clic</b> para un rango, o <b>☑ Visibles</b>), escribe el <b>📍 Área</b> y da <b>Copiar</b>. Pega en Zone RA.<br>Cada AA queda con <b>✓ Área</b> para no repetirlo (fuera del modo, copiar un login no lo marca). Abajo: <b>✓ Quitar todas</b> o <b>Quitar visibles</b>. <b>📋 CSV del plan</b> exporta quién fue a dónde.`],
    ['5 · Tiempo extra, calendario y reportes', `<b>📋 TE confirmado</b>: pega o carga en Excel los logins que aceptaron TE, para hoy o <b>mañana</b>; verás <b>No show TE</b>.<br><b>📅 Calendario</b>: qué días trabaja cada letra (viene el oficial).<br><b>⧉ Copiar ▾</b> logins o badges · <b>⇩ CSV</b> la lista · <b>⚙ Más</b>: orden, agrupar (por manager, estado…) y tolerancia.`],
  ];
  function openHelp(i) { D.helpI = i || 0; renderHelp(); $('#helpM').classList.remove('hide'); store.set('helpSeen', 1); }
  function renderHelp() {
    const i = D.helpI, [t, h] = HELP[i];
    $('#helpBox').innerHTML = `<h3>❓ Roster por turno · ${esc(t)}</h3><div class="htx">${h}</div>
      <div class="mft"><span class="hdots">${HELP.map((_, k) => `<i class="${k === i ? 'on' : ''}"></i>`).join('')}</span><span class="sp" style="flex:1"></span>
        ${i ? '<button class="ib" data-act="helpPrev">← Anterior</button>' : ''}
        ${i < HELP.length - 1 ? '<button class="ib pri" data-act="helpNext">Siguiente →</button>' : '<button class="ib pri" data-act="helpClose">¡Listo!</button>'}
        <button class="ib" data-act="helpClose" title="Cerrar">✕</button></div>`;
  }
  const maybeHelp = () => { if (!S.min && !store.get('helpSeen', 0)) setTimeout(() => { if (root && $('#helpM').classList.contains('hide')) openHelp(0); }, 1500); };

  /* ============================== MODALES TE ============================== */
  function calLetters() {
    const P = S.type, set = new Set(DEFAULT_LETTERS);
    for (const e of D.roster) { const c = code2(e); if (c[0] === P && c[1]) set.add(c[1]); }
    const cnt = {}; for (const e of D.roster) { const c = code2(e); if (c[0] === P) cnt[c[1]] = (cnt[c[1]] || 0) + 1; }
    return [...set].filter(l => cnt[l] || DEFAULT_LETTERS.includes(l)).sort((a, b) => (DEFAULT_LETTERS.indexOf(a) + 1 || 99) - (DEFAULT_LETTERS.indexOf(b) + 1 || 99) || a.localeCompare(b)).map(l => ({ l, n: cnt[l] || 0 }));
  }

  function openCal() {
    const cal = getCal(), P = S.type;
    D.calDraft = {};
    for (const { l } of calLetters()) D.calDraft[P + l] = Array.isArray(cal[P + l]) ? cal[P + l].slice() : null;
    D.calPct = D.calPct && D.calPct._k === P ? D.calPct : null;
    renderCal(); $('#calM').classList.remove('hide');
  }
  function renderCal(msg) {
    const P = S.type, today = S.date.getDay(), pc = D.calPct;
    const rows = calLetters().map(({ l, n }) => {
      const c = P + l, d = D.calDraft[c], si = schedInfo(c);
      return `<tr><td class="l">${c} <small>${n} AA</small></td>${DOW.map((nm, i) => {
        const on = d ? d.includes(i) : false, p = pc && pc[c] ? pc[c][i] : null;
        return `<td class="${i === today ? 'today' : ''}"><input type="checkbox" data-cal="${c}" data-dow="${i}" ${on ? 'checked' : ''} ${d ? '' : 'disabled'}>${p != null ? `<span class="pc" title="Asistencia promedio de ${c} en ${nm}">${p}%</span>` : ''}</td>`;
      }).join('')}
        <td class="st">${d ? (calSrc(c) === 'local' ? '📅 ajuste local' : calSrc(c) === 'oficial' ? '📅 oficial' : '📅 calendario') : `🤖 auto (hoy: ${si.sched ? 'programado' : 'descanso'})`}</td>
        <td style="white-space:nowrap"><button class="ib sm" data-calp="${c}" data-v="front" title="Front: Dom–Mié">F</button> <button class="ib sm" data-calp="${c}" data-v="back" title="Back: Jue–Sáb">B</button> <button class="ib sm" data-calp="${c}" data-v="auto" title="Sin calendario: detección automática">Auto</button></td></tr>`;
    }).join('');
    $('#calBox').innerHTML = `<h3>📅 Calendario de turnos · ${SHIFTS[P].label}</h3>
      <p class="mh"><b>${Object.keys(offCal()).length ? `El calendario oficial de ${esc(WH)} viene incluido en el script` : 'Sin calendario oficial para este sitio'}</b>: llega a todos con la actualización. Si cambias algo aquí, el ajuste es solo para tu navegador (usa 📤 para enviarlo y oficializarlo).<br>Marca qué días <b>inicia</b> turno cada letra (la noche cuenta el día en que empieza). En sus días de descanso, la letra no cuenta en el HC programado ni como falta: solo aparecen como <b>TE</b> quienes checaron.<br>
      Letras en <b>Auto</b> usan la detección: si después de ${AUTO_AFTER_MIN} min de iniciado el turno su asistencia queda bajo un umbral que depende de su HC (≤20 AA: 55% · ≤40: 45% · ≤80: 35% · más: 25%) y además por debajo del 60% de la letra más completa, se toma como descanso. Hoy es <b>${DOW[today]} ${ymd(S.date)}</b>.</p>
      <table class="caltb"><thead><tr><th style="text-align:left">Letra</th>${DOW.map((d, i) => `<th class="${i === today ? 'today' : ''}">${d}</th>`).join('')}<th>Modo</th><th>Rápido</th></tr></thead><tbody>${rows}</tbody></table>
      <div class="mft">
        <button class="ib" data-act="calDeduce" title="Lee la asistencia de los últimos ${DEDUCE_DAYS} turnos de ${SHIFTS[P].label} y propone los días de cada letra">🔍 Deducir de los últimos ${DEDUCE_DAYS} días</button>
        <span class="muted" id="calMsg" style="color:#94a3b8">${msg || (pc ? 'Propuesta lista: revisa y guarda. El % es la asistencia promedio de ese día.' : '')}</span>
        <span class="sp" style="flex:1"></span>
        <button class="ib" data-act="calOfficial" title="Borrar tus ajustes locales y usar el calendario oficial">↺ Usar oficial</button>
        <button class="ib" data-act="calExport" title="Copia el calendario para enviarlo y que se incluya como oficial en el script">📤 Copiar para oficializar</button>
        <button class="ib" data-act="calClose">Cancelar</button>
        <button class="ib pri" data-act="calSave">Guardar</button>
      </div>`;
  }

  async function deduceCal() {
    const P = S.type, days = [];
    for (let i = 1; i <= DEDUCE_DAYS; i++) days.push(addDays(S.date, -i));
    const byLetter = {}; for (const e of D.roster) { const c = code2(e); if (c[0] === P && c[1]) (byLetter[c] || (byLetter[c] = new Set())).add(e.id); }
    const acc = {};   // c -> dow -> [ratios]
    let done = 0, fail = 0;
    const work = days.slice();
    const worker = async () => {
      while (work.length) {
        const d = work.shift();
        try {
          const a = await fetchAttendance(P, d), ins = new Set();
          for (const r of a.rows) if (r[4] === 'In') ins.add(r[0]);
          for (const c in byLetter) {
            const ids = byLetter[c]; if (ids.size < 3) continue;
            let k = 0; for (const id of ids) if (ins.has(id)) k++;
            ((acc[c] || (acc[c] = {}))[d.getDay()] || (acc[c][d.getDay()] = [])).push(k / ids.size);
          }
        } catch (e) { fail++; }
        done++;
        const m = root.querySelector('#calMsg'); if (m) m.textContent = `Leyendo asistencia ${done}/${DEDUCE_DAYS}…`;
      }
    };
    await Promise.all([worker(), worker(), worker()]);
    const pct = { _k: P };
    for (const c in acc) {
      pct[c] = {}; const sel = [];
      for (let i = 0; i < 7; i++) {
        const v = (acc[c][i] || []).sort((a, b) => a - b);
        if (!v.length) continue;
        const med = v[Math.floor(v.length / 2)];
        pct[c][i] = Math.round(med * 100);
        if (med >= DEDUCE_THR) sel.push(i);
      }
      if (c in D.calDraft) D.calDraft[c] = sel;
    }
    D.calPct = pct;
    renderCal(fail ? `Propuesta lista (${fail} día(s) no se pudieron leer). Revisa y guarda.` : 'Propuesta lista: revisa y guarda. El % es la asistencia promedio de ese día.');
  }

  function openTE(type, date) {
    refreshTE();
    D.teEdit = { type: type || S.type, date: date ? sod(date) : sod(S.date) };
    renderTE(true);
    $('#teM').classList.remove('hide');
  }
  function renderTE(focus) {
    const E = D.teEdit, key = teKeyOf(E.type, E.date), list = teListFor(key);
    const cur = teKey(), isCur = key === cur;
    const fmtD = d => `${DOW[d.getDay()]} ${pad(d.getDate())}/${pad(d.getMonth() + 1)}`;
    const next = detectShift(), tomorrow = addDays(sod(S.date), 1);
    const up = teUpcoming();
    E.saved = list.join('\n');
    $('#teBox').innerHTML = `<h3>📋 TE confirmado por día</h3>
      <p class="mh">Elige el turno y el día, pega los logins (o Employee ID / badge) de quienes aceptaron tiempo extra y guarda. Puedes cargar la lista <b>con anticipación</b> (por ejemplo para mañana): se aplica sola cuando llegue ese turno.<br>
      En ese turno verás <b>TE ✓</b>, <b>No show TE</b> (confirmó y no checó) y <b>TE sin confirmar</b> (checó en su descanso sin estar en la lista).</p>
      <div class="tesel">
        <div class="seg"><button data-tet="D" class="${E.type === 'D' ? 'on' : ''}">☀ Día</button><button data-tet="N" class="${E.type === 'N' ? 'on' : ''}">☾ Noche</button></div>
        <input type="date" id="teDate" value="${iso(E.date)}" title="Fecha de INICIO del turno (la noche cuenta el día en que empieza)">
        <button class="ib sm" data-act="teToday" title="Turno que estás viendo en el panel">Turno actual</button>
        <button class="ib sm" data-act="teTomorrow" title="Mismo tipo de turno, día siguiente">Mañana</button>
        <span class="tecur ${isCur ? 'on' : ''}">${SHIFTS[E.type].label} ${fmtD(E.date)}${isCur ? ' · turno actual' : E.date > sod(S.date) ? ' · próximo' : ''}</span>
      </div>
      ${up.length ? `<div class="teup"><span>Listas guardadas:</span>${up.map(x => `<button class="ib sm ${x.k === key ? 'on' : ''}" data-tek="${x.k}" title="Editar esta lista">${x.t === 'N' ? '☾' : '☀'} ${fmtD(x.d)} · ${x.n}</button>`).join('')}</div>` : ''}
      <textarea id="teTA" spellcheck="false" placeholder="login1&#10;login2&#10;login3">${esc(E.saved)}</textarea>
      <div class="mft"><span id="teMsg" style="color:#94a3b8">${list.length ? list.length + ' logins guardados para este día' : 'Sin lista para este día'}</span>
        <span class="sp" style="flex:1"></span>
        <button class="ib" data-act="teFile" title="Cargar Excel (.xlsx) o CSV con logins, Employee ID o badge (también puedes arrastrarlo al cuadro)">📂 Cargar Excel</button>
        <input type="file" id="teFileI" accept=".xlsx,.xlsm,.csv,.txt" style="display:none">
        <button class="ib" data-act="teClear" ${list.length ? '' : 'disabled'}>🗑 Borrar lista</button>
        <button class="ib" data-act="teClose">Cerrar</button>
        <button class="ib pri" data-act="teSave" title="Ctrl+Enter">Guardar</button></div>`;
    if (focus) setTimeout(() => { const t = $('#teTA'); if (t) t.focus(); }, 0);
  }
  async function loadTEFile(f) {
    if (!f) return;
    try {
      const n = f.name.toLowerCase(); let cells;
      if (/\.(xlsx|xlsm)$/.test(n)) cells = await readXlsx(await f.arrayBuffer());
      else if (/\.xls$/.test(n)) throw new Error('el formato .xls antiguo no es compatible: guárdalo como .xlsx o .csv');
      else if (/\.csv$/.test(n)) cells = parseCSV((await f.text()).replace(/^\ufeff/, '')).flat().map(x => String(x).trim()).filter(Boolean);
      else cells = (await f.text()).split(/[\r\n\t;,]+/).map(x => x.trim()).filter(Boolean);
      const ta = $('#teTA'), cur = ta.value.split(/[\s,;]+/).filter(Boolean), have = new Set(cur.map(lc)), add = [], miss = [];
      for (const c of cells) {
        const r = matchLine(c);
        r.hits.forEach(e => { if (e.login && !have.has(lc(e.login))) { have.add(lc(e.login)); add.push(e.login); } });
        if (r.single) miss.push(...r.miss.filter(plausible));
      }
      ta.value = cur.concat(add).join('\n');
      $('#teMsg').innerHTML = `📂 ${esc(f.name)}: <b>${add.length}</b> AA agregados${miss.length ? ` · <span style="color:#fbbf24" title="${esc(miss.join(', '))}">${miss.length} no encontrados</span>` : ''} · revisa y da <b>Guardar</b>`;
    } catch (e) { toast('No se pudo leer el archivo: ' + e.message); }
    finally { const fi = $('#teFileI'); if (fi) fi.value = ''; }
  }

  // Cambiar de día/turno en el modal: avisa si hay cambios sin guardar
  function teSwitch(type, date) {
    const ta = $('#teTA'), E = D.teEdit;
    if (ta && ta.value.trim() !== (E.saved || '').trim() && !window.confirm('Tienes cambios sin guardar en esta lista. ¿Cambiar de día sin guardar?')) {
      const di = $('#teDate'); if (di) di.value = iso(E.date);
      return;
    }
    E.type = type; E.date = sod(date);
    renderTE(true);
  }
  function saveTEFromUI() {
    const toks = $('#teTA').value.split(/[\s,;]+/).map(t => t.trim()).filter(Boolean);
    const idx = new Map();
    for (const e of D.roster) { [e.login, e.id, e.badge].forEach(v => { if (v) idx.set(lc(v), e.login); }); }
    const out = [], miss = [];
    for (const t of toks) { const l = idx.get(lc(t)); if (l) { if (!out.includes(l)) out.push(l); } else miss.push(t); }
    const E = D.teEdit, key = teKeyOf(E.type, E.date);
    setTE(out, key);
    render();
    renderTE(false);
    const m = $('#teMsg');
    if (m) m.innerHTML = `✓ Guardado: ${out.length} AA para ${SHIFTS[E.type].label} ${ymd(E.date)}${miss.length ? ` · <span style="color:#fbbf24" title="${esc(miss.join(', '))}">${miss.length} no encontrados en roster: ${esc(miss.slice(0, 5).join(', '))}${miss.length > 5 ? '…' : ''}</span>` : ''}`;
    toast(`TE guardado: ${out.length} AA · ${SHIFTS[E.type].label} ${ymd(E.date)}`);
  }

  /* ============================== UI ============================== */
  const CSS = `
  :host{all:initial}
  *{box-sizing:border-box;font-family:"Amazon Ember",system-ui,-apple-system,"Segoe UI",Roboto,Arial,sans-serif}
  .panel{position:fixed;z-index:2147483000;display:flex;flex-direction:column;background:#0b1220;color:#e2e8f0;border:1px solid #1f2a44;border-radius:14px;box-shadow:0 24px 60px rgba(0,0,0,.45);overflow:hidden;resize:both;min-width:600px;min-height:380px;font-size:13px}
  .panel.hide,.fab.hide{display:none}
  .hdr{display:flex;align-items:center;gap:10px;padding:10px 14px;background:linear-gradient(90deg,#111a2e,#18233d);border-bottom:1px solid #1f2a44;cursor:move;user-select:none}
  .logo{width:32px;height:32px;border-radius:9px;background:#ff9900;color:#111;display:grid;place-items:center;font-weight:900;font-size:16px}
  .ttl{font-weight:800;font-size:14px;letter-spacing:.2px}
  .sub2{font-size:11px;color:#94a3b8;margin-top:1px}
  .sp{flex:1}
  .ib{background:#1e293b;border:1px solid #2b3a55;color:#e2e8f0;border-radius:8px;height:30px;padding:0 11px;cursor:pointer;font-size:12px;font-weight:600;display:inline-flex;align-items:center;gap:6px;white-space:nowrap}
  .ib:hover{background:#273449}
  .ib.pri{background:#ff9900;color:#111;border-color:#ff9900}
  .ib.pri:hover{background:#ffad33}
  .ib.on{border-color:#ff9900;color:#ffb84d}
  .ib.sm{height:24px;padding:0 8px;font-size:11px}
  .ctr{display:flex;flex-wrap:wrap;gap:6px;align-items:center;padding:8px 14px;border-bottom:1px solid #1f2a44}
  .more{display:flex;flex-wrap:wrap;gap:14px;align-items:center;padding:7px 14px;border-bottom:1px solid #1f2a44;background:#0d1526;font-size:12px;color:#cbd5e1}
  .more.hide{display:none}
  .more label{display:inline-flex;align-items:center;gap:6px;cursor:pointer}
  .more input[type=number]{width:52px;height:26px}
  .more select{height:28px}
  #moreB .dot{display:none;width:7px;height:7px;border-radius:50%;background:#ff9900}
  #moreB .dot.on{display:inline-block}
  .fbar{display:flex;flex-wrap:wrap;gap:6px;align-items:center;padding:5px 14px;border-bottom:1px solid #1f2a44;font-size:11.5px;color:#94a3b8;min-height:32px}
  .fbar .flab{font-weight:700}
  .fpill{display:inline-flex;align-items:center;gap:4px;background:#231a0b;border:1px solid #5a4520;color:#ffcf87;border-radius:999px;padding:2px 4px 2px 9px;font-weight:700}
  .fpill.g{background:#0b1a3a;border-color:#1e3a8a;color:#93c5fd}
  .fpill button{background:none;border:0;color:inherit;cursor:pointer;font-size:11px;padding:0 4px;border-radius:50%;opacity:.8}
  .fpill button:hover{opacity:1;background:rgba(255,255,255,.12)}
  .fbar .fcnt b{color:#e2e8f0}
  .gsec{margin-bottom:12px}
  .ghdr{display:flex;align-items:center;gap:10px;flex-wrap:wrap;padding:6px 10px;margin-bottom:8px;background:#0d1526;border:1px solid #1f2a44;border-radius:9px;position:sticky;top:-12px;z-index:3}
  .ghdr.in{margin:0;border:0;background:transparent;position:static;padding:2px 0}
  .tb tr.grow td{background:#0d1526;padding:5px 8px;border-bottom:1px solid #2b3a55}
  .gtog{cursor:pointer;user-select:none;color:#f8fafc;font-size:13px}
  .gtog:hover{color:#ff9900}
  .gmeta{color:#94a3b8;font-size:11.5px}
  .gbar{display:inline-block;width:90px;height:5px;background:#1f2a44;border-radius:3px;overflow:hidden}
  .gbar i{display:block;height:100%;background:linear-gradient(90deg,#16a34a,#4ade80)}
  .usedb.area{width:auto;border-radius:8px;padding:0 6px;font-size:10.5px;height:17px}
  .areaL{display:inline-flex;align-items:center;gap:5px;font-weight:700}
  .areaL input{width:130px;height:26px;border-color:#ff9900}
  .seg{display:inline-flex;background:#111a2e;border:1px solid #2b3a55;border-radius:9px;padding:2px}
  .seg button{background:none;border:0;color:#94a3b8;padding:5px 12px;border-radius:7px;cursor:pointer;font-weight:700;font-size:12px}
  .seg button.on{background:#ff9900;color:#111}
  input,select{background:#111a2e;border:1px solid #2b3a55;color:#e2e8f0;border-radius:8px;height:30px;padding:0 9px;font-size:12px;outline:none}
  input:focus,select:focus{border-color:#ff9900}
  input[type=date]{color-scheme:dark}
  input[type=checkbox]{height:auto;accent-color:#ff9900;vertical-align:middle}
  .chips{display:flex;flex-wrap:wrap;gap:5px;padding:6px 14px;border-bottom:1px solid #1f2a44;align-items:stretch}
  .chip{min-width:80px;background:#111a2e;border:1px solid #2b3a55;border-radius:8px;padding:3px 8px 4px;cursor:pointer;color:#64748b;user-select:none;transition:all .12s}
  .chip:hover{border-color:#475569}
  .chip.on{border-color:#ff9900;color:#e2e8f0;background:#1a2440}
  .chip .c{font-weight:900;font-size:12px}
  .chip .n{float:right;font-size:11px;margin-left:8px;font-variant-numeric:tabular-nums}
  .chipAct{display:flex;gap:4px;align-items:center;margin-left:4px}
  .chip .bar{margin-top:3px;height:3px}
  .bar{height:4px;background:#1f2a44;border-radius:3px;margin-top:6px;overflow:hidden}
  .bar i{display:block;height:100%;background:linear-gradient(90deg,#16a34a,#4ade80);border-radius:3px}
  .kpis{display:flex;flex-wrap:wrap;gap:5px;padding:6px 14px;border-bottom:1px solid #1f2a44}
  .kpi{flex:0 0 auto;display:flex;align-items:baseline;gap:6px;background:#111a2e;border:1px solid #1f2a44;border-radius:999px;padding:4px 11px;cursor:pointer;transition:all .12s}
  .kpi:hover{border-color:#334155}
  .kpi.on{border-color:#ff9900;box-shadow:inset 0 0 0 1px #ff9900}
  .kpi .v{font-size:15px;font-weight:900;font-variant-numeric:tabular-nums;line-height:1.1}
  .kpi .l{font-size:11px;color:#94a3b8;white-space:nowrap}
  .kpi .bar{width:46px;margin:0;align-self:center}
  .t-green{color:#4ade80}.t-red{color:#f87171}.t-amber{color:#fbbf24}.t-gray{color:#cbd5e1}.t-violet{color:#c4b5fd}
  .body{flex:1;overflow:auto;padding:12px 14px}
  .body::-webkit-scrollbar{width:10px;height:10px}
  .body::-webkit-scrollbar-thumb{background:#273449;border-radius:6px}
  .grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(320px,1fr));gap:10px}
  .card{display:flex;gap:11px;background:#111a2e;border:1px solid #1f2a44;border-left:4px solid #475569;border-radius:12px;padding:9px 10px;transition:transform .1s,border-color .1s}
  .card:hover{transform:translateY(-1px);border-color:#334155}
  .st-in{border-left-color:#22c55e!important}.st-none{border-left-color:#ef4444!important}.st-out{border-left-color:#f59e0b!important}.st-left{border-left-color:#64748b!important}
  .ph{position:relative;width:56px;height:74px;flex:none;border-radius:8px;overflow:hidden;background:#1e293b;display:grid;place-items:center}
  .ph .ini{font-weight:900;color:#64748b;font-size:15px}
  .ph img{position:absolute;inset:0;width:100%;height:100%;object-fit:cover}
  .ph.sm{width:30px;height:40px;border-radius:5px}
  .ph.sm .ini{font-size:10px}
  .inf{flex:1;min-width:0;display:flex;flex-direction:column;gap:2px}
  .nm{color:#f8fafc;font-weight:800;text-decoration:none;display:block;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;font-size:13.5px}
  .nm:hover{color:#ff9900;text-decoration:underline}
  .sub{font-size:12px;color:#94a3b8;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
  .copy{cursor:copy;color:#e2e8f0;font-weight:700}
  .copy:hover{color:#ff9900}
  .copy.bdg{font-weight:600;color:#cbd5e1;font-variant-numeric:tabular-nums}
  .copy.bdg:hover{color:#ff9900}
  .tags{display:flex;gap:4px;flex-wrap:wrap;margin-top:3px}
  .tag{font-size:10.5px;padding:1px 6px;border-radius:6px;background:#1e293b;color:#cbd5e1;border:1px solid #2b3a55;white-space:nowrap}
  .tag.code{color:#ffb84d;border-color:#5a4520;background:#231a0b}
  .ck{text-align:right;display:flex;flex-direction:column;align-items:flex-end;gap:4px;flex:none}
  .pill{font-size:11px;font-weight:800;padding:2px 9px;border-radius:999px;white-space:nowrap}
  .green{background:rgba(34,197,94,.15);color:#4ade80}
  .red{background:rgba(239,68,68,.15);color:#f87171}
  .amber{background:rgba(245,158,11,.16);color:#fbbf24}
  .gray{background:rgba(100,116,139,.22);color:#cbd5e1}
  .violet{background:rgba(139,92,246,.2);color:#c4b5fd;border-color:transparent}
  .tm{font-weight:900;font-size:16px;font-variant-numeric:tabular-nums}
  .tm small{font-size:10px;color:#94a3b8;font-weight:700;margin-right:3px}
  .tm2{font-size:11px;color:#94a3b8;font-variant-numeric:tabular-nums}
  table.tb{width:100%;border-collapse:collapse;font-size:12px;color:#e2e8f0}
  .tb td,.tb th{font-size:12px}
  .tb td{color:#e2e8f0}
  .tb th{position:sticky;top:-12px;background:#111a2e;text-align:left;padding:8px;color:#94a3b8;font-weight:700;border-bottom:1px solid #2b3a55;z-index:1}
  .tb td{padding:5px 8px;border-bottom:1px solid #182238;white-space:nowrap;vertical-align:middle}
  .tb tr:hover td{background:#111a2e}
  .tb .nm{font-size:12.5px;max-width:240px}
  .mono{font-variant-numeric:tabular-nums;font-weight:700}
  .ftr{display:flex;align-items:center;gap:12px;flex-wrap:wrap;padding:8px 14px;border-top:1px solid #1f2a44;color:#94a3b8;font-size:11px;background:#0d1526}
  .ftr label{display:inline-flex;align-items:center;gap:5px;cursor:pointer}
  .ftr input[type=number]{width:52px;height:24px}
  .ld{position:absolute;inset:0;background:rgba(11,18,32,.72);display:none;place-items:center;z-index:5;font-weight:700;text-align:center}
  .ld.on{display:grid}
  .spin{width:30px;height:30px;border:3px solid #2b3a55;border-top-color:#ff9900;border-radius:50%;animation:sp .8s linear infinite;margin:0 auto 10px}
  @keyframes sp{to{transform:rotate(360deg)}}
  .err{background:rgba(239,68,68,.12);color:#fca5a5;padding:8px 14px;border-bottom:1px solid #4c1d1d;display:none;font-size:12px}
  .err.on{display:block}
  .fab{position:fixed;right:22px;bottom:22px;z-index:2147483000;background:#0b1220;color:#e2e8f0;border:1px solid #ff9900;border-radius:999px;padding:9px 15px;cursor:pointer;box-shadow:0 10px 30px rgba(0,0,0,.4);font-weight:800;font-size:13px;display:flex;gap:8px;align-items:center;user-select:none}
  .fab:hover{background:#111a2e}
  .fab b{color:#ff9900}
  .empty{color:#64748b;text-align:center;padding:50px 10px;font-size:13px}
  .toast{position:absolute;bottom:54px;left:50%;transform:translateX(-50%);background:#ff9900;color:#111;padding:7px 14px;border-radius:9px;font-weight:800;opacity:0;transition:opacity .2s;pointer-events:none;z-index:6}
  .toast.on{opacity:1}
  .t-cyan{color:#67e8f9}
  .kpis{align-items:center}
  .views{display:inline-flex;background:#111a2e;border:1px solid #2b3a55;border-radius:10px;padding:2px;gap:2px;flex-wrap:wrap}
  .vw{background:none;border:0;color:#cbd5e1;padding:5px 11px;border-radius:8px;cursor:pointer;font-weight:700;font-size:12px;white-space:nowrap}
  .vw b{font-variant-numeric:tabular-nums;color:#f8fafc;margin-left:2px}
  .vw:hover{background:#1a2440}
  .vw.on{background:#ff9900;color:#111}
  .vw.on b{color:#111}
  .sum{display:inline-flex;gap:14px;align-items:center;margin-left:auto;padding:0 4px;font-size:11.5px;color:#94a3b8;flex-wrap:wrap}
  .sum .sk{cursor:pointer;white-space:nowrap;display:inline-flex;align-items:center;gap:5px}
  .sum .sk:hover{color:#e2e8f0}
  .sum b{font-size:15px;color:#f8fafc;font-variant-numeric:tabular-nums}
  .sum .bar{display:inline-block;width:54px;margin:0}
  .alerts{display:flex;gap:5px;flex-wrap:wrap;width:100%}
  .al{border-radius:999px;padding:2px 9px;font-size:11px;font-weight:700;cursor:pointer;border:1px solid}
  .al b{font-variant-numeric:tabular-nums}
  .al-red{background:rgba(239,68,68,.12);border-color:#7f1d1d;color:#fca5a5}
  .al-amber{background:rgba(245,158,11,.12);border-color:#78350f;color:#fcd34d}
  .al-green{background:rgba(34,197,94,.12);border-color:#14532d;color:#86efac}
  .al.on{box-shadow:0 0 0 2px #ff9900}
  .cpop{left:auto;right:0;width:220px;gap:4px}
  .cpop .ib{justify-content:flex-start;width:100%}
  .cpop small{color:#94a3b8;font-weight:500;margin-left:auto}
  .hbox{width:min(560px,100%)}
  .hbox .htx{line-height:1.6;font-size:13px;color:#cbd5e1;min-height:96px}
  .hdots{display:inline-flex;gap:5px}
  .hdots i{width:8px;height:8px;border-radius:50%;background:#2b3a55}
  .hdots i.on{background:#ff9900}
  #teTA.drop{border-color:#ff9900;box-shadow:0 0 0 2px rgba(255,153,0,.45)}
  .smiss{color:#fbbf24;font-weight:700}
  #qI.drop{border-color:#ff9900;box-shadow:0 0 0 2px rgba(255,153,0,.45);background:#1a2440}
  .card{position:relative}
  .card.pick,tr.pick{cursor:pointer}
  .card.sel{border-color:#ff9900;background:#1a2440;box-shadow:inset 0 0 0 1px #ff9900}
  .card.used{opacity:.5}
  .card.used:hover{opacity:.85}
  .cbx{position:absolute;top:5px;left:5px;width:19px;height:19px;border-radius:5px;border:1.5px solid #94a3b8;background:rgba(11,18,32,.85);display:grid;place-items:center;font-size:12px;font-weight:900;color:transparent;z-index:2}
  .card.sel .cbx,tr.sel .cbx{background:#ff9900;border-color:#ff9900;color:#111}
  .card.used .cbx,tr.used .cbx{background:#16a34a;border-color:#16a34a;color:#fff}
  tr .cbx{position:static}
  .usedb{display:inline-grid;place-items:center;width:16px;height:16px;border-radius:50%;background:#16a34a;color:#fff;font-size:10px;font-weight:900;margin-left:5px;cursor:pointer;vertical-align:middle}
  .usedb:hover{background:#ef4444}
  .tb tr.sel td{background:#1a2440}
  .tb tr.used td{opacity:.5}
  .selbar{display:flex;align-items:center;gap:8px;flex-wrap:wrap;padding:8px 14px;border-top:1px solid #ff9900;background:#14203a;font-size:12px;color:#e2e8f0}
  .selbar.hide{display:none}
  .selbar .cnt b{color:#ff9900;font-size:14px}
  .selbar .muted{color:#94a3b8}
  .selbar select{height:24px}
  .ib[disabled]{opacity:.45;cursor:not-allowed}
  .ib.uclr{border-color:#14532d;color:#86efac}
  .ib.uclr:hover{background:#3b0d0d;border-color:#ef4444;color:#fca5a5}
  .upd{position:fixed;right:22px;bottom:22px;z-index:2147483001;width:320px;background:#0b1220;color:#e2e8f0;border:1px solid #ff9900;border-radius:12px;box-shadow:0 14px 40px rgba(0,0,0,.5);padding:10px 12px;font-size:12px;animation:upIn .22s ease-out}
  .upd.hide{display:none}
  .upd.done{border-color:#22c55e}
  .upd .uh{display:flex;align-items:center;gap:7px}
  .upd .ui{width:22px;height:22px;border-radius:6px;display:grid;place-items:center;background:#ff9900;color:#111;font-weight:900;flex:none}
  .upd.done .ui{background:#22c55e}
  .upd .uv{color:#94a3b8;font-size:11px;margin-left:auto}
  .upd .ux{background:none;border:0;color:#94a3b8;cursor:pointer;font-size:13px;padding:0 2px}
  .upd .ux:hover{color:#fff}
  .upd ul{margin:8px 0 2px;padding-left:16px;color:#cbd5e1;max-height:120px;overflow:auto}
  .upd li{margin:2px 0}
  .upd .ua{display:flex;gap:6px;justify-content:flex-end;margin-top:8px}
  @keyframes upIn{from{opacity:0;transform:translateY(12px)}to{opacity:1;transform:none}}
  .tag.sup{color:#fde68a;border-color:#78350f;background:#2a1a05;font-weight:800}
  .seg button.sep{margin-left:9px;position:relative}
  .seg button.sep:before{content:'';position:absolute;left:-6px;top:5px;bottom:5px;width:1px;background:#2b3a55}
  .msel{position:relative}
  .mpop{position:absolute;top:36px;left:0;z-index:30;width:310px;background:#0b1220;border:1px solid #2b3a55;border-radius:10px;box-shadow:0 16px 40px rgba(0,0,0,.55);padding:8px;display:flex;flex-direction:column;gap:6px}
  .mpop.hide{display:none}
  .mpop input[type=search]{width:100%}
  .mact{display:flex;gap:6px}
  .mlist{max-height:300px;overflow:auto;display:flex;flex-direction:column;gap:1px}
  .mopt{display:flex;align-items:center;gap:8px;padding:5px 6px;border-radius:6px;cursor:pointer;color:#e2e8f0;font-size:12px;user-select:none}
  .mopt:hover{background:#111a2e}
  .mopt.on{background:#1a2440}
  .mopt .mn{flex:1;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
  .mopt .mc{font-size:11px;color:#94a3b8;font-variant-numeric:tabular-nums}
  .selbar .muted b{color:#ffcf87}
  .sbar{display:flex;align-items:center;gap:8px;flex-wrap:wrap;background:#1a2440;border:1px solid #ff9900;border-radius:10px;padding:7px 10px;margin-bottom:10px;font-size:12px;color:#e2e8f0}
  .sbar .ib{margin-left:auto}
  .nbar{border-color:#155e75}
  .nbar .tseg{margin-left:auto}
  .sbar small{color:#94a3b8}
  #qI.act{border-color:#ff9900;box-shadow:0 0 0 1px #ff9900}
  .tag.ib{color:#93c5fd;border-color:#1e3a8a;background:#0b1a3a;font-weight:800}
  .tag.ob{color:#f9a8d4;border-color:#831843;background:#2a0b1c;font-weight:800}
  .seg button .cnt{font-size:10px;opacity:.75;margin-left:4px;font-variant-numeric:tabular-nums}
  .tag.te{color:#ddd6fe;border-color:#5b21b6;background:#241445;font-weight:800}
  .chip.rest{border-style:dashed;opacity:.8}
  .chip.rest .n{color:#c4b5fd}
  .chip .rtag{font-size:9.5px;color:#a78bfa;margin-top:2px;white-space:nowrap}
  .frest{background:#241445;border:1px solid #5b21b6;color:#ddd6fe;border-radius:999px;padding:2px 9px;font-weight:700}
  .frest small{color:#a78bfa}
  .modal{position:absolute;inset:0;background:rgba(5,10,20,.78);z-index:8;display:flex;align-items:flex-start;justify-content:center;padding:40px 14px;overflow:auto}
  .modal.hide{display:none}
  .mbox{background:#0b1220;border:1px solid #2b3a55;border-radius:12px;box-shadow:0 20px 50px rgba(0,0,0,.6);padding:14px 16px;width:min(760px,100%);color:#e2e8f0;font-size:12.5px}
  .mbox h3{margin:0 0 4px;font-size:15px}
  .mbox .mh{color:#94a3b8;margin:0 0 10px;font-size:12px;line-height:1.45}
  .mbox .mft{display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin-top:12px}
  .caltb{width:100%;border-collapse:collapse}
  .caltb th,.caltb td{padding:5px 6px;border-bottom:1px solid #182238;text-align:center}
  .caltb th{color:#94a3b8;font-weight:700}
  .caltb th.today{color:#ff9900}
  .caltb td.l{text-align:left;font-weight:900;color:#ffb84d;white-space:nowrap}
  .caltb td.l small{color:#94a3b8;font-weight:600}
  .caltb td.today{background:#14203a}
  .caltb .pc{display:block;font-size:9.5px;color:#64748b;margin-top:1px}
  .caltb .st{font-size:11px;color:#94a3b8;white-space:nowrap}
  .tag.nh{color:#fed7aa;border-color:#c2410c;background:#3a1a06;font-weight:800}
  .tesel{display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin-bottom:8px}
  .tesel input[type=date]{height:28px}
  .tecur{font-weight:800;color:#ddd6fe;background:#241445;border:1px solid #5b21b6;border-radius:999px;padding:2px 10px}
  .tecur.on{color:#ffcf87;background:#231a0b;border-color:#5a4520}
  .teup{display:flex;gap:6px;align-items:center;flex-wrap:wrap;margin-bottom:8px;color:#94a3b8;font-size:11.5px}
  .teNext{background:#5b21b6;color:#fff;border-radius:999px;padding:0 6px;font-size:10px;margin-left:3px}
  .mbox textarea{width:100%;min-height:150px;background:#111a2e;border:1px solid #2b3a55;color:#e2e8f0;border-radius:8px;padding:8px;font-family:Consolas,monospace;font-size:12px;resize:vertical;outline:none}
  .mbox textarea:focus{border-color:#ff9900}
  .tag.new{color:#67e8f9;border-color:#155e75;background:#082f3a;font-weight:700}
  .tb tr.mrow{cursor:pointer}
  .tb tr.mrow.sel td{background:#1a2440}
  .tb tfoot td{font-weight:800;border-top:1px solid #2b3a55;background:#0d1526;position:sticky;bottom:-12px}
  .pbar{display:inline-block;width:110px;height:6px;background:#1f2a44;border-radius:3px;vertical-align:middle;margin-left:8px;overflow:hidden}
  .pbar i{display:block;height:100%;border-radius:3px}
  .num{text-align:right;font-variant-numeric:tabular-nums}
  .hint{color:#64748b;font-size:11px;margin:0 0 8px}
  `;

  let root, host, toastT;
  const $ = s => root.querySelector(s);

  function buildUI() {
    host = document.createElement('div');
    host.id = 'frd-host';
    document.body.appendChild(host);
    root = host.attachShadow({ mode: 'open' });
    root.innerHTML = `<style>${CSS}</style>
      <div class="upd hide" id="upd"></div>
      <div class="fab hide" id="fab" data-act="open" title="Abrir Roster (Alt+R)">👥 <span id="fabTxt">Roster</span></div>
      <div class="panel hide" id="panel">
        <div class="hdr" id="hdr">
          <div class="logo">R</div>
          <div><div class="ttl">Roster por turno · ${esc(WH)}</div><div class="sub2" id="subT">—</div></div>
          <div class="sp"></div>
          <button class="ib" data-act="help" title="¿Cómo se usa? (recorrido de 5 pasos)">❓</button>
          <button class="ib" data-act="refresh" title="Actualizar checadas ahora">⟳ Actualizar</button>
          <button class="ib" data-act="selMode" id="selB" title="Modo Zone RA: selecciona AA (clic, Shift+clic para un rango), ponles área, copia sus logins y quedan marcados ✓">📍 Modo Zone RA</button>
          <div class="msel" id="cpBox">
            <button class="ib" data-act="cpToggle" title="Copiar logins o badges de la lista que estás viendo">⧉ Copiar ▾</button>
            <div class="mpop cpop hide" id="cpPop">
              <button class="ib" data-act="logins">⧉ Logins <small>uno por línea</small></button>
              <button class="ib" data-act="loginsC">⧉ Logins <small>con coma</small></button>
              <button class="ib" data-act="badges">🪪 Badges <small>uno por línea</small></button>
              <button class="ib" data-act="badgesC">🪪 Badges <small>con coma</small></button>
            </div>
          </div>
          <button class="ib pri" data-act="csv" title="Exportar a CSV la lista que estás viendo">⇩ CSV</button>
          <button class="ib" data-act="min" title="Minimizar (Alt+R)">—</button>
        </div>
        <div class="err" id="err"></div>
        <div class="ctr">
          <div class="seg" id="segT"><button data-type="D">☀ Día</button><button data-type="N">☾ Noche</button></div>
          <input type="date" id="dateI" title="Fecha de INICIO del turno">
          <div class="seg" id="segD" title="Filtrar por departamento (Dept ID)"></div>
          <button class="ib" data-act="auto" id="autoB" title="Volver al turno actual automáticamente">⏱ Auto</button>
          <input type="search" id="qI" placeholder="Nombre, login, ID o badge · pega varios · Enter" style="flex:1;min-width:150px" autocomplete="off" spellcheck="false" title="Busca uno o varios AA. Puedes pegar varios logins / IDs (una columna de Excel, o separados por coma, espacio o salto de línea) o arrastrar aquí un archivo .xlsx / .csv">
          <button class="ib pri" data-act="search" title="Buscar (Enter) · Esc para limpiar">🔍</button>
          <button class="ib" data-act="qFile" title="Cargar Excel (.xlsx) o CSV con logins, Employee ID o badge: verás exactamente esos AA">📂</button>
          <input type="file" id="qFileI" accept=".xlsx,.xlsm,.csv,.txt" style="display:none">
          <div class="msel" id="mgrBox">
            <button class="ib" data-act="mgrToggle" id="mgrBtn" title="Filtrar por uno o varios managers">👤 Managers ▾</button>
            <div class="mpop hide" id="mgrPop">
              <input type="search" id="mgrQ" placeholder="Filtrar managers…" autocomplete="off" spellcheck="false">
              <div class="mact"><button class="ib sm" data-act="mgrAll" title="Marca todos los managers que se ven en la lista">☑ Marcar visibles</button><button class="ib sm" data-act="mgrClear">✕ Quitar filtro</button></div>
              <div class="mlist" id="mgrList"></div>
            </div>
          </div>
          <div class="seg" id="segV"><button data-view="grid" title="Tarjetas con foto">▦</button><button data-view="table" title="Tabla compacta">☰</button></div>
          <button class="ib" data-act="more" id="moreB" title="Orden, agrupar y opciones">⚙ Más <span class="dot" id="moreDot"></span></button>
        </div>
        <div class="more hide" id="more">
          <label>Orden <select id="sortS">
            <option value="name">Orden: Nombre</option>
            <option value="mgr">Orden: Manager</option>
            <option value="checkin">Orden: Check-in</option>
            <option value="status">Orden: Estado</option>
            <option value="shift">Orden: Turno</option>
            <option value="tenAsc">Orden: Antigüedad ↑ (menos días)</option>
            <option value="tenDesc">Orden: Antigüedad ↓ (más días)</option>
          </select></label>
          <label>Agrupar <select id="grpS">${Object.entries(GROUP_BY).map(([k, v]) => `<option value="${k}">${v}</option>`).join('')}</select></label>
          <label><input type="checkbox" id="autoC"> Auto-actualizar cada ${AUTO_REFRESH_MIN} min</label>
          <label title="Minutos después del inicio del turno para marcar Tarde">Tolerancia <input type="number" id="tolI" min="0" max="120"> min</label>
          <button class="ib sm" data-act="mgrCsv" title="Resumen por manager: HC programado, presentes, faltas, TE y %">⇩ CSV por manager</button>
        </div>
        <div class="chips" id="chips"></div>
        <div class="kpis" id="kpis"></div>
        <div class="fbar" id="fbar"></div>
        <div class="body" id="body"></div>
        <div class="selbar hide" id="selbar"></div>
        <div class="ftr">
          <span id="rosterInfo">Roster: —</span>
          <button class="ib sm" data-act="reroster" title="Volver a descargar el Employee Roster">↻ Recargar roster</button>
          <span id="usedFtr"></span>
          <span class="sp"></span>
          <span id="winInfo"></span>
          <button class="ib sm" data-act="updCheck" title="Revisar si hay una versión nueva en GitHub">⬆ Buscar actualización</button>
          <span>v${VERSION}</span>
        </div>
        <div class="modal hide" id="helpM"><div class="mbox hbox" id="helpBox"></div></div>
        <div class="modal hide" id="calM"><div class="mbox" id="calBox"></div></div>
        <div class="modal hide" id="teM"><div class="mbox" id="teBox"></div></div>
        <div class="ld" id="ld"><div><div class="spin"></div><div id="ldT">Cargando…</div></div></div>
        <div class="toast" id="toast"></div>
      </div>`;

    // Foto no disponible -> se queda la inicial
    root.addEventListener('error', ev => { const t = ev.target; if (t && t.tagName === 'IMG') t.style.display = 'none'; }, true);

    root.addEventListener('click', onClick);
    const qI = $('#qI');
    qI.addEventListener('keydown', ev => {
      ev.stopPropagation();                       // que FCLM no capture las teclas
      if (ev.key === 'Enter') { ev.preventDefault(); applySearch(); }
      else if (ev.key === 'Escape') { ev.preventDefault(); clearSearch(); }
    });
    qI.addEventListener('keyup', ev => ev.stopPropagation());
    qI.addEventListener('keypress', ev => ev.stopPropagation());
    qI.addEventListener('input', () => { if (!qI.value.trim() && S.q) clearSearch(); });
    // Pegar varios (columna de Excel, lista con saltos de línea o tabs): busca directo
    qI.addEventListener('paste', ev => {
      const t = ((ev.clipboardData || window.clipboardData) && (ev.clipboardData || window.clipboardData).getData('text')) || '';
      if (!/[\r\n\t]/.test(t.trim())) return;              // pegado normal de una sola línea
      ev.preventDefault();
      qI.value = t.split(/[\r\n\t]+/).map(x => x.trim()).filter(Boolean).join('; ');
      S.qFile = null;
      applySearch();
    });
    qI.addEventListener('dragover', ev => { if (ev.dataTransfer && [...ev.dataTransfer.types].includes('Files')) { ev.preventDefault(); qI.classList.add('drop'); } });
    qI.addEventListener('dragleave', () => qI.classList.remove('drop'));
    qI.addEventListener('drop', ev => {
      qI.classList.remove('drop');
      const f = ev.dataTransfer && ev.dataTransfer.files && ev.dataTransfer.files[0];
      if (f) { ev.preventDefault(); loadListFile(f); }
    });
    $('#qFileI').addEventListener('change', ev => loadListFile(ev.target.files && ev.target.files[0]));
    root.addEventListener('change', ev => { if (ev.target && ev.target.id === 'sepS') { S.sep = ev.target.value; save(); } });
    $('#grpS').addEventListener('change', ev => { S.group = ev.target.value; save(); render(); });
    root.addEventListener('change', ev => {
      const t = ev.target; if (!t || !t.dataset || !t.dataset.cal) return;
      const c = t.dataset.cal, i = +t.dataset.dow, d = D.calDraft[c] || (D.calDraft[c] = []);
      if (t.checked) { if (!d.includes(i)) d.push(i); } else D.calDraft[c] = d.filter(x => x !== i);
    });
    ['keydown', 'keyup', 'keypress'].forEach(tp => root.addEventListener(tp, ev => {
      if (!ev.target || ev.target.id !== 'teTA') return;
      ev.stopPropagation();
      if (tp === 'keydown' && ev.key === 'Escape') { ev.preventDefault(); $('#teM').classList.add('hide'); }
      if (tp === 'keydown' && ev.key === 'Enter' && (ev.ctrlKey || ev.metaKey)) { ev.preventDefault(); saveTEFromUI(); }
    }, true));
    root.addEventListener('change', ev => { if (ev.target && ev.target.id === 'teDate' && ev.target.value) teSwitch(D.teEdit.type, parseISO(ev.target.value)); });
    $('#calM').addEventListener('mousedown', ev => { if (ev.target.id === 'calM') $('#calM').classList.add('hide'); });
    $('#teM').addEventListener('mousedown', ev => { if (ev.target.id === 'teM') $('#teM').classList.add('hide'); });
    // Campo Área (barra de selección): se re-dibuja, por eso se escucha en el shadow root
    root.addEventListener('input', ev => {
      if (!ev.target || ev.target.id !== 'areaI') return;
      S.area = ev.target.value.trim(); save();
      const b = root.querySelector('[data-act=selCopy]'); if (b) b.textContent = copyLabel();
    });
    ['keydown', 'keyup', 'keypress'].forEach(t => root.addEventListener(t, ev => {
      if (!ev.target || ev.target.id !== 'areaI') return;
      ev.stopPropagation();                                     // que FCLM no capture las teclas
      if (t === 'keydown' && ev.key === 'Enter') { ev.preventDefault(); copySelected(); }
    }));
    // Multi-manager
    const mQ = $('#mgrQ');
    mQ.addEventListener('input', renderMgrList);
    ['keydown', 'keyup', 'keypress'].forEach(t => mQ.addEventListener(t, ev => {
      ev.stopPropagation();
      if (t === 'keydown' && ev.key === 'Escape') { ev.preventDefault(); $('#mgrPop').classList.add('hide'); }
    }));
    root.addEventListener('change', ev => {
      const t = ev.target;
      if (!t || !t.dataset || t.dataset.mchk === undefined) return;
      const m = t.dataset.mchk;
      if (t.checked) { if (!S.mgrs.includes(m)) S.mgrs.push(m); }
      else S.mgrs = S.mgrs.filter(x => x !== m);
      clearSearch(true); render();
    });
    document.addEventListener('mousedown', ev => {
      const box = $('#mgrBox'); if (!box) return;
      if (!ev.composedPath().includes(box)) $('#mgrPop').classList.add('hide');
      const cb = $('#cpBox'); if (cb && !ev.composedPath().includes(cb)) $('#cpPop').classList.add('hide');
    }, true);
    $('#helpM').addEventListener('mousedown', ev => { if (ev.target.id === 'helpM') $('#helpM').classList.add('hide'); });
    // TE: cargar Excel / CSV (botón o arrastrar al cuadro de texto)
    root.addEventListener('change', ev => { if (ev.target && ev.target.id === 'teFileI') loadTEFile(ev.target.files && ev.target.files[0]); });
    root.addEventListener('dragover', ev => { if (ev.target && ev.target.id === 'teTA' && ev.dataTransfer && [...ev.dataTransfer.types].includes('Files')) { ev.preventDefault(); ev.target.classList.add('drop'); } });
    root.addEventListener('dragleave', ev => { if (ev.target && ev.target.id === 'teTA') ev.target.classList.remove('drop'); });
    root.addEventListener('drop', ev => {
      if (!ev.target || ev.target.id !== 'teTA') return;
      ev.target.classList.remove('drop');
      const f = ev.dataTransfer && ev.dataTransfer.files && ev.dataTransfer.files[0];
      if (f) { ev.preventDefault(); loadTEFile(f); }
    });
    $('#sortS').addEventListener('change', ev => { S.sort = ev.target.value; save(); render(); });
    $('#dateI').addEventListener('change', ev => { if (!ev.target.value) return; S.date = parseISO(ev.target.value); S.manual = true; loadAtt(true); });
    $('#autoC').addEventListener('change', ev => { S.auto = ev.target.checked; save(); });
    $('#tolI').addEventListener('change', ev => { S.tol = clamp(parseInt(ev.target.value, 10) || 0, 0, 120); save(); render(); });

    // Arrastrar
    $('#hdr').addEventListener('mousedown', ev => {
      if (ev.button !== 0 || ev.target.closest('button,input,select,a')) return;
      const p = $('#panel'), r = p.getBoundingClientRect(), ox = ev.clientX - r.left, oy = ev.clientY - r.top;
      const mv = e2 => { S.x = e2.clientX - ox; S.y = e2.clientY - oy; place(); };
      const up = () => { window.removeEventListener('mousemove', mv); window.removeEventListener('mouseup', up); save(); };
      window.addEventListener('mousemove', mv); window.addEventListener('mouseup', up);
      ev.preventDefault();
    });
    // Redimensionar (guardar tamaño)
    let rT;
    new ResizeObserver(() => {
      const p = $('#panel'); if (!p.offsetWidth) return;
      clearTimeout(rT); rT = setTimeout(() => { S.w = p.offsetWidth; S.h = p.offsetHeight; save(); }, 300);
    }).observe($('#panel'));
    window.addEventListener('resize', () => { if (!S.min) place(); });
    document.addEventListener('keydown', ev => { if (ev.altKey && (ev.code === 'KeyR' || ev.key === 'r')) { ev.preventDefault(); toggleMin(); } });
  }

  function place() {
    const p = $('#panel');
    const w = clamp(S.w, 600, Math.max(600, innerWidth - 10)), h = clamp(S.h, 380, Math.max(380, innerHeight - 10));
    if (S.x == null) S.x = innerWidth - w - 20;
    S.x = clamp(S.x, 0, Math.max(0, innerWidth - 140));
    S.y = clamp(S.y, 0, Math.max(0, innerHeight - 50));
    Object.assign(p.style, { left: S.x + 'px', top: S.y + 'px', width: w + 'px', height: h + 'px' });
  }

  function showState() {
    $('#panel').classList.toggle('hide', S.min);
    $('#fab').classList.toggle('hide', !S.min);
    if (!S.min) place();
    if (!$('#upd').classList.contains('hide')) placeBanner();
  }

  function toggleMin(force) {
    S.min = typeof force === 'boolean' ? force : !S.min;
    save(); showState();
    if (!S.min) {
      maybeHelp();
      ensureLoaded().then(() => {
        if (D.att && Date.now() - D.att.ts > ATT_CACHE_MIN * 60000) loadAtt(true); else render();
      });
    }
  }

  function onClick(ev) {
    const t = ev.target.closest('[data-act],[data-type],[data-view],[data-letter],[data-kpi],[data-copy],[data-preset],[data-mgr],[data-dept],[data-unuse],[data-pick],[data-gtog],[data-gsel],[data-gcopy],[data-fclr],[data-calp],[data-tet],[data-tek]');
    if (!t) return;
    const d = t.dataset;
    if (d.copy !== undefined) {
      ev.preventDefault();
      if (d.copy && d.kind) { copyText(d.copy, `${d.kind === 'badge' ? 'Badge' : 'Employee ID'} copiado: ${d.copy}`); return; }
      if (d.copy) {
        if (!S.selMode) { copyText(d.copy, 'Login copiado: ' + d.copy); return; }
        const ar = S.area;
        copyText(d.copy, `Login copiado y marcado ✓${ar ? ' → ' + ar : ''}: ${d.copy}`);
        if (d.id) { setUsed([d.id], true, ar); S.sel.delete(d.id); render(); }
      }
      return;
    }
    if (d.unuse) { setUsed([d.unuse], false); toast('Marca quitada'); render(); return; }
    if (d.fclr) { clearFilter(d.fclr); save(); render(); return; }
    if (d.tet) { if (d.tet !== D.teEdit.type) teSwitch(d.tet, D.teEdit.date); return; }
    if (d.tek) { teSwitch(d.tek[0], parseISO(d.tek.split('_')[1])); return; }
    if (d.calp) {
      D.calDraft[d.calp] = d.v === 'front' ? [0, 1, 2, 3] : d.v === 'back' ? [4, 5, 6] : null;
      renderCal(); return;
    }
    if (d.gtog !== undefined) { const g = gid(d.gtog); if (S.collapsed.has(g)) S.collapsed.delete(g); else S.collapsed.add(g); render(); return; }
    if (d.gsel !== undefined || d.gcopy !== undefined) {
      const k = d.gsel !== undefined ? d.gsel : d.gcopy;
      const items = (D.lastList || []).filter(x => groupKey(x) === k);
      if (d.gcopy !== undefined) {
        const bd = S.copyKind === 'badge', ls = [...new Set(items.map(x => bd ? x.e.badge : x.e.login).filter(Boolean))];
        if (ls.length) copyText(ls.join(SEPS[S.sep].j), `${ls.length} ${bd ? 'badges' : 'logins'} de “${groupLabel(k)}” copiados`); else toast(`Sin ${bd ? 'badges' : 'logins'} en este grupo`);
        return;
      }
      const av = items.filter(x => x.e.login && !isUsed(x.e.id));
      av.forEach(x => S.sel.add(x.e.id));
      root.querySelectorAll('[data-pick]').forEach(el => el.classList.toggle('sel', S.sel.has(el.dataset.pick)));
      renderSelBar(D.lastList || []);
      toast(av.length ? `${av.length} seleccionados de “${groupLabel(k)}”` : 'No hay disponibles en este grupo');
      return;
    }
    if (d.pick) {
      if (ev.target.closest('a')) return;                   // el nombre sigue abriendo Time Details
      const L = D.lastList || [];
      if (ev.shiftKey && D.lastPick && D.lastPick !== d.pick) {      // Shift+clic: selecciona todo el rango
        const ids = L.map(x => x.e.id), a = ids.indexOf(D.lastPick), b = ids.indexOf(d.pick);
        if (a >= 0 && b >= 0) {
          const on = !S.sel.has(d.pick) || S.sel.has(D.lastPick);
          let n = 0;
          for (const x of L.slice(Math.min(a, b), Math.max(a, b) + 1)) {
            if (!x.e.login || isUsed(x.e.id)) continue;
            if (on) S.sel.add(x.e.id); else S.sel.delete(x.e.id); n++;
          }
          root.querySelectorAll('[data-pick]').forEach(el => el.classList.toggle('sel', S.sel.has(el.dataset.pick)));
          D.lastPick = d.pick; renderSelBar(L);
          toast(`${n} AA ${on ? 'seleccionados' : 'quitados'} de una vez`);
          return;
        }
      }
      if (isUsed(d.pick)) { toast('Ya usado en este turno · clic en ✓ para quitar la marca'); return; }
      if (S.sel.has(d.pick)) S.sel.delete(d.pick); else S.sel.add(d.pick);
      t.classList.toggle('sel', S.sel.has(d.pick));          // solo actualiza esa tarjeta/fila (rápido)
      D.lastPick = d.pick;
      renderSelBar(L);
      return;
    }
    if (S.q && (d.kpi || d.letter || d.dept || d.type || d.preset || d.view === 'mgr')) clearSearch(true);
    if (d.mgr !== undefined) {
      if (!d.mgr) return;
      if (ev.ctrlKey || ev.metaKey) {           // Ctrl+clic: agrega/quita de la selección sin salir de la vista
        S.mgrs = S.mgrs.includes(d.mgr) ? S.mgrs.filter(x => x !== d.mgr) : S.mgrs.concat(d.mgr);
        render(); return;
      }
      S.mgrs = [d.mgr]; S.view = S.prevView || 'grid'; save(); render();
      toast('Filtrando: ' + fmtName(d.mgr));
      return;
    }
    if (d.type) { if (S.type !== d.type) { S.type = d.type; S.date = defaultDate(d.type); S.manual = true; S.mgrs = []; loadAtt(true); } return; }
    if (d.dept) { if (S.dept !== d.dept) { S.dept = d.dept; save(); render(); } return; }
    if (d.view) { if (d.view === 'mgr' && S.view !== 'mgr') S.prevView = S.view; S.view = d.view; save(); render(); return; }
    if (d.letter) {
      const i = S.letters.indexOf(d.letter);
      if (i >= 0) S.letters.splice(i, 1); else S.letters.push(d.letter);
      save(); render(); return;
    }
    if (d.preset) {
      if (d.preset === 'def') S.letters = DEFAULT_LETTERS.slice();
      else if (d.preset === 'none') S.letters = [];
      else S.letters = [...new Set(D.roster.filter(e => code2(e)[0] === S.type).map(e => code2(e)[1]).filter(Boolean))];
      save(); render(); return;
    }
    if (d.kpi) {
      const was = S.status;
      S.status = (S.status === d.kpi || d.kpi === 'all') ? 'all' : d.kpi;
      if (S.status === 'new' && was !== 'new' && !/^ten/.test(S.sort)) { S.prevSort = S.sort; S.sort = 'tenAsc'; }
      else if (was === 'new' && S.status !== 'new' && S.prevSort) { S.sort = S.prevSort; S.prevSort = null; } if (S.view === 'mgr') S.view = S.prevView || 'grid'; save(); render(); return; }
    switch (d.act) {
      case 'open': toggleMin(false); break;
      case 'min': toggleMin(true); break;
      case 'refresh': loadAtt(true); break;
      case 'csv': exportCSV(); break;
      case 'qFile': $('#qFileI').click(); break;
      case 'copyMiss': { const m = (D.lastSearch || {}).miss || []; if (m.length) copyText(m.join('\n'), `${m.length} no encontrados copiados`); break; }
      case 'calOpen': openCal(); break;
      case 'calClose': $('#calM').classList.add('hide'); break;
      case 'calDeduce': {
        if (D.deducing) break;
        D.deducing = true; t.disabled = true;
        deduceCal().catch(e => renderCal('Error: ' + e.message)).finally(() => { D.deducing = false; });
        break;
      }
      case 'calSave': {
        getCal();
        const off = offCal(), local = Object.assign({}, D.calLocal);
        const same = (a, b) => Array.isArray(a) && Array.isArray(b) && a.length === b.length && a.every((v, i) => v === b[i]);
        for (const c in D.calDraft) {
          const v = D.calDraft[c] ? D.calDraft[c].slice().sort((a, b) => a - b) : null;
          if (v === null) { if (off[c]) local[c] = 'auto'; else delete local[c]; }
          else if (same(v, off[c])) delete local[c];
          else local[c] = v;
        }
        saveCal(local); $('#calM').classList.add('hide'); render();
        toast(Object.keys(local).length ? `Calendario guardado · ${Object.keys(local).length} ajuste(s) local(es)` : 'Calendario guardado (oficial)'); break;
      }
      case 'calOfficial': if (window.confirm('¿Borrar tus ajustes locales y usar el calendario oficial?')) { saveCal({}); openCal(); render(); toast('Usando el calendario oficial'); } break;
      case 'calExport': {
        const out = {}; const all = Object.assign({}, getCal());
        for (const c in D.calDraft) all[c] = D.calDraft[c] ? D.calDraft[c].slice().sort((a, b) => a - b) : 'auto';
        Object.keys(all).sort().forEach(c => { if (Array.isArray(all[c])) out[c] = all[c]; });
        copyText(`${WH}: ${JSON.stringify(out).replace(/"/g, '').replace(/,(?=[A-Z])/g, ', ')}`, 'Calendario copiado: envíalo para oficializarlo');
        break;
      }
      case 'teOpen': openTE(); break;
      case 'teClose': $('#teM').classList.add('hide'); break;
      case 'teSave': saveTEFromUI(); break;
      case 'teClear': {
        const E = D.teEdit;
        if (window.confirm(`¿Borrar la lista de TE de ${SHIFTS[E.type].label} ${ymd(E.date)}?`)) { setTE([], teKeyOf(E.type, E.date)); render(); renderTE(true); toast('Lista de TE borrada'); }
        break;
      }
      case 'teToday': teSwitch(S.type, S.date); break;
      case 'teTomorrow': teSwitch(D.teEdit.type, addDays(D.teEdit.date, 1)); break;
      case 'badges': case 'badgesC': copyBadges(d.act === 'badgesC'); S.copyKind = 'badge'; save(); $('#cpPop').classList.add('hide'); break;
      case 'mgrCsv': exportMgrCSV(); break;
      case 'help': openHelp(0); break;
      case 'helpNext': D.helpI = Math.min(HELP.length - 1, D.helpI + 1); renderHelp(); break;
      case 'helpPrev': D.helpI = Math.max(0, D.helpI - 1); renderHelp(); break;
      case 'helpClose': $('#helpM').classList.add('hide'); break;
      case 'teFile': $('#teFileI').click(); break;
      case 'planCsv': exportPlanCSV(); break;
      case 'more': S.more = !S.more; save(); syncCtl(); break;
      case 'freset': ['letters', 'dept', 'mgrs', 'status', 'q', 'hideUsed', 'others'].forEach(clearFilter); save(); render(); toast('Filtros restablecidos'); break;
      case 'gcol': (D.groupKeys || []).forEach(k => S.collapsed.add(gid(k))); render(); break;
      case 'gexp': (D.groupKeys || []).forEach(k => S.collapsed.delete(gid(k))); render(); break;
      case 'selMode':
        S.selMode = !S.selMode; D.lastPick = null;
        if (!S.selMode) { S.sel.clear(); if (S.status === 'used') S.status = 'all'; }
        render(); toast(S.selMode ? 'Modo Zone RA: clic para seleccionar · Shift+clic para un rango' : 'Modo Zone RA apagado · copiar un login ya no lo marca');
        break;
      case 'selCopy': copySelected(); break;
      case 'selClear': S.sel.clear(); root.querySelectorAll('[data-pick].sel').forEach(el => el.classList.remove('sel')); renderSelBar(D.lastList || []); break;
      case 'pickVis': pickVisible(); root.querySelectorAll('[data-pick]').forEach(el => el.classList.toggle('sel', S.sel.has(el.dataset.pick))); renderSelBar(D.lastList || []); break;
      case 'hideUsed': S.hideUsed = !S.hideUsed; save(); render(); break;
      case 'usedVisClear': {
        const ids = (D.lastList || []).filter(x => isUsed(x.e.id)).map(x => x.e.id);
        if (ids.length && window.confirm(`¿Quitar la palomita ✓ a los ${ids.length} AA de la lista visible?`)) { setUsed(ids, false); render(); toast(`${ids.length} palomitas quitadas`); }
        break;
      }
      case 'usedReset': {
        const n = Object.keys(D.used || {}).length;
        if (n && window.confirm(`¿Quitar las ${n} palomitas de este turno?`)) { setUsed(Object.keys(D.used), false); render(); toast('Marcas reiniciadas'); }
        break;
      }
      case 'tenAsc': case 'tenDesc': S.sort = d.act; S.prevSort = S.prevSort || null; save(); render(); $('#body').scrollTop = 0; break;
      case 'tenFlip': S.sort = S.sort === 'tenAsc' ? 'tenDesc' : 'tenAsc'; save(); render(); $('#body').scrollTop = 0; break;
      case 'updNow': window.open(UPDATE_URL, '_blank'); hideBanner(); toast('Confirma “Actualizar” en Tampermonkey y recarga FCLM'); break;
      case 'updLater': { const st = store.get('upd', {}); st.dismissed = st.ver; store.set('upd', st); hideBanner(); break; }
      case 'updClose': hideBanner(); break;
      case 'updCheck': checkUpdate(true); break;
      case 'mgrToggle': toggleMgrPop(); break;
      case 'mgrClear': S.mgrs = []; clearSearch(true); render(); break;
      case 'mgrAll': {
        const q = norm($('#mgrQ').value);
        const vis = [...(D.mgrCounts || new Map()).keys()].filter(m => !q || norm(m).includes(q));
        S.mgrs = [...new Set(S.mgrs.concat(vis))]; clearSearch(true); render(); break;
      }
      case 'search': applySearch(); break;
      case 'clearq': clearSearch(); break;
      case 'cpToggle': $('#cpPop').classList.toggle('hide'); break;
      case 'logins': case 'loginsC': copyLogins(d.act === 'loginsC'); S.copyKind = 'login'; save(); $('#cpPop').classList.add('hide'); break;
      case 'reroster': loadRoster(true).then(() => render()); break;
      case 'auto': { const s = detectShift(); S.type = s.type; S.date = s.date; S.manual = false; S.mgrs = []; loadAtt(true); break; }
    }
  }

  function busy(msg) { if (!root) return; $('#ld').classList.toggle('on', !!msg); if (msg) $('#ldT').textContent = msg; }
  function setErr(msg) { if (!root) return; const e = $('#err'); e.textContent = msg ? '⚠ ' + msg : ''; e.classList.toggle('on', !!msg); }
  function toast(msg) {
    if (!root) return; const t = $('#toast'); t.textContent = msg; t.classList.add('on');
    clearTimeout(toastT); toastT = setTimeout(() => t.classList.remove('on'), 1800);
  }

  function renderDept() {
    const sel = new Set(S.letters.map(l => S.type + l));
    const cnt = { ops: 0, ib: 0, ob: 0, sup: 0, other: 0 };
    for (const e of D.roster) {
      if (!sel.has(code2(e))) continue;
      const g = grpOf(e);
      cnt[g]++;
      if (GROUPS[g] && GROUPS[g].ops) cnt.ops++;
    }
    const opts = [
      ['ops', 'Operaciones', 'HC disponible para Operaciones: Inbound + Outbound'],
      ['ib', 'Inbound', 'Dept ' + codesOf('ib')],
      ['ob', 'Outbound', 'Dept ' + codesOf('ob')],
      ['sup', 'Support', 'FC Support · Dept ' + codesOf('sup') + ' · NO cuenta en el HC de Operaciones'],
      ['other', 'Otros', 'Dept IDs sin clasificar · NO cuentan en el HC de Operaciones'],
    ];
    $('#segD').innerHTML = opts.map(([k, l, t]) =>
      `<button data-dept="${k}" class="${S.dept === k ? 'on' : ''}${k === 'sup' ? ' sep' : ''}" title="${esc(t)}">${l}<span class="cnt">${cnt[k]}</span></button>`).join('');
  }

  function toggleMgrPop() {
    const pop = $('#mgrPop'), open = pop.classList.contains('hide');
    pop.classList.toggle('hide', !open);
    if (!open) return;
    const pr = $('#panel').getBoundingClientRect(), br = $('#mgrBox').getBoundingClientRect();
    const right = br.left + 310 > pr.right - 8;
    pop.style.left = right ? 'auto' : '0'; pop.style.right = right ? '0' : 'auto';
    renderMgrList();
    setTimeout(() => $('#mgrQ').focus(), 0);
  }

  function renderMgrList() {
    const cs = D.mgrCounts || new Map(), q = norm($('#mgrQ').value);
    const box = $('#mgrList'), st = box.scrollTop;
    const ms = [...cs.keys()].sort((a, b) => a.localeCompare(b)).filter(m => !q || norm(m).includes(q));
    box.innerHTML = ms.length ? ms.map(m => {
      const c = cs.get(m), on = S.mgrs.includes(m);
      return `<label class="mopt ${on ? 'on' : ''}" title="${esc(fmtName(m))}: ${c.ck} con check-in de ${c.t}"><input type="checkbox" data-mchk="${esc(m)}" ${on ? 'checked' : ''}><span class="mn">${esc(fmtName(m))}</span><span class="mc">${c.ck}/${c.t}</span></label>`;
    }).join('') : `<div class="empty" style="padding:14px">Sin managers</div>`;
    box.scrollTop = st;
    const n = S.mgrs.length, b = $('#mgrBtn');
    b.textContent = n === 0 ? `👤 Managers: Todos (${cs.size}) ▾` : n === 1 ? `👤 ${fmtName(S.mgrs[0])} ▾` : `👤 ${n} managers ▾`;
    b.classList.toggle('on', n > 0);
    b.title = n ? 'Seleccionados: ' + S.mgrs.map(fmtName).join(' · ') : 'Filtrar por uno o varios managers';
  }

  function syncCtl() {
    root.querySelectorAll('#segT button').forEach(b => b.classList.toggle('on', b.dataset.type === S.type));
    root.querySelectorAll('#segV button').forEach(b => b.classList.toggle('on', b.dataset.view === S.view));
    $('#dateI').value = iso(S.date);
    $('#autoB').classList.toggle('on', !S.manual);
    $('#sortS').value = S.sort;
    $('#grpS').value = S.group;
    $('#more').classList.toggle('hide', !S.more);
    $('#moreB').classList.toggle('on', S.more);
    $('#moreDot').classList.toggle('on', S.group !== 'none' || S.sort !== 'name' || S.tol !== 10 || !S.auto);
    $('#autoC').checked = S.auto;
    $('#tolI').value = S.tol;
  }

  function renderChips() {
    const P = S.type, stats = {}, ms = mgrSet();
    for (const e of D.roster) {
      const c = code2(e);
      if (c[0] !== P || !c[1]) continue;
      if (ms && !ms.has(e.mgr)) continue;
      if (!matchDept(e)) continue;
      const s = stats[c[1]] || (stats[c[1]] = { t: 0, k: 0 });
      s.t++;
      const a = D.attMap.get(e.id);
      if (a && a.punches.some(p => p.type === 'In')) s.k++;
    }
    const extra = Object.keys(stats).filter(l => !DEFAULT_LETTERS.includes(l)).sort();
    const letters = [...DEFAULT_LETTERS, ...extra];
    $('#chips').innerHTML = letters.map(L => {
      const s = stats[L] || { t: 0, k: 0 }, pct = s.t ? Math.round(s.k * 100 / s.t) : 0, on = S.letters.includes(L);
      const si = schedInfo(P + L);
      if (!si.sched) {
        return `<div class="chip rest ${on ? 'on' : ''}" data-letter="${esc(L)}" title="${P}${esc(L)} descansa hoy (${si.src === 'cal' ? 'calendario' : `detectado automáticamente: ${si.pct}% de asistencia, por debajo del umbral de ${si.thr}% para ${si.n} AA${si.ref ? ` y del ${Math.round(si.ref * AUTO_REL)}% (60% de la letra más completa, ${si.ref}%)` : ''}`}). Solo cuentan como TE quienes checaron; los demás no son falta.">
          <span class="c">${P}${esc(L)}</span><span class="n">TE ${s.k}</span><div class="rtag">🛌 descanso${si.src === 'auto' ? ' · auto' : ''}</div></div>`;
      }
      return `<div class="chip ${on ? 'on' : ''}" data-letter="${esc(L)}" title="${P}${esc(L)} programado hoy${si.src === 'cal' ? ' (calendario)' : si.thr ? ` (auto: ${si.pct}% ≥ umbral ${si.thr}% para ${si.n} AA, o cerca de la letra más completa)` : ''}: ${s.k} con check-in de ${s.t} en roster (${pct}%)">
        <span class="c">${P}${esc(L)}</span><span class="n">${s.k}/${s.t}</span><div class="bar"><i style="width:${pct}%"></i></div></div>`;
    }).join('') + `<div class="chipAct"><button class="ib sm" data-preset="def">Base (6)</button><button class="ib sm" data-preset="all">Todos</button>
      <button class="ib sm" data-act="calOpen" title="Qué días trabaja cada letra">📅 Calendario</button>
      <button class="ib sm ${D.teSet.size ? 'on' : ''}" data-act="teOpen" title="Cargar logins que aceptaron tiempo extra, para este turno u otro día">📋 TE confirmado${D.teSet.size ? ' (' + D.teSet.size + ')' : ''}${(() => { const n = teUpcoming().filter(x => x.k !== teKey() && x.d >= sod(S.date)).length; return n ? ` <span class="teNext" title="Listas guardadas para próximos turnos">+${n} día${n === 1 ? '' : 's'}</span>` : ''; })()}</button></div>`;
  }

  function renderKpis(base) {
    const ros = base.filter(x => !x.other && x.sched !== false);
    const cnt = f => base.filter(f).length;
    const c = {
      all: base.length, prog: cnt(x => x.sched && !x.other), checked: cnt(x => x.firstIn && !x.te), none: cnt(x => x.st === 'none' && !x.te),
      avail: cnt(x => x.st === 'in' && !isUsed(x.e.id)), teall: cnt(x => x.te), te: cnt(x => x.te && x.firstIn),
      out: cnt(x => x.st === 'out'), late: cnt(x => x.isLate), noin: cnt(x => x.noIn), nw: cnt(x => x.isNew), nh: cnt(x => x.isNH),
      used: cnt(x => isUsed(x.e.id)), tens: cnt(x => x.teNoShow), tenc: D.teSet.size ? cnt(x => x.te && x.firstIn && !x.teConf) : 0,
    };
    const pct = ros.length ? Math.round(ros.filter(x => x.firstIn).length * 100 / ros.length) : 0;
    const V = [
      ['all', '👥 Todos', c.all, 'Todos los AA con los filtros actuales'],
      ['none', '❌ Faltas', c.none, 'Programados hoy sin check-in (no incluye letras en descanso)'],
      ['avail', '✅ Disponibles', c.avail, 'En piso y sin ✓ de Zone RA: listos para asignar'],
      ['teall', '⏱ TE', c.teall, 'Tiempo extra: AA de letras en descanso que checaron o con TE confirmado'],
      ['new', '🆕 Nuevos', c.nw, `Ingresaron hace menos de ${NEW_DAYS} días (NH = 0–${NH_DAYS} días)`],
    ];
    const A = [
      ['late', `⏰ Tarde >${S.tol}m`, 'red', c.late], ['noin', 'Falta In', 'amber', c.noin], ['tens', 'No show TE', 'red', c.tens],
      ['tenc', 'TE sin confirmar', 'amber', c.tenc], ['out', 'Fuera / break', 'amber', c.out], ['nh', `NH 0–${NH_DAYS}d`, 'amber', c.nh], ['used', '✓ Usados', 'green', c.used],
    ].filter(a => a[3] > 0 || S.status === a[0]);
    const pc = pct >= 90 ? 'green' : pct >= 75 ? 'amber' : 'red';
    $('#kpis').innerHTML =
      `<div class="views">${V.map(([k, l, v, t]) => `<button class="vw ${S.status === k ? 'on' : ''}" data-kpi="${k}" title="${esc(t)}">${l} <b>${v}</b></button>`).join('')}</div>
      <div class="sum">
        <span class="sk" data-kpi="all" title="HC programado (${esc(deptShort())}): letras que trabajan hoy, sin contar TE">HC programado <b>${c.prog}</b></span>
        <span class="sk" data-kpi="checked" title="Programados con check-in">Presentes <b class="t-green">${c.checked}</b></span>
        <span class="sk" data-kpi="none" title="Programados sin check-in">Faltas <b class="t-red">${c.none}</b></span>
        <span class="sk" data-kpi="all" title="% del HC programado con check-in">Asistencia <b class="t-${pc}">${pct}%</b><span class="bar"><i style="width:${pct}%"></i></span></span>
      </div>
      ${A.length ? `<div class="alerts">${A.map(([k, l, cls, v]) => `<button class="al al-${cls} ${S.status === k ? 'on' : ''}" data-kpi="${k}" title="Filtrar: ${esc(l)}">${esc(l)} <b>${v}</b></button>`).join('')}</div>` : ''}`;
    return { c, pct, ros: ros.length };
  }

  const deptTag = e => { const d = deptInfo(e); return d ? `<span class="tag ${d.cls}" title="Dept ${esc(e.dept)}${e.job ? ' · ' + esc(e.job) : ''}">${d.short}</span>` : (e.dept ? `<span class="tag" title="Dept ${esc(e.dept)}">${esc(e.dept)}</span>` : ''); };
  const newTag = x => x.isNH
    ? `<span class="tag nh" title="New Hire / periodo de curso · ingreso: ${esc(x.e.start)}">NH · ${Math.max(0, x.tenure)}d</span>`
    : x.isNew ? `<span class="tag new" title="Ingreso: ${esc(x.e.start)}">Nuevo · ${Math.max(0, x.tenure)}d</span>` : '';

  function mgrHTML(all) {
    const list = mgrStats(all);
    if (!list.length) return `<div class="empty">Sin managers para los turnos seleccionados.</div>`;
    const T = list.reduce((a, r) => { for (const k of ['t', 'ck', 'none', 'inn', 'out', 'late', 'nw', 'te']) a[k] += r[k]; return a; }, { t: 0, ck: 0, none: 0, inn: 0, out: 0, late: 0, nw: 0, te: 0 });
    const tp = T.t ? Math.round(T.ck * 100 / T.t) : 0;
    const col = p => p >= 90 ? '#22c55e' : p >= 70 ? '#f59e0b' : '#ef4444';
    const cell = p => `<span class="mono" style="color:${col(p)}">${p}%</span><span class="pbar"><i style="width:${p}%;background:${col(p)}"></i></span>`;
    return `<p class="hint">Ordenado de menor a mayor asistencia · clic: ver su gente · Ctrl+clic: seleccionar varios · solo roster de ${S.letters.map(l => S.type + l).join(', ')} · ${esc(deptName())}</p>
      <table class="tb"><thead><tr><th>Manager</th><th class="num">HC prog.</th><th class="num">Con check-in</th><th class="num">Faltas</th><th class="num">En piso</th><th class="num">Fuera</th><th class="num">Tarde</th><th class="num">Nuevos</th><th class="num">TE</th><th>Asistencia</th></tr></thead><tbody>${
      list.map(r => `<tr class="mrow ${r.mgr && S.mgrs.includes(r.mgr) ? 'sel' : ''}" ${r.mgr ? `data-mgr="${esc(r.mgr)}"` : ''} title="${r.mgr ? 'Clic: ver la gente de ' + esc(fmtName(r.mgr)) + ' · Ctrl+clic: agregar a la selección' : ''}">
        <td><b>${esc(fmtName(r.mgr) || '(Sin manager)')}</b></td><td class="num">${r.t}</td><td class="num t-green">${r.ck}</td>
        <td class="num ${r.none ? 't-red' : ''}">${r.none}</td><td class="num">${r.inn}</td><td class="num ${r.out ? 't-amber' : ''}">${r.out}</td>
        <td class="num ${r.late ? 't-red' : ''}">${r.late}</td><td class="num ${r.nw ? 't-cyan' : ''}">${r.nw}</td><td class="num ${r.te ? 't-violet' : ''}">${r.te}</td><td>${cell(r.pct)}</td></tr>`).join('')
      }</tbody><tfoot><tr><td>Total (${list.length})</td><td class="num">${T.t}</td><td class="num">${T.ck}</td><td class="num">${T.none}</td><td class="num">${T.inn}</td><td class="num">${T.out}</td><td class="num">${T.late}</td><td class="num">${T.nw}</td><td class="num">${T.te}</td><td>${cell(tp)}</td></tr></tfoot></table>`;
  }

  function lateHTML(x) {
    if (x.noIn) return `<span class="pill amber" title="La primera checada del turno fue un Out: falta el In de entrada">Falta In</span>`;
    if (x.late == null) return '';
    if (x.isLate) return `<span class="pill red">Tarde +${x.late}m</span>`;
    if (x.late <= 0) return `<span class="pill green">A tiempo</span>`;
    return `<span class="pill gray">+${x.late}m</span>`;
  }

  const teTag = x => !x.te ? '' : `<span class="tag te" title="${x.teConf ? 'Tiempo extra confirmado' : D.teSet.size ? 'Checó en su día de descanso, pero no está en la lista de TE confirmado' : 'Checó en su día de descanso (tiempo extra)'}">TE${x.teConf ? ' ✓' : D.teSet.size ? ' ?' : ''}</span>`;
  const stPill = x => x.teNoShow ? `<span class="pill red" title="Confirmó tiempo extra y no ha checado">No show TE</span>` : `<span class="pill ${ST[x.st].cls}">${ST[x.st].label}</span>`;

  // Badge copiable (si el AA no tiene badge se muestra el Employee ID, también copiable)
  const badgeHTML = e => e.badge
    ? `<span class="copy bdg" data-copy="${esc(e.badge)}" data-kind="badge" title="Badge · clic para copiar (Employee ID ${esc(e.id)})">🪪 ${esc(e.badge)}</span>`
    : `<span class="copy bdg" data-copy="${esc(e.id)}" data-kind="id" title="Sin badge en roster · clic para copiar el Employee ID">ID ${esc(e.id)}</span>`;

  const usedBadge = e => {
    if (!S.selMode) return '';
    const u = usedInfo(e.id); if (!u) return '';
    return `<span class="usedb${u.a ? ' area' : ''}" data-unuse="${esc(e.id)}" title="${u.a ? 'Asignado a ' + esc(u.a) : 'Ya usado'}${u.t ? ' · ' + hm(new Date(u.t)) : ''} · clic para quitar la marca">✓${u.a ? ' ' + esc(u.a) : ''}</span>`;
  };

  /* ---------- Agrupar ---------- */
  const gid = k => S.group + ':' + k;
  const isCollapsed = k => S.collapsed.has(gid(k));
  function groupKey(x) {
    switch (S.group) {
      case 'prog': return x.te ? (x.teNoShow ? '3' : '2') : (x.firstIn ? '0' : '1');
      case 'mgr': return x.e.mgr || '';
      case 'status': return x.st;
      case 'shift': return x.e.shift || '';
      case 'dept': return deptLabel(x.e) || 'Otro';
      case 'area': { const u = usedInfo(x.e.id); return u ? (u.a || '(Sin área)') : ''; }
    }
    return '';
  }
  function groupLabel(k) {
    if (S.group === 'prog') return { 0: 'Programados · presentes', 1: 'Programados · faltas', 2: 'Tiempo extra · presentes', 3: 'Tiempo extra · no show' }[k] || k;
    if (S.group === 'status') return ST[k] ? ST[k].label : k;
    if (S.group === 'mgr') return k ? fmtName(k) : '(Sin manager)';
    if (S.group === 'area') return k || 'Disponibles (sin asignar)';
    return k || '(Sin dato)';
  }
  function groupSections(list) {
    const m = new Map();
    for (const x of list) { const k = groupKey(x); if (!m.has(k)) m.set(k, []); m.get(k).push(x); }
    const keys = [...m.keys()];
    if (S.group === 'status') keys.sort((a, b) => ST_ORDER[a] - ST_ORDER[b]);
    else if (S.group === 'mgr') {                     // managers: primero los de menor asistencia
      const pc = k => { const it = m.get(k).filter(x => !x.te); return it.length ? it.filter(x => x.firstIn).length / it.length : 2; };
      keys.sort((a, b) => pc(a) - pc(b) || a.localeCompare(b));
    }
    else keys.sort((a, b) => ((a === '' ? 1 : 0) - (b === '' ? 1 : 0)) || a.localeCompare(b));
    return keys.map(k => ({ k, label: groupLabel(k), items: m.get(k) }));
  }
  function groupHdrInner(sec) {
    const prog = sec.items.filter(x => !x.te), n = prog.length, ck = prog.filter(x => x.firstIn).length, pct = n ? Math.round(ck * 100 / n) : 0;
    const fal = prog.filter(x => x.st === 'none').length, te = sec.items.filter(x => x.te && x.firstIn).length;
    const used = sec.items.filter(x => isUsed(x.e.id)).length;
    const meta = n ? `${n} prog · ${ck} presentes${fal ? ` · <span class="t-red">${fal} faltas</span>` : ''} · ${pct}%` : `${sec.items.length} AA`;
    return `<span class="gtog" data-gtog="${esc(sec.k)}" title="Colapsar / expandir">${isCollapsed(sec.k) ? '▸' : '▾'} <b>${esc(sec.label)}</b></span>
      <span class="gmeta">${meta}${te ? ` · TE ${te}` : ''}${used ? ` · ✓ ${used}` : ''}</span>
      <span class="gbar"><i style="width:${pct}%"></i></span>
      <span class="sp"></span>
      ${S.selMode ? `<button class="ib sm" data-gsel="${esc(sec.k)}" title="Seleccionar los disponibles de este grupo">☑ Grupo</button>` : ''}
      <button class="ib sm" data-gcopy="${esc(sec.k)}" title="Copiar ${S.copyKind === 'badge' ? 'badges' : 'logins'} de este grupo (cambia el tipo en ⧉ Copiar ▾)">⧉ ${S.copyKind === 'badge' ? 'Badges' : 'Logins'}</button>`;
  }
  function listHTML(list) {
    if (S.group === 'none') { D.groupKeys = []; return S.view === 'table' ? tableHTML(list) : `<div class="grid">${list.map(cardHTML).join('')}</div>`; }
    const secs = groupSections(list);
    D.groupKeys = secs.map(x => x.k);
    if (S.view === 'table') {
      const cols = S.selMode ? 11 : 10;
      return `<table class="tb">${tableHead()}<tbody>${secs.map(sec =>
        `<tr class="grow"><td colspan="${cols}"><div class="ghdr in">${groupHdrInner(sec)}</div></td></tr>` + (isCollapsed(sec.k) ? '' : sec.items.map(tableRow).join(''))).join('')}</tbody></table>`;
    }
    return secs.map(sec => `<div class="gsec"><div class="ghdr">${groupHdrInner(sec)}</div>${isCollapsed(sec.k) ? '' : `<div class="grid">${sec.items.map(cardHTML).join('')}</div>`}</div>`).join('');
  }

  /* ---------- Barra de filtros activos ---------- */
  const ST_LABEL = { avail: 'Disponibles', teall: 'TE', te: 'TE presentes', tens: 'No show TE', tenc: 'TE sin confirmar', checked: 'Con check-in', none: 'Faltas', in: 'En piso', out: 'Fuera / break', left: 'Salieron', late: 'Tarde', noin: 'Falta In', new: 'Nuevos', nh: 'NH (New Hire)', other: 'Otros turnos', used: '✓ Ya usados' };
  const sameLetters = () => S.letters.slice().sort().join() === DEFAULT_LETTERS.slice().sort().join();
  function activeFilters() {
    const P = [];
    if (!sameLetters()) P.push(['letters', `Turnos: ${S.letters.length ? S.letters.map(l => S.type + l).join(' ') : 'ninguno'}`]);
    if (S.dept !== 'ops') P.push(['dept', `Depto: ${deptName()}`]);
    if (S.mgrs.length) P.push(['mgrs', S.mgrs.length === 1 ? `Manager: ${fmtName(S.mgrs[0])}` : `${S.mgrs.length} managers`]);
    if (S.status !== 'all') P.push(['status', `Estado: ${ST_LABEL[S.status] || S.status}`]);
    if (S.q) P.push(['q', S.qFile ? `Archivo: ${S.qFile.name}` : `Búsqueda: “${shortTxt(S.q, 40)}”`]);
    if (S.selMode && S.hideUsed) P.push(['hideUsed', 'Ocultando ✓ usados']);
    if (S.others) P.push(['others', '+ Otros turnos que checaron']);
    return P;
  }
  function renderFbar(shown, total) {
    const P = activeFilters();
    const pills = P.map(([k, l]) => `<span class="fpill"><span>${esc(l)}</span><button data-fclr="${k}" title="Quitar este filtro">✕</button></span>`).join('');
    const grp = S.group !== 'none'
      ? `<span class="fpill g"><span>Agrupado: ${esc(GROUP_BY[S.group])}</span><button data-fclr="group" title="Quitar agrupación">✕</button></span><button class="ib sm" data-act="gexp" title="Expandir todos los grupos">⊞</button><button class="ib sm" data-act="gcol" title="Colapsar todos los grupos">⊟</button>`
      : '';
    const rest = S.letters.map(l => [S.type + l, schedInfo(S.type + l)]).filter(([, si]) => !si.sched);
    const restH = rest.length ? `<span class="frest" title="Estas letras no cuentan en el HC programado ni como faltas; solo aparecen quienes checaron (TE). Ajusta en 📅 Calendario.">🛌 Descansan hoy: ${rest.map(([c, si]) => c + (si.src === 'auto' ? '*' : '')).join(' ')}${rest.some(([, si]) => si.src === 'auto') ? ' <small>(* auto)</small>' : ''}</span>` : '';
    $('#fbar').innerHTML = `<span class="flab">${P.length ? 'Filtros:' : 'Sin filtros extra'}</span>${pills}${grp}${restH}<span class="sp"></span><span class="fcnt">Mostrando <b>${shown}</b> de ${total}</span>${P.length ? '<button class="ib sm" data-act="freset" title="Quitar todos los filtros">↺ Restablecer</button>' : ''}`;
  }
  function clearFilter(k) {
    if (k === 'letters') S.letters = DEFAULT_LETTERS.slice();
    else if (k === 'dept') S.dept = 'ops';
    else if (k === 'mgrs') S.mgrs = [];
    else if (k === 'status') { if (S.status === 'new' && S.prevSort) { S.sort = S.prevSort; S.prevSort = null; } S.status = 'all'; }
    else if (k === 'q') clearSearch(true);
    else if (k === 'hideUsed') S.hideUsed = false;
    else if (k === 'others') S.others = false;
    else if (k === 'group') S.group = 'none';
  }

  function cardHTML(x) {
    const e = x.e;
    const outLine = (x.last && x.last.type === 'Out') ? `<div class="tm2">Out ${hm(x.last.t)}</div>` : '';
    const u = isUsed(e.id), sl = S.sel.has(e.id);
    return `<div class="card st-${x.st}${S.selMode ? ' pick' : ''}${sl ? ' sel' : ''}${u ? ' used' : ''}" ${S.selMode ? `data-pick="${esc(e.id)}"` : ''}>
      ${S.selMode || u ? `<div class="cbx">✓</div>` : ''}
      <div class="ph"><span class="ini">${esc(initials(e.name))}</span><img loading="lazy" src="${PHOTO(e.id)}" alt=""></div>
      <div class="inf">
        <a class="nm" href="${tdLink(e.id)}" target="_blank" title="Abrir Time Details">${esc(fmtName(e.name))}</a>
        <div class="sub"><span class="copy" data-copy="${esc(e.login)}" data-id="${esc(e.id)}" title="${S.selMode ? 'Clic: copiar login y marcar ✓' : 'Clic: copiar login'}">${esc(e.login || '—')}</span>${usedBadge(e)} · ${badgeHTML(e)}</div>
        <div class="sub" title="Manager">👤 ${esc(fmtName(e.mgr) || '—')}</div>
        <div class="tags"><span class="tag code">${esc(e.shift || '—')}</span>${teTag(x)}${deptTag(e)}${newTag(x)}${e.type ? `<span class="tag">${esc(e.type)}</span>` : ''}${x.other ? '<span class="tag violet">Otro turno</span>' : ''}</div>
      </div>
      <div class="ck">
        ${stPill(x)}
        <div class="tm">${x.noIn ? `<small>OUT</small>${hm(x.firstIn)}` : x.firstIn ? `<small>IN</small>${hm(x.firstIn)}` : '—'}</div>
        ${outLine}${lateHTML(x)}
      </div>
    </div>`;
  }

  const tableHead = () => `<thead><tr>${S.selMode ? '<th></th>' : ''}<th></th><th>Nombre</th><th>Login</th><th>Badge</th><th>Manager</th><th>Turno</th><th>Check-in</th><th>Última</th><th>Estado</th><th>vs inicio</th></tr></thead>`;

  function tableRow(x) {
    const e = x.e, u = isUsed(e.id), sl = S.sel.has(e.id);
    return `<tr class="${S.selMode ? 'pick' : ''}${sl ? ' sel' : ''}${u ? ' used' : ''}" ${S.selMode ? `data-pick="${esc(e.id)}"` : ''}>
      ${S.selMode ? '<td><div class="cbx">✓</div></td>' : ''}
      <td><div class="ph sm"><span class="ini">${esc(initials(e.name))}</span><img loading="lazy" src="${PHOTO(e.id)}" alt=""></div></td>
      <td><a class="nm" target="_blank" href="${tdLink(e.id)}">${esc(fmtName(e.name))}</a></td>
      <td><span class="copy" data-copy="${esc(e.login)}" data-id="${esc(e.id)}" title="${S.selMode ? 'Clic: copiar login y marcar ✓' : 'Clic: copiar login'}">${esc(e.login || '—')}</span>${usedBadge(e)}</td>
      <td>${badgeHTML(e)}</td>
      <td>${esc(fmtName(e.mgr))}</td>
      <td><span class="tag code">${esc(e.shift)}</span> ${teTag(x)} ${deptTag(e)} ${newTag(x)}${x.other ? ' <span class="tag violet">Otro</span>' : ''}</td>
      <td class="mono">${x.noIn ? 'Falta In' : x.firstIn ? hm(x.firstIn) : '—'}</td>
      <td class="mono">${x.last ? `${x.last.type} ${hm(x.last.t)}` : '—'}</td>
      <td>${stPill(x)}</td>
      <td>${lateHTML(x)}</td></tr>`;
  }

  function tableHTML(list) {
    return `<table class="tb">${tableHead()}<tbody>${list.map(tableRow).join('')}</tbody></table>`;
  }

  function render() {
    if (!root) return;
    if (S.view === 'mgr') { S.view = 'grid'; S.group = 'mgr'; }
    normDept();
    refreshUsed();
    if (S.q && S.view === 'mgr') S.view = S.prevView || 'grid';
    syncCtl();
    $('#qI').classList.toggle('act', !!S.q);
    $('#selB').classList.toggle('on', S.selMode);
    renderDept();
    const all = compute();

    // Managers
    const mc = new Map();
    for (const x of all) {
      if (!x.e.mgr) continue;
      const c = mc.get(x.e.mgr) || { t: 0, ck: 0 };
      c.t++; if (x.firstIn) c.ck++;
      mc.set(x.e.mgr, c);
    }
    D.mgrCounts = mc;
    S.mgrs = S.mgrs.filter(m => mc.has(m));       // quita managers que ya no aplican al turno/depto
    renderMgrList();

    const base = byMgr(all);
    renderChips();
    const k = renderKpis(base);
    const list = S.q ? searchList() : applyFilters(base);

    const body = $('#body'), st = body.scrollTop;
    if (S.q && D.roster.length) {
      const L = D.lastSearch || {};
      const missH = L.miss && L.miss.length
        ? ` · <span class="smiss" title="${esc(L.miss.join(', '))}">⚠ ${L.miss.length} no encontrado${L.miss.length === 1 ? '' : 's'}: ${esc(L.miss.slice(0, 6).join(', '))}${L.miss.length > 6 ? '…' : ''}</span> <button class="ib sm" data-act="copyMiss" title="Copiar los no encontrados">⧉</button>`
        : '';
      const bar = L.mode === 'list'
        ? `<div class="sbar">🔍 ${L.file ? `📂 <b>${esc(L.file)}</b> · ` : 'Lista · '}<b>${list.length}</b> AA encontrado${list.length === 1 ? '' : 's'}${missH} <small>· en el orden de tu lista · busca en todo el roster</small><button class="ib sm" data-act="clearq">✕ Limpiar</button></div>`
        : `<div class="sbar">🔍 <b>${list.length}</b> resultado${list.length === 1 ? '' : 's'} para “${esc(shortTxt(S.q, 60))}” <small>· busca en todo el roster por nombre, login, ID o badge (ignora turno, depto, estado y manager)</small><button class="ib sm" data-act="clearq">✕ Limpiar</button></div>`;
      body.innerHTML = bar + (list.length
        ? listHTML(list)
        : `<div class="empty">Nadie coincide con “${esc(shortTxt(S.q, 60))}”. Prueba con el login completo, el Employee ID o el inicio del nombre/apellido.</div>`);
    }
    else if (!D.roster.length) body.innerHTML = `<div class="empty">Roster no cargado. Usa “↻ Recargar roster”.</div>`;
    else if (!S.letters.length) body.innerHTML = `<div class="empty">Selecciona al menos un turno (chips de arriba).</div>`;
    else if (S.view === 'mgr') body.innerHTML = mgrHTML(all);
    else if (!list.length) body.innerHTML = `<div class="empty">Sin resultados con los filtros actuales.${activeFilters().length ? '<br><br><button class="ib" data-act="freset">↺ Restablecer filtros</button>' : ''}</div>`;
    else {
      let bar = '';
      body.innerHTML = bar + listHTML(list);
    }
    body.scrollTop = st;
    D.lastList = S.view === 'mgr' ? [] : list;
    renderSelBar(D.lastList);
    renderFbar(S.view === 'mgr' ? mgrStats(all).length + ' managers' : list.length, S.q ? D.roster.length : all.length);

    const s = SHIFTS[S.type];
    $('#subT').textContent = `${s.label} · inicio ${ymd(S.date)}${S.manual ? ' (manual)' : ''} · ${S.q ? 'Búsqueda' : deptName()}${S.mgrs.length && !S.q ? ` · ${S.mgrs.length} manager${S.mgrs.length === 1 ? '' : 's'}` : ''} · mostrando ${list.length} de ${base.length} · checadas ${D.att ? hm(new Date(D.att.ts)) : '—'}`;
    {
      const nAll = Object.keys(D.used || {}).length, nVis = S.view === 'mgr' ? 0 : (D.lastList || []).filter(x => isUsed(x.e.id)).length;
      $('#usedFtr').innerHTML = S.selMode && nAll ? `${nVis && nVis < nAll ? `<button class="ib sm uclr" data-act="usedVisClear" title="Quita la ✓ solo a los AA que se ven ahora en la lista (filtro, grupo o búsqueda actual)">✓ Quitar visibles (${nVis})</button> ` : ''}<button class="ib sm uclr" data-act="usedReset" title="Quita todas las palomitas ✓ de este turno">✓ Quitar todas (${nAll})</button>` : '';
    }
    $('#rosterInfo').textContent = `Roster: ${D.roster.length} AA · cargado ${D.rosterTs ? fmtTs(D.rosterTs) : '—'}`;
    $('#winInfo').textContent = D.att ? `Ventana checadas: ${dt(new Date(D.att.from))} → ${dt(new Date(D.att.to))}` : '';
    $('#fabTxt').innerHTML = `Roster ${S.type === 'N' ? '☾' : '☀'} ${esc(deptShort())} <b>${k.c.checked}</b>/${k.ros} · ${k.pct}%`;
  }

  /* ============================== CICLO ============================== */
  function tick() {
    if (!D.loaded) return;
    if (!S.manual) {
      const s = detectShift();
      if (s.type !== S.type || s.date.getTime() !== S.date.getTime()) { S.type = s.type; S.date = s.date; S.mgrs = []; loadAtt(true); return; }
    }
    if (S.auto && !S.min && !document.hidden && D.att && Date.now() - D.att.ts > AUTO_REFRESH_MIN * 60000) loadAtt(true);
  }

  function init() {
    const s = detectShift(); S.type = s.type; S.date = s.date;
    buildUI();
    // Roster en caché (si existe) para que la pastilla muestre algo sin descargar
    const c = store.get('roster_' + WH, null);
    if (c && c.list) setRoster(c);
    const a = store.get('att_' + WH, null);
    if (a && a.key === `${S.type}_${iso(S.date)}`) { D.att = a; D.attMap = buildAttMap(a); }
    showState();
    render();
    if (!S.min) ensureLoaded();
    maybeHelp();
    setInterval(tick, 60000);
    showUpdatedNotice();
    setTimeout(() => checkUpdate(false), 4000);                       // no compite con la carga del roster
    setInterval(() => { if (!document.hidden) checkUpdate(false); }, UPDATE_CHECK_MIN * 60000);
  }

  if (document.body) init(); else window.addEventListener('DOMContentLoaded', init);
})();
