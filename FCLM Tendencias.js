// ==UserScript==
// @name         FCLM Tendencias
// @namespace    datonat.fclm.tendencias
// @version      2.3
// @description  Tendencias mensual / semanal / diaria de productividad (TLC1 / QYY7) con lectura en lenguaje claro, turnos Día/Noche, Excel y Plan semanal (PDF/Excel) vs real con histórico entre semanas.
// @author       datonat
// @match        https://fclm-portal.amazon.com/*
// @match        https://*.proxy.amazon.com/*
// @require      https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js
// @require      https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js
// @require      https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js
// @resource     PDFWORKER https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js
// @grant        GM_getValue
// @grant        GM_setValue
// @grant        GM_deleteValue
// @grant        GM_listValues
// @grant        GM_getResourceText
// @run-at       document-idle
// @noframes
// ==/UserScript==

/* =====================================================================
 *  FCLM Tendencias v2.3
 *  - v2.3: con "Ambos" cada proceso se compara en TLC1 y QYY7 (como la v1), meta 0 = sin meta,
 *          periodos vacíos o con error se reintentan solos
 *  - v2.2: diseño de la v1, análisis desplegable debajo de las gráficas, iconos abajo a la izquierda,
 *          inicio sin configurar (descarga sola, lo más reciente primero)
 *  - v2.1: tendencia por turno (Día / Noche / fuera de turno, cuadrantes Front/Back)
 *          e histórico de cumplimiento del plan entre semanas
 *  - PPR por CSV (≈40 KB vs ≈3.5 MB del HTML)
 *  - Histórico diario/semanal hacia atrás (FCLM permite hasta 366 días)
 *  - Alias para nombres viejos del PPR (antes de sep-2026)
 *  - Capa de interpretación en español claro + glosario
 *  - Panel separado "Plan semanal" (PDF / Excel / CSV) vs real por turno
 * ===================================================================== */
(function () {
  'use strict';
  if (!/fclm-portal/i.test(location.hostname)) return;
  if (window.top !== window.self) return;
  if (window.__FCT2_LOADED__) return;
  window.__FCT2_LOADED__ = true;

  const VER = '2.3';
  const TAB = Math.random().toString(36).slice(2);
  const W = (typeof unsafeWindow !== 'undefined') ? unsafeWindow : window;
  const getChart = () => (typeof Chart !== 'undefined' ? Chart : W.Chart) || null;
  const getXLSX = () => (typeof XLSX !== 'undefined' ? XLSX : W.XLSX) || null;
  const getPDF = () => (typeof pdfjsLib !== 'undefined' ? pdfjsLib : (W.pdfjsLib || globalThis.pdfjsLib)) || null;
  const PDF_WORKER_URL = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';

  /* ----------------------------- almacenamiento ----------------------------- */
  const GS = {
    get(k, d) { try { const v = GM_getValue(k); return v === undefined ? d : v; } catch (e) { return d; } },
    set(k, v) { try { GM_setValue(k, v); } catch (e) { console.warn('[FCT] set', k, e); } },
    del(k) { try { GM_deleteValue(k); } catch (e) { /* noop */ } },
    keys() { try { return GM_listValues() || []; } catch (e) { return []; } },
  };

  const DEF = {
    autoSync: true, syncHours: 4,
    daysBack: 90, weeksBack: 26, monthsBack: 13, frDays: 35,
    conc: 3, green: 100, yellow: 90, planGreen: 95, planYellow: 85,
    nodes: ['TLC1', 'QYY7'], frPlan: {}, shiftDays: 35, shiftFrDays: 14, shiftX: true,
  };
  let CFG = Object.assign({}, DEF, GS.get('cfg', {}));
  const saveCfg = () => GS.set('cfg', CFG);

  /* ----------------------------- configuración de nodos ----------------------------- */
  // names: el primero que exista en el PPR gana (los siguientes son nombres viejos / alias)
  const NODES = {
    TLC1: {
      procs: [
        { k: 'rcDA', n: 'Productividad DA (Outbound)', rc: 'da', g: 'PR', d: 'Indicador oficial de productividad Outbound del sitio (DA = trabajo de transferencia entre edificios). Junta todo el trabajo directo e indirecto contra su meta.' },
        { k: 'rcTH', n: 'Throughput (sitio)', rc: 'throughput', g: 'PR', d: 'Productividad total del sitio considerando todo lo que se procesó contra las horas totales.' },
        { k: 'sort', n: 'RC Sort (Manual Sort)', names: ['Manual Sort -Total', 'RC Sort - Total'], g: 'OB', d: 'Clasificación manual de unidades hacia su destino. Antes de sep-2026 FCLM lo llamaba "RC Sort - Total".' },
        { k: 'sortSup', n: 'RC Sort Support', names: ['RC Sort Support'], g: 'OB', d: 'Horas de apoyo al sort (abastecer, mover, limpiar). No tiene meta propia.' },
        { k: 'pal', n: 'TO Palletize', names: ['TO Palletize'], g: 'OB', d: 'Armado de tarimas para transferir a otro edificio.' },
        { k: 'rwc', n: 'TO RWC', names: ['TO RWC'], g: 'OB', d: 'Proceso RWC de Transfer Out (contenedores/totes).' },
        { k: 'toTot', n: 'Transfer Out - Total', names: ['Transfer Out - Total', 'Transfer Out'], g: 'OB', d: 'Total del proceso de salida por transferencia. Antes de sep-2026 se llamaba "Transfer Out".' },
        { k: 'toSup', n: 'Transfer Out Support', names: ['Transfer Out Support'], g: 'OB', d: 'Horas de apoyo de Transfer Out.' },
        { k: 'toDock', n: 'Transfer Out Dock', names: ['Transfer Out Dock'], g: 'OB', d: 'Horas de andén (carga de tráileres).' },
        { k: 'toLead', n: 'TO Lead/PA', names: ['TO Lead/PA'], g: 'OB', d: 'Horas de Leads / PA de Transfer Out.' },
        { k: 'toPS', n: 'TO Problem Solve', names: ['TO Problem Solve'], g: 'OB', d: 'Horas de resolución de problemas en Transfer Out.' },
        { k: 'da', n: 'DA Bldg to Bldg (total)', names: ['DA Bldg to Bldg Transfer TOTAL'], g: 'OB', d: 'Todo el trabajo de transferencia entre edificios (directo + indirecto).' },
        { k: 'rcv', n: 'Receive - Total', names: ['Receive - Total'], g: 'IB', d: 'Total de recibo (directo + soporte).' },
        { k: 'eachRcv', n: 'Each Receive - Total', names: ['Each Receive - Total'], g: 'IB', d: 'Recibo pieza por pieza.' },
        { k: 'palRcv', n: 'Pallet Receive', names: ['Pallet Receive'], g: 'IB', d: 'Recibo de tarimas completas.' },
        { k: 'rcvSup', n: 'Receive Support', names: ['Receive Support'], g: 'IB', d: 'Horas de apoyo al recibo.' },
        { k: 'ibPS', n: 'IB Problem Solve', names: ['IB Problem Solve'], g: 'IB', d: 'Resolución de problemas de Inbound.' },
        { k: 'ibLead', n: 'IB Lead/PA', names: ['IB Lead/PA'], g: 'IB', d: 'Horas de Leads / PA de Inbound.' },
      ],
      fr: [
        { k: 'sort', pid: '01785143512767', plan: 220, kind: 'UPH', uIdx: 5 },
        { k: 'pal', pid: '01785143645486', plan: 55, kind: 'JPH' },
        { k: 'rwc', pid: '01785143680335', plan: 60, kind: 'JPH' },
      ],
      def: ['rcDA', 'sort', 'pal', 'toTot'],
    },
    QYY7: {
      procs: [
        { k: 'rcDA', n: 'Productividad DA (Outbound)', rc: 'da', g: 'PR', d: 'Indicador oficial de productividad Outbound del sitio.' },
        { k: 'rcTH', n: 'Throughput (sitio)', rc: 'throughput', g: 'PR', d: 'Productividad total del sitio.' },
        { k: 'toPick', n: 'Transfer Out Pick - Total', names: ['Transfer Out Pick - Total'], g: 'OB', d: 'Surtido (pick) de cajas para transferir.' },
        { k: 'pal', n: 'TO Palletize', names: ['TO Palletize'], g: 'OB', d: 'Armado de tarimas para transferir.' },
        { k: 'toTot', n: 'Transfer Out - Total', names: ['Transfer Out - Total', 'Transfer Out'], g: 'OB', d: 'Total de Transfer Out.' },
        { k: 'toSup', n: 'Transfer Out Support', names: ['Transfer Out Support'], g: 'OB', d: 'Horas de apoyo de Transfer Out.' },
        { k: 'toDock', n: 'Transfer Out Dock', names: ['Transfer Out Dock'], g: 'OB', d: 'Horas de andén.' },
        { k: 'toLead', n: 'TO Lead/PA', names: ['TO Lead/PA'], g: 'OB', d: 'Leads / PA de Transfer Out.' },
        { k: 'toPS', n: 'TO Problem Solve', names: ['TO Problem Solve'], g: 'OB', d: 'Problem Solve de Transfer Out.' },
        { k: 'da', n: 'DA Bldg to Bldg (total)', names: ['DA Bldg to Bldg Transfer TOTAL'], g: 'OB', d: 'Todo el trabajo de transferencia entre edificios.' },
        { k: 'cti', n: 'Case Transfer In', names: ['Case Transfer In'], g: 'IB', d: 'Recepción de cajas que llegan de otro edificio.' },
        { k: 'tiTot', n: 'Transfer In - Total', names: ['Transfer In - Total'], g: 'IB', d: 'Total de Transfer In.' },
        { k: 'csr', n: 'Case Stow to Reserve', names: ['Case Stow to Reserve'], g: 'IB', d: 'Acomodo de cajas en reserva.' },
        { k: 'rsr', n: 'RSR - Total', names: ['RSR - Total'], g: 'IB', d: 'Total de RSR (reserva).' },
      ],
      fr: [
        { k: 'toPick', pid: '01003065', plan: 60, kind: 'JPH' },
        { k: 'pal', pid: '01785143645486', plan: 60, kind: 'JPH' },
      ],
      def: ['rcDA', 'toPick', 'pal'],
    },
  };
  const GROUPS = { PR: 'Productividad', OB: 'Outbound', IB: 'Inbound' };
  const procOf = (wh, k) => (NODES[wh] ? NODES[wh].procs.find(p => p.k === k) : null);
  const frOf = (wh, k) => {
    const f = NODES[wh] ? NODES[wh].fr.find(x => x.k === k) : null;
    if (!f) return null;
    const ov = CFG.frPlan && CFG.frPlan[wh + '|' + k];
    return ov ? Object.assign({}, f, { plan: +ov }) : f;
  };

  /* ----------------------------- utilidades ----------------------------- */
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const pad = n => String(n).padStart(2, '0');
  const iso = d => d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate());
  const parseISO = s => { const [y, m, d] = String(s).split('-').map(Number); return new Date(y, m - 1, d); };
  const addDays = (d, n) => { const x = new Date(d); x.setDate(x.getDate() + n); return x; };
  const slash = s => String(s).replace(/-/g, '/');
  const today0 = () => { const d = new Date(); d.setHours(0, 0, 0, 0); return d; };
  const weekStart = d => { const x = new Date(d); x.setHours(0, 0, 0, 0); return addDays(x, -x.getDay()); };
  const MES = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep', 'Oct', 'Nov', 'Dic'];
  const DIA = ['Dom', 'Lun', 'Mar', 'Mié', 'Jue', 'Vie', 'Sáb'];
  const DIA_L = ['domingo', 'lunes', 'martes', 'miércoles', 'jueves', 'viernes', 'sábado'];
  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const num = s => {
    if (s == null) return null;
    if (typeof s === 'number') return isFinite(s) ? s : null;
    let t = String(s).trim().replace(/,/g, '').replace(/%$/, '');
    if (t === '' || t === '-' || /^n\/?a$/i.test(t)) return null;
    if (/^-?\d+(\.\d+)?\/\d+(\.\d+)?$/.test(t)) t = t.split('/')[0];
    const n = parseFloat(t);
    return (isFinite(n) && /^-?[\d.]+(e[-+]?\d+)?$/i.test(t)) ? n : null;
  };
  const nn = s => String(s || '').toLowerCase().replace(/\s+/g, ' ').replace(/\s*-\s*/g, '-').trim();
  const fInt = v => (v == null || !isFinite(v)) ? '—' : Math.round(v).toLocaleString('es-MX');
  const f1 = v => (v == null || !isFinite(v)) ? '—' : (Math.round(v * 10) / 10).toLocaleString('es-MX', { minimumFractionDigits: 1, maximumFractionDigits: 1 });
  const f2 = v => (v == null || !isFinite(v)) ? '—' : (Math.round(v * 100) / 100).toLocaleString('es-MX', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
  const fSign = (v, f = f1) => (v == null || !isFinite(v)) ? '—' : (v > 0 ? '+' : v < 0 ? '−' : '') + f(Math.abs(v));
  const sum = a => a.reduce((s, x) => s + (x || 0), 0);
  const avg = a => { const b = a.filter(x => x != null && isFinite(x)); return b.length ? sum(b) / b.length : null; };

  function periodEnd(span, start) {
    const d = parseISO(start);
    return span === 'D' ? addDays(d, 1) : span === 'W' ? addDays(d, 7) : new Date(d.getFullYear(), d.getMonth() + 1, 1);
  }
  /* ----------------------------- turnos ----------------------------- */
  // Día 07:00–19:00 · Noche 19:00–05:30 (cuenta en la fecha en que inicia) · Fuera de turno 05:30–07:00
  const SHIFT = { D: { s: [7, 0], e: [19, 0], n: 'Día' }, N: { s: [19, 0], e: [29, 30], n: 'Noche' }, X: { s: [5, 30], e: [7, 0], n: 'Fuera de turno' } };
  function shiftWin(date, sh) {
    const d = parseISO(date); const w = SHIFT[sh];
    const st = new Date(d); st.setHours(w.s[0], w.s[1], 0, 0);
    const en = new Date(d); en.setHours(0, 0, 0, 0); en.setTime(en.getTime() + (w.e[0] * 60 + w.e[1]) * 60e3);
    return { st, en };
  }
  // Front = turnos que inician de domingo a miércoles; Back = jueves a sábado
  const quadOf = (date, sh) => sh === 'X' ? 'Fuera de turno' : (parseISO(date).getDay() <= 3 ? 'Front ' : 'Back ') + (sh === 'D' ? 'Day' : 'Night');
  // un periodo es "final" cuando ya cerró (meses/semanas/días: 1 día después; turnos: 2 h después de terminar)
  const isFinal = (span, start) => span[0] === 'T' ? shiftWin(start, span[1]).en.getTime() + 2 * 3600e3 < Date.now() : periodEnd(span, start) <= addDays(today0(), -1);
  function amzWeek(d) {
    const ws = weekStart(d); const y = addDays(ws, 6).getFullYear();
    const w1 = weekStart(new Date(y, 0, 1));
    return { wk: Math.round((ws - w1) / 864e5 / 7) + 1, year: y };
  }
  function pLabel(span, start, short) {
    if (span[0] === 'T') return pLabel('D', start, short) + (short ? '' : ' · ' + SHIFT[span[1]].n);
    const d = parseISO(start);
    if (span === 'M') return MES[d.getMonth()] + ' ' + (short ? String(d.getFullYear()).slice(2) : d.getFullYear());
    if (span === 'W') { const w = amzWeek(d); return 'WK' + w.wk + (short ? '' : ' (' + pad(d.getDate()) + '-' + MES[d.getMonth()] + ')'); }
    return DIA[d.getDay()] + ' ' + pad(d.getDate()) + '-' + MES[d.getMonth()];
  }
  const SPAN_N = { M: 'mes', W: 'semana', D: 'día', TD: 'turno', TN: 'turno', TX: 'turno' };
  const SPAN_P = { M: 'meses', W: 'semanas', D: 'días', TD: 'turnos', TN: 'turnos', TX: 'turnos' };

  /* ----------------------------- red ----------------------------- */
  async function fetchText(url, tries = 3) {
    let err;
    for (let i = 0; i < tries; i++) {
      try {
        const ctl = new AbortController();
        const t = setTimeout(() => ctl.abort(), 120000);
        const r = await fetch(url, { credentials: 'include', signal: ctl.signal });
        clearTimeout(t);
        if (r.status === 200) {
          const tx = await r.text();
          if (/<title>[^<]*(sign in|midway|login)/i.test(tx.slice(0, 4000))) throw new Error('La sesión de FCLM expiró (Midway). Recarga la página.');
          return tx;
        }
        err = new Error('HTTP ' + r.status);
      } catch (e) { err = e; }
      await sleep(900 * (i + 1));
    }
    throw err;
  }
  const BASE = () => location.origin;
  function pprUrl(wh, span, start) {
    const b = BASE() + '/reports/processPathRollup?reportFormat=CSV&warehouseId=' + wh + '&_adjustPlanHours=on&_hideEmptyLineItems=on&employmentType=AllEmployees';
    const s = slash(start);
    if (span === 'D') return b + '&spanType=Day&startDateDay=' + s;
    if (span === 'W') return b + '&spanType=Week&startDateWeek=' + s;
    return b + '&spanType=Month&startDateMonth=' + s;
  }
  function pprIntradayUrl(wh, st, en) {
    return BASE() + '/reports/processPathRollup?reportFormat=CSV&warehouseId=' + wh + '&_adjustPlanHours=on&_hideEmptyLineItems=on&employmentType=AllEmployees&spanType=Intraday&maxIntradayDays=1'
      + '&startDateIntraday=' + slash(iso(st)) + '&startHourIntraday=' + st.getHours() + '&startMinuteIntraday=' + st.getMinutes()
      + '&endDateIntraday=' + slash(iso(en)) + '&endHourIntraday=' + en.getHours() + '&endMinuteIntraday=' + en.getMinutes();
  }
  function frUrl(wh, pid, span, start) {
    const b = BASE() + '/reports/functionRollup?reportFormat=HTML&warehouseId=' + wh + '&processId=' + pid;
    const s = slash(start);
    if (span === 'D') return b + '&spanType=Day&startDateDay=' + s;
    if (span === 'W') return b + '&spanType=Week&startDateWeek=' + s;
    return b + '&spanType=Month&startDateMonth=' + s;
  }
  const tstamp = dt => iso(dt) + 'T' + pad(dt.getHours()) + ':' + pad(dt.getMinutes()) + ':00.000';
  const frIntradayUrl = (wh, pid, st, en) => BASE() + '/reports/functionRollup?reportFormat=HTML&warehouseId=' + wh + '&processId=' + pid + '&spanType=Intraday&startDate=' + tstamp(st) + '&endDate=' + tstamp(en);

  /* ----------------------------- parsers ----------------------------- */
  function parseCSV(t) {
    const rows = []; let row = [], f = '', q = false;
    for (let i = 0; i < t.length; i++) {
      const c = t[i];
      if (q) { if (c === '"') { if (t[i + 1] === '"') { f += '"'; i++; } else q = false; } else f += c; }
      else if (c === '"') q = true;
      else if (c === ',') { row.push(f); f = ''; }
      else if (c === '\n') { row.push(f); rows.push(row); row = []; f = ''; }
      else if (c !== '\r') f += c;
    }
    if (f || row.length) { row.push(f); rows.push(row); }
    return rows;
  }
  // PPR CSV -> { det:{nombre:obj}, rc:{...}, fc:{...}, n }
  function parsePPR(text) {
    if (!text || /^\s*</.test(text)) return null;
    const rows = parseCSV(text);
    if (!rows.length) return null;
    const H = rows[0].map(h => h.trim());
    const ix = n => H.indexOf(n);
    const I = {
      rep: ix('Report'), name: ix('LineItem Name'), unit: ix('Unit Type'), v: ix('Actual Volume'), h: ix('Actual Hours'),
      r: ix('Actual Rate'), pl: ix('Plan Productivity'), hp: ix('Hours @ Plan Rate'), dh: ix('Plan Variance (Hrs)'),
      pct: ix('% to Plan'), yr: ix('YOY Rate'), yp: ix('YOY %'),
    };
    if (I.name < 0 || I.v < 0) return null;
    const out = { det: {}, rc: {}, fc: {}, n: 0 };
    for (let i = 1; i < rows.length; i++) {
      const R = rows[i]; if (R.length < 6) continue;
      const g = k => (I[k] >= 0 ? num(R[I[k]]) : null);
      const o = { v: g('v'), h: g('h'), r: g('r'), pl: g('pl'), hp: g('hp'), dh: g('dh'), pct: g('pct'), yr: g('yr'), yp: g('yp') };
      if (o.pct != null) o.pct *= 100;
      if (o.yp != null) o.yp *= 100;
      if (!o.pl || !o.h) o.pct = null;
      if (!o.yr) o.yp = null;
      const rep = String(R[I.rep] || '').toUpperCase();
      const key = nn(R[I.name]);
      const bucket = rep.includes('RC_SUMMARY') ? out.rc : rep.includes('FC_SUMMARY') ? out.fc : out.det;
      if (!(key in bucket)) bucket[key] = o;
      out.n++;
    }
    return out;
  }
  // Function Rollup HTML -> números de la fila "Total" ([0] hrs, [1] jobs, [2] JPH, [3] units, [4] UPH, [5] case units, [6] case UPH)
  function parseFRTotal(html) {
    const doc = new DOMParser().parseFromString(html, 'text/html');
    for (const tr of doc.querySelectorAll('tr')) {
      const c = tr.querySelectorAll('td,th');
      if (c.length < 4) continue;
      if (!/^total$/i.test(c[0].textContent.trim())) continue;
      const nums = Array.from(c).slice(1).map(x => num(x.textContent.replace(/\s+/g, ''))).filter(x => x != null);
      if (nums.length >= 3) return nums.slice(0, 7);
    }
    return null;
  }
  const r4 = v => (v == null ? null : Math.round(v * 1e4) / 1e4);
  const compact = o => ({ v: r4(o.v), h: r4(o.h), r: r4(o.r), pl: r4(o.pl), hp: r4(o.hp), dh: r4(o.dh), pct: r4(o.pct), yr: r4(o.yr) });
  function pickProc(ppr, pr) {
    if (pr.rc) { const o = ppr.rc[pr.rc]; return o ? { o, al: 0 } : null; }
    for (let i = 0; i < pr.names.length; i++) {
      const o = ppr.det[nn(pr.names[i])];
      if (o && (o.v || o.h)) return { o, al: i };
    }
    return null;
  }

  /* ----------------------------- histórico (snapshots) ----------------------------- */
  const skey = (wh, span, start) => 'S|' + wh + '|' + span + '|' + start;
  let SNAP_CACHE = null;
  function allSnaps() {
    if (SNAP_CACHE) return SNAP_CACHE;
    const m = {};
    for (const k of GS.keys()) if (k.startsWith('S|')) { const s = GS.get(k); if (s) m[k] = s; }
    SNAP_CACHE = m; return m;
  }
  const invalidate = () => { SNAP_CACHE = null; };
  function buildSnap(wh, span, start, ppr, fr) {
    const p = {};
    for (const pr of NODES[wh].procs) {
      const hit = pickProc(ppr, pr);
      if (hit) { p[pr.k] = compact(hit.o); if (hit.al) p[pr.k].al = pr.names[hit.al]; }
    }
    return { wh, span, start, final: isFinal(span, start) && ppr.n > 0, ts: Date.now(), p, fr: fr || {}, n: ppr.n, empty: ppr.n === 0 };
  }
  function wantedPeriods() {
    const t = today0(); const out = [];
    for (let i = 0; i < CFG.monthsBack; i++) out.push(['M', iso(new Date(t.getFullYear(), t.getMonth() - i, 1)), i]);
    const ws = weekStart(t); const minW = addDays(t, -371);
    for (let i = 0; i < CFG.weeksBack; i++) { const d = addDays(ws, -7 * i); if (d < minW) break; out.push(['W', iso(d), i]); }
    const minD = addDays(t, -365);
    for (let i = 0; i < Math.min(CFG.daysBack, 366); i++) { const d = addDays(t, -i); if (d < minD) break; out.push(['D', iso(d), i]); }
    const now = new Date();
    for (let i = 0; i < Math.min(CFG.shiftDays || 0, 366); i++) {
      const d = addDays(t, -i); if (d < minD) break;
      for (const sh of (CFG.shiftX ? ['D', 'N', 'X'] : ['D', 'N'])) if (shiftWin(iso(d), sh).st < now) out.push(['T' + sh, iso(d), i]);
    }
    return out;
  }
  // un periodo vacío (sin renglones) dentro de los 366 días se vuelve a pedir cada 6 h por si FCLM falló
  function planJobs(force, retryEmpty) {
    const jobs = [];
    for (const wh of CFG.nodes) {
      if (!NODES[wh]) continue;
      for (const [span, start, r] of wantedPeriods()) {
        const s = GS.get(skey(wh, span, start));
        if (s && !force) {
          if (s.empty) {
            if (s.old) continue;
            if (!retryEmpty && Date.now() - s.ts < 6 * 3600e3) continue;
          } else {
            if (s.final) continue;
            if (Date.now() - s.ts < 30 * 60e3) continue;
          }
        }
        jobs.push({ wh, span, start, r });
      }
    }
    // primero lo más reciente de cada vista, para que las gráficas aparezcan rápido
    return jobs.sort((a, b) => a.r - b.r);
  }
  // Snapshot de un turno (PPR Intraday en CSV + Function Rollup Intraday opcional)
  // frKeys: true = todos los FR del nodo · false = ninguno · ['toPick', ...] = solo esos
  async function runShiftJob(wh, date, sh, frKeys) {
    const span = 'T' + sh, key = skey(wh, span, date);
    const { st, en } = shiftWin(date, sh);
    const now = new Date();
    const e2 = new Date(Math.min(en.getTime(), now.getTime())); e2.setMinutes(Math.floor(e2.getMinutes() / 15) * 15, 0, 0);
    if (e2 <= st) return null;
    const txt = await fetchText(pprIntradayUrl(wh, st, e2));
    const ppr = parsePPR(txt);
    if (!ppr) {
      if (/366 days|limited to past/i.test(txt)) { GS.set(key, { wh, span, start: date, final: true, old: true, ts: Date.now(), p: {}, fr: {}, n: 0, empty: true }); return null; }
      throw new Error('El PPR por turno no devolvió CSV (' + wh + ' ' + date + ' ' + sh + ')');
    }
    const old = GS.get(key);
    const same = old && old.upto === e2.getTime();
    const fr = Object.assign({}, same ? old.fr : {}); const tried = new Set(same ? (old.frTried || []) : []);
    const list = frKeys === true ? NODES[wh].fr.map(f => f.k) : (frKeys || []);
    if (ppr.n > 0) for (const k of list) {
      const f = NODES[wh].fr.find(x => x.k === k); if (!f) continue;
      try { const n = parseFRTotal(await fetchText(frIntradayUrl(wh, f.pid, st, e2), 2)); if (n) fr[k] = n; else delete fr[k]; tried.add(k); } catch (e) { /* FR opcional */ }
    }
    const s = buildSnap(wh, span, date, ppr, fr); s.upto = e2.getTime(); s.frTried = [...tried];
    GS.set(key, s); return s;
  }
  async function runJob(j) {
    if (j.span[0] === 'T') {
      const age = (today0() - parseISO(j.start)) / 864e5;
      await runShiftJob(j.wh, j.start, j.span[1], j.span[1] !== 'X' && age <= CFG.shiftFrDays);
      return;
    }
    const txt = await fetchText(pprUrl(j.wh, j.span, j.start));
    const ppr = parsePPR(txt);
    if (!ppr) {
      if (/366 days|limited to past/i.test(txt)) {
        GS.set(skey(j.wh, j.span, j.start), { wh: j.wh, span: j.span, start: j.start, final: true, old: true, ts: Date.now(), p: {}, fr: {}, n: 0, empty: true });
        return;
      }
      throw new Error('El PPR no devolvió CSV (' + j.wh + ' ' + j.span + ' ' + j.start + ')');
    }
    const fr = {};
    const ageDays = (today0() - parseISO(j.start)) / 864e5;
    if (ppr.n > 0 && (j.span !== 'D' || ageDays <= CFG.frDays)) {
      for (const f of NODES[j.wh].fr) {
        try { const nums = parseFRTotal(await fetchText(frUrl(j.wh, f.pid, j.span, j.start), 2)); if (nums) fr[f.k] = nums; } catch (e) { /* FR opcional */ }
      }
    }
    GS.set(skey(j.wh, j.span, j.start), buildSnap(j.wh, j.span, j.start, ppr, fr));
  }
  const SYNC = { running: false, done: 0, total: 0, err: 0, errors: [], cancel: false, listeners: [] };
  const onSync = fn => SYNC.listeners.push(fn);
  const emitSync = end => SYNC.listeners.forEach(fn => { try { fn(end); } catch (e) { console.warn(e); } });
  async function sync(opts = {}) {
    if (SYNC.running) return;
    const lock = GS.get('lock');
    if (lock && lock.id !== TAB && Date.now() - lock.ts < 90e3) { toast('Otra pestaña de FCLM ya está sincronizando. Espera a que termine.'); return; }
    const jobs = planJobs(!!opts.force, !!opts.retryEmpty);
    Object.assign(SYNC, { running: true, done: 0, total: jobs.length, err: 0, errors: [], cancel: false });
    emitSync(false);
    if (!jobs.length) { SYNC.running = false; GS.set('lastSync', Date.now()); emitSync(true); return; }
    GS.set('lock', { id: TAB, ts: Date.now() });
    const hb = setInterval(() => GS.set('lock', { id: TAB, ts: Date.now() }), 20e3);
    let i = 0;
    const worker = async () => {
      while (i < jobs.length && !SYNC.cancel) {
        const j = jobs[i++];
        try { await runJob(j); } catch (e) { SYNC.err++; SYNC.errors.push(j.wh + ' ' + j.span + ' ' + j.start + ': ' + (e.message || e)); }
        SYNC.done++; invalidate(); emitSync(false);
      }
    };
    try { await Promise.all(Array.from({ length: Math.max(1, Math.min(6, CFG.conc | 0)) }, worker)); }
    finally {
      clearInterval(hb); GS.del('lock'); GS.set('lastSync', Date.now());
      SYNC.running = false; invalidate(); emitSync(true);
    }
  }

  /* ----------------------------- métricas ----------------------------- */
  const METRICS = {
    pct: { n: '% to Plan', u: '%', f: f1, hi: true, d: 'Qué tan rápido se trabajó contra la meta. 100% = exactamente la meta; 110% = 10% más rápido que la meta; 90% = 10% más lento.' },
    dh: { n: 'Horas ganadas / perdidas', u: 'h', f: f1, hi: true, sum: true, d: 'Horas que se ahorraron (+) o que sobraron (−) contra lo que la meta permitía para ese volumen. Es la forma más directa de ver el impacto en costo.' },
    r: { n: 'Rate real (por hora)', u: '/h', f: f1, hi: true, d: 'Unidades procesadas por cada hora trabajada (volumen ÷ horas).' },
    pl: { n: 'Meta de rate (plan)', u: '/h', f: f1, d: 'El rate que FCLM espera para ese proceso en ese periodo.' },
    v: { n: 'Volumen', u: '', f: fInt, sum: true, d: 'Unidades (o cajas / tarimas) procesadas.' },
    h: { n: 'Horas trabajadas', u: 'h', f: f1, sum: true, hi: false, d: 'Horas registradas en el proceso (directas o de soporte).' },
    yoy: { n: 'Rate vs año pasado', u: '%', f: f1, hi: true, d: 'Rate actual contra el rate del mismo periodo del año pasado. 100% = igual que el año pasado.' },
    jph: { n: 'JPH / UPH (Function Rollup)', u: '/h', f: f1, hi: true, fr: true, d: 'Trabajos (jobs) o unidades por hora del Function Rollup. Es la productividad "en piso" del proceso.' },
    jphPct: { n: 'JPH vs meta', u: '%', f: f1, hi: true, fr: true, d: 'JPH/UPH real contra la meta configurada (Ajustes). 100% = en meta.' },
    den: { n: 'Densidad (unidades por job)', u: '', f: f2, fr: true, d: 'Unidades promedio por trabajo (por caja/tarima). Si baja la densidad, normalmente baja el UPH aunque la gente trabaje igual.' },
    cases: { n: 'Cajas / jobs', u: '', f: fInt, sum: true, fr: true, d: 'Trabajos o cajas procesadas según el Function Rollup.' },
    units: { n: 'Unidades (Function Rollup)', u: '', f: fInt, sum: true, fr: true, d: 'Unidades procesadas según el Function Rollup.' },
  };
  function mval(snap, k, m) {
    if (!snap) return null;
    if (METRICS[m] && METRICS[m].fr) {
      const n = snap.fr && snap.fr[k]; const f = frOf(snap.wh, k);
      if (!n || !f) return null;
      const hrs = n[0], jobs = n[1], units = n[3];
      const rate = f.kind === 'UPH' && f.uIdx != null ? (hrs ? n[f.uIdx] / hrs : null) : n[2];
      if (m === 'jph') return rate;
      if (m === 'jphPct') return rate != null && f.plan ? rate / f.plan * 100 : null;
      if (m === 'den') return jobs ? units / jobs : null;
      if (m === 'cases') return jobs;
      if (m === 'units') return units;
      return null;
    }
    const o = snap.p && snap.p[k];
    if (!o) return null;
    if (m === 'yoy') return o.r && o.yr ? o.r / o.yr * 100 : null;
    if (m === 'r') return o.r != null ? o.r : (o.h ? o.v / o.h : null);
    if (m === 'pl' || m === 'hp') return o[m] ? o[m] : null; // meta 0 = FCLM no tenía meta
    return o[m] != null ? o[m] : null;
  }
  // Serie de un proceso: [{start,label,val,final,plan}]
  function series(wh, span, k, m, from, to) {
    const S = allSnaps(); const out = [];
    for (const key in S) {
      const s = S[key];
      if (s.wh !== wh || s.span !== span) continue;
      if (from && s.start < from) continue;
      if (to && s.start > to) continue;
      const val = mval(s, k, m);
      let plan = null;
      if (m === 'r') plan = mval(s, k, 'pl');
      if (m === 'jph') { const f = frOf(wh, k); plan = f ? f.plan : null; }
      out.push({ start: s.start, label: pLabel(span, s.start, true), val, final: s.final, plan, al: s.p && s.p[k] && s.p[k].al, empty: s.empty });
    }
    return out.sort((a, b) => a.start < b.start ? -1 : 1);
  }
  function linreg(ys) {
    const pts = ys.map((y, i) => [i, y]).filter(p => p[1] != null && isFinite(p[1]));
    if (pts.length < 3) return null;
    const n = pts.length, sx = sum(pts.map(p => p[0])), sy = sum(pts.map(p => p[1]));
    const sxx = sum(pts.map(p => p[0] * p[0])), sxy = sum(pts.map(p => p[0] * p[1]));
    const den = n * sxx - sx * sx; if (!den) return null;
    const m = (n * sxy - sx * sy) / den, b = (sy - m * sx) / n;
    return { m, b, at: i => m * i + b };
  }
  function stdev(a) { const b = a.filter(x => x != null); if (b.length < 2) return null; const m = avg(b); return Math.sqrt(sum(b.map(x => (x - m) ** 2)) / (b.length - 1)); }
  function pearson(a, b) {
    const p = a.map((x, i) => [x, b[i]]).filter(q => q[0] != null && q[1] != null);
    if (p.length < 6) return null;
    const ma = avg(p.map(q => q[0])), mb = avg(p.map(q => q[1]));
    let n = 0, da = 0, db = 0;
    for (const [x, y] of p) { n += (x - ma) * (y - mb); da += (x - ma) ** 2; db += (y - mb) ** 2; }
    return da && db ? n / Math.sqrt(da * db) : null;
  }

  /* ----------------------------- interpretación (insights) ----------------------------- */
  // Devuelve [{lvl:'good'|'bad'|'warn'|'info', t:'texto'}]
  function insightsFor(wh, span, k, m, from, to) {
    const pr = procOf(wh, k); const M = METRICS[m];
    const name = pr ? pr.n : k;
    const ser = series(wh, span, k, m, from, to);
    const vals = ser.map(s => s.val);
    const got = ser.filter(s => s.val != null);
    const out = [];
    let noPlan = null;
    if (['pct', 'r', 'dh'].includes(m) && !(pr && pr.rc)) {
      const vs = series(wh, span, k, 'v', from, to).filter(x => x.val), mp = {};
      series(wh, span, k, 'pl', from, to).forEach(x => { mp[x.start] = x.val; });
      const np = vs.filter(x => !mp[x.start]);
      if (np.length && np.length === vs.length) noPlan = { lvl: 'info', t: `${name}: FCLM no tiene meta (plan) configurada para este proceso en el rango, así que no hay % to Plan ni horas ganadas/perdidas; solo se puede ver volumen, horas y rate.` };
      else if (np.length) noPlan = { lvl: 'info', t: `Nota: en ${np.length} ${SPAN_P[span]} con volumen (${pLabel(span, np[0].start, true)}${np.length > 1 ? ' a ' + pLabel(span, np[np.length - 1].start, true) : ''}) FCLM no tenía meta para este proceso; ahí no hay % to Plan ni horas ganadas/perdidas.` };
    }
    if (!got.length) {
      if (noPlan && noPlan.t.includes('no tiene meta')) { out.push(noPlan); return out; }
      const anySnap = ser.length;
      out.push({ lvl: 'info', t: anySnap ? `${name}: FCLM no reporta datos de "${M.n}" en el rango (el proceso no tuvo actividad o no existía con ese nombre).` : `${name}: todavía no hay datos guardados para este rango. Pulsa "Sincronizar".` });
      return out;
    }
    const isPct = M.u === '%';
    const unitTxt = isPct ? ' puntos' : (M.u === 'h' ? ' h' : '');
    const last = got[got.length - 1], prev = got.length > 1 ? got[got.length - 2] : null;
    const lastLbl = pLabel(span, last.start) + (last.final ? '' : ' (en curso)');
    const sfx = M.u === '%' ? '%' : M.u === 'h' ? ' h' : '';
    let s = m === 'dh' ? `${name}: en ${lastLbl} ${last.val >= 0 ? 'ganó' : 'perdió'} ${f1(Math.abs(last.val))} h contra la meta`
      : `${name}: en ${lastLbl} tuvo ${M.n} de ${M.f(last.val)}${sfx}`;
    if (m === 'pct' || m === 'jphPct') s += last.val >= 100 ? ' — arriba de la meta' : ` — ${f1(100 - last.val)}% abajo de la meta`;
    if (prev) {
      const d = last.val - prev.val;
      const better = M.hi === false ? d < 0 : d > 0;
      s += `, ${Math.abs(d) < 1e-9 ? 'igual que' : (better ? 'mejor que' : 'peor que')} ${pLabel(span, prev.start, true)} (${fSign(d, M.f)}${unitTxt}).`;
    } else s += '.';
    out.push({ lvl: m === 'pct' ? (last.val >= CFG.green ? 'good' : last.val >= CFG.yellow ? 'warn' : 'bad') : 'info', t: s });

    if (got.length >= 3) {
      const a = avg(vals);
      if (M.sum) {
        const tot = sum(got.map(g => g.val));
        if (m === 'dh') out.push({ lvl: tot >= 0 ? 'good' : 'bad', t: `En todo el rango se ${tot >= 0 ? 'ganaron' : 'perdieron'} ${fInt(Math.abs(tot))} horas contra la meta (≈ ${fInt(Math.abs(tot) / 10)} turnos-persona de 10 h).` });
        else out.push({ lvl: 'info', t: `Total del rango: ${M.f(tot)}${M.u === 'h' ? ' h' : ''}; promedio por ${SPAN_N[span]}: ${M.f(a)}.` });
      }
      const best = got.reduce((x, y) => ((M.hi === false ? y.val < x.val : y.val > x.val) ? y : x));
      const worst = got.reduce((x, y) => ((M.hi === false ? y.val > x.val : y.val < x.val) ? y : x));
      if (!M.sum || m === 'dh') out.push({ lvl: 'info', t: `Promedio del rango: ${M.f(a)}${sfx}. Mejor ${SPAN_N[span]}: ${pLabel(span, best.start, true)} (${M.f(best.val)}${sfx}). Peor: ${pLabel(span, worst.start, true)} (${M.f(worst.val)}${sfx}).` });
      const lr = linreg(vals);
      if (lr && a) {
        const rel = Math.abs(lr.m) / Math.abs(a) * 100;
        if (rel < 0.4) out.push({ lvl: 'info', t: `Tendencia estable: no hay una subida ni bajada clara a lo largo de ${got.length} ${SPAN_P[span]}.` });
        else {
          const up = lr.m > 0; const good = M.hi === false ? !up : up;
          out.push({ lvl: M.hi == null ? 'info' : (good ? 'good' : 'bad'), t: `Tendencia ${up ? 'a la alza' : 'a la baja'}: en promedio ${up ? 'sube' : 'baja'} ${M.f(Math.abs(lr.m))}${unitTxt} por ${SPAN_N[span]}${M.hi == null ? '' : (good ? ' (va mejorando)' : ' (se está deteriorando)')}.` });
        }
      }
      if (m === 'pct' || m === 'jphPct') {
        let n = 0; const below = got[got.length - 1].val < 100;
        for (let i = got.length - 1; i >= 0 && ((got[i].val < 100) === below); i--) n++;
        if (n >= 3) out.push({ lvl: below ? 'bad' : 'good', t: `Racha: ${n} ${SPAN_P[span]} ${span === 'W' ? 'seguidas' : 'seguidos'} ${below ? 'por debajo' : 'arriba'} de la meta.` });
      }
      const sd = stdev(vals.slice(0, -1));
      const a0 = avg(vals.slice(0, -1));
      if (sd && got.length >= 5 && last.val != null) {
        const z = (last.val - a0) / sd;
        const bad = M.hi === false ? z > 1.5 : z < -1.5;
        const good = M.hi === false ? z < -1.5 : z > 1.5;
        if (bad) out.push({ lvl: 'bad', t: `⚠ Alerta: el último valor está muy por debajo de lo normal para este proceso (fuera de su variación habitual). Conviene revisar qué pasó en ${pLabel(span, last.start, true)}.` });
        else if (good) out.push({ lvl: 'good', t: `★ El último valor es excepcionalmente bueno comparado con su historial.` });
      }
      if (span === 'D' && got.length >= 10 && (m === 'pct' || m === 'r' || m === 'jph' || m === 'jphPct')) {
        const byD = [0, 1, 2, 3, 4, 5, 6].map(d => avg(got.filter(g => parseISO(g.start).getDay() === d).map(g => g.val)));
        const idx = byD.map((v, i) => [v, i]).filter(x => x[0] != null);
        if (idx.length >= 4) {
          const lo = idx.reduce((x, y) => y[0] < x[0] ? y : x), hi = idx.reduce((x, y) => y[0] > x[0] ? y : x);
          out.push({ lvl: 'info', t: `Por día de la semana: el más fuerte es el ${DIA_L[hi[1]]} (${M.f(hi[0])}) y el más débil el ${DIA_L[lo[1]]} (${M.f(lo[0])}).` });
        }
      }
      if (m === 'pct' || m === 'r') {
        const vv = series(wh, span, k, 'v', from, to).map(x => x.val);
        const c = pearson(vv, vals);
        if (c != null && Math.abs(c) >= 0.55) out.push({ lvl: 'info', t: c > 0 ? `Cuando sube el volumen, la productividad también sube (correlación ${f2(c)}): con poco volumen se pierde eficiencia; ajustar horas cuando baja el volumen ayudaría.` : `Cuando sube el volumen, la productividad baja (correlación ${f2(c)}): posible saturación o falta de gente/equipo en días pesados.` });
      }
    }
    if (noPlan) out.push(noPlan);
    const al = got.find(g => g.al);
    if (al) out.push({ lvl: 'info', t: `Nota: en periodos anteriores a sep-2026 FCLM usaba el nombre "${al.al}" para este proceso; se tomó ese dato automáticamente.` });
    if (ser.some(x => !x.final)) out.push({ lvl: 'info', t: `Los periodos marcados con * siguen en curso y pueden cambiar.` });
    return out;
  }
  // Ranking de procesos por horas ganadas/perdidas en el rango
  function rankingDH(span, from, to) {
    const rows = [];
    for (const wh of CFG.nodes) {
      if (!NODES[wh]) continue;
      for (const pr of NODES[wh].procs) {
        if (pr.rc) continue;
        const ser = series(wh, span, pr.k, 'dh', from, to).filter(s => s.val != null);
        if (!ser.length) continue;
        const pc = avg(series(wh, span, pr.k, 'pct', from, to).map(s => s.val));
        const tot = sum(ser.map(s => s.val));
        if (Math.abs(tot) < 0.5 && pc == null) continue;
        rows.push({ wh, k: pr.k, n: pr.n, tot, pct: pc });
      }
    }
    return rows.sort((a, b) => a.tot - b.tot);
  }

  /* ----------------------------- interpretación por turno ----------------------------- */
  function quadStats(wh, k, m, from, to) {
    const Q = ['Front Day', 'Front Night', 'Back Day', 'Back Night'];
    const pts = ['D', 'N'].flatMap(sh => series(wh, 'T' + sh, k, m, from, to).filter(x => x.val != null).map(x => ({ q: quadOf(x.start, sh), v: x.val })));
    return Q.map(q => { const a = pts.filter(p => p.q === q).map(p => p.v); return { q, avg: avg(a), n: a.length, tot: sum(a) }; });
  }
  function insightsShift(wh, k, m, from, to) {
    const M = METRICS[m], pr = procOf(wh, k), name = pr ? pr.n : k;
    const sfx = M.u === '%' ? '%' : M.u === 'h' ? ' h' : '';
    const pts = M.u === '%' ? ' puntos' : sfx;
    const D = series(wh, 'TD', k, m, from, to).filter(x => x.val != null), N = series(wh, 'TN', k, m, from, to).filter(x => x.val != null);
    const out = [];
    if (!D.length && !N.length) { out.push({ lvl: 'info', t: `${name}: todavía no hay datos por turno en este rango. Se descargan al sincronizar (últimos ${CFG.shiftDays} días).` }); return out; }
    const aD = avg(D.map(x => x.val)), aN = avg(N.map(x => x.val));
    if (M.sum) {
      const tD = sum(D.map(x => x.val)), tN = sum(N.map(x => x.val));
      out.push({ lvl: 'info', t: `${name}: en el rango el turno Día suma ${M.f(tD)}${sfx} y el turno Noche ${M.f(tN)}${sfx}${tD + tN ? ` (Día = ${f1(tD / (tD + tN) * 100)}% del total)` : ''}.` });
    } else if (aD != null && aN != null) {
      const dBetter = M.hi === false ? aD < aN : aD > aN;
      out.push({ lvl: 'info', t: `${name}: promedio del turno Día ${M.f(aD)}${sfx} vs Noche ${M.f(aN)}${sfx}. ${Math.abs(aD - aN) < 1e-9 ? 'Ambos turnos van igual.' : `El turno ${dBetter ? 'Día' : 'Noche'} va mejor por ${M.f(Math.abs(aD - aN))}${pts}.`}` });
      const mp = {}; N.forEach(x => { mp[x.start] = x.val; });
      const gaps = D.filter(x => mp[x.start] != null).map(x => x.val - mp[x.start]);
      if (gaps.length >= 8) {
        const hf = Math.floor(gaps.length / 2); const g1 = avg(gaps.slice(0, hf)), g2 = avg(gaps.slice(hf));
        const thr = M.u === '%' ? 2 : Math.abs(avg([aD, aN])) * 0.03;
        if (Math.abs(Math.abs(g2) - Math.abs(g1)) >= thr) out.push({ lvl: Math.abs(g2) < Math.abs(g1) ? 'good' : 'warn', t: `   La diferencia entre turnos se está ${Math.abs(g2) < Math.abs(g1) ? 'cerrando' : 'abriendo'}: pasó de ${M.f(Math.abs(g1))} a ${M.f(Math.abs(g2))}${pts} (primera vs segunda mitad del rango).` });
      }
    }
    if (m === 'pct' || m === 'jphPct') {
      const okD = D.filter(x => x.val >= 100).length, okN = N.filter(x => x.val >= 100).length;
      out.push({ lvl: 'info', t: `   Turnos en meta: Día ${okD} de ${D.length}, Noche ${okN} de ${N.length}.` });
    }
    const Q = quadStats(wh, k, m, from, to).filter(q => q.n);
    if (Q.length >= 3 && !M.sum) {
      const lo = Q.reduce((a, b) => (M.hi === false ? b.avg > a.avg : b.avg < a.avg) ? b : a), hi = Q.reduce((a, b) => (M.hi === false ? b.avg < a.avg : b.avg > a.avg) ? b : a);
      out.push({ lvl: 'info', t: `   Por cuadrante: el más fuerte es ${hi.q} (${M.f(hi.avg)}${sfx}) y el más débil ${lo.q} (${M.f(lo.avg)}${sfx}). Front = turnos que inician de domingo a miércoles; Back = jueves a sábado.` });
    }
    const recent = D.map(x => Object.assign({ sh: 'D' }, x)).concat(N.map(x => Object.assign({ sh: 'N' }, x)))
      .sort((a, b) => a.start < b.start ? -1 : a.start > b.start ? 1 : (a.sh < b.sh ? -1 : 1)).slice(-6);
    if (recent.length >= 4 && !M.sum && M.hi != null) {
      const w = recent.reduce((a, b) => (M.hi === false ? b.val > a.val : b.val < a.val) ? b : a);
      out.push({ lvl: 'info', t: `   Turno más bajo de los últimos ${recent.length}: ${pLabel('D', w.start, true)} ${w.sh === 'D' ? '☀ Día' : '🌙 Noche'} (${M.f(w.val)}${sfx}).` });
    }
    const xh = sum(series(wh, 'TX', k, 'h', from, to).map(x => x.val || 0));
    if (xh > 0) {
      const dnh = sum(series(wh, 'TD', k, 'h', from, to).map(x => x.val || 0)) + sum(series(wh, 'TN', k, 'h', from, to).map(x => x.val || 0));
      const xv = sum(series(wh, 'TX', k, 'v', from, to).map(x => x.val || 0));
      const share = dnh + xh ? xh / (dnh + xh) * 100 : 0;
      out.push({ lvl: share >= 3 ? 'warn' : 'info', t: `   Fuera de turno (05:30–07:00): ${f1(xh)} h y ${fInt(xv)} unidades en el rango (${f1(share)}% de las horas del proceso).${share >= 3 ? ' Es alto: revisa traslapes de salida/entrada o gente que se queda cargada al proceso.' : ''}` });
    }
    return out;
  }

  const GLOSARIO = [
    ['% to Plan', 'Rate real ÷ rate meta. 100% = en meta. Es la métrica principal de productividad de FCLM.'],
    ['DA (Bldg to Bldg)', 'Trabajo de transferencia entre edificios (Outbound del sitio). El renglón "DA" del RC Summary es la productividad oficial del sitio.'],
    ['Throughput', 'Todo lo que el sitio procesó entre todas las horas del sitio, contra su meta.'],
    ['Rate', 'Unidades por hora (volumen ÷ horas).'],
    ['Plan / meta', 'Rate esperado que FCLM tiene configurado para el proceso.'],
    ['Hrs @ Plan', 'Las horas que se "debieron" usar para ese volumen si se trabajara exactamente a la meta.'],
    ['Δ Hrs (horas ganadas/perdidas)', 'Hrs @ Plan − horas reales. Positivo = se ahorraron horas; negativo = se usaron horas de más.'],
    ['JPH / UPH', 'Jobs (cajas, tarimas) o unidades por hora, según el Function Rollup. Es la productividad del piso.'],
    ['Densidad', 'Unidades por job. Si bajan las unidades por caja, baja el UPH aunque la gente trabaje al mismo ritmo.'],
    ['Support / Lead-PA / Problem Solve', 'Horas indirectas: no producen unidades directamente, pero se cargan al proceso. Si suben, baja el % del total.'],
    ['YOY', 'Comparación contra el mismo periodo del año anterior.'],
    ['Final vs en curso (*)', 'Un periodo es final cuando ya cerró; los marcados con * siguen sumando horas y volumen.'],
    ['TPH / CPLH (Plan semanal)', 'Rate planeado en el plan semanal: unidades por hora (TPH) o cajas por hora-labor (CPLH).'],
    ['Turno Día / Noche', 'Día = 07:00 a 19:00. Noche = 19:00 a 05:30 del día siguiente; cuenta en la fecha en que inicia.'],
    ['Front / Back', 'Front = turnos que inician de domingo a miércoles. Back = turnos que inician de jueves a sábado. Con Día/Noche forman 4 cuadrantes.'],
    ['Fuera de turno', 'Ventana de 05:30 a 07:00 entre el turno Noche y el Día. Se reporta aparte, no se mezcla con ningún turno.'],
    ['Assumed Capacity', 'Lo que el plan semanal espera procesar en el turno con la gente asignada.'],
  ];

  /* ----------------------------- UI base ----------------------------- */
  function h(tag, attrs, html) {
    const e = document.createElement(tag);
    if (attrs) for (const k in attrs) { if (k === 'class') e.className = attrs[k]; else if (k === 'style') e.style.cssText = attrs[k]; else e.setAttribute(k, attrs[k]); }
    if (html != null) e.innerHTML = html;
    return e;
  }
  function toast(msg, ms = 4000) {
    const t = h('div', { class: 'fct-toast' }, esc(msg));
    document.body.appendChild(t); setTimeout(() => t.remove(), ms);
  }
  const LV = { good: '#30d158', warn: '#ff9f0a', bad: '#ff453a', info: '#64d2ff' };
  const PALETTE = ['#0a84ff', '#ff9f0a', '#30d158', '#bf5af2', '#ff375f', '#64d2ff', '#ffd60a', '#ac8e68', '#5e5ce6', '#ff6961', '#66d4cf', '#d1d1d6'];
  const semColor = v => v == null ? '#636366' : v >= CFG.green ? '#30d158' : v >= CFG.yellow ? '#ff9f0a' : '#ff453a';
  function modal(id, title) {
    let m = document.getElementById(id);
    if (m) { m.style.display = 'flex'; return { m, body: m.querySelector('.fct-body'), fresh: false }; }
    m = h('div', { id, class: 'fct-ov' });
    m.innerHTML = `<div class="fct-win"><div class="fct-hd"><b>${title}</b><span class="fct-acts"></span><button class="fct-x" title="Cerrar (Esc)">✕</button></div><div class="fct-body"></div></div>`;
    m.querySelector('.fct-x').onclick = () => { m.style.display = 'none'; };
    m.addEventListener('mousedown', e => { if (e.target === m) m.style.display = 'none'; });
    if (!modal.esc) { modal.esc = true; document.addEventListener('keydown', e => { if (e.key !== 'Escape') return; const open = [...document.querySelectorAll('.fct-ov')].filter(x => x.style.display !== 'none'); if (open.length) open[open.length - 1].style.display = 'none'; }); }
    document.body.appendChild(m);
    return { m, body: m.querySelector('.fct-body'), fresh: true };
  }

  /* ----------------------------- vista de tendencias ----------------------------- */
  const ST = Object.assign({ span: 'W', node: 'TLC1', metric: 'pct', sel: ['rcDA', 'sort', 'pal'], from: '', to: '', shift: 'ALL', trend: true, insOpen: false }, GS.get('ui', {}));
  // la selección es por proceso (igual que la v1): con "Ambos" cada proceso sale en TLC1 y en QYY7
  ST.sel = [...new Set((ST.sel || []).map(s => String(s).includes('|') ? String(s).split('|')[1] : String(s)))];
  const saveUI = () => GS.set('ui', { span: ST.span, node: ST.node, metric: ST.metric, sel: ST.sel, shift: ST.shift, trend: ST.trend, insOpen: ST.insOpen });
  function defRange(span) {
    const t = today0();
    if (span === 'M') return [iso(new Date(t.getFullYear(), t.getMonth() - 11, 1)), iso(t)];
    if (span === 'W') return [iso(addDays(weekStart(t), -7 * 11)), iso(t)];
    return [iso(addDays(t, -29)), iso(t)];
  }
  let CH = [];
  const killCharts = () => { CH.forEach(c => { try { c.destroy(); } catch (e) { /* */ } }); CH = []; };

  function openTrends() {
    const { fresh } = modal('fct-trends', '📈 FCLM Tendencias <small>v' + VER + '</small>');
    if (fresh) onSync(end => {
      const m = document.getElementById('fct-trends'); if (!m || m.style.display === 'none') return;
      // repintar completo solo de vez en cuando; en medio, solo la barra de progreso
      if (end || SYNC.done <= 1 || SYNC.done % 8 === 0) renderTrends(); else updProg();
    });
    renderTrends();
    // inicio sin configurar nada: si no hay histórico, se descarga solo
    if (!Object.keys(allSnaps()).length && !SYNC.running) sync();
  }
  function selList() {
    const nodes = ST.node === 'AMB' ? CFG.nodes : [ST.node]; const out = [];
    ST.sel = [...new Set(ST.sel.map(s => String(s).includes('|') ? String(s).split('|')[1] : String(s)))];
    ST.sel.forEach((k, ki) => nodes.forEach((wh, wi) => { const pr = procOf(wh, k); if (pr) out.push({ wh, k, pr, id: wh + '|' + k, ki, wi }); }));
    return out;
  }
  function syncStatus() {
    const ls = GS.get('lastSync', 0);
    return SYNC.running ? `Sincronizando… ${SYNC.done}/${SYNC.total}${SYNC.err ? ' · ' + SYNC.err + ' con error' : ''}`
      : (ls ? 'Actualizado ' + new Date(ls).toLocaleString('es-MX', { dateStyle: 'short', timeStyle: 'short', hourCycle: 'h23' }) : 'Sin sincronizar');
  }
  function updProg() {
    const p = document.getElementById('fct-prog'); const s = document.getElementById('fct-st');
    if (p) { p.style.display = SYNC.running ? '' : 'none'; p.firstChild.style.width = (SYNC.total ? Math.round(SYNC.done / SYNC.total * 100) : 0) + '%'; }
    if (s) s.textContent = syncStatus();
  }

  const SHIFT_OPTS = [['ALL', 'Día completo'], ['D', '☀ Día'], ['N', '🌙 Noche'], ['DN', 'Día vs Noche'], ['X', '⏸ Fuera de turno']];
  const SHIFT_TAG = { D: ' ☀ Día', N: ' 🌙 Noche', X: ' ⏸ Fuera de turno' };
  const shiftMode = () => ST.span === 'D' ? (ST.shift || 'ALL') : 'ALL';
  function buildSER(sel) {
    const mode = shiftMode(); const out = [];
    (mode === 'DN' ? sel.slice(0, 5) : sel).forEach((s, i) => {
      // mismo color por proceso; el segundo nodo va punteado para compararlos lado a lado
      const col = PALETTE[(mode === 'DN' ? i : s.ki) % PALETTE.length];
      if (mode === 'DN') {
        out.push({ s, col, span: 'TD', tag: SHIFT_TAG.D, d: series(s.wh, 'TD', s.k, ST.metric, ST.from, ST.to) });
        out.push({ s, col, span: 'TN', tag: SHIFT_TAG.N, dash: true, d: series(s.wh, 'TN', s.k, ST.metric, ST.from, ST.to) });
      } else {
        const span = mode === 'ALL' ? ST.span : 'T' + mode;
        out.push({ s, col, span, dash: s.wi > 0, tag: mode === 'ALL' ? '' : SHIFT_TAG[mode], d: series(s.wh, span, s.k, ST.metric, ST.from, ST.to) });
      }
    });
    return out;
  }
  const nm = x => x.s.wh + ' · ' + x.s.pr.n + (x.tag || '');
  const isPctM = m => m === 'pct' || m === 'jphPct';
  const hexA = (hx, a) => { const n = parseInt(hx.slice(1), 16); return `rgba(${n >> 16 & 255},${n >> 8 & 255},${n & 255},${a})`; };
  const trendTxt = (lr, a, hi) => {
    if (!lr || !a) return { t: '—', c: '#aeaeb2' };
    if (Math.abs(lr.m) / Math.abs(a) * 100 < 0.4) return { t: '→ estable', c: '#aeaeb2' };
    const up = lr.m > 0; const good = hi == null ? null : (hi === false ? !up : up);
    return { t: up ? '↗ a la alza' : '↘ a la baja', c: good == null ? '#aeaeb2' : good ? LV.good : LV.bad };
  };
  const dColor = (d, hi) => d == null || !d || hi == null ? '#aeaeb2' : ((hi === false ? d < 0 : d > 0) ? LV.good : LV.bad);

  /* ---------- botón desplegable de análisis (debajo de las gráficas) ---------- */
  /* ---------- comparación entre nodos (TLC1 vs QYY7) ---------- */
  function insightsNodes(k, span, m, from, to) {
    const [a, b] = CFG.nodes; const pa = procOf(a, k), pb = procOf(b, k);
    if (!pa || !pb) return null;
    const M = METRICS[m]; const sfx = M.u === '%' ? '%' : M.u === 'h' ? ' h' : '';
    const pts = M.u === '%' ? ' puntos' : sfx;
    const A = series(a, span, k, m, from, to).filter(x => x.val != null), B = series(b, span, k, m, from, to).filter(x => x.val != null);
    if (!A.length && !B.length) return null;
    const out = [];
    if (!A.length || !B.length) { out.push({ lvl: 'info', t: `${pa.n}: solo hay datos de ${A.length ? a : b} en el rango; no hay con qué comparar.` }); return out; }
    const mb = {}; B.forEach(x => { mb[x.start] = x.val; });
    const common = A.filter(x => mb[x.start] != null);
    if (!common.length) { out.push({ lvl: 'info', t: `${pa.n}: ${a} y ${b} no tienen periodos en común con dato en este rango.` }); return out; }
    const va = common.map(x => x.val), vb = common.map(x => mb[x.start]);
    if (M.sum) {
      const ta = sum(va), tb = sum(vb);
      out.push({ lvl: 'info', t: `${pa.n}: en los ${common.length} ${SPAN_P[span]} con dato en ambos nodos, ${a} suma ${M.f(ta)}${sfx} y ${b} ${M.f(tb)}${sfx}${ta + tb ? ` (${a} = ${f1(ta / (ta + tb) * 100)}% del total)` : ''}.` });
    } else {
      const avA = avg(va), avB = avg(vb);
      const aBetter = M.hi === false ? avA < avB : avA > avB;
      let t = `${pa.n}: promedio ${a} ${M.f(avA)}${sfx} vs ${b} ${M.f(avB)}${sfx} (${common.length} ${SPAN_P[span]} en común).`;
      if (M.hi != null && Math.abs(avA - avB) > 1e-9) {
        const wins = common.filter(x => M.hi === false ? x.val < mb[x.start] : x.val > mb[x.start]).length;
        t += ` ${aBetter ? a : b} va mejor por ${M.f(Math.abs(avA - avB))}${pts}; ${a} fue mejor en ${wins} de ${common.length}.`;
      }
      out.push({ lvl: 'info', t });
      const L = common[common.length - 1];
      out.push({ lvl: 'info', t: `   Último periodo en común (${pLabel(span, L.start, true)}): ${a} ${M.f(L.val)}${sfx} · ${b} ${M.f(mb[L.start])}${sfx}.` });
      if (common.length >= 6) {
        const g = common.map(x => x.val - mb[x.start]); const hf = Math.floor(g.length / 2);
        const g1 = Math.abs(avg(g.slice(0, hf))), g2 = Math.abs(avg(g.slice(hf)));
        const thr = M.u === '%' ? 2 : Math.abs(avg([avA, avB])) * 0.03;
        if (Math.abs(g2 - g1) >= thr) out.push({ lvl: g2 < g1 ? 'good' : 'warn', t: `   La diferencia entre nodos se está ${g2 < g1 ? 'cerrando' : 'abriendo'}: pasó de ${M.f(g1)} a ${M.f(g2)}${pts} (primera vs segunda mitad del rango).` });
      }
      if (!isPctM(m) && M.u === '/h') out.push({ lvl: 'info', t: `   Ojo: cada nodo puede medir unidades distintas y tener su propia meta; para comparar de forma justa usa la métrica % to Plan.` });
    }
    return out;
  }

  const insLabel = (open, nBad) => `🧠 ${open ? 'Ocultar' : 'Ver'} análisis de los datos${nBad ? ` <span class="fct-badge">${nBad} alerta${nBad > 1 ? 's' : ''}</span>` : ''} <span class="fct-car">${open ? '▴' : '▾'}</span>`;
  const insButton = (id, open, nBad) => `<div class="fct-insw"><button class="fct-insbtn${open ? ' on' : ''}" data-ins="${id}" data-bad="${nBad}">${insLabel(open, nBad)}</button></div>`;
  function wireIns(root, id, getOpen, setOpen, onOpen) {
    const b = root.querySelector(`[data-ins="${id}"]`), box = root.querySelector('#' + id);
    if (!b || !box) return;
    if (getOpen() && onOpen) onOpen();
    b.onclick = () => {
      const o = !getOpen(); setOpen(o);
      box.style.display = o ? '' : 'none'; b.classList.toggle('on', o); b.innerHTML = insLabel(o, +b.dataset.bad);
      if (o) { if (onOpen) onOpen(); setTimeout(() => box.scrollIntoView({ behavior: 'smooth', block: 'start' }), 30); }
    };
  }
  const insItems = items => items.map(t => `<div class="fct-in"><i style="background:${LV[t.lvl]}"></i>${esc(t.t)}</div>`).join('');

  function renderTrends() {
    const m = document.getElementById('fct-trends'); if (!m) return;
    const body = m.querySelector('.fct-body');
    const keepScroll = body.scrollTop;
    if (!ST.from || !ST.to) [ST.from, ST.to] = defRange(ST.span);
    killCharts();
    const snaps = allSnaps(); const nSn = Object.keys(snaps).length;
    const M = METRICS[ST.metric];
    const nodes = ST.node === 'AMB' ? CFG.nodes : [ST.node];
    const sel = selList();
    const mode = shiftMode();

    // encabezado (como la v1): estado + Sincronizar · Excel · Ajustes
    const acts = m.querySelector('.fct-acts');
    acts.innerHTML = `<span class="fct-sync" id="fct-st">${esc(syncStatus())}</span>
      <button class="fct-btn pri" data-a="sync">${SYNC.running ? '⏹ Detener' : '⟳ Sincronizar'}</button>
      <button class="fct-btn" data-a="xls">⬇ Excel</button>
      <button class="fct-btn" data-a="cfg" title="Opcional: el script funciona sin tocar nada aquí">⚙ Ajustes</button>`;
    acts.querySelector('[data-a=sync]').onclick = () => { if (SYNC.running) { SYNC.cancel = true; toast('Deteniendo después de las consultas en curso…'); } else sync(); };
    acts.querySelector('[data-a=xls]').onclick = () => exportExcel().catch(e => toast('Error al exportar: ' + e.message, 7000));
    acts.querySelector('[data-a=cfg]').onclick = openSettings;

    const chips = Object.keys(GROUPS).map(g => {
      const seen = new Map();
      nodes.forEach(wh => NODES[wh].procs.filter(p => p.g === g).forEach(p => { const e = seen.get(p.k) || { p, whs: [] }; e.whs.push(wh); seen.set(p.k, e); }));
      if (!seen.size) return '';
      return `<div class="fct-chg"><span class="fct-chl">${GROUPS[g]}</span>${[...seen.values()].map(e => {
        const only = nodes.length > 1 && e.whs.length < nodes.length ? ` <small class="fct-mut">solo ${e.whs[0]}</small>` : '';
        return `<span class="fct-chip${ST.sel.includes(e.p.k) ? ' on' : ''}" data-id="${e.p.k}" title="${esc(e.p.d)}">${esc(e.p.n)}${only}</span>`;
      }).join('')}<span class="fct-chip" data-grp="${g}" title="Seleccionar / quitar todo el grupo">±</span></div>`;
    }).join('');
    const seg = (g, opts, cur) => `<div class="fct-seg" data-g="${g}">${opts.map(o => `<button data-v="${o[0]}" class="${o[0] === cur ? 'on' : ''}">${o[1]}</button>`).join('')}</div>`;

    body.innerHTML = `<div class="fct-prog" id="fct-prog" style="${SYNC.running ? '' : 'display:none'}"><div style="width:${SYNC.total ? Math.round(SYNC.done / SYNC.total * 100) : 0}%"></div></div>
      <div class="fct-bar">
        <span class="fct-lb">Vista</span>${seg('span', [['M', 'Mensual'], ['W', 'Semanal'], ['D', 'Diaria']], ST.span)}
        ${ST.span === 'D' ? `<span class="fct-lb">Turno</span>${seg('shift', SHIFT_OPTS, mode)}` : ''}
        <span class="fct-lb">Nodo</span>${seg('node', CFG.nodes.map(n => [n, n]).concat([['AMB', 'Ambos']]), ST.node)}
        <span class="fct-lb">Métrica</span><select id="fct-met">${Object.keys(METRICS).map(k => `<option value="${k}" ${k === ST.metric ? 'selected' : ''}>${METRICS[k].n}</option>`).join('')}</select>
        <span class="fct-lb">Desde</span><input type="date" id="fct-from" value="${ST.from}">
        <span class="fct-lb">Hasta</span><input type="date" id="fct-to" value="${ST.to}">
        <label class="fct-chk"><input type="checkbox" id="fct-trend" ${ST.trend ? 'checked' : ''}> Línea de tendencia</label>
      </div>
      <div class="fct-chips">${chips}</div>
      <div id="fct-main" class="fct-main"></div>`;

    body.querySelectorAll('.fct-seg').forEach(sg => sg.querySelectorAll('button').forEach(b => b.onclick = () => {
      if (sg.dataset.g === 'span') { ST.span = b.dataset.v; [ST.from, ST.to] = defRange(ST.span); }
      else if (sg.dataset.g === 'shift') ST.shift = b.dataset.v;
      else ST.node = b.dataset.v;
      saveUI(); renderTrends();
    }));
    body.querySelector('#fct-met').onchange = e => { ST.metric = e.target.value; saveUI(); renderTrends(); };
    body.querySelector('#fct-from').onchange = e => { ST.from = e.target.value; renderTrends(); };
    body.querySelector('#fct-to').onchange = e => { ST.to = e.target.value; renderTrends(); };
    body.querySelector('#fct-trend').onchange = e => { ST.trend = e.target.checked; saveUI(); renderTrends(); };
    body.querySelectorAll('.fct-chip[data-id]').forEach(b => b.onclick = () => {
      const id = b.dataset.id; const i = ST.sel.indexOf(id);
      if (i >= 0) ST.sel.splice(i, 1); else { ST.sel.push(id); if (ST.sel.length > 10) ST.sel.shift(); }
      saveUI(); renderTrends();
    });
    body.querySelectorAll('.fct-chip[data-grp]').forEach(b => b.onclick = () => {
      const ks = [...new Set(nodes.flatMap(wh => NODES[wh].procs.filter(p => p.g === b.dataset.grp).map(p => p.k)))];
      const allOn = ks.every(k => ST.sel.includes(k));
      ST.sel = allOn ? ST.sel.filter(k => !ks.includes(k)) : [...new Set(ST.sel.concat(ks))].slice(-10);
      saveUI(); renderTrends();
    });

    const main = body.querySelector('#fct-main');
    const done = () => { body.scrollTop = keepScroll; };
    if (!nSn) {
      main.innerHTML = SYNC.running
        ? `<div class="fct-empty"><div style="font-size:40px">⏳</div><h3>Descargando tu histórico por primera vez…</h3><p>No tienes que configurar nada. Las gráficas aparecen solas en cuanto llegan los primeros datos (primero lo más reciente). Puedes cerrar esta ventana y seguir usando FCLM.</p></div>`
        : `<div class="fct-empty"><div style="font-size:40px">📭</div><h3>Todavía no hay histórico guardado</h3><p>Se descarga solo al abrir FCLM. Si quieres empezar ya:</p><br><button class="fct-btn pri" id="fct-go">⟳ Descargar histórico</button></div>`;
      const go = main.querySelector('#fct-go'); if (go) go.onclick = () => sync();
      return done();
    }
    if (!sel.length) { main.innerHTML = `<div class="fct-empty">Elige uno o más procesos arriba (pasa el mouse sobre cada uno para ver qué mide).</div>`; return done(); }
    if (M.fr && !sel.some(s => frOf(s.wh, s.k))) {
      main.innerHTML = `<div class="fct-empty">"${esc(M.n)}" solo existe para procesos con Function Rollup: TO Palletize, TO RWC, RC Sort (TLC1) o TO Pick / TO Palletize (QYY7).</div>`; return done();
    }
    if (mode !== 'ALL' && !Object.values(snaps).some(s => s.span[0] === 'T')) {
      main.innerHTML = `<div class="fct-empty">Aún no hay datos por turno. ${SYNC.running ? 'Se están descargando…' : 'Pulsa ⟳ Sincronizar.'}</div>`; return done();
    }

    const SER = buildSER(sel);
    const starts = [...new Set(SER.flatMap(x => x.d.map(p => p.start)))].sort();
    if (!starts.length) {
      main.innerHTML = `<div class="fct-empty">No hay periodos guardados en este rango.${SYNC.running ? ' Se están descargando…' : '<br><br><button class="fct-btn pri" id="fct-go">⟳ Sincronizar ahora</button>'}</div>`;
      const go = main.querySelector('#fct-go'); if (go) go.onclick = () => sync();
      return done();
    }
    const curSpan = mode === 'ALL' || mode === 'DN' ? ST.span : 'T' + mode;
    const missing = [];
    for (const wh of [...new Set(sel.map(s => s.wh))]) for (const [sp, st0] of wantedPeriods()) {
      if ((mode === 'DN' ? (sp !== 'TD' && sp !== 'TN') : sp !== curSpan) || st0 < ST.from || st0 > ST.to) continue;
      const s = snaps[skey(wh, sp, st0)];
      if (!s || (s.empty && !s.old)) missing.push((nodes.length > 1 ? wh + ' ' : '') + pLabel(sp === 'TD' || sp === 'TN' ? 'D' : sp, st0, true) + (sp === 'TN' ? ' 🌙' : sp === 'TD' && mode === 'DN' ? ' ☀' : ''));
    }
    const missTxt = missing.length && !SYNC.running ? `<div class="fct-warn">⚠ FCLM no devolvió datos de: <b>${esc(missing.slice(0, 8).join(', '))}</b>${missing.length > 8 ? ' y ' + (missing.length - 8) + ' más' : ''}. Se reintentan solos; <a href="#" id="fct-retry">reintentar ahora</a>.</div>` : '';
    const fin = st => SER.every(x => { const p = x.d.find(q => q.start === st); return !p || p.final; });
    const labels = starts.map(st => pLabel(ST.span, st, true) + (fin(st) ? '' : '*'));
    const pm = ST.metric === 'jph' || ST.metric === 'jphPct' ? 'jphPct' : 'pct';
    SER.forEach(x => {
      const mp = {}; x.d.forEach(p => { mp[p.start] = p; }); x.mp = mp;
      x.vals = starts.map(st => mp[st] ? mp[st].val : null);
      x.plan = starts.map(st => mp[st] ? mp[st].plan : null);
      const pp = {}; series(x.s.wh, x.span, x.s.k, pm, ST.from, ST.to).forEach(p => { pp[p.start] = p.val; });
      x.pct = starts.map(st => pp[st] != null ? pp[st] : null);
      x.lr = linreg(x.vals);
    });

    // KPIs (estilo v1)
    const kpis = SER.map(x => {
      const g = x.d.filter(p => p.val != null);
      if (!g.length) return `<div class="fct-kpi" style="border-left-color:${x.col}"><div class="fct-kn">${esc(nm(x))}</div><div class="fct-kv" style="color:#636366;font-size:14px">sin datos</div></div>`;
      const last = g[g.length - 1], prev = g[g.length - 2];
      const a = avg(g.map(p => p.val)); const tr = trendTxt(x.lr, a, M.hi);
      const dlt = prev ? last.val - prev.val : null;
      const lp = x.pct.filter(v => v != null).slice(-1)[0];
      return `<div class="fct-kpi" style="border-left-color:${x.col}${x.dash ? ';border-left-style:dashed' : ''}">
        <div class="fct-kn" title="${esc(nm(x))}">${esc(nm(x))}</div>
        <div class="fct-kv" style="color:${isPctM(ST.metric) ? semColor(last.val) : '#f5f5f7'}">${M.f(last.val)}${M.u === '%' ? '%' : ''}</div>
        <div class="fct-ks">vs anterior: <b style="color:${dColor(dlt, M.hi)}">${dlt == null ? '—' : fSign(dlt, M.f)}</b></div>
        <div class="fct-ks">Prom: ${M.f(a)} · <b style="color:${tr.c}">${tr.t}</b></div>
        ${!isPctM(ST.metric) && lp != null ? `<div class="fct-ks">% to Plan último: <b style="color:${semColor(lp)}">${f1(lp)}%</b></div>` : ''}</div>`;
    }).join('');

    // tabla (estilo v1)
    const tbl = `<div class="fct-tw"><table class="fct-tbl"><thead><tr><th>Proceso · ${esc(M.n)}</th>${labels.map(l => `<th>${esc(l)}</th>`).join('')}<th class="sep">Promedio</th><th>Mejor</th><th>Peor</th><th>Δ vs ant.</th><th>Pendiente / ${SPAN_N[ST.span]}</th><th>Tendencia</th></tr></thead><tbody>
      ${SER.map(x => {
        const g = x.vals.filter(v => v != null);
        const cells = x.vals.map((v, i) => { const pc = x.pct[i]; const c = v == null ? '#48484a' : isPctM(ST.metric) ? semColor(v) : (pc != null ? semColor(pc) : '#f5f5f7'); return `<td style="color:${c}" title="${pc != null ? '% to Plan ' + f1(pc) + '%' : ''}">${M.f(v)}</td>`; }).join('');
        if (!g.length) return `<tr><td class="fct-tn"><i style="background:${x.col}"></i>${esc(nm(x))}</td>${cells}<td class="sep" colspan="6" style="color:#48484a;text-align:center">sin datos</td></tr>`;
        const best = M.hi === false ? Math.min(...g) : Math.max(...g), worst = M.hi === false ? Math.max(...g) : Math.min(...g);
        const dl = g.length > 1 ? g[g.length - 1] - g[g.length - 2] : null; const tr = trendTxt(x.lr, avg(g), M.hi);
        return `<tr><td class="fct-tn"><i style="background:${x.col}"></i>${esc(nm(x))}</td>${cells}<td class="sep">${M.f(avg(g))}</td><td>${M.f(best)}</td><td>${M.f(worst)}</td>
          <td style="color:${dColor(dl, M.hi)}">${dl == null ? '—' : fSign(dl, M.f)}</td><td style="color:${tr.c}">${x.lr ? fSign(x.lr.m, M.f) : '—'}</td><td style="color:${tr.c}">${tr.t}</td></tr>`;
      }).join('')}</tbody></table></div>`;

    // análisis (se arma siempre, se muestra solo si se despliega)
    const insBlocks = mode === 'DN'
      ? sel.slice(0, 5).map((s, i) => ({ t: s.wh + ' · ' + s.pr.n + ' — Día vs Noche', col: PALETTE[i % PALETTE.length], items: insightsShift(s.wh, s.k, ST.metric, ST.from, ST.to) }))
      : SER.map(x => ({ t: nm(x), col: x.col, items: insightsFor(x.s.wh, x.span, x.s.k, ST.metric, ST.from, ST.to) }));
    if (nodes.length > 1 && mode !== 'DN') {
      const cmp = ST.sel.map(k => { const x = SER.find(z => z.s.k === k); const it = x && insightsNodes(k, x.span, ST.metric, ST.from, ST.to); return it ? { t: nodes.join(' vs ') + ' · ' + x.s.pr.n, col: x.col, items: it } : null; }).filter(Boolean);
      insBlocks.unshift(...cmp);
    }
    const rkSpan = mode === 'ALL' || mode === 'DN' ? ST.span : 'T' + mode;
    const rk = rankingDH(rkSpan, ST.from, ST.to).filter(r => nodes.includes(r.wh));
    const losers = rk.filter(r => r.tot < 0).slice(0, 3), gainers = rk.filter(r => r.tot > 0).reverse().slice(0, 3);
    const rkTxt = (losers.length || gainers.length) ? `<div class="fct-insg"><div class="fct-insh">Dónde se ganan y se pierden horas (todo el rango, ${nodes.join(' + ')}${mode !== 'ALL' && mode !== 'DN' ? ',' + SHIFT_TAG[mode] : ''})</div>
        ${losers.map(r => `<div class="fct-in"><i style="background:${LV.bad}"></i>${esc(r.wh)} ${esc(r.n)}: <b>${fInt(r.tot)} h</b> perdidas${r.pct != null ? ' (prom. ' + f1(r.pct) + '% to plan)' : ''}.</div>`).join('')}
        ${gainers.map(r => `<div class="fct-in"><i style="background:${LV.good}"></i>${esc(r.wh)} ${esc(r.n)}: <b>+${fInt(r.tot)} h</b> ganadas${r.pct != null ? ' (prom. ' + f1(r.pct) + '% to plan)' : ''}.</div>`).join('')}
        ${losers.length ? `<div class="fct-in fct-mut">👉 Si ${esc(losers[0].n)} trabajara en meta, se habrían ahorrado ~${fInt(-losers[0].tot)} horas en el rango.</div>` : ''}</div>` : '';
    const nBad = insBlocks.reduce((n, b) => n + b.items.filter(t => t.lvl === 'bad').length, 0);
    const dowOk = ST.span === 'D' && mode !== 'DN' && SER[0].d.filter(p => p.val != null).length >= 7;
    const shiftHelp = mode === 'ALL' ? '' : `<br><span class="fct-mut">Turno Día 07:00–19:00 · Noche 19:00–05:30 (cuenta en la fecha en que inicia) · fuera de turno 05:30–07:00. Front = turnos que inician de domingo a miércoles; Back = jueves a sábado.</span>`;
    const insBox = `<div id="fct-insbox" class="fct-ins" style="${ST.insOpen ? '' : 'display:none'}">
        <div class="fct-insmeta"><b>${esc(M.n)}:</b> ${esc(M.d)}${shiftHelp}</div>
        ${insBlocks.map(b => `<div class="fct-insg"><div class="fct-insh" style="color:${b.col}">${esc(b.t)}</div>${insItems(b.items)}</div>`).join('')}${rkTxt}
        ${dowOk ? `<div class="fct-card" style="margin-top:8px"><div class="fct-sec">${esc(nm(SER[0]))}: promedio por día de la semana</div><div class="fct-cv" style="min-height:220px"><canvas id="fct-c3"></canvas></div></div>` : ''}
        <div class="fct-note" style="margin-top:8px">¿Algún término no queda claro? <a href="#" id="fct-glo">Ver glosario</a></div></div>`;

    const c2title = mode === 'DN' ? 'Promedio por cuadrante (Front Day · Front Night · Back Day · Back Night)'
      : `${pm === 'jphPct' ? 'JPH/UPH % vs meta' : '% to Plan'} · semáforo (≥${CFG.green}% verde · ≥${CFG.yellow}% amarillo)`;
    main.innerHTML = `${missTxt}<div class="fct-kpis">${kpis}</div>
      <div class="fct-grid2">
        <div class="fct-card"><div class="fct-sec">${esc(M.n)} · ${mode === 'ALL' ? { M: 'Mensual', W: 'Semanal', D: 'Diaria' }[ST.span] : 'por turno'}</div><div class="fct-cv"><canvas id="fct-c1"></canvas></div></div>
        <div class="fct-card"><div class="fct-sec">${c2title}</div><div class="fct-cv"><canvas id="fct-c2"></canvas></div></div>
      </div>
      ${tbl}
      ${starts.some(st => !fin(st)) ? '<div class="fct-note">* Periodo en curso (dato parcial, se actualiza en cada sincronización).</div>' : ''}
      ${insButton('fct-insbox', !!ST.insOpen, nBad)}
      ${insBox}`;
    const gl = main.querySelector('#fct-glo'); if (gl) gl.onclick = e => { e.preventDefault(); openGlossary(); };
    const rt = main.querySelector('#fct-retry'); if (rt) rt.onclick = e => { e.preventDefault(); sync({ retryEmpty: true }); };

    const C = getChart();
    if (!C) { main.querySelectorAll('.fct-cv').forEach(e => { e.innerHTML = '<div class="fct-empty">No se pudo cargar Chart.js (revisa que Tampermonkey permita el @require). El Excel sigue funcionando.</div>'; }); return done(); }
    C.defaults.color = '#c7c7cc'; C.defaults.font.family = "-apple-system,'Segoe UI',Roboto,sans-serif";
    const grid = { color: 'rgba(255,255,255,.06)' };
    const legend = { position: 'bottom', labels: { boxWidth: 10, font: { size: 10.5 }, filter: it => !/· (plan|tendencia)$/.test(it.text) } };
    const ds = [];
    SER.forEach(x => {
      ds.push({ label: nm(x), data: x.vals, borderColor: x.col, backgroundColor: x.col, borderDash: x.dash ? [6, 4] : [], tension: .25, spanGaps: true, pointRadius: 3, borderWidth: 2, pointStyle: x.dash ? 'triangle' : 'circle' });
      if (x.plan.some(v => v != null)) ds.push({ label: nm(x) + ' · plan', data: x.plan, borderColor: hexA(x.col, .7), borderDash: [2, 3], borderWidth: 1, pointRadius: 0, spanGaps: true });
      if (ST.trend && x.lr) ds.push({ label: nm(x) + ' · tendencia', data: x.vals.map((_, i) => x.lr.at(i)), borderColor: hexA(x.col, .55), borderDash: [6, 4], borderWidth: 1.5, pointRadius: 0 });
    });
    if (isPctM(ST.metric)) ds.push({ label: 'Meta 100%', data: starts.map(() => 100), borderColor: 'rgba(255,255,255,.35)', borderDash: [4, 4], borderWidth: 1, pointRadius: 0 });
    CH.push(new C(main.querySelector('#fct-c1'), { type: 'line', data: { labels, datasets: ds },
      options: { responsive: true, maintainAspectRatio: false, animation: false, interaction: { mode: 'index', intersect: false },
        plugins: { legend, tooltip: { callbacks: { label: c => c.dataset.label + ': ' + (c.raw == null ? '—' : M.f(c.raw)) } } },
        scales: { x: { grid }, y: { grid, ticks: { callback: v => M.f(v) } } } } }));
    if (mode === 'DN') {
      const qd = sel.slice(0, 5).map((s, i) => { const q = quadStats(s.wh, s.k, ST.metric, ST.from, ST.to); const col = PALETTE[i % PALETTE.length];
        return { label: s.wh + ' ' + s.pr.n, data: q.map(z => M.sum ? (z.n ? z.tot / z.n : null) : z.avg), borderColor: col, borderWidth: 2, borderRadius: 3, backgroundColor: q.map(z => isPctM(ST.metric) ? hexA(semColor(z.avg), .7) : hexA(col, .6)) }; });
      CH.push(new C(main.querySelector('#fct-c2'), { type: 'bar', data: { labels: ['Front Day', 'Front Night', 'Back Day', 'Back Night'], datasets: qd },
        options: { responsive: true, maintainAspectRatio: false, animation: false, plugins: { legend }, scales: { x: { grid }, y: { grid, ticks: { callback: v => M.f(v) } } } } }));
    } else {
      const ds2 = SER.map(x => ({ label: nm(x), data: x.pct, borderColor: x.col, borderWidth: 2, borderRadius: 3, backgroundColor: x.pct.map(v => v == null ? 'transparent' : hexA(semColor(v), .7)) }));
      CH.push(new C(main.querySelector('#fct-c2'), { type: 'bar', data: { labels, datasets: ds2 },
        options: { responsive: true, maintainAspectRatio: false, animation: false,
          plugins: { legend, tooltip: { callbacks: { label: c => c.dataset.label + ': ' + (c.raw == null ? '—' : f1(c.raw) + '%') } } },
          scales: { x: { grid }, y: { grid, suggestedMin: 60, ticks: { callback: v => v + '%' } } } } }));
    }
    let dowDrawn = false;
    const drawDow = () => {
      if (dowDrawn || !dowOk) return; dowDrawn = true;
      const first = SER[0];
      const byD = [0, 1, 2, 3, 4, 5, 6].map(d => avg(first.d.filter(p => p.val != null && parseISO(p.start).getDay() === d).map(p => p.val)));
      CH.push(new C(main.querySelector('#fct-c3'), { type: 'bar', data: { labels: DIA, datasets: [{ label: M.n, data: byD, borderRadius: 3, backgroundColor: byD.map(v => isPctM(ST.metric) ? hexA(semColor(v), .7) : hexA(first.col, .7)) }] },
        options: { responsive: true, maintainAspectRatio: false, animation: false, plugins: { legend: { display: false } }, scales: { x: { grid }, y: { grid } } } }));
    };
    wireIns(main, 'fct-insbox', () => !!ST.insOpen, o => { ST.insOpen = o; saveUI(); }, drawDow);
    done();
  }

  function openGlossary() {
    const { body } = modal('fct-glo', '❓ Glosario — qué significa cada cosa');
    body.innerHTML = `<table class="fct-tbl fct-glo">${GLOSARIO.map(g => `<tr><td><b>${esc(g[0])}</b></td><td>${esc(g[1])}</td></tr>`).join('')}</table>
      <div class="fct-sec" style="margin-top:14px">Procesos</div>
      <table class="fct-tbl fct-glo">${CFG.nodes.flatMap(wh => NODES[wh].procs.map(p => `<tr><td><b>${wh} · ${esc(p.n)}</b></td><td>${esc(p.d)}</td></tr>`)).join('')}</table>`;
  }

  function openSettings() {
    const { body } = modal('fct-set', '⚙ Ajustes <small>opcional</small>');
    const fr = CFG.nodes.flatMap(wh => NODES[wh].fr.map(f => ({ wh, f, pr: procOf(wh, f.k) })));
    const nS = Object.keys(allSnaps()).length;
    body.innerHTML = `<div class="fct-form">
      <div class="fct-note">Todo aquí es opcional: el script funciona con estos valores sin tocar nada.</div>
      <label><input type="checkbox" id="s-auto" ${CFG.autoSync ? 'checked' : ''}> Sincronizar sola cada <input type="number" id="s-hrs" min="1" max="48" value="${CFG.syncHours}"> horas</label>
      <label>Meses hacia atrás <input type="number" id="s-m" min="1" max="36" value="${CFG.monthsBack}"></label>
      <label>Semanas hacia atrás <input type="number" id="s-w" min="1" max="53" value="${CFG.weeksBack}"></label>
      <label>Días hacia atrás (máx. 366) <input type="number" id="s-d" min="1" max="366" value="${CFG.daysBack}"></label>
      <label>Function Rollup diario: últimos <input type="number" id="s-fr" min="0" max="366" value="${CFG.frDays}"> días <span class="fct-mut">(cada consulta pesa ~450 KB)</span></label>
      <label>Histórico por turno (Día / Noche): últimos <input type="number" id="s-sd" min="0" max="366" value="${CFG.shiftDays}"> días · Function Rollup por turno: últimos <input type="number" id="s-sfr" min="0" max="366" value="${CFG.shiftFrDays}"> días</label>
      <label><input type="checkbox" id="s-sx" ${CFG.shiftX ? 'checked' : ''}> Guardar también la ventana fuera de turno (05:30–07:00)</label>
      <label>Consultas en paralelo <input type="number" id="s-c" min="1" max="6" value="${CFG.conc}"></label>
      <label>Semáforo tendencias: verde ≥ <input type="number" id="s-g" value="${CFG.green}"> amarillo ≥ <input type="number" id="s-y" value="${CFG.yellow}"></label>
      <label>Semáforo plan semanal: verde ≥ <input type="number" id="s-pg" value="${CFG.planGreen}"> amarillo ≥ <input type="number" id="s-py" value="${CFG.planYellow}"></label>
      <div class="fct-sec">Metas JPH / UPH (Function Rollup)</div>
      ${fr.map(x => `<label>${x.wh} · ${esc(x.pr ? x.pr.n : x.f.k)} (${x.f.kind}) <input type="number" class="s-frp" data-k="${x.wh}|${x.f.k}" value="${frOf(x.wh, x.f.k).plan}"></label>`).join('')}
      <div class="fct-row"><button class="fct-btn pri" id="s-save">Guardar</button>
      <button class="fct-btn" id="s-bk">⬇ Respaldo JSON</button><label class="fct-btn">⬆ Importar JSON<input type="file" id="s-imp" accept=".json" hidden></label>
      <button class="fct-btn" id="s-redo">↻ Volver a descargar todo</button><button class="fct-btn danger" id="s-del">🗑 Borrar histórico (${nS})</button></div></div>`;
    const v = id => body.querySelector(id);
    v('#s-save').onclick = () => {
      Object.assign(CFG, { autoSync: v('#s-auto').checked, syncHours: +v('#s-hrs').value || 4, monthsBack: +v('#s-m').value || 13, weeksBack: +v('#s-w').value || 26,
        daysBack: Math.min(366, +v('#s-d').value || 90), frDays: +v('#s-fr').value || 0, shiftDays: Math.min(366, Math.max(0, +v('#s-sd').value || 0)), shiftFrDays: Math.max(0, +v('#s-sfr').value || 0), shiftX: v('#s-sx').checked, conc: +v('#s-c').value || 3, green: +v('#s-g').value || 100, yellow: +v('#s-y').value || 90,
        planGreen: +v('#s-pg').value || 95, planYellow: +v('#s-py').value || 85 });
      CFG.frPlan = {}; body.querySelectorAll('.s-frp').forEach(i => { CFG.frPlan[i.dataset.k] = +i.value; });
      saveCfg(); toast('Ajustes guardados'); document.getElementById('fct-set').style.display = 'none'; renderTrends();
    };
    v('#s-bk').onclick = () => {
      const o = { ver: VER, cfg: CFG, data: {} }; for (const k of GS.keys()) if (/^(S\||WP\||A\|)/.test(k)) o.data[k] = GS.get(k);
      download(new Blob([JSON.stringify(o)], { type: 'application/json' }), 'FCLM_Tendencias_respaldo_' + iso(new Date()) + '.json');
    };
    v('#s-imp').onchange = async e => {
      try { const o = JSON.parse(await e.target.files[0].text()); let n = 0; for (const k in (o.data || {})) { GS.set(k, o.data[k]); n++; } invalidate(); toast(n + ' registros importados'); renderTrends(); }
      catch (er) { toast('Archivo inválido: ' + er.message); }
    };
    v('#s-redo').onclick = () => { if (confirm('¿Volver a descargar todos los periodos (incluidos los ya cerrados)?')) { document.getElementById('fct-set').style.display = 'none'; sync({ force: true }); } };
    v('#s-del').onclick = () => { if (confirm('¿Borrar todo el histórico guardado? (el plan semanal no se borra)')) { for (const k of GS.keys()) if (k.startsWith('S|')) GS.del(k); invalidate(); toast('Histórico borrado'); renderTrends(); } };
  }
  function download(blob, name) {
    const a = h('a', { href: URL.createObjectURL(blob), download: name }); document.body.appendChild(a); a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1500);
  }

  /* =====================================================================
   *  PLAN SEMANAL (PDF / Excel / CSV)  — panel separado
   * ===================================================================== */
  const MON = { jan: 0, ene: 0, feb: 1, mar: 2, apr: 3, abr: 3, may: 4, jun: 5, jul: 6, aug: 7, ago: 7, sep: 8, set: 8, oct: 9, nov: 10, dec: 11, dic: 11 };
  const sk = s => String(s || '').replace(/\s+/g, '').toLowerCase();
  const FLOWS = [
    { k: 'recibo', wh: 'TLC1', sec: 'nvf', n: 'Recibo (NVF)', u: 'unidades', planL: ['Vendor Receipts Override (Units)', 'Assumed Vendor Receipts Capacity (Units)', 'Assumed Capacity (Units)'], hrsL: ['Estimated hours', 'Used hours'], rateL: ['Estimated TPH', 'TPH'], hcL: ['Needed HC'], act: { p: ['rcv'] } },
    { k: 'sort', wh: 'TLC1', sec: 'rcsort', n: 'RC Sort', u: 'unidades', planL: ['Assigned Capacity', 'Assumed Assigned', 'Assumed Capacity (Units)'], hrsL: ['Used hours'], rateL: ['Estimated TPH'], hcL: ['Needed HC'], act: { p: ['sort'] } },
    { k: 'dock_tlc1', wh: 'TLC1', sec: 'tso', n: 'Transfer Out TLC1 (TSO)', u: 'unidades', planL: ['Assumed Capacity (Units)', 'Required Capacity', 'Assumed Assigned'], hrsL: ['Used hours'], rateL: ['Estimated TPH'], hcL: ['Needed HC'], act: { p: ['toTot'] } },
    { k: 'stow', wh: 'QYY7', sec: 'tsi', n: 'Transfer In QYY7 (TSI)', u: 'cajas', planL: ['Assumed Capacity (Cases)', 'Capacity Override (Cases)'], hrsL: ['Used hours'], rateL: ['Estimated CPLH'], hcL: ['Needed HC'], act: { p: ['csr', 'cti'], sumAll: true } },
    { k: 'pick', wh: 'QYY7', sec: 'pick', n: 'Pick QYY7 (TO Pick)', u: 'cajas', planL: ['Assumed Capacity (Cases)', 'Required Capacity'], hrsL: ['Used hours'], rateL: ['Estimated CPLH'], hcL: ['Needed HC'], act: { fr: 'toPick' } },
    { k: 'dock_qyy7', wh: 'QYY7', sec: 'tso', n: 'Transfer Out QYY7 (TO Palletize)', u: 'cajas', planL: ['Assumed Capacity (Cases)', 'Required Capacity'], hrsL: ['Used hours'], rateL: ['Estimated TPH', 'Estimated CPLH'], hcL: ['Needed HC'], act: { fr: 'pal' } },
  ];
  function resolveYear(dd, mm, firstDow) {
    const now = new Date(); const ys = [now.getFullYear() - 1, now.getFullYear(), now.getFullYear() + 1];
    const ok = ys.filter(y => firstDow == null || new Date(y, mm, dd).getDay() === firstDow);
    const pool = ok.length ? ok : ys;
    return pool.reduce((a, b) => Math.abs(new Date(b, mm, dd) - now) < Math.abs(new Date(a, mm, dd) - now) ? b : a);
  }
  function parseDateCell(v) {
    if (v == null || v === '') return null;
    if (v instanceof Date && !isNaN(v)) return { dd: v.getDate(), mm: v.getMonth(), yy: v.getFullYear() };
    if (typeof v === 'number' && v > 30000 && v < 80000) { const d = new Date(Math.round((v - 25569) * 864e5)); return { dd: d.getUTCDate(), mm: d.getUTCMonth(), yy: d.getUTCFullYear() }; }
    const s = String(v).trim();
    let m = s.match(/^(\d{1,2})[-\s/.]([A-Za-zé]{3})/);
    if (m && MON[m[2].toLowerCase().slice(0, 3)] != null) return { dd: +m[1], mm: MON[m[2].toLowerCase().slice(0, 3)] };
    m = s.match(/^(\d{4})-(\d{2})-(\d{2})/); if (m) return { dd: +m[3], mm: +m[2] - 1, yy: +m[1] };
    m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/); if (m) return { dd: +m[2], mm: +m[1] - 1, yy: +m[3] < 100 ? 2000 + +m[3] : +m[3] };
    return null;
  }
  const DOW_ES = { dom: 0, sun: 0, lun: 1, mon: 1, mar: 2, tue: 2, 'mié': 3, mie: 3, wed: 3, jue: 4, thu: 4, vie: 5, fri: 5, 'sáb': 6, sab: 6, sat: 6 };
  function finishCols(colsSh, dateCells, dowFirst) {
    const d0 = dateCells.find(Boolean); if (!d0) throw new Error('No encontré la fila de fechas (ej. 13-Dec) arriba de Day/Night.');
    const year = d0.yy || resolveYear(d0.dd, d0.mm, dowFirst);
    let prev = null, yr = year;
    return colsSh.map((sh, i) => {
      const dc = dateCells[i] || dateCells[i - 1];
      let d = new Date(dc.yy || yr, dc.mm, dc.dd);
      if (prev && d < prev && !dc.yy) { yr++; d = new Date(yr, dc.mm, dc.dd); }
      prev = d;
      return { sh, date: iso(d), key: sh + '_' + iso(d) };
    });
  }

  /* ---------- PDF ---------- */
  async function pdfLib() {
    const L = getPDF(); if (!L) throw new Error('No se cargó pdf.js (revisa la conexión a cdnjs.cloudflare.com).');
    if (!L.GlobalWorkerOptions.workerSrc) {
      try { const code = GM_getResourceText('PDFWORKER'); if (code) L.GlobalWorkerOptions.workerSrc = URL.createObjectURL(new Blob([code], { type: 'text/javascript' })); } catch (e) { /* */ }
      if (!L.GlobalWorkerOptions.workerSrc) L.GlobalWorkerOptions.workerSrc = PDF_WORKER_URL;
    }
    return L;
  }
  async function pdfPages(buf) {
    const L = await pdfLib();
    const doc = await L.getDocument({ data: new Uint8Array(buf) }).promise;
    const pages = [];
    for (let p = 1; p <= doc.numPages; p++) {
      const pg = await doc.getPage(p); const vp = pg.getViewport({ scale: 1 }); const tc = await pg.getTextContent();
      const items = [];
      for (const it of tc.items) {
        if (!it.str) continue;
        const [a, b, c, d, e, f] = it.transform; const size = Math.hypot(a, b) || Math.hypot(c, d) || 1;
        const rot = Math.abs(b) > Math.abs(a) * 0.5;
        if (!rot && !it.str.trim()) continue;
        items.push({ s: rot ? it.str : it.str.trim(), x: e, y: f, w: it.width || 0, top: vp.height - f, size, rot, b });
      }
      pages.push({ H: vp.height, items });
    }
    return pages;
  }
  function splitValueItem(it) { // "137,868 149,407" en un solo item -> tokens con x estimada
    const toks = it.s.split(/\s+/); if (toks.length < 2) return [it];
    const cw = it.w / Math.max(1, it.s.length); let off = 0; const out = [];
    for (const t of toks) { const i0 = it.s.indexOf(t, off); out.push(Object.assign({}, it, { s: t, x: it.x + i0 * cw, w: t.length * cw })); off = i0 + t.length; }
    return out;
  }
  function planFromPdfPages(pages, fname) {
    // 1) encabezado Day/Night
    let hdr = null, hdrPage = 0;
    for (let pi = 0; pi < pages.length && !hdr; pi++) {
      const sh = pages[pi].items.filter(i => !i.rot && /^(day|night)$/i.test(i.s));
      const byTop = {}; sh.forEach(i => { const k = Math.round(i.top / 2); (byTop[k] = byTop[k] || []).push(i); });
      for (const k in byTop) { const g = byTop[k].concat(byTop[+k + 1] || []); if (g.length >= 10) { hdr = g.sort((a, b) => a.x - b.x); hdrPage = pi; break; } }
    }
    if (!hdr) throw new Error('No encontré la fila de turnos (Day / Night) en el PDF.');
    const cx = hdr.map(i => i.x + i.w / 2); const hdrTop = hdr[0].top;
    const P0 = pages[hdrPage].items;
    // 2) fechas, día de semana y semana
    const near = (it, i) => Math.abs(it.x + it.w / 2 - cx[i]) < 8;
    const dateIt = P0.filter(i => !i.rot && i.top < hdrTop && parseDateCell(i.s));
    const dateCells = cx.map((_, i) => { const c = dateIt.filter(it => near(it, i)).sort((a, b) => b.top - a.top)[0]; return c ? parseDateCell(c.s) : null; });
    const dowIt = P0.filter(i => !i.rot && i.top < hdrTop && DOW_ES[i.s.toLowerCase()] != null && near(i, 0));
    const dowFirst = dowIt.length ? DOW_ES[dowIt[0].s.toLowerCase()] : 0;
    const wkIt = P0.find(i => /WK-?\s*\d{1,2}/i.test(i.s));
    const cols = finishCols(hdr.map(i => /^day$/i.test(i.s) ? 'D' : 'N'), dateCells, dowFirst);
    const firstX = cx[0] - 12, lastX = cx[cx.length - 1] + 10;
    // 3) renglones por página
    const rows = {}; let node = CFG.nodes.includes('TLC1') ? 'TLC1' : CFG.nodes[0]; let mode = 'sec', sumNode = null;
    const nodeRe = /^(TLC1|QYY7|[A-Z]{3}\d)\b/;
    const put = (bk, label, vals) => { rows[bk] = rows[bk] || {}; const L = label.replace(/\s+/g, ' ').trim(); if (!rows[bk][L]) rows[bk][L] = vals; };
    pages.forEach((pg, pi) => {
      const up = pg.items.filter(i => !i.rot && (pi !== hdrPage || i.top > hdrTop + 2));
      // secciones (etiquetas rotadas)
      const rot = pg.items.filter(i => i.rot);
      const segs = [];
      const gx = {}; let gk = -1, gxl = -99; rot.slice().sort((a, b) => a.x - b.x).forEach(i => { if (i.x - gxl > 3) gk++; gxl = i.x; (gx[gk] = gx[gk] || []).push(i); });
      for (const k in gx) {
        const g = gx[k].sort((a, b) => (a.b > 0 ? a.y - b.y : b.y - a.y));
        let cur = [];
        const flush = () => { if (!cur.length) return; const txt = cur.map(c => c.s).join(''); const tops = cur.map(c => c.b > 0 ? c.top - c.w / 2 : c.top + c.w / 2); if (txt.trim()) segs.push({ txt, c: avg(tops) }); cur = []; };
        g.forEach((c, i) => { if (i && Math.abs(c.y - g[i - 1].y) > 14 + (g[i - 1].w || 0)) flush(); cur.push(c); }); flush();
      }
      const secName = t => { const m = t.match(/\(\s*([A-Z]{2,4})\s*\)/); return sk(m ? m[1] : t.split('(')[0]); };
      // agrupar líneas
      const its = []; up.forEach(i => { if (i.x + i.w / 2 >= firstX && /\d/.test(i.s) && /\s/.test(i.s)) its.push(...splitValueItem(i)); else its.push(i); });
      its.sort((a, b) => a.top - b.top);
      const lines = [];
      its.forEach(i => { const L = lines[lines.length - 1]; if (L && i.top - L.top <= 2.5) L.it.push(i); else lines.push({ top: i.top, it: [i] }); });
      const parsed = lines.map(L => {
        const lab = L.it.filter(i => i.x + i.w / 2 < firstX).sort((a, b) => a.x - b.x);
        const val = L.it.filter(i => i.x + i.w / 2 >= firstX);
        const big = L.it.find(i => i.size >= 6);
        return { top: L.top, label: lab.map(i => i.s).join(' ').trim(), val, big: big ? L.it.filter(i => i.size >= 6).map(i => i.s).join(' ') : null };
      });
      for (let i = 0; i < parsed.length - 1; i++) { // etiqueta sola + valores solos en la línea siguiente
        const a = parsed[i], b = parsed[i + 1];
        if (a.label && !a.val.length && !b.label && b.val.length && b.top - a.top <= 7) { a.val = b.val; b.skip = true; }
      }
      // bloques (cierran en "Used HC" o en encabezado de nodo)
      let block = [];
      const closeBlock = () => {
        if (!block.length) return;
        const t0 = block[0].top - 4, t1 = block[block.length - 1].top + 4;
        const sg = segs.find(s => s.c >= t0 && s.c <= t1);
        const sec = sg ? secName(sg.txt) : 'general';
        block.forEach(r => { put(r.node + '|' + sec, r.label, r.vals); put(r.node + '|*', r.label, r.vals); });
        block = [];
      };
      for (const r of parsed) {
        if (r.skip) continue;
        if (r.big) {
          if (/^summary/i.test(r.big)) { closeBlock(); mode = 'sum'; continue; }
          if (/alps\s*data/i.test(r.big)) { closeBlock(); mode = 'off'; continue; }
          const m = r.big.match(nodeRe); if (m && mode === 'sec') { closeBlock(); node = m[1]; continue; }
        }
        if (mode === 'off') continue;
        if (/^alps data$/i.test(r.label)) { closeBlock(); mode = 'off'; continue; }
        if (mode === 'sum') { const m = r.label.match(/^Total\s+(TLC1|QYY7|[A-Z]{3}\d)$/); if (m) { sumNode = m[1]; continue; } }
        if (!r.label || !r.val.length) continue;
        const vals = {};
        r.val.forEach(it => {
          const x = it.x + it.w / 2; const v = num(it.s); if (v == null) return;
          if (x > lastX) { vals.TOT = v; return; }
          let bi = 0; cx.forEach((c, i) => { if (Math.abs(c - x) < Math.abs(cx[bi] - x)) bi = i; });
          if (Math.abs(cx[bi] - x) <= 6) { vals[cols[bi].key] = v; return; }
          const j = x < cx[bi] ? bi - 1 : bi; // entre dos columnas -> total del día
          if (j >= 0 && j + 1 < cols.length && cols[j].date === cols[j + 1].date) vals['T_' + cols[j].date] = v;
        });
        if (mode === 'sum') { if (sumNode && /^(total hc|total hours|throughput)$/i.test(r.label)) put(sumNode + '|TOTAL', r.label, vals); continue; }
        block.push({ node, label: r.label, vals, top: r.top });
        if (/^used hc/i.test(r.label)) closeBlock();
      }
      closeBlock();
    });
    return makePlan(cols, wkIt ? +wkIt.s.match(/(\d{1,2})/)[1] : null, rows, fname);
  }
  function makePlan(cols, wk, rows, fname) {
    const dates = [...new Set(cols.map(c => c.date))];
    const ws = iso(weekStart(parseISO(dates[0])));
    if (!wk) wk = amzWeek(parseISO(ws)).wk;
    const year = addDays(parseISO(ws), 6).getFullYear();
    return { wk, year, ws, cols, dates, rows, src: fname, ts: Date.now() };
  }

  /* ---------- Excel / CSV ---------- */
  function planFromAoa(aoa, fname) {
    let hr = -1, cIdx = [];
    for (let r = 0; r < Math.min(aoa.length, 80); r++) {
      const c = []; (aoa[r] || []).forEach((v, i) => { if (/^(day|night)$/i.test(String(v == null ? '' : v).trim())) c.push(i); });
      if (c.length >= 10) { hr = r; cIdx = c; break; }
    }
    if (hr < 0) throw new Error('No encontré la fila de turnos (Day / Night) en el archivo.');
    let dateCells = cIdx.map(() => null), dowFirst = 0, wk = null;
    for (let r = Math.max(0, hr - 6); r < hr; r++) {
      const row = aoa[r] || [];
      const dc = cIdx.map(i => parseDateCell(row[i]));
      if (dc.filter(Boolean).length >= 7) dateCells = dc;
      const d0 = String(row[cIdx[0]] == null ? '' : row[cIdx[0]]).trim().toLowerCase();
      if (DOW_ES[d0] != null) dowFirst = DOW_ES[d0];
      row.forEach(v => { const m = String(v == null ? '' : v).match(/WK-?\s*(\d{1,2})/i); if (m && !wk) wk = +m[1]; });
    }
    const cols = finishCols(cIdx.map(i => /^day$/i.test(String(aoa[hr][i]).trim()) ? 'D' : 'N'), dateCells, dowFirst);
    const f0 = cIdx[0], fl = cIdx[cIdx.length - 1];
    const rows = {}; let node = CFG.nodes.includes('TLC1') ? 'TLC1' : CFG.nodes[0]; let mode = 'sec', sumNode = null, block = [], sec = null;
    const put = (bk, label, vals) => { rows[bk] = rows[bk] || {}; const L = label.replace(/\s+/g, ' ').trim(); if (!rows[bk][L]) rows[bk][L] = vals; };
    const close = () => { const s = sk(sec || 'general'); block.forEach(r => { put(r.node + '|' + s, r.label, r.vals); put(r.node + '|*', r.label, r.vals); }); block = []; sec = null; };
    for (let r = hr + 1; r < aoa.length; r++) {
      const row = aoa[r] || [];
      const txt = []; for (let i = 0; i < f0; i++) { const v = row[i]; if (v != null && String(v).trim() !== '' && num(v) == null) txt.push({ i, s: String(v).trim() }); }
      const label = txt.length ? txt[txt.length - 1].s : '';
      const vals = {}; cIdx.forEach((ci, j) => { const v = num(row[ci]); if (v != null) vals[cols[j].key] = v; });
      for (let ci = f0; ci <= fl + 2; ci++) if (!cIdx.includes(ci)) { const v = num(row[ci]); if (v != null) { if (ci > fl) vals.TOT = v; else { const j = cIdx.findIndex(x => x > ci) - 1; if (j >= 0 && cols[j + 1] && cols[j].date === cols[j + 1].date) vals['T_' + cols[j].date] = v; } } }
      const hasV = Object.keys(vals).length > 0;
      const all = row.map(v => String(v == null ? '' : v).trim()).join(' ');
      if (/^summary$/i.test(label) && !hasV) { close(); mode = 'sum'; continue; }
      if (/alps data/i.test(all) && !hasV) { close(); mode = 'off'; continue; }
      if (mode === 'off') continue;
      const nm = label.match(/^(TLC1|QYY7|[A-Z]{3}\d)\b/);
      if (nm && !hasV && mode === 'sec') { close(); node = nm[1]; continue; }
      if (mode === 'sum') { const m = label.match(/^Total\s+(TLC1|QYY7|[A-Z]{3}\d)$/); if (m) { sumNode = m[1]; continue; } if (sumNode && hasV && /^(total hc|total hours|throughput)$/i.test(label)) put(sumNode + '|TOTAL', label, vals); continue; }
      if (txt.length > 1 && !sec) sec = (txt[0].s.match(/\(\s*([A-Z]{2,4})\s*\)/) || [null, txt[0].s.split('(')[0]])[1];
      if (!label || !hasV) continue;
      block.push({ node, label, vals });
      if (/^used hc/i.test(label)) close();
    }
    close();
    return makePlan(cols, wk, rows, fname);
  }
  async function loadPlanFile(file) {
    const name = file.name; const buf = await file.arrayBuffer();
    let plan;
    if (/\.pdf$/i.test(name)) plan = planFromPdfPages(await pdfPages(buf), name);
    else {
      const X = getXLSX(); if (!X) throw new Error('No se cargó la librería de Excel.');
      const wb = /\.csv$/i.test(name) ? X.read(new TextDecoder().decode(buf), { type: 'string', cellDates: true }) : X.read(buf, { type: 'array', cellDates: true });
      let err;
      for (const sn of wb.SheetNames) { try { plan = planFromAoa(X.utils.sheet_to_json(wb.Sheets[sn], { header: 1, raw: true, defval: null }), name + ' / ' + sn); break; } catch (e) { err = e; } }
      if (!plan) throw err || new Error('Archivo sin datos');
    }
    const found = FLOWS.filter(f => planRow(plan, f, f.planL)).length;
    if (!found) throw new Error('Leí el archivo pero no encontré ninguna de las filas esperadas (Vendor Receipts, Assigned Capacity, Assumed Capacity…).');
    GS.set('WP|' + plan.year + '|' + pad(plan.wk), plan);
    GS.set('wpCur', 'WP|' + plan.year + '|' + pad(plan.wk));
    return plan;
  }
  function planRow(plan, f, labels) {
    const tries = [f.wh + '|' + f.sec];
    for (const bk of tries) {
      const R = plan.rows[bk]; if (!R) continue;
      for (const L of labels) { const key = Object.keys(R).find(x => nn(x) === nn(L)); if (key) return { label: key, vals: R[key] }; }
    }
    return null;
  }
  const planList = () => GS.keys().filter(k => k.startsWith('WP|')).sort().reverse();

  /* ---------- real por turno (usa los mismos snapshots por turno de Tendencias) ---------- */
  const akey = (date, sh) => 'A|' + date + '|' + sh; // registros de la v2.0 (compatibilidad)
  function flowActual(f, date, sh) {
    const s = GS.get(skey(f.wh, 'T' + sh, date));
    if (s && !s.empty) {
      if (f.act.fr) { const n = s.fr && s.fr[f.act.fr]; if (n) return { v: n[1], h: n[0], units: n[3], upto: s.upto }; }
      else {
        const hits = f.act.p.map(k => ({ k, o: s.p && s.p[k] })).filter(x => x.o && (x.o.v || x.o.h));
        const use = f.act.sumAll ? hits : hits.slice(0, 1);
        if (use.length) return { v: sum(use.map(x => x.o.v)), h: sum(use.map(x => x.o.h)), upto: s.upto, parts: use.length > 1 ? use.map(x => procOf(f.wh, x.k).n + ': ' + fInt(x.o.v)).join(' + ') : null };
      }
      if (!f.act.fr || (s.frTried || []).includes(f.act.fr)) return { none: true, upto: s.upto };
    }
    const a = GS.get(akey(date, sh)); const r = a && a.flows && a.flows[f.k];
    return r ? Object.assign({ upto: a.upto }, r) : null;
  }
  const WPS = { busy: false, done: 0, total: 0, flow: null, tab: 'week', insOpen: !!GS.get('wpIns', false) };
  async function fetchPlanActuals(plans, force) {
    if (WPS.busy) return;
    plans = (Array.isArray(plans) ? plans : [plans]).filter(Boolean);
    const now = new Date(); const todo = [];
    for (const plan of plans) for (const c of plan.cols) {
      if (shiftWin(c.date, c.sh).st >= now) continue;
      for (const wh of CFG.nodes) {
        const need = FLOWS.filter(f => f.wh === wh && f.act.fr).map(f => f.act.fr);
        if (!FLOWS.some(f => f.wh === wh)) continue;
        const s = GS.get(skey(wh, 'T' + c.sh, c.date));
        const stale = !s || force || (!s.final && Date.now() - s.ts > 10 * 60e3) || need.some(k => !(s.fr && s.fr[k]) && !(s.frTried || []).includes(k));
        if (stale) todo.push({ wh, date: c.date, sh: c.sh, need });
      }
    }
    Object.assign(WPS, { busy: true, done: 0, total: todo.length }); renderPlan();
    let i = 0, errs = 0;
    const worker = async () => { while (i < todo.length) { const j = todo[i++]; try { await runShiftJob(j.wh, j.date, j.sh, j.need); } catch (e) { errs++; console.warn('[FCT] turno', j, e); } WPS.done++; invalidate(); if (WPS.done % 2 === 0 || WPS.done === WPS.total) renderPlan(); } };
    try { await Promise.all([worker(), worker()]); } finally { WPS.busy = false; invalidate(); renderPlan(); if (errs) toast(errs + ' turno(s) no se pudieron traer; vuelve a intentar.'); }
  }

  /* ---------- cálculo plan vs real ---------- */
  function planCalc(plan) {
    const now = Date.now();
    return FLOWS.filter(f => CFG.nodes.includes(f.wh)).map(f => {
      const pr = planRow(plan, f, f.planL), hr = planRow(plan, f, f.hrsL), rr = planRow(plan, f, f.rateL), hc = planRow(plan, f, f.hcL);
      const cells = plan.cols.map(c => {
        const p = pr ? pr.vals[c.key] : null;
        const r0 = flowActual(f, c.date, c.sh); const r = r0 && !r0.none ? r0 : null;
        const { st, en } = shiftWin(c.date, c.sh);
        const state = st.getTime() > now ? 'fut' : (en.getTime() > now ? 'cur' : 'past');
        const frac = state === 'cur' ? Math.max(0, Math.min(1, (((r0 && r0.upto) || now) - st.getTime()) / (en.getTime() - st.getTime()))) : 1;
        const pExp = p != null ? p * (state === 'cur' ? frac : 1) : null;
        const v = r ? r.v : null;
        return { c, p, pExp, v, h: r ? r.h : null, ph: hr ? hr.vals[c.key] : null, prate: rr ? rr.vals[c.key] : null, hc: hc ? hc.vals[c.key] : null,
          pct: v != null && pExp ? v / pExp * 100 : null, state, frac, parts: r && r.parts, has: !!r0 };
      });
      const el = cells.filter(x => x.state !== 'fut' && x.p != null);
      const accP = sum(el.map(x => x.pExp)), accV = sum(el.filter(x => x.v != null).map(x => x.v));
      const withV = el.filter(x => x.v != null);
      return { f, found: !!pr, label: pr && pr.label, hrsLabel: hr && hr.label, cells, weekP: pr ? sum(plan.cols.map(c => pr.vals[c.key] || 0)) : null,
        accP, accV, accPct: withV.length && accP ? accV / sum(withV.map(x => x.pExp)) * 100 : null, withV,
        accH: sum(withV.map(x => x.h)), accPH: sum(withV.map(x => (x.ph || 0) * (x.state === 'cur' ? x.frac : 1))) };
    });
  }
  const pSem = v => v == null ? '#636366' : v >= CFG.planGreen ? '#30d158' : v >= CFG.planYellow ? '#ff9f0a' : '#ff453a';
  const colLbl = c => DIA[parseISO(c.date).getDay()] + ' ' + parseISO(c.date).getDate() + ' ' + (c.sh === 'D' ? '☀' : '🌙');
  function planInsights(plan, calc) {
    const out = [];
    const started = calc.some(r => r.withV.length);
    if (!started) { out.push({ lvl: 'info', t: plan.cols.some(c => shiftWin(c.date, c.sh).st < new Date()) ? 'Todavía no se ha traído el real de FCLM. Pulsa "⟳ Traer real".' : 'La semana aún no empieza: aquí verás el avance contra el plan turno por turno.' }); }
    for (const r of calc) {
      if (!r.found) { out.push({ lvl: 'warn', t: `${r.f.n}: no encontré su fila en el plan (busqué: ${r.f.planL.join(' / ')}).` }); continue; }
      if (!r.withV.length) continue;
      const u = r.f.u;
      let t = `${r.f.n}: a la fecha van ${fInt(r.accV)} ${u} contra ${fInt(sum(r.withV.map(x => x.pExp)))} planeadas (${f1(r.accPct)}%).`;
      t += r.accPct >= 100 ? ' Va adelante del plan.' : ` Faltan ${fInt(sum(r.withV.map(x => x.pExp)) - r.accV)} ${u} para ir en plan.`;
      out.push({ lvl: r.accPct >= CFG.planGreen ? 'good' : r.accPct >= CFG.planYellow ? 'warn' : 'bad', t });
      const past = r.withV.filter(x => x.state === 'past' && x.pct != null);
      if (past.length >= 2) {
        const lo = past.reduce((a, b) => b.pct < a.pct ? b : a), hi = past.reduce((a, b) => b.pct > a.pct ? b : a);
        out.push({ lvl: 'info', t: `   Mejor turno: ${colLbl(hi.c)} (${f1(hi.pct)}%). Turno más bajo: ${colLbl(lo.c)} (${f1(lo.pct)}%).` });
        const d = avg(past.filter(x => x.c.sh === 'D').map(x => x.pct)), n = avg(past.filter(x => x.c.sh === 'N').map(x => x.pct));
        if (d != null && n != null && Math.abs(d - n) >= 5) out.push({ lvl: 'info', t: `   El turno ${d > n ? 'Día' : 'Noche'} cumple mejor (${f1(Math.max(d, n))}% vs ${f1(Math.min(d, n))}%).` });
      }
      if (r.accH && r.accPH) {
        const rateR = r.accV / r.accH, rateP = sum(r.withV.map(x => x.pExp)) / r.accPH;
        out.push({ lvl: rateR >= rateP ? 'good' : 'bad', t: `   Ritmo: el plan asume ~${fInt(rateP)} ${u}/hora y el real va en ${fInt(rateR)} ${u}/hora; se usaron ${fInt(r.accH)} h contra ${fInt(r.accPH)} h planeadas.` });
      }
      const fut = r.cells.filter(x => x.state !== 'past' && x.p != null);
      if (fut.length && r.weekP) {
        // lo que falta del plan + el atraso (o adelanto) acumulado
        const planRest = sum(fut.map(x => x.p - (x.state === 'cur' ? (x.pExp || 0) : 0)));
        const deficit = sum(r.withV.map(x => x.pExp)) - r.accV;
        const needed = planRest + deficit;
        if (planRest > 0 && needed > 0) out.push({ lvl: needed > planRest * 1.05 ? 'warn' : 'info', t: `   Para cerrar la semana en plan faltan ${fInt(needed)} ${u} en lo que queda (${fut.length} turno(s)): ≈${fInt(needed / fut.length)} por turno vs ${fInt(planRest / fut.length)} planeadas${needed > planRest * 1.05 ? ' — hay que recuperar el atraso' : deficit < 0 ? ' (vas adelantado)' : ''}.` });
      }
    }
    return out;
  }

  /* ---------- panel ---------- */
  let PCH = [];
  function openPlan() {
    const { fresh } = modal('fct-plan', '📋 Plan semanal vs real <small>(PDF / Excel / CSV)</small>');
    renderPlan();
    const k = GS.get('wpCur', null); const plan = k && GS.get(k);
    if (fresh && plan) fetchPlanActuals(plan);
  }
  async function loadPlanFiles(files) {
    const ok = [], bad = [];
    for (const f of files) { try { ok.push(await loadPlanFile(f)); } catch (e) { console.error(e); bad.push(f.name + ': ' + e.message); } }
    if (ok.length) {
      const last = ok.slice().sort((a, b) => a.ws < b.ws ? -1 : 1).pop();
      GS.set('wpCur', 'WP|' + last.year + '|' + pad(last.wk));
      toast(ok.length === 1 ? `Plan WK${ok[0].wk} cargado (${ok[0].dates[0]} a ${ok[0].dates[ok[0].dates.length - 1]})` : `${ok.length} planes cargados: ${ok.map(p => 'WK' + p.wk).join(', ')}`, 6000);
      if (ok.length > 1) WPS.tab = 'hist';
    }
    if (bad.length) toast('No pude leer: ' + bad.join(' · '), 10000);
    renderPlan();
    if (ok.length) fetchPlanActuals(ok);
  }
  function renderPlan() {
    const m = document.getElementById('fct-plan'); if (!m || m.style.display === 'none') return;
    PCH.forEach(c => { try { c.destroy(); } catch (e) { /* */ } }); PCH = [];
    const body = m.querySelector('.fct-body'); const keepScroll = body.scrollTop;
    const list = planList(); let key = GS.get('wpCur', null); if (key && !list.includes(key)) key = list[0] || null;
    const plan = key ? GS.get(key) : null;
    const hist = WPS.tab === 'hist' && list.length;
    const acts = m.querySelector('.fct-acts');
    acts.innerHTML = `<span class="fct-sync">${WPS.busy ? `Trayendo real de FCLM… ${WPS.done}/${WPS.total}` : ''}</span>
      <label class="fct-btn pri">📂 Cargar plan(es)<input type="file" id="wp-file" accept=".pdf,.xlsx,.xls,.xlsm,.csv" multiple hidden></label>
      ${plan ? (hist ? `<button class="fct-btn" id="wp-actall" ${WPS.busy ? 'disabled' : ''}>⟳ Traer real de todas</button><button class="fct-btn" id="wp-xlsh">⬇ Excel</button>`
        : `<button class="fct-btn" id="wp-act" ${WPS.busy ? 'disabled' : ''}>⟳ Traer real</button><button class="fct-btn" id="wp-xls">⬇ Excel</button>`) : ''}`;
    const fi = acts.querySelector('#wp-file');
    fi.onchange = () => { const fs = [...fi.files]; if (fs.length) loadPlanFiles(fs); };
    body.innerHTML = `${WPS.busy ? `<div class="fct-prog"><div style="width:${WPS.total ? Math.round(WPS.done / WPS.total * 100) : 0}%"></div></div>` : ''}
      ${list.length ? `<div class="fct-bar">
        <span class="fct-lb">Vista</span><div class="fct-seg" data-g="tab"><button data-v="week" class="${hist ? '' : 'on'}">Semana</button><button data-v="hist" class="${hist ? 'on' : ''}">Histórico (${list.length})</button></div>
        ${!hist ? `<span class="fct-lb">Semana</span><select id="wp-sel">${list.map(k => { const p = k.split('|'); return `<option value="${k}" ${k === key ? 'selected' : ''}>WK${p[2]} · ${p[1]}</option>`; }).join('')}</select>` : ''}
        <span class="fct-sp"></span>${plan && !hist ? '<button class="fct-btn danger" id="wp-del">🗑 Quitar semana</button>' : ''}</div>` : ''}
      <div id="wp-main" class="fct-main"></div>`;
    body.querySelectorAll('.fct-seg[data-g=tab] button').forEach(b => b.onclick = () => { WPS.tab = b.dataset.v; renderPlan(); });
    const sel = body.querySelector('#wp-sel'); if (sel) sel.onchange = () => { GS.set('wpCur', sel.value); renderPlan(); const p = GS.get(sel.value); if (p) fetchPlanActuals(p); };
    const main = body.querySelector('#wp-main');
    const done = () => { body.scrollTop = keepScroll; };
    if (!plan) {
      main.innerHTML = `<div class="fct-empty fct-drop"><div style="font-size:40px">📄</div><h3>Suelta aquí el plan de la semana</h3><p>El PDF tal cual (ej. "WK 51 Plan.pdf"), o un Excel / CSV con el mismo formato. No hay nada que configurar: se lee solo y se compara contra FCLM por turno. Puedes soltar varios a la vez.</p><br>
        <label class="fct-btn pri">📂 Elegir archivo(s)<input type="file" id="wp-file2" accept=".pdf,.xlsx,.xls,.xlsm,.csv" multiple hidden></label></div>`;
      const dz = main.querySelector('.fct-drop'); const f2 = main.querySelector('#wp-file2');
      f2.onchange = () => { const fs = [...f2.files]; if (fs.length) loadPlanFiles(fs); };
      dz.ondragover = e => { e.preventDefault(); dz.classList.add('on'); }; dz.ondragleave = () => dz.classList.remove('on');
      dz.ondrop = e => { e.preventDefault(); dz.classList.remove('on'); const fs = [...e.dataTransfer.files]; if (fs.length) loadPlanFiles(fs); };
      return done();
    }
    if (hist) {
      acts.querySelector('#wp-actall').onclick = () => fetchPlanActuals(allPlans(), false);
      acts.querySelector('#wp-xlsh').onclick = () => exportPlanExcel(null).catch(e => toast('Error: ' + e.message));
      renderPlanHist(main);
      return done();
    }
    acts.querySelector('#wp-act').onclick = () => fetchPlanActuals(plan, false);
    acts.querySelector('#wp-xls').onclick = () => exportPlanExcel(plan).catch(e => toast('Error: ' + e.message));
    body.querySelector('#wp-del').onclick = () => { if (confirm('¿Quitar el plan WK' + plan.wk + '?')) { GS.del(key); GS.del('wpCur'); renderPlan(); } };

    const calc = planCalc(plan);
    if (!WPS.flow || !calc.find(r => r.f.k === WPS.flow && r.found)) WPS.flow = (calc.find(r => r.found) || calc[0]).f.k;
    const ins = planInsights(plan, calc);
    const d0 = parseISO(plan.dates[0]), d1 = parseISO(plan.dates[plan.dates.length - 1]);
    const kp = calc.filter(r => r.found).map(r => `<div class="fct-kpi" style="border-left-color:${pSem(r.accPct)}"><div class="fct-kn">${esc(r.f.n)}</div>
      <div class="fct-kv" style="color:${pSem(r.accPct)}">${r.accPct == null ? '—' : f1(r.accPct) + '%'}</div>
      <div class="fct-ks">real ${fInt(r.withV.length ? r.accV : null)} / plan ${fInt(r.withV.length ? sum(r.withV.map(x => x.pExp)) : null)} ${r.f.u}</div>
      <div class="fct-ks">plan semana: ${fInt(r.weekP)}</div></div>`).join('');
    const now = new Date();
    const mtx = `<div class="fct-tw"><table class="fct-tbl fct-mtx"><thead><tr><th>Flujo</th>${plan.cols.map(c => `<th class="${shiftWin(c.date, c.sh).st <= now && shiftWin(c.date, c.sh).en > now ? 'cur' : ''}">${colLbl(c)}</th>`).join('')}<th class="sep">Semana</th></tr></thead><tbody>
      ${calc.map(r => `<tr><td class="fct-tn">${esc(r.f.n)}<div class="fct-mut">${r.found ? esc(r.label) : 'no encontrado en el plan'}</div></td>${r.cells.map(x => {
        if (x.p == null && x.v == null) return '<td class="fct-mut">—</td>';
        const tip = `Plan ${fInt(x.p)}${x.state === 'cur' ? ' (esperado a la hora: ' + fInt(x.pExp) + ')' : ''} · Real ${fInt(x.v)}${x.h != null ? ' · ' + f1(x.h) + ' h' : ''}${x.ph != null ? ' (plan ' + f1(x.ph) + ' h)' : ''}${x.parts ? ' · ' + x.parts : ''}`;
        if (x.state === 'fut') return `<td class="fct-fut" title="${esc(tip)}">${fInt(x.p)}</td>`;
        return `<td class="${x.state}" title="${esc(tip)}"><b style="color:${pSem(x.pct)}">${x.pct == null ? (x.has ? 's/d' : '…') : f1(x.pct) + '%'}</b><div class="fct-mut">${fInt(x.v)} / ${fInt(x.pExp)}</div></td>`;
      }).join('')}<td class="sep"><b style="color:${pSem(r.accPct)}">${r.accPct == null ? '—' : f1(r.accPct) + '%'}</b><div class="fct-mut">${fInt(r.weekP)}</div></td></tr>`).join('')}</tbody></table></div>`;
    const hcN = CFG.nodes.map(wh => ({ wh, R: plan.rows[wh + '|TOTAL'] })).filter(x => x.R);
    const hcT = hcN.length ? `<div class="fct-sec" style="margin-top:4px">Staffing planeado (hoja Summary del plan)</div><div class="fct-tw"><table class="fct-tbl"><thead><tr><th></th>${plan.cols.map(c => `<th>${colLbl(c)}</th>`).join('')}</tr></thead><tbody>
      ${hcN.flatMap(x => Object.keys(x.R).map(L => `<tr><td class="fct-tn">${x.wh} · ${esc(L)}</td>${plan.cols.map(c => `<td>${fInt(x.R[L][c.key])}</td>`).join('')}</tr>`)).join('')}</tbody></table></div>` : '';
    const nBad = ins.filter(t => t.lvl === 'bad').length;
    main.innerHTML = `<div class="fct-help"><b>WK${plan.wk}</b> · ${d0.getDate()} ${MES[d0.getMonth()]} – ${d1.getDate()} ${MES[d1.getMonth()]} ${d1.getFullYear()} · ${esc(plan.src)} · verde ≥${CFG.planGreen}% · amarillo ≥${CFG.planYellow}%</div>
      <div class="fct-kpis">${kp}</div>
      <div class="fct-card"><div class="fct-sec">Plan vs real por turno — <select id="wp-flow">${calc.filter(r => r.found).map(r => `<option value="${r.f.k}" ${r.f.k === WPS.flow ? 'selected' : ''}>${esc(r.f.n)}</option>`).join('')}</select></div><div class="fct-cv"><canvas id="wp-c1"></canvas></div></div>
      <div class="fct-sec" style="margin-top:4px">Cumplimiento por turno <span class="fct-mut">(real ÷ plan del turno; el turno en curso se compara contra lo esperado a esta hora)</span></div>${mtx}
      ${hcT}
      ${insButton('wp-insbox', !!WPS.insOpen, nBad)}
      <div id="wp-insbox" class="fct-ins" style="${WPS.insOpen ? '' : 'display:none'}">${insItems(ins)}</div>`;
    const fs = main.querySelector('#wp-flow'); if (fs) fs.onchange = () => { WPS.flow = fs.value; renderPlan(); };
    wireIns(main, 'wp-insbox', () => !!WPS.insOpen, o => { WPS.insOpen = o; GS.set('wpIns', o); });
    const C = getChart(); const r = calc.find(x => x.f.k === WPS.flow);
    if (C && r) {
      const grid = { color: 'rgba(255,255,255,.06)' };
      PCH.push(new C(main.querySelector('#wp-c1'), {
        data: { labels: plan.cols.map(colLbl), datasets: [
          { type: 'bar', label: 'Plan', data: r.cells.map(x => x.p), backgroundColor: 'rgba(255,255,255,.14)', borderRadius: 3, yAxisID: 'y' },
          { type: 'bar', label: 'Real', data: r.cells.map(x => x.v), backgroundColor: r.cells.map(x => hexA(pSem(x.pct), .75)), borderRadius: 3, yAxisID: 'y' },
          { type: 'line', label: '% cumplimiento', data: r.cells.map(x => x.pct), borderColor: '#0a84ff', backgroundColor: '#0a84ff', pointRadius: 3, borderWidth: 2, yAxisID: 'y2', spanGaps: true }] },
        options: { responsive: true, maintainAspectRatio: false, animation: false, interaction: { mode: 'index', intersect: false },
          plugins: { legend: { position: 'bottom', labels: { boxWidth: 10, font: { size: 10.5 } } } },
          scales: { x: { grid }, y: { grid, title: { display: true, text: r.f.u } },
            y2: { position: 'right', ticks: { callback: v => v + '%' }, grid: { display: false }, suggestedMin: 50, suggestedMax: 120 } } },
      }));
    }
    done();
  }

  /* ---------- histórico de cumplimiento entre semanas ---------- */
  const allPlans = () => planList().map(k => GS.get(k)).filter(Boolean).sort((a, b) => a.ws < b.ws ? -1 : 1);
  function planHistCalc() {
    return allPlans().map(p => {
      const calc = planCalc(p);
      const closed = p.cols.every(c => shiftWin(c.date, c.sh).en < new Date());
      const flows = {};
      for (const r of calc) {
        if (!r.found) continue;
        const sh = s => { const x = r.withV.filter(c => c.c.sh === s); const pe = sum(x.map(c => c.pExp)); return pe && x.length ? sum(x.map(c => c.v)) / pe * 100 : null; };
        const el = r.cells.filter(x => x.state !== 'fut' && x.p != null);
        const ph = sum(r.withV.map(x => (x.ph || 0) * (x.state === 'cur' ? x.frac : 1)));
        flows[r.f.k] = { pct: r.accPct, v: r.withV.length ? r.accV : null, p: r.withV.length ? sum(r.withV.map(x => x.pExp)) : null, weekP: r.weekP,
          cov: el.length ? r.withV.length / el.length : 0, d: sh('D'), n: sh('N'), h: r.accH, ph,
          rate: r.accH ? r.accV / r.accH : null, prate: ph ? sum(r.withV.map(x => x.pExp)) / ph : null };
      }
      return { plan: p, wk: p.wk, year: p.year, ws: p.ws, closed, flows };
    });
  }
  function planHistInsights(H) {
    const out = [];
    const withData = H.filter(w => Object.values(w.flows).some(f => f.pct != null));
    if (withData.length < 2) {
      out.push({ lvl: 'info', t: `Hay ${H.length} semana(s) cargada(s) y ${withData.length} con real. Carga más planes (puedes seleccionar varios PDF a la vez) y pulsa "Traer real de todas" para ver tendencias entre semanas.` });
      if (withData.length < 1) return out;
    }
    const ranking = [];
    for (const f of FLOWS.filter(x => CFG.nodes.includes(x.wh))) {
      const pts = withData.map(w => ({ w, f: w.flows[f.k] })).filter(x => x.f && x.f.pct != null);
      if (!pts.length) continue;
      const closed = pts.filter(x => x.w.closed && x.f.cov >= 0.9);
      const base = closed.length ? closed : pts;
      const a = avg(base.map(x => x.f.pct)); ranking.push({ f, a });
      const ok = base.filter(x => x.f.pct >= CFG.planGreen).length;
      let t = `${f.n}: promedio ${f1(a)}% de cumplimiento en ${base.length} semana(s)${closed.length ? ' cerradas' : ''}; en verde ${ok} de ${base.length}.`;
      if (base.length >= 2) {
        const hi = base.reduce((x, y) => y.f.pct > x.f.pct ? y : x), lo = base.reduce((x, y) => y.f.pct < x.f.pct ? y : x);
        t += ` Mejor WK${hi.w.wk} (${f1(hi.f.pct)}%), peor WK${lo.w.wk} (${f1(lo.f.pct)}%).`;
      }
      out.push({ lvl: a >= CFG.planGreen ? 'good' : a >= CFG.planYellow ? 'warn' : 'bad', t });
      if (base.length >= 3) {
        const lr = linreg(base.map(x => x.f.pct));
        if (lr && Math.abs(lr.m) >= 1) out.push({ lvl: lr.m > 0 ? 'good' : 'bad', t: `   Tendencia: ${lr.m > 0 ? 'mejora' : 'empeora'} ~${f1(Math.abs(lr.m))} puntos por semana.` });
        let n = 0; const below = base[base.length - 1].f.pct < CFG.planYellow;
        if (below) { for (let i = base.length - 1; i >= 0 && base[i].f.pct < CFG.planYellow; i--) n++; if (n >= 2) out.push({ lvl: 'bad', t: `   ${n} semanas seguidas abajo del ${CFG.planYellow}%: es un problema recurrente, no de una semana.` }); }
      }
      const dA = avg(base.map(x => x.f.d)), nA = avg(base.map(x => x.f.n));
      if (dA != null && nA != null && Math.abs(dA - nA) >= 5) out.push({ lvl: 'info', t: `   Entre semanas, el turno ${dA > nA ? 'Día' : 'Noche'} cumple mejor (${f1(Math.max(dA, nA))}% vs ${f1(Math.min(dA, nA))}%).` });
      const rr = base.filter(x => x.f.rate && x.f.prate);
      if (rr.length >= 2) {
        const real = sum(rr.map(x => x.f.v)) / sum(rr.map(x => x.f.h)), pl = sum(rr.map(x => x.f.p)) / sum(rr.map(x => x.f.ph));
        const dif = (real / pl - 1) * 100;
        if (Math.abs(dif) >= 7) out.push({ lvl: 'warn', t: `   El plan asume ~${fInt(pl)} ${f.u}/hora, pero el real promedia ${fInt(real)} ${f.u}/hora (${fSign(dif)}%). El rate del plan (TPH/CPLH) parece ${dif > 0 ? 'conservador: se podría planear con menos horas' : 'optimista: se están necesitando más horas de las planeadas'}.` });
      }
    }
    if (ranking.length >= 2) {
      const lo = ranking.reduce((x, y) => y.a < x.a ? y : x);
      if (lo.a < CFG.planGreen) out.push({ lvl: 'info', t: `👉 Foco: ${lo.f.n} es el flujo que menos cumple el plan entre semanas (${f1(lo.a)}%).` });
    }
    return out;
  }
  function planHistRows(H) {
    const rows = [['WK', 'Año', 'Inicio', 'Estado', 'Flujo', 'Nodo', 'Plan a la fecha', 'Real', '% cumplimiento', '% Día', '% Noche', 'Plan semana', 'Cobertura del real %', 'Horas real', 'Horas plan', 'Rate real', 'Rate plan']];
    for (const w of H) for (const f of FLOWS.filter(x => CFG.nodes.includes(x.wh))) {
      const x = w.flows[f.k]; if (!x) continue;
      const r1 = v => v == null ? null : Math.round(v * 10) / 10;
      rows.push(['WK' + w.wk, w.year, w.ws, w.closed ? 'cerrada' : 'en curso', f.n, f.wh, x.p != null ? Math.round(x.p) : null, x.v, r1(x.pct), r1(x.d), r1(x.n), x.weekP, Math.round(x.cov * 100), r1(x.h), r1(x.ph), r1(x.rate), r1(x.prate)]);
    }
    return rows;
  }
  function renderPlanHist(main) {
    const H = planHistCalc();
    const flows = FLOWS.filter(f => CFG.nodes.includes(f.wh) && H.some(w => w.flows[f.k]));
    const ins = planHistInsights(H);
    const tbl = `<div class="fct-tw"><table class="fct-tbl"><thead><tr><th>Semana</th>${flows.map(f => `<th>${esc(f.n)}</th>`).join('')}</tr></thead><tbody>
      ${H.slice().reverse().map(w => `<tr><td class="fct-tn"><b>WK${w.wk}</b> ${w.year}<div class="fct-mut">${esc(w.ws)}${w.closed ? '' : ' · en curso'}</div></td>${flows.map(f => {
        const x = w.flows[f.k]; if (!x) return '<td class="fct-mut">—</td>';
        if (x.pct == null) return '<td class="fct-mut">sin real</td>';
        const tip = `Real ${fInt(x.v)} / plan ${fInt(x.p)} ${f.u} · Día ${x.d == null ? '—' : f1(x.d) + '%'} · Noche ${x.n == null ? '—' : f1(x.n) + '%'} · cobertura ${Math.round(x.cov * 100)}%`;
        return `<td title="${esc(tip)}"><b style="color:${pSem(x.pct)}">${f1(x.pct)}%</b><div class="fct-mut">☀ ${x.d == null ? '—' : f1(x.d)} · 🌙 ${x.n == null ? '—' : f1(x.n)}${x.cov < 0.9 ? ' · ⚠ ' + Math.round(x.cov * 100) + '%' : ''}</div></td>`;
      }).join('')}</tr>`).join('')}</tbody></table></div>`;
    const nBad = ins.filter(t => t.lvl === 'bad').length;
    main.innerHTML = `<div class="fct-card"><div class="fct-sec">% de cumplimiento por semana</div><div class="fct-cv"><canvas id="wp-h1"></canvas></div></div>
      <div class="fct-sec" style="margin-top:4px">Semanas cargadas (${H.length}) <span class="fct-mut">· ☀ turno Día · 🌙 turno Noche · ⚠ faltan turnos con real</span></div>${tbl}
      ${insButton('wp-hinsbox', !!WPS.insOpen, nBad)}
      <div id="wp-hinsbox" class="fct-ins" style="${WPS.insOpen ? '' : 'display:none'}">${insItems(ins)}</div>`;
    wireIns(main, 'wp-hinsbox', () => !!WPS.insOpen, o => { WPS.insOpen = o; GS.set('wpIns', o); });
    const C = getChart();
    if (C && H.length) {
      const grid = { color: 'rgba(255,255,255,.06)' };
      const ds = flows.map((f, i) => ({ label: f.n, data: H.map(w => w.flows[f.k] ? w.flows[f.k].pct : null), borderColor: PALETTE[i % PALETTE.length], backgroundColor: PALETTE[i % PALETTE.length], spanGaps: true, tension: .2, pointRadius: 4, borderWidth: 2 }));
      ds.push({ label: 'Meta ' + CFG.planGreen + '%', data: H.map(() => CFG.planGreen), borderColor: 'rgba(255,255,255,.35)', borderDash: [4, 4], pointRadius: 0, borderWidth: 1 });
      PCH.push(new C(main.querySelector('#wp-h1'), { type: 'line', data: { labels: H.map(w => 'WK' + w.wk + (w.closed ? '' : '*')), datasets: ds },
        options: { responsive: true, maintainAspectRatio: false, animation: false, interaction: { mode: 'index', intersect: false }, plugins: { legend: { position: 'bottom', labels: { boxWidth: 10, font: { size: 10.5 } } }, tooltip: { callbacks: { label: c => c.dataset.label + ': ' + (c.raw == null ? '—' : f1(c.raw) + '%') } } },
          scales: { x: { grid }, y: { grid, ticks: { callback: v => v + '%' }, suggestedMin: 60, suggestedMax: 120 } } } }));
    }
  }

  function planSheetRows(plan) {
    const rows = [['WK', 'Flujo', 'Nodo', 'Fila del plan', 'Fecha', 'Día', 'Turno', 'Plan', 'Esperado a la hora', 'Real', '% cumplimiento', 'Diferencia', 'Horas plan', 'Horas real', 'Rate plan', 'Rate real', 'HC plan', 'Estado', 'Detalle']];
    for (const r of planCalc(plan)) for (const x of r.cells) {
      rows.push(['WK' + plan.wk, r.f.n, r.f.wh, r.label || '', x.c.date, DIA_L[parseISO(x.c.date).getDay()], x.c.sh === 'D' ? 'Día' : 'Noche', x.p, x.state === 'cur' ? Math.round(x.pExp) : x.pExp,
        x.v, x.pct != null ? Math.round(x.pct * 10) / 10 : null, x.v != null && x.pExp != null ? Math.round(x.v - x.pExp) : null, x.ph, x.h != null ? Math.round(x.h * 10) / 10 : null,
        x.prate, x.v != null && x.h ? Math.round(x.v / x.h * 10) / 10 : null, x.hc, { past: 'cerrado', cur: 'en curso', fut: 'futuro' }[x.state], x.parts || '']);
    }
    return rows;
  }
  async function exportPlanExcel(plan) {
    const X = getXLSX(); if (!X) throw new Error('No se cargó la librería de Excel');
    const wb = X.utils.book_new();
    const H = planHistCalc();
    if (plan) {
      const ins = planInsights(plan, planCalc(plan));
      X.utils.book_append_sheet(wb, X.utils.aoa_to_sheet([['Plan semanal WK' + plan.wk + ' vs real'], ['Archivo', plan.src], ['Generado', new Date().toLocaleString('es-MX', { hourCycle: 'h23' })], [], ['Lectura']].concat(ins.map(t => [t.t.trim()]))), 'Lectura');
      X.utils.book_append_sheet(wb, X.utils.aoa_to_sheet(planSheetRows(plan)), 'Plan vs Real');
      const raw = [['Bloque', 'Fila'].concat(plan.cols.map(c => c.date + ' ' + c.sh))];
      for (const bk in plan.rows) if (!bk.endsWith('|*')) for (const L in plan.rows[bk]) raw.push([bk, L].concat(plan.cols.map(c => plan.rows[bk][L][c.key] != null ? plan.rows[bk][L][c.key] : null)));
      X.utils.book_append_sheet(wb, X.utils.aoa_to_sheet(raw), 'Plan leído');
    }
    if (H.length) {
      X.utils.book_append_sheet(wb, X.utils.aoa_to_sheet([['Histórico de cumplimiento del plan'], ['Semanas', H.map(w => 'WK' + w.wk).join(', ')], [], ['Lectura']].concat(planHistInsights(H).map(t => [t.t.trim()]))), 'Lectura histórico');
      X.utils.book_append_sheet(wb, X.utils.aoa_to_sheet(planHistRows(H)), 'Histórico plan');
    }
    xlsxDownload(X, wb, (plan ? 'Plan_WK' + plan.wk : 'Plan_historico') + '_vs_real_' + iso(new Date()) + '.xlsx');
  }
  function xlsxDownload(X, wb, name) {
    const out = X.write(wb, { bookType: 'xlsx', type: 'array' });
    download(new Blob([out], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), name);
  }

  /* ----------------------------- Excel de tendencias ----------------------------- */
  async function exportExcel() {
    const X = getXLSX(); if (!X) throw new Error('No se cargó la librería de Excel');
    const wb = X.utils.book_new(); const M = METRICS[ST.metric];
    const res = [['FCLM Tendencias v' + VER], ['Generado', new Date().toLocaleString('es-MX')], ['Vista', { M: 'Mensual', W: 'Semanal', D: 'Diario' }[ST.span]], ['Métrica', M.n + ' — ' + M.d], ['Rango', ST.from + ' a ' + ST.to], [], ['Lectura de los datos']];
    for (const s of selList()) { res.push([s.wh + ' · ' + s.pr.n]); insightsFor(s.wh, ST.span, s.k, ST.metric, ST.from, ST.to).forEach(t => res.push(['', t.t])); if (ST.span === 'D') insightsShift(s.wh, s.k, ST.metric, ST.from, ST.to).forEach(t => res.push(['', '[Turnos] ' + t.t.trim()])); }
    res.push([], ['Horas ganadas (+) / perdidas (−) en el rango']);
    rankingDH(ST.span, ST.from, ST.to).forEach(r => res.push([r.wh + ' · ' + r.n, Math.round(r.tot), r.pct != null ? Math.round(r.pct * 10) / 10 : null]));
    const wsR = X.utils.aoa_to_sheet(res); wsR['!cols'] = [{ wch: 38 }, { wch: 120 }]; X.utils.book_append_sheet(wb, wsR, 'Resumen');
    const S = allSnaps();
    const head = ['Nodo', 'Grupo', 'Proceso', 'Periodo', 'Inicio', 'Final', 'Volumen', 'Horas', 'Rate', 'Plan rate', '% to Plan', 'Horas ganadas(+)/perdidas(−)', 'Rate vs año pasado %', 'JPH/UPH (FR)', 'JPH vs meta %', 'Densidad', 'Cajas/jobs (FR)', 'Δ % to Plan vs anterior', 'Nombre en FCLM', 'Cuadrante'];
    const trend = [['Nodo', 'Proceso', 'Vista', 'Periodos', 'Prom. % to Plan', 'Último % to Plan', 'Pendiente % por periodo', 'Horas ganadas/perdidas total', 'Volumen total']];
    for (const [sp, nm] of [['M', 'Mensual'], ['W', 'Semanal'], ['D', 'Diario'], ['TD', 'Turno Día'], ['TN', 'Turno Noche'], ['TX', 'Fuera de turno']]) {
      const rows = [head];
      for (const wh of CFG.nodes) for (const pr of NODES[wh].procs) {
        const sn = Object.values(S).filter(s => s.wh === wh && s.span === sp).sort((a, b) => a.start < b.start ? -1 : 1);
        let prev = null; const pcts = [];
        for (const s of sn) {
          const g = m => { const v = mval(s, pr.k, m); return v == null ? null : Math.round(v * 100) / 100; };
          const pc = g('pct'); pcts.push(pc);
          if (!(s.p && s.p[pr.k]) && !(s.fr && s.fr[pr.k])) continue;
          rows.push([wh, GROUPS[pr.g], pr.n, pLabel(sp, s.start), s.start, s.final ? 'sí' : 'en curso', g('v'), g('h'), g('r'), g('pl'), pc, g('dh'), g('yoy'), g('jph'), g('jphPct'), g('den'), g('cases'), pc != null && prev != null ? Math.round((pc - prev) * 100) / 100 : null, (s.p[pr.k] && s.p[pr.k].al) || '', sp[0] === 'T' ? quadOf(s.start, sp[1]) : '']);
          if (pc != null) prev = pc;
        }
        const got = pcts.filter(v => v != null);
        if (got.length) { const lr = linreg(pcts); trend.push([wh, pr.n, nm, got.length, Math.round(avg(got) * 10) / 10, got[got.length - 1], lr ? Math.round(lr.m * 100) / 100 : null, Math.round(sum(sn.map(s => mval(s, pr.k, 'dh') || 0))), Math.round(sum(sn.map(s => mval(s, pr.k, 'v') || 0)))]); }
      }
      X.utils.book_append_sheet(wb, X.utils.aoa_to_sheet(rows), nm);
    }
    X.utils.book_append_sheet(wb, X.utils.aoa_to_sheet(trend), 'Tendencias');
    const vw = [['Proceso', 'Periodo', 'Inicio', M.n]];
    for (const s of selList()) series(s.wh, ST.span, s.k, ST.metric, ST.from, ST.to).forEach(p => vw.push([s.wh + ' · ' + s.pr.n, pLabel(ST.span, p.start), p.start, p.val]));
    X.utils.book_append_sheet(wb, X.utils.aoa_to_sheet(vw), 'Vista actual');
    const pk = GS.get('wpCur', null); const plan = pk && GS.get(pk);
    if (plan) X.utils.book_append_sheet(wb, X.utils.aoa_to_sheet(planSheetRows(plan)), 'Plan WK' + plan.wk);
    const HP = planHistCalc(); if (HP.length > 1) X.utils.book_append_sheet(wb, X.utils.aoa_to_sheet(planHistRows(HP)), 'Histórico plan');
    xlsxDownload(X, wb, 'FCLM_Tendencias_' + iso(new Date()) + '.xlsx');
  }

  /* ----------------------------- estilos y arranque ----------------------------- */
  const CSS = `
  .fct-fab{position:fixed;left:18px;z-index:2147483000;width:46px;height:46px;border-radius:50%;background:rgba(0,0,0,.9);color:#fff;display:flex;align-items:center;justify-content:center;font-size:20px;cursor:pointer;box-shadow:0 6px 20px rgba(0,0,0,.4);border:1px solid rgba(255,255,255,.15);transition:transform .15s ease;user-select:none;padding:0}
  .fct-fab:hover{transform:scale(1.1)}
  .fct-fab .dot{position:absolute;top:-2px;right:-2px;width:10px;height:10px;border-radius:50%;background:#0a84ff;display:none}.fct-fab.busy .dot{display:block;animation:fctp 1s infinite}
  @keyframes fctp{50%{opacity:.25}}
  .fct-ov{position:fixed;inset:0;z-index:2147483001;background:rgba(0,0,0,.6);display:flex;font:12px/1.4 -apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,sans-serif;color:#f5f5f7}
  .fct-ov *{box-sizing:border-box}
  .fct-win{margin:2vh auto;width:min(1500px,97vw);height:96vh;background:#111114;border-radius:16px;border:1px solid rgba(255,255,255,.1);display:flex;flex-direction:column;overflow:hidden;position:relative}
  #fct-glo .fct-win,#fct-set .fct-win{width:min(760px,94vw);height:auto;max-height:90vh;margin:5vh auto auto}
  .fct-hd{display:flex;align-items:center;gap:10px;padding:10px 16px;border-bottom:1px solid rgba(255,255,255,.08)}
  .fct-hd>b{font-size:14px;white-space:nowrap}.fct-hd small{color:#636366;font-size:10px;font-weight:400;margin-left:4px}
  .fct-acts{margin-left:auto;display:flex;gap:8px;align-items:center;flex-wrap:wrap;justify-content:flex-end}.fct-sync{color:#8e8e93;font-size:11px;margin-right:4px}
  .fct-x{background:rgba(255,255,255,.09);border:none;color:#f5f5f7;border-radius:980px;padding:6px 12px;font:600 11px -apple-system,'Segoe UI',sans-serif;cursor:pointer}.fct-x:hover{background:#ff453a}
  .fct-body{flex:1;overflow:auto;padding:12px 16px;display:flex;flex-direction:column;gap:12px}
  .fct-main{display:flex;flex-direction:column;gap:12px}
  .fct-bar{display:flex;flex-wrap:wrap;gap:8px;align-items:center}.fct-sp{flex:1}
  .fct-lb{color:#8e8e93;font-size:10px;font-weight:600;text-transform:uppercase;letter-spacing:.5px;margin-left:6px}.fct-bar .fct-lb:first-child{margin-left:0}
  .fct-chk{color:#d1d1d6;font-size:11px;display:flex;gap:4px;align-items:center;margin-left:6px}
  .fct-seg{display:inline-flex;background:rgba(255,255,255,.07);border-radius:980px;padding:2px}
  .fct-seg button{background:transparent;border:none;color:#d1d1d6;padding:5px 12px;border-radius:980px;font:600 11px -apple-system,'Segoe UI',sans-serif;cursor:pointer}
  .fct-seg button.on{background:#0a84ff;color:#fff}
  .fct-ov select,.fct-ov input[type=date],.fct-ov input[type=number]{background:#1c1c1f;color:#f5f5f7;border:1px solid rgba(255,255,255,.15);border-radius:8px;padding:4px 8px;font-size:11px;color-scheme:dark}
  .fct-ov input[type=number]{width:72px}
  .fct-btn{background:rgba(255,255,255,.09);color:#f5f5f7;border:none;border-radius:980px;padding:6px 12px;font:600 11px -apple-system,'Segoe UI',sans-serif;cursor:pointer;white-space:nowrap;display:inline-block}
  .fct-btn:hover{background:#0a84ff}.fct-btn.pri{background:#0a84ff}.fct-btn.pri:hover{background:#409cff}.fct-btn.danger:hover{background:#ff453a}.fct-btn[disabled]{opacity:.5;cursor:default}
  .fct-chips{display:flex;flex-direction:column;gap:4px}
  .fct-chg{display:flex;flex-wrap:wrap;gap:5px;align-items:center}
  .fct-chl{color:#8e8e93;font-size:10px;font-weight:600;width:120px;text-transform:uppercase}
  .fct-chip{padding:3px 10px;border-radius:980px;background:rgba(255,255,255,.06);border:1px solid rgba(255,255,255,.1);color:#aeaeb2;cursor:pointer;font-size:11px}
  .fct-chip.on{background:rgba(10,132,255,.25);border-color:#0a84ff;color:#fff}
  .fct-kpis{display:grid;grid-template-columns:repeat(auto-fill,minmax(210px,1fr));gap:8px}
  .fct-kpi{background:rgba(255,255,255,.05);border:1px solid rgba(255,255,255,.08);border-left:3px solid #0a84ff;border-radius:12px;padding:8px 10px}
  .fct-kn{color:#aeaeb2;font-size:11px;font-weight:600;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
  .fct-kv{font-size:20px;font-weight:700;margin:2px 0}.fct-ks{font-size:10.5px;color:#8e8e93}
  .fct-grid2{display:grid;grid-template-columns:3fr 2fr;gap:10px;min-height:340px}@media(max-width:1000px){.fct-grid2{grid-template-columns:1fr}}
  .fct-card{background:rgba(255,255,255,.04);border:1px solid rgba(255,255,255,.08);border-radius:12px;padding:10px;display:flex;flex-direction:column;min-width:0}
  .fct-sec{margin:0 0 6px;font-size:12px;color:#d1d1d6;font-weight:600}
  .fct-cv{position:relative;flex:1;min-height:300px}
  .fct-tw{overflow:auto;max-height:420px;border-radius:12px;border:1px solid rgba(255,255,255,.08)}
  .fct-tbl{border-collapse:collapse;width:100%;font-size:11px}
  .fct-tbl th,.fct-tbl td{padding:5px 8px;border-bottom:1px solid rgba(255,255,255,.06);text-align:right;white-space:nowrap}
  .fct-tbl th{position:sticky;top:0;background:#1c1c1f;color:#8e8e93;font-weight:600;z-index:1}
  .fct-tbl td:first-child,.fct-tbl th:first-child{text-align:left;position:sticky;left:0;background:#151518;z-index:2}
  .fct-tbl th:first-child{z-index:3;background:#1c1c1f}
  .fct-tbl tr:hover td{background:rgba(255,255,255,.04)}
  .fct-tbl .sep{border-left:1px solid rgba(255,255,255,.15)}
  .fct-tn i{display:inline-block;width:8px;height:8px;border-radius:50%;margin-right:6px}
  .fct-glo td{text-align:left!important;white-space:normal!important;vertical-align:top;position:static!important}.fct-glo td:first-child{width:32%}
  .fct-insw{display:flex;justify-content:center;margin-top:2px}
  .fct-insbtn{background:rgba(255,255,255,.06);border:1px solid rgba(255,255,255,.12);color:#f5f5f7;border-radius:980px;padding:8px 18px;font:600 12px -apple-system,'Segoe UI',sans-serif;cursor:pointer}
  .fct-insbtn:hover,.fct-insbtn.on{background:rgba(10,132,255,.22);border-color:#0a84ff}
  .fct-badge{background:#ff453a;color:#fff;border-radius:980px;padding:1px 7px;font-size:10px;margin-left:6px}.fct-car{color:#8e8e93;margin-left:4px}
  .fct-ins{background:rgba(255,255,255,.03);border:1px solid rgba(255,255,255,.08);border-radius:12px;padding:10px 14px}
  .fct-insmeta{color:#c7c7cc;margin-bottom:8px;padding-bottom:8px;border-bottom:1px solid rgba(255,255,255,.06)}
  .fct-insg{margin:6px 0}.fct-insh{font-weight:600;margin-bottom:2px;font-size:12px}
  .fct-in{display:flex;gap:8px;align-items:flex-start;padding:2px 0;white-space:pre-wrap;color:#d1d1d6}.fct-in i{flex:0 0 8px;height:8px;border-radius:50%;margin-top:5px}
  .fct-ins a,.fct-warn a{color:#64d2ff}
  .fct-note{color:#8e8e93;font-size:10.5px}.fct-help{color:#aeaeb2;font-size:11px}
  .fct-mtx td.cur,.fct-mtx th.cur{outline:2px solid #0a84ff;outline-offset:-2px}.fct-mtx td.fct-fut{color:#636366;font-style:italic}.fct-mtx .fct-mut{font-size:10px}
  .fct-mut{color:#636366}
  .fct-empty{padding:40px;text-align:center;color:#8e8e93;font-size:13px}.fct-empty h3{color:#f5f5f7;margin:8px 0}.fct-empty p{max-width:680px;margin:8px auto}
  .fct-drop{border:2px dashed rgba(255,255,255,.15);border-radius:14px}.fct-drop.on{border-color:#0a84ff;background:rgba(10,132,255,.08)}
  .fct-prog{height:4px;background:rgba(255,255,255,.08);border-radius:3px;overflow:hidden;flex:0 0 4px}.fct-prog div{height:100%;background:#0a84ff;transition:width .3s}
  .fct-warn{background:rgba(255,159,10,.1);border:1px solid rgba(255,159,10,.35);color:#ffd60a;border-radius:10px;padding:7px 12px;font-size:11px}
  .fct-form{display:flex;flex-direction:column;gap:8px}.fct-form label{color:#d1d1d6;font-size:11.5px}.fct-row{display:flex;flex-wrap:wrap;gap:8px;margin-top:8px}
  .fct-toast{position:fixed;left:76px;bottom:24px;z-index:2147483002;background:#1c1c1f;color:#f5f5f7;border:1px solid rgba(255,255,255,.12);border-radius:12px;padding:9px 14px;font:12px -apple-system,'Segoe UI',sans-serif;max-width:460px;box-shadow:0 6px 20px rgba(0,0,0,.4)}`;

  function boot() {
    if (document.getElementById('fct2-t')) return;
    const st = document.createElement('style'); st.textContent = CSS; document.head.appendChild(st);
    const bt = h('button', { id: 'fct2-t', class: 'fct-fab', title: 'FCLM Tendencias', style: 'bottom:18px' }, '📈<span class="dot"></span>');
    const bp = h('button', { id: 'fct2-p', class: 'fct-fab', title: 'Plan semanal vs real', style: 'bottom:72px' }, '📋');
    bt.onclick = openTrends; bp.onclick = openPlan;
    document.body.appendChild(bt); document.body.appendChild(bp);
    onSync(end => {
      bt.classList.toggle('busy', SYNC.running);
      bt.title = SYNC.running ? `Sincronizando ${SYNC.done}/${SYNC.total}` : 'FCLM Tendencias';
      if (end && SYNC.total) toast(`Sincronización terminada: ${SYNC.done - SYNC.err} periodos OK${SYNC.err ? ', ' + SYNC.err + ' con error (se reintentan en la próxima)' : ''}.`);
      if (end && SYNC.errors.length) console.warn('[FCT] errores', SYNC.errors);
    });
    const tick = () => { if (CFG.autoSync && !SYNC.running && Date.now() - GS.get('lastSync', 0) > CFG.syncHours * 3600e3) sync(); };
    setTimeout(tick, 8000); setInterval(tick, 30 * 60e3);
  }
  // exposición mínima para pruebas desde la consola
  W.__FCT2__ = { VER, parsePPR, parseCSV, parseFRTotal, planFromPdfPages, planFromAoa, pdfPages, planCalc, planInsights, insightsFor, series, sync, runShiftJob, flowActual, loadPlanFile, FLOWS, NODES, insightsShift, quadStats, quadOf, shiftWin, planHistCalc, planHistInsights, planHistRows, rankingDH, insightsNodes, selList, invalidate, planJobs, _ui: { renderTrends, renderPlan, renderPlanHist, ST, WPS } };
  if (document.body) boot(); else window.addEventListener('DOMContentLoaded', boot);
})();
