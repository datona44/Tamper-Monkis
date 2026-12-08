// ==UserScript==
// @name         FCLM TOT - Tiempo muerto por AA (TLC1) + Batch ToT
// @namespace    datona44
// @version      0.5.0
// @description  Reporte Time On Task: AA con tiempo muerto ordenados de mayor a menor, TOT real leído de cada Card Time, detección de transfers (TLC1→QYY7) y posibles transfers faltantes, y panel flotante (arrastrable, minimizable) con la Card Time del AA donde corre el Batch ToT.
// @author       Daniel Villavicencio (datonat)
// @match        https://fclm-portal.amazon.com/reports/timeOnTask*
// @homepageURL  https://github.com/datona44/Tamper-Monkis
// @supportURL   https://github.com/datona44/Tamper-Monkis/issues
// @updateURL    https://raw.githubusercontent.com/datona44/Tamper-Monkis/main/FCLM_TOT_Tiempo_Muerto.user.js
// @downloadURL  https://raw.githubusercontent.com/datona44/Tamper-Monkis/main/FCLM_TOT_Tiempo_Muerto.user.js
// @grant        none
// ==/UserScript==

(function () {
  'use strict';

  const VERSION = '0.5.0';
  const REPO = 'https://github.com/datona44/Tamper-Monkis';
  const STORE = 'fclmTotPanel_v1';
  const SCAN_CONCURRENCY = 4;
  const ADJ_MIN = 2;            // minutos de tolerancia para "pegado" a una transfer
  const SITE = new URLSearchParams(location.search).get('warehouseId') || 'TLC1';

  const toNum = (s) => parseFloat(String(s).replace(',', '.')) || 0;
  const fmtMin = (m) => Math.round(m) + ' min';
  const clamp = (v, a, b) => Math.max(a, Math.min(b, v));
  const hhmm = (ms) => { if (!ms) return '--:--'; const d = new Date(ms); return String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0'); };
  const esc = (s) => String(s).replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

  const STATUS = {
    pendiente: { label: 'Pendiente', cls: 'ftt-b-pend' },
    revisado:  { label: 'Revisado',  cls: 'ftt-b-rev'  },
    editado:   { label: 'Editado',   cls: 'ftt-b-edit' },
    resuelto:  { label: 'Sin TOT',   cls: 'ftt-b-ok'   }
  };

  function loadPS() { try { return JSON.parse(localStorage.getItem(STORE) || '{}'); } catch (e) { return {}; } }
  function savePS(p) { try { localStorage.setItem(STORE, JSON.stringify(Object.assign(loadPS(), p))); } catch (e) {} }

  // ---- Estilos -------------------------------------------------------------
  const css = `
  .ftt-bar{font-family:"Amazon Ember",Arial,sans-serif;background:#fff;border:1px solid #d5d5d5;border-radius:8px;margin:10px 0;box-shadow:0 2px 6px rgba(0,0,0,.06);overflow:hidden}
  .ftt-bar-hdr{background:#232f3e;color:#fff;padding:8px 14px;display:flex;align-items:center;gap:10px;font-size:13px;font-weight:600}
  .ftt-bar-hdr .ftt-dot{width:8px;height:8px;border-radius:50%;background:#ff9900}
  .ftt-bar-hdr a{color:#ffb74d;font-weight:400;font-size:11px;text-decoration:none;margin-left:auto}
  .ftt-bar-hdr a:hover{text-decoration:underline}
  .ftt-bar-body{display:flex;flex-wrap:wrap;gap:8px;align-items:center;padding:10px 14px}
  .ftt-chip{background:#f3f4f6;border-radius:14px;padding:4px 12px;font-size:12px;color:#333}
  .ftt-chip b{color:#232f3e}
  .ftt-chip-o b{color:#e65100}.ftt-chip-g b{color:#2e7d32}.ftt-chip-b b{color:#1565c0}.ftt-chip-p b{color:#6a1b9a}.ftt-chip-r b{color:#c62828}
  .ftt-chip-scan{background:#fff8e1;color:#8d6e00}
  .ftt-sp{flex:1}
  .ftt-in,.ftt-sel{padding:5px 9px;border:1px solid #ccc;border-radius:4px;font-size:12px;font-family:inherit}
  .ftt-in:focus,.ftt-sel:focus{outline:none;border-color:#0073bb;box-shadow:0 0 0 2px rgba(0,115,187,.15)}
  .ftt-btn{padding:4px 10px;border:1px solid #ccc;border-radius:4px;background:#fff;cursor:pointer;font-size:12px;font-family:inherit}
  .ftt-btn:hover{background:#f0f0f0}
  .ftt-btn-p{background:#ff9900;border-color:#ff9900;color:#232f3e;font-weight:600}
  .ftt-btn-p:hover{background:#ec8a00}
  .ftt-badge{display:inline-block;font-size:10px;font-weight:700;padding:2px 8px;border-radius:10px;letter-spacing:.2px;white-space:nowrap}
  .ftt-b-pend{background:#fff3e0;color:#e65100}
  .ftt-b-rev{background:#eceff1;color:#455a64}
  .ftt-b-edit{background:#e3f2fd;color:#1565c0}
  .ftt-b-ok{background:#e8f5e9;color:#2e7d32}
  .ftt-b-tr{background:#f3e5f5;color:#6a1b9a}
  .ftt-b-miss{background:#ffebee;color:#c62828;border:1px solid #ef9a9a}
  .ftt-info{display:flex;flex-direction:column;gap:3px}
  .ftt-last{font-size:10px;color:#777;white-space:nowrap;max-width:260px;overflow:hidden;text-overflow:ellipsis}
  .ftt-min{font-weight:700;color:#e65100;white-space:nowrap}
  .ftt-min-ok{color:#2e7d32}
  .ftt-est{font-weight:400;color:#999;font-size:10px;margin-left:2px}
  .ftt-edit-btn{background:#232f3e;color:#fff;border:none;border-radius:4px;padding:3px 10px;cursor:pointer;font-size:12px}
  .ftt-edit-btn:hover{background:#37475a}
  tr.ftt-current td{background:#fff8e1 !important;box-shadow:inset 3px 0 0 #ff9900}
  .ftt-panel{position:fixed;z-index:99999;background:#fff;border:1px solid #555;border-radius:8px;box-shadow:0 8px 24px rgba(0,0,0,.35);display:flex;flex-direction:column;overflow:hidden;resize:both;min-width:380px;min-height:44px;font-family:"Amazon Ember",Arial,sans-serif}
  .ftt-panel.ftt-min-state{resize:none;height:auto !important}
  .ftt-p-hdr{background:#232f3e;color:#fff;padding:7px 10px;display:flex;align-items:center;gap:8px;font-size:12px;cursor:move;user-select:none;flex-shrink:0}
  .ftt-p-title{font-weight:700;font-size:13px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:240px}
  .ftt-p-live{flex:1;opacity:.92;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
  .ftt-p-live b{color:#ffb74d}
  .ftt-p-live .ftt-p-tr{color:#ce93d8;font-weight:700}
  .ftt-p-live .ftt-p-miss{color:#ff8a80;font-weight:700}
  .ftt-p-btn{background:none;border:1px solid rgba(255,255,255,.35);color:#fff;border-radius:4px;padding:2px 8px;cursor:pointer;font-size:12px;flex-shrink:0}
  .ftt-p-btn:hover{border-color:#ff9900;color:#ff9900}
  .ftt-p-btn-p{background:#ff9900;border-color:#ff9900;color:#232f3e;font-weight:700}
  .ftt-p-btn-p:hover{background:#ec8a00;color:#232f3e}
  .ftt-p-body{flex:1;display:flex;min-height:0}
  .ftt-p-body iframe{border:0;width:100%;height:100%}
  .ftt-min-state .ftt-p-body{display:none}
  `;
  const st = document.createElement('style'); st.textContent = css; document.head.appendChild(st);

  // ---- Estado --------------------------------------------------------------
  let rows = [];
  let viewMode = 'tm';
  let query = '';
  let ui = {};
  let panel = null, frame = null, live = null, pollTimer = null, current = null, minimized = false;
  let scan = { queue: [], active: 0, done: 0, total: 0 };

  // ---- Lectura de la Card Time (fetch en segundo plano) -------------------
  function reportYear(url) {
    const m = /startTime=(\d{4})-(\d{2})/.exec(decodeURIComponent(url));
    return m ? { y: +m[1], mo: +m[2] } : { y: new Date().getFullYear(), mo: new Date().getMonth() + 1 };
  }
  function parseTime(txt, ref) {
    const m = /(\d{2})\/(\d{2})-(\d{2}):(\d{2}):(\d{2})/.exec(String(txt || ''));
    if (!m) return null;
    let y = ref.y;
    if (ref.mo === 12 && +m[1] === 1) y++;        // cruce de año
    if (ref.mo === 1 && +m[1] === 12) y--;
    return new Date(y, +m[1] - 1, +m[2], +m[3], +m[4], +m[5]).getTime();
  }

  function parseCard(html, url) {
    const ref = reportYear(url);
    // Duración de la Card ("MM:SS" o "H:MM:SS"), recortada a la ventana del reporte
    const parseDur = (txt) => {
      const p = String(txt || '').trim().split(':').map(Number);
      if (p.some(isNaN) || !p.length) return null;
      if (p.length === 3) return p[0] * 60 + p[1] + p[2] / 60;
      if (p.length === 2) return p[0] + p[1] / 60;
      return null;
    };
    const d = new DOMParser().parseFromString(html, 'text/html');
    const segs = [...d.querySelectorAll('tr.function-seg, tr.transfer-seg')];
    let totMin = 0;
    const tots = [], transfers = [], edits = [];
    segs.forEach((tr) => {
      const c = tr.cells;
      if (!c || c.length < 3) return;
      const label = c[0].textContent.replace(/\s+/g, ' ').trim();
      const s = parseTime(c[1].textContent, ref);
      const e = parseTime(c[2].textContent, ref) || Date.now();
      if (!s) return;
      const cls = tr.className;
      if (cls.includes('timeOffTask')) {
        const dur = c[3] ? parseDur(c[3].textContent) : null;
        const m = dur !== null ? dur : Math.max(0, (e - s) / 60000);
        totMin += m; tots.push({ s, e, m });
      } else if (cls.includes('transfer-seg')) {
        const mm = /Transfer\s+(In|Out)\s*\(?\s*([A-Z0-9]{4})?/i.exec(label);
        const dir = mm ? mm[1].toLowerCase() : 'out';
        const other = mm && mm[2] ? mm[2].toUpperCase() : '?';
        transfers.push({ type: 'transfer', dir, from: dir === 'in' ? other : SITE, to: dir === 'in' ? SITE : other, s, e });
      } else if (cls.includes('edited')) {
        edits.push({ type: 'edit', label, s, e });
      }
    });

    const all = transfers.concat(edits).sort((a, b) => a.e - b.e);
    const last = all.length ? all[all.length - 1] : null;

    // Posible transfer faltante: la última edición ANTES del TOT fue una transfer de salida
    // (p. ej. transferido a QYY7 el turno anterior y hoy tiene TOT sin transferir),
    // o el TOT termina justo donde empieza una transfer de salida.
    let missing = null;
    if (transfers.some((t) => t.dir === 'out') && tots.length) {
      const tol = ADJ_MIN * 60000;
      for (const t of tots) {
        const before = all.filter((x) => x.e <= t.s + tol);
        const prev = before.length ? before[before.length - 1] : null;
        const nextOut = transfers.find((x) => x.dir === 'out' && Math.abs(t.e - x.s) <= tol);
        const src = (prev && prev.type === 'transfer' && prev.dir === 'out') ? prev : nextOut;
        if (src) { missing = { to: src.to, s: t.s, e: t.e, m: t.m }; break; }
      }
    }
    return { totMin, tots, transfers, last, missing };
  }

  function enqueueScan(list, front) {
    list.forEach((r) => {
      if (!r.url || r.scanState === 'queued' || r.scanState === 'loading') return;
      r.scanState = 'queued';
      if (front) scan.queue.unshift(r); else scan.queue.push(r);
      scan.total++;
    });
    pumpScan();
    render();
  }

  function pumpScan() {
    while (scan.active < SCAN_CONCURRENCY && scan.queue.length) {
      const r = scan.queue.shift();
      scan.active++;
      r.scanState = 'loading';
      fetch(r.url, { credentials: 'include' })
        .then((res) => res.text())
        .then((html) => { applyCard(r, parseCard(html, r.url)); r.scanState = 'ok'; })
        .catch(() => { r.scanState = 'error'; })
        .finally(() => { scan.active--; scan.done++; renderSoon(); pumpScan(); });
    }
  }

  function applyCard(r, card) {
    r.card = card;
    r.minutes = card.totMin;
    r.fromCard = true;
    if (r.status === 'editado' && card.totMin <= 0) r.status = 'resuelto';
    if (r.status === 'pendiente' && card.totMin <= 0 && !r.touched) r.status = 'resuelto';
    if (r.status === 'resuelto' && card.totMin > 0) r.status = r.touched ? 'editado' : 'pendiente';
  }

  let renderTimer = null;
  function renderSoon() { if (renderTimer) return; renderTimer = setTimeout(() => { renderTimer = null; render(); }, 250); }

  // ---- Lectura del Batch ToT dentro del iframe ----------------------------
  function readCard(win) {
    try {
      const vm = win && win.vueInstance;
      if (!vm || !vm.totParams) return null;
      return {
        totMin: Number(vm.totMinutes) || 0,
        totBars: Number(vm.totCount) || 0,
        submitted: (vm.submittedlist || []).length,
        failed: (vm.failedBars || []).length,
        sending: !!vm.isSending
      };
    } catch (e) { return null; }
  }

  function finalize(row) {
    if (!row) return;
    const c = frame ? readCard(frame.contentWindow) : null;
    row.touched = true;
    if (c && c.submitted > 0) {
      row.minutes = c.totMin;
      row.fromCard = true;
      row.status = c.totMin <= 0 ? 'resuelto' : 'editado';
    } else if (row.status === 'pendiente') {
      row.status = 'revisado';
    }
    row.tr.classList.remove('ftt-current');
    row.scanState = null;
    enqueueScan([row], true);          // re-lee su Card para actualizar TOT y transfers
  }

  // ---- Tabla ---------------------------------------------------------------
  function getDataRows(table) {
    return [...table.querySelectorAll('tbody tr')].filter((tr) => {
      const id = tr.cells[0] && tr.cells[0].innerText.trim();
      return id && /^\d+$/.test(id) && tr.cells.length >= 6;
    });
  }

  function hasTransfer(r) { return !!(r.card && r.card.transfers.length); }
  function isMissing(r) { return !!(r.card && r.card.missing && r.minutes > 0); }

  function visibleRows() {
    const q = query.trim().toLowerCase();
    return rows.filter((r) => {
      if (q && !(r.empId.includes(q) || r.name.toLowerCase().includes(q))) return false;
      switch (viewMode) {
        case 'all': return true;
        case 'pend': return r.minutes > 0 && (r.status === 'pendiente' || r.status === 'revisado');
        case 'tr': return hasTransfer(r);
        case 'miss': return isMissing(r);
        default: return r.minutes > 0 || r.touched || isMissing(r);
      }
    }).sort((a, b) => {
      const ra = a.status === 'resuelto' ? 1 : 0, rb = b.status === 'resuelto' ? 1 : 0;
      return ra - rb || b.minutes - a.minutes;
    });
  }

  function infoHtml(r) {
    if (!r.card) {
      if (r.scanState === 'queued' || r.scanState === 'loading') return '<span class="ftt-last">Leyendo Card…</span>';
      if (r.scanState === 'error') return '<span class="ftt-last">No se pudo leer la Card</span>';
      return '<span class="ftt-last">—</span>';
    }
    const out = [];
    const c = r.card;
    if (isMissing(r)) {
      out.push(`<span class="ftt-badge ftt-b-miss" title="Hay TOT pegado a una transfer: probablemente también debía transferirse">⚠ Transfer faltante → ${esc(c.missing.to)} · ${hhmm(c.missing.s)}–${hhmm(c.missing.e)} (${fmtMin(c.missing.m)})</span>`);
    }
    if (c.last && c.last.type === 'transfer') {
      out.push(`<span class="ftt-badge ftt-b-tr" title="Última edición: transferencia">(Transfer) ${esc(c.last.from)} → ${esc(c.last.to)} · ${hhmm(c.last.s)}–${hhmm(c.last.e)}</span>`);
    } else if (c.last) {
      out.push(`<span class="ftt-last" title="${esc(c.last.label)}">Últ. edición: ${esc(c.last.label)} · ${hhmm(c.last.e)}</span>`);
      if (c.transfers.length) out.push(`<span class="ftt-last">${c.transfers.length} transfer(s) en el turno</span>`);
    } else {
      out.push('<span class="ftt-last">Sin ediciones</span>');
    }
    return `<div class="ftt-info">${out.join('')}</div>`;
  }

  function render() {
    if (!rows.length) return;
    const tbody = rows[0].tr.parentNode;
    rows.forEach((r) => {
      r.cMin.innerHTML = `<span class="ftt-min${r.minutes <= 0 ? ' ftt-min-ok' : ''}">${fmtMin(r.minutes)}</span>` +
        (r.fromCard ? '' : '<span class="ftt-est" title="Estimado del reporte (Total − Time On Task). Se reemplaza al leer la Card.">≈</span>');
      const b = STATUS[r.status];
      r.cStatus.innerHTML = `<span class="ftt-badge ${b.cls}">${b.label}</span>`;
      r.cInfo.innerHTML = infoHtml(r);
      r.tr.style.display = 'none';
    });
    visibleRows().forEach((r) => { r.tr.style.display = ''; tbody.appendChild(r.tr); });

    const withTm = rows.filter((r) => r.minutes > 0);
    ui.cAA.innerHTML = `AA con TM: <b>${withTm.length}</b> / ${rows.length}`;
    ui.cMin.innerHTML = `Total TM: <b>${fmtMin(withTm.reduce((s, r) => s + r.minutes, 0))}</b>`;
    ui.cRev.innerHTML = `Revisados: <b>${rows.filter((r) => r.touched).length}</b>`;
    ui.cOk.innerHTML = `Editados: <b>${rows.filter((r) => r.status === 'editado' || (r.touched && r.status === 'resuelto')).length}</b>`;
    ui.cTr.innerHTML = `Transfers: <b>${rows.filter(hasTransfer).length}</b>`;
    ui.cMiss.innerHTML = `⚠ Faltantes: <b>${rows.filter(isMissing).length}</b>`;
    const pending = scan.queue.length + scan.active;
    ui.cScan.style.display = pending ? '' : 'none';
    ui.cScan.textContent = `Leyendo Cards ${scan.done}/${scan.total}…`;
    if (current && live) updateLive();
  }

  // ---- Panel flotante ------------------------------------------------------
  function applyPosition() {
    const ps = loadPS();
    const w = clamp(ps.w || 880, 380, innerWidth - 16);
    const h = clamp(ps.h || 600, 200, innerHeight - 16);
    panel.style.width = w + 'px';
    if (!minimized) panel.style.height = h + 'px';
    if (typeof ps.left === 'number' && typeof ps.top === 'number') {
      panel.style.left = clamp(ps.left, 0, innerWidth - 120) + 'px';
      panel.style.top = clamp(ps.top, 0, innerHeight - 40) + 'px';
      panel.style.bottom = 'auto';
    } else {
      panel.style.left = '16px'; panel.style.top = 'auto'; panel.style.bottom = '16px';
    }
  }

  function setMinimized(v) {
    minimized = v;
    panel.classList.toggle('ftt-min-state', v);
    ui.minBtn.textContent = v ? '▢' : '—';
    ui.minBtn.title = v ? 'Restaurar' : 'Minimizar';
    if (!v) applyPosition();
  }

  function makeDraggable(handle) {
    let drag = null;
    handle.addEventListener('mousedown', (e) => {
      if (e.target.closest('button')) return;
      const r = panel.getBoundingClientRect();
      drag = { dx: e.clientX - r.left, dy: e.clientY - r.top };
      frame.style.pointerEvents = 'none';
      document.body.style.userSelect = 'none';
      e.preventDefault();
    });
    document.addEventListener('mousemove', (e) => {
      if (!drag || !panel) return;
      panel.style.left = clamp(e.clientX - drag.dx, 0, innerWidth - 120) + 'px';
      panel.style.top = clamp(e.clientY - drag.dy, 0, innerHeight - 40) + 'px';
      panel.style.bottom = 'auto';
    });
    document.addEventListener('mouseup', () => {
      if (!drag || !panel) { drag = null; return; }
      drag = null;
      frame.style.pointerEvents = '';
      document.body.style.userSelect = '';
      savePS({ left: parseInt(panel.style.left, 10), top: parseInt(panel.style.top, 10) });
    });
    handle.addEventListener('dblclick', (e) => { if (!e.target.closest('button')) setMinimized(!minimized); });
  }

  function createPanel() {
    panel = document.createElement('div');
    panel.className = 'ftt-panel';
    const hdr = document.createElement('div'); hdr.className = 'ftt-p-hdr';
    const title = document.createElement('span'); title.className = 'ftt-p-title';
    live = document.createElement('span'); live.className = 'ftt-p-live';
    const mk = (txt, tip, fn, cls) => { const b = document.createElement('button'); b.className = 'ftt-p-btn' + (cls ? ' ' + cls : ''); b.textContent = txt; b.title = tip; b.onclick = fn; return b; };
    const nextBtn = mk('Siguiente ▶', 'Guardar estado y abrir el siguiente AA pendiente', openNext, 'ftt-p-btn-p');
    const reloadBtn = mk('⟳', 'Recargar la Card Time', () => { frame.src = current.url; });
    const homeBtn = mk('⌖', 'Regresar a la esquina inferior izquierda', () => { savePS({ left: null, top: null }); applyPosition(); });
    ui.minBtn = mk('—', 'Minimizar (Esc)', () => setMinimized(!minimized));
    const closeBtn = mk('✕', 'Cerrar (el AA se queda en la lista si no se editó)', closePanel);
    hdr.append(title, live, nextBtn, reloadBtn, homeBtn, ui.minBtn, closeBtn);
    const body = document.createElement('div'); body.className = 'ftt-p-body';
    frame = document.createElement('iframe');
    body.appendChild(frame);
    panel.append(hdr, body);
    document.body.appendChild(panel);
    ui.pTitle = title;
    makeDraggable(hdr);
    new ResizeObserver(() => {
      if (!panel || minimized) return;
      const r = panel.getBoundingClientRect();
      if (r.width > 0 && r.height > 60) savePS({ w: Math.round(r.width), h: Math.round(r.height) });
    }).observe(panel);
    applyPosition();
  }

  function openPanel(row) {
    if (current && current !== row) finalize(current);
    if (!panel) createPanel();
    current = row;
    rows.forEach((r) => r.tr.classList.toggle('ftt-current', r === row));
    ui.pTitle.textContent = row.name + ' · ' + row.empId;
    live.textContent = 'Cargando Card Time...';
    frame.src = row.url;
    if (minimized) setMinimized(false);
    clearInterval(pollTimer);
    pollTimer = setInterval(updateLive, 1500);
    render();
  }

  function updateLive() {
    if (!frame || !current) return;
    const c = readCard(frame.contentWindow);
    if (!c) { live.textContent = 'Cargando Card Time...'; return; }
    let t = `ToT en Card: <b>${fmtMin(c.totMin)}</b> · ${c.totBars} barras`;
    if (c.sending) t += ' · ⏳ enviando...';
    else if (c.submitted) t += ` · ✔ ${c.submitted} enviadas`;
    if (c.failed) t += ` · ⚠ ${c.failed} fallidas`;
    const cd = current.card;
    if (cd && cd.missing && current.minutes > 0) t += ` · <span class="ftt-p-miss">⚠ Transfer faltante → ${esc(cd.missing.to)} ${hhmm(cd.missing.s)}–${hhmm(cd.missing.e)}</span>`;
    else if (cd && cd.last && cd.last.type === 'transfer') t += ` · <span class="ftt-p-tr">(Transfer) ${esc(cd.last.from)}→${esc(cd.last.to)}</span>`;
    live.innerHTML = t;
  }

  function busy() { const c = frame ? readCard(frame.contentWindow) : null; return c && c.sending; }

  function closePanel() {
    if (!panel) return;
    if (busy() && !confirm('Hay un envío en curso. ¿Cerrar de todos modos?')) return;
    finalize(current);
    clearInterval(pollTimer); pollTimer = null;
    panel.remove(); panel = null; frame = null; live = null; current = null;
    render();
  }

  function openNext() {
    if (busy()) { alert('Espera a que termine el envío.'); return; }
    const prev = current;
    finalize(prev);
    const list = visibleRows();
    const idx = list.indexOf(prev);
    const ordered = list.slice(idx + 1).concat(list.slice(0, idx + 1));
    const next = ordered.find((r) => r !== prev && r.minutes > 0 && r.url && (r.status === 'pendiente' || isMissing(r)) && !r.touched);
    current = null;
    if (!next) { render(); if (live) live.innerHTML = '<b>No hay más AA pendientes</b>'; current = prev; return; }
    openPanel(next);
  }

  document.addEventListener('keydown', (e) => {
    if (!panel) return;
    const tag = (e.target.tagName || '').toLowerCase();
    if (tag === 'input' || tag === 'textarea' || tag === 'select') return;
    if (e.key === 'Escape') { e.preventDefault(); setMinimized(!minimized); }
  });

  // ---- Construcción --------------------------------------------------------
  function build() {
    const table = document.querySelector('table.result-table');
    if (!table || table.dataset.fttDone) return;
    table.dataset.fttDone = '1';

    rows = getDataRows(table).map((tr) => {
      const empId = tr.cells[0].innerText.trim();
      const name = tr.cells[1].innerText.trim();
      const link = tr.cells[0].querySelector('a[href*="timeDetails"]');
      const url = link ? new URL(link.getAttribute('href'), location.origin).href : '';
      const est = Math.max(0, (toNum(tr.cells[4].innerText) - toNum(tr.cells[3].innerText)) * 60);
      return { tr, empId, name, url, est, minutes: est, fromCard: false, touched: false, card: null, scanState: null, status: est > 0 ? 'pendiente' : 'resuelto' };
    });

    const headRow = table.querySelector('thead tr') || table.rows[0];
    ['Tiempo muerto', 'Estado', 'Transfer / Última edición', ''].forEach((t) => { const th = document.createElement('th'); th.textContent = t; headRow.appendChild(th); });

    rows.forEach((r) => {
      r.cMin = r.tr.insertCell(-1);
      r.cStatus = r.tr.insertCell(-1);
      r.cInfo = r.tr.insertCell(-1);
      const cBtn = r.tr.insertCell(-1);
      const btn = document.createElement('button');
      btn.className = 'ftt-edit-btn'; btn.textContent = '✎ Editar';
      btn.disabled = !r.url;
      btn.onclick = () => openPanel(r);
      cBtn.appendChild(btn);
    });

    const bar = document.createElement('div'); bar.className = 'ftt-bar';
    bar.innerHTML = `<div class="ftt-bar-hdr"><span class="ftt-dot"></span>Tiempo muerto por AA · TOT · ${esc(SITE)}<a href="${REPO}" target="_blank" title="Repositorio en GitHub (actualizaciones automáticas)">v${VERSION} · GitHub ↗</a></div>`;
    const body = document.createElement('div'); body.className = 'ftt-bar-body';
    const chip = (cls) => { const c = document.createElement('span'); c.className = 'ftt-chip ' + cls; return c; };
    ui.cAA = chip('ftt-chip-o'); ui.cMin = chip('ftt-chip-o'); ui.cRev = chip('ftt-chip-b'); ui.cOk = chip('ftt-chip-g');
    ui.cTr = chip('ftt-chip-p'); ui.cMiss = chip('ftt-chip-r'); ui.cScan = chip('ftt-chip-scan');
    ui.cMiss.style.cursor = 'pointer'; ui.cMiss.title = 'Ver solo posibles transfers faltantes';
    ui.cMiss.onclick = () => { sel.value = 'miss'; viewMode = 'miss'; render(); };
    const sp = document.createElement('span'); sp.className = 'ftt-sp';
    const search = document.createElement('input'); search.className = 'ftt-in'; search.placeholder = 'Buscar login o nombre...';
    search.oninput = () => { query = search.value; render(); };
    const sel = document.createElement('select'); sel.className = 'ftt-sel';
    sel.innerHTML = '<option value="tm">Con tiempo muerto</option><option value="pend">Solo pendientes</option><option value="miss">⚠ Transfer faltante</option><option value="tr">Con transfer</option><option value="all">Todos</option>';
    sel.onchange = () => { viewMode = sel.value; render(); };
    const scanAll = document.createElement('button'); scanAll.className = 'ftt-btn'; scanAll.textContent = '⟳ Leer todas las Cards';
    scanAll.title = 'Lee la Card de todos los AA (incluye los que no tienen TM en el reporte)';
    scanAll.onclick = () => { rows.forEach((r) => { if (r.scanState !== 'loading') r.scanState = null; }); enqueueScan(rows); };
    const startBtn = document.createElement('button'); startBtn.className = 'ftt-btn ftt-btn-p'; startBtn.textContent = '▶ Empezar por el mayor';
    startBtn.onclick = () => { const r = visibleRows().find((x) => x.status === 'pendiente' && x.minutes > 0 && x.url); if (r) openPanel(r); };
    body.append(ui.cAA, ui.cMin, ui.cRev, ui.cOk, ui.cTr, ui.cMiss, ui.cScan, sp, search, sel, scanAll, startBtn);
    bar.appendChild(body);
    table.parentNode.insertBefore(bar, table);

    render();
    // Lee automáticamente las Cards de los AA con tiempo muerto estimado
    enqueueScan(rows.filter((r) => r.est > 0).sort((a, b) => b.est - a.est));
  }

  let tries = 0;
  const timer = setInterval(() => {
    tries++;
    if (document.querySelector('table.result-table tbody tr')) { clearInterval(timer); build(); }
    if (tries > 40) clearInterval(timer);
  }, 500);
})();
