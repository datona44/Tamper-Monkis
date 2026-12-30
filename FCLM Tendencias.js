// ==UserScript==
// @name         FCLM Tendencias
// @namespace    datonat.fclm.tendencias
// @version      3.12
// @description  Tendencias mensual / semanal / diaria de productividad (TLC1 / QYY7) con lectura en lenguaje claro, turnos Día/Noche, Excel y Plan semanal (PDF/Excel) vs real con histórico entre semanas.
// @author       datonat
// @updateURL    https://raw.githubusercontent.com/datona44/Tamper-Monkis/main/FCLM_Tendencias.user.js
// @downloadURL  https://raw.githubusercontent.com/datona44/Tamper-Monkis/main/FCLM_Tendencias.user.js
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
// @grant        GM_notification
// @grant        GM_setClipboard
// @grant        GM_xmlhttpRequest
// @connect      raw.githubusercontent.com
// @run-at       document-idle
// @noframes
// ==/UserScript==

/* =====================================================================
 *  FCLM Tendencias v3.12
 *  - v3.12: Enfoque: ⚖ Densidad del periodo (densidad real vs plan, % densidad, ritmo JPH vs meta, horas por densidad
 *           y por ritmo, gráfica por turno/semana con % plan); columnas de densidad en la tabla; procesos UPH (RC Sort)
 *           muestran unidades por job y UPH vs meta; vista Por turno | Por semana (dom–sáb) en tabla, gráfica y
 *           Excel (hojas Semanas y Densidad)
 *  - v3.11: botón 🔍 Buscar en Tendencias y en Enfoque: eliges Desde/Hasta (o Periodo A/B), pulsas Buscar (o Enter) y se
 *           aplica el rango y se descarga solo lo que falte de ese rango; cambiar una fecha ya no repinta a medias
 *  - v3.10: "Vale ~X h" de cada acción ya no pasa de lo que el proceso pierde contra la meta (antes Support/PS/Lead
 *           mostraba todas las horas indirectas de más); aviso y tooltip "sin meta en FCLM" cuando hay volumen y horas
 *           pero FCLM no tiene meta; el archivo pasa a FCLM_Tendencias.user.js y ⬆ Actualizar abre el .user.js directo
 *           (la página intermedia de tampermonkey.net se quedaba en blanco)
 *  - v3.9: Tendencia mensual: los meses cerrados que se guardaron sin renglones de un proceso ya no se quedan
 *          congelados (⟳ Actualizar los vuelve a pedir una vez); si FCLM sigue sin mandarlos, el mes se arma con los
 *          días cerrados cuando están todos descargados; aviso con los meses sin dato y botón para volver a bajarlos;
 *          __FCT2__.diagM() en consola muestra qué trae cada mes guardado
 *  - v3.8: nueva pestaña 📣 Planeación: horas perdidas por densidad (mezcla) por proceso y turno en HC, con la
 *          meta de rate que corresponde a la carga real; metas a revisar (≥ 120% sostenido, con Support); horas
 *          perdidas por ritmo (lo que sí es de piso). Se copia listo para correo o Slack
 *  - v3.7: En vivo: si el proceso va en ritmo (JPH ≥ 95% de la meta), ya no dice 'no realista': dice que depende de
 *          la carga y qué densidad necesita para cerrar en meta. Marca ⚡ las horas más de 50 pts arriba de su normal
 *          (posible atípica alta: revisar en FCLM) y muestra el cierre sin esa hora
 *  - v3.6: 🔎 Enfoque compara por turno cuando A y B tienen distinto número de turnos, avisa si los periodos se
 *          enciman (compara contra B sin los días de A), deja fuera el turno en curso, no proyecta un periodo cerrado,
 *          agrega ⚖ ritmo vs densidad (total, por cuadrante y por turno) con 'Qué hacer', y explica los cuadrantes en
 *          orden de tiempo (de qué periodo a cuál empeoró). En vivo/Tendencias: con ritmo vs densidad ya no aparece la
 *          frase de volumen contra horas que se contradecía con 'es mezcla'
 *  - v3.5: ⚖ ritmo vs densidad (JPH contra la meta JPH): separa las horas perdidas por mezcla y por ritmo, por periodo,
 *          en Tendencias y en En vivo; En vivo dice si cerrar en meta es realista, marca el cierre preliminar y
 *          muestra el % solo con horas cerradas y las horas indirectas de Transfer Out; Prioridades usa la misma
 *          ventana que la tarjeta; Dónde sobran horas ya no muestra procesos indirectos
 *  - v3.4: el tooltip y la tabla muestran la ventana real del turno (ej. Lun 21-Dic 🌙 19:00 → Mar 22 05:30) y, en periodos
 *          en curso, hasta qué hora llega el dato; al abrir Tendencias el turno en curso se vuelve a pedir si tiene más de 15 min
 *  - v3.3: Prioridades por turno (Día vs Noche) + 💪 Dónde sobran horas; detecta cambio de nivel; la mezcla se confirma con
 *          los jobs por hora; Dock revisa carga antes que coaching; riesgo y acción con la misma base (últimos 3 cerrados);
 *          Cómo vamos usa el último periodo cerrado; proyección con rango; regla de meta baja (≥120% sostenido)
 *  - v3.2: análisis para decidir: 🎯 Prioridades (top 3 por horas en riesgo), filtro señal real vs variación normal,
 *          causas separadas (mezcla/densidad, horas indirectas, plantilla vs volumen, cuadrante, saturación) y
 *          4a línea "Qué hacer" con horas y HC (duración real del turno: Day 12 h, Night 10.5 h)
 *  - v3.1: limpieza: se quitó código sin uso y la métrica "Meta de rate" (ya se ve como línea en Rate);
 *          "Rate vs año pasado" solo aparece si FCLM trae datos YOY; Ajustes técnicos en "Avanzado";
 *          🧪 Verificar datos (Ajustes) revisa si DA (RC Summary) y DA Bldg to Bldg son el mismo número y si hay YOY
 *  - v3.0: En vivo detecta breaks (horario + paro de la producción en bloques de 15 min) y paros sin break,
 *          % sin break por hora, cierre estimado que descuenta los breaks pendientes, botón ❓ Ayuda, En vivo más simple
 *  - v2.9: la última hora entra al cálculo 20 min después de cerrar; promedio de las últimas 3 h; horas atípicas fuera
 *  - v2.8: botón de actualización desde GitHub; En vivo calcula cierre estimado y lo que falta para la meta
 *  - v2.7: un solo icono con pestañas, 🔴 Turno en vivo (hora por hora + alertas), 💬 Copiar para Quick,
 *          🖥 Modo presentación
 *  - v2.6: 🔎 Enfoque (comparar periodos A/B, cuadrantes y turnos de un proceso), análisis corto
 *          Cómo/Por qué/Hacia dónde con detalle plegado, botón Actualizar, el miércoles cuenta en Front y Back
 *  - v2.5: reporte por AA filtrable por turno (Front/Back · Day/Night) con Top 10 por turno
 *  - v2.4: reporte semanal descargable "Mejor rate por AA" (Function Rollup CSV por empleado);
 *          corrección del UPH de RC Sort (usaba unidades Case en vez de EACH)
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

  const VER = '3.12';
  const TAB = Math.random().toString(36).slice(2);
  const W = (typeof unsafeWindow !== 'undefined') ? unsafeWindow : window;
  // Chart.js envuelto para guardar la configuración de cada gráfica (la usa el modo presentación)
  let CHX = null;
  const getChart = () => {
    const B = (typeof Chart !== 'undefined' ? Chart : W.Chart) || null; if (!B) return null;
    if (!CHX || CHX.__base !== B) { CHX = class extends B { constructor(el, cfg) { super(el, cfg); this.__cfg = cfg; } }; CHX.__base = B; }
    return CHX;
  };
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
    nodes: ['TLC1', 'QYY7'], frPlan: {}, shiftDays: 35, shiftFrDays: 35, shiftX: true, aaMinH: 4, aaMode: 'ALL', liveOn: true, liveMin: 20, liveAlert: 85, liveNotify: false, liveSettle: 20, liveMinH: 0.5, stopMin: 30, stopTol: 15, decBase: 4, indPts: 3, highPct: 120,
    breaks: { TLC1: { D: '10:30-11:00, 15:00-15:30', N: '23:30-00:00, 03:00-03:30' }, QYY7: { D: '10:30-11:00, 15:00-15:30', N: '23:30-00:00, 03:00-03:30' } },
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
        { k: 'sort', pid: '01785143512767', plan: 220, kind: 'UPH', uIdx: 3 },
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
  const hhmm = t => { const d = new Date(t); return pad(d.getHours()) + ':' + pad(d.getMinutes()); };
  // ventana real del turno: "19:00 → Mar 22 05:30" (el Night cuenta en la fecha en que inicia)
  function shiftWinTxt(date, sh) { const { st, en } = shiftWin(date, sh); return hhmm(st) + ' → ' + (en.getDate() !== st.getDate() ? DIA[en.getDay()] + ' ' + en.getDate() + ' ' : '') + hhmm(en); }
  const cutTxt = p => p && !p.final ? ' (' + (p.upto ? 'datos hasta ' + hhmm(p.upto) : 'descargado ' + hhmm(p.ts)) + ')' : '';
  // Front = turnos que inician de domingo a miércoles · Back = de miércoles a sábado → el miércoles cuenta en AMBOS
  const quadsOf = (date, sh) => { if (sh === 'X') return ['Fuera de turno']; const d = parseISO(date).getDay(), s = sh === 'D' ? 'Day' : 'Night', o = []; if (d <= 3) o.push('Front ' + s); if (d >= 3) o.push('Back ' + s); return o; };
  const quadOf = (date, sh) => quadsOf(date, sh).join(' + ');
  const inQuad = (date, sh, q) => q === 'ALL' || quadsOf(date, sh).includes(q);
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
  async function fetchText(url, tries = 3, ms = 120000) {
    let err;
    for (let i = 0; i < tries; i++) {
      try {
        const ctl = new AbortController();
        const t = setTimeout(() => ctl.abort(), ms);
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
    try { deriveMonths(m); } catch (e) { console.warn('[FCT] deriveMonths', e); }
    SNAP_CACHE = m; return m;
  }
  const hasProc = (s, k) => !!(s && s.p && s.p[k] && (s.p[k].v || s.p[k].h));
  // v3.9: mes cerrado guardado "final" pero sin renglones de los procesos pedidos → se vuelve a pedir una vez por versión
  const monthNoData = (s, keys) => !!(s && s.final && !s.empty && keys && keys.length && s.sv !== VER
    && (Object.keys(s.p || {}).length === 0 || keys.filter(k => procOf(s.wh, k)).every(k => !hasProc(s, k))));
  // v3.9: si el PPR mensual no trae un proceso (o el mes no está), el mes cerrado se arma con sus días cerrados
  //       (solo si están todos los días descargados; hasta 3 días vacíos se aceptan: festivos / sin operación)
  function deriveMonths(m) {
    const t = today0(), minD = addDays(t, -366), D = {};
    for (const key in m) { const s = m[key]; if (s && s.span === 'D') D[s.wh + '|' + s.start] = s; }
    for (const wh of Object.keys(NODES)) {
      for (let i = 1; i <= 13; i++) {
        const ms = new Date(t.getFullYear(), t.getMonth() - i, 1); if (ms < minD) break;
        const st = iso(ms), mk = skey(wh, 'M', st), M0 = m[mk], end = periodEnd('M', st);
        if (end > t) continue;   // solo meses cerrados
        const need = NODES[wh].procs.filter(pr => !hasProc(M0, pr.k)); if (!need.length) continue;
        const days = []; let ok = true, nEmpty = 0;
        for (let d = new Date(ms); d < end; d = addDays(d, 1)) {
          const s = D[wh + '|' + iso(d)];
          if (!s || !s.final) { ok = false; break; }
          if (s.empty) { nEmpty++; continue; }
          days.push(s);
        }
        if (!ok || !days.length || nEmpty > 3) continue;
        const p = Object.assign({}, (M0 && M0.p) || {}), fr = Object.assign({}, (M0 && M0.fr) || {}); let add = 0;
        for (const pr of need) {
          let v = 0, h = 0, hp = 0, hpH = 0, vP = 0, dh = 0, n = 0;
          for (const s of days) { const o = s.p && s.p[pr.k]; if (!o || !(o.v || o.h)) continue; n++; v += o.v || 0; h += o.h || 0; if (o.hp) { hp += o.hp; hpH += o.h || 0; vP += o.v || 0; dh += o.dh || 0; } }
          if (!n) continue;
          p[pr.k] = { v, h, r: h ? v / h : null, pl: hp ? vP / hp : null, hp: hp || null, dh: hp ? dh : null, pct: hp && hpH ? hp / hpH * 100 : null, yr: null, dd: n };
          add++;
          if (!fr[pr.k] && days.every(s => s.fr && s.fr[pr.k])) {
            const z = [0, 0, 0, 0, 0, 0, 0]; days.forEach(s => [0, 1, 3, 5].forEach(j => { z[j] += s.fr[pr.k][j] || 0; }));
            if (z[0]) { z[2] = z[1] / z[0]; z[4] = z[3] / z[0]; z[6] = z[5] / z[0]; fr[pr.k] = z; }
          }
        }
        if (!add) continue;
        m[mk] = Object.assign({ wh, span: 'M', start: st, n: 0, ts: Date.now() }, M0 || {}, { p, fr, final: true, empty: false, derived: true });
      }
    }
  }
  const invalidate = () => { SNAP_CACHE = null; };
  function buildSnap(wh, span, start, ppr, fr) {
    const p = {};
    for (const pr of NODES[wh].procs) {
      const hit = pickProc(ppr, pr);
      if (hit) { p[pr.k] = compact(hit.o); if (hit.al) p[pr.k].al = pr.names[hit.al]; }
    }
    return { wh, span, start, final: isFinal(span, start) && ppr.n > 0, ts: Date.now(), p, fr: fr || {}, n: ppr.n, empty: ppr.n === 0, sv: VER };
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
            if (s.final && !(span === 'M' && monthNoData(s, NODES[wh].procs.map(pr => pr.k)))) continue;
            if (!s.final && Date.now() - s.ts < 30 * 60e3) continue;
          }
        }
        jobs.push({ wh, span, start, r });
      }
    }
    // primero lo más reciente de cada vista, para que las gráficas aparezcan rápido
    return jobs.sort((a, b) => a.r - b.r);
  }
  /* ----------------------------- carga por rango (botón Actualizar) ----------------------------- */
  function periodsInRange(span, from, to) {
    const out = [], t = today0(); let a = parseISO(from), b = parseISO(to); if (b > t) b = t;
    if (span === 'M') { for (let d = new Date(a.getFullYear(), a.getMonth(), 1); d <= b; d = new Date(d.getFullYear(), d.getMonth() + 1, 1)) out.push(['M', iso(d)]); return out; }
    const minD = addDays(t, -365); if (a < minD) a = minD;
    if (span === 'W') { for (let d = weekStart(a); d <= b; d = addDays(d, 7)) out.push(['W', iso(d)]); return out; }
    for (let d = a; d <= b; d = addDays(d, 1)) { const s = iso(d); if (span === 'D') out.push(['D', s]); else if (shiftWin(s, span[1]).st < new Date()) out.push([span, s]); }
    return out;
  }
  // o: { force, retryEmpty, frKeys }  → jobs para sync({ jobs })
  function rangeJobs(nodes, spans, from, to, o) {
    o = o || {}; const jobs = [];
    for (const wh of nodes) for (const sp of spans) for (const [span, start] of periodsInRange(sp, from, to)) {
      const s = GS.get(skey(wh, span, start)); const fk = o.frKeys && span[0] === 'T' ? o.frKeys.filter(k => NODES[wh] && NODES[wh].fr.some(f => f.k === k)) : null;
      if (s && !o.force) {
        if (s.empty) { if (s.old || (!o.retryEmpty && Date.now() - s.ts < 6 * 3600e3)) continue; }
        else if (s.final) { if (!(fk && fk.some(k => !(s.fr && s.fr[k]) && !(s.frTried || []).includes(k))) && !(span === 'M' && monthNoData(s, o.need))) continue; }
        else if (Date.now() - s.ts < 30 * 60e3) continue;
      }
      const j = { wh, span, start, r: 0 }; if (fk) j.frKeys = fk; jobs.push(j);
    }
    return jobs;
  }
  // Function Rollup por turno en CSV (3–30 KB, en vez de ~450 KB del HTML)
  const frCsvIntradayUrl = (wh, pid, st, en) => BASE() + '/reports/functionRollup?reportFormat=CSV&warehouseId=' + wh + '&processId=' + pid + '&spanType=Intraday&startDate=' + tstamp(st) + '&endDate=' + tstamp(en);
  function frFromCSV(text) {
    if (!text || !text.trim()) return null;
    const a = aaAgg(text, true); const h = sum(a.map(e => e.h)), j = sum(a.map(e => e.jobs)), u = sum(a.map(e => e.units));
    return h > 0 ? [h, j, j / h, u, u / h, 0, 0] : null;   // mismo orden que la fila Total del HTML: [hrs, jobs, JPH, units, UPH, …]
  }

  // Si FCLM tarda demasiado con la ventana completa de un turno (se vio con algunos domingos), se pide en dos mitades y se suman
  function mergePPR(a, b) {
    const out = { det: {}, rc: {}, fc: {}, n: (a ? a.n : 0) + (b ? b.n : 0) };
    for (const bk of ['det', 'rc', 'fc']) {
      const keys = new Set([...Object.keys(a ? a[bk] : {}), ...Object.keys(b ? b[bk] : {})]);
      for (const k of keys) {
        const x = a && a[bk][k], y = b && b[bk][k], z = {};
        for (const f of ['v', 'h', 'hp', 'dh']) z[f] = (x && x[f] || 0) + (y && y[f] || 0);
        z.r = z.h ? z.v / z.h : null; z.pl = z.hp ? z.v / z.hp : ((x && x.pl) || (y && y.pl) || null);
        z.pct = z.hp && z.h ? z.hp / z.h * 100 : null; z.yr = null; z.yp = null;
        out[bk][k] = z;
      }
    }
    return out;
  }
  async function pprShiftSplit(wh, st, e2) {
    const mid = new Date((st.getTime() + e2.getTime()) / 2); mid.setMinutes(Math.round(mid.getMinutes() / 15) * 15, 0, 0);
    if (mid <= st || mid >= e2) throw new Error('FCLM no respondió a tiempo');
    const [a, b] = await Promise.all([fetchText(pprIntradayUrl(wh, st, mid), 2, 35000), fetchText(pprIntradayUrl(wh, mid, e2), 2, 35000)]);
    const pa = parsePPR(a), pb = parsePPR(b);
    if (!pa && !pb) throw new Error('FCLM no devolvió CSV del turno');
    return mergePPR(pa, pb);
  }
  // Snapshot de un turno (PPR Intraday en CSV + Function Rollup Intraday opcional)
  // frKeys: true = todos los FR del nodo · false = ninguno · ['toPick', ...] = solo esos
  async function runShiftJob(wh, date, sh, frKeys) {
    const span = 'T' + sh, key = skey(wh, span, date);
    const { st, en } = shiftWin(date, sh);
    const now = new Date();
    const e2 = new Date(Math.min(en.getTime(), now.getTime())); e2.setMinutes(Math.floor(e2.getMinutes() / 15) * 15, 0, 0);
    if (e2 <= st) return null;
    let txt = '', ppr = null;
    try { txt = await fetchText(pprIntradayUrl(wh, st, e2), 1, 35000); ppr = parsePPR(txt); }
    catch (e1) { ppr = await pprShiftSplit(wh, st, e2); }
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
      try { const n = frFromCSV(await fetchText(frCsvIntradayUrl(wh, f.pid, st, e2), 2, 35000)); if (n) fr[k] = n; else delete fr[k]; tried.add(k); } catch (e) { /* FR opcional */ }
    }
    const s = buildSnap(wh, span, date, ppr, fr); s.upto = e2.getTime(); s.frTried = [...tried];
    GS.set(key, s); return s;
  }
  async function runJob(j) {
    if (j.span[0] === 'T') {
      const age = (today0() - parseISO(j.start)) / 864e5;
      await runShiftJob(j.wh, j.start, j.span[1], j.frKeys !== undefined ? j.frKeys : (j.span[1] !== 'X' && age <= CFG.shiftFrDays));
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
    const jobs = opts.jobs || planJobs(!!opts.force, !!opts.retryEmpty);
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
    try { await Promise.all(Array.from({ length: Math.max(1, Math.min(6, opts.jobs ? Math.max(5, CFG.conc | 0) : (CFG.conc | 0))) }, worker)); }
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
      out.push({ start: s.start, label: pLabel(span, s.start, true), val, final: s.final, plan, al: s.p && s.p[k] && s.p[k].al, empty: s.empty, upto: s.upto, ts: s.ts, dd: s.p && s.p[k] && s.p[k].dd, has: hasProc(s, k), sv: s.sv, noPl: hasProc(s, k) && !(s.p[k].pl) && !(s.p[k].hp) });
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
        if (m === 'dh') out.push({ lvl: tot >= 0 ? 'good' : 'bad', t: `En todo el rango se ${tot >= 0 ? 'ganaron' : 'perdieron'} ${fInt(Math.abs(tot))} horas contra la meta (${hcTxt(Math.abs(tot), span)}).` });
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
    const pts = ['D', 'N'].flatMap(sh => series(wh, 'T' + sh, k, m, from, to).filter(x => x.val != null).flatMap(x => quadsOf(x.start, sh).map(q => ({ q, v: x.val }))));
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
      out.push({ lvl: 'info', t: `   Por cuadrante: el más fuerte es ${hi.q} (${M.f(hi.avg)}${sfx}) y el más débil ${lo.q} (${M.f(lo.avg)}${sfx}). Front = turnos que inician de domingo a miércoles; Back = de miércoles a sábado (el miércoles cuenta en ambos).` });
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

  /* ----------------------------- agregados y resumen corto: Cómo · Por qué · Hacia dónde ----------------------------- */
  function aggSnaps(snaps, k) {
    const A = { n: 0, v: 0, h: 0, hp: 0, hpH: 0, dh: 0, fh: 0, fj: 0, fu: 0, nf: 0 };
    for (const s of snaps) {
      const o = s && s.p && s.p[k];
      if (o && (o.v || o.h)) { A.n++; A.v += o.v || 0; A.h += o.h || 0; if (o.hp) { A.hp += o.hp; A.hpH += o.h || 0; A.dh += o.dh || 0; } }
      const n = s && s.fr && s.fr[k];
      if (n) { A.fh += n[0] || 0; A.fj += n[1] || 0; A.fu += n[3] || 0; A.nf++; }
    }
    A.r = A.h ? A.v / A.h : null;
    A.pct = A.hp && A.hpH ? A.hp / A.hpH * 100 : null;   // % to plan ponderado: horas al plan ÷ horas reales
    A.dhv = A.hp ? A.dh : null;
    return A;
  }
  function aggVal(A, m, wh, k) {
    if (!A || (!A.n && !A.nf)) return null;
    const f = frOf(wh, k);
    const jph = () => A.fh ? (f && f.kind === 'UPH' ? A.fu / A.fh : A.fj / A.fh) : null;
    switch (m) {
      case 'pct': return A.pct; case 'dh': return A.dhv; case 'r': return A.r; case 'v': return A.v; case 'h': return A.h;
      case 'jph': return jph();
      case 'jphPct': { const j = jph(); return j != null && f && f.plan ? j / f.plan * 100 : null; }
      case 'den': return A.fj ? A.fu / A.fj : null;
      case 'cases': return A.nf ? A.fj : null;
      case 'units': return A.nf ? A.fu : null;
      default: return null;
    }
  }
  const pcg = (a, b) => (a != null && b) ? (a / b - 1) * 100 : null;
  const sgp = (v, d = 0) => v == null ? '—' : (v > 0 ? '+' : v < 0 ? '−' : '') + Math.abs(v).toFixed(d) + '%';
  // proyección lineal con rango (≈ ±1 error estándar), limitada a lo visto en el rango ± 25% de su amplitud
  function projRange(g, hz) {
    const lr = linreg(g), n = g.length; if (!lr) return null;
    const res = g.map((y, i) => y - lr.at(i)), sr = Math.sqrt(sum(res.map(r => r * r)) / Math.max(1, n - 2));
    const xm = (n - 1) / 2, sxx = sum(g.map((_, i) => (i - xm) ** 2)) || 1, x0 = n - 1 + hz;
    const se = sr * Math.sqrt(1 + 1 / n + (x0 - xm) ** 2 / sxx), mn = Math.min(...g), mx = Math.max(...g), amp = mx - mn;
    const lo0 = Math.max(0, mn - amp * 0.25), hi0 = mx + amp * 0.25, cl = v => Math.max(lo0, Math.min(hi0, v)), mid = lr.at(x0);
    return { mid: cl(mid), lo: cl(mid - se), hi: cl(mid + se), capped: mid + se > hi0 || mid - se < lo0 };
  }
  // o: { name, cur, prev, prevLbl, per, perP, vals, horizon, dhPer, extraWhy, partial, sig }
  function explain3(o) {
    const cur = o.cur, prev = o.prev, hasPlan = cur.pct != null;
    const lv = hasPlan ? (cur.pct >= CFG.green ? 'good' : cur.pct >= CFG.yellow ? 'warn' : 'bad') : 'info';
    let how = hasPlan ? `${o.name}: ${f1(cur.pct)}% de la meta (${cur.pct >= 100 ? 'arriba' : 'abajo'} ${f1(Math.abs(cur.pct - 100))} pts)` : `${o.name}: rate de ${f1(cur.r)} por hora (FCLM no tenía meta)`;
    if (hasPlan && cur.dhv != null) how += `, ${cur.dhv >= 0 ? 'ganó' : 'perdió'} ${fInt(Math.abs(cur.dhv))} h`;
    if (prev && (hasPlan ? prev.pct != null : prev.r != null)) { const d = hasPlan ? cur.pct - prev.pct : pcg(cur.r, prev.r); how += ` · vs ${o.prevLbl}: ${hasPlan ? fSign(d) + ' pts' : sgp(d, 1)}`; }
    how += '.';
    let why = '';
    const dr = prev ? pcg(cur.r, prev.r) : null;
    if (prev && dr != null && !o.skipVol) {
      const dv = pcg(cur.v, prev.v), dhh = pcg(cur.h, prev.h);
      if (o.partial) why = `El periodo sigue en curso: volumen y horas aún son parciales. El rate va ${sgp(dr, 1)} contra ${o.prevLbl}.`;
      else if (Math.abs(dr) < 2) why = `El rate casi no cambió (${sgp(dr, 1)}): volumen (${sgp(dv)}) y horas (${sgp(dhh)}) se movieron juntos.`;
      else if (dr < 0) why = dv < 0 ? `El volumen cambió ${sgp(dv)} pero las horas ${sgp(dhh)}: la plantilla no se ajustó al volumen y el rate cae ${sgp(dr, 1)}.`
        : `Las horas crecieron ${sgp(dhh)} contra ${sgp(dv)} del volumen: se usó más gente para el mismo trabajo (rate ${sgp(dr, 1)}).`;
      else why = `El rate mejora ${sgp(dr, 1)}: volumen ${sgp(dv)} con horas ${sgp(dhh)}${dhh < 0 ? ' — se produjo más con menos horas' : dhh < dv ? ' — el volumen creció más rápido que las horas' : ''}.`;
      if (o.perShift) why += ' Comparado por turno promedio.';
    } else if (!o.extraWhy && !o.skipVol) why = 'No hay un periodo previo con datos para explicar el cambio.';
    if (o.extraWhy) why = (why ? why + ' ' : '') + o.extraWhy;
    const g = (o.vals || []).filter(x => x != null && isFinite(x)), hz = o.horizon || 4, sig = o.sig, u = hasPlan ? '%' : '';
    let where, wl = 'info';
    if (o.closedTxt) where = o.closedTxt;
    else if (sig && sig.shift) {
      const sh = sig.shift, dn = sh.dir === 'down';
      where = `Cambio de nivel: ${dn ? 'bajó' : 'subió'} de ~${f1(sh.ma)}${u} a ~${f1(sh.mb)}${u} desde ${sh.lbl} (${sh.n2} ${o.perP}). Es un cambio reciente, no un deterioro lento: busca qué cambió ese ${o.per}. Si nada cambia, seguirá alrededor de ~${f1(sh.mb)}${u}.`;
      wl = dn ? 'bad' : 'good';
    } else if (g.length >= 4) {
      const lr = linreg(g), a = avg(g), up = lr.m > 0, rel = a ? Math.abs(lr.m) / Math.abs(a) * 100 : 0;
      const rc = pearson(g.map((_, i) => i), g);
      const sr = sig && sig.real ? ` Señal real: ${sig.t}.` : (sig && !sig.few ? ' Es variación normal, no una señal.' : '');
      if (rc != null && Math.abs(rc) < 0.45) {
        where = sig && sig.real ? `Sin tendencia lineal (oscila entre ${f1(Math.min(...g))} y ${f1(Math.max(...g))}, promedio ${f1(a)}${u}), pero sí hay señal real: ${sig.t}.`
          : `Sin tendencia clara: oscila entre ${f1(Math.min(...g))} y ${f1(Math.max(...g))} (promedio ${f1(a)}${u}), así que no conviene proyectar.${sr}`;
        if (hasPlan && a < CFG.yellow) { wl = 'warn'; where += ' El promedio está bajo la meta.'; }
      }
      else if (rel < 0.4) { where = `Tendencia estable alrededor de ${f1(a)}${u}.${sr}`; if (hasPlan && cur.pct < CFG.yellow) { wl = 'warn'; where += ' No se corrige sola: requiere acción.'; } }
      else { const pj = projRange(g, hz); where = `Tendencia ${up ? 'a la alza' : 'a la baja'} (${fSign(lr.m, f2)}${hasPlan ? ' pts' : ''} por ${o.per}); si sigue así, en ${hz} ${o.perP} estaría entre ~${f1(pj.lo)}${u} y ~${f1(pj.hi)}${u}${pj.capped ? ' (limitado a lo que se ha visto en el rango)' : ''}.${sr}`; wl = up ? 'good' : 'bad'; }
    } else where = `Faltan datos para proyectar: se necesitan al menos 4 ${o.perP} y hay ${g.length}.`;
    const noise = sig && !sig.real && !sig.few;
    if (o.dhPer != null && o.dhPer < -0.5 && !noise && !o.closedTxt) { where += ` Al ritmo actual se pierden ~${fInt(-o.dhPer * hz)} h en ${hz} ${o.perP}.`; wl = 'bad'; }
    return [{ k: 'Cómo vamos', lvl: lv, t: how }, { k: 'Por qué', lvl: 'info', t: why }, { k: 'Hacia dónde', lvl: wl, t: where }];
  }
  function sum3Html(title, col, L) {
    return `<div class="fct-s3" style="border-left-color:${col}"><div class="fct-insh" style="color:${col}">${esc(title)}</div>${L.map(r => `<div class="fct-s3r"><b>${esc(r.k)}</b><span><i style="background:${LV[r.lvl]}"></i>${esc(r.t)}</span></div>`).join('')}</div>`;
  }
  // Resumen corto de un proceso en una vista (mensual/semanal/diaria/por turno)
  function summary3Series(wh, span, k, from, to) {
    const pr = procOf(wh, k); if (!pr) return null;
    const L = Object.values(allSnaps()).filter(s => s.wh === wh && s.span === span && s.start >= from && s.start <= to && !s.empty)
      .sort((a, b) => a.start < b.start ? -1 : 1).map(s => ({ s, a: aggSnaps([s], k) })).filter(x => x.a.n);
    if (!L.length) return null;
    const T = L.filter(x => x.s.final), live = L[L.length - 1].s.final ? null : L[L.length - 1];
    const cur = T.length ? T[T.length - 1] : L[L.length - 1], prev = T.length > 1 ? T[T.length - 2] : null, partial = !cur.s.final;
    const hasPlan = cur.a.pct != null;
    const hz = span === 'M' ? 3 : span === 'W' ? 4 : span === 'D' ? 7 : 6;
    const d = decide(wh, span, k, from, to);
    const dhs = T.slice(-3).map(x => x.a.dhv).filter(x => x != null);
    const L3 = explain3({ name: wh + ' · ' + pr.n + ' · ' + pLabel(span, cur.s.start, true) + (span === 'TD' || span === 'TN' ? ' (' + shiftWinTxt(cur.s.start, span[1]) + ')' : ''), cur: cur.a, prev: prev && prev.a, prevLbl: prev ? pLabel(span, prev.s.start, true) : '', partial,
      per: SPAN_N[span], perP: SPAN_P[span], vals: T.map(x => hasPlan ? x.a.pct : x.a.r), horizon: hz,
      dhPer: d && d.dhPer != null ? d.dhPer : (dhs.length ? avg(dhs) : null), sig: d && d.sig, extraWhy: '' });
    if (partial) L3[0].t = L3[0].t.replace(/\.$/, '') + ' (periodo en curso).';
    else if (live) L3[0].t += ` En curso (${pLabel(span, live.s.start, true)}${cutTxt(live.s).replace(/^ \(/, ', ').replace(/\)$/, '')}): ${live.a.pct != null ? f1(live.a.pct) + '%' : 'rate ' + f1(live.a.r)}, parcial; no entra en el análisis.`;
    return withDecision(L3, d);
  }

  /* =====================================================================
   *  DECISIÓN (v3.2): ¿es señal real? · ¿por qué? · ¿qué hacer? · prioridades
   *  Línea base = promedio de los CFG.decBase periodos cerrados anteriores. HC con la duración real del turno.
   * ===================================================================== */
  const shLen = sh => { const w = SHIFT[sh]; return (w.e[0] * 60 + w.e[1] - w.s[0] * 60 - w.s[1]) / 60; };   // Day 12 h · Night 10.5 h
  const hcLen = span => span === 'TD' ? shLen('D') : span === 'TN' ? shLen('N') : (shLen('D') + shLen('N')) / 2;
  const hcTxt = (hrs, span) => `≈ ${f1(hrs / hcLen(span))} HC-turno ${span === 'TD' ? 'Day de ' + shLen('D') + ' h' : span === 'TN' ? 'Night de ' + shLen('N') + ' h' : 'de ' + hcLen('') + ' h'}`;
  // procesos cuyo total incluye horas indirectas (regla 2)
  const IND = {
    TLC1: [{ k: 'toTot', ind: ['toSup', 'toDock', 'toLead', 'toPS'] }, { k: 'rcv', ind: ['rcvSup', 'ibPS', 'ibLead'] }, { k: 'sort', ind: ['sortSup'] }],
    QYY7: [{ k: 'toTot', ind: ['toSup', 'toDock', 'toLead', 'toPS'] }],
  };
  function finSnaps(wh, span, from, to) {
    return Object.values(allSnaps()).filter(s => s.wh === wh && s.span === span && s.final && !s.empty && (!from || s.start >= from) && (!to || s.start <= to))
      .sort((a, b) => a.start < b.start ? -1 : 1);
  }
  // cambio de nivel: el corte que mejor separa "antes" y "después" (mín. 4 antes y 3 después), si es claro y sigue vigente
  function levelShift(P) {
    const n = P.length; if (n < 7) return null;
    let best = null;
    for (let k = 4; k <= n - 3; k++) {
      const a = P.slice(0, k).map(p => p.v), b = P.slice(k).map(p => p.v), ma = avg(a), mb = avg(b), sa = stdev(a) || 0, sb = stdev(b) || 0;
      const sp = Math.sqrt(((a.length - 1) * sa * sa + (b.length - 1) * sb * sb) / (n - 2));
      if (!sp || !ma) continue;
      const t = Math.abs(mb - ma) / (sp * Math.sqrt(1 / a.length + 1 / b.length));
      if (!best || t > best.t) best = { k, t, ma, mb, from: P[k].s, n2: b.length };
    }
    if (!best || best.t < 2.5 || Math.abs(best.mb - best.ma) / Math.abs(best.ma) < 0.08) return null;
    const last = P[n - 1].v; if (Math.abs(last - best.mb) > Math.abs(last - best.ma)) return null;
    return Object.assign(best, { dir: best.mb < best.ma ? 'down' : 'up' });
  }
  // A · filtro: ¿el movimiento es real o es variación normal? (P = [{v, s}] con % to Plan, o rate si FCLM no tiene meta)
  function signalOf(pts, hasPlan, span) {
    const P = pts.filter(p => p.v != null && isFinite(p.v)), g = P.map(p => p.v), bad = [], good = [];
    if (g.length < 4) return { real: false, dir: null, few: true, t: `faltan datos: hay ${g.length} periodos cerrados y se necesitan 4` };
    const a = avg(g), last6 = g.slice(-6);
    const sh = levelShift(P);
    if (sh) { sh.lbl = pLabel(span, sh.from, true); (sh.dir === 'down' ? bad : good).push(`cambio de nivel desde ${sh.lbl} (de ~${f1(sh.ma)} a ~${f1(sh.mb)})`); }
    if (hasPlan && g.slice(-3).every(v => v < 100)) bad.push('3 periodos seguidos bajo la meta');
    if (g.length >= 6 && last6.every(v => v < a)) bad.push('6 periodos seguidos bajo su promedio');
    if (g.length >= 6 && last6.every(v => v > a)) good.push('6 periodos seguidos arriba de su promedio');
    const base = g.slice(0, -3);
    if (base.length >= 3) { const ab = avg(base), sb = stdev(base); if (sb && g.slice(-3).filter(v => v < ab - 2 * sb).length >= 2) bad.push('2 de los últimos 3 muy abajo de lo normal (más de 2 desviaciones)'); }
    const lr = linreg(g), rc = pearson(g.map((_, i) => i), g);
    if (lr && a && Math.abs(lr.m) / Math.abs(a) * 100 >= 0.4 && rc != null && Math.abs(rc) >= 0.45) (lr.m < 0 ? bad : good).push(`tendencia sostenida a la ${lr.m < 0 ? 'baja' : 'alza'}`);
    if (bad.length) return { real: true, dir: 'bad', t: bad.slice(0, 2).join('; '), all: bad, shift: sh && sh.dir === 'down' ? sh : null };
    if (good.length) return { real: true, dir: 'good', t: good.slice(0, 2).join('; '), all: good, shift: sh && sh.dir === 'up' ? sh : null };
    return { real: false, dir: null, t: 'variación normal' };
  }
  // regla 4 · cuadrante que arrastra: pérdida por turno de cada cuadrante contra el promedio de los demás
  //   (en vista por turno solo se comparan cuadrantes de ese turno; el miércoles cuenta en Front y en Back)
  function quadLoss(wh, k, span) {
    const from = iso(addDays(today0(), -(CFG.shiftDays || 35))), Q = {}, N = {};
    const shs = span === 'TD' ? ['D'] : span === 'TN' ? ['N'] : ['D', 'N'];
    for (const sh of shs) for (const s of finSnaps(wh, 'T' + sh, from)) {
      const o = s.p && s.p[k]; if (!o || !o.hp || o.dh == null) continue;
      quadsOf(s.start, sh).forEach(q => { N[q] = (N[q] || 0) + 1; Q[q] = (Q[q] || 0) + (o.dh < 0 ? -o.dh : 0); });
    }
    const L = Object.keys(N).filter(q => N[q] >= 3).map(q => ({ q, per: Q[q] / N[q], lost: Q[q], n: N[q] }));
    if (L.length < 2) return null;
    const w = L.sort((a, b) => b.per - a.per)[0], oth = avg(L.slice(1).map(x => x.per));
    if (w.per < 1 || w.per < oth * 1.5) return null;
    return Object.assign(w, { oth, excess: w.per - oth, span: /Day/.test(w.q) ? 'TD' : 'TN' });
  }
  // ⚖ ritmo vs densidad (solo procesos con meta JPH del Function Rollup)
  //   % to Plan ≈ ritmo (JPH ÷ meta JPH) × densidad (unidades por job ÷ las que asume la meta)
  //   horas: mezcla = jobs ÷ meta JPH − Hrs@Plan · ritmo = horas FR − jobs ÷ meta JPH · otros = horas PPR − horas FR
  function rdx(A, wh, k) {
    const f = frOf(wh, k);
    if (!f || f.kind !== 'JPH' || !f.plan || !A || !A.fh || !A.fj || !A.hp || !A.hpH) return null;
    const jph = A.fj / A.fh, pace = jph / f.plan * 100, pct = A.hp / A.hpH * 100, need = A.fj / f.plan;
    return { jph, meta: f.plan, pace, pct, dens: pct / pace * 100, densPts: pct - pace, mixH: need - A.hp, paceH: A.fh - need, othH: A.hpH - A.fh };
  }
  const rdxCls = r => r.pace < 95 && r.dens < 95 ? 'ambos' : r.pace < 95 ? 'ritmo' : r.dens < 95 ? 'mezcla' : 'ok';
  const RDX_L = { ambos: 'ritmo y mezcla', ritmo: 'ritmo bajo', mezcla: 'mezcla', ok: 'en orden' };
  const rdxIsMix = r => r && r.pace >= 97 && r.dens <= 95 && r.mixH > 0;
  const hOf = (v, per) => `~${hh(Math.abs(v))} h ${per} ${v > 0 ? 'perdidas' : 'ganadas'}`;
  const rdxTxt = (r, n, per) => `JPH ${f1(r.jph)} contra meta ${r.meta} (ritmo ${f1(r.pace)}%); la densidad ${r.densPts < 0 ? 'le quita' : 'le suma'} ~${f1(Math.abs(r.densPts))} pts (${f1(r.pct)}% to Plan): ${hOf(r.mixH / n, per)} por densidad y ${hOf(r.paceH / n, per)} por ritmo`;
  // procesos de andén: la primera causa a revisar es la carga, no la gente
  const DOCK = new Set(['toDock']);
  const dockAct = q => `Revisar primero la carga${q ? ' en ' + q : ''}: llegada de tráileres, tiempo esperando unidad y programa de salidas. Si la carga está bien, revisar Rate por AA${q ? ' de ese cuadrante' : ''}.`;
  // B · causas y acciones. Ventana reciente = últimos 3 periodos cerrados (riesgo y acción salen de la misma base);
  //     línea base = los CFG.decBase cerrados anteriores. Máx. 2 acciones, en orden 1 → 6
  function decide(wh, span, k, from, to) {
    const pr = procOf(wh, k); if (!pr) return null;
    const S = finSnaps(wh, span, from, to).filter(s => { const o = s.p && s.p[k]; return o && (o.v || o.h); });
    if (!S.length) return null;
    const A = S.map(s => aggSnaps([s], k)), hasPlan = A[A.length - 1].pct != null;
    const sig = signalOf(S.map((s, i) => ({ v: hasPlan ? A[i].pct : A[i].r, s: s.start })), hasPlan, span);
    const si = sig.shift ? S.findIndex(s => s.start === sig.shift.from) : -1;   // con cambio de nivel: después (máx. 7) vs antes del cambio
    const nR = si > 0 ? Math.min(7, S.length - si) : Math.max(1, Math.min(3, S.length - 2)), RS = S.slice(-nR), RA = A.slice(-nR), C = aggSnaps(RS, k);
    const dhs = RA.map(a => a.dhv).filter(x => x != null), l4 = A.slice(-4).map(a => a.pct).filter(x => x != null);
    const n3 = Math.min(3, S.length), rp = S.slice(-nR).filter(s => { const r = rdx(aggSnaps([s], k), wh, k); return r && r.pace < 95; }).map(s => pLabel(span, s.start, true));
    const out = { wh, k, pr, span, sig, acts: [], nR, nB: 0, recPct: C.pct, dhPer: dhs.length ? avg(dhs) : null, n3, rdx3: rdx(aggSnaps(S.slice(-n3), k), wh, k), rdxL: rdx(aggSnaps(S.slice(-1), k), wh, k), lastLbl: pLabel(span, S[S.length - 1].start, true), rpLow: rp,
      negR: RA.filter(a => a.dhv != null && a.dhv < 0).length, pos: RA.every(a => a.dhv != null && a.dhv > 0),
      high: hasPlan && l4.length >= 3 && avg(l4) >= (CFG.highPct || 120) ? avg(l4) : null };
    if (!sig.real || sig.dir !== 'bad' || S.length < 2) return out;
    const prevS = (si > 0 ? S.slice(0, si) : S.slice(0, -nR)).slice(-(CFG.decBase || 4)), B = aggSnaps(prevS, k); out.nB = prevS.length;
    const per = 'por ' + SPAN_N[span], R = [], n = C.n || 1, nb = B.n || 1;
    const r3 = out.rdx3; let mix = false;
    // 1 · ritmo vs densidad con la meta JPH (últimos 3 cerrados): ¿es mezcla o es la gente?
    if (r3) {
      const lowTxt = rp.length ? `; en la ventana hubo ritmo bajo en ${rp.join(', ')}` : '';
      if (rdxIsMix(r3)) { mix = true; R.push({ n: 1, mix: true, cause: `últimos ${n3}: ${rdxTxt(r3, n3, per)} → la gente va en ritmo, lo que baja es la densidad${lowTxt}`,
        act: 'Es por mezcla, no por desempeño: escalarlo al plan o pedir ajustar la meta; no mover gente por esto.', hrs: r3.mixH / n3, per }); }
      else if (r3.pace < 95 && r3.paceH > 0) R.push({ n: 1, cause: `últimos ${n3}: ${rdxTxt(r3, n3, per)}`,
        act: `Ritmo bajo (JPH al ${f1(r3.pace)}% de la meta): revisar flujo, paros y tiempo muerto (Time on Task)${r3.dens <= 95 ? '; la parte de densidad se escala al plan' : ''}.`, hrs: r3.paceH / n3, per });
    }
    // 2 · horas indirectas (Support / PS / Lead / Dock) sobre el total
    const ind = (IND[wh] || []).find(x => x.k === k);
    if (ind) {
      const share = ss => { const t = sum(ss.map(s => (s.p[k] && s.p[k].h) || 0)), i = sum(ss.map(s => sum(ind.ind.map(j => (s.p[j] && s.p[j].h) || 0)))); const d = i <= t ? t : t + i; return d ? { p: i / d * 100, t: d } : null; };
      const sc = share(RS), sb = share(prevS);
      if (sc && sb && sc.p - sb.p >= (CFG.indPts || 3)) R.push({ n: 2, cause: `las horas indirectas (${ind.ind.map(j => { const p = procOf(wh, j); return p ? p.n.replace(/^(TO|IB|Transfer Out|RC Sort)\s*/, '') : j; }).join(', ')}) subieron de ${f1(sb.p)}% a ${f1(sc.p)}% del total`,
        act: 'Revisar la asignación de Support / PS / Lead en el proceso.', hrs: (sc.p - sb.p) / 100 * sc.t / RS.length, per });
    }
    // 3 · plantilla vs volumen (en procesos con meta JPH ya lo cubre el ritmo)
    const dv = pcg(C.v / n, B.v / nb), dh = pcg(C.h / n, B.h / nb), dr = pcg(C.r, B.r);
    if (!r3 && dv != null && dh != null && dr != null && dv <= -5 && dh > dv / 2 && dr <= -2)
      R.push({ n: 3, cause: `el volumen bajó ${sgp(dv)} y las horas solo ${sgp(dh)}`, act: 'Ajustar plantilla o dar VTO en días de bajo volumen.', hrs: B.r ? Math.max(0, C.h / n - C.v / n / B.r) : null, per });
    // 4 · cuadrante que arrastra
    const qd = quadLoss(wh, k, span);
    if (qd) R.push({ n: 4, cause: `${qd.q} pierde ~${f1(qd.per)} h por turno contra ~${f1(qd.oth)} h de los demás cuadrantes (últimos ${CFG.shiftDays || 35} días)`,
      act: DOCK.has(k) ? dockAct(qd.q) : `Enfocar el coaching en ${qd.q}; revisar Rate por AA de ese cuadrante.`, hrs: qd.excess, per: `por turno de ${qd.q}`, hcSpan: qd.span });
    // 5 · saturación
    if (A.length >= 6) {
      const c = pearson(A.map(a => a.v), A.map(a => hasPlan ? a.pct : a.r));
      if (c != null && c <= -0.55) {
        const top = A.map((_, i) => i).sort((i, j) => A[j].v - A[i].v).slice(0, Math.max(2, Math.round(A.length / 3)));
        const lost = avg(top.map(i => A[i].dhv != null && A[i].dhv < 0 ? -A[i].dhv : 0));
        R.push({ n: 5, cause: `cuando sube el volumen baja la productividad (correlación ${f2(c)})`, act: 'Saturación: reforzar gente o equipo en los días pico.', hrs: lost || null, per: 'por periodo pico' });
      }
    }
    // 6 · sin causa clara
    if (!R.length) R.push({ n: 6, cause: r3 ? 'ni el ritmo (JPH) ni la densidad explican la caída: revisar las horas del proceso en el PPR' : 'no se explica por volumen, horas indirectas ni mezcla', act: DOCK.has(k) ? dockAct('') : 'Revisar en piso qué cambió (equipo, carga, ausentismo, layout).',
      hrs: out.dhPer != null && out.dhPer < 0 ? -out.dhPer : null, per });
    // v3.10: lo que "vale" una acción no puede pasar de lo que el proceso pierde contra la meta en la misma ventana
    const cap = out.dhPer != null && out.dhPer < 0 ? -out.dhPer : null;
    R.forEach(a => { if (cap != null && a.hrs != null && a.per === per && a.hrs > cap) { a.raw = a.hrs; a.hrs = cap; a.capped = true; } });
    out.acts = R.slice(0, 2);
    out.mixOnly = mix && out.acts.every(a => a.mix);
    return out;
  }
  const hh = v => v < 10 ? f1(v) : fInt(v);
  const actTxt = (a, span) => a.act + (a.hrs != null && a.hrs >= 0.5 ? ` Vale ${a.capped ? 'hasta ' : ''}~${hh(a.hrs)} h ${a.per} (${hcTxt(a.hrs, a.hcSpan || span)})${a.capped ? `, que es lo que se pierde contra la meta${a.n === 2 ? '; las horas indirectas subieron ~' + hh(a.raw) + ' h ' + a.per + ', pero no todas se recuperan en el %' : ' (el cálculo directo daba ~' + hh(a.raw) + ' h)'}` : ''}.` : '');
  const highTxt = d => d.high != null ? ` Ojo: lleva ~${f1(d.high)}% promedio en los últimos 4; un nivel tan alto suele indicar meta baja u horas cargadas a otro proceso (ej. Support). Revisar la meta antes de presentarlo como logro; las horas de más se pueden prestar a un proceso corto de gente.` : '';
  function doRow(d) {
    const r3 = d.rdx3, perN = 'por ' + SPAN_N[d.span];
    if (!d.sig.real && !rdxIsMix(r3) && rdxIsMix(d.rdxL) && d.rdxL.mixH >= 1) return { k: 'Qué hacer', lvl: 'warn', t: `Sin señal en el % todavía, pero ${d.lastLbl} fue mezcla: la gente en ritmo (${f1(d.rdxL.pace)}%) y la densidad le quitó ~${f1(-d.rdxL.densPts)} pts (${hOf(d.rdxL.mixH, '')}). No mover gente; si se repite, escalarlo al plan.`.replace('h  perdidas', 'h perdidas') + highTxt(d) };
    if (!d.sig.real && rdxIsMix(r3) && r3.mixH / d.n3 >= 1) return { k: 'Qué hacer', lvl: 'warn', t: `Sin señal en el % (variación normal), pero la densidad le quita ~${f1(-r3.densPts)} pts con la gente en ritmo (${f1(r3.pace)}%): ${hOf(r3.mixH / d.n3, perN)} por mezcla. No mover gente; documentarlo y escalarlo al plan si se repite.` + highTxt(d) };
    if (!d.sig.real) return { k: 'Qué hacer', lvl: d.high != null ? 'warn' : 'info', t: (d.sig.few ? `Todavía no: ${d.sig.t}.` : 'Variación normal: no actúes todavía; seguir monitoreando.') + highTxt(d) };
    if (d.sig.dir === 'good') return { k: 'Qué hacer', lvl: d.high != null ? 'warn' : 'good', t: `Mejora real (${d.sig.t}): documentar qué se hizo y mantenerlo.` + highTxt(d) };
    return { k: 'Qué hacer', lvl: 'bad', t: d.acts.map((a, i) => (d.acts.length > 1 ? (i + 1) + ') ' : '') + actTxt(a, d.span)).join(' ') };
  }
  // agrega las causas al "Por qué" y la 4a línea "Qué hacer"
  function withDecision(L3, d) {
    if (!L3 || !d) return L3;
    if (d.rdx3) {
      const oth = d.acts.filter(a => a.n !== 1).map(a => a.cause);
      L3[1].t = `Últimos ${d.n3} ${SPAN_P[d.span]} cerrados: ${rdxTxt(d.rdx3, d.n3, 'por ' + SPAN_N[d.span])} → ${RDX_L[rdxCls(d.rdx3)]}.${d.rdxL && d.n3 > 1 && rdxCls(d.rdxL) !== rdxCls(d.rdx3) ? ` Último (${d.lastLbl}): ritmo ${f1(d.rdxL.pace)}% · densidad ${fSign(d.rdxL.densPts)} pts → ${RDX_L[rdxCls(d.rdxL)]}.` : ''}${d.rpLow.length ? ` Ritmo bajo (JPH < 95% de la meta) en: ${d.rpLow.join(', ')}.` : ''}${oth.length ? ` Además: ${oth.join('; ')}.` : ''}`;
      L3.push(doRow(d));
      return L3;
    }
    if (d.acts.length) L3[1].t = (L3[1].t ? L3[1].t.replace(/\.?$/, '.') + ' ' : '') + `${d.sig.shift ? 'Desde el cambio (' + d.nR + ' ' + SPAN_P[d.span] + ') contra los ' + d.nB + ' anteriores' : (d.nR > 1 ? 'Últimos ' + d.nR + ' ' + SPAN_P[d.span] : 'Último ' + SPAN_N[d.span]) + ' contra el promedio de los ' + d.nB + ' anteriores'}: ${d.acts.map(a => a.cause).join('; ')}.`;
    L3.push(doRow(d));
    return L3;
  }
  // C · 🎯 Prioridades por turno: señal real a la baja + horas perdidas en 2 de los últimos 3 periodos (orden: horas en riesgo)
  //     💪 Dónde sobran horas: ganando horas en los últimos 3 cerrados y ≥105% de la meta
  const INDK = new Set(['sortSup', 'toSup', 'toLead', 'toPS', 'rcvSup', 'ibPS', 'ibLead']);   // indirectos: no "sobra" gente aunque vayan arriba de su meta
  const hzOf = sp => sp === 'M' ? 3 : sp === 'W' ? 4 : sp === 'D' ? 7 : 6;
  const spTag = sp => sp === 'TD' ? ' ☀ Día' : sp === 'TN' ? ' 🌙 Noche' : sp === 'TX' ? ' ⏸ Fuera de turno' : '';
  function priorities(nodes, spans, from, to) {
    const loss = [], gain = [];
    for (const sp of [].concat(spans)) for (const wh of nodes) {
      if (!NODES[wh]) continue;
      for (const pr of NODES[wh].procs) {
        if (pr.rc || pr.k === 'da') continue;   // totales del sitio: ya incluyen a los demás procesos
        const d = decide(wh, sp, pr.k, from, to); if (!d || d.dhPer == null) continue;
        const hz = hzOf(sp), bad = d.sig.real && d.sig.dir === 'bad';
        if (bad && d.negR * 2 >= d.nR && d.dhPer < 0) loss.push(Object.assign(d, { risk: -d.dhPer * hz, hz }));
        else if (!bad && !INDK.has(pr.k) && d.pos && d.dhPer > 0 && d.recPct != null && d.recPct >= 105) gain.push(Object.assign(d, { hz }));
      }
    }
    return { loss: loss.sort((a, b) => b.risk - a.risk).slice(0, 3), gain: gain.sort((a, b) => b.dhPer - a.dhPer).slice(0, 2) };
  }
  const prioName = d => `${d.wh} · ${d.pr.n}${spTag(d.span)}`;
  const prioTxt = d => `Se pierden ~${hh(-d.dhPer)} h por ${SPAN_N[d.span]} → ~${fInt(d.risk)} h en ${d.hz} ${SPAN_P[d.span]} (${hcTxt(d.risk, d.span)}) · ${d.sig.t}.${d.mixOnly ? ' Por mezcla: se corrige en el plan o la meta, no en piso.' : ''} Qué hacer: ${d.acts.map((a, i) => (d.acts.length > 1 ? (i + 1) + ') ' : '') + actTxt(a, d.span)).join(' ')}`;
  const gainTxt = d => `Gana ~${hh(d.dhPer)} h por ${SPAN_N[d.span]} (${hcTxt(d.dhPer, d.span)}) · ${f1(d.recPct)}% de la meta en los últimos ${d.nR}. Puede prestar gente a un proceso del mismo turno que esté corto de gente (no a uno con mezcla o plantilla de más).${d.high != null ? ' Lleva ~' + f1(d.high) + '% promedio: revisar si la meta está baja.' : ''}`;
  function prioHtml(PR, spans) {
    spans = [].concat(spans);
    const ttl = spans.length > 1 ? 'Día y Noche' : ({ M: 'mensual', W: 'semanal', D: 'diaria' }[spans[0]] || 'por turno' + spTag(spans[0]));
    const col = PR.loss.length ? LV.bad : LV.good;
    const row = (d, i, c, t) => `<div class="fct-s3r" data-pk="${esc(d.k)}" style="cursor:pointer" title="Clic para agregar el proceso a las gráficas"><b>${i + 1}. ${esc(d.wh)}<br>${esc(d.pr.n)}${esc(spTag(d.span))}</b><span><i style="background:${c}"></i>${esc(t)}</span></div>`;
    return `<div class="fct-s3 fct-prio" style="border-left-color:${col};margin-bottom:10px"><div class="fct-insh" style="color:${col}">🎯 Prioridades · ${ttl}</div>${PR.loss.length
      ? PR.loss.map((d, i) => row(d, i, LV.bad, prioTxt(d))).join('')
      : `<div class="fct-s3r"><b>Sin urgencias</b><span><i style="background:${LV.good}"></i>Ningún proceso tiene una pérdida real y sostenida en el rango: no hay que actuar.</span></div>`}
      ${PR.gain.length ? `<div class="fct-insh" style="color:${LV.good};margin-top:6px">💪 Dónde sobran horas</div>${PR.gain.map((d, i) => row(d, i, LV.good, gainTxt(d))).join('')}` : ''}</div>`;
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
    ['Front / Back', 'Front = turnos que inician de domingo a miércoles. Back = de miércoles a sábado. El miércoles cuenta en ambos. Con Día/Noche forman 4 cuadrantes (Front Night termina el jueves 05:30; Back Night, el domingo 05:30).'],
    ['Fuera de turno', 'Ventana de 05:30 a 07:00 entre el turno Noche y el Día. Se reporta aparte, no se mezcla con ningún turno.'],
    ['Assumed Capacity', 'Lo que el plan semanal espera procesar en el turno con la gente asignada.'],
    ['Break ☕', 'Paro programado (se edita en Ajustes). Si la producción se detiene en ese horario (± tolerancia) es un paro justificado: no cuenta en la proyección ni dispara alertas.'],
    ['Paro ⚠', 'La producción de un proceso casi en cero por 30 min o más fuera de break. Se detecta consultando a FCLM bloques de 15 min de las horas sospechosas, y sí genera alerta.'],
    ['% sin break', 'El % de la hora sin el tiempo parado: dice si el resto de la hora se trabajó a buen ritmo.'],
    ['Señal real', 'Un movimiento que no es casualidad: 3 periodos seguidos bajo la meta, 6 seguidos del mismo lado de su promedio, 2 de los últimos 3 a más de 2 desviaciones abajo, o una tendencia sostenida. Si no hay señal, el script dice "variación normal: no actúes todavía".'],
    ['Línea base', 'Promedio de los 4 periodos cerrados anteriores a la ventana reciente (últimos 3 cerrados; si hubo cambio de nivel, los periodos desde el cambio contra los 4 de antes). Contra ella se buscan las causas (densidad, horas indirectas, volumen vs horas).'],
    ['⚖ Ritmo', 'JPH real ÷ meta JPH (Ajustes). Dice si la gente trabaja al paso esperado, sin importar cuántas unidades trae cada job.'],
    ['⚖ Densidad (pts)', 'Puntos que la mezcla quita (−) o suma (+) al % to Plan: % to Plan − ritmo. Si el ritmo está en meta y la densidad quita puntos, es mezcla: no se corrige con gente.'],
    ['Horas por densidad / por ritmo', 'Separa las horas ganadas o perdidas: por densidad = jobs ÷ meta JPH − Hrs @ Plan; por ritmo = horas − jobs ÷ meta JPH.'],
    ['No realista (En vivo)', 'Para cerrar en meta se necesita más de 10 pts arriba de lo normal del cuadrante y el ritmo (JPH) está bajo: no se recupera con esfuerzo.'],
    ['Depende de la carga (En vivo)', 'La gente va en ritmo (JPH ≥ 95% de la meta): cerrar en meta depende de la densidad de lo que llegue. Se muestra qué densidad haría falta contra la que trae hoy.'],
    ['⚡ Hora atípica alta', 'Hora más de 50 pts arriba de lo normal del cuadrante. Sí cuenta en el cálculo, pero conviene revisarla en FCLM (horas que faltan por cargar o gente en otra función) y se muestra el cierre sin ella.'],
    ['Cierre preliminar', 'Con menos de 3 horas cerradas confiables el cierre estimado todavía puede cambiar mucho.'],
    ['Cambio de nivel', 'El proceso pasó de un nivel a otro en una fecha (ej. de ~104% a ~71% desde el 15-dic). No es un deterioro lento: hay que buscar qué cambió ese día.'],
    ['Mezcla confirmada', 'Bajan las unidades por job pero los jobs por hora se mantienen: la gente trabaja igual, cambió el tipo de carga. Se escala al plan o a la meta; no se mueve gente.'],
    ['Meta baja', 'Un proceso que promedia ≥120% en los últimos 4 periodos. Suele indicar meta desactualizada u horas cargadas a otro proceso (ej. Support).'],
    ['💪 Dónde sobran horas', 'Procesos que ganan horas en los últimos 3 periodos cerrados y van ≥105%: de ahí se puede prestar gente a un proceso del mismo turno que esté corto de gente.'],
    ['Qué hacer', 'Acción sugerida (máx. 2) con las horas que vale y su equivalente en HC. Solo aparece cuando hay señal real a la baja.'],
    ['HC equivalente', 'Horas ÷ duración real del turno: Day 12 h, Night 10.5 h; en vistas mensual/semanal/diaria se usa el promedio (11.25 h).'],
    ['🎯 Prioridades', 'Los 3 procesos (por turno con "Día vs Noche") con señal real a la baja y horas perdidas en 2 de los últimos 3 periodos, ordenados por las horas que se perderían si nada cambia. Riesgo y acción usan la misma base: el promedio de los últimos 3 cerrados.'],
    ['📣 Horas por densidad (Planeación)', 'Suma turno por turno de jobs ÷ meta JPH − Hrs @ Plan: las horas que la carga pidió de más porque trae menos unidades por job de lo que asume la meta. HC por turno = esas horas ÷ turnos ÷ duración del turno.'],
    ['📣 Meta de rate con la carga real', 'Meta JPH × unidades por job reales. Es el rate que pediría la meta si reflejara la densidad de la carga de esa semana; sirve para discutir el plan, no es una meta oficial.'],
    ['📣 Metas a revisar', 'Procesos que van ≥ 120% (o lo que diga "meta baja" en Ajustes) en la semana y en promedio con las semanas anteriores (mín. 3 semanas y 20 h en la semana). Si la meta está baja, el plan asigna gente de más; antes de cambiarla, revisar que las horas estén bien cargadas (ej. Support).'],
    ['Cierre estimado', 'Cómo cerraría el turno si sigue al ritmo de las últimas 3 horas confiables. Ya descuenta los breaks que faltan.'],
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
  const VIEWS = [['fct-trends', '📈 Tendencias'], ['fct-focus', '🔎 Enfoque'], ['fct-plan', '📋 Plan semanal'], ['fct-live', '🔴 En vivo'], ['fct-pln', '📣 Planeación'], ['fct-aa', '👤 Rate por AA']];
  function switchView(id) {
    VIEWS.forEach(v => { const e = document.getElementById(v[0]); if (e && v[0] !== id) e.style.display = 'none'; });
    if (id !== 'fct-aa') GS.set('lastView', id);
    ({ 'fct-trends': openTrends, 'fct-focus': openFocus, 'fct-plan': openPlan, 'fct-live': openLive, 'fct-pln': openPln, 'fct-aa': openAAReport })[id]();
    if (typeof updFab === 'function') updFab();
  }
  function modal(id, title) {
    let m = document.getElementById(id);
    if (m) { m.style.display = 'flex'; document.body.appendChild(m); return { m, body: m.querySelector('.fct-body'), fresh: false }; }
    m = h('div', { id, class: 'fct-ov' });
    const isView = VIEWS.some(v => v[0] === id);
    const nav = isView ? `<span class="fct-nav">${VIEWS.map(v => `<button data-view="${v[0]}" class="${v[0] === id ? 'on' : ''}">${v[1]}</button>`).join('')}</span>` : '';
    const tools = isView ? `<span class="fct-tools">${id !== 'fct-aa' ? `<button class="fct-btn" data-t="copy" title="Copia un resumen en texto para pegarlo en Quick, Slack o un correo">💬 Copiar para Quick</button><button class="fct-btn" data-t="pres" title="Modo presentación: pantalla completa, una gráfica por pantalla">🖥 Presentar</button>` : ''}<button class="fct-btn" data-t="help" title="Ayuda: qué hace cada pestaña, símbolos, breaks y reglas de turnos">❓ Ayuda</button><button class="fct-btn" data-t="upd">v${VER}</button></span>` : '';
    m.innerHTML = `<div class="fct-win"><div class="fct-hd"><b>${isView ? 'FCLM <small>v' + VER + '</small>' : title}</b>${nav}<span class="fct-acts"></span>${tools}<button class="fct-x" title="Cerrar (Esc)">✕</button></div><div class="fct-body"></div></div>`;
    if (isView) {
      m.querySelectorAll('.fct-nav [data-view]').forEach(b => b.onclick = () => switchView(b.dataset.view));
      const tc = m.querySelector('[data-t=copy]'); if (tc) tc.onclick = () => copyBrief(id);
      const tp = m.querySelector('[data-t=pres]'); if (tp) tp.onclick = () => openPresent(id);
      const th = m.querySelector('[data-t=help]'); if (th) th.onclick = () => openHelp(id);
      const tu = m.querySelector('[data-t=upd]'); if (tu) { tu.onclick = () => hasUpdate() ? installUpdate() : checkUpdate(true); updUpdBtn(); }
    }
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
    else if (!SYNC.running) { const j = staleLiveJobs(); if (j.length) sync({ jobs: j }); }
  }
  function staleLiveJobs() {
    const now = Date.now(), t = today0(), jobs = [], old = s => !s || (!s.final && now - (s.ts || 0) > 15 * 60e3);
    for (const wh of CFG.nodes) {
      if (!NODES[wh]) continue;
      if (CFG.shiftDays > 0) for (const d of [iso(addDays(t, -1)), iso(t)]) for (const sh of ['D', 'N']) {
        const { st, en } = shiftWin(d, sh); if (st.getTime() > now || en.getTime() + 2 * 3600e3 < now) continue;
        if (old(GS.get(skey(wh, 'T' + sh, d)))) jobs.push({ wh, span: 'T' + sh, start: d, r: 0 });
      }
      const sd = GS.get(skey(wh, 'D', iso(t))); if (sd && old(sd)) jobs.push({ wh, span: 'D', start: iso(t), r: 0 });
    }
    return jobs;
  }
  function selList() {
    const nodes = ST.node === 'AMB' ? CFG.nodes : [ST.node]; const out = [];
    ST.sel = [...new Set(ST.sel.map(s => String(s).includes('|') ? String(s).split('|')[1] : String(s)))];
    ST.sel.forEach((k, ki) => nodes.forEach((wh, wi) => { const pr = procOf(wh, k); if (pr) out.push({ wh, k, pr, id: wh + '|' + k, ki, wi }); }));
    return out;
  }
  // v3.11: descarga solo lo que falta del rango visible (sin forzar recarga)
  function fetchMissing(sel, mode) {
    const spans = mode === 'ALL' ? [ST.span] : mode === 'DN' ? ['TD', 'TN'] : ['T' + mode], nodes = [...new Set(sel.map(s => s.wh))];
    const jobs = rangeJobs(nodes, spans, ST.from, ST.to, { need: [...new Set(sel.map(s => s.k))] });
    if (!jobs.length) return toast('Listo: ya tenías todos los datos de ese rango.');
    if (jobs.length > 400 && !confirm(`Se van a descargar ${jobs.length} reportes. ¿Continuar?`)) return;
    toast(`Descargando ${jobs.length} periodo(s) que faltaban…`);
    sync({ jobs });
  }
  function refreshView(sel, mode, o) {
    o = o || {};
    const spans = mode === 'ALL' ? [ST.span] : mode === 'DN' ? ['TD', 'TN'] : ['T' + mode], nodes = [...new Set(sel.map(s => s.wh))];
    o = Object.assign({ need: [...new Set(sel.map(s => s.k))] }, o);
    let jobs = rangeJobs(nodes, spans, ST.from, ST.to, o);
    if (!jobs.length && !o.retryEmpty) jobs = rangeJobs(nodes, spans, ST.from, ST.to, { force: true, need: o.need });
    if (!jobs.length) { toast('No hay periodos para descargar con esos filtros.'); return; }
    if (jobs.length > 400 && !confirm(`Se van a descargar ${jobs.length} reportes. ¿Continuar?`)) return;
    sync({ jobs });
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

  const insLabel = (open, nBad) => `🧠 ${open ? 'Ocultar' : 'Ver'} detalle del análisis${nBad ? ` <span class="fct-badge">${nBad} alerta${nBad > 1 ? 's' : ''}</span>` : ''} <span class="fct-car">${open ? '▴' : '▾'}</span>`;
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
  function rdxRows(x) {
    const f = frOf(x.s.wh, x.s.k); if (!f || f.kind !== 'JPH' || !f.plan) return null;
    const S = allSnaps();
    const rows = x.d.map(pt => { const sn = S[skey(x.s.wh, x.span, pt.start)]; const r = sn && !sn.empty ? rdx(aggSnaps([sn], x.s.k), x.s.wh, x.s.k) : null; return r ? { st: pt.start, r, fin: sn.final, sn } : null; }).filter(Boolean).slice(-10);
    if (!rows.length) return null;
    const fin = rows.filter(z => z.fin).slice(-3), r3 = fin.length ? rdx(aggSnaps(fin.map(z => z.sn), x.s.k), x.s.wh, x.s.k) : null;
    return { f, rows, r3, n3: fin.length };
  }
  const rdxHead = R => R.r3 ? `últimos ${R.n3} cerrados: ritmo ${f1(R.r3.pace)}% · densidad ${fSign(R.r3.densPts)} pts → ${RDX_L[rdxCls(R.r3)]}` : 'sin periodos cerrados';
  function rdxBlock(x) {
    const R = rdxRows(x); if (!R) return '';
    const C = { ambos: LV.bad, ritmo: LV.bad, mezcla: LV.warn, ok: LV.good };
    return `<details class="fct-hd2"><summary>⚖ Ritmo vs densidad · ${esc(nm(x))} <span class="fct-mut">(${esc(rdxHead(R))})</span></summary><div class="fct-tw"><table class="fct-tbl"><thead><tr><th>Periodo</th><th>JPH</th><th>Ritmo (vs ${R.f.plan})</th><th>% to Plan</th><th>Densidad</th><th>h por densidad</th><th>h por ritmo</th><th>Lectura</th></tr></thead><tbody>
      ${R.rows.map(z => { const c = rdxCls(z.r); return `<tr><td>${esc(pLabel(x.span, z.st, true))}${z.fin ? '' : '*'}</td><td>${f1(z.r.jph)}</td><td style="color:${semColor(z.r.pace)}">${f1(z.r.pace)}%</td><td style="color:${semColor(z.r.pct)}">${f1(z.r.pct)}%</td><td style="color:${z.r.densPts < -5 ? LV.warn : z.r.densPts > 5 ? LV.good : '#d1d1d6'}">${fSign(z.r.densPts)} pts</td><td>${fSign(-z.r.mixH)}</td><td>${fSign(-z.r.paceH)}</td><td style="color:${C[c]}">${RDX_L[c]}</td></tr>`; }).join('')}</tbody></table></div>
      <div class="fct-note">Ritmo = JPH ÷ meta JPH (${R.f.plan}, se cambia en Ajustes). Densidad = puntos que la mezcla quita (−) o suma (+) al % to Plan. Horas: + ganadas, − perdidas. El % sale del PPR y el JPH del Function Rollup: puede haber una diferencia pequeña entre los dos.</div></details>`;
  }
  const insItems = items => items.map(t => `<div class="fct-in"><i style="background:${LV[t.lvl]}"></i>${esc(t.t)}</div>`).join('');

  // ¿FCLM trae rate del año pasado (YOY) en el histórico guardado? Si no, la métrica no se ofrece
  function hasYoy() { return Object.values(allSnaps()).some(s => s.p && Object.values(s.p).some(o => o && o.yr)); }
  const trendMetrics = () => Object.keys(METRICS).filter(k => k !== 'pl' && (k !== 'yoy' || hasYoy()));
  function renderTrends() {
    const m = document.getElementById('fct-trends'); if (!m) return;
    if (!trendMetrics().includes(ST.metric)) { ST.metric = 'pct'; saveUI(); }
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
      <button class="fct-btn pri" data-a="sync" title="Descarga lo que falte del rango y filtros que ves; si ya está todo, lo vuelve a cargar">${SYNC.running ? '⏹ Detener' : '⟳ Actualizar'}</button>
      <button class="fct-btn" data-a="xls">⬇ Excel</button>

      <button class="fct-btn" data-a="cfg" title="Opcional: el script funciona sin tocar nada aquí">⚙ Ajustes</button>`;
    acts.querySelector('[data-a=sync]').onclick = () => { if (SYNC.running) { SYNC.cancel = true; toast('Deteniendo después de las consultas en curso…'); } else refreshView(sel, mode); };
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
        <span class="fct-lb">Métrica</span><select id="fct-met">${trendMetrics().map(k => `<option value="${k}" ${k === ST.metric ? 'selected' : ''}>${METRICS[k].n}</option>`).join('')}</select>
        <span class="fct-lb">Desde</span><input type="date" id="fct-from" value="${ST.from}">
        <span class="fct-lb">Hasta</span><input type="date" id="fct-to" value="${ST.to}">
        <button class="fct-btn pri" id="fct-go" title="Aplica las fechas y descarga lo que falte de ese rango (también con Enter)">🔍 Buscar</button>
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
    // v3.11: las fechas se aplican con 🔍 Buscar (o Enter), no al cambiar cada una
    const inF = body.querySelector('#fct-from'), inT = body.querySelector('#fct-to'), go = body.querySelector('#fct-go');
    const markT = () => go.classList.toggle('pulse', inF.value !== ST.from || inT.value !== ST.to);
    inF.onchange = markT; inT.onchange = markT; inF.oninput = markT; inT.oninput = markT;
    const runT = () => {
      let f = inF.value, t = inT.value;
      if (!f || !t) return toast('Elige la fecha Desde y Hasta.');
      if (f > t) [f, t] = [t, f];
      ST.from = f; ST.to = t; saveUI(); renderTrends();
      if (SYNC.running) return toast('Ya hay una descarga en curso; al terminar, pulsa 🔍 Buscar otra vez si falta algo.');
      fetchMissing(sel, mode);
    };
    go.onclick = runT;
    [inF, inT].forEach(x => x.onkeydown = e => { if (e.key === 'Enter') { e.preventDefault(); runT(); } });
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
    // v3.9: periodos guardados pero sin renglones del proceso (antes se veían como huecos sin explicación)
    const noRows = [];
    if (mode === 'ALL') SER.forEach(x => x.d.forEach(p => { if (!p.empty && !p.has && !(x.s.pr && x.s.pr.rc && p.val != null)) noRows.push({ x, p }); }));
    const noRowLbl = [...new Set(noRows.map(z => z.p.label))];
    const noRowTried = noRows.length && noRows.every(z => z.p.sv === VER);
    const noRowTxt = noRows.length && !SYNC.running ? `<div class="fct-warn">⚠ ${esc([...new Set(noRows.map(z => z.x.s.pr.n))].join(' / '))}: el reporte de FCLM de <b>${esc(noRowLbl.slice(0, 8).join(', '))}</b>${noRowLbl.length > 8 ? ' y ' + (noRowLbl.length - 8) + ' más' : ''} quedó guardado sin renglones de ese proceso, por eso la gráfica no tiene punto ahí.
        ${noRowTried ? ' Ya se volvió a pedir con esta versión y FCLM lo sigue mandando sin ese proceso; si los días de ese mes están descargados, el mes se arma con ellos (Ajustes → días hacia atrás).' : ''} <a href="#" id="fct-redo">Volver a descargar esos ${SPAN_P[ST.span]}</a>.</div>` : '';
    // v3.10: hay volumen y horas pero FCLM no tiene meta → no hay % to Plan ni horas ganadas/perdidas
    const planM = ST.metric === 'pct' || ST.metric === 'dh';
    const noPl = planM ? SER.flatMap(x => x.d.filter(p => p.noPl && p.val == null && !(x.s.pr && x.s.pr.rc)).map(p => ({ x, p }))) : [];
    const noPlTxt = noPl.length ? `<div class="fct-warn">ⓘ <b>Sin meta en FCLM:</b> ${[...new Set(noPl.map(z => z.x.s.pr.n))].map(n => { const l = [...new Set(noPl.filter(z => z.x.s.pr.n === n).map(z => z.p.label))]; return esc(n) + ' en ' + esc(l.slice(0, 8).join(', ')) + (l.length > 8 ? ' y ' + (l.length - 8) + ' más' : ''); }).join(' · ')}. Hay volumen y horas, pero FCLM no tenía meta (Plan Productivity) en ese ${SPAN_N[ST.span]}, así que no hay ${esc(M.n)}. No es un hueco de descarga: cambia a Volumen, Horas o Rate para verlo.</div>` : '';
    const fin = st => SER.every(x => { const p = x.d.find(q => q.start === st); return !p || p.final; });
    const labels = starts.map(st => pLabel(ST.span, st, true) + (fin(st) ? '' : '*'));
    const winOf = st => mode === 'ALL' ? '' : mode === 'DN' ? ` · ☀ ${shiftWinTxt(st, 'D')} · 🌙 ${shiftWinTxt(st, 'N')}` : ` · ${SHIFT_TAG[mode].trim()} ${shiftWinTxt(st, mode)}`;
    const ttTitle = items => items.length ? labels[items[0].dataIndex] + winOf(starts[items[0].dataIndex]) : '';
    const ttCut = c => { const x = c.dataset.fx; const p = x && x.mp[starts[c.dataIndex]]; return x ? cutTxt(p) + (p && p.dd ? ' (armado con ' + p.dd + ' días)' : '') : ''; };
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
      if (!g.length) return `<div class="fct-kpi" style="border-left-color:${x.col}"><div class="fct-kn">${esc(nm(x))}</div><div class="fct-kv" style="color:#636366;font-size:14px">${planM && x.d.some(p => p.noPl) ? 'sin meta en FCLM' : 'sin datos'}</div></div>`;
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
    const tbl = `<div class="fct-tw"><table class="fct-tbl"><thead><tr><th>Proceso · ${esc(M.n)}</th>${labels.map((l, i) => `<th title="${esc(winOf(starts[i]).replace(/^ · /, ''))}">${esc(l)}</th>`).join('')}<th class="sep">Promedio</th><th>Mejor</th><th>Peor</th><th>Δ vs ant.</th><th>Pendiente / ${SPAN_N[ST.span]}</th><th>Tendencia</th></tr></thead><tbody>
      ${SER.map(x => {
        const g = x.vals.filter(v => v != null);
        const cells = x.vals.map((v, i) => { const pc = x.pct[i]; const c = v == null ? '#48484a' : isPctM(ST.metric) ? semColor(v) : (pc != null ? semColor(pc) : '#f5f5f7'); const np = v == null && planM && x.mp[starts[i]] && x.mp[starts[i]].noPl; return `<td style="color:${c}" title="${np ? 'FCLM no tenía meta en este periodo' : pc != null ? '% to Plan ' + f1(pc) + '%' : ''}">${np ? '<span style="font-size:10px">sin meta</span>' : M.f(v)}</td>`; }).join('');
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
    const shiftHelp = mode === 'ALL' ? '' : `<br><span class="fct-mut">Turno Día 07:00–19:00 · Noche 19:00–05:30 (cuenta en la fecha en que inicia) · fuera de turno 05:30–07:00. Front = turnos que inician de domingo a miércoles; Back = de miércoles a sábado (el miércoles cuenta en ambos).</span>`;
    const insBox = `<div id="fct-insbox" class="fct-ins" style="${ST.insOpen ? '' : 'display:none'}">
        <div class="fct-insmeta"><b>${esc(M.n)}:</b> ${esc(M.d)}${shiftHelp}</div>
        ${insBlocks.map(b => `<div class="fct-insg"><div class="fct-insh" style="color:${b.col}">${esc(b.t)}</div>${insItems(b.items)}</div>`).join('')}${rkTxt}
        ${dowOk ? `<div class="fct-card" style="margin-top:8px"><div class="fct-sec">${esc(nm(SER[0]))}: promedio por día de la semana</div><div class="fct-cv" style="min-height:220px"><canvas id="fct-c3"></canvas></div></div>` : ''}
        <div class="fct-note" style="margin-top:8px">¿Algún término no queda claro? <a href="#" id="fct-glo">Ver glosario</a></div></div>`;

    const s3 = SER.slice(0, 8).map(x => { const L = summary3Series(x.s.wh, x.span, x.s.k, ST.from, ST.to); return L ? sum3Html(nm(x), x.col, L) : ''; }).join('');
    const rdxHtml = SER.slice(0, 8).map(rdxBlock).join('');
    const c2title = mode === 'DN' ? 'Promedio por cuadrante (Front Day · Front Night · Back Day · Back Night)'
      : `${pm === 'jphPct' ? 'JPH/UPH % vs meta' : '% to Plan'} · semáforo (≥${CFG.green}% verde · ≥${CFG.yellow}% amarillo)`;
    const prSpans = mode === 'DN' ? ['TD', 'TN'] : mode === 'ALL' ? [ST.span] : ['T' + mode];
    main.innerHTML = `${missTxt}${noRowTxt}${noPlTxt}${prioHtml(priorities(nodes, prSpans, ST.from, ST.to), prSpans)}<div class="fct-kpis">${kpis}</div>
      <div class="fct-grid2">
        <div class="fct-card"><div class="fct-sec">${esc(M.n)} · ${mode === 'ALL' ? { M: 'Mensual', W: 'Semanal', D: 'Diaria' }[ST.span] : 'por turno'}</div><div class="fct-cv"><canvas id="fct-c1"></canvas></div></div>
        <div class="fct-card"><div class="fct-sec">${c2title}</div><div class="fct-cv"><canvas id="fct-c2"></canvas></div></div>
      </div>
      ${s3 ? `<div class="fct-s3g">${s3}</div>${SER.length > 8 ? '<div class="fct-note">Resumen corto de los primeros 8; el detalle de todos está abajo.</div>' : ''}` : ''}
      ${rdxHtml}${tbl}
      ${starts.some(st => !fin(st)) ? '<div class="fct-note">* Periodo en curso (dato parcial, se actualiza en cada sincronización).</div>' : ''}
      ${SER.some(x => x.d.some(p => p.dd)) ? '<div class="fct-note">Algunos meses se armaron sumando sus días cerrados porque el reporte mensual de FCLM no traía ese proceso (pasa el mouse sobre el punto para verlo).</div>' : ''}
      ${insButton('fct-insbox', !!ST.insOpen, nBad)}
      ${insBox}`;
    const gl = main.querySelector('#fct-glo'); if (gl) gl.onclick = e => { e.preventDefault(); openGlossary(); };
    main.querySelectorAll('.fct-prio [data-pk]').forEach(r => r.onclick = () => { const k = r.dataset.pk; if (!ST.sel.includes(k)) { ST.sel.push(k); if (ST.sel.length > 10) ST.sel.shift(); saveUI(); renderTrends(); } });
    const rt = main.querySelector('#fct-retry'); if (rt) rt.onclick = e => { e.preventDefault(); refreshView(sel, mode, { retryEmpty: true }); };
    const rd = main.querySelector('#fct-redo'); if (rd) rd.onclick = e => {
      e.preventDefault();
      const jobs = [...new Map(noRows.map(z => [z.x.s.wh + '|' + z.p.start, { wh: z.x.s.wh, span: ST.span, start: z.p.start, r: 0 }])).values()];
      if (jobs.length) sync({ jobs });
    };

    const C = getChart();
    if (!C) { main.querySelectorAll('.fct-cv').forEach(e => { e.innerHTML = '<div class="fct-empty">No se pudo cargar Chart.js (revisa que Tampermonkey permita el @require). El Excel sigue funcionando.</div>'; }); return done(); }
    C.defaults.color = '#c7c7cc'; C.defaults.font.family = "-apple-system,'Segoe UI',Roboto,sans-serif";
    const grid = { color: 'rgba(255,255,255,.06)' };
    const legend = { position: 'bottom', labels: { boxWidth: 10, font: { size: 10.5 }, filter: it => !/· (plan|tendencia)$/.test(it.text) } };
    const ds = [];
    SER.forEach(x => {
      ds.push({ fx: x, label: nm(x), data: x.vals, borderColor: x.col, backgroundColor: x.col, borderDash: x.dash ? [6, 4] : [], tension: .25, spanGaps: true, pointRadius: 3, borderWidth: 2, pointStyle: x.dash ? 'triangle' : 'circle' });
      if (x.plan.some(v => v != null)) ds.push({ label: nm(x) + ' · plan', data: x.plan, borderColor: hexA(x.col, .7), borderDash: [2, 3], borderWidth: 1, pointRadius: 0, spanGaps: true });
      if (ST.trend && x.lr) ds.push({ label: nm(x) + ' · tendencia', data: x.vals.map((_, i) => x.lr.at(i)), borderColor: hexA(x.col, .55), borderDash: [6, 4], borderWidth: 1.5, pointRadius: 0 });
    });
    if (isPctM(ST.metric)) ds.push({ label: 'Meta 100%', data: starts.map(() => 100), borderColor: 'rgba(255,255,255,.35)', borderDash: [4, 4], borderWidth: 1, pointRadius: 0 });
    CH.push(new C(main.querySelector('#fct-c1'), { type: 'line', data: { labels, datasets: ds },
      options: { responsive: true, maintainAspectRatio: false, animation: false, interaction: { mode: 'index', intersect: false },
        plugins: { legend, tooltip: { callbacks: { title: ttTitle, label: c => { const p = c.dataset.fx && c.dataset.fx.mp[starts[c.dataIndex]]; return c.dataset.label + ': ' + (c.raw == null ? (planM && p && p.noPl ? 'sin meta en FCLM' : '—') : M.f(c.raw)) + ttCut(c); } } } },
        scales: { x: { grid }, y: { grid, ticks: { callback: v => M.f(v) } } } } }));
    if (mode === 'DN') {
      const qd = sel.slice(0, 5).map((s, i) => { const q = quadStats(s.wh, s.k, ST.metric, ST.from, ST.to); const col = PALETTE[i % PALETTE.length];
        return { label: s.wh + ' ' + s.pr.n, data: q.map(z => M.sum ? (z.n ? z.tot / z.n : null) : z.avg), borderColor: col, borderWidth: 2, borderRadius: 3, backgroundColor: q.map(z => isPctM(ST.metric) ? hexA(semColor(z.avg), .7) : hexA(col, .6)) }; });
      CH.push(new C(main.querySelector('#fct-c2'), { type: 'bar', data: { labels: ['Front Day', 'Front Night', 'Back Day', 'Back Night'], datasets: qd },
        options: { responsive: true, maintainAspectRatio: false, animation: false, plugins: { legend }, scales: { x: { grid }, y: { grid, ticks: { callback: v => M.f(v) } } } } }));
    } else {
      const ds2 = SER.map(x => ({ fx: x, label: nm(x), data: x.pct, borderColor: x.col, borderWidth: 2, borderRadius: 3, backgroundColor: x.pct.map(v => v == null ? 'transparent' : hexA(semColor(v), .7)) }));
      CH.push(new C(main.querySelector('#fct-c2'), { type: 'bar', data: { labels, datasets: ds2 },
        options: { responsive: true, maintainAspectRatio: false, animation: false,
          plugins: { legend, tooltip: { callbacks: { title: ttTitle, label: c => { const p = c.dataset.fx && c.dataset.fx.mp[starts[c.dataIndex]]; return c.dataset.label + ': ' + (c.raw == null ? (p && p.noPl ? 'sin meta en FCLM' : '—') : f1(c.raw) + '%') + ttCut(c); } } } },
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

  const HELP_VIEWS = [
    ['fct-trends', '📈 Tendencias', '🎯 Prioridades arriba (qué atender primero y cuántas horas vale). Cada proceso trae Cómo vamos · Por qué · Hacia dónde · Qué hacer. La productividad mensual, semanal, diaria o por turno de cada proceso, con su tendencia. Elige la vista (M/W/D), el nodo, la métrica y los procesos. ⟳ Actualizar descarga lo que falte del rango; ⬇ Excel exporta todo; ⚙ Ajustes es opcional.'],
    ['fct-focus', '🔎 Enfoque', 'Un proceso, una métrica y un cuadrante. Compara el periodo A contra el B (o contra el anterior), turno por turno y por cuadrante.'],
    ['fct-plan', '📋 Plan semanal', 'Carga el PDF o Excel del plan de la semana (WK) y compara el plan contra el real por día y turno. Histórico compara varias semanas.'],
    ['fct-live', '🔴 En vivo', 'El turno en curso: % del turno, contra lo normal del mismo cuadrante (últimas 6 semanas) y cierre estimado. Hora por hora está plegado abajo. Se revisa solo y avisa si algo cae; los breaks no generan alertas.'],
    ['fct-pln', '📣 Planeación', 'Lo que no se arregla en piso, listo para escalar: horas perdidas por densidad (mezcla) en HC y la meta de rate que corresponde a la carga real; metas a revisar (procesos ≥ 120% sostenido, con sus horas de Support) y, aparte, lo que sí es de piso (horas perdidas por ritmo). Elige la semana; 💬 Copiar lo deja listo para correo o Slack.'],
    ['fct-aa', '👤 Rate por AA', 'Excel semanal con el rate de cada asociado por proceso, filtrable por turno o cuadrante.'],
  ];
  function openHelp(view, sec) {
    const { body } = modal('fct-hlp', '❓ Ayuda');
    const row = (a, b) => `<tr><td><b>${a}</b></td><td>${b}</td></tr>`;
    const brk = CFG.nodes.map(wh => row(wh, `Day ☀ ${esc(breaksOf(wh, iso(today0()), 'D').map(b => b.lbl).join(', ') || 'sin breaks')} · Night 🌙 ${esc(breaksOf(wh, iso(today0()), 'N').map(b => b.lbl).join(', ') || 'sin breaks')}`)).join('');
    const V = HELP_VIEWS.find(v => v[0] === view);
    const det = (id, t, html, open) => `<details class="fct-hd2" ${open ? 'open' : ''} data-s="${id}"><summary>${t}</summary>${html}</details>`;
    body.innerHTML = `<div class="fct-hlp">
      ${V ? `<div class="fct-ins" style="margin-bottom:10px"><b>${V[1]}</b> · ${esc(V[2])}</div>` : ''}
      ${det('tabs', 'Qué hace cada pestaña', `<table class="fct-tbl fct-glo">${HELP_VIEWS.map(v => row(v[1], esc(v[2]))).join('')}</table>`, !V && !sec)}
      ${det('sym', 'Símbolos y colores', `<table class="fct-tbl fct-glo">
        ${row('Verde / amarillo / rojo', `% de la meta: verde ≥ ${CFG.green}%, amarillo ≥ ${CFG.yellow}%, rojo debajo. En el plan semanal: ${CFG.planGreen}% / ${CFG.planYellow}%.`)}
        ${row('*', 'Periodo en curso: el dato todavía cambia. El tooltip dice hasta qué hora llega (ej. datos hasta 21:15).')}${row('Fecha de un Night', 'Es el turno que INICIA ese día: Lun 21-Dic 🌙 = lunes 19:00 → martes 05:30. El tooltip muestra la ventana completa.')}
        ${row('⏳', `Hora en curso, o cerrada hace menos de ${CFG.liveSettle || 20} min (FCLM la sigue cargando). No entra en la proyección.`)}
        ${row('☕', 'Break: paro justificado. En esa hora solo cuenta la parte sin break; no dispara alertas.')}
        ${row('⚠', 'Revisar: paro sin break programado, o una hora atípica (2.5 veces arriba o abajo del turno).')}
        ${row('Celda gris', `Menos de ${CFG.liveMinH || 0.5} h pagadas en la hora: el % no es confiable.`)}
        ${row('Línea punteada', 'Con "Ambos": QYY7 (TLC1 va en línea sólida).')}
        ${row('Número rojo en el icono', 'Alertas del turno en curso.')}
        ${row('Borde verde en el icono', 'Hay una versión nueva en GitHub.')}</table>`, !sec || sec === 'sym')}
      ${det('brk', 'Breaks y paros (En vivo)', `<div class="fct-note" style="margin:4px 0 8px">Cuando una hora tiene break programado o sale baja, el script le pide a FCLM esa hora en bloques de 15 min. Si la producción queda casi en cero (menos del 15% de lo normal):
        <br>• cerca de un break (± ${CFG.stopTol != null ? CFG.stopTol : 15} min) → <b>☕ break justificado</b>: se descuenta de la hora, de la proyección y de las alertas;
        <br>• fuera de break y por ${CFG.stopMin || 30} min o más → <b>⚠ paro no programado</b>: genera alerta (falta de carga, de gente o del sistema).
        <br>El cierre estimado también descuenta los breaks que faltan. Si durante el break las horas pagadas siguen corriendo, el script lo detecta y lo toma en cuenta.</div>
        <table class="fct-tbl fct-glo">${brk}</table><div class="fct-note"><a href="#" id="hl-set">Editar horarios de break en Ajustes</a></div>`, sec === 'brk' || view === 'fct-live')}
      ${det('turnos', 'Turnos y cuadrantes', `<table class="fct-tbl fct-glo">
        ${row('Day ☀', '07:00 a 19:00.')}${row('Night 🌙', '19:00 a 05:30 del día siguiente; cuenta en la fecha en que inicia.')}
        ${row('Fuera de turno', '05:30 a 07:00. Se reporta aparte.')}
        ${row('Front', 'Turnos que inician de domingo a miércoles (Front Day: dom 07:00 → mié 19:00 · Front Night: dom 19:00 → jue 05:30).')}
        ${row('Back', 'Turnos que inician de miércoles a sábado (Back Day: mié 07:00 → sáb 19:00 · Back Night: mié 19:00 → dom 05:30).')}
        ${row('Miércoles', 'Cuenta completo en Front y en Back.')}</table>`, false)}
      ${det('glo', 'Glosario', `<table class="fct-tbl fct-glo">${GLOSARIO.map(g => row(esc(g[0]), esc(g[1]))).join('')}</table>
        <div class="fct-sec" style="margin-top:10px">Procesos</div><table class="fct-tbl fct-glo">${CFG.nodes.flatMap(wh => NODES[wh].procs.map(p => row(wh + ' · ' + esc(p.n), esc(p.d)))).join('')}</table>`, sec === 'glo')}
      <div class="fct-note" style="margin-top:10px">FCLM Tendencias v${VER} · ¿Dudas o algo raro? Usa 💬 Copiar para Quick y pégalo en Quick.</div></div>`;
    const hs = body.querySelector('#hl-set'); if (hs) hs.onclick = e => { e.preventDefault(); openSettings(); };
    if (sec) { const d = body.querySelector(`details[data-s="${sec}"]`); if (d) setTimeout(() => d.scrollIntoView({ block: 'start' }), 30); }
  }
  function openGlossary() { openHelp(null, 'glo'); }

  // 🧪 Verificar datos: ¿"Productividad DA" (RC Summary) y "DA Bldg to Bldg" son el mismo número? ¿hay YOY?
  function verifyData() {
    const S = Object.values(allSnaps()).filter(s => !s.empty && s.final && s.p && (s.span === 'D' || s.span === 'W' || s.span === 'M'));
    const close = (a, b, tol) => a != null && b != null && Math.abs(a - b) <= Math.max(Math.abs(a), Math.abs(b)) * tol;
    const out = [];
    for (const wh of CFG.nodes) {
      const both = S.filter(s => s.wh === wh && s.p.rcDA && s.p.da && (s.p.rcDA.v || s.p.rcDA.h) && (s.p.da.v || s.p.da.h));
      if (!both.length) { out.push({ lvl: 'info', t: `${wh}: no hay periodos cerrados con los dos renglones de DA para comparar.` }); continue; }
      const same = both.filter(s => close(s.p.rcDA.v, s.p.da.v, 0.005) && close(s.p.rcDA.h, s.p.da.h, 0.005));
      const pctSame = both.filter(s => s.p.rcDA.pct != null && s.p.da.pct != null && Math.abs(s.p.rcDA.pct - s.p.da.pct) <= 0.5).length;
      const share = same.length / both.length * 100;
      const ex = both.find(s => !same.includes(s));
      out.push({ lvl: share >= 95 ? 'warn' : 'good', t: `${wh} · DA: en ${same.length} de ${both.length} periodos (${f1(share)}%) "Productividad DA" y "DA Bldg to Bldg" tienen el mismo volumen y horas; % to Plan igual en ${pctSame}. `
        + (share >= 95 ? 'Son el mismo número: se puede quitar "DA Bldg to Bldg (total)".' : `Son distintos, conviene conservar los dos.${ex ? ` Ej. ${pLabel(ex.span, ex.start, true)}: volumen ${fInt(ex.p.rcDA.v)} vs ${fInt(ex.p.da.v)}, horas ${f1(ex.p.rcDA.h)} vs ${f1(ex.p.da.h)}.` : ''}`) });
    }
    const withP = S.filter(s => Object.values(s.p).some(o => o && (o.v || o.h)));
    const withY = withP.filter(s => Object.values(s.p).some(o => o && o.yr));
    out.push({ lvl: withY.length ? 'good' : 'warn', t: `YOY: ${withY.length} de ${withP.length} periodos cerrados traen rate del año pasado. ` + (withY.length ? 'La métrica "Rate vs año pasado" sí funciona.' : 'FCLM no trae YOY: la métrica queda oculta en Tendencias.') });
    return out;
  }
  function openSettings() {
    const { body } = modal('fct-set', '⚙ Ajustes <small>opcional</small>');
    const fr = CFG.nodes.flatMap(wh => NODES[wh].fr.map(f => ({ wh, f, pr: procOf(wh, f.k) })));
    const nS = Object.keys(allSnaps()).length;
    body.innerHTML = `<div class="fct-form">
      <div class="fct-note">Todo aquí es opcional: el script funciona con estos valores sin tocar nada.</div>
      <label><input type="checkbox" id="s-auto" ${CFG.autoSync ? 'checked' : ''}> Sincronizar sola cada <input type="number" id="s-hrs" min="1" max="48" value="${CFG.syncHours}"> horas</label>
      <label>Semáforo tendencias: verde ≥ <input type="number" id="s-g" value="${CFG.green}"> amarillo ≥ <input type="number" id="s-y" value="${CFG.yellow}"></label>
      <label>Semáforo plan semanal: verde ≥ <input type="number" id="s-pg" value="${CFG.planGreen}"> amarillo ≥ <input type="number" id="s-py" value="${CFG.planYellow}"></label>
      <div class="fct-sec">🔴 En vivo: breaks y paros</div>
      <div class="fct-note">Horarios en 24 h, separados por coma (ej. 23:30-00:00, 03:00-03:30). Si la producción se detiene en ese horario (± tolerancia) cuenta como break justificado; fuera de él, un paro igual o mayor al mínimo genera alerta.</div>
      ${CFG.nodes.map(wh => `<label>${wh} · Day ☀ <input type="text" class="s-brk" data-k="${wh}|D" style="width:180px" value="${esc((((CFG.breaks || {})[wh]) || {}).D || '')}"> Night 🌙 <input type="text" class="s-brk" data-k="${wh}|N" style="width:180px" value="${esc((((CFG.breaks || {})[wh]) || {}).N || '')}"></label>`).join('')}
      <label>Paro fuera de break: a partir de <input type="number" id="s-stop" min="15" max="120" step="15" value="${CFG.stopMin}"> min · tolerancia alrededor del break <input type="number" id="s-tol" min="0" max="30" step="5" value="${CFG.stopTol}"> min</label>
      <div class="fct-sec">Metas JPH / UPH (Function Rollup)</div>
      ${fr.map(x => `<label>${x.wh} · ${esc(x.pr ? x.pr.n : x.f.k)} (${x.f.kind}) <input type="number" class="s-frp" data-k="${x.wh}|${x.f.k}" value="${frOf(x.wh, x.f.k).plan}"></label>`).join('')}
      <details class="fct-hd2"><summary>🧪 Verificar datos</summary>
        <div class="fct-note">Revisa con el histórico guardado si "Productividad DA" y "DA Bldg to Bldg" son el mismo número y si FCLM trae datos del año pasado (YOY).</div>
        <div class="fct-row"><button class="fct-btn" id="s-ver">Revisar ahora</button></div><div id="s-verout"></div></details>
      <div class="fct-sec">🎯 Decisiones</div>
      <label>Línea base: promedio de los <input type="number" id="s-db" min="2" max="12" value="${CFG.decBase}"> periodos anteriores · horas indirectas: alerta si suben <input type="number" id="s-ip" min="1" max="20" step="0.5" value="${CFG.indPts}"> pts · posible meta baja si promedia ≥ <input type="number" id="s-hp" min="105" max="200" value="${CFG.highPct}">%</label>
      <details class="fct-hd2"><summary>Avanzado (no es necesario tocarlo)</summary>
      <label>Meses hacia atrás <input type="number" id="s-m" min="1" max="36" value="${CFG.monthsBack}"></label>
      <label>Semanas hacia atrás <input type="number" id="s-w" min="1" max="53" value="${CFG.weeksBack}"></label>
      <label>Días hacia atrás (máx. 366) <input type="number" id="s-d" min="1" max="366" value="${CFG.daysBack}"></label>
      <label>Function Rollup diario: últimos <input type="number" id="s-fr" min="0" max="366" value="${CFG.frDays}"> días <span class="fct-mut">(cada consulta pesa ~450 KB)</span></label>
      <label>Histórico por turno (Día / Noche): últimos <input type="number" id="s-sd" min="0" max="366" value="${CFG.shiftDays}"> días · Function Rollup por turno: últimos <input type="number" id="s-sfr" min="0" max="366" value="${CFG.shiftFrDays}"> días</label>
      <label><input type="checkbox" id="s-sx" ${CFG.shiftX ? 'checked' : ''}> Guardar también la ventana fuera de turno (05:30–07:00)</label>
      <label>Consultas en paralelo <input type="number" id="s-c" min="1" max="6" value="${CFG.conc}"></label>
      <label>Una hora entra al cálculo <input type="number" id="s-set" min="5" max="60" step="5" value="${CFG.liveSettle}"> min después de cerrar · mínimo <input type="number" id="s-mh" min="0.1" max="5" step="0.1" value="${CFG.liveMinH}"> h pagadas por hora</label>
      <div class="fct-row"><button class="fct-btn" id="s-redo">↻ Volver a descargar todo</button><button class="fct-btn danger" id="s-del">🗑 Borrar histórico (${nS})</button></div></details>
      <div class="fct-row"><button class="fct-btn pri" id="s-save">Guardar</button>
      <button class="fct-btn" id="s-bk">⬇ Respaldo JSON</button><label class="fct-btn">⬆ Importar JSON<input type="file" id="s-imp" accept=".json" hidden></label></div></div>`;
    const v = id => body.querySelector(id);
    v('#s-save').onclick = () => {
      Object.assign(CFG, { autoSync: v('#s-auto').checked, syncHours: +v('#s-hrs').value || 4, monthsBack: +v('#s-m').value || 13, weeksBack: +v('#s-w').value || 26,
        daysBack: Math.min(366, +v('#s-d').value || 90), frDays: +v('#s-fr').value || 0, shiftDays: Math.min(366, Math.max(0, +v('#s-sd').value || 0)), shiftFrDays: Math.max(0, +v('#s-sfr').value || 0), shiftX: v('#s-sx').checked, conc: +v('#s-c').value || 3, green: +v('#s-g').value || 100, yellow: +v('#s-y').value || 90,
        planGreen: +v('#s-pg').value || 95, planYellow: +v('#s-py').value || 85 });
      CFG.frPlan = {}; body.querySelectorAll('.s-frp').forEach(i => { CFG.frPlan[i.dataset.k] = +i.value; });
      CFG.breaks = JSON.parse(JSON.stringify(CFG.breaks || {})); body.querySelectorAll('.s-brk').forEach(i => { const [wh, sh] = i.dataset.k.split('|'); CFG.breaks[wh] = Object.assign({}, CFG.breaks[wh], { [sh]: i.value.trim() }); });
      const nv = (id, d, lo) => { const x = v(id).value; return x === '' || !isFinite(+x) ? d : Math.max(lo, +x); };
      Object.assign(CFG, { stopMin: nv('#s-stop', 30, 15), stopTol: nv('#s-tol', 15, 0), liveSettle: nv('#s-set', 20, 5), liveMinH: nv('#s-mh', 0.5, 0.1), decBase: nv('#s-db', 4, 2), indPts: nv('#s-ip', 3, 1), highPct: nv('#s-hp', 120, 105) });
      saveCfg(); toast('Ajustes guardados'); document.getElementById('fct-set').style.display = 'none'; renderTrends(); try { renderLive(); } catch (e) { /* */ }
    };
    v('#s-bk').onclick = () => {
      const o = { ver: VER, cfg: CFG, data: {} }; for (const k of GS.keys()) if (/^(S\||WP\||A\|)/.test(k)) o.data[k] = GS.get(k);
      download(new Blob([JSON.stringify(o)], { type: 'application/json' }), 'FCLM_Tendencias_respaldo_' + iso(new Date()) + '.json');
    };
    v('#s-imp').onchange = async e => {
      try { const o = JSON.parse(await e.target.files[0].text()); let n = 0; for (const k in (o.data || {})) { GS.set(k, o.data[k]); n++; } invalidate(); toast(n + ' registros importados'); renderTrends(); }
      catch (er) { toast('Archivo inválido: ' + er.message); }
    };
    v('#s-ver').onclick = () => { v('#s-verout').innerHTML = insItems(verifyData()); };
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
  function planSummary3(plan, calc) {
    const R = calc.filter(r => r.found && r.accPct != null); if (!R.length) return null;
    const green = R.filter(r => r.accPct >= CFG.planGreen).length;
    const lo = R.reduce((a, b) => b.accPct < a.accPct ? b : a), hi = R.reduce((a, b) => b.accPct > a.accPct ? b : a);
    const how = { k: 'Cómo vamos', lvl: green === R.length ? 'good' : green ? 'warn' : 'bad', t: `WK${plan.wk}: ${green} de ${R.length} flujos en verde (≥${CFG.planGreen}%). Más atrasado: ${lo.f.n} (${f1(lo.accPct)}%); mejor: ${hi.f.n} (${f1(hi.accPct)}%).` };
    const past = lo.withV.filter(x => x.state === 'past' && x.pct != null), parts = [];
    const d = avg(past.filter(x => x.c.sh === 'D').map(x => x.pct)), n = avg(past.filter(x => x.c.sh === 'N').map(x => x.pct));
    if (d != null && n != null && Math.abs(d - n) >= 5) parts.push(`el turno ${d > n ? 'Día' : 'Noche'} cumple mejor (${f1(Math.max(d, n))}% vs ${f1(Math.min(d, n))}%)`);
    if (past.length >= 2) { const w = past.reduce((a, b) => b.pct < a.pct ? b : a); parts.push(`el turno más bajo fue ${colLbl(w.c)} (${f1(w.pct)}%)`); }
    if (lo.accH && lo.accPH) { const rr = lo.accV / lo.accH, pr = sum(lo.withV.map(x => x.pExp)) / lo.accPH; parts.push(`el ritmo real es ${fInt(rr)} ${lo.f.u}/h contra ${fInt(pr)} del plan`); }
    const why = { k: 'Por qué', lvl: 'info', t: `${lo.f.n}: ${parts.length ? parts.join('; ') : 'aún hay pocos turnos cerrados para explicarlo'}.` };
    const fut = lo.cells.filter(x => x.state !== 'past' && x.p != null);
    let where = { k: 'Hacia dónde', lvl: 'info', t: 'La semana ya terminó o no hay turnos pendientes.' };
    if (fut.length && lo.weekP) {
      const planRest = sum(fut.map(x => x.p - (x.state === 'cur' ? (x.pExp || 0) : 0))), deficit = sum(lo.withV.map(x => x.pExp)) - lo.accV, need = planRest + deficit;
      where = { k: 'Hacia dónde', lvl: need > planRest * 1.05 ? 'bad' : 'good', t: `${lo.f.n}: para cerrar la semana en plan faltan ~${fInt(need)} ${lo.f.u} en ${fut.length} turno(s): ≈${fInt(need / fut.length)} por turno contra ${fInt(planRest / fut.length)} planeadas${need > planRest * 1.05 ? ' — hay que recuperar el atraso' : ' — va adelantado'}.` };
    }
    return [how, why, where];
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
    const ps3 = planSummary3(plan, calc);
    main.innerHTML = `<div class="fct-help"><b>WK${plan.wk}</b> · ${d0.getDate()} ${MES[d0.getMonth()]} – ${d1.getDate()} ${MES[d1.getMonth()]} ${d1.getFullYear()} · ${esc(plan.src)} · verde ≥${CFG.planGreen}% · amarillo ≥${CFG.planYellow}%</div>
      <div class="fct-kpis">${kp}</div>
      <div class="fct-card"><div class="fct-sec">Plan vs real por turno — <select id="wp-flow">${calc.filter(r => r.found).map(r => `<option value="${r.f.k}" ${r.f.k === WPS.flow ? 'selected' : ''}>${esc(r.f.n)}</option>`).join('')}</select></div><div class="fct-cv"><canvas id="wp-c1"></canvas></div></div>
      ${ps3 ? `<div class="fct-s3g">${sum3Html('🎯 En corto · plan WK' + plan.wk, '#0a84ff', ps3)}</div>` : ''}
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

  /* =====================================================================
   *  REPORTE SEMANAL: MEJOR RATE POR AA (solo descargable, sin dashboard)
   *  Fuente: Function Rollup en CSV por empleado.
   *  Por turno: una consulta Intraday por turno (Day 07:00–19:00, Night 19:00–05:30)
   *  agrupadas en Front (inicia dom–mié) / Back (inicia mié–sáb); el miércoles cuenta en ambos.
   * ===================================================================== */
  function aaAgg(text, keepAll) {
    const rows = parseCSV(text); if (!rows.length || /^\s*</.test(text)) throw new Error('FCLM no devolvió el CSV del Function Rollup');
    const H = rows[0].map(x => x.trim()); const ix = n => H.indexOf(n);
    const I = { fn: ix('Function Name'), id: ix('Employee Id'), name: ix('Name'), mgr: ix('Manager'), type: ix('Employee Type'),
      hrs: H.findIndex(x => /^Paid Hours-Total/i.test(x)), act: ix('Job Action'), jobs: ix('Jobs'), ut: ix('Unit Type'), size: ix('Size'), units: ix('Units') };
    if (I.id < 0 || I.hrs < 0 || I.jobs < 0) throw new Error('Formato inesperado del Function Rollup (CSV)');
    const E = new Map(), seenH = new Set(), seenJ = new Set();
    for (let i = 1; i < rows.length; i++) {
      const R = rows[i]; if (R.length < H.length - 1) continue;
      const id = R[I.id];
      let e = E.get(id); if (!e) { e = { id, name: R[I.name], mgr: R[I.mgr], type: R[I.type], h: 0, jobs: 0, units: 0 }; E.set(id, e); }
      const hk = id + '|' + R[I.fn];                       // horas: una vez por función
      if (!seenH.has(hk)) { seenH.add(hk); e.h += num(R[I.hrs]) || 0; }
      const jk = hk + '|' + R[I.act];                      // jobs: una vez por acción
      if (!seenJ.has(jk)) { seenJ.add(jk); e.jobs += num(R[I.jobs]) || 0; }
      if (/^total$/i.test(R[I.size]) && /^each$/i.test(R[I.ut])) e.units += num(R[I.units]) || 0;
    }
    const all = [...E.values()]; return keepAll ? all : all.filter(e => e.h > 0 && !/^0+$/.test(e.id));
  }
  const QUADS = ['Front Day', 'Front Night', 'Back Day', 'Back Night'];
  const AA_MODES = [['ALL', 'Semana completa (todos los turnos)'], ['Q4', 'Por turno: Front/Back · Day/Night por separado']].concat(QUADS.map(q => [q, 'Solo ' + q]));
  function weekShiftWins(ws) {
    const now = new Date(), out = [];
    for (let d = 0; d < 7; d++) for (const sh of ['D', 'N']) {
      const date = iso(addDays(parseISO(ws), d)); const { st, en } = shiftWin(date, sh);
      if (st >= now) continue;
      const e = new Date(Math.min(en.getTime(), now.getTime())); e.setMinutes(Math.floor(e.getMinutes() / 15) * 15, 0, 0);
      if (e > st) out.push({ date, sh, qs: quadsOf(date, sh), st, en: e, done: en <= now });
    }
    return out;
  }
  const AA_CACHE = new Map(); // solo en memoria: periodos ya cerrados no se vuelven a pedir en la misma sesión
  async function aaFetch(url, keep) {
    if (AA_CACHE.has(url)) return AA_CACHE.get(url);
    const r = aaAgg(await fetchText(url)); if (keep) AA_CACHE.set(url, r); return r;
  }
  async function aaWeekData(ws, mode, onProg) {
    mode = mode || 'ALL';
    const procs = CFG.nodes.flatMap(wh => (NODES[wh] ? NODES[wh].fr : []).map(f => ({ wh, f: frOf(wh, f.k), pr: procOf(wh, f.k), groups: [] })));
    const frBase = x => BASE() + '/reports/functionRollup?reportFormat=CSV&warehouseId=' + x.wh + '&processId=' + x.f.pid;
    const jobs = [];
    if (mode === 'ALL') procs.forEach(x => jobs.push({ x, qs: ['Semana completa'], url: frBase(x) + '&spanType=Week&startDateWeek=' + slash(ws), keep: isFinal('W', ws) }));
    else {
      const wins = weekShiftWins(ws).filter(w => mode === 'Q4' || w.qs.includes(mode));
      if (!wins.length) throw new Error('Ese turno todavía no ha empezado en la semana elegida.');
      procs.forEach(x => wins.forEach(w => jobs.push({ x, qs: mode === 'Q4' ? w.qs : [mode], url: frBase(x) + '&spanType=Intraday&startDate=' + tstamp(w.st) + '&endDate=' + tstamp(w.en), keep: w.done })));
    }
    const acc = new Map(); const qs = new Set(jobs.flatMap(j => j.qs));
    let i = 0, done = 0;
    const worker = async () => {
      while (i < jobs.length) {
        const j = jobs[i++]; const aas = await aaFetch(j.url, j.keep);
        let m = acc.get(j.x); if (!m) acc.set(j.x, m = new Map());
        for (const q of j.qs) {
          let g = m.get(q); if (!g) m.set(q, g = new Map());
          for (const e of aas) { const o = g.get(e.id); if (o) { o.h += e.h; o.jobs += e.jobs; o.units += e.units; o.n++; } else g.set(e.id, Object.assign({}, e, { n: 1 })); }
        }
        done++; if (onProg) onProg(done, jobs.length);
      }
    };
    await Promise.all(Array.from({ length: Math.min(4, Math.max(1, CFG.conc | 0)) }, worker));
    const order = mode === 'ALL' ? ['Semana completa'] : QUADS.filter(q => qs.has(q));
    for (const x of procs) {
      const m = acc.get(x) || new Map();
      x.groups = order.map(q => ({ q, aas: [...(m.get(q) || new Map()).values()].map(e => Object.assign(e, { rate: (x.f.kind === 'UPH' ? e.units : e.jobs) / e.h })) }));
    }
    return procs;
  }
  async function exportAAReport(ws, minH, mode, onProg) {
    mode = mode || 'ALL';
    const X = getXLSX(); if (!X) throw new Error('No se cargó la librería de Excel');
    const data = await aaWeekData(ws, mode, onProg);
    const byQ = mode !== 'ALL';
    const wk = amzWeek(parseISO(ws)).wk, we = iso(addDays(parseISO(ws), 6)), live = !isFinal('W', ws);
    const r1 = v => v == null || !isFinite(v) ? null : Math.round(v * 10) / 10;
    const T = q => byQ ? [q] : [];
    const modeTxt = mode === 'ALL' ? 'todos los turnos' : mode === 'Q4' ? 'por turno (Front/Back · Day/Night)' : mode;
    const wb = X.utils.book_new(); const best = new Map(); const top = []; let nAA = 0;
    const res = [[`Mejor rate por AA — WK${wk} (${ws} a ${we}) · ${modeTxt}${live ? ' · semana en curso, datos parciales' : ''}`],
      [`Solo AAs con al menos ${minH} h en el proceso${byQ ? ' dentro del turno' : ''}. Rate = UPH (unidades/hora) en RC Sort y JPH (cajas, totes o tarimas por hora) en el resto. Meta = la configurada en Ajustes.`]];
    if (byQ) res.push(['Turnos: Day 07:00–19:00 · Night 19:00–05:30 (cuenta en el día en que inicia). Front = inicia de domingo a miércoles · Back = de miércoles a sábado: el miércoles cuenta en AMBOS (por eso "Horas en estos procesos" de Mejor por AA suma ese día dos veces). La ventana 05:30–07:00 (fuera de turno) no entra en ningún turno.']);
    res.push([], ['Nodo', 'Proceso'].concat(T('Turno'), ['Tipo de rate', 'Meta', 'Rate del sitio', '% sitio vs meta', 'AAs evaluados', 'AAs en meta', '% AAs en meta', 'Mejor AA', 'Manager', 'Rate mejor AA', 'Mediana AAs', `AAs con menos de ${minH} h`]));
    for (const x of data) {
      const k = x.f.kind, plan = x.f.plan || null, name = x.wh + ' ' + (x.pr ? x.pr.n : x.f.k);
      const sh = [T('Turno').concat(['#', 'Employee Id', 'Nombre', 'Manager', 'Tipo'], byQ ? ['Turnos trabajados'] : [], ['Horas', 'Jobs', 'Unidades', 'JPH', 'UPH', `Rate (${k})`, '% vs meta', '% vs sitio'])];
      for (const g of x.groups) {
        const tH = sum(g.aas.map(e => e.h)), site = tH ? sum(g.aas.map(e => k === 'UPH' ? e.units : e.jobs)) / tH : null;
        const ok = g.aas.filter(e => e.h >= minH).sort((a, b) => b.rate - a.rate);
        const med = ok.length ? ok[Math.floor((ok.length - 1) / 2)].rate : null;
        const inM = plan ? ok.filter(e => e.rate >= plan).length : null;
        res.push([x.wh, x.pr ? x.pr.n : x.f.k].concat(T(g.q), [k, plan, r1(site), plan && site ? r1(site / plan * 100) : null, ok.length, inM, inM != null && ok.length ? r1(inM / ok.length * 100) : null,
          ok[0] ? ok[0].name : '', ok[0] ? ok[0].mgr : '', ok[0] ? r1(ok[0].rate) : null, r1(med), g.aas.length - ok.length]));
        ok.forEach((e, i) => sh.push(T(g.q).concat([i + 1, e.id, e.name, e.mgr, e.type], byQ ? [e.n] : [], [r1(e.h), e.jobs, e.units, r1(e.jobs / e.h), r1(e.units / e.h), r1(e.rate), plan ? r1(e.rate / plan * 100) : null, site ? r1(e.rate / site * 100) : null])));
        if (byQ) ok.slice(0, 10).forEach((e, i) => top.push([g.q, name, k, i + 1, e.id, e.name, e.mgr, e.n, r1(e.h), r1(e.rate), plan ? r1(e.rate / plan * 100) : null]));
        nAA += ok.length;
        ok.forEach(e => { let b = best.get(e.id); if (!b) best.set(e.id, b = { e, l: [] }); b.l.push({ name, q: g.q, k, rate: e.rate, pct: plan ? e.rate / plan * 100 : null, h: e.h }); });
      }
      const s = X.utils.aoa_to_sheet(sh);
      s['!cols'] = (byQ ? [12] : []).concat([4, 12, 28, 24, 8], byQ ? [9] : [], [8, 9, 10, 8, 8, 10, 10, 10]).map(w => ({ wch: w }));
      if (sh.length > 1) s['!autofilter'] = { ref: 'A1:' + X.utils.encode_col(sh[0].length - 1) + sh.length };
      X.utils.book_append_sheet(wb, s, name.replace(/[[\]:*?/\\]/g, '').slice(0, 31));
    }
    const aa = [...best.values()].map(b => {
      const t = b.l.slice().sort((p, q) => (q.pct == null ? -1 : q.pct) - (p.pct == null ? -1 : p.pct))[0];
      return [b.e.id, b.e.name, b.e.mgr, new Set(b.l.map(z => z.name)).size, t.name].concat(T(t.q), [t.k, r1(t.rate), r1(t.pct), r1(t.h), r1(sum(b.l.map(z => z.h)))]);
    }).sort((p, q) => (q[q.length - 3] == null ? -1 : q[q.length - 3]) - (p[p.length - 3] == null ? -1 : p[p.length - 3]));
    const ah = ['Employee Id', 'Nombre', 'Manager', 'Procesos', 'Mejor proceso (vs su meta)'].concat(T('Turno'), ['Tipo', 'Rate', '% vs meta', 'Horas en ese proceso', 'Horas en estos procesos']);
    const sa = X.utils.aoa_to_sheet([ah].concat(aa));
    sa['!cols'] = [12, 28, 24, 9, 30].concat(byQ ? [12] : [], [6, 8, 10, 12, 14]).map(w => ({ wch: w }));
    if (aa.length) sa['!autofilter'] = { ref: 'A1:' + X.utils.encode_col(ah.length - 1) + (aa.length + 1) };
    const sr = X.utils.aoa_to_sheet(res); sr['!cols'] = [6, 28].concat(byQ ? [12] : [], [8, 7, 10, 10, 9, 9, 9, 28, 24, 10, 10, 12]).map(w => ({ wch: w }));
    X.utils.book_append_sheet(wb, sa, 'Mejor por AA'); X.utils.book_append_sheet(wb, sr, 'Resumen');
    const lead = ['Resumen'];
    if (byQ) {
      const th = [['Turno', 'Proceso', 'Tipo', '#', 'Employee Id', 'Nombre', 'Manager', 'Turnos trabajados', 'Horas', 'Rate', '% vs meta']];
      const st = X.utils.aoa_to_sheet(th.concat(top));
      st['!cols'] = [12, 30, 6, 4, 12, 28, 24, 9, 8, 8, 10].map(w => ({ wch: w }));
      if (top.length) st['!autofilter'] = { ref: 'A1:K' + (top.length + 1) };
      X.utils.book_append_sheet(wb, st, 'Top 10 por turno'); lead.push('Top 10 por turno');
    }
    lead.push('Mejor por AA');
    wb.SheetNames = lead.concat(wb.SheetNames.filter(n => !lead.includes(n)));
    const sfx = mode === 'ALL' ? '' : mode === 'Q4' ? '_por_turno' : '_' + mode.replace(/\s+/g, '');
    xlsxDownload(X, wb, `Rate_por_AA_WK${wk}_${ws}${sfx}.xlsx`);
    return { aas: best.size, rows: nAA };
  }
  function openAAReport() {
    const { body } = modal('fct-aa', '👤 Mejor rate por AA <small>Excel semanal</small>');
    const cur = weekStart(today0());
    const weeks = Array.from({ length: 12 }, (_, i) => iso(addDays(cur, -7 * i)));
    const procs = CFG.nodes.flatMap(wh => NODES[wh].fr.map(f => wh + ' ' + procOf(wh, f.k).n)).join(', ');
    const md = CFG.aaMode || 'ALL';
    body.innerHTML = `<div class="fct-form">
      <div class="fct-help">Descarga un Excel con el ranking de AAs por rate de la semana: ${esc(procs)}.</div>
      <label>Semana <select id="aa-wk">${weeks.map((w, i) => `<option value="${w}" ${i === 1 ? 'selected' : ''}>${pLabel('W', w)}${i === 0 ? ' · en curso' : ''}</option>`).join('')}</select></label>
      <label>Turno <select id="aa-md">${AA_MODES.map(o => `<option value="${o[0]}" ${o[0] === md ? 'selected' : ''}>${o[1]}</option>`).join('')}</select></label>
      <div class="fct-note">Front = turnos que inician de domingo a miércoles · Back = de miércoles a sábado (el miércoles cuenta en ambos) · Day 07:00–19:00 · Night 19:00–05:30. "Por turno" agrega la hoja <b>Top 10 por turno</b>.</div>
      <label>Mínimo de horas en el proceso <input type="number" id="aa-min" min="0" step="0.5" value="${CFG.aaMinH}"> <span class="fct-mut">opcional · evita que alguien con pocos minutos salga #1</span></label>
      <div class="fct-row"><button class="fct-btn pri" id="aa-go">⬇ Descargar Excel</button><span class="fct-sync" id="aa-st"></span></div></div>`;
    const go = body.querySelector('#aa-go'), st = body.querySelector('#aa-st');
    go.onclick = async () => {
      go.disabled = true; st.textContent = 'Consultando FCLM…';
      const minH = Math.max(0, +body.querySelector('#aa-min').value || 0), mode = body.querySelector('#aa-md').value;
      try {
        const r = await exportAAReport(body.querySelector('#aa-wk').value, minH, mode, (d, t) => { st.textContent = `Consultando FCLM… ${d}/${t}`; });
        st.textContent = `Listo · ${r.aas} AAs evaluados`;
        if (minH !== CFG.aaMinH || mode !== CFG.aaMode) { CFG.aaMinH = minH; CFG.aaMode = mode; saveCfg(); }
      } catch (e) { console.error(e); st.textContent = 'Error: ' + e.message; }
      finally { go.disabled = false; }
    };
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
  /* =====================================================================
   *  ENFOQUE: comparar periodos, cuadrantes y turnos concretos de UN proceso
   *  Cuadrantes (el miércoles cuenta en AMBOS):
   *    Front Day   dom 07:00 → mié 19:00      Back Day    mié 07:00 → sáb 19:00
   *    Front Night dom 19:00 → jue 05:30      Back Night  mié 19:00 → dom 05:30
   * ===================================================================== */
  const DAYN = ['Dom', 'Lun', 'Mar', 'Mié', 'Jue', 'Vie', 'Sáb'];
  const dLbl = (date, sh) => DAYN[parseISO(date).getDay()] + ' ' + parseISO(date).getDate() + '-' + MES[parseISO(date).getMonth()] + (sh === 'D' ? ' ☀' : ' 🌙');
  const SUPMAP = { sort: ['sortSup', false], toTot: ['toSup', true], rcv: ['rcvSup', true] }; // [clave de soporte, ¿el total ya lo incluye?]
  function defFocus() {
    const a0 = addDays(weekStart(today0()), -7);
    return { wh: CFG.nodes[0], k: 'sort', m: 'pct', q: 'ALL', days: [0, 1, 2, 3, 4, 5, 6], A: { from: iso(a0), to: iso(addDays(a0, 6)) }, useB: false, B: { from: iso(addDays(a0, -7)), to: iso(addDays(a0, -1)) }, insOpen: false };
  }
  const FS = Object.assign(defFocus(), GS.get('focus', {}));
  const saveFS = () => GS.set('focus', { wh: FS.wh, k: FS.k, m: FS.m, q: FS.q, days: FS.days, A: FS.A, useB: FS.useB, B: FS.B, insOpen: FS.insOpen, view: FS.view });
  function fixFS() {
    if (!NODES[FS.wh]) FS.wh = CFG.nodes[0];
    if (!procOf(FS.wh, FS.k)) FS.k = NODES[FS.wh].def[1] || NODES[FS.wh].procs[0].k;
    if (!METRICS[FS.m] || METRICS[FS.m].fr && !frOf(FS.wh, FS.k) || FS.m === 'yoy' || FS.m === 'pl') FS.m = 'pct';
    if (FS.q !== 'ALL' && !QUADS.includes(FS.q)) FS.q = 'ALL';
    if (!Array.isArray(FS.days) || !FS.days.length) FS.days = [0, 1, 2, 3, 4, 5, 6];
    for (const r of [FS.A, FS.B]) { if (!r.from || !r.to) { const d = defFocus(); r.from = d.A.from; r.to = d.A.to; } if (r.from > r.to) { const t = r.from; r.from = r.to; r.to = t; } }
  }
  let FCH = [];
  const killFCharts = () => { FCH.forEach(c => { try { c.destroy(); } catch (e) { /* */ } }); FCH = []; };
  function focusShifts(wh, from, to, q, days, ex) {
    const S = allSnaps(), out = [], now = new Date();
    for (let d = parseISO(from), e = parseISO(to); d <= e; d = addDays(d, 1)) {
      const date = iso(d); if (days && !days.includes(d.getDay())) continue;
      if (ex && date >= ex.from && date <= ex.to) continue;
      for (const sh of ['D', 'N']) {
        const w = shiftWin(date, sh);
        if (!inQuad(date, sh, q) || w.st >= now) continue;
        const s = S[skey(wh, 'T' + sh, date)]; out.push({ date, sh, s: s && !s.empty ? s : null, miss: !s, cur: w.en > now });
      }
    }
    return out;
  }
  // el turno en curso se muestra en la tabla pero no cuenta en totales, cuadrantes ni comparaciones
  function focusPeriod(r, ex) {
    const { wh, k, m } = FS;
    const sh = focusShifts(wh, r.from, r.to, FS.q, FS.days, ex);
    const all = sh.filter(x => x.s).map(x => { const a = aggSnaps([x.s], k); return Object.assign({}, x, { a, val: aggVal(a, m, wh, k), qs: quadsOf(x.date, x.sh), rx: rdx(a, wh, k) }); }).filter(x => x.a.n || x.a.nf);
    const rows = all.filter(x => !x.cur), live = all.filter(x => x.cur);
    const quads = QUADS.map(q => { const hv = focusShifts(wh, r.from, r.to, q, FS.days, ex).filter(x => x.s && !x.cur); const ag = aggSnaps(hv.map(x => x.s), k); return { q, agg: ag, val: aggVal(ag, m, wh, k), rx: rdx(ag, wh, k) }; });
    const agg = aggSnaps(rows.map(x => x.s), k);
    return { r, ex, rows, live, miss: sh.filter(x => x.miss).length, tot: sh.length - live.length, agg, quads, rx: rdx(agg, wh, k) };
  }
  const fOver = (a, b) => a.from <= b.to && b.from <= a.to;
  // B a comparar: si se encima con A, B sin los días de A (si queda algo)
  function focusB() {
    if (!FS.useB) return { PB: null, over: false };
    const over = fOver(FS.A, FS.B);
    if (!over) return { PB: focusPeriod(FS.B), over: false };
    const PBx = focusPeriod(FS.B, FS.A);
    return PBx.agg.n ? { PB: PBx, over: true, full: focusPeriod(FS.B) } : { PB: focusPeriod(FS.B), over: true, same: true };
  }
  const fLater = () => FS.B.from > FS.A.to ? 'B' : FS.A.from > FS.B.to ? 'A' : null;   // cuál periodo es más reciente
  const perTurn = (P, m, wh, k) => { const v = aggVal(P.agg, m, wh, k); return v != null && METRICS[m].sum && P.agg.n ? v / P.agg.n : v; };
  const bLbl = P => P && P.ex ? 'B sin los días de A' : 'B';
  function focus3(PA, PB) {
    const { wh, k } = FS, pr = procOf(wh, k), a = PA.agg; if (!a.n) return null;
    const hasPlan = a.pct != null, qv = z => hasPlan ? z.agg.pct : z.agg.r, sfx = hasPlan ? '%' : '', pts = hasPlan ? ' pts' : '';
    const ex = [];
    const qa = PA.quads.filter(z => z.agg.n && qv(z) != null), lat = fLater(), bl = bLbl(PB);
    if (PB && PB.agg.n && FS.q === 'ALL') {
      // cambio en orden de tiempo: del periodo anterior al más reciente
      const ds = qa.map(z => { const zb = PB.quads.find(y => y.q === z.q); return zb && zb.agg.n && qv(zb) != null ? { q: z.q, d: lat === 'A' ? qv(z) - qv(zb) : qv(zb) - qv(z) } : null; }).filter(Boolean);
      if (ds.length) {
        const w = ds.reduce((x, y) => y.d < x.d ? y : x), b = ds.reduce((x, y) => y.d > x.d ? y : x), dir = lat === 'A' ? `de ${bl} a A` : `de A a ${bl}`;
        ex.push(`Por cuadrante, ${dir}: ` + (w.d < 0 ? `el que más empeoró es ${w.q} (${fSign(w.d)}${pts})` : 'ninguno empeoró') + (b.d > 0 && b.q !== w.q ? `; el que más mejoró, ${b.q} (${fSign(b.d)}${pts})` : '') + '.');
      }
    } else if (!PB && FS.q === 'ALL' && qa.length >= 2) {
      const lo = qa.reduce((x, y) => qv(y) < qv(x) ? y : x), hi = qa.reduce((x, y) => qv(y) > qv(x) ? y : x);
      ex.push(`El cuadrante más débil es ${lo.q} (${f1(qv(lo))}${sfx}) y el más fuerte ${hi.q} (${f1(qv(hi))}${sfx}).`);
    }
    // ⚖ ritmo vs densidad: A, B y por cuadrante
    const ra = PA.rx, rb = PB && PB.rx;
    if (ra) {
      ex.unshift(`A: ${rdxTxt(ra, a.n, 'por turno')} → ${RDX_L[rdxCls(ra)]}.` + (rb ? ` ${bl}: ritmo ${f1(rb.pace)}% · densidad ${fSign(rb.densPts)} pts → ${RDX_L[rdxCls(rb)]}.` : ''));
      if (FS.q === 'ALL') { const qq = PA.quads.filter(z => z.rx && z.agg.n).map(z => `${z.q} ${RDX_L[rdxCls(z.rx)]} (ritmo ${f1(z.rx.pace)}%, dens ${fSign(z.rx.densPts)})`); if (qq.length > 1) ex.push(`En A por cuadrante: ${qq.join(' · ')}.`); }
    }
    const lowP = PA.rows.filter(x => x.rx && x.rx.pace < 95);
    if (lowP.length) ex.push(`Turnos de A con ritmo bajo (JPH < 95% de la meta): ${lowP.map(x => dLbl(x.date, x.sh) + ' ' + f1(x.rx.pace) + '%').join(', ')}.`);
    if (PA.live.length) ex.push(`${PA.live.map(x => dLbl(x.date, x.sh)).join(', ')} sigue en curso y no se cuenta.`);
    const norm = z => Object.assign({}, z, { v: z.n ? z.v / z.n : 0, h: z.n ? z.h / z.n : 0 });
    const dhs = PA.rows.map(x => x.a.dhv).filter(x => x != null), vals = PA.rows.map(x => hasPlan ? x.a.pct : x.a.r);
    // periodo cerrado (termina antes de hoy): no se proyecta; se describe cómo fue dentro del periodo
    const closed = FS.A.to < iso(today0()) && !PA.live.length;
    let closedTxt = null;
    if (closed) {
      const g = vals.filter(x => x != null), h = Math.floor(g.length / 2);
      const worst = PA.rows.filter(x => x.a.dhv != null).sort((x, y) => x.a.dhv - y.a.dhv).slice(0, 2).filter(x => x.a.dhv < 0);
      closedTxt = `Periodo cerrado: no se proyecta.${g.length >= 4 ? ` Dentro del periodo pasó de ~${f1(avg(g.slice(0, h)))}${sfx} (primera mitad) a ~${f1(avg(g.slice(h)))}${sfx} (segunda mitad).` : ''}${worst.length && a.dhv < 0 ? ` Los que más horas perdieron: ${worst.map(x => `${dLbl(x.date, x.sh)} (${fSign(x.a.dhv)} h${x.rx ? ', ' + RDX_L[rdxCls(x.rx)] : ''})`).join(', ')}${(w => w <= 100 ? ` = ${f1(w)}% de lo perdido` : `: suman más que la pérdida neta (${fSign(a.dhv)} h) porque otros turnos ganaron horas`)(sum(worst.map(x => x.a.dhv)) / a.dhv * 100)}.` : ''}`;
    }
    const L = explain3({ name: wh + ' · ' + pr.n + (FS.q !== 'ALL' ? ' · ' + FS.q : ''), cur: Object.assign(norm(a), { dhv: a.dhv }), prev: PB && PB.agg.n ? norm(PB.agg) : null, prevLbl: bl === 'B' ? 'periodo B' : bl,
      per: 'turno', perP: 'turnos', horizon: 6, perShift: true, vals, dhPer: dhs.length ? avg(dhs) : null, extraWhy: ex.join(' '), skipVol: !!ra, closedTxt });
    if (a.dhv != null && PB && PB.agg.n && PB.agg.dhv != null && PA.agg.n !== PB.agg.n) L[0].t += ` Por turno: A ${fSign(a.dhv / a.n)} h contra ${fSign(PB.agg.dhv / PB.agg.n)} h en ${bl}.`;
    // qué hacer, con ritmo vs densidad
    if (ra && a.dhv != null && a.dhv < 0) {
      const t = rdxIsMix(ra) ? `Es mezcla: la gente va en ritmo (${f1(ra.pace)}%) y la densidad le quita ~${f1(-ra.densPts)} pts (${hOf(ra.mixH / a.n, 'por turno')}). No mover gente; escalarlo a planeación con estos datos para revisar la carga o la meta.`
        : ra.pace < 95 ? `Es ritmo: JPH al ${f1(ra.pace)}% de la meta (${hOf(ra.paceH / a.n, 'por turno')}). Revisar Time on Task${lowP.length ? ' de ' + lowP.slice(0, 3).map(x => dLbl(x.date, x.sh)).join(', ') : ''} y la asignación de gente.${ra.dens <= 95 ? ' La parte de densidad se escala al plan.' : ''}`
        : lowP.length ? `En conjunto el ritmo está en meta (${f1(ra.pace)}%), pero ${lowP.length === 1 ? 'hubo un turno' : 'hubo turnos'} con ritmo bajo: ${lowP.map(x => dLbl(x.date, x.sh)).join(', ')}. Revisarlos en Time on Task; el resto es ${ra.dens <= 95 ? 'mezcla (escalar al plan)' : 'variación normal'}.`
        : 'Ni el ritmo ni la densidad explican la pérdida: revisar las horas del proceso en el PPR (horas cargadas de más o de otro proceso).';
      L.push({ k: 'Qué hacer', lvl: 'warn', t });
    }
    return L;
  }
  function focusDetail(PA, PB) {
    const { wh, k, m } = FS, M = METRICS[m], sfx = M.u === '%' ? '%' : M.u === 'h' ? ' h' : '', out = [];
    const rng = (P, n) => `Periodo ${n}: ${P.r.from} → ${P.r.to}${P.ex ? ' (sin los días de A, porque se enciman)' : ''} · ${P.agg.n} turnos con actividad de ${P.tot}${P.miss ? ` (${P.miss} sin descargar: pulsa ⟳ Actualizar)` : ''}${P.live.length ? ` · ${P.live.map(x => dLbl(x.date, x.sh)).join(', ')} en curso, no cuenta` : ''}.`;
    out.push({ lvl: PA.miss ? 'warn' : 'info', t: rng(PA, 'A') }); if (PB) out.push({ lvl: PB.miss ? 'warn' : 'info', t: rng(PB, 'B') });
    const pt = z => z.val != null && M.sum && z.agg.n ? z.val / z.agg.n : z.val, ptT = M.sum ? ' por turno' : '';
    PA.quads.forEach(z => { const zb = PB && PB.quads.find(y => y.q === z.q); const vb = zb && zb.agg.n ? pt(zb) : null, va = z.agg.n ? pt(z) : null;
      out.push({ lvl: 'info', t: `${z.q}: ${va == null ? 'sin datos' : M.f(va) + sfx + ptT + ' (' + z.agg.n + ' turnos)'}${PB ? ` · B: ${vb == null ? '—' : M.f(vb) + sfx + ptT + ' (' + zb.agg.n + ')'}${va != null && vb != null ? ' · A − B ' + fSign(va - vb, M.f) : ''}` : ''}${z.rx && z.agg.n ? ` · ⚖ ritmo ${f1(z.rx.pace)}%, densidad ${fSign(z.rx.densPts)} pts (${RDX_L[rdxCls(z.rx)]})` : ''}` }); });
    const R = PA.rows.filter(x => x.val != null);
    if (R.length >= 3) {
      const best = R.reduce((x, y) => (M.hi === false ? y.val < x.val : y.val > x.val) ? y : x), worst = R.reduce((x, y) => (M.hi === false ? y.val > x.val : y.val < x.val) ? y : x);
      out.push({ lvl: 'info', t: `Mejor turno: ${dLbl(best.date, best.sh)} (${M.f(best.val)}${sfx}). Turno más bajo: ${dLbl(worst.date, worst.sh)} (${M.f(worst.val)}${sfx}).` });
    }
    if (R.length >= 10) {
      const by = [0, 1, 2, 3, 4, 5, 6].map(d => ({ d, v: avg(R.filter(x => parseISO(x.date).getDay() === d).map(x => x.val)) })).filter(x => x.v != null);
      if (by.length >= 4) { const lo = by.reduce((x, y) => (M.hi === false ? y.v > x.v : y.v < x.v) ? y : x), hi = by.reduce((x, y) => (M.hi === false ? y.v < x.v : y.v > x.v) ? y : x); out.push({ lvl: 'info', t: `Por día de inicio del turno: más fuerte ${DAYN[hi.d]} (${M.f(hi.v)}${sfx}), más débil ${DAYN[lo.d]} (${M.f(lo.v)}${sfx}).` }); }
    }
    const sp = SUPMAP[k]; if (sp && procOf(wh, sp[0])) {
      const snaps = PA.rows.map(x => x.s), ag = aggSnaps(snaps, sp[0]);
      if (ag.h > 0 && PA.agg.h > 0) { const share = sp[1] ? ag.h / PA.agg.h * 100 : ag.h / (ag.h + PA.agg.h) * 100;
        out.push({ lvl: share >= 15 ? 'warn' : 'info', t: `Horas de soporte (${procOf(wh, sp[0]).n}): ${fInt(ag.h)} h = ${f1(share)}% de las horas del proceso${sp[1] ? '' : ' + soporte'}.${share >= 15 ? ' Es alto: el soporte pesa en el rate.' : ''}` }); }
    }
    const dA = aggVal(PA.agg, 'den', wh, k), dB = PB ? aggVal(PB.agg, 'den', wh, k) : null;
    if (dA != null) out.push({ lvl: 'info', t: `Densidad (unidades por job): ${f2(dA)}${dB != null ? ` vs ${f2(dB)} en B (${sgp(pcg(dA, dB), 1)}). Si baja, baja el UPH aunque se trabaje al mismo ritmo.` : '.'}` });
    if (PB && PB.agg.n) out.push({ lvl: 'info', t: `Volumen por turno: A ${fInt(PA.agg.v / PA.agg.n)} vs B ${fInt(PB.agg.v / PB.agg.n)} (${sgp(pcg(PA.agg.v / PA.agg.n, PB.agg.v / PB.agg.n), 1)}). Horas por turno: A ${f1(PA.agg.h / PA.agg.n)} vs B ${f1(PB.agg.h / PB.agg.n)}.` });
    return out;
  }
  // v3.12: semanas (dom–sáb) armadas con los turnos cerrados de un periodo
  function focusWeeks(P, tag) {
    const { wh, k, m } = FS, G = new Map(), now = today0();
    for (const x of P.rows) { const w = iso(weekStart(parseISO(x.date))); if (!G.has(w)) G.set(w, []); G.get(w).push(x); }
    return [...G.entries()].sort((a, b) => a[0] < b[0] ? -1 : 1).map(([w, xs]) => {
      const a = aggSnaps(xs.map(x => x.s), k), we = addDays(parseISO(w), 6);
      return { p: tag, date: w, sh: 'W', wk: true, a, aD: aggSnaps(xs.filter(x => x.a.nf).map(x => x.s), k), val: aggVal(a, m, wh, k), rx: rdx(a, wh, k),
        qs: [...new Set(xs.flatMap(x => x.qs))], nT: xs.length, partial: we >= now || iso(we) > P.r.to || w < P.r.from };
    });
  }
  const fRowLbl = x => x.wk ? pLabel('W', x.date) + (x.partial ? ' (parcial)' : '') : dLbl(x.date, x.sh);
  // v3.12: densidad. JPH: real = rate ÷ JPH; plan = meta de rate ÷ meta JPH (misma base que ⚖ ritmo vs densidad).
  //        UPH (RC Sort): unidades por job del Function Rollup, sin densidad plan (la meta ya es por unidad).
  //        Se calcula solo con turnos que traen Function Rollup, para no mezclar volumen sin jobs.
  function denOf(a, wh, k) {
    const f = frOf(wh, k); if (!f || !a || !a.nf || !a.fh || !a.fj) return null;
    if (f.kind === 'JPH') {
      const rx = rdx(a, wh, k), jph = a.fj / a.fh, real = a.h ? (a.v / a.h) / jph : null;
      if (!rx) return { kind: 'JPH', real, plan: null, pct: null, jph, jphPct: f.plan ? jph / f.plan * 100 : null, hDen: null, hRit: null, rx: null, n: a.nf };
      return { kind: 'JPH', real, plan: real != null && rx.dens ? real * 100 / rx.dens : null, pct: rx.dens, jph, jphPct: rx.pace, hDen: -rx.mixH, hRit: -rx.paceH, rx, n: a.nf };
    }
    const jph = a.fu / a.fh;
    return { kind: 'UPH', real: a.fu / a.fj, plan: null, pct: null, jph, jphPct: f.plan ? jph / f.plan * 100 : null, hDen: null, hRit: null, rx: null, n: a.nf };
  }
  const denAgg = (P, wh, k) => P ? denOf(aggSnaps(P.rows.filter(x => x.a.nf).map(x => x.s), k), wh, k) : null;
  function focusJobs(force) {
    const rs = [FS.A].concat(FS.useB ? [FS.B] : []), fk = frOf(FS.wh, FS.k) ? [FS.k] : [], seen = new Set(), out = [];
    for (const r of rs) for (const j of rangeJobs([FS.wh], ['TD', 'TN'], r.from, r.to, { force, frKeys: fk })) { const key = j.span + j.start; if (!seen.has(key)) { seen.add(key); out.push(j); } }
    return out;
  }
  function openFocus() {
    const { fresh } = modal('fct-focus', '🔎 Enfoque <small>comparar periodos y turnos de un proceso</small>');
    if (fresh) onSync(end => { const m = document.getElementById('fct-focus'); if (!m || m.style.display === 'none') return; if (end || SYNC.done <= 1 || SYNC.done % 10 === 0) renderFocus(); else updFProg(); });
    renderFocus();
  }
  function updFProg() {
    const p = document.getElementById('fct-fprog'), s = document.getElementById('fct-fst');
    if (p) { p.style.display = SYNC.running ? '' : 'none'; p.firstChild.style.width = (SYNC.total ? Math.round(SYNC.done / SYNC.total * 100) : 0) + '%'; }
    if (s) s.textContent = syncStatus();
  }
  function renderFocus() {
    const mo = document.getElementById('fct-focus'); if (!mo) return;
    fixFS(); killFCharts();
    const body = mo.querySelector('.fct-body'), keep = body.scrollTop;
    const { wh, k, m } = FS, M = METRICS[m], pr = procOf(wh, k), sfx = M.u === '%' ? '%' : M.u === 'h' ? ' h' : '';
    const PA = focusPeriod(FS.A), FB = focusB(), PB = FB.PB, miss = PA.miss + (PB ? PB.miss : 0);
    const acts = mo.querySelector('.fct-acts');
    acts.innerHTML = `<span class="fct-sync" id="fct-fst">${esc(syncStatus())}</span>
      <button class="fct-btn pri${miss && !SYNC.running ? ' pulse' : ''}" data-a="ref" title="Descarga los turnos que falten; si ya está todo, vuelve a cargar ambos periodos">${SYNC.running ? '⏹ Detener' : '⟳ Actualizar datos'}${miss && !SYNC.running ? ` (${miss} por bajar)` : ''}</button>
      <button class="fct-btn" data-a="xls">⬇ Excel</button>`;
    acts.querySelector('[data-a=ref]').onclick = () => {
      if (SYNC.running) { SYNC.cancel = true; toast('Deteniendo después de las consultas en curso…'); return; }
      let jobs = focusJobs(false); if (!jobs.length) jobs = focusJobs(true);
      if (!jobs.length) return toast('No hay turnos para descargar en esos periodos.');
      if (jobs.length > 400 && !confirm(`Se van a descargar ${jobs.length} reportes por turno. ¿Continuar?`)) return;
      sync({ jobs });
    };
    acts.querySelector('[data-a=xls]').onclick = () => exportFocusExcel(PA, PB).catch(e => toast('Error al exportar: ' + e.message, 7000));
    const wks = Array.from({ length: 14 }, (_, i) => iso(addDays(weekStart(today0()), -7 * i)));
    const wkSel = id => `<select data-wk="${id}"><option value="">Semana…</option>${wks.map(w => `<option value="${w}">${pLabel('W', w)}</option>`).join('')}</select>`;
    const seg = (g, opts, cur) => `<div class="fct-seg" data-g="${g}">${opts.map(o => `<button data-v="${o[0]}" class="${o[0] === cur ? 'on' : ''}">${o[1]}</button>`).join('')}</div>`;
    const mets = Object.keys(METRICS).filter(x => x !== 'yoy' && x !== 'pl' && (!METRICS[x].fr || frOf(wh, k)));
    body.innerHTML = `<div class="fct-prog" id="fct-fprog" style="${SYNC.running ? '' : 'display:none'}"><div style="width:${SYNC.total ? Math.round(SYNC.done / SYNC.total * 100) : 0}%"></div></div>
      <div class="fct-bar"><span class="fct-lb">Nodo</span>${seg('wh', CFG.nodes.map(n => [n, n]), wh)}
        <span class="fct-lb">Proceso</span><select id="ff-k">${NODES[wh].procs.map(p => `<option value="${p.k}" ${p.k === k ? 'selected' : ''}>${esc(p.n)}</option>`).join('')}</select>
        <span class="fct-lb">Métrica</span><select id="ff-m">${mets.map(x => `<option value="${x}" ${x === m ? 'selected' : ''}>${METRICS[x].n}</option>`).join('')}</select>
        <span class="fct-lb">Vista</span>${seg('view', [['T', 'Por turno'], ['W', 'Por semana']], FS.view === 'W' ? 'W' : 'T')}</div>
      <div class="fct-bar"><span class="fct-lb">Cuadrante</span>${seg('q', [['ALL', 'Todos']].concat(QUADS.map(q => [q, q])), FS.q)}
        <span class="fct-lb">Día en que inicia el turno</span>${DAYN.map((d, i) => `<span class="fct-chip${FS.days.includes(i) ? ' on' : ''}" data-day="${i}">${d}</span>`).join('')}</div>
      <div class="fct-note">Front Day: dom 07:00 → mié 19:00 · Back Day: mié 07:00 → sáb 19:00 · Front Night: dom 19:00 → jue 05:30 · Back Night: mié 19:00 → dom 05:30. <b>El miércoles cuenta en Front y en Back.</b></div>
      <div class="fct-bar"><span class="fct-lb" style="color:#0a84ff">Periodo A</span><input type="date" data-d="A.from" value="${FS.A.from}"><input type="date" data-d="A.to" value="${FS.A.to}">${wkSel('A')}
        <label class="fct-chk"><input type="checkbox" id="ff-b" ${FS.useB ? 'checked' : ''}> Comparar con periodo B</label>
        ${FS.useB ? `<span class="fct-lb" style="color:#ff9f0a">Periodo B</span><input type="date" data-d="B.from" value="${FS.B.from}"><input type="date" data-d="B.to" value="${FS.B.to}">${wkSel('B')}<button class="fct-btn" id="ff-prev" title="B = el periodo anterior con la misma duración que A">B = periodo anterior</button>` : ''}
        <button class="fct-btn pri" id="ff-go" title="Aplica los periodos y descarga los turnos que falten (también con Enter)">🔍 Buscar</button></div>
      <div id="ff-main" class="fct-main"></div>`;
    body.querySelectorAll('.fct-seg').forEach(sg => sg.querySelectorAll('button').forEach(b => b.onclick = () => { if (sg.dataset.g === 'wh') { FS.wh = b.dataset.v; FS.k = NODES[FS.wh].def[1]; } else if (sg.dataset.g === 'view') FS.view = b.dataset.v; else FS.q = b.dataset.v; saveFS(); renderFocus(); }));
    body.querySelector('#ff-k').onchange = e => { FS.k = e.target.value; saveFS(); renderFocus(); };
    body.querySelector('#ff-m').onchange = e => { FS.m = e.target.value; saveFS(); renderFocus(); };
    body.querySelectorAll('[data-day]').forEach(c => c.onclick = () => { const d = +c.dataset.day, i = FS.days.indexOf(d); if (i >= 0) { if (FS.days.length > 1) FS.days.splice(i, 1); } else FS.days.push(d); saveFS(); renderFocus(); });
    // v3.11: los periodos se aplican con 🔍 Buscar (o Enter), no al cambiar cada fecha
    const ffGo = body.querySelector('#ff-go'), dIns = [...body.querySelectorAll('[data-d]')];
    const markF = () => ffGo.classList.toggle('pulse', dIns.some(i => { const [p, f] = i.dataset.d.split('.'); return i.value && i.value !== FS[p][f]; }));
    dIns.forEach(i => { i.onchange = markF; i.oninput = markF; i.onkeydown = e => { if (e.key === 'Enter') { e.preventDefault(); ffGo.click(); } }; });
    ffGo.onclick = () => {
      dIns.forEach(i => { const [p, f] = i.dataset.d.split('.'); if (i.value) FS[p][f] = i.value; });
      ['A', 'B'].forEach(p => { const r = FS[p]; if (r && r.from && r.to && r.from > r.to) [r.from, r.to] = [r.to, r.from]; });
      saveFS(); renderFocus();
      if (SYNC.running) return toast('Ya hay una descarga en curso; al terminar, pulsa 🔍 Buscar otra vez si falta algo.');
      const jobs = focusJobs(false);
      if (!jobs.length) return toast('Listo: ya tenías todos los turnos de esos periodos.');
      if (jobs.length > 400 && !confirm(`Se van a descargar ${jobs.length} reportes por turno. ¿Continuar?`)) return;
      toast(`Descargando ${jobs.length} turno(s) que faltaban…`); sync({ jobs });
    };
    body.querySelectorAll('[data-wk]').forEach(s => s.onchange = () => { if (!s.value) return; const r = FS[s.dataset.wk]; r.from = s.value; r.to = iso(addDays(parseISO(s.value), 6)); saveFS(); renderFocus(); });
    body.querySelector('#ff-b').onchange = e => { FS.useB = e.target.checked; saveFS(); renderFocus(); };
    const bp = body.querySelector('#ff-prev'); if (bp) bp.onclick = () => { const n = Math.round((parseISO(FS.A.to) - parseISO(FS.A.from)) / 864e5) + 1; FS.B = { from: iso(addDays(parseISO(FS.A.from), -n)), to: iso(addDays(parseISO(FS.A.from), -1)) }; saveFS(); renderFocus(); };

    const main = body.querySelector('#ff-main'), done = () => { body.scrollTop = keep; };
    if (!PA.agg.n) {
      main.innerHTML = `<div class="fct-empty"><div style="font-size:40px">🔎</div><h3>${PA.miss ? 'Faltan datos de ese periodo' : 'Sin actividad en ese periodo'}</h3><p>${PA.miss ? `Hay ${PA.miss} turnos sin descargar. Pulsa <b>⟳ Actualizar datos</b> arriba.` : `${esc(pr.n)} no tuvo actividad (o FCLM no la reportó) en ese periodo, cuadrante y días. Prueba con otros filtros.`}</p></div>`; return done();
    }
    // con distinto número de turnos, las métricas de suma se comparan por turno
    const byT = M.sum && PB && PB.agg.n && PA.agg.n !== PB.agg.n;
    const vA = aggVal(PA.agg, m, wh, k), vB = PB ? aggVal(PB.agg, m, wh, k) : null;
    const cA = byT ? perTurn(PA, m, wh, k) : vA, cB = byT ? perTurn(PB, m, wh, k) : vB, dl = cA != null && cB != null ? cA - cB : null;
    const better = dl == null || M.hi == null || Math.abs(dl) < 1e-9 ? null : (M.hi === false ? dl < 0 : dl > 0);
    const dCol = better == null ? '#aeaeb2' : better ? LV.good : LV.bad, isP = m === 'pct' || m === 'jphPct', bl = bLbl(PB);
    const ptS = P => M.sum && P.agg.n && aggVal(P.agg, m, wh, k) != null ? ` · ${M.f(perTurn(P, m, wh, k))}${sfx} por turno` : '';
    const liveS = P => P.live.length ? ` · +${P.live.length} en curso sin contar` : '';
    const kp = (t, col, v, sub) => `<div class="fct-kpi" style="border-left-color:${col}"><div class="fct-kn">${t}</div><div class="fct-kv" style="color:${isP && v != null ? semColor(v) : '#f5f5f7'}">${v == null ? '—' : M.f(v) + sfx}</div><div class="fct-ks">${sub}</div></div>`;
    const dTxt = dl == null ? '' : better == null ? 'sin cambio' : `A ${better ? 'mejor' : 'peor'} que ${bl} por ${M.f(Math.abs(dl))}${M.u === '%' ? ' pts' : sfx}${byT ? ' por turno' : ''}`;
    const kpis = kp(`A · ${FS.A.from} → ${FS.A.to}`, '#0a84ff', vA, `${PA.agg.n} turnos${ptS(PA)}${PA.miss ? ` · ${PA.miss} sin bajar` : ''}${liveS(PA)}`)
      + (PB ? kp(`${PB.ex ? 'B sin los días de A' : 'B'} · ${FS.B.from} → ${FS.B.to}`, '#ff9f0a', vB, `${PB.agg.n} turnos${ptS(PB)}${PB.miss ? ` · ${PB.miss} sin bajar` : ''}${liveS(PB)}`)
        + `<div class="fct-kpi" style="border-left-color:${dCol}"><div class="fct-kn">Cambio A − ${esc(bl)}${byT ? ' (por turno)' : ''}</div><div class="fct-kv" style="color:${dCol}">${dl == null ? '—' : fSign(dl, M.f) + (M.u === '%' ? ' pts' : sfx)}</div><div class="fct-ks">${esc(dTxt)}</div></div>` : '');
    const ovNote = FB.over ? `<div class="fct-note" style="color:${LV.warn}">⚠ Los periodos A y B se enciman${FB.same ? ' y B no tiene turnos fuera de A, así que se comparan completos (la comparación casi no dice nada)' : `: B se compara <b>sin los días de A</b> (${PB.agg.n} turnos). B completo: ${(v => v == null ? '—' : M.f(v) + sfx)(aggVal(FB.full.agg, m, wh, k))} en ${FB.full.agg.n} turnos`}. Para comparar bien, usa periodos que no se encimen.</div>` : '';
    const byTNote = byT ? `<div class="fct-note">A tiene ${PA.agg.n} turnos y B ${PB.agg.n}: el cambio se compara <b>por turno</b>, porque el total depende de cuántos turnos tiene cada periodo.</div>` : '';
    const L3 = focus3(PA, PB);
    const det = focusDetail(PA, PB), nBad = det.filter(t => t.lvl === 'bad').length + (L3 ? L3.filter(t => t.lvl === 'bad').length : 0);
    // v3.12: vista por turno o por semana + densidad
    const wk = FS.view === 'W', fK = frOf(wh, k), isJ = !!(fK && fK.kind === 'JPH');
    const tagR = (P, p) => P.rows.map(x => Object.assign({ p, aD: x.a }, x));
    const VA = wk ? focusWeeks(PA, 'A') : tagR(PA, 'A'), VB = PB ? (wk ? focusWeeks(PB, 'B') : tagR(PB, 'B')) : [];
    const liveR = wk ? [] : [].concat(PA.live.map(x => Object.assign({ p: 'A', aD: x.a }, x)), PB ? PB.live.map(x => Object.assign({ p: 'B', aD: x.a }, x)) : []);
    const rows = VA.concat(VB, liveR).sort((a, b) => a.p === b.p ? (a.date + a.sh < b.date + b.sh ? -1 : 1) : (a.p < b.p ? -1 : 1));
    const hC = v => v == null ? '#aeaeb2' : v >= 0 ? LV.good : LV.bad;
    const denCols = !fK ? '' : isJ ? '<th>Jobs</th><th>Dens. real</th><th>Dens. plan</th><th>% dens.</th><th>JPH</th><th>Ritmo</th><th>h dens.</th><th>h ritmo</th><th>Lectura</th>' : '<th>Jobs</th><th>Unid./job</th><th>UPH</th><th>UPH vs meta</th>';
    const denTd = x => {
      if (!fK) return ''; const d = denOf(x.aD, wh, k);
      if (!d) return '<td>—</td>'.repeat(isJ ? 9 : 4);
      const jobs = `<td>${fInt(x.aD.fj)}${x.wk && x.aD.nf < x.nT ? ` <i title="${x.aD.nf} de ${x.nT} turnos con Function Rollup">(${x.aD.nf}/${x.nT})</i>` : ''}</td>`;
      if (!isJ) return `${jobs}<td>${f2(d.real)}</td><td>${f1(d.jph)}</td><td style="color:${semColor(d.jphPct)}">${d.jphPct == null ? '—' : f1(d.jphPct) + '%'}</td>`;
      return `${jobs}<td>${f2(d.real)}</td><td>${d.plan == null ? '—' : f2(d.plan)}</td><td style="color:${semColor(d.pct)}">${d.pct == null ? '—' : f1(d.pct) + '%'}</td><td>${f1(d.jph)}</td><td style="color:${semColor(d.jphPct)}">${d.jphPct == null ? '—' : f1(d.jphPct) + '%'}</td>`
        + `<td style="color:${hC(d.hDen)}">${d.hDen == null ? '—' : fSign(d.hDen)}</td><td style="color:${hC(d.hRit)}">${d.hRit == null ? '—' : fSign(d.hRit)}</td><td>${d.rx ? RDX_L[rdxCls(d.rx)] : '—'}</td>`;
    };
    const tbl = `<div class="fct-tw"><table class="fct-tbl"><thead><tr><th>${wk ? 'Semana' : 'Turno'}</th><th>Per.</th><th>Cuadrante</th>${wk ? '<th>Turnos</th>' : ''}<th>Volumen</th><th>Horas</th><th>Rate</th><th>% plan</th><th>Δ horas</th>${denCols}<th>${esc(M.n)}</th></tr></thead><tbody>${rows.slice(0, 160).map(x => `<tr style="${x.cur ? 'opacity:.6' : ''}"><td class="fct-tn">${fRowLbl(x)}${x.cur ? ' <i title="En curso: no cuenta en totales ni comparaciones">(en curso)</i>' : ''}</td><td style="color:${x.p === 'A' ? '#0a84ff' : '#ff9f0a'}">${x.p}</td><td>${x.qs.join(' + ')}</td>${wk ? `<td>${x.nT}</td>` : ''}<td>${fInt(x.a.v)}</td><td>${f1(x.a.h)}</td><td>${f1(x.a.r)}</td><td style="color:${semColor(x.a.pct)}">${x.a.pct == null ? '—' : f1(x.a.pct) + '%'}</td><td>${x.a.dhv == null ? '—' : fSign(x.a.dhv)}</td>${denTd(x)}<td><b>${x.val == null ? '—' : M.f(x.val) + sfx}</b></td></tr>`).join('')}</tbody></table></div>${rows.length > 160 ? `<div class="fct-note">Se muestran 160 de ${rows.length} renglones; el Excel trae todos.</div>` : ''}${wk ? '<div class="fct-note">Semanas de domingo a sábado con los turnos cerrados que pasan tus filtros (cuadrante y días). <i>(parcial)</i> = la semana está en curso o el periodo la corta. Rate, % plan y densidad se recalculan con los totales de la semana, no se promedian.</div>' : ''}`;
    // ⚖ densidad del periodo A (y B si se compara)
    const DA = denAgg(PA, wh, k), DB = denAgg(PB, wh, k), noFr = PA.rows.filter(x => !x.a.nf).length;
    const dk = (t, v, sub, col) => `<div class="fct-kpi" style="border-left-color:${col || '#bf5af2'}"><div class="fct-kn">${t}</div><div class="fct-kv" style="color:${col || '#f5f5f7'}">${v}</div><div class="fct-ks">${sub || ''}</div></div>`;
    const bTxt = (a, b, f, u) => b && a != null && b != null ? ` · B ${f(b)}${u} (${fSign(a - b, f)}${u === '%' ? ' pts' : u})` : '';
    let denHtml = '';
    if (!fK) denHtml = `<div class="fct-card" style="margin-top:8px"><div class="fct-sec">⚖ Densidad · ${esc(pr.n)}</div><div class="fct-note">Este proceso no tiene reporte Function Rollup configurado, así que FCLM no da los jobs por turno para separar densidad y ritmo. La densidad se ve en TO Palletize y TO RWC (TLC1), TO Pick y TO Palletize (QYY7); en RC Sort se ven unidades por job y UPH.</div></div>`;
    else if (!DA) denHtml = `<div class="fct-card" style="margin-top:8px"><div class="fct-sec">⚖ Densidad · ${esc(pr.n)}</div><div class="fct-note" style="color:${LV.warn}">No hay datos de Function Rollup en el periodo A. Solo se descargan para los últimos ${CFG.shiftFrDays} días (⚙ Ajustes): elige un periodo más reciente y pulsa 🔍 Buscar.</div></div>`;
    else {
      const per = wk ? 'por semana' : 'por turno';
      const kk = isJ
        ? dk('Densidad real', f2(DA.real) + ' u/job', `${DA.n} turnos con FR${bTxt(DA.real, DB && DB.real, f2, '')}`)
          + dk('Densidad plan', DA.plan == null ? '—' : f2(DA.plan) + ' u/job', `meta de rate ÷ meta JPH (${fK.plan})`)
          + dk('% densidad', DA.pct == null ? '—' : f1(DA.pct) + '%', (DA.pct == null ? '' : DA.pct < 95 ? 'la carga le quita al % plan' : DA.pct > 105 ? 'la carga ayuda al % plan' : 'la carga va en plan') + bTxt(DA.pct, DB && DB.pct, f1, '%'), semColor(DA.pct))
          + dk('Ritmo (JPH vs meta)', DA.jphPct == null ? '—' : f1(DA.jphPct) + '%', `JPH ${f1(DA.jph)} vs meta ${fK.plan}${bTxt(DA.jphPct, DB && DB.jphPct, f1, '%')}`, semColor(DA.jphPct))
          + dk('Horas por densidad', DA.hDen == null ? '—' : fSign(DA.hDen) + ' h', 'por la carga, no es de piso', hC(DA.hDen))
          + dk('Horas por ritmo', DA.hRit == null ? '—' : fSign(DA.hRit) + ' h', 'lo que sí es de piso', hC(DA.hRit))
        : dk('Unidades por job', f2(DA.real), `${DA.n} turnos con FR${bTxt(DA.real, DB && DB.real, f2, '')}`)
          + dk('UPH', f1(DA.jph), `meta ${fK.plan}${bTxt(DA.jph, DB && DB.jph, f1, '')}`)
          + dk('UPH vs meta', DA.jphPct == null ? '—' : f1(DA.jphPct) + '%', bTxt(DA.jphPct, DB && DB.jphPct, f1, '%').replace(/^ · /, ''), semColor(DA.jphPct));
      const lect = isJ
        ? (DA.rx ? `En corto: ${RDX_L[rdxCls(DA.rx)]}. ${rdxTxt(DA.rx, DA.n, 'por turno')}.${DB && DB.rx ? ` B: ritmo ${f1(DB.rx.pace)}%, densidad ${f1(DB.rx.dens)}% (${RDX_L[rdxCls(DB.rx)]}).` : ''}` : 'Falta el % plan de FCLM en esos turnos para separar ritmo y densidad.')
        : `${esc(pr.n)} se mide en UPH: la meta ya es por unidad, así que no hay densidad plan. Las unidades por job van como contexto: si bajan, se procesan más jobs para el mismo volumen.`;
      denHtml = `<div class="fct-card" style="margin-top:8px"><div class="fct-sec">⚖ Densidad ${per} · ${esc(pr.n)} · periodo A${FS.q !== 'ALL' ? ' · ' + FS.q : ''}</div>
        <div class="fct-kpis">${kk}</div><div class="fct-note">${lect}</div><div class="fct-cv"><canvas id="ff-c3"></canvas></div>
        ${noFr ? `<div class="fct-note" style="color:${LV.warn}">${noFr} de ${PA.rows.length} turnos sin Function Rollup (solo se descarga para los últimos ${CFG.shiftFrDays} días): no entran en la densidad.</div>` : ''}</div>`;
    }
    main.innerHTML = `<div class="fct-kpis">${kpis}</div>${ovNote}${byTNote}
      <div class="fct-grid2"><div class="fct-card"><div class="fct-sec">${esc(M.n)} ${wk ? 'por semana' : 'por turno'} · ${esc(pr.n)}${FS.q !== 'ALL' ? ' · ' + FS.q : ''}</div><div class="fct-cv"><canvas id="ff-c2"></canvas></div></div>
        <div class="fct-card"><div class="fct-sec">${esc(M.n)} por cuadrante${byT ? ' (por turno)' : ''}</div><div class="fct-cv"><canvas id="ff-c1"></canvas></div></div></div>
      ${L3 ? `<div class="fct-s3g">${sum3Html('🎯 En corto · ' + wh + ' · ' + pr.n, '#0a84ff', L3)}</div>` : ''}
      ${denHtml}
      <div class="fct-sec" style="margin-top:8px">${wk ? 'Semanas' : 'Turnos'} (${rows.length})</div>${tbl}
      ${insButton('ff-insbox', !!FS.insOpen, nBad)}
      <div id="ff-insbox" class="fct-ins" style="${FS.insOpen ? '' : 'display:none'}"><div class="fct-insmeta"><b>${esc(M.n)}:</b> ${esc(M.d)}</div>${insItems(det)}</div>`;
    wireIns(main, 'ff-insbox', () => !!FS.insOpen, o => { FS.insOpen = o; saveFS(); });
    const C = getChart(); if (!C) { main.querySelectorAll('.fct-cv').forEach(e => { e.innerHTML = '<div class="fct-empty">No se pudo cargar Chart.js.</div>'; }); return done(); }
    C.defaults.color = '#c7c7cc'; C.defaults.font.family = "-apple-system,'Segoe UI',Roboto,sans-serif";
    const grid = { color: 'rgba(255,255,255,.06)' }, legend = { position: 'bottom', labels: { boxWidth: 10, font: { size: 10.5 } } };
    // los turnos de A y B se alinean por posición dentro del periodo (día + turno); si falta uno, queda hueco
    const slot = (x, r) => Math.round((parseISO(x.date) - parseISO(r.from)) / 864e5) * 2 + (x.sh === 'N' ? 1 : 0);
    const seq = !!(PB && PB.ex) || wk;   // B sin los días de A: se alinean por orden (1.º con 1.º), no por posición en el calendario
    const mA = new Map(VA.map((x, i) => [seq ? i : slot(x, FS.A), x])), mB = PB ? new Map(VB.map((x, i) => [seq ? i : slot(x, FS.B), x])) : new Map();
    const slots = [...new Set([...mA.keys(), ...mB.keys()])].sort((p, q) => p - q);
    const ds = [{ label: 'A', data: slots.map(s => mA.has(s) ? mA.get(s).val : null), borderColor: '#0a84ff', backgroundColor: '#0a84ff', tension: .25, spanGaps: true, pointRadius: 3, borderWidth: 2 }];
    if (PB) ds.push({ label: 'B', data: slots.map(s => mB.has(s) ? mB.get(s).val : null), borderColor: '#ff9f0a', backgroundColor: '#ff9f0a', tension: .25, spanGaps: true, pointRadius: 3, borderWidth: 2, borderDash: [6, 4] });
    if (isP) ds.push({ label: 'Meta 100%', data: slots.map(() => 100), borderColor: 'rgba(255,255,255,.35)', borderDash: [4, 4], borderWidth: 1, pointRadius: 0 });
    FCH.push(new C(body.querySelector('#ff-c2'), { type: 'line', data: { labels: slots.map(s => { const xa = mA.get(s), la = xa ? fRowLbl(xa) : seq ? '' : dLbl(iso(addDays(parseISO(FS.A.from), Math.floor(s / 2))), s % 2 ? 'N' : 'D'); if (!PB) return la; const xb = mB.get(s); return [la, xb ? 'B: ' + fRowLbl(xb) : '']; }), datasets: ds },
      options: { responsive: true, maintainAspectRatio: false, animation: false, interaction: { mode: 'index', intersect: false }, plugins: { legend, tooltip: { callbacks: { title: it => { const s = slots[it[0].dataIndex], xa = mA.get(s), xb = mB.get(s); return 'A: ' + (xa ? fRowLbl(xa) : '—') + (PB ? ' · B: ' + (xb ? fRowLbl(xb) : '—') : ''); }, label: c => c.dataset.label + ': ' + (c.raw == null ? '—' : M.f(c.raw) + sfx) } } }, scales: { x: { grid, ticks: { maxRotation: 70, autoSkip: true } }, y: { grid, ticks: { callback: v => M.f(v) } } } } }));
    const qv2 = z => z.val != null && byT && z.agg.n ? z.val / z.agg.n : z.val;
    const qd = [{ label: 'A' + (byT ? ' (por turno)' : ''), data: PA.quads.map(qv2), backgroundColor: 'rgba(10,132,255,.75)', borderRadius: 3 }];
    if (PB) qd.push({ label: bl + (byT ? ' (por turno)' : ''), data: PB.quads.map(qv2), backgroundColor: 'rgba(255,159,10,.75)', borderRadius: 3 });
    FCH.push(new C(body.querySelector('#ff-c1'), { type: 'bar', data: { labels: QUADS, datasets: qd }, options: { responsive: true, maintainAspectRatio: false, animation: false, plugins: { legend, tooltip: { callbacks: { label: c => c.dataset.label + ': ' + (c.raw == null ? '—' : M.f(c.raw) + sfx) } } }, scales: { x: { grid }, y: { grid, ticks: { callback: v => M.f(v) } } } } }));
    // v3.12: gráfica de densidad (barras) contra plan/promedio, con % plan y ritmo en el eje derecho
    const c3 = body.querySelector('#ff-c3');
    if (c3 && DA) {
      const DR = VA.map(x => ({ x, d: denOf(x.aD, wh, k) }));
      const dsD = [{ type: 'bar', label: isJ ? 'Densidad real (u/job)' : 'Unidades por job', data: DR.map(z => z.d ? z.d.real : null), backgroundColor: 'rgba(191,90,242,.6)', borderRadius: 3, yAxisID: 'y', order: 3 }];
      if (isJ) dsD.push({ type: 'line', label: 'Densidad plan', data: DR.map(z => z.d ? z.d.plan : null), borderColor: 'rgba(255,255,255,.75)', borderDash: [5, 4], borderWidth: 1.5, pointRadius: 2, spanGaps: true, yAxisID: 'y', order: 2 });
      else dsD.push({ type: 'line', label: 'Promedio del periodo', data: DR.map(() => DA.real), borderColor: 'rgba(255,255,255,.5)', borderDash: [5, 4], borderWidth: 1, pointRadius: 0, yAxisID: 'y', order: 2 });
      dsD.push({ type: 'line', label: '% plan', data: DR.map(z => z.x.a.pct), borderColor: '#30d158', backgroundColor: '#30d158', borderWidth: 2, pointRadius: 3, tension: .25, spanGaps: true, yAxisID: 'y1', order: 1 });
      dsD.push({ type: 'line', label: isJ ? 'Ritmo (JPH vs meta)' : 'UPH vs meta', data: DR.map(z => z.d ? z.d.jphPct : null), borderColor: '#0a84ff', backgroundColor: '#0a84ff', borderWidth: 1.5, pointRadius: 2, tension: .25, spanGaps: true, yAxisID: 'y1', order: 1 });
      FCH.push(new C(c3, { type: 'bar', data: { labels: DR.map(z => fRowLbl(z.x)), datasets: dsD },
        options: { responsive: true, maintainAspectRatio: false, animation: false, interaction: { mode: 'index', intersect: false },
          plugins: { legend, tooltip: { callbacks: { label: c => c.dataset.label + ': ' + (c.raw == null ? '—' : c.dataset.yAxisID === 'y1' ? f1(c.raw) + '%' : f2(c.raw)) } } },
          scales: { x: { grid, ticks: { maxRotation: 70, autoSkip: true } }, y: { grid, beginAtZero: true, title: { display: true, text: 'unidades por job' } }, y1: { position: 'right', grid: { drawOnChartArea: false }, ticks: { callback: v => v + '%' } } } } }));
    }
    done();
  }
  async function exportFocusExcel(PA, PB) {
    const X = getXLSX(); if (!X) throw new Error('No se cargó la librería de Excel');
    const { wh, k, m } = FS, M = METRICS[m], pr = procOf(wh, k), r1 = v => v == null || !isFinite(v) ? null : Math.round(v * 100) / 100;
    const L3 = focus3(PA, PB), det = focusDetail(PA, PB), wb = X.utils.book_new();
    const res = [[`Enfoque · ${wh} · ${pr.n}${FS.q !== 'ALL' ? ' · ' + FS.q : ''}`], ['Métrica', M.n], ['Periodo A', FS.A.from + ' → ' + FS.A.to]];
    if (PB) res.push([PB.ex ? 'Periodo B (sin los días de A)' : 'Periodo B', FS.B.from + ' → ' + FS.B.to]);
    res.push(['Días de inicio', FS.days.map(d => DAYN[d]).join(', ')], ['Cuadrantes', 'Front Day dom 07:00→mié 19:00 · Back Day mié 07:00→sáb 19:00 · Front Night dom 19:00→jue 05:30 · Back Night mié 19:00→dom 05:30 (el miércoles cuenta en ambos)'], [], ['En corto']);
    (L3 || []).forEach(x => res.push([x.k, x.t])); res.push([], ['Detalle']); det.forEach(x => res.push(['', x.t]));
    const sr = X.utils.aoa_to_sheet(res); sr['!cols'] = [{ wch: 18 }, { wch: 140 }]; X.utils.book_append_sheet(wb, sr, 'Resumen');
    const qh = [['Cuadrante', 'Periodo', 'Turnos', 'Volumen', 'Horas', 'Rate', '% plan', 'Δ horas', M.n]];
    [['A', PA], ['B', PB]].filter(x => x[1]).forEach(([p, P]) => P.quads.forEach(z => qh.push([z.q, p, z.agg.n, r1(z.agg.v), r1(z.agg.h), r1(z.agg.r), r1(z.agg.pct), r1(z.agg.dhv), r1(z.val)])));
    X.utils.book_append_sheet(wb, X.utils.aoa_to_sheet(qh), 'Cuadrantes');
    const th = [['Periodo', 'Fecha inicio', 'Día', 'Turno', 'Cuadrante(s)', 'Volumen', 'Horas', 'Rate', '% plan', 'Δ horas', 'Jobs (FR)', 'Unidades (FR)', M.n]];
    [['A', PA], ['B', PB]].filter(x => x[1]).forEach(([p, P]) => P.rows.forEach(x => th.push([p, x.date, DAYN[parseISO(x.date).getDay()], x.sh === 'D' ? 'Day' : 'Night', x.qs.join(' + '), r1(x.a.v), r1(x.a.h), r1(x.a.r), r1(x.a.pct), r1(x.a.dhv), x.a.nf ? x.a.fj : null, x.a.nf ? x.a.fu : null, r1(x.val)])));
    const st = X.utils.aoa_to_sheet(th); st['!cols'] = [8, 12, 6, 7, 22, 10, 9, 9, 9, 9, 10, 12, 12].map(w => ({ wch: w })); if (th.length > 1) st['!autofilter'] = { ref: 'A1:M' + th.length };
    X.utils.book_append_sheet(wb, st, 'Turnos');
    // v3.12: semanas (dom–sáb) y densidad por turno
    const dRow = (x, d) => [r1(x.aD && x.aD.nf ? x.aD.fj : null), r1(d.real), r1(d.plan), r1(d.pct), r1(d.jph), r1(d.jphPct), r1(d.hDen), r1(d.hRit), d.rx ? RDX_L[rdxCls(d.rx)] : ''];
    const dH = ['Jobs (FR)', 'Densidad real', 'Densidad plan', '% densidad', 'JPH / UPH', 'Ritmo / UPH vs meta %', 'h por densidad', 'h por ritmo', 'Lectura'];
    const wsA = [['Periodo', 'Semana', 'Inicio (dom)', 'Parcial', 'Turnos', 'Volumen', 'Horas', 'Rate', '% plan', 'Δ horas'].concat(dH, [M.n])];
    [['A', PA], ['B', PB]].filter(x => x[1]).forEach(([p, P]) => focusWeeks(P, p).forEach(x => wsA.push([p, pLabel('W', x.date), x.date, x.partial ? 'sí' : '', x.nT, r1(x.a.v), r1(x.a.h), r1(x.a.r), r1(x.a.pct), r1(x.a.dhv)].concat(dRow(x, denOf(x.aD, wh, k) || {}), [r1(x.val)]))));
    X.utils.book_append_sheet(wb, X.utils.aoa_to_sheet(wsA), 'Semanas');
    if (frOf(wh, k)) {
      const dsA = [['Periodo', 'Fecha inicio', 'Turno', 'Cuadrante(s)', 'Volumen', 'Horas', 'Rate', '% plan'].concat(dH)];
      [['A', PA], ['B', PB]].filter(x => x[1]).forEach(([p, P]) => P.rows.forEach(x => dsA.push([p, x.date, x.sh === 'D' ? 'Día' : 'Noche', x.qs.join(' + '), r1(x.a.v), r1(x.a.h), r1(x.a.r), r1(x.a.pct)].concat(dRow(Object.assign({ aD: x.a }, x), denOf(x.a, wh, k) || {})))));
      X.utils.book_append_sheet(wb, X.utils.aoa_to_sheet(dsA), 'Densidad');
    }
    xlsxDownload(X, wb, `Enfoque_${wh}_${pr.n.replace(/[^\w]+/g, '_')}_${FS.A.from}${PB ? '_vs_' + FS.B.from : ''}.xlsx`);
  }

  /* =====================================================================
   *  TURNO EN VIVO: el turno en curso hora por hora, contra lo normal del
   *  mismo cuadrante y contra el plan semanal, con alertas
   * ===================================================================== */
  const LIVE_PROCS = { TLC1: ['rcDA', 'sort', 'pal', 'rwc', 'toTot', 'rcv'], QYY7: ['rcDA', 'toPick', 'pal', 'toTot', 'cti', 'csr'] };
  const liveProcs = wh => (LIVE_PROCS[wh] || (NODES[wh] ? NODES[wh].def : [])).filter(k => procOf(wh, k));
  const LS = { busy: false, ts: 0, err: null, pick: 0, node: 'AMB', k: null, alerts: [], insOpen: false, done: 0, total: 0, at: null };
  let LCH = [];
  const killLCharts = () => { LCH.forEach(c => { try { c.destroy(); } catch (e) { /* */ } }); LCH = []; };
  function curShift(now) {
    now = now || (LS.at ? new Date(LS.at) : new Date());
    const t = new Date(now); t.setHours(0, 0, 0, 0);
    const h = now.getHours() + now.getMinutes() / 60;
    if (h >= 7 && h < 19) return { date: iso(t), sh: 'D' };
    if (h >= 19) return { date: iso(t), sh: 'N' };
    return { date: iso(addDays(t, -1)), sh: 'N', gap: h >= 5.5 };
  }
  function liveShifts() {
    const out = [curShift()];
    while (out.length < 8) { const p = out[out.length - 1]; out.push(p.sh === 'N' ? { date: p.date, sh: 'D' } : { date: iso(addDays(parseISO(p.date), -1)), sh: 'N' }); }
    return out;
  }
  const shKey = s => s.date + '|' + s.sh;
  const lhKey = (wh, s, i) => 'LH|' + wh + '|' + s.date + '|' + s.sh + '|' + i;
  function hourWins(s) {
    const { st, en } = shiftWin(s.date, s.sh), now = new Date(), out = [];
    for (let a = new Date(st), i = 0; a < en && a < now; a = new Date(a.getTime() + 3600e3), i++) {
      const bFull = new Date(Math.min(a.getTime() + 3600e3, en.getTime()));
      const b = new Date(Math.min(bFull.getTime(), now.getTime())); b.setMinutes(Math.floor(b.getMinutes() / 15) * 15, 0, 0);
      if (b <= a) continue;
      out.push({ i, a, b, full: b.getTime() === bFull.getTime(), done: bFull.getTime() + (CFG.liveSettle || 20) * 60e3 < now.getTime(),
        lbl: pad(a.getHours()) + ':' + pad(a.getMinutes()) + '–' + pad(bFull.getHours()) + ':' + pad(bFull.getMinutes()) });
    }
    return out;
  }
  async function fetchHour(wh, s, w) {
    const ppr = parsePPR(await fetchText(pprIntradayUrl(wh, w.a, w.b), 2, 35000));
    if (!ppr) throw new Error('FCLM no devolvió el CSV de la hora ' + w.lbl);
    const p = {};
    for (const k of liveProcs(wh)) { const hit = pickProc(ppr, procOf(wh, k)); if (hit) p[k] = compact(hit.o); }
    GS.set(lhKey(wh, s, w.i), { ts: Date.now(), done: w.done, b: w.b.getTime(), p });
  }
  const liveStatus = () => LS.busy ? `Consultando FCLM… ${LS.done}/${LS.total}`
    : (LS.ts ? 'Actualizado ' + pad(new Date(LS.ts).getHours()) + ':' + pad(new Date(LS.ts).getMinutes()) + (CFG.liveOn ? ` · se revisa cada ${CFG.liveMin} min` : ' · revisión automática apagada') : 'Sin datos todavía');
  function updLiveProg() {
    const e = document.getElementById('fct-lst'); if (e) e.textContent = liveStatus();
    const p = document.getElementById('fct-lprog'); if (p) { p.style.display = LS.busy ? '' : 'none'; p.firstChild.style.width = (LS.total ? Math.round(LS.done / LS.total * 100) : 0) + '%'; }
  }
  async function liveRefresh(force, s0) {
    if (LS.busy) return;
    const s = s0 || liveShifts()[LS.pick] || curShift();
    LS.busy = true; LS.err = null; LS.done = 0; LS.total = 0; renderLive();
    const jobs = [];
    for (const wh of CFG.nodes) {
      if (!NODES[wh]) continue;
      const snap = GS.get(skey(wh, 'T' + s.sh, s.date));
      if (force || !snap || !snap.final) jobs.push(() => runShiftJob(wh, s.date, s.sh, NODES[wh].fr.map(f => f.k)));
      for (const w of hourWins(s)) { const o = GS.get(lhKey(wh, s, w.i)); if (!force && o && o.done) continue; jobs.push(() => fetchHour(wh, s, w)); }
    }
    LS.total = jobs.length; let i = 0, errs = 0, last = '';
    const worker = async () => { while (i < jobs.length) { const j = jobs[i++]; try { await j(); } catch (e) { errs++; last = e.message || String(e); } LS.done++; updLiveProg(); } };
    try {
      await Promise.all([worker(), worker(), worker(), worker()]);
      // fase 2: bloques de 15 min solo en horas con break programado o que salieron bajas (para separar breaks de paros)
      let j2 = []; try { j2 = blockJobs(s, force); } catch (e) { console.error('[FCT] bloques', e); }
      if (j2.length) { jobs.push(...j2); LS.total = jobs.length; updLiveProg(); await Promise.all([worker(), worker(), worker(), worker()]); }
    }
    finally {
      LS.busy = false; LS.ts = Date.now(); invalidate();
      if (errs) LS.err = `${errs} consulta(s) a FCLM fallaron (${last}). Pulsa ⟳ Actualizar para reintentar.`;
      const lim = iso(addDays(today0(), -3)); for (const k of GS.keys()) if (/^L[HQ]\|/.test(k) && k.split('|')[2] < lim) GS.del(k);
      checkLiveAlerts(s);
      renderLive(); updFab();
    }
  }
  const lqKey = (wh, s, i) => 'LQ|' + wh + '|' + s.date + '|' + s.sh + '|' + i;
  const hm = t => pad(new Date(t).getHours()) + ':' + pad(new Date(t).getMinutes());
  // breaks programados del turno (Ajustes), formato "23:30-00:00, 03:00-03:30"
  function breaksOf(wh, date, sh) {
    const txt = ((CFG.breaks || {})[wh] || {})[sh] || '', out = [];
    for (const m of String(txt).matchAll(/(\d{1,2}):(\d{2})\s*(?:-|–|a)\s*(\d{1,2}):(\d{2})/g)) {
      let a = +m[1] * 60 + +m[2], b = +m[3] * 60 + +m[4];
      if (sh === 'N') { if (a < 720) a += 1440; if (b < 720) b += 1440; }
      if (b <= a) b += 1440;
      const A = parseISO(date), B = parseISO(date); A.setHours(0, a, 0, 0); B.setHours(0, b, 0, 0);
      out.push({ a: A.getTime(), b: B.getTime(), lbl: hm(A) + '–' + hm(B) });
    }
    return out;
  }
  // detalle de 15 min de una hora (solo horas con break programado o que salieron bajas)
  async function fetchBlocks(wh, s, w) {
    const e = w.b.getTime(), b = [];
    for (let t = w.a.getTime(); t < e; t += 15 * 60e3) {
      const t2 = Math.min(t + 15 * 60e3, e), tx = await fetchText(pprIntradayUrl(wh, new Date(t), new Date(t2)), 2, 35000);
      if (/^\s*</.test(tx || '')) throw new Error('FCLM no devolvió el CSV de ' + hm(t) + '–' + hm(t2));
      const ppr = parsePPR(tx), p = {};
      if (ppr) for (const k of liveProcs(wh)) { const hit = pickProc(ppr, procOf(wh, k)); if (hit) p[k] = compact(hit.o); }
      b.push({ t, e: t2, p });
    }
    GS.set(lqKey(wh, s, w.i), { ts: Date.now(), b });
  }
  function blockJobs(s, force) {
    const out = [];
    for (const wh of CFG.nodes) {
      if (!NODES[wh]) continue;
      const M = liveModel(s, wh);
      for (const w of hourWins(s)) {
        if (!w.full || !w.done || (!force && GS.get(lqKey(wh, s, w.i)))) continue;
        const a = w.a.getTime(), e = w.b.getTime();
        const need = M.brs.some(b => b.a < e && b.b > a) || M.procs.some(p => {
          const x = p.hrs.find(z => z.w.i === w.i); if (!x || !x.o || x.rawLow) return false;
          const hasP = p.cur.pct != null, ref = hasP ? p.cur.pct : p.cur.r, v = hasP ? x.pct : x.r;
          return ref > 0 && v != null && v < ref * 0.6;
        });
        if (need) out.push(() => fetchBlocks(wh, s, w));
      }
    }
    return out;
  }
  // paros: bloques de 15 min seguidos con el volumen casi en cero. Junto a un break programado (± tolerancia) = justificado
  function liveStops(wh, s, wins, k, cur, el, brs) {
    const tl = [];
    for (const w of wins) { const q = GS.get(lqKey(wh, s, w.i)); if (q && q.b) q.b.forEach(b => tl.push({ i: w.i, t: b.t, e: b.e || b.t + 15 * 60e3, o: (b.p && b.p[k]) || null })); }
    const stops = []; if (!tl.length) return { tl, stops };
    tl.sort((x, y) => x.t - y.t);
    const exp = cur.v && el > 0 ? cur.v / (el * 4) : 0;   // volumen normal por bloque de 15 min en el turno
    tl.forEach(b => { const v = b.o ? b.o.v || 0 : 0; b.idle = exp > 0 ? v < exp * 0.15 * ((b.e - b.t) / 9e5) : v === 0; });
    const tol = (CFG.stopTol != null ? CFG.stopTol : 15) * 60e3;
    let run = null;
    const close = () => {
      if (!run) return;
      const br = brs.find(b => run.t < b.b + tol && run.e > b.a - tol);
      run.min = Math.round((run.e - run.t) / 60e3); run.br = br || null; run.just = !!br; run.lbl = hm(run.t) + '–' + hm(run.e);
      if (br || run.min >= (CFG.stopMin || 30)) stops.push(run);
      run = null;
    };
    for (const b of tl) {
      if (!b.idle) { close(); continue; }
      if (run && b.t === run.e) { run.e = b.e; run.bl.push(b); } else { close(); run = { t: b.t, e: b.e, bl: [b] }; }
    }
    close();
    return { tl, stops };
  }
  function liveModel(s, wh) {
    const { st, en } = shiftWin(s.date, s.sh), now = Date.now(), brs = breaksOf(wh, s.date, s.sh);
    const el = Math.max(0, (Math.min(now, en.getTime()) - st.getTime()) / 3600e3), tot = (en - st) / 3600e3;
    const snap = GS.get(skey(wh, 'T' + s.sh, s.date)), qs = quadsOf(s.date, s.sh);
    const wins = hourWins(s).map(w => Object.assign({}, w, { r: GS.get(lhKey(wh, s, w.i)) }));
    const lim = iso(addDays(parseISO(s.date), -42));
    const base = Object.values(allSnaps()).filter(x => x.wh === wh && x.span === 'T' + s.sh && x.final && !x.empty && x.start < s.date && x.start >= lim && quadsOf(x.start, s.sh).some(q => qs.includes(q)));
    const procs = liveProcs(wh).map(k => {
      const pr = procOf(wh, k);
      const minH = CFG.liveMinH || 0.5;
      const hrs = wins.map(w => {
        const o = w.r && w.r.p && w.r.p[k];
        if (!(o && (o.v || o.h))) return { w, o: null, pct: null, r: null, ok: false, sbr: [], stops: [], paro: [] };
        const rawLow = !(o.h >= minH);
        return { w, o, rawLow, wait: w.full && !(w.r && w.r.done), pct: !rawLow && o.hp && o.h ? o.hp / o.h * 100 : null, r: !rawLow && o.h ? o.v / o.h : null };
      });
      let cur = snap && !snap.empty ? aggSnaps([snap], k) : null;
      if (!cur || !cur.n) cur = aggSnaps(hrs.filter(x => x.o).map(x => ({ p: { [k]: x.o } })), k);
      const hasP = cur.pct != null, ref = hasP ? cur.pct : cur.r;
      const SP = liveStops(wh, s, wins, k, cur, el, brs), bA = aggSnaps(base, k);
      const bSum = (bl, f) => sum(bl.map(b => b.o ? b.o[f] || 0 : 0));
      hrs.forEach(x => {
        if (!x.o) return;
        const a = x.w.a.getTime(), e = Math.min(a + 3600e3, en.getTime());
        x.sbr = brs.filter(b => b.a < e && b.b > a);                     // break programado dentro de la hora
        x.stops = SP.stops.filter(z => z.t < e && z.e > a);                // paros detectados en la hora
        x.paro = x.stops.filter(z => !z.just);                             // paro sin break programado (no justificado)
        x.brk = x.sbr.length > 0 || x.stops.some(z => z.just);
        const bl = SP.tl.filter(b => b.i === x.w.i);
        if (bl.length && (x.brk || x.paro.length)) {
          const inBrk = b => x.sbr.some(br => b.t < br.b && b.e > br.a);
          const jB = new Set(x.stops.filter(z => z.just).flatMap(z => z.bl)), pB = new Set(x.paro.flatMap(z => z.bl));
          const keep = bl.filter(b => !jB.has(b) && !inBrk(b)), keepNP = keep.filter(b => !pB.has(b));
          if (x.brk) { x.prod = { v: bSum(keep, 'v'), h: bSum(keep, 'h'), hp: bSum(keep, 'hp') }; x.lostMin = sum(bl.filter(b => !keep.includes(b)).map(b => (b.e - b.t) / 60e3)); }
          if (x.paro.length) { const h = bSum(keepNP, 'h'), hp = bSum(keepNP, 'hp'); x.npPct = h >= minH && hp ? hp / h * 100 : null; }
        } else if (x.brk) x.lostMin = sum(x.sbr.map(br => (Math.min(br.b, e) - Math.max(br.a, a)) / 60e3));
        const E = x.E = x.prod || x.o;
        x.low = !(E.h >= minH);
        x.ePct = !x.low && E.hp && E.h ? E.hp / E.h * 100 : null; x.eR = !x.low && E.h ? E.v / E.h : null;
        const v = hasP ? x.ePct : x.eR;
        // hora confiable = cerrada hace liveSettle min o más, con horas suficientes, sin valor atípico; con break solo si ya está el detalle de 15 min
        x.odd = !x.paro.length && !(x.brk && !x.prod) && v != null && ref > 0 && (v > ref * 2.5 || v < ref * 0.4);
        x.ok = x.w.full && !x.wait && !x.odd && !x.low && !(x.brk && !x.prod);
        // ⚡ posible atípica alta: más de 50 pts arriba de lo normal del cuadrante (se usa, pero se avisa y se muestra el cierre sin ella)
        x.hi = x.ok && hasP && x.ePct != null && bA.pct != null && x.ePct - bA.pct > 50;
      });
      const done = hrs.filter(x => x.ok), rec = done.slice(-3);
      const recOf = rr => { if (!rr.length) return null; const h = sum(rr.map(x => x.E.h)), hp = sum(rr.map(x => x.E.hp)), v = sum(rr.map(x => x.E.v));
        return { n: rr.length, h, v, pct: hasP && hp && h ? hp / h * 100 : null, r: h ? v / h : null, lbl: rr[0].w.lbl.split('–')[0] + '–' + rr[rr.length - 1].w.lbl.split('–')[1] }; };
      const recent = recOf(rec), hiH = hrs.filter(x => x.hi), recentX = rec.some(x => x.hi) ? recOf(done.filter(x => !x.hi).slice(-3)) : null;
      // ¿siguen corriendo las horas pagadas durante el break? (horas por bloque en break ÷ horas por bloque normal)
      const jbl = SP.stops.filter(z => z.just).flatMap(z => z.bl), nbl = SP.tl.filter(b => !b.idle);
      const hn = avg(nbl.map(b => b.o ? b.o.h : 0)), paidBrk = jbl.length && hn > 0 ? avg(jbl.map(b => b.o ? b.o.h : 0)) / hn : null;
      return { k, pr, cur, base: bA, hrs, hiH, recentX, last: done[done.length - 1] || null, recent, wait: hrs.filter(x => x.o && x.wait), odd: hrs.filter(x => x.odd && !x.wait),
        stops: SP.stops, paro: SP.stops.filter(z => !z.just), paidBrk };
    }).filter(x => x.cur.n || x.hrs.some(h => h.o));
    return { s, wh, st, en, el, tot, qs, procs, brs, nBase: base.length };
  }
  function livePlan(s) {
    const key = planList().find(k => { const p = GS.get(k); return p && p.cols.some(c => c.date === s.date && c.sh === s.sh); });
    if (!key) return null;
    const plan = GS.get(key);
    const rows = planCalc(plan).filter(r => r.found && CFG.nodes.includes(r.f.wh)).map(r => ({ f: r.f, x: r.cells.find(c => c.c.date === s.date && c.c.sh === s.sh) })).filter(r => r.x && r.x.p != null);
    return rows.length ? { plan, rows } : null;
  }
  // % solo con horas cerradas y confiables (sin la hora que FCLM sigue cargando)
  function closedPct(p) { const ok = p.hrs.filter(x => x.ok && x.E && x.E.h && x.E.hp); const h = sum(ok.map(x => x.E.h)), hp = sum(ok.map(x => x.E.hp)); return h && hp ? hp / h * 100 : null; }
  // ¿es realista cerrar en meta? lo que necesita contra su normal del cuadrante
  // si la gente va en ritmo (JPH ≥ 95% de la meta), el resultado depende de la carga: se calcula la densidad que haría falta
  function liveReal(p, cl, wh) {
    if (!cl || cl.need <= 0 || cl.need >= 999 || p.base.pct == null) return null;
    const gap = cl.need - p.base.pct, r = wh ? rdx(p.cur, wh, p.k) : null;
    if (r && r.pace >= 95) { const dn = cl.need / r.pace * 100; return { ok: gap <= 10, gap, load: true, pace: r.pace, densNeed: dn - 100, densNow: r.dens - 100 }; }
    return { ok: gap <= 10, gap, load: false };
  }
  const loadTxt = rl => `depende de la carga: con el ritmo actual (${f1(rl.pace)}%), cierra en meta si la densidad de lo que resta llega a ${sgp(rl.densNeed, 0)} contra la meta (hoy ${sgp(rl.densNow, 0)})`;
  const liveMix = (wh, p) => { const r = rdx(p.cur, wh, p.k); return rdxIsMix(r) ? ` Es mezcla: JPH al ${f1(r.pace)}% de la meta; no es desempeño.` : ''; };
  function liveBriefX(M, p) {
    const c = liveClose(M, p), rl = liveReal(p, c, M.wh), cp = closedPct(p), r = rdx(p.cur, M.wh, p.k), o = [];
    if (cp != null && p.cur.pct != null && Math.abs(cp - p.cur.pct) >= 3) o.push(`solo horas cerradas ${f1(cp)}%`);
    if (r) o.push(`ritmo JPH ${f1(r.pace)}% · densidad ${fSign(r.densPts)} pts → ${RDX_L[rdxCls(r)]}`);
    if (c) o.push(`${c.n < 3 ? 'cierre preliminar' : 'cierre estimado'} ${f1(c.proj)}%${c.need <= 0 ? ' (meta asegurada)' : ` (necesita ${f1(c.need)}% en lo que resta${rl ? (rl.load && c.need > c.lastPct ? ': ' + loadTxt(rl) : rl.ok ? ': realista' : `: no realista, ${f1(rl.gap)} pts arriba de su normal`) : ''})`}${c.projX != null ? ` · sin la hora ⚡ ~${f1(c.projX)}%` : ''}`);
    if (p.hiH && p.hiH.length) o.push(`⚡ posible atípica alta: ${p.hiH.map(x => x.w.lbl.split('–')[0] + ' ' + f1(x.ePct) + '%').join(', ')} (revisar en FCLM)`);
    return o.length ? ' · ' + o.join(' · ') : '';
  }
  function live3(M, p, LP) {
    const el = Math.max(M.el, 0.25), hasPlan = p.cur.pct != null, rem = Math.max(0, M.tot - M.el);
    const norm = (a, hrs) => Object.assign({}, a, { v: a.v / hrs, h: a.h / hrs });
    const prev = p.base.n ? norm(p.base, p.base.n * M.tot) : null;
    const vals = p.hrs.filter(x => x.ok).map(x => hasPlan ? x.ePct : x.eR);
    const dhs = p.hrs.filter(x => x.ok && x.o.hp).map(x => x.o.dh).filter(x => x != null);
    const ex = [];
    if (p.recent && hasPlan && p.recent.pct != null) ex.push(`Últimas ${p.recent.n === 1 ? 'hora cerrada' : p.recent.n + ' h cerradas'} (${p.recent.lbl}): ${f1(p.recent.pct)}% contra ${f1(p.cur.pct)}% del acumulado.`);
    if (p.wait.length) ex.push(`La hora ${p.wait.map(x => x.w.lbl).join(', ')} todavía se está cargando en FCLM; entra al cálculo ${CFG.liveSettle || 20} min después de cerrar.`);
    const js = p.stops.filter(z => z.just), bh = p.hrs.filter(x => x.brk && x.o && x.w.full);
    if (bh.length) ex.push(`☕ Break descontado (paro justificado, no cuenta en la proyección ni en alertas): ${js.length ? js.map(z => `producción parada ${z.lbl} (${z.min} min)`).join(', ') : 'horario ' + [...new Set(bh.flatMap(x => x.sbr.map(b => b.lbl)))].join(', ')}${(t => t ? '; sin el break: ' + t : '')(bh.filter(x => x.prod && x.ePct != null && hasPlan).map(x => x.w.lbl.split('–')[0] + ' ' + f1(x.ePct) + '%').join(', '))}.`);
    if (p.paro.length) ex.push(`⚠ Paro sin break programado: ${p.paro.map(z => `${z.lbl} (${z.min} min)`).join(', ')}. Revisa si faltó carga, gente o sistema.`);
    if (p.odd.length) ex.push(`${p.odd.length === 1 ? 'La hora' : 'Las horas'} ${p.odd.map(x => x.w.lbl + ' (' + (hasPlan ? f1(x.pct) + '%' : f1(x.r) + '/h') + ')').join(', ')} ${p.odd.length === 1 ? 'salió atípica y no se usó' : 'salieron atípicas y no se usaron'} en la proyección; conviene revisarla en FCLM.`);
    const cp = closedPct(p);
    if (p.hiH && p.hiH.length && hasPlan && p.base.pct != null) ex.push(`⚡ ${p.hiH.length === 1 ? 'La hora' : 'Las horas'} ${p.hiH.map(x => x.w.lbl + ' (' + f1(x.ePct) + '%)').join(', ')} ${p.hiH.length === 1 ? 'va' : 'van'} más de 50 pts arriba de lo normal (${f1(p.base.pct)}%): puede ser real (carga muy densa) o horas que faltan por cargar o están en otra función. Revísala en FCLM antes de confiar en el cierre.`);
    if (cp != null && hasPlan && Math.abs(cp - p.cur.pct) >= 3) ex.unshift(`Solo con horas cerradas va en ${f1(cp)}%; el acumulado (${f1(p.cur.pct)}%) incluye la hora que FCLM sigue cargando, así que todavía puede moverse.`);
    const rx = rdx(p.cur, M.wh, p.k);
    if (rx) ex.unshift(`Ritmo vs densidad (acumulado): ${rdxTxt(rx, 1, 'hasta ahora')}${rdxIsMix(rx) && hasPlan && p.cur.pct >= 100 ? ' → la densidad le quita algo, pero el ritmo lo compensa y va en meta.' : rdxIsMix(rx) ? ` → es mezcla: la gente va en ritmo; no muevas gente por esto y escálalo (a este paso ~${fInt(rx.mixH / el * M.tot)} h en el turno).` : rx.pace < 95 ? ' → el ritmo sí está bajo: revisar flujo, paros y gente.' : '.'}`);
    const ind = (IND[M.wh] || []).find(x => x.k === p.k), snap = M.s ? GS.get(skey(M.wh, 'T' + M.s.sh, M.s.date)) : null;
    if (ind && snap && snap.p) {
      const parts = ind.ind.map(j => ({ n: (procOf(M.wh, j) || { n: j }).n, h: (snap.p[j] && snap.p[j].h) || 0 })).filter(x => x.h >= 0.5).sort((a, b) => b.h - a.h);
      const ih = sum(parts.map(x => x.h)), t = p.cur.h || 0;
      if (parts.length && t) ex.push(`Horas indirectas: ${parts.map(x => x.n + ' ' + f1(x.h) + ' h').join(', ')} = ${f1(ih / (ih <= t ? t : t + ih) * 100)}% de las horas del proceso. Es lo primero que se puede pasar a trabajo directo.`);
    }
    const fl = LP && LP.rows.find(r => r.f.wh === M.wh && (r.f.act.p ? r.f.act.p.includes(p.k) : r.f.act.fr === p.k));
    if (fl && fl.x.v != null && fl.x.pExp) ex.push(`Plan semanal (${fl.f.n}): ${fInt(fl.x.v)} de ${fInt(fl.x.pExp)} ${fl.f.u} esperadas a esta hora (${f1(fl.x.pct)}%).`);
    const L = explain3({ name: M.wh + ' · ' + p.pr.n, cur: Object.assign(norm(p.cur, el), { dhv: p.cur.dhv }), prev, prevLbl: 'lo normal de ' + M.qs.join('/'),
      per: 'hora', perP: 'h', horizon: Math.max(1, Math.round(rem)), skipVol: !!rx, vals, dhPer: dhs.length ? avg(dhs) : null, extraWhy: ex.join(' ') });
    const cl = liveClose(M, p), rl = liveReal(p, cl, M.wh);
    const realTxt = !cl || cl.need <= 0 || cl.need <= cl.lastPct || !rl ? '' : rl.load ? ` La gente va en ritmo, así que ${loadTxt(rl)}. No se recupera moviendo gente.` : rl.ok ? (rdxIsMix(rx) ? ` Su normal en ${M.qs.join('/')} es ${f1(p.base.pct)}%, pero como es mezcla solo se alcanza si mejora la densidad de la carga; la gente ya va en ritmo.` : ` Es alcanzable: su normal en ${M.qs.join('/')} es ${f1(p.base.pct)}%.`) : ` No es realista: es ${f1(rl.gap)} pts más que su normal (${f1(p.base.pct)}%); no se recupera con esfuerzo, enfoca la gente donde sí se puede recuperar.${rdxIsMix(rx) ? ' Como es mezcla, tampoco se recupera con más gente.' : ''}`;
    if (cl) L[2] = { k: 'Hacia dónde', lvl: cl.proj >= 100 ? 'good' : 'bad', t: `${cl.n < 3 ? `Preliminar (solo ${cl.n} h confiables; mejora cuando entren más horas cerradas). ` : ''}Quedan ${f1(cl.rem)} h. ${cl.n ? `Si sigue al ritmo de ${cl.n === 1 ? 'la última hora cerrada' : 'las últimas ' + cl.n + ' h cerradas'} (${f1(cl.lastPct)}%)` : `Si sigue al ritmo del acumulado (${f1(cl.lastPct)}%)`}, cierra el turno en ~${f1(cl.proj)}%${cl.pend.length ? ` (ya descuenta el break de ${cl.pend.map(b => b.lbl).join(' y ')})` : ''}. ` + (cl.need <= 0 ? 'La meta del turno ya está asegurada aunque no se produzca nada más.' : cl.need <= cl.lastPct ? `Para cerrar en meta basta con ${f1(cl.need)}% en lo que resta.` : `Para cerrar en meta se necesita ${f1(cl.need)}% en lo que resta: más de lo que van ${cl.n ? 'las últimas horas' : 'en el acumulado'}.`) + realTxt + (cl.projX != null ? ` Sin la hora ⚡ (últimas horas en ${f1(cl.lastX)}%) cerraría en ~${f1(cl.projX)}%${cl.need > 0 ? (cl.need <= cl.lastX ? ', todavía en meta' : ', abajo de la meta') : ''}.` : '') };
    if (rem < 0.25) L[2] = { k: 'Hacia dónde', lvl: 'info', t: `Turno cerrado${hasPlan ? ` con ${f1(p.cur.pct)}% de la meta` : ''}${hasPlan && prev && prev.pct != null ? ` (${fSign(p.cur.pct - prev.pct)} pts contra lo normal)` : ''}. Para compararlo con otros turnos usa 🔎 Enfoque.` };
    return L;
  }
  function liveAlerts(s) {
    const out = [], thr = CFG.liveAlert;
    for (const wh of CFG.nodes) {
      if (!NODES[wh]) continue;
      const M = liveModel(s, wh); if (M.el < 2) continue;
      for (const p of M.procs) {
        if (p.cur.pct != null && p.cur.h >= 3 && p.cur.pct < thr)
          out.push({ key: wh + '|' + p.k + '|acum', lvl: 'bad', t: `${wh} ${p.pr.n}: va en ${f1(p.cur.pct)}% de la meta en el turno${p.base.pct != null ? ` (lo normal: ${f1(p.base.pct)}%)` : ''}.${liveMix(wh, p)}` });
        else if (p.recent && p.recent.pct != null && p.recent.h >= 1.5 && p.recent.pct < thr && (p.base.pct == null || p.recent.pct < p.base.pct - 10))
          out.push({ key: wh + '|' + p.k + '|h' + p.last.w.i, lvl: 'warn', t: `${wh} ${p.pr.n}: ${p.recent.n === 1 ? 'la última hora cerrada' : 'las últimas ' + p.recent.n + ' h cerradas'} (${p.recent.lbl}) ${p.recent.n === 1 ? 'bajó' : 'bajaron'} a ${f1(p.recent.pct)}%${p.base.pct != null ? ` (lo normal: ${f1(p.base.pct)}%)` : ''}.` });
      }
    }
    const LP = livePlan(s);
    for (const wh of CFG.nodes) {
      if (!NODES[wh]) continue;
      const pg = {};
      for (const p of liveModel(s, wh).procs) p.paro.forEach(z => { (pg[z.t] = pg[z.t] || { z, n: [] }).n.push(p.pr.n); });
      Object.values(pg).forEach(g => out.push({ key: wh + '|paro|' + g.z.t, lvl: 'warn', t: `${wh}: paro de ${g.z.min} min sin break programado (${g.z.lbl}) en ${g.n.length > 2 ? g.n.length + ' procesos' : g.n.join(' y ')}. Revisa si faltó carga, gente o sistema.` }));
    }
    if (LP) for (const r of LP.rows) if (r.x.state === 'cur' && r.x.frac >= 0.2 && r.x.pct != null && r.x.pct < CFG.planYellow)
      out.push({ key: 'plan|' + r.f.k, lvl: 'bad', t: `Plan semanal · ${r.f.n}: van ${fInt(r.x.v)} de ${fInt(r.x.pExp)} ${r.f.u} esperadas a esta hora (${f1(r.x.pct)}%).` });
    return out;
  }
  function notify(title, text) {
    try { if (typeof GM_notification === 'function') { GM_notification({ title, text, timeout: 20000, onclick: () => { try { window.focus(); } catch (e) { /* */ } switchView('fct-live'); } }); return; } } catch (e) { /* */ }
    try { if ('Notification' in window && Notification.permission === 'granted') { const n = new Notification(title, { body: text }); n.onclick = () => { window.focus(); switchView('fct-live'); }; } } catch (e) { /* */ }
  }
  function checkLiveAlerts(s, silent) {
    const cs = curShift(); if (cs.gap || shKey(cs) !== shKey(s)) { if (shKey(cs) !== shKey(s)) return; LS.alerts = []; return; }
    LS.alerts = liveAlerts(s);
    if (silent) return;
    const seen = GS.get('liveSeen', { s: '', k: [] }); if (seen.s !== shKey(s)) { seen.s = shKey(s); seen.k = []; }
    const fresh = LS.alerts.filter(a => !seen.k.includes(a.key));
    if (!fresh.length) return;
    seen.k.push(...fresh.map(a => a.key)); GS.set('liveSeen', seen);
    toast('🔴 Turno en vivo: ' + fresh[0].t + (fresh.length > 1 ? ` (+${fresh.length - 1} más)` : ''), 9000);
    if (CFG.liveNotify) notify('FCLM · Turno en vivo', fresh.slice(0, 3).map(a => a.t).join('\n') + (fresh.length > 3 ? `\n+${fresh.length - 3} más` : ''));
  }
  function liveTick() {
    if (!CFG.liveOn || LS.busy || SYNC.running) return;
    const cs = curShift(); if (cs.gap) { if (LS.alerts.length) { LS.alerts = []; updFab(); } return; }
    if (Date.now() - LS.ts < CFG.liveMin * 60e3) return;
    const lk = GS.get('liveLock'); if (lk && lk.id !== TAB && Date.now() - lk.ts < CFG.liveMin * 2 * 60e3) return;
    GS.set('liveLock', { id: TAB, ts: Date.now() });
    liveRefresh(false, cs);
  }
  function updFab() {
    const n = LS.alerts.length, b = document.getElementById('fct2-t');
    if (b) {
      b.classList.toggle('alert', n > 0);
      const bb = b.querySelector('.fct-fabb'); if (bb) { bb.style.display = n ? '' : 'none'; bb.textContent = n; }
      b.title = n ? `${n} alerta(s) del turno en curso · clic para verlas` : 'FCLM: Tendencias · Enfoque · Plan semanal · En vivo · Rate por AA';
    }
    document.querySelectorAll('.fct-nav [data-view="fct-live"]').forEach(e => { e.innerHTML = '🔴 En vivo' + (n ? ` <span class="fct-badge">${n}</span>` : ''); });
  }
  function liveSel(MS) {
    for (const M of MS) for (const p of M.procs) if (M.wh + '|' + p.k === LS.k) return { M, p };
    for (const M of MS) { const p = M.procs.find(x => x.k !== 'rcDA' && x.cur.pct != null) || M.procs[0]; if (p) return { M, p }; }
    return null;
  }
  function openLive() {
    const { fresh } = modal('fct-live', '');
    renderLive();
    if (fresh || Date.now() - LS.ts > 5 * 60e3) liveRefresh(false);
  }
  function renderLive() {
    const mo = document.getElementById('fct-live'); if (!mo || mo.style.display === 'none') return;
    killLCharts();
    const body = mo.querySelector('.fct-body'), keep = body.scrollTop;
    const shs = liveShifts(); if (LS.pick >= shs.length) LS.pick = 0;
    const s = shs[LS.pick];
    if (LS.node !== 'AMB' && !CFG.nodes.includes(LS.node)) LS.node = 'AMB';
    const nodes = LS.node === 'AMB' ? CFG.nodes : [LS.node];
    const MS = nodes.map(wh => liveModel(s, wh)), LP = livePlan(s), M0 = MS[0], sel = liveSel(MS);
    const closed = M0.el >= M0.tot - 1e-6;
    const acts = mo.querySelector('.fct-acts');
    acts.innerHTML = `<span class="fct-sync" id="fct-lst">${esc(liveStatus())}</span><button class="fct-btn pri" data-a="lref" ${LS.busy ? 'disabled' : ''}>⟳ Actualizar</button>`;
    acts.querySelector('[data-a=lref]').onclick = () => liveRefresh(false, s);
    const allP = MS.flatMap(M => M.procs.map(p => [M.wh + '|' + p.k, (nodes.length > 1 ? M.wh + ' · ' : '') + p.pr.n]));
    body.innerHTML = `<div class="fct-prog" id="fct-lprog" style="${LS.busy ? '' : 'display:none'}"><div style="width:${LS.total ? Math.round(LS.done / LS.total * 100) : 0}%"></div></div>
      <div class="fct-bar"><span class="fct-lb">Turno</span><select id="lv-sh">${shs.map((x, i) => `<option value="${i}" ${i === LS.pick ? 'selected' : ''}>${dLbl(x.date, x.sh)} · ${quadsOf(x.date, x.sh).join(' + ')}${i === 0 && !x.gap ? ' · en curso' : ''}</option>`).join('')}</select>
        <span class="fct-lb">Nodo</span><div class="fct-seg" data-g="lnode">${CFG.nodes.map(n => [n, n]).concat([['AMB', 'Ambos']]).map(o => `<button data-v="${o[0]}" class="${o[0] === LS.node ? 'on' : ''}">${o[1]}</button>`).join('')}</div>
        ${allP.length ? `<span class="fct-lb">Proceso</span><select id="lv-k">${allP.map(o => `<option value="${o[0]}" ${sel && o[0] === sel.M.wh + '|' + sel.p.k ? 'selected' : ''}>${esc(o[1])}</option>`).join('')}</select>` : ''}
        <span class="fct-sp"></span><button class="fct-btn${LS.optOpen ? ' on' : ''}" id="lv-opt" title="Revisión automática, alertas, avisos y breaks">⚙ Opciones</button></div>
      <div class="fct-bar" id="lv-optrow" style="${LS.optOpen ? '' : 'display:none'}">
        <label class="fct-chk"><input type="checkbox" id="lv-auto" ${CFG.liveOn ? 'checked' : ''}> Revisar cada <input type="number" id="lv-min" min="10" max="120" step="5" value="${CFG.liveMin}"> min</label>
        <label class="fct-chk">Alerta bajo <input type="number" id="lv-thr" min="50" max="100" value="${CFG.liveAlert}">%</label>
        <label class="fct-chk" title="Aviso de Windows aunque estés en otra ventana (con una pestaña de FCLM abierta)"><input type="checkbox" id="lv-ntf" ${CFG.liveNotify ? 'checked' : ''}> 🔔 Aviso de Windows</label>
        <span class="fct-mut">☕ Breaks: ${nodes.map(wh => `${wh} ${s.sh === 'D' ? 'Day' : 'Night'} ${breaksOf(wh, s.date, s.sh).map(b => b.lbl).join(', ') || 'sin breaks'}`).join(' · ')} · <a href="#" id="lv-brk">editar en Ajustes</a></span></div>
      <div class="fct-help"><b>${dLbl(s.date, s.sh)}</b> · ${s.sh === 'D' ? 'Day 07:00–19:00' : 'Night 19:00–05:30'} · ${M0.qs.join(' + ')} · ${closed ? 'turno cerrado' : `${f1(M0.el)} h de ${f1(M0.tot)} h (${Math.round(M0.el / M0.tot * 100)}%)`}${LS.pick === 0 && s.gap ? ' · <b>Fuera de turno (05:30–07:00)</b>: se muestra el Night que acaba de terminar; el Day empieza a las 07:00.' : ''}</div>
      ${LS.err && !LS.busy ? `<div class="fct-warn">⚠ ${esc(LS.err)}</div>` : ''}
      <div id="lv-main" class="fct-main"></div>`;
    body.querySelector('#lv-sh').onchange = e => { LS.pick = +e.target.value; renderLive(); liveRefresh(false); };
    body.querySelectorAll('[data-g=lnode] button').forEach(b => b.onclick = () => { LS.node = b.dataset.v; renderLive(); });
    const ks = body.querySelector('#lv-k'); if (ks) ks.onchange = e => { LS.k = e.target.value; renderLive(); };
    body.querySelector('#lv-opt').onclick = e => { LS.optOpen = !LS.optOpen; body.querySelector('#lv-optrow').style.display = LS.optOpen ? '' : 'none'; e.currentTarget.classList.toggle('on', LS.optOpen); };
    body.querySelector('#lv-brk').onclick = e => { e.preventDefault(); openSettings(); };
    body.querySelector('#lv-auto').onchange = e => { CFG.liveOn = e.target.checked; saveCfg(); updLiveProg(); };
    body.querySelector('#lv-min').onchange = e => { CFG.liveMin = Math.max(10, Math.min(120, +e.target.value || 20)); saveCfg(); updLiveProg(); };
    body.querySelector('#lv-thr').onchange = e => { CFG.liveAlert = Math.max(50, Math.min(100, +e.target.value || 85)); saveCfg(); checkLiveAlerts(liveShifts()[0], true); renderLive(); updFab(); };
    body.querySelector('#lv-ntf').onchange = async e => {
      CFG.liveNotify = e.target.checked; saveCfg();
      if (CFG.liveNotify && typeof GM_notification !== 'function' && 'Notification' in window && Notification.permission === 'default') { try { await Notification.requestPermission(); } catch (er) { /* */ } }
      if (CFG.liveNotify) notify('FCLM · Turno en vivo', 'Así se verán los avisos del turno.');
    };
    const main = body.querySelector('#lv-main'), done = () => { body.scrollTop = keep; };
    if (!MS.some(M => M.procs.length)) {
      main.innerHTML = `<div class="fct-empty"><div style="font-size:40px">🔴</div><h3>${LS.busy ? 'Consultando el turno en FCLM…' : 'Todavía no hay datos de este turno'}</h3><p>${LS.busy ? 'Primero el acumulado del turno y después hora por hora.' : 'Pulsa ⟳ Actualizar. Si el turno acaba de empezar, FCLM puede tardar unos minutos en mostrar actividad.'}</p></div>`;
      return done();
    }
    const alerts = LS.pick === 0 && !s.gap ? LS.alerts.filter(a => a.key.startsWith('plan|') || nodes.some(n => a.key.startsWith(n + '|'))) : [];
    const alertHtml = alerts.length ? `<div class="fct-warn"><b>🔴 ${alerts.length} alerta${alerts.length > 1 ? 's' : ''} del turno</b>${alerts.map(a => `<div>• ${esc(a.t)}</div>`).join('')}</div>` : '';
    const kpLive = (M, p) => {
      const v = p.cur.pct, hasP = v != null, d = hasP && p.base.pct != null ? v - p.base.pct : null, cl = liveClose(M, p);
      const ic = (p.paro.length ? ' <span title="Paro sin break programado">⚠</span>' : '') + (p.hrs.some(x => x.brk && x.o) ? ' <span title="Hubo break: no cuenta en la proyección ni en alertas">☕</span>' : '') + (p.wait.length ? ' <span title="FCLM aún carga la última hora">⏳</span>' : '') + (p.hiH && p.hiH.length ? ` <span title="Posible hora atípica alta: ${p.hiH.map(x => x.w.lbl + ' ' + f1(x.ePct) + '%').join(', ')}">⚡</span>` : '');
      const nrm = hasP ? (p.base.pct != null ? `normal ${f1(p.base.pct)}% <b style="color:${d >= 0 ? LV.good : LV.bad}">(${fSign(d)} pts)</b>` : 'normal —') : (p.base.r ? `normal ${f1(p.base.r)}/h` : 'normal —');
      const rl = liveReal(p, cl, M.wh), rx = rdx(p.cur, M.wh, p.k), fin = cl ? `${cl.n < 3 ? 'prelim. ' : ''}cierre ~${f1(cl.proj)}% · ${cl.need <= 0 ? '<b style="color:' + LV.good + '">meta asegurada</b>' : 'necesita ' + f1(cl.need) + '%' + (rl && rl.load && cl.need > cl.lastPct ? ' <b style="color:' + LV.warn + '" title="' + esc(loadTxt(rl)) + '">depende de la carga</b>' : rl && !rl.ok ? ' <b style="color:' + LV.bad + '">no realista</b>' : '')}${cl.projX != null ? ` · sin ⚡ ~${f1(cl.projX)}%` : ''}` : closed ? 'turno cerrado' : hasP ? 'cierre: —' : 'sin meta';
      return `<div class="fct-kpi" style="border-left-color:${hasP ? semColor(v) : '#0a84ff'}" title="${fInt(p.cur.v)} u · ${f1(p.cur.h)} h"><div class="fct-kn" title="${esc(p.pr.d)}">${esc(p.pr.n)}${ic}</div>
        <div class="fct-kv" style="color:${hasP ? semColor(v) : '#f5f5f7'}">${hasP ? f1(v) + '%' : f1(p.cur.r)}</div>
        <div class="fct-ks">${hasP ? 'del turno · ' : 'rate/h · '}${nrm}</div>
        <div class="fct-ks">${fin}</div>${rx ? `<div class="fct-ks" title="Ritmo = JPH contra la meta JPH · densidad = puntos que la mezcla quita o suma">ritmo ${f1(rx.pace)}% · dens ${fSign(rx.densPts)} pts · <b style="color:${rdxCls(rx) === 'ok' ? LV.good : rdxCls(rx) === 'mezcla' ? LV.warn : LV.bad}">${RDX_L[rdxCls(rx)]}</b></div>` : ''}</div>`;
    };
    const heads = MS.map(M => {
      if (!M.procs.length) return `<div class="fct-sec">${M.wh}: sin actividad en este turno.</div>`;
      const P = M.procs.filter(p => p.cur.pct != null), ok = P.filter(p => p.cur.pct >= 100).length, lo = P.length ? P.reduce((a, b) => b.cur.pct < a.cur.pct ? b : a) : null;
      return `<div class="fct-sec" style="margin:2px 0 0">${M.wh}: ${ok} de ${P.length} procesos en meta${lo ? ` · más bajo: ${esc(lo.pr.n)} (${f1(lo.cur.pct)}%)` : ''} <span class="fct-mut">· "lo normal" = ${M.nBase} turnos ${s.sh === 'D' ? 'Day' : 'Night'} del mismo cuadrante</span></div><div class="fct-kpis">${M.procs.map(p => kpLive(M, p)).join('')}</div>`;
    }).join('');
    const LR = LP ? LP.rows.filter(r => nodes.includes(r.f.wh)) : [];
    const planHtml = LR.length ? `<div class="fct-sec" style="margin-top:2px">Plan semanal WK${LP.plan.wk} · este turno</div><div class="fct-tw"><table class="fct-tbl"><thead><tr><th>Flujo</th><th>Plan del turno</th><th>Esperado a esta hora</th><th>Real</th><th>%</th></tr></thead><tbody>${LR.map(r => `<tr><td class="fct-tn">${esc(r.f.n)}</td><td>${fInt(r.x.p)}</td><td>${fInt(r.x.pExp)}</td><td>${fInt(r.x.v)}</td><td><b style="color:${pSem(r.x.pct)}">${r.x.pct == null ? '—' : f1(r.x.pct) + '%'}</b></td></tr>`).join('')}</tbody></table></div>` : '';
    const cellLive = x => {
      const sym = !x.w.full || x.wait ? '⏳' : x.brk ? '☕' : (x.paro.length || x.odd) ? '⚠' : '';
      const why = !x.w.full ? 'hora en curso' : x.wait ? `FCLM aún carga esta hora (entra ${CFG.liveSettle || 20} min después de cerrar)`
        : x.brk ? `break ${x.sbr.map(b => b.lbl).join(', ') || 'detectado'}${x.lostMin ? ` · ${Math.round(x.lostMin)} min parados` : ''}${x.prod ? (x.ePct != null ? ` · sin break ${f1(x.ePct)}%` : '') : ' · falta el detalle de 15 min: no entra en la proyección'}`
        : x.paro.length ? `paro sin break programado ${x.paro.map(z => z.lbl + ' (' + z.min + ' min)').join(', ')}${x.npPct != null ? ` · sin el paro ${f1(x.npPct)}%` : ''}` : x.odd ? 'valor atípico: no entra en la proyección, revísalo en FCLM' : '';
      const tt = `${fInt(x.o.v)} u · ${f1(x.o.h)} h${why ? ' · ' + why : ''}`;
      if (x.rawLow) return `<td class="fct-mut" title="${esc(tt)} · menos de ${CFG.liveMinH || 0.5} h pagadas">${fInt(x.o.v)} u${sym}<div>${f1(x.o.h)} h</div></td>`;
      const sub = x.brk && x.ePct != null ? 'sin break ' + f1(x.ePct) + '%' : x.paro.length && x.npPct != null ? 'sin paro ' + f1(x.npPct) + '%' : f1(x.r) + '/h';
      return `<td title="${esc(tt)}" style="${x.ok ? '' : 'opacity:.6'}"><b style="color:${x.pct == null ? '#f5f5f7' : semColor(x.pct)}">${x.pct == null ? f1(x.r) : f1(x.pct) + '%'}</b>${sym}<div class="fct-mut">${sub}</div></td>`;
    };
    const wins = hourWins(s);
    const rowsH = MS.flatMap(M => M.procs.map(p => `<tr><td class="fct-tn">${nodes.length > 1 ? M.wh + ' · ' : ''}${esc(p.pr.n)}</td>${p.hrs.map(x => !x.o ? '<td class="fct-mut">—</td>' : cellLive(x)).join('')}<td class="sep"><b style="color:${p.cur.pct == null ? '#f5f5f7' : semColor(p.cur.pct)}">${p.cur.pct == null ? f1(p.cur.r) : f1(p.cur.pct) + '%'}</b></td></tr>`)).join('');
    const wBrk = w => MS.some(M => M.brs.some(b => b.a < w.b.getTime() && b.b > w.a.getTime()));
    const tbl = `<div class="fct-tw"><table class="fct-tbl fct-mtx"><thead><tr><th>Proceso</th>${wins.map(w => `<th>${w.lbl}${wBrk(w) ? ' ☕' : ''}</th>`).join('')}<th class="sep">Turno</th></tr></thead><tbody>${rowsH}</tbody></table></div>`;
    const L3 = sel ? live3(sel.M, sel.p, LP) : null;
    const others = MS.flatMap(M => M.procs.filter(p => !(sel && M === sel.M && p === sel.p)).map(p => sum3Html(M.wh + ' · ' + p.pr.n, '#64d2ff', live3(M, p, LP)))).join('');
    main.innerHTML = `${alertHtml}${heads}
      ${L3 ? `<div class="fct-s3g">${sum3Html('🎯 En corto · ' + sel.M.wh + ' · ' + sel.p.pr.n, '#0a84ff', L3)}</div>` : ''}
      ${planHtml}
      <div class="fct-grid2"><div class="fct-card"><div class="fct-sec">% de la meta por hora <span class="fct-mut">(horas confiables; con break, la parte sin break)</span></div><div class="fct-cv"><canvas id="lv-c1"></canvas></div></div>
        <div class="fct-card"><div class="fct-sec">${sel ? esc(sel.M.wh + ' · ' + sel.p.pr.n) + ': volumen y rate por hora' : 'Volumen y rate por hora'}</div><div class="fct-cv"><canvas id="lv-c2"></canvas></div></div></div>
      <div class="fct-insw"><button class="fct-insbtn${LS.tblOpen ? ' on' : ''}" id="lv-tblb">⏱ ${LS.tblOpen ? 'Ocultar' : 'Ver'} hora por hora <span class="fct-car">${LS.tblOpen ? '▴' : '▾'}</span></button></div>
      <div id="lv-tbl" style="${LS.tblOpen ? '' : 'display:none'}"><div class="fct-note" style="margin:0 0 6px">El dato principal es la columna Turno. ⏳ en curso o cargando · ☕ break (paro justificado) · ⚠ revisar (paro sin break o valor atípico) · en gris: menos de ${CFG.liveMinH || 0.5} h pagadas. Pasa el mouse sobre una celda para ver el detalle.</div>${tbl}</div>
      ${insButton('lv-insbox', !!LS.insOpen, 0)}
      <div id="lv-insbox" class="fct-ins" style="${LS.insOpen ? '' : 'display:none'}"><div class="fct-insmeta">"Lo normal" sale de los turnos ${s.sh === 'D' ? 'Day' : 'Night'} del mismo cuadrante (${M0.qs.join(' / ')}) de las últimas 6 semanas que ya están descargados${M0.nBase ? ` (${M0.nBase} turnos)` : '. Todavía no hay: se llena con la sincronización o desde 🔎 Enfoque'}.</div><div class="fct-s3g">${others || '<span class="fct-mut">Sin otros procesos.</span>'}</div></div>`;
    wireIns(main, 'lv-insbox', () => !!LS.insOpen, o => { LS.insOpen = o; });
    main.querySelector('#lv-tblb').onclick = e => { LS.tblOpen = !LS.tblOpen; main.querySelector('#lv-tbl').style.display = LS.tblOpen ? '' : 'none'; e.currentTarget.classList.toggle('on', LS.tblOpen); e.currentTarget.innerHTML = `⏱ ${LS.tblOpen ? 'Ocultar' : 'Ver'} hora por hora <span class="fct-car">${LS.tblOpen ? '▴' : '▾'}</span>`; };
    const C = getChart(); if (!C) return done();
    C.defaults.color = '#c7c7cc'; C.defaults.font.family = "-apple-system,'Segoe UI',Roboto,sans-serif";
    const grid = { color: 'rgba(255,255,255,.06)' }, legend = { position: 'bottom', labels: { boxWidth: 10, font: { size: 10.5 } } };
    const labels = wins.map(w => w.lbl.split('–')[0] + (wBrk(w) ? ' ☕' : ''));
    const ds = [];
    MS.forEach((M, mi) => M.procs.forEach((p, pi) => {
      if (!p.hrs.some(x => x.ok && x.ePct != null)) return; const col = PALETTE[pi % PALETTE.length];
      ds.push({ label: (nodes.length > 1 ? M.wh + ' · ' : '') + p.pr.n, data: p.hrs.map(x => x.ok ? x.ePct : null), borderColor: col, backgroundColor: col, borderDash: mi ? [6, 4] : [], tension: .25, spanGaps: true, pointRadius: 3, borderWidth: p.k === 'rcDA' ? 3 : 2 });
    }));
    ds.push({ label: 'Meta 100%', data: labels.map(() => 100), borderColor: 'rgba(255,255,255,.35)', borderDash: [4, 4], borderWidth: 1, pointRadius: 0 });
    LCH.push(new C(main.querySelector('#lv-c1'), { type: 'line', data: { labels, datasets: ds },
      options: { responsive: true, maintainAspectRatio: false, animation: false, interaction: { mode: 'index', intersect: false }, plugins: { legend, tooltip: { callbacks: { label: c => c.dataset.label + ': ' + (c.raw == null ? '—' : f1(c.raw) + '%') } } },
        scales: { x: { grid }, y: { grid, ticks: { callback: v => v + '%' } } } } }));
    if (sel) {
      const p = sel.p;
      LCH.push(new C(main.querySelector('#lv-c2'), { type: 'bar', data: { labels, datasets: [
        { type: 'bar', label: 'Volumen', data: p.hrs.map(x => x.o ? x.o.v : null), backgroundColor: p.hrs.map(x => x.brk ? 'rgba(191,90,242,.5)' : !x.ok ? 'rgba(142,142,147,.45)' : hexA(x.ePct == null ? '#0a84ff' : semColor(x.ePct), .7)), borderRadius: 3, yAxisID: 'y' },
        { type: 'line', label: 'Rate por hora', data: p.hrs.map(x => x.ok ? x.eR : null), borderColor: '#64d2ff', backgroundColor: '#64d2ff', pointRadius: 3, borderWidth: 2, yAxisID: 'y2', spanGaps: true }]
        .concat(p.base.r ? [{ type: 'line', label: 'Rate normal', data: labels.map(() => p.base.r), borderColor: 'rgba(255,159,10,.85)', borderDash: [6, 4], pointRadius: 0, borderWidth: 1.5, yAxisID: 'y2' }] : []) },
        options: { responsive: true, maintainAspectRatio: false, animation: false, interaction: { mode: 'index', intersect: false }, plugins: { legend },
          scales: { x: { grid }, y: { grid, title: { display: true, text: 'unidades' } }, y2: { position: 'right', grid: { display: false }, title: { display: true, text: 'rate/h' } } } } }));
    }
    done();
  }

  /* =====================================================================
   *  ACTUALIZACIÓN DESDE GITHUB
   * ===================================================================== */
  const UPD_URL = 'https://raw.githubusercontent.com/datona44/Tamper-Monkis/main/FCLM_Tendencias.user.js';
  const UPD = { busy: false, latest: GS.get('updLatest', null), ts: GS.get('updTs', 0) };
  const verCmp = (a, b) => { const x = String(a).split('.').map(Number), y = String(b).split('.').map(Number); for (let i = 0; i < Math.max(x.length, y.length); i++) { const d = (x[i] || 0) - (y[i] || 0); if (d) return d > 0 ? 1 : -1; } return 0; };
  const hasUpdate = () => !!UPD.latest && verCmp(UPD.latest, VER) > 0;
  function getRemote(url) {
    const u = url + '?t=' + Date.now();
    return new Promise((res, rej) => {
      if (typeof GM_xmlhttpRequest === 'function') GM_xmlhttpRequest({ method: 'GET', url: u, timeout: 15000, onload: r => r.status === 200 ? res(r.responseText) : rej(new Error('GitHub respondió ' + r.status)), onerror: () => rej(new Error('sin conexión a GitHub')), ontimeout: () => rej(new Error('GitHub no respondió')) });
      else fetch(u, { cache: 'no-store' }).then(r => r.ok ? r.text() : Promise.reject(new Error('GitHub respondió ' + r.status))).then(res, rej);
    });
  }
  async function checkUpdate(manual) {
    if (UPD.busy) return; UPD.busy = true; updUpdBtn();
    try {
      const m = (await getRemote(UPD_URL)).match(/@version\s+([\d.]+)/);
      if (!m) throw new Error('no encontré @version en el archivo de GitHub');
      UPD.latest = m[1]; UPD.ts = Date.now(); GS.set('updLatest', UPD.latest); GS.set('updTs', UPD.ts);
      if (manual) toast(hasUpdate() ? `Hay una versión nueva: v${UPD.latest} (tienes v${VER}). Pulsa ⬆ Actualizar.` : `Ya tienes la última versión (v${VER}).`, 6000);
      else if (hasUpdate()) toast(`Nueva versión de FCLM Tendencias en GitHub: v${UPD.latest}. Pulsa ⬆ Actualizar en el encabezado.`, 9000);
    } catch (e) { if (manual) toast('No pude revisar GitHub: ' + e.message, 7000); }
    finally { UPD.busy = false; updUpdBtn(); }
  }
  function installUpdate() {
    // v3.10: Tampermonkey intercepta cualquier URL que termine en .user.js y abre su pantalla de instalación;
    //        la página intermedia de tampermonkey.net (script_installation.php) a veces no la toma y se queda en blanco
    window.open(UPD_URL + '?v=' + encodeURIComponent(UPD.latest || Date.now()), '_blank');
    toast('Se abrió la instalación de Tampermonkey: pulsa "Actualizar" (Update) y recarga FCLM. Tu histórico no se borra. Si solo ves texto, usa el icono de Tampermonkey → "Buscar actualizaciones de scripts".', 14000);
  }
  function updUpdBtn() {
    const nv = hasUpdate(), last = UPD.ts ? new Date(UPD.ts).toLocaleString('es-MX', { dateStyle: 'short', timeStyle: 'short', hourCycle: 'h23' }) : 'nunca';
    document.querySelectorAll('[data-t=upd]').forEach(b => {
      b.disabled = UPD.busy; b.classList.toggle('pri', nv); b.classList.toggle('pulse', nv);
      b.textContent = UPD.busy ? 'Revisando…' : nv ? `⬆ Actualizar a v${UPD.latest}` : `v${VER} ✓`;
      b.title = nv ? `Tienes v${VER}; en GitHub está v${UPD.latest}. Clic para instalarla.` : `Versión instalada v${VER}. Clic para buscar actualización en GitHub (última revisión: ${last}).`;
    });
    const f = document.getElementById('fct2-t'); if (f) f.classList.toggle('upd', nv);
  }

  /* cierre estimado del turno en curso */
  function liveClose(M, p) {
    const rem = Math.max(0, M.tot - M.el); if (rem < 0.25 || p.cur.pct == null || !p.cur.h || M.el <= 0) return null;
    const nowT = M.st.getTime() + M.el * 3600e3, pend = (M.brs || []).filter(b => b.b > nowT);
    const brkRem = Math.min(rem, sum(pend.map(b => (b.b - Math.max(b.a, nowT)) / 3600e3)));
    // horas pagadas por hora de reloj; en el break se pagan según lo detectado (si no se sabe, se asume que sí: proyección conservadora)
    const hph = p.cur.h / M.el, paid = p.paidBrk == null ? 1 : Math.min(1, p.paidBrk), work = Math.max(0, rem - brkRem);
    const hp = p.cur.pct / 100 * p.cur.h, remH = hph * (work + brkRem * paid), prodH = hph * work;
    const n = p.recent && p.recent.pct != null ? p.recent.n : 0, lastPct = n ? p.recent.pct : p.cur.pct;
    const pj = lp => (hp + prodH * lp / 100) / (p.cur.h + remH) * 100, proj = pj(lastPct);
    const need = prodH > 0 ? (p.cur.h + remH - hp) / prodH * 100 : (hp >= p.cur.h + remH ? 0 : 999);
    const rx = p.recentX && p.recentX.pct != null ? p.recentX : null;
    return { rem, remH, n, lastPct, proj, need: Math.min(need, 999), pend, projX: rx ? pj(rx.pct) : null, lastX: rx ? rx.pct : null };
  }


  /* =====================================================================
   *  📣 PLANEACIÓN: lo que no se arregla en piso, listo para escalar
   *   1) horas perdidas por densidad (mezcla) por proceso y turno, en HC, con la meta de rate de la carga real
   *   2) metas a revisar: procesos ≥ CFG.highPct sostenido (con horas de Support)
   *   3) horas perdidas por ritmo: esto sí es de piso
   * ===================================================================== */
  const PS = Object.assign({ node: 'AMB', wk: '' }, GS.get('plnUI', {}));
  const savePS = () => GS.set('plnUI', { node: PS.node, wk: PS.wk });
  const PLN_MINH = 20;   // horas mínimas en la semana para "metas a revisar"
  const PLN_MINHC = 0.5; // HC por turno mínimos para listar horas por densidad o por ritmo (menos que eso es ruido)
  const plnWeek = () => { const cur = iso(weekStart(today0())); if (!PS.wk || PS.wk > cur) PS.wk = iso(addDays(weekStart(today0()), -7)); return PS.wk; };
  const plnEnd = ws => iso(addDays(parseISO(ws), 6));
  const plnNodes = () => (PS.node === 'AMB' ? CFG.nodes : [PS.node]).filter(wh => NODES[wh]);
  const plnPrev = ws => [1, 2, 3, 4].map(i => iso(addDays(parseISO(ws), -7 * i)));
  const shN = sh => sh === 'D' ? '☀ Día' : '🌙 Noche';
  const wkLbl = ws => pLabel('W', ws, true) + ' (' + parseISO(ws).getDate() + '-' + MES[parseISO(ws).getMonth()] + ' → ' + parseISO(plnEnd(ws)).getDate() + '-' + MES[parseISO(plnEnd(ws)).getMonth()] + ')';
  const hcPer = (hrs, n, sh) => n ? hrs / n / shLen(sh) : null;
  // ⚖ un proceso con meta JPH, una semana y un turno: se suma turno por turno (solo turnos con Function Rollup)
  function plnMix(wh, k, ws, sh) {
    const f = frOf(wh, k); if (!f || f.kind !== 'JPH' || !f.plan) return null;
    const T = finSnaps(wh, 'T' + sh, ws, plnEnd(ws)).map(s => ({ s, r: rdx(aggSnaps([s], k), wh, k) })).filter(x => x.r);
    if (!T.length) return null;
    const A = aggSnaps(T.map(x => x.s), k), r = rdx(A, wh, k); if (!r) return null;
    const uj = A.fj ? A.v / A.fj : null, ujM = A.hp ? A.v / A.hp / f.plan : null;
    return { wh, k, sh, ws, n: T.length, A, r, f, pr: procOf(wh, k), mixH: sum(T.map(x => x.r.mixH)), paceH: sum(T.map(x => x.r.paceH)),
      nMix: T.filter(x => rdxIsMix(x.r)).length, nPace: T.filter(x => x.r.pace < 95).length, uj, ujM, densV: uj && ujM ? (uj / ujM - 1) * 100 : null,
      rateM: A.hp ? A.v / A.hp : null, rateEq: uj ? f.plan * uj : null,
      worst: T.slice().sort((a, b) => b.r.mixH - a.r.mixH).filter(x => x.r.mixH >= 1).slice(0, 2).map(x => `${dLbl(x.s.start, sh)} −${hh(x.r.mixH)} h`),
      worstP: T.slice().sort((a, b) => b.r.paceH - a.r.paceH).filter(x => x.r.paceH >= 1).slice(0, 2).map(x => `${dLbl(x.s.start, sh)} ${f1(x.r.pace)}%`) };
  }
  function plnData() {
    const ws = plnWeek(), we = plnEnd(ws), prevW = plnPrev(ws), S0 = allSnaps(), mix = [], pace = [], meta = [], minor = { mix: 0, pace: 0 };
    let nSh = 0;
    for (const wh of plnNodes()) {
      nSh = Math.max(nSh, finSnaps(wh, 'TD', ws, we).length + finSnaps(wh, 'TN', ws, we).length);
      for (const f of NODES[wh].fr) for (const sh of ['D', 'N']) {
        const m = plnMix(wh, f.k, ws, sh); if (!m) continue;
        m.prev = prevW.map(w => { const x = plnMix(wh, f.k, w, sh); return x ? { w, mixH: x.mixH, n: x.n } : null; }).filter(Boolean);
        const big = (hrs, n) => hcPer(hrs, n, sh) >= PLN_MINHC;
        let run = 0; for (const p of m.prev) { if (big(p.mixH, p.n)) run++; else break; }
        m.run = big(m.mixH, m.n) ? run + 1 : 0;
        if (big(m.mixH, m.n)) mix.push(m); else if (m.mixH >= 1) minor.mix++;
        if (big(m.paceH, m.n)) pace.push(m); else if (m.paceH >= 1) minor.pace++;
      }
      for (const pr of NODES[wh].procs) {
        if (pr.rc || INDK.has(pr.k)) continue;
        const SD = finSnaps(wh, 'TD', ws, we), SN = finSnaps(wh, 'TN', ws, we), A = aggSnaps(SD.concat(SN), pr.k);
        if (A.pct == null || A.hpH < PLN_MINH) continue;
        const PW = prevW.map(w => { const s = S0[skey(wh, 'W', w)]; const B = s && !s.empty ? aggSnaps([s], pr.k) : null; return B && B.pct != null ? { w, pct: B.pct, r: B.r } : null; }).filter(Boolean);
        const all = [A.pct].concat(PW.map(x => x.pct)), av = avg(all), hi = CFG.highPct || 120;
        if (A.pct < hi || all.length < 3 || av < hi) continue;
        const sm = SUPMAP[pr.k], sup = sm ? aggSnaps(SD.concat(SN), sm[0]) : null, supH = sup && sup.h ? sup.h : 0;
        const byS = [['D', SD], ['N', SN]].map(([sh, L]) => { const B = aggSnaps(L, pr.k); return B.pct != null ? { sh, n: L.length, pct: B.pct, dh: B.dh } : null; }).filter(Boolean);
        meta.push({ wh, k: pr.k, pr, A, PW, av, all, byS, r: rdx(A, wh, pr.k), supH, supIn: sm ? sm[1] : null, supN: sm ? (procOf(wh, sm[0]) || {}).n : null,
          pctSup: sm && !sm[1] && supH ? A.hp / (A.hpH + supH) * 100 : null, rateM: A.hp ? A.v / A.hp : null, rateAvg: avg([A.r].concat(PW.map(x => x.r))) });
      }
    }
    mix.sort((a, b) => b.mixH - a.mixH); pace.sort((a, b) => b.paceH - a.paceH); meta.sort((a, b) => (b.A.dh || 0) - (a.A.dh || 0));
    const cur = ws === iso(weekStart(today0()));
    return { ws, we, prevW, mix, pace, meta, nSh, cur, minor,
      tot: { mixH: sum(mix.map(m => m.mixH)), mixHC: sum(mix.map(m => hcPer(m.mixH, m.n, m.sh))), metaH: sum(meta.map(m => Math.max(0, m.A.dh || 0))), paceH: sum(pace.map(m => m.paceH)), paceHC: sum(pace.map(m => hcPer(m.paceH, m.n, m.sh))) } };
  }
  // textos (los mismos en pantalla y en Copiar)
  const plnMixTxt = m => {
    const hc = hcPer(m.mixH, m.n, m.sh), hist = m.prev.length ? ' Semanas anteriores: ' + m.prev.map(p => `${pLabel('W', p.w, true)} ${p.mixH >= 1 ? '−' + hh(p.mixH) : p.mixH <= -1 ? '+' + hh(-p.mixH) : '0'} h`).join(', ') + '.' : '';
    return `−${hh(m.mixH)} h por densidad en ${m.n} turnos (≈ ${f1(hc)} HC por turno de ${shLen(m.sh)} h). La carga trae ${f1(m.uj)} unidades por job contra ${f1(m.ujM)} que asume la meta (${sgp(m.densV)}); la gente va en ritmo ${f1(m.r.pace)}% (JPH ${f1(m.r.jph)} contra ${m.r.meta}). Mezcla en ${m.nMix} de ${m.n} turnos${m.worst.length ? ' (peores: ' + m.worst.join(', ') + ')' : ''}.${m.run >= 2 ? ` ${m.run}ª semana seguida.` : ''}${hist}`;
  };
  const plnMixAsk = m => `Pedir: que el plan de ${m.pr.n} ${shN(m.sh)} considere la densidad real (≈ ${f1(hcPer(m.mixH, m.n, m.sh))} HC más por turno) o revisar la meta: con esta carga el rate que corresponde es ~${fInt(m.rateEq)} u/h contra ${fInt(m.rateM)} de la meta actual.${m.r.pace < 95 ? ' Ojo: además va bajo en ritmo (ver "Lo que sí es de piso").' : ''}`;
  const plnMetaTxt = m => {
    const sh = m.byS.map(x => `${shN(x.sh)} ${f1(x.pct)}%`).join(' · '), dh = m.A.dh || 0, n = sum(m.byS.map(x => x.n)) || 1;
    const why = [];
    if (m.r && m.r.pace >= 115) why.push(`el ritmo va en ${f1(m.r.pace)}% de la meta JPH (la meta JPH parece baja)`);
    if (m.r && m.r.dens >= 115) why.push(`la carga trae más unidades por job de lo que asume la meta (+${f1(m.r.dens - 100)}%)`);
    if (m.supH && m.pctSup != null) why.push(`${m.supN || 'Support'} suma ${hh(m.supH)} h aparte; contándolas quedaría en ${f1(m.pctSup)}%`);
    else if (m.supH && m.supIn) why.push(`incluye ${hh(m.supH)} h de ${m.supN || 'Support'} (${f1(m.supH / m.A.h * 100)}% de sus horas)`);
    return `${f1(m.A.pct)}% en la semana (${sh}); ${f1(m.av)}% promedio en ${m.all.length} semanas. Rate real ~${fInt(m.A.r)} u/h contra meta ${fInt(m.rateM)} u/h${m.rateAvg ? ` (promedio real ${fInt(m.rateAvg)})` : ''}. Gana ${hh(Math.max(0, dh))} h en la semana: si la meta está baja, el plan asigna ≈ ${f1(Math.max(0, dh) / n / hcLen(''))} HC de más por turno.${why.length ? ' ' + why.join('; ') + '.' : ''}`;
  };
  const plnMetaAsk = m => `Pedir: revisar la meta de ${m.pr.n}${m.supH && m.pctSup != null && m.pctSup < (CFG.highPct || 120) ? ` y primero confirmar que las horas de ${m.supN || 'Support'} estén bien cargadas (con ellas ya no se ve tan arriba)` : ''}. Mientras tanto, esas horas se pueden prestar a un proceso corto de gente del mismo turno.`;
  const plnPaceTxt = m => `−${hh(m.paceH)} h por ritmo en ${m.n} turnos (≈ ${f1(hcPer(m.paceH, m.n, m.sh))} HC por turno): JPH ${f1(m.r.jph)} contra ${m.r.meta} (${f1(m.r.pace)}%). Ritmo bajo en ${m.nPace} de ${m.n} turnos${m.worstP.length ? ' (peores: ' + m.worstP.join(', ') + ')' : ''}. Esto sí es de piso: revisar Rate por AA y el Enfoque de esos turnos.`;
  const hNeg = v => v >= 0.5 ? '−' + hh(v) + ' h' : '0 h';
  const minorTxt = n => n ? ` (${n} proceso-turno más con menos de ${PLN_MINHC} HC por turno)` : '';
  const plnName = m => `${m.wh} · ${m.pr ? m.pr.n : m.k}${m.sh ? ' · ' + shN(m.sh) : ''}`;
  function plnJobs() {
    const ws = plnWeek(), nodes = plnNodes(), fk = [...new Set(nodes.flatMap(wh => NODES[wh].fr.map(f => f.k)))];
    const a = plnPrev(ws)[3];
    return rangeJobs(nodes, ['TD', 'TN'], a, plnEnd(ws), { frKeys: fk }).concat(rangeJobs(nodes, ['W'], a, plnPrev(ws)[0]));
  }
  function plnHtml(D) {
    const kp = (n, v, sub, c) => `<div class="fct-kpi" style="border-left-color:${c}"><div class="fct-kn">${n}</div><div class="fct-kv" style="color:${c}">${v}</div><div class="fct-ks">${sub}</div></div>`;
    const row = (m, t, ask, c) => `<div class="fct-s3r" style="grid-template-columns:200px 1fr"><b>${esc(plnName(m))}</b><span><i style="background:${c}"></i>${esc(t)}${ask ? `<br><span style="color:#f5f5f7">➜ ${esc(ask)}</span>` : ''}</span></div>`;
    const card = (t, c, inner, empty) => `<div class="fct-s3" style="border-left-color:${c};margin-top:10px"><div class="fct-insh" style="color:${c}">${t}</div>${inner || `<div class="fct-s3r" style="grid-template-columns:1fr"><span><i style="background:${LV.good}"></i>${esc(empty)}</span></div>`}</div>`;
    return `<div class="fct-kpis" style="margin-top:8px">
        ${kp('⚖ Por densidad (mezcla)', hNeg(D.tot.mixH), D.mix.length ? `≈ ${f1(D.tot.mixHC)} HC por turno · ${D.mix.length} proceso-turno` : 'sin horas perdidas por mezcla', D.mix.length ? LV.bad : LV.good)}
        ${kp('🎯 Metas a revisar', String(D.meta.length), D.meta.length ? `+${hh(D.tot.metaH)} h ganadas (≥ ${CFG.highPct || 120}% sostenido)` : 'ninguna meta parece baja', D.meta.length ? LV.warn : LV.good)}
        ${kp('🏃 Por ritmo (piso)', hNeg(D.tot.paceH), D.pace.length ? `≈ ${f1(D.tot.paceHC)} HC por turno · no es de planeación` : 'la gente va en ritmo', D.pace.length ? LV.warn : LV.good)}
      </div>
      ${card('⚖ 1. Horas perdidas por densidad: la carga, no la gente (para planeación)', LV.bad, D.mix.map(m => row(m, plnMixTxt(m), plnMixAsk(m), LV.bad)).join(''), 'Ningún proceso con meta JPH perdió horas por mezcla esta semana' + minorTxt(D.minor.mix) + '.')}${D.mix.length && D.minor.mix ? `<div class="fct-note">Además${minorTxt(D.minor.mix).replace(/[()]/g, '')}.</div>` : ''}
      ${card('🎯 2. Metas a revisar (sostenido ≥ ' + (CFG.highPct || 120) + '%)', LV.warn, D.meta.map(m => row(m, plnMetaTxt(m), plnMetaAsk(m), LV.warn)).join(''), 'Ningún proceso va arriba de ' + (CFG.highPct || 120) + '% de forma sostenida.')}
      ${card('🏃 3. Lo que sí es de piso: horas perdidas por ritmo', '#64d2ff', D.pace.map(m => row(m, plnPaceTxt(m), '', '#64d2ff')).join(''), 'Ningún proceso con meta JPH perdió horas por ritmo' + minorTxt(D.minor.pace) + '.')}
      <div class="fct-note" style="margin-top:8px">Solo turnos cerrados de la semana (sin fuera de turno). Densidad y ritmo solo en procesos con meta JPH del Function Rollup (${esc(plnNodes().map(wh => wh + ': ' + NODES[wh].fr.filter(f => f.kind === 'JPH').map(f => (procOf(wh, f.k) || {}).n + ' ' + frOf(wh, f.k).plan).join(', ')).join(' · '))}). HC por turno = horas ÷ turnos ÷ duración del turno (Day ${shLen('D')} h, Night ${shLen('N')} h). La "meta de rate con la carga real" es una referencia para la discusión, no una meta oficial.</div>`;
  }
  function openPln() {
    const { fresh } = modal('fct-pln', '');
    if (fresh) onSync(end => { const m = document.getElementById('fct-pln'); if (!m || m.style.display === 'none') return; if (end || SYNC.done % 10 === 0) renderPln(); });
    renderPln();
  }
  function renderPln() {
    const mo = document.getElementById('fct-pln'); if (!mo || mo.style.display === 'none') return;
    const body = mo.querySelector('.fct-body'), keep = body.scrollTop, D = plnData(), jobs = SYNC.running ? [] : plnJobs();
    const acts = mo.querySelector('.fct-acts');
    acts.innerHTML = `<span class="fct-sync">${esc(syncStatus())}</span><button class="fct-btn pri${jobs.length ? ' pulse' : ''}" data-a="ref" title="Descarga los turnos (y semanas) que falten de la semana elegida y las 4 anteriores">${SYNC.running ? '⏹ Detener' : '⟳ Actualizar datos'}${jobs.length ? ` (${jobs.length} por bajar)` : ''}</button>`;
    acts.querySelector('[data-a=ref]').onclick = () => {
      if (SYNC.running) { SYNC.cancel = true; toast('Deteniendo después de las consultas en curso…'); return; }
      const j = plnJobs(); if (!j.length) return toast('Ya están todos los turnos de esas semanas.');
      sync({ jobs: j });
    };
    const wks = Array.from({ length: 5 }, (_, i) => iso(addDays(weekStart(today0()), -7 * i)));
    const seg = (g, opts, cur) => `<div class="fct-seg" data-g="${g}">${opts.map(o => `<button data-v="${o[0]}" class="${o[0] === cur ? 'on' : ''}">${o[1]}</button>`).join('')}</div>`;
    body.innerHTML = `<div class="fct-bar"><span class="fct-lb">Nodo</span>${seg('node', [['AMB', 'Ambos']].concat(CFG.nodes.map(n => [n, n])), PS.node)}
        <span class="fct-lb">Semana</span>${seg('wk', wks.map((w, i) => [w, pLabel('W', w, true) + (i === 0 ? ' (en curso)' : '')]), D.ws)}</div>
      <div class="fct-note">📣 <b>${esc(wkLbl(D.ws))}</b> · ${D.nSh} turnos cerrados${D.cur ? ' (semana en curso: los números todavía cambian)' : ''}. Aquí va lo que no se arregla moviendo gente, con su número en horas y HC para escalarlo.${jobs.length ? ` <b style="color:${LV.warn}">Faltan ${jobs.length} reportes: pulsa ⟳ Actualizar datos.</b>` : ''}</div>
      ${D.nSh ? plnHtml(D) : `<div class="fct-ins" style="margin-top:10px">No hay turnos cerrados de esa semana. Pulsa ⟳ Actualizar datos.</div>`}`;
    body.querySelectorAll('.fct-seg').forEach(g => g.querySelectorAll('button').forEach(b => b.onclick = () => { PS[g.dataset.g] = b.dataset.v; savePS(); renderPln(); }));
    body.scrollTop = keep;
  }
  function briefPln() {
    const D = plnData(); if (!D.nSh) return null;
    const L = [`# FCLM · Para planeación · ${wkLbl(D.ws)} · ${plnNodes().join(' + ')}`,
      `${D.nSh} turnos cerrados${D.cur ? ' (semana en curso)' : ''}. Densidad ${hNeg(D.tot.mixH)}${D.mix.length ? ` (≈ ${f1(D.tot.mixHC)} HC por turno)` : ''} · metas a revisar: ${D.meta.length} · ritmo (piso) ${hNeg(D.tot.paceH)}.`, '',
      '## 1. Horas perdidas por densidad (la carga, no la gente)'];
    if (D.mix.length) D.mix.forEach(m => L.push(`- ${plnName(m)}: ${plnMixTxt(m)}`, `  ${plnMixAsk(m)}`)); else L.push('- Ninguna.');
    if (D.minor.mix) L.push(`- Además${minorTxt(D.minor.mix).replace(/[()]/g, '')}.`);
    L.push('', `## 2. Metas a revisar (≥ ${CFG.highPct || 120}% sostenido)`);
    if (D.meta.length) D.meta.forEach(m => L.push(`- ${plnName(m)}: ${plnMetaTxt(m)}`, `  ${plnMetaAsk(m)}`)); else L.push('- Ninguna.');
    L.push('', '## 3. Lo que sí es de piso (horas perdidas por ritmo)');
    if (D.pace.length) D.pace.forEach(m => L.push(`- ${plnName(m)}: ${plnPaceTxt(m)}`)); else L.push('- Ninguna.');
    L.push('', `Cómo se calcula: horas por densidad = jobs ÷ meta JPH − Hrs @ Plan; por ritmo = horas − jobs ÷ meta JPH (turno por turno). HC por turno = horas ÷ turnos ÷ duración (Day ${shLen('D')} h, Night ${shLen('N')} h). Meta de rate con la carga real = meta JPH × unidades por job reales (referencia, no meta oficial).`);
    return L;
  }

  /* =====================================================================
   *  COPIAR RESUMEN PARA QUICK (texto para pegar en Quick, Slack o correo)
   * ===================================================================== */
  function briefTrends() {
    const sel = selList(), mode = shiftMode(), nodes = ST.node === 'AMB' ? CFG.nodes : [ST.node];
    if (!ST.from || !ST.to) [ST.from, ST.to] = defRange(ST.span);
    const SER = buildSER(sel).slice(0, 8), M = METRICS[ST.metric], sfx = M.u === '%' ? '%' : M.u === 'h' ? ' h' : '';
    if (!SER.length) return null;
    const L = [`# FCLM Tendencias · ${nodes.join(' + ')} · vista ${{ M: 'mensual', W: 'semanal', D: 'diaria' }[ST.span]}${mode !== 'ALL' ? ' · ' + (SHIFT_OPTS.find(o => o[0] === mode) || [0, mode])[1] : ''}`, `Rango: ${ST.from} → ${ST.to} · Métrica: ${M.n} (${M.d})`, ''];
    const prSp = mode === 'DN' ? ['TD', 'TN'] : mode === 'ALL' ? [ST.span] : ['T' + mode], PRB = priorities(nodes, prSp, ST.from, ST.to);
    L.push('## 🎯 Prioridades', ...(PRB.loss.length ? PRB.loss.map((d, i) => `${i + 1}. ${prioName(d)}: ${prioTxt(d)}`) : ['Ningún proceso con pérdida real y sostenida en el rango.']));
    if (PRB.gain.length) L.push('', '## 💪 Dónde sobran horas', ...PRB.gain.map(d => `- ${prioName(d)}: ${gainTxt(d)}`));
    L.push('');
    for (const x of SER) {
      const pts = x.d.filter(p => p.val != null).slice(-8);
      L.push(`## ${nm(x)}`, `Últimos periodos: ${pts.map(p => pLabel(ST.span, p.start, true) + (p.final ? '' : '*' + cutTxt(p)) + ' ' + M.f(p.val) + sfx).join(' · ') || 'sin datos'}`);
      const s3 = summary3Series(x.s.wh, x.span, x.s.k, ST.from, ST.to); if (s3) s3.forEach(r => L.push(`- ${r.k}: ${r.t}`));
      const RX = rdxRows(x); if (RX) L.push(`- Ritmo vs densidad (${rdxHead(RX)}): ${RX.rows.slice(-8).map(z => pLabel(x.span, z.st, true) + (z.fin ? '' : '*') + ' ritmo ' + f1(z.r.pace) + '% / dens ' + fSign(z.r.densPts) + ' pts').join(' · ')}`);
      L.push('');
    }
    if (nodes.length > 1 && mode !== 'DN') ST.sel.forEach(k => { const x = SER.find(z => z.s.k === k); const it = x && insightsNodes(k, x.span, ST.metric, ST.from, ST.to); if (it && it[0]) L.push(`${nodes.join(' vs ')} · ${it[0].t}`); });
    return L;
  }
  function briefFocus() {
    fixFS(); const { wh, k, m } = FS, M = METRICS[m], pr = procOf(wh, k), sfx = M.u === '%' ? '%' : M.u === 'h' ? ' h' : '';
    const PA = focusPeriod(FS.A), FB = focusB(), PB = FB.PB, bl = bLbl(PB), v = P => aggVal(P.agg, m, wh, k), fv = x => x == null ? '—' : M.f(x) + sfx;
    const pt = P => M.sum && P.agg.n && v(P) != null ? ` · ${fv(perTurn(P, m, wh, k))} por turno` : '', lv = P => P.live.length ? ` · ${P.live.map(x => dLbl(x.date, x.sh)).join(', ')} en curso, no cuenta` : '';
    const L = [`# FCLM Enfoque · ${wh} · ${pr.n}${FS.q !== 'ALL' ? ' · ' + FS.q : ''}`, `Métrica: ${M.n} · días en que inicia el turno: ${FS.days.map(d => DAYN[d]).join(', ')}`,
      `Periodo A ${FS.A.from} → ${FS.A.to}: ${fv(v(PA))} (${PA.agg.n} turnos${pt(PA)}${PA.miss ? `, ${PA.miss} sin descargar` : ''}${lv(PA)})`];
    if (PB) L.push(`Periodo ${bl} ${FS.B.from} → ${FS.B.to}: ${fv(v(PB))} (${PB.agg.n} turnos${pt(PB)}${PB.miss ? `, ${PB.miss} sin descargar` : ''}${lv(PB)})`);
    if (FB.over) L.push(FB.same ? '⚠ A y B se enciman y B no tiene turnos fuera de A.' : `⚠ A y B se enciman: B se compara sin los días de A. B completo: ${fv(v(FB.full))} en ${FB.full.agg.n} turnos.`);
    if (PB && M.sum && PB.agg.n && PA.agg.n !== PB.agg.n && v(PA) != null && v(PB) != null) L.push(`Cambio por turno (A − ${bl}): ${fSign(perTurn(PA, m, wh, k) - perTurn(PB, m, wh, k), M.f)}${sfx}`);
    if (FS.q === 'ALL') L.push('', 'Por cuadrante' + (M.sum ? ' (por turno):' : ':'));
    const qv = z => z.agg.n && z.val != null ? (M.sum ? z.val / z.agg.n : z.val) : null;
    if (FS.q === 'ALL') PA.quads.forEach(z => { const zb = PB && PB.quads.find(y => y.q === z.q); L.push(`- ${z.q}: A ${fv(qv(z))} (${z.agg.n})${PB ? ` · ${bl} ${fv(zb ? qv(zb) : null)} (${zb ? zb.agg.n : 0})` : ''}${z.rx && z.agg.n ? ` · ⚖ A ritmo ${f1(z.rx.pace)}% / dens ${fSign(z.rx.densPts)} pts` : ''}${zb && zb.rx && zb.agg.n ? ` · ${bl} ritmo ${f1(zb.rx.pace)}% / dens ${fSign(zb.rx.densPts)} pts` : ''}`); });
    const rxs = PA.rows.concat(PB ? PB.rows : []).filter(x => x.rx);
    if (rxs.length) { L.push('', 'Ritmo vs densidad por turno:'); [['A', PA], [bl, PB]].forEach(([n, P]) => { if (P && P.rows.some(x => x.rx)) L.push(`- ${n}: ${P.rows.filter(x => x.rx).map(x => `${dLbl(x.date, x.sh)} ${x.a.dhv != null ? fSign(x.a.dhv) + ' h, ' : ''}ritmo ${f1(x.rx.pace)}% / dens ${fSign(x.rx.densPts)}`).join(' · ')}`); }); }
    const L3 = focus3(PA, PB); if (L3) { L.push('', 'En corto:'); L3.forEach(r => L.push(`- ${r.k}: ${r.t}`)); }
    return L;
  }
  function briefPlan() {
    if (WPS.tab === 'hist') {
      const H = planHistCalc(); if (!H.length) return null;
      return [`# Plan semanal · histórico (${H.map(w => 'WK' + w.wk).join(', ')})`, ''].concat(planHistInsights(H).map(t => '- ' + t.t.trim()));
    }
    const key = GS.get('wpCur', null) || planList()[0], plan = key && GS.get(key); if (!plan) return null;
    const calc = planCalc(plan), L = [`# Plan semanal WK${plan.wk} vs real (${plan.dates[0]} → ${plan.dates[plan.dates.length - 1]})`, ''];
    calc.filter(r => r.found).forEach(r => L.push(`- ${r.f.n}: ${r.accPct == null ? 'sin real aún' : f1(r.accPct) + '% del plan a la fecha'} · real ${fInt(r.withV.length ? r.accV : null)} / plan ${fInt(r.withV.length ? sum(r.withV.map(x => x.pExp)) : null)} ${r.f.u} · plan de la semana ${fInt(r.weekP)}`));
    const s3 = planSummary3(plan, calc); if (s3) { L.push('', 'En corto:'); s3.forEach(r => L.push(`- ${r.k}: ${r.t}`)); }
    return L;
  }
  function briefLive(s0) {
    const s = s0 || liveShifts()[LS.pick] || curShift(), nodes = LS.node === 'AMB' ? CFG.nodes : [LS.node], LP = livePlan(s);
    const MS = nodes.map(wh => liveModel(s, wh)), M0 = MS[0];
    if (!MS.some(M => M.procs.length)) return null;
    const L = [`# FCLM Turno en vivo · ${dLbl(s.date, s.sh)} (${s.sh === 'D' ? 'Day 07:00–19:00' : 'Night 19:00–05:30'}) · ${M0.qs.join(' + ')}`,
      `Avance: ${f1(Math.min(M0.el, M0.tot))} h de ${f1(M0.tot)} h${LS.ts ? ` · datos de las ${pad(new Date(LS.ts).getHours())}:${pad(new Date(LS.ts).getMinutes())}` : ''} · "normal" = promedio de los turnos del mismo cuadrante`,
      `Cómo leerlo: el % del turno (acumulado) es el dato principal. Una hora entra en "últimas horas" y en el cierre estimado solo ${CFG.liveSettle || 20} min después de cerrar, con ${CFG.liveMinH || 0.5} h pagadas o más y sin valor atípico; el cierre usa el promedio ponderado por horas de las últimas 3 horas confiables. Los breaks (☕) son paros justificados: en esas horas solo cuenta la parte sin break, y el cierre ya descuenta los breaks que faltan. Un paro de ${CFG.stopMin || 30} min o más fuera de break se marca ⚠. Ritmo = JPH contra la meta JPH; densidad = puntos que la mezcla quita o suma. "No realista" = necesita más de 10 pts arriba de su normal (si la gente va en ritmo, en su lugar dice qué densidad necesita: depende de la carga). ⚡ = hora más de 50 pts arriba de su normal.`, ''];
    for (const M of MS) {
      if (!M.procs.length) continue;
      L.push(`## ${M.wh}`);
      const js = [...new Map(M.procs.flatMap(p => p.stops.filter(z => z.just)).map(z => [z.t, z])).values()];
      L.push(`Breaks programados: ${M.brs.map(b => b.lbl).join(', ') || 'ninguno'}${js.length ? ' · producción parada en break: ' + js.map(z => z.lbl + ' (' + z.min + ' min)').join(', ') : ''}`);
      M.procs.forEach(p => L.push(`- ${p.pr.n}: ${p.cur.pct != null ? f1(p.cur.pct) + '% de la meta' : 'rate ' + f1(p.cur.r) + '/h'} · ${fInt(p.cur.v)} u en ${f1(p.cur.h)} h${p.base.pct != null ? ` · normal ${f1(p.base.pct)}%` : ''}${p.recent && p.recent.pct != null ? ` · últimas ${p.recent.n} h cerradas (${p.recent.lbl}) ${f1(p.recent.pct)}%` : ''}${p.wait.length ? ` · ${p.wait.map(x => x.w.lbl).join(', ')} aún cargando en FCLM` : ''}${p.odd.length ? ` · hora atípica sin usar: ${p.odd.map(x => x.w.lbl).join(', ')}` : ''}${p.paro.length ? ` · ⚠ paro sin break ${p.paro.map(z => z.lbl + ' (' + z.min + ' min)').join(', ')}` : ''}${(t => t ? ' · ☕ sin break: ' + t : '')(p.hrs.filter(x => x.brk && x.prod && x.ePct != null && p.cur.pct != null).map(x => x.w.lbl.split('–')[0] + ' ' + f1(x.ePct) + '%').join(', '))}${liveBriefX(M, p)}`));
      L.push('');
    }
    const LR = LP ? LP.rows.filter(r => nodes.includes(r.f.wh)) : [];
    if (LR.length) { L.push('Plan semanal (esperado a esta hora):'); LR.forEach(r => L.push(`- ${r.f.n}: real ${fInt(r.x.v)} / esperado ${fInt(r.x.pExp)} ${r.f.u} (${r.x.pct == null ? '—' : f1(r.x.pct) + '%'}) · plan del turno ${fInt(r.x.p)}`)); L.push(''); }
    if (LS.pick === 0 && LS.alerts.length) { L.push('Alertas:'); LS.alerts.forEach(a => L.push('- ' + a.t)); L.push(''); }
    const sel = liveSel(MS); if (sel) { L.push(`En corto (${sel.M.wh} · ${sel.p.pr.n}):`); live3(sel.M, sel.p, LP).forEach(r => L.push(`- ${r.k}: ${r.t}`)); }
    return L;
  }
  const BRIEF_Q = { 'fct-trends': '¿Qué procesos y turnos debo priorizar y qué acciones concretas recomiendas?', 'fct-focus': '¿Qué explica la diferencia entre periodos y cuadrantes, y qué haría para corregirla?',
    'fct-plan': '¿Qué flujos ponen en riesgo el plan de la semana y cómo los recupero?', 'fct-live': '¿Qué debo hacer en lo que queda del turno para cerrar en meta?',
    'fct-pln': '¿Cómo presento esto a planeación y qué ajuste de plan o de meta propongo para cada proceso?' };
  function briefText(id) {
    let L = null;
    try { L = id === 'fct-trends' ? briefTrends() : id === 'fct-focus' ? briefFocus() : id === 'fct-plan' ? briefPlan() : id === 'fct-live' ? briefLive() : id === 'fct-pln' ? briefPln() : null; } catch (e) { console.error('[FCT] resumen', e); }
    if (!L || !L.length) return null;
    return L.concat(['', 'Reglas: Day 07:00–19:00 · Night 19:00–05:30 (cuenta en el día en que inicia) · Front = inicia dom–mié · Back = mié–sáb (el miércoles cuenta en ambos). % to Plan = rate real ÷ meta.',
      `Pregunta para Quick: ${BRIEF_Q[id]}`, `(FCLM Tendencias v${VER} · ${new Date().toLocaleString('es-MX', { dateStyle: 'short', timeStyle: 'short', hourCycle: 'h23' })})`]).join('\n');
  }
  function copyText(t) {
    try { if (typeof GM_setClipboard === 'function') { GM_setClipboard(t, 'text'); return Promise.resolve(); } } catch (e) { /* */ }
    if (navigator.clipboard && navigator.clipboard.writeText) return navigator.clipboard.writeText(t);
    return new Promise((res, rej) => { const ta = document.createElement('textarea'); ta.value = t; ta.style.cssText = 'position:fixed;left:-9999px'; document.body.appendChild(ta); ta.select(); const ok = document.execCommand('copy'); ta.remove(); if (ok) res(); else rej(new Error('copy')); });
  }
  async function copyBrief(id) {
    const txt = briefText(id);
    if (!txt) return toast('No hay datos que resumir en esta vista.');
    try { await copyText(txt); toast(`Resumen copiado (${txt.split('\n').length} líneas). Pégalo en Quick, Slack o un correo.`, 6000); }
    catch (e) {
      const { body } = modal('fct-copy', '💬 Resumen para Quick');
      body.innerHTML = `<div class="fct-help">No se pudo copiar solo: selecciónalo y cópialo con Ctrl+C.</div><textarea class="fct-ta">${esc(txt)}</textarea>`;
      body.querySelector('textarea').select();
    }
  }

  /* =====================================================================
   *  MODO PRESENTACIÓN: pantalla completa, una gráfica por pantalla
   * ===================================================================== */
  let PRES = null;
  function secText(el) {
    if (!el) return '';
    const c = el.cloneNode(true);
    c.querySelectorAll('select').forEach(sx => { const src = el.querySelector('select'); const o = src && src.options[src.selectedIndex]; sx.replaceWith(document.createTextNode(o ? o.text : '')); });
    return c.textContent.replace(/\s+/g, ' ').trim();
  }
  function openPresent(id) {
    const mo = document.getElementById(id); if (!mo) return;
    const all = [].concat(CH, FCH, PCH, LCH).filter(c => c && c.canvas && c.__cfg && mo.contains(c.canvas) && c.canvas.offsetParent);
    const s3 = [...mo.querySelectorAll('.fct-s3')].filter(e => e.offsetParent).map(e => e.outerHTML);
    const kp = mo.querySelector('.fct-kpis'), view = (VIEWS.find(v => v[0] === id) || [0, 'FCLM'])[1];
    const slides = [];
    if ((kp && kp.children.length) || s3.length) slides.push({ t: 'Resumen', html: (kp ? kp.outerHTML : '') + (s3.length ? `<div class="fct-s3g">${s3.join('')}</div>` : '') });
    all.forEach(c => { const card = c.canvas.closest('.fct-card'); slides.push({ t: secText(card && card.querySelector('.fct-sec')) || 'Gráfica', chart: c }); });
    if (!slides.length) return toast('No hay gráficas para presentar en esta vista.');
    closePresent();
    const el = h('div', { class: 'fct-pres', id: 'fct-pres' });
    el.innerHTML = `<div class="fct-pres-hd"><b id="pr-t"></b><span class="fct-sp"></span><span class="fct-mut">${esc(view)} · <span id="pr-n"></span></span></div>
      <div class="fct-pres-bd" id="pr-b"></div>
      <div class="fct-pres-ft"><button class="fct-btn" id="pr-prev">◀ Anterior</button><button class="fct-btn" id="pr-cp" title="Copia la gráfica como imagen (para Slack, correo o PowerPoint)">📷 Copiar imagen</button><button class="fct-btn" id="pr-dl">⬇ PNG</button><button class="fct-btn pri" id="pr-next">Siguiente ▶</button><button class="fct-btn danger" id="pr-x">✕ Salir (Esc)</button></div>`;
    document.body.appendChild(el);
    PRES = { el, slides, i: 0, chart: null, key: null, s3 };
    PRES.key = e => {
      if (!PRES) return;
      const k = e.key, go = d => { e.preventDefault(); e.stopPropagation(); showSlide(PRES.i + d); };
      if (k === 'Escape') { e.preventDefault(); e.stopPropagation(); closePresent(); }
      else if (k === 'ArrowRight' || k === 'PageDown' || k === ' ') go(1);
      else if (k === 'ArrowLeft' || k === 'PageUp') go(-1);
    };
    document.addEventListener('keydown', PRES.key, true);
    el.querySelector('#pr-prev').onclick = () => showSlide(PRES.i - 1);
    el.querySelector('#pr-next').onclick = () => showSlide(PRES.i + 1);
    el.querySelector('#pr-x').onclick = closePresent;
    el.querySelector('#pr-cp').onclick = () => presImage(true);
    el.querySelector('#pr-dl').onclick = () => presImage(false);
    try { if (el.requestFullscreen) el.requestFullscreen().catch(() => { /* */ }); } catch (e) { /* */ }
    showSlide(0);
  }
  function showSlide(i) {
    const P = PRES; if (!P) return;
    P.i = Math.max(0, Math.min(P.slides.length - 1, i));
    if (P.chart) { try { P.chart.destroy(); } catch (e) { /* */ } P.chart = null; }
    const sl = P.slides[P.i], b = P.el.querySelector('#pr-b');
    P.el.querySelector('#pr-t').textContent = sl.t;
    P.el.querySelector('#pr-n').textContent = (P.i + 1) + ' / ' + P.slides.length;
    P.el.querySelector('#pr-cp').disabled = !sl.chart; P.el.querySelector('#pr-dl').disabled = !sl.chart;
    if (!sl.chart) { b.innerHTML = sl.html; return; }
    b.innerHTML = `<div class="fct-pres-cv"><canvas></canvas></div>${P.s3.length ? `<div class="fct-s3g">${P.s3.slice(0, 2).join('')}</div>` : ''}`;
    const C = getChart(), cfg = sl.chart.__cfg, o = cfg.options || {}, pl = o.plugins || {}, lg = pl.legend || {};
    const opts = Object.assign({}, o, { responsive: true, maintainAspectRatio: false, animation: false,
      plugins: Object.assign({}, pl, { legend: Object.assign({}, lg, { labels: Object.assign({}, lg.labels || {}, { boxWidth: 14, font: { size: 14 } }) }) }) });
    P.chart = new C(b.querySelector('canvas'), { type: cfg.type, data: JSON.parse(JSON.stringify(cfg.data)), options: opts });
  }
  function presImage(copy) {
    const P = PRES; if (!P || !P.chart) return;
    const src = P.chart.canvas, dpr = window.devicePixelRatio || 1, top = Math.round(48 * dpr);
    const c = document.createElement('canvas'); c.width = src.width; c.height = src.height + top;
    const g = c.getContext('2d'); g.fillStyle = '#111114'; g.fillRect(0, 0, c.width, c.height);
    g.fillStyle = '#f5f5f7'; g.font = `600 ${Math.round(18 * dpr)}px -apple-system,Segoe UI,sans-serif`; g.fillText(P.slides[P.i].t, Math.round(16 * dpr), Math.round(30 * dpr));
    g.drawImage(src, 0, top);
    const name = 'FCLM_' + P.slides[P.i].t.replace(/[^\wáéíóúñ]+/gi, '_').slice(0, 50) + '_' + iso(new Date()) + '.png';
    c.toBlob(async bl => {
      if (!bl) return toast('No se pudo generar la imagen.');
      if (copy) { try { await navigator.clipboard.write([new ClipboardItem({ 'image/png': bl })]); return toast('Imagen copiada: pégala en Slack, correo o PowerPoint.'); } catch (e) { toast('No se pudo copiar; se descargó el PNG.'); } }
      download(bl, name);
    }, 'image/png');
  }
  function closePresent() {
    if (!PRES) return;
    if (PRES.chart) { try { PRES.chart.destroy(); } catch (e) { /* */ } }
    document.removeEventListener('keydown', PRES.key, true);
    try { if (document.fullscreenElement) document.exitFullscreen(); } catch (e) { /* */ }
    PRES.el.remove(); PRES = null;
  }

  const CSS = `
  .fct-fab{position:fixed;left:18px;z-index:2147483000;width:46px;height:46px;border-radius:50%;background:rgba(0,0,0,.9);color:#fff;display:flex;align-items:center;justify-content:center;font-size:20px;cursor:pointer;box-shadow:0 6px 20px rgba(0,0,0,.4);border:1px solid rgba(255,255,255,.15);transition:transform .15s ease;user-select:none;padding:0}
  .fct-fab:hover{transform:scale(1.1)}
  .fct-fab .dot{position:absolute;top:-2px;right:-2px;width:10px;height:10px;border-radius:50%;background:#0a84ff;display:none}.fct-fab.busy .dot{display:block;animation:fctp 1s infinite}
  @keyframes fctp{50%{opacity:.25}}
  .fct-ov{position:fixed;inset:0;z-index:2147483001;background:rgba(0,0,0,.6);display:flex;font:12px/1.4 -apple-system,BlinkMacSystemFont,'Segoe UI',Roboto,sans-serif;color:#f5f5f7}
  .fct-ov *{box-sizing:border-box}
  .fct-win{margin:2vh auto;width:min(1500px,97vw);height:96vh;background:#111114;border-radius:16px;border:1px solid rgba(255,255,255,.1);display:flex;flex-direction:column;overflow:hidden;position:relative}
  #fct-glo .fct-win,#fct-set .fct-win,#fct-aa .fct-win{width:min(760px,94vw);height:auto;max-height:90vh;margin:5vh auto auto}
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
  .fct-nav{display:inline-flex;gap:2px;background:rgba(255,255,255,.06);border-radius:980px;padding:2px;flex-wrap:wrap}
  .fct-nav button{background:transparent;border:none;color:#d1d1d6;padding:5px 10px;border-radius:980px;font:600 11px -apple-system,'Segoe UI',sans-serif;cursor:pointer;white-space:nowrap}
  .fct-nav button.on{background:#0a84ff;color:#fff}.fct-nav button:hover:not(.on){background:rgba(255,255,255,.1)}
  .fct-tools{display:flex;gap:6px}.fct-hd{flex-wrap:wrap}
  .fct-fab.upd{box-shadow:0 0 0 3px #30d158}.fct-fab.alert{background:#ff453a;animation:fctal 1.2s infinite}@keyframes fctal{50%{box-shadow:0 0 0 7px rgba(255,69,58,.35)}}
  .fct-fabb{position:absolute;top:-6px;right:-6px;background:#fff;color:#ff453a;border-radius:980px;font:700 10px/1.5 -apple-system,'Segoe UI',sans-serif;padding:0 5px}
  #fct-copy .fct-win{width:min(900px,94vw);height:auto;max-height:90vh;margin:5vh auto auto}
  .fct-ta{width:100%;height:60vh;background:#1c1c1f;color:#f5f5f7;border:1px solid rgba(255,255,255,.15);border-radius:8px;padding:8px;font:12px Consolas,monospace}
  .fct-pres{position:fixed;inset:0;z-index:2147483005;background:#0b0b0d;color:#f5f5f7;display:flex;flex-direction:column;font:14px/1.45 -apple-system,'Segoe UI',Roboto,sans-serif}
  .fct-pres *{box-sizing:border-box}
  .fct-pres-hd{display:flex;align-items:center;gap:12px;padding:14px 24px;border-bottom:1px solid rgba(255,255,255,.08)}.fct-pres-hd b{font-size:20px}
  .fct-pres-bd{flex:1;padding:18px 28px;overflow:auto;display:flex;flex-direction:column;gap:14px}
  .fct-pres-cv{position:relative;flex:1;min-height:55vh}
  .fct-pres-ft{display:flex;gap:10px;align-items:center;justify-content:center;padding:12px;border-top:1px solid rgba(255,255,255,.08)}
  .fct-pres .fct-kv{font-size:30px}.fct-pres .fct-kn{font-size:13px}.fct-pres .fct-ks{font-size:12px}.fct-pres .fct-s3r{font-size:15px}.fct-pres .fct-s3r b{font-size:12px}
  .fct-pres .fct-kpis{grid-template-columns:repeat(auto-fill,minmax(240px,1fr))}.fct-pres .fct-btn{font-size:13px;padding:8px 16px}
  .fct-s3g{display:grid;grid-template-columns:repeat(auto-fill,minmax(440px,1fr));gap:8px}
  .fct-s3{background:rgba(255,255,255,.04);border:1px solid rgba(255,255,255,.08);border-left:3px solid #0a84ff;border-radius:12px;padding:8px 12px}
  .fct-s3r{display:grid;grid-template-columns:86px 1fr;gap:8px;padding:3px 0;color:#d1d1d6}.fct-s3r b{color:#8e8e93;font-size:10px;text-transform:uppercase;letter-spacing:.4px;padding-top:2px}
  .fct-s3r i{display:inline-block;width:8px;height:8px;border-radius:50%;margin-right:6px}
  .fct-btn.pulse{animation:fctpl 1.4s infinite}@keyframes fctpl{50%{box-shadow:0 0 0 4px rgba(10,132,255,.35)}}
  #fct-focus .fct-bar input[type=date]{width:128px}
  .fct-note{color:#8e8e93;font-size:10.5px}.fct-help{color:#aeaeb2;font-size:11px}
  .fct-hlp details{background:rgba(255,255,255,.03);border:1px solid rgba(255,255,255,.08);border-radius:12px;padding:8px 12px;margin:0 0 8px}.fct-hlp summary{cursor:pointer;font-weight:600;font-size:12.5px;color:#f5f5f7}.fct-hlp details[open] summary{margin-bottom:6px}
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
    const bt = h('button', { id: 'fct2-t', class: 'fct-fab', title: 'FCLM: Tendencias · Enfoque · Plan semanal · En vivo · Rate por AA', style: 'bottom:18px' }, '📈<span class="dot"></span><span class="fct-fabb" style="display:none"></span>');
    bt.onclick = () => switchView(LS.alerts.length ? 'fct-live' : GS.get('lastView', 'fct-trends'));
    document.body.appendChild(bt);
    setTimeout(liveTick, 15000); setInterval(liveTick, 60e3);
    setTimeout(() => { if (Date.now() - UPD.ts > 12 * 3600e3) checkUpdate(false); else updUpdBtn(); }, 20000);
    onSync(end => {
      bt.classList.toggle('busy', SYNC.running);
      if (SYNC.running) bt.title = `Sincronizando ${SYNC.done}/${SYNC.total}`; else updFab();
      if (end && SYNC.total) toast(`Sincronización terminada: ${SYNC.done - SYNC.err} periodos OK${SYNC.err ? ', ' + SYNC.err + ' con error (se reintentan en la próxima)' : ''}.`);
      if (end && SYNC.errors.length) console.warn('[FCT] errores', SYNC.errors);
    });
    const tick = () => { if (CFG.autoSync && !SYNC.running && Date.now() - GS.get('lastSync', 0) > CFG.syncHours * 3600e3) sync(); };
    setTimeout(tick, 8000); setInterval(tick, 30 * 60e3);
  }
  // exposición mínima para pruebas desde la consola
  W.__FCT2__ = { VER, parsePPR, parseCSV, parseFRTotal, planFromPdfPages, planFromAoa, pdfPages, planCalc, planInsights, insightsFor, series, sync, runShiftJob, flowActual, loadPlanFile, FLOWS, NODES, insightsShift, quadStats, quadOf, shiftWin, planHistCalc, planHistInsights, planHistRows, rankingDH, insightsNodes, selList, aaAgg, aaWeekData, exportAAReport, openAAReport, weekShiftWins, aggSnaps, aggVal, explain3, summary3Series, planSummary3, mergePPR, pprShiftSplit, focusPeriod, focus3, focusDetail, focusJobs, rangeJobs, periodsInRange, frFromCSV, quadsOf, inQuad, FS, renderFocus, invalidate, curShift, liveShifts, hourWins, liveModel, live3, liveAlerts, livePlan, liveRefresh, checkLiveAlerts, renderLive, openLive, briefText, briefTrends, briefFocus, briefPlan, briefLive, copyBrief, openPresent, closePresent, switchView, LS, updFab, checkUpdate, installUpdate, hasUpdate, verCmp, UPD, liveClose, invalidate, planJobs, allSnaps,
    diagM: (wh = 'TLC1') => { const r = Object.values(allSnaps()).filter(s => s.wh === wh && s.span === 'M').sort((a, b) => a.start < b.start ? -1 : 1)
      .map(s => ({ mes: s.start, renglones: s.n, final: !!s.final, vacio: !!s.empty, version: s.sv || '<3.9', armadoConDias: !!s.derived, procesosConDato: Object.keys(s.p || {}).filter(k => hasProc(s, k)).join(', ') }));
      console.table(r); return r; },
    _ui: { renderTrends, renderPlan, renderPlanHist, ST, WPS } };
  if (document.body) boot(); else window.addEventListener('DOMContentLoaded', boot);
})();
