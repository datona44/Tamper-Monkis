// ==UserScript==
// @name         SSP OB · Prioridad CPT + Stages TLC1/QYY7
// @namespace    https://trans-logistics.amazon.com/
// @version      3.0.2
// @description  Ordena las cargas del Outbound Dock por CPT, las colorea por cercanía (rojo <1h, amarillo 1–3h, verde >3h, negro RLB1 sin carrier), alerta también las unidades del otro nodo (TLC1 ⇄ QYY7, multi-picking) y muestra los pallets en STG por destino. Incluye Bug Service.
// @author       datonat (consulta GraphQL de Stages basada en "OB Stages Finder" de jrgmz)
// @match        https://trans-logistics.amazon.com/ssp/dock/*
// @match        https://trans-logistics.amazon.com/sortcenter/tantei*
// @grant        GM_getValue
// @grant        GM_setValue
// @grant        GM_addValueChangeListener
// @grant        GM_addStyle
// @grant        GM_setClipboard
// @grant        GM_notification
// @grant        GM_xmlhttpRequest
// @grant        unsafeWindow
// @connect      raw.githubusercontent.com
// @updateURL    https://raw.githubusercontent.com/datona44/Tamper-Monkis/main/SSP%20OB%20%C2%B7%20Prioridad%20CPT%20%2B%20Stages%20TLC1/SSP_OB_Prioridad_CPT_Stages.user.js
// @downloadURL  https://raw.githubusercontent.com/datona44/Tamper-Monkis/main/SSP%20OB%20%C2%B7%20Prioridad%20CPT%20%2B%20Stages%20TLC1/SSP_OB_Prioridad_CPT_Stages.user.js
// @run-at       document-start
// ==/UserScript==

/*
 * CÓMO FUNCIONA
 *  - Tantei (TLC1/QYY7): captura el token anti-CSRF de la app (igual que OB Stages Finder), consulta
 *    STG-<DESTINO> en TLC1 y QYY7 y comparte el resultado con la pestaña de OB. Solo muestra una etiqueta pequeña.
 *  - Outbound Dock (/ssp/dock/hrz/ob): ordena por CPT, colorea, marca RLB1 (sin carrier) y añade los Stages por destino.
 *    Con el token guardado consulta los Stages directamente cada 2 min.
 *  - Bug Service: pestaña 🐞 Log → "Copiar reporte" y pégalo en el chat. El reporte NO incluye el token.
 *  - Atajo: Alt+P minimiza / restaura el panel. El panel se puede arrastrar desde el encabezado.
 *
 * CAMBIOS v2.1
 *  - RLB1: cargas sin carrier (o con carrier RLB1) se pintan en negro/gris, con su tiempo al CPT.
 *  - Corrige aviso falso "No se encontró columna de destino" (Sort/Route) al cargar la página.
 *  - Opción "Mostrar todas las filas" (la tabla tiene paginación y solo se ordenaba la página visible).
 *  - Nuevo diseño: tarjetas KPI clicables, pestañas, interruptores, panel arrastrable y burbuja al minimizar.
 *
 * CAMBIOS v2.2
 *  - Alertas: CPT vencido (con recordatorio), entra a rojo (<1 h) y RLB1 sin carrier cerca del CPT.
 *  - Canales: aviso en la página (con botón "Ver"), sonido, notificación de escritorio y parpadeo de la pestaña.
 *  - Sin duplicados: cada alerta suena una sola vez por VRID (aunque recargues o tengas 2 pestañas).
 *  - Pestaña 🔔 Alertas: interruptores, "Probar alerta", "Silenciar 15 min" e historial.
 *
 * CAMBIOS v2.3
 *  - Multi-nodo: abre SSP Outbound de TLC1 y de QYY7 en dos pestañas. Cada pestaña comparte sus cargas y
 *    avisa también cuando una unidad del OTRO nodo se va a quemar (rojo / vencida / RLB1).
 *  - Multi-picking: un VRID que aparece en los dos nodos lleva la etiqueta "⇄ MULTI" con su tiempo en el otro nodo.
 *  - Una sola alerta por VRID aunque esté en los dos nodos; el aviso aparece en ambas pestañas.
 *  - Stages: número de pallets en rojo (<10), negro (10–20) o verde (>20).
 *  - Opción "Recargar si está en segundo plano" para mantener fresca la pestaña del otro nodo.
 *  - El reporte 🐞 incluye nodo detectado, datos del otro nodo y las peticiones de la página.
 *
 * CAMBIOS v2.4
 *  - Pestaña 📋 Salidas: reporte de unidades Departed por turno (Day 07:00–19:00 · Night 19:00–05:30 ·
 *    "Fuera de turno" 05:30–07:00), con a tiempo / tarde (ADT contra CPT), salidas por destino y por hora.
 *  - Ligero: usa la misma lectura de la tabla (cada 30 s), guarda cada VRID una sola vez y el reporte
 *    solo se arma cuando abres la pestaña o exportas. Se puede apagar con "Registrar salidas".
 *  - Exportar: 📋 Copiar (para pegar en Excel o Slack) y 📊 Excel. Se guardan los últimos 3 días.
 *
 * CAMBIOS v2.4.1
 *  - Multi-picking: un VRID = una sola salida aunque se registre desde TLC1 y QYY7. Si los dos nodos
 *    reportan ADT distinto, se usa el último (salida del sitio) y el dato ya no cambia según la pestaña.
 *
 * CAMBIOS v2.5
 *  - Salidas: SSP Outbound quita las unidades de la tabla al salir (nunca muestra "Departed"). Ahora una unidad
 *    en Loading/Finished Loading que desaparece de la tabla (2 lecturas seguidas, 45 s) se registra como salida.
 *    Protecciones: no cuenta si la tabla está vacía, paginada o se vació de golpe (filtro o cambio de vista).
 *  - Nodo: ya no se adivina por el texto de la página mientras la tabla carga (publicaba "TLC1 · 0 cargas"
 *    desde la pestaña de QYY7). Se usa Sort/Route y el nodeId de las peticiones de SSP.
 *  - Pestañas duplicadas: cada pestaña tiene su propio id (Firefox copiaba el id al duplicar la pestaña).
 *  - Stages / Tantei: el endpoint respondió 429 (limita el tráfico de scripts por usuario). Ahora consulta cada
 *    10 min (configurable o solo manual), una sola pestaña a la vez y espera 15–60 min tras un 429.
 *  - Sin avisos falsos de "Sin columna ADT / Carrier" al cargar la página.
 *
 * CAMBIOS v2.5.1
 *  - Nuevos destinos con Stage solo en QYY7: VXK4, VXC3, SXX3 (STG-VXK4, STG-VXC3, STG-SXX3).
 *
 * CAMBIOS v2.6
 *  - Nuevos Stages en QYY7: SXX7 y SSM1.
 *  - 📦 Stages: lista con desplazamiento (encabezado y TOTAL fijos), buscador, orden (A–Z / menos pallets /
 *    próximo CPT) y opción "Solo destinos con cargas". Conserva la posición al actualizarse.
 *  - Agregar / quitar Stages desde el panel (sin editar el código). Aplica a todas las pestañas y a Tantei.
 *    Sigue siendo 1 consulta por nodo, sin importar cuántos destinos haya.
 *
 * CAMBIOS v2.7
 *  - Límite de carga: si el SDT es distinto al CPT (citas mal programadas), manda la hora MÁS TEMPRANA de las dos.
 *    Se usa para ordenar, colorear, el tiempo restante, las alertas (también del otro nodo) y "Próx. CPT".
 *  - Etiqueta "⏱ 0:45 · SDT" cuando manda el SDT, celda SDT resaltada y aviso "SDT ≠ CPT" en el panel.
 *  - ⚙ Control → "Límite de carga": Más temprano (CPT/SDT) o Solo CPT (para cuando se corrijan las citas).
 *  - El reporte de salidas sigue midiendo "a tiempo" solo contra el CPT.
 *
 * CAMBIOS v2.8
 *  - El SDT manda solo si la caja ya está en el sitio (✓ en la columna Trailer) y el SDT es más temprano que el CPT.
 *    Sin caja confirmada manda el CPT y la unidad muestra "SDT hh:mm · sin caja". Al llegar la caja cambia sola.
 *  - ⚙ Control → Límite de carga: "SDT solo con caja en sitio" (nuevo, predeterminado), "Siempre el más temprano", "Solo CPT".
 *  - Aviso si no se encuentra la columna Trailer o no se detecta ningún ✓; el reporte 🐞 muestra cómo viene esa celda.
 *
 * CAMBIOS v2.8.1
 *  - Detección de caja en sitio más amplia: √ (raíz), ✓ ✔ ☑ ✅ 🗸, íconos por clase/imagen/SVG, marcas dibujadas con
 *    CSS (::before / ::after / fondo) y clases en la propia celda.
 *  - El aviso "No detecté ✓" solo sale si pasan 3 min sin ningún ✓ (antes salía a los pocos segundos de cargar).
 *  - Reporte 🐞: HTML completo de la celda Trailer, caracteres especiales encontrados (código Unicode) y lo que
 *    dibuja el CSS, para afinar la detección.
 *
 * CAMBIOS v2.9
 *  - 📋 Salidas: notas por VRID (razón del late depart). Botón "+ Nota" en cada salida, sugerencias con las notas
 *    ya usadas y aviso de salidas tarde sin nota. Las notas se comparten entre pestañas.
 *  - Exportar 📄 CSV (y la nota también va en Copiar y Excel).
 *  - Salidas con SDT: se guarda el SDT y el límite de carga con que salió la unidad. Además del "a tiempo" oficial
 *    (contra CPT), se muestra el retraso contra el límite de carga cuando mandaba el SDT.
 *
 * CAMBIOS v3.0
 *  - Actualizaciones desde GitHub (datona44/Tamper-Monkis): Tampermonkey se actualiza solo con @updateURL.
 *  - ⚙ Control → "Buscar actualizaciones": compara con la versión de GitHub y muestra qué cambió.
 *  - Revisión automática cada 6 h (una sola pestaña): aviso en pantalla, marca ⬆ en Control y en la burbuja.
 *  - Al actualizar, muestra "Actualizado a vX" con los cambios.
 *
 * CAMBIOS v3.0.1
 *  - Archivo renombrado a SSP_OB_Prioridad_CPT_Stages.user.js: "Instalar actualización" abre el instalador de Tampermonkey.
 *  - Avisos y mensajes abajo a la derecha, creciendo hacia arriba.
 *
 * CAMBIOS v3.0.2
 *  - Caja en sitio por estado: Ready For Loading, Loading In Progress y Finished Loading cuentan como caja anclada,
 *    aunque la celda Trailer no tenga ✓. Con SDT más temprano que el CPT, manda el SDT.
 *  - ⚙ Control → "Ready / Loading = caja en sitio" (encendido por defecto).
 */

(function () {
  'use strict';

  const VERSION = '3.0.2';
  const TAG = '[OB-PRIO]';
  const PATH = location.pathname;
  const PAGE = /\/ssp\/dock\/hrz\/ob/i.test(PATH) ? 'OB'
             : /\/sortcenter\/tantei/i.test(PATH) ? 'TANTEI' : null;
  if (!PAGE) return;

  /* =====================================================================
   *  CONFIGURACIÓN
   * ===================================================================== */
  const CONFIG = {
    RED_MAX: 60,       // 0 – 60 min    → ROJO
    YELLOW_MAX: 180,   // 60 – 180 min  → AMARILLO   · > 180 min → VERDE · CPT pasado → VENCIDO
    RECALC_MS: 30000,
    SDT_DIFF_MIN: 1,
    ONSITE_STATUS_REGEX: /ready for loading|loading in progress|in progress|finished loading|loaded|cargando|cargad/i,          // SDT y CPT se consideran distintos si difieren en más de 1 min
    USER_PAUSE_MS: 10000,     // No reordenar 10 s después de un clic en la tabla
    DATE_ORDER: 'MDY',

    HEADERS: {
      cpt:     ['cpt', 'critical pull time', 'critical pull'],
      dest:    ['sort/route', 'sort route', 'lane', 'destination', 'destino', 'route', 'ruta'],
      status:  ['status', 'estado', 'estatus'],
      vrid:    ['vr id', 'vrid', 'load id', 'trip id'],
      carrier: ['carrier', 'transportista', 'scac'],
      adt:     ['adt', 'actual departure time', 'actual departure'],
      sdt:     ['sdt', 'scheduled departure time', 'scheduled departure'],
      trailer: ['trailer', 'trailer id', 'remolque', 'caja'],
    },
    DONE_STATUS_REGEX: /depart|salid|cancel|complet|finaliz/i,
    RLB_REGEX: /\bRLB1\b/i,
    NO_CARRIER_REGEX: /^(?:[-–—\s]*|n\/?a|none|null|unassigned|sin carrier|tbd)$/i,

    SITES: ['TLC1', 'QYY7'],
    DESTINATIONS: {
      TLC1: ['BJX1', 'GDL1', 'HMO3', 'MEX2', 'MEX6', 'MID1', 'MTY1', 'MTY3', 'MEX3', 'TIJ1'],
      QYY7: ['BJX1', 'GDL1', 'HMO3', 'MEX2', 'MEX6', 'MID1', 'MTY1', 'MTY3', 'MEX3', 'TIJ1', 'VXK6', 'VXK7',
             'VXK4', 'VXC3', 'SXX3', 'SXX7', 'SSM1'],
    },
    GRAPHQL_ENDPOINT: 'https://trans-logistics.amazon.com/sortcenter/tantei/graphql',
    TANTEI_URL: 'https://trans-logistics.amazon.com/sortcenter/tantei?nodeId=TLC1',
    STAGES_DEFAULT_MIN: 10,   // Stages: consultar cada 10 min (se cambia en ⚙ Control; 0 = solo manual)
    STAGES_MIN_GAP_MS: 60000, // Nunca dos consultas a Tantei en menos de 1 min (entre todas las pestañas)
    STAGES_STALE_MIN: 10,
    STG_LOW: 10,          // Stages: menos de 10 pallets → número en ROJO
    STG_HIGH: 20,         // Stages: más de 20 pallets → número en VERDE (10 a 20 → negro)
    CROSS_STALE_MIN: 5,   // Datos del otro nodo válidos por 5 min
    SNAP_HEARTBEAT_MS: 60000,
    // ---------- Reporte de salidas (horas en formato 24 h) ----------
    DEPARTED_REGEX: /depart|salid/i,   // Solo Departed (no cuenta canceladas)
    SHIFT_DAY_START: 7 * 60,           // Day   07:00
    SHIFT_DAY_END: 19 * 60,            // Day   19:00  → Night 19:00
    SHIFT_NIGHT_END: 5 * 60 + 30,      // Night termina 05:30 (día siguiente) · 05:30–07:00 = Fuera de turno
    DEP_TOLERANCE_MIN: 0,              // Minutos de tolerancia después del CPT para contar "a tiempo"
    DEP_KEEP_H: 72,                    // Se guardan los turnos de los últimos 3 días
    // Salida detectada al desaparecer de la tabla (SSP no muestra las unidades Departed)
    DEP_WATCH_REGEX: /finish|loaded|in progress|cargad|closed|cerrad/i,   // estados vigilados
    DEP_WATCH_EXCLUDE: /ready for|scheduled|program/i,
    DEP_GONE_READS: 2,                 // lecturas seguidas sin la unidad
    DEP_GONE_MS: 45000,                // y al menos 45 s ausente
    DEP_EXACT_GAP_MS: 5 * 60000,       // si la última vez que se vio fue hace ≤5 min, la hora se toma como exacta
    DEP_WATCH_MAX_H: 3,                // vigilancia máxima: si no se ve en 3 h, se descarta sin contar
    // ---------- Actualizaciones (GitHub) ----------
    UPDATE_URL: 'https://raw.githubusercontent.com/datona44/Tamper-Monkis/main/SSP%20OB%20%C2%B7%20Prioridad%20CPT%20%2B%20Stages%20TLC1/SSP_OB_Prioridad_CPT_Stages.user.js',
    UPDATE_PAGE: 'https://github.com/datona44/Tamper-Monkis/blob/main/SSP%20OB%20%C2%B7%20Prioridad%20CPT%20%2B%20Stages%20TLC1/SSP_OB_Prioridad_CPT_Stages.user.js',
    UPDATE_EVERY_H: 6,        // revisar automáticamente cada 6 h (entre todas las pestañas)
    BUG_MAX: 150,
    PANEL_W: 360,
  };

  const K = { token: 'obprio_csrf', stages: 'obprio_stages', bugs: 'obprio_bugs', prefs: 'obprio_prefs', alerts: 'obprio_alerts',
              snap: 'obprio_snap_', feed: 'obprio_feed', dep: 'obprio_dep',
              dw: 'obprio_dw_', notes: 'obprio_dep_notes', upd: 'obprio_upd', stgBo: 'obprio_stg_bo', stgLock: 'obprio_stg_lock' };
  const SEARCH_QUERY = 'query ($queryInput: [SearchTermInput!]!) { searchEntities(searchTerms: $queryInput) { searchTerm { nodeId searchId searchIdType resolvedIdType } summary { ... on ContainerSummary { containerLabel childrenCountDetails { childrenCount hasMoreChildren } } } } }';

  /* =====================================================================
   *  BUG SERVICE
   * ===================================================================== */
  const BUG = {
    onChange: null,
    list() { const l = GM_getValue(K.bugs, []); return Array.isArray(l) ? l : []; },
    add(level, where, msg, extra) {
      try {
        const e = { t: Date.now(), level, where, page: PAGE, msg: String(msg).slice(0, 500) };
        if (extra !== undefined && extra !== null) {
          try { e.extra = (typeof extra === 'string' ? extra : JSON.stringify(extra)).slice(0, 1500); }
          catch (_) { e.extra = String(extra).slice(0, 500); }
        }
        const l = BUG.list();
        l.push(e);
        while (l.length > CONFIG.BUG_MAX) l.shift();
        GM_setValue(K.bugs, l);
        const fn = level === 'error' ? console.error : level === 'warn' ? console.warn : console.log;
        fn(TAG, where, msg, e.extra || '');
        if (BUG.onChange) BUG.onChange();
      } catch (_) { /* el logger nunca debe romper el script */ }
    },
    error(where, err, extra) {
      const msg = err && err.message ? err.message : String(err);
      const stack = err && err.stack ? String(err.stack).split('\n').slice(0, 4).join(' | ') : undefined;
      BUG.add('error', where, msg, extra !== undefined ? extra : stack);
    },
    warn(where, msg, extra) { BUG.add('warn', where, msg, extra); },
    info(where, msg, extra) { BUG.add('info', where, msg, extra); },
    clear() { GM_setValue(K.bugs, []); if (BUG.onChange) BUG.onChange(); },
    issues() { return BUG.list().filter(e => e.level !== 'info').length; },
  };
  const guard = (where, fn) => function (...args) {
    try { return fn.apply(this, args); } catch (e) { BUG.error(where, e); }
  };
  const onceKeys = new Set();
  const logOnce = (key, level, where, msg, extra) => {
    if (onceKeys.has(key)) return;
    onceKeys.add(key);
    BUG.add(level, where, msg, extra);
  };

  /* =====================================================================
   *  UTILIDADES
   * ===================================================================== */
  const norm = s => (s || '').replace(/\s+/g, ' ').trim().toLowerCase();
  const pad = n => String(n).padStart(2, '0');
  const fmtHM = d => `${pad(d.getHours())}:${pad(d.getMinutes())}`;
  const fmtHMS = d => `${fmtHM(d)}:${pad(d.getSeconds())}`;
  const fmtDate = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  const ageMin = ts => Math.round((Date.now() - ts) / 60000);
  const fmtDiff = min => {
    const a = Math.abs(Math.round(min));
    const s = `${Math.floor(a / 60)}:${pad(a % 60)}`;
    return min < 0 ? `-${s}` : s;
  };
  const esc = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
  const cellText = c => (c ? c.innerText || c.textContent || '' : '');
  const rawText = c => {   // texto SIN las etiquetas que agrega este script
    if (!c) return '';
    const k = c.cloneNode(true);
    k.querySelectorAll('.sspcpt-badge, .sspcpt-stg').forEach(e => e.remove());
    return (k.textContent || '').replace(/\s+/g, ' ').trim();
  };
  const onReady = fn => (document.readyState === 'loading'
    ? document.addEventListener('DOMContentLoaded', fn, { once: true }) : fn());
  const tanteiUrl = (node, dest) =>
    `https://trans-logistics.amazon.com/sortcenter/tantei?nodeId=${node}&searchType=Container&searchId=STG-${dest}`;

  function toast(msg) {
    if (!document.body) return;
    const t = document.createElement('div');
    t.className = 'obp-toast';
    t.textContent = msg;
    const al = document.getElementById('obp-alerts');
    if (al && al.children.length) t.style.bottom = (16 + al.getBoundingClientRect().height + 8) + 'px';
    document.body.appendChild(t);
    requestAnimationFrame(() => t.classList.add('on'));
    setTimeout(() => { t.classList.remove('on'); setTimeout(() => t.remove(), 300); }, 2800);
  }

  function copyText(text) {
    try { GM_setClipboard(text, 'text'); return Promise.resolve(); }
    catch (_) { return navigator.clipboard.writeText(text); }
  }

  /* ---------- Detección de columnas por encabezado ---------- */
  function findIdx(headers, keys) {
    const h = headers.map(norm);
    for (const k of keys) { const i = h.findIndex(x => x === k); if (i >= 0) return i; }
    for (const k of keys) { const i = h.findIndex(x => x.startsWith(k)); if (i >= 0) return i; }
    for (const k of keys) { const i = h.findIndex(x => x.includes(k)); if (i >= 0) return i; }
    return -1;
  }

  function headerTexts(table) {
    let texts = [];
    if (table.tHead && table.tHead.rows.length) {
      texts = [...table.tHead.rows[table.tHead.rows.length - 1].cells].map(cellText);
    }
    if (!texts.some(t => t.trim())) {
      const wrap = table.closest('.dataTables_wrapper, .dataTables_scroll');
      const ht = wrap && wrap.querySelector('.dataTables_scrollHead table');
      if (ht && ht.tHead && ht.tHead.rows.length) {
        texts = [...ht.tHead.rows[ht.tHead.rows.length - 1].cells].map(cellText);
      }
    }
    if (!texts.some(t => t.trim())) {
      const first = table.querySelector('tr');
      if (first && first.querySelector('th')) texts = [...first.cells].map(cellText);
    }
    return texts;
  }

  // Elige la tabla que coincide con MÁS columnas (y luego con más filas)
  function findTable(spec, required) {
    let best = null;
    for (const t of document.querySelectorAll('table')) {
      if (t.closest('#obp-panel')) continue;
      const hs = headerTexts(t);
      if (!hs.length) continue;
      const idx = {};
      for (const [k, keys] of Object.entries(spec)) idx[k] = findIdx(hs, keys);
      if (required.some(k => idx[k] < 0)) continue;
      const n = [...t.tBodies].reduce((a, b) => a + b.rows.length, 0);
      const score = Object.values(idx).filter(i => i >= 0).length * 100000 + n;
      if (!best || score > best.score) best = { table: t, idx, hs, n, score };
    }
    return best;
  }

  /* ---------- Lectura del CPT ---------- */
  const MON = { jan: 0, ene: 0, feb: 1, mar: 2, apr: 3, abr: 3, may: 4, jun: 5, jul: 6, aug: 7, ago: 7,
                sep: 8, set: 8, oct: 9, nov: 10, dec: 11, dic: 11 };
  const ampm = (h, t) => {
    const m = t.match(/\b([ap])\.?\s?m\.?\b/i);
    if (!m) return h;
    const pm = /p/i.test(m[1]);
    if (pm && h < 12) return h + 12;
    if (!pm && h === 12) return 0;
    return h;
  };
  const yr = (y, now) => (!y ? now.getFullYear() : (+y < 100 ? 2000 + +y : +y));

  function parseCPT(raw, now) {
    const t = (raw || '').replace(/\s+/g, ' ').trim();
    if (!t) return null;
    let m, d = null;
    if ((m = t.match(/(\d{4})[-\/](\d{1,2})[-\/](\d{1,2})[ T,]*(\d{1,2}):(\d{2})/))) {
      d = new Date(+m[1], m[2] - 1, +m[3], ampm(+m[4], t), +m[5]);
    } else if ((m = t.match(/(\d{1,2})[-\s\/.]([A-Za-z]{3})[A-Za-z]*\.?[-\s\/,]*(\d{2,4})?[ ,T]+(\d{1,2}):(\d{2})/))
               && MON[m[2].toLowerCase()] !== undefined) {
      d = new Date(yr(m[3], now), MON[m[2].toLowerCase()], +m[1], ampm(+m[4], t), +m[5]);
    } else if ((m = t.match(/([A-Za-z]{3})[A-Za-z]*\.?\s+(\d{1,2}),?\s*(\d{4})?[ ,T]+(\d{1,2}):(\d{2})/))
               && MON[m[1].toLowerCase()] !== undefined) {
      d = new Date(yr(m[3], now), MON[m[1].toLowerCase()], +m[2], ampm(+m[4], t), +m[5]);
    } else if ((m = t.match(/(\d{1,2})\/(\d{1,2})\/(\d{2,4})[ ,T]+(\d{1,2}):(\d{2})/))) {
      const [mo, da] = CONFIG.DATE_ORDER === 'DMY' ? [+m[2], +m[1]] : [+m[1], +m[2]];
      d = new Date(yr(m[3], now), mo - 1, da, ampm(+m[4], t), +m[5]);
    } else if ((m = t.match(/\b(\d{1,2}):(\d{2})\b/))) {
      d = new Date(now);
      d.setHours(ampm(+m[1], t), +m[2], 0, 0);
      const diffH = (d - now) / 3.6e6;
      if (diffH < -12) d.setDate(d.getDate() + 1);
      else if (diffH > 12) d.setDate(d.getDate() - 1);
    }
    return d && !isNaN(d) ? d : null;
  }

  /* ---------- Destino (WTMPUTLC1->HMO3 → HMO3) ---------- */
  function destKey(raw) {
    let u = (raw || '').toUpperCase().replace(/\s+/g, ' ').trim();
    const parts = u.split(/\s*(?:->|→|=>|>)\s*/);
    u = parts[parts.length - 1];
    const codes = (u.match(/\b[A-Z0-9]{4}\b/g) || [])
      .filter(c => /[A-Z]/.test(c) && /\d/.test(c) && !CONFIG.SITES.includes(c));
    return codes[0] || u;
  }

  /* ---------- RLB1 = sin carrier asignado ---------- */
  function isRLB(carrierText, rowTextIfNoCol) {
    if (rowTextIfNoCol !== undefined) return CONFIG.RLB_REGEX.test(rowTextIfNoCol);
    const t = (carrierText || '').trim();
    return CONFIG.RLB_REGEX.test(t) || CONFIG.NO_CARRIER_REGEX.test(t);
  }

  /* =====================================================================
   *  STAGES vía GraphQL (lógica de OB Stages Finder)
   * ===================================================================== */
  const STG = { fetching: false, lastOk: null, msg: '' };

  /* ---------- Lista de destinos con Stage (código + cambios hechos desde el panel) ---------- */
  let DL = null, DLt = 0;
  function destList(node) {
    if (!DL || Date.now() - DLt > 3000) {
      const pr = GM_getValue(K.prefs, {}) || {};
      const add = pr.stgAdd || {}, del = pr.stgDel || {};
      DL = {};
      CONFIG.SITES.forEach(n => {
        const base = (CONFIG.DESTINATIONS[n] || []).concat(add[n] || []);
        DL[n] = base.filter((d, i) => base.indexOf(d) === i && !(del[n] || []).includes(d));
      });
      DLt = Date.now();
    }
    return DL[node] || [];
  }
  const resetDestCache = () => { DL = null; };

  async function gqlStages(token, node) {
    const dests = destList(node);
    if (!dests.length) return { counts: {}, more: {} };
    const body = JSON.stringify({
      query: SEARCH_QUERY,
      variables: { queryInput: dests.map(d => ({ nodeId: node, searchId: 'STG-' + d, searchIdType: 'UNKNOWN' })) },
    });
    const r = await fetch(CONFIG.GRAPHQL_ENDPOINT, {
      method: 'POST',
      credentials: 'include',
      headers: { 'Content-Type': 'application/json', 'anti-csrftoken-a2z': token },
      body,
    });
    const text = await r.text();
    if (!r.ok) {
      const e = new Error(`HTTP ${r.status} (${node})`);
      e.status = r.status; e.body = text.slice(0, 300);
      throw e;
    }
    let json;
    try { json = JSON.parse(text); }
    catch (_) { const e = new Error(`Respuesta no JSON (${node})`); e.body = text.slice(0, 300); throw e; }
    const ents = json && json.data && json.data.searchEntities;
    if (!ents) {
      const e = new Error(`GraphQL sin datos (${node}): ${json && json.errors && json.errors[0] ? json.errors[0].message : 'desconocido'}`);
      e.body = JSON.stringify(json && json.errors || json).slice(0, 300);
      throw e;
    }
    const counts = {}, more = {};
    dests.forEach(d => { counts[d] = 0; });
    ents.forEach(en => {
      const st = en && en.searchTerm;
      const cd = en && en.summary && en.summary.childrenCountDetails;
      if (!st || !cd) return;
      const d = String(st.searchId || '').replace(/^STG-/i, '').toUpperCase();
      if (d in counts) { counts[d] = cd.childrenCount || 0; if (cd.hasMoreChildren) more[d] = true; }
    });
    return { counts, more };
  }

  // Minutos entre consultas (0 = solo manual). Se lee del almacenamiento para que aplique en todas las pestañas.
  function stgEveryMin() {
    const pr = GM_getValue(K.prefs, {}) || {};
    const v = parseInt(pr.stgMin, 10);
    return Number.isFinite(v) && v >= 0 ? v : CONFIG.STAGES_DEFAULT_MIN;
  }
  const stgStaleMin = () => Math.max(CONFIG.STAGES_STALE_MIN, (stgEveryMin() || 30) + 5);
  const stgBackoff = () => { const b = GM_getValue(K.stgBo, null); return b && b.until > Date.now() ? b : null; };

  async function refreshStages(origin, force) {
    if (STG.fetching) return;
    const tk = GM_getValue(K.token, null);
    if (!tk || !tk.token) { STG.msg = 'Sin token: abre Tantei una vez'; return; }
    if (tk.invalid && PAGE === 'OB') { STG.msg = 'Token vencido: abre o recarga Tantei'; return; }
    const bo = stgBackoff();
    if (bo) { STG.msg = `Tantei limitó las consultas · reintento ${fmtHM(new Date(bo.until))}`; return; }
    const every = stgEveryMin();
    const prev = GM_getValue(K.stages, null);
    if (!force) {
      if (!every && prev) return;                                       // solo manual
      if (prev && Date.now() - prev.updated < every * 60000 - 20000) return;
    }
    const lock = GM_getValue(K.stgLock, 0);
    if (Date.now() - lock < CONFIG.STAGES_MIN_GAP_MS) return;          // otra pestaña consultó hace menos de 1 min
    GM_setValue(K.stgLock, Date.now());
    STG.fetching = true;
    try {
      const byNode = {}, more = {};
      for (const node of CONFIG.SITES) {
        const r = await gqlStages(tk.token, node);
        byNode[node] = r.counts;
        more[node] = r.more;
      }
      GM_setValue(K.stages, { updated: Date.now(), source: origin, byNode, more });
      if (GM_getValue(K.stgBo, null)) GM_setValue(K.stgBo, null);
      if (tk.invalid) GM_setValue(K.token, Object.assign({}, tk, { invalid: false }));
      if (STG.lastOk === false) BUG.info('stages:' + origin, 'Consulta de Stages recuperada');
      STG.lastOk = true;
      STG.msg = '';
    } catch (e) {
      if (STG.lastOk !== false) BUG.error('stages:' + origin, e, { status: e.status, body: e.body });
      STG.lastOk = false;
      STG.msg = 'Error al consultar: ' + e.message;
      if (e.status === 401 || e.status === 403) {
        GM_setValue(K.token, Object.assign({}, tk, { invalid: true }));
        STG.msg = 'Token rechazado: abre o recarga Tantei';
      }
      if (e.status === 429) {   // Tantei limita el tráfico de scripts por usuario: esperar y espaciar
        const old = GM_getValue(K.stgBo, null);
        const n = old && Date.now() - old.until < 3 * 3600000 ? (old.n || 0) + 1 : 1;
        const waitMin = Math.min(60, 15 * Math.pow(2, n - 1));
        GM_setValue(K.stgBo, { until: Date.now() + waitMin * 60000, n });
        STG.msg = `Tantei limitó las consultas · reintento en ${waitMin} min`;
        BUG.warn('stages', `HTTP 429: pausa de ${waitMin} min antes de volver a consultar Tantei`);
      }
    } finally {
      STG.fetching = false;
    }
  }

  /* =====================================================================
   *  REPORTE (Bug Service)
   * ===================================================================== */
  function buildReport() {
    const now = new Date();
    const L = [];
    L.push(`=== OB-PRIO Bug Report v${VERSION} ===`);
    L.push(`Fecha: ${fmtDate(now)} ${fmtHMS(now)} (${Intl.DateTimeFormat().resolvedOptions().timeZone})`);
    L.push(`Página: ${PAGE} · ${location.pathname}${location.search}`);
    L.push(`Navegador: ${navigator.userAgent}`);
    try { L.push(`Tampermonkey: ${GM_info.version} · Script: ${GM_info.script.version}`); } catch (_) {}
    try {
      const us = updState();
      L.push(`Actualizaciones: GitHub ${us.remote ? 'v' + us.remote : '-'} · revisado ${us.checked ? fmtHM(new Date(us.checked)) : 'nunca'}` +
        `${us.err ? ' · error: ' + us.err : ''} · updateURL: ${(GM_info.script.updateURL || GM_info.scriptUpdateURL || '-') ? 'sí' : 'no'}` +
        ` · GM_xmlhttpRequest: ${typeof GM_xmlhttpRequest === 'function' ? 'sí' : 'no'}`);
    } catch (_) {}
    const tk = GM_getValue(K.token, null);
    L.push(`Token: ${tk && tk.token ? `capturado hace ${ageMin(tk.ts)} min${tk.invalid ? ' (RECHAZADO)' : ''}` : 'no capturado'} (el valor no se incluye)`);
    const st = GM_getValue(K.stages, null);
    const bo = stgBackoff();
    L.push(`Stages: ${st ? `act. hace ${ageMin(st.updated)} min vía ${st.source}` : 'sin datos'}${STG.msg ? ' · ' + STG.msg : ''}` +
      ` · frecuencia: ${stgEveryMin() ? 'cada ' + stgEveryMin() + ' min' : 'solo manual'}` +
      ` · pausa por 429: ${bo ? 'hasta ' + fmtHM(new Date(bo.until)) + ' (×' + bo.n + ')' : 'no'}`);
    if (st && st.byNode) {
      CONFIG.SITES.forEach(n => L.push(`  ${n}: ${Object.entries(st.byNode[n] || {}).map(([d, v]) => `${d}=${v}`).join(' ')}`));
    }
    try {
      const pr = GM_getValue(K.prefs, {}) || {};
      CONFIG.SITES.forEach(n => {
        const missing = destList(n).filter(d => !(st && st.byNode && st.byNode[n] && d in st.byNode[n]));
        L.push(`  Lista ${n}: ${destList(n).length} Stages` +
          `${(pr.stgAdd && pr.stgAdd[n] || []).length ? ' · agregados: ' + pr.stgAdd[n].join(',') : ''}` +
          `${(pr.stgDel && pr.stgDel[n] || []).length ? ' · quitados: ' + pr.stgDel[n].join(',') : ''}` +
          `${missing.length ? ' · sin dato aún: ' + missing.join(',') : ''}`);
      });
    } catch (e) { L.push('Lista de Stages: error ' + e.message); }
    if (PAGE === 'OB') {
      L.push(...diagOB());
      L.push(`Alertas: ${JSON.stringify(P.alerts)} · silenciado: ${snoozed() ? 'hasta ' + fmtHM(new Date(P.snoozeUntil)) : 'no'}` +
        ` · pendientes: ${S.unacked.length} · audio: ${S.audio ? S.audio.state : 'no iniciado'}` +
        ` · GM_notification: ${typeof GM_notification === 'function' ? 'sí' : 'no'}`);
      L.push(`Nodo de esta pestaña: ${S.node || 'no detectado'} (${S.nodeSrc || '-'}${S.nodeOk ? '' : ', sin confirmar'})` +
        ` · nodeId en peticiones: ${S.netNode || '-'} · id ${S.tabId} · ${document.hidden ? 'oculta' : 'visible'}`);
      CONFIG.SITES.forEach(n => {
        const sn = GM_getValue(snapKey(n), null);
        const dw = GM_getValue(K.dw + n, {}) || {};
        L.push(`  Datos ${n}: ${sn ? `${(sn.units || []).length} cargas · hace ${Math.round((Date.now() - sn.updated) / 1000)} s · ` +
          `${sn.tab === S.tabId ? 'esta pestaña' : 'otra pestaña'} · ${sn.visible ? 'visible' : 'oculta'}${sn.ok ? '' : ' · formato anterior (se ignora)'}` : 'sin datos'}` +
          ` · vigilando salidas: ${Object.keys(dw).length}${Object.keys(dw).length ? ' (' + Object.entries(dw).slice(0, 4).map(([v, w]) => `${v}:${w.st}${w.miss ? ' ausente×' + w.miss : ''}`).join(', ') + ')' : ''}`);
      });
      L.push(`Otro nodo en uso: ${S.remote ? S.remote.node : 'no'} · multi-picking: ${S.multi || 0}` +
        ` · recarga 2º plano: ${P.bgReloadMin ? P.bgReloadMin + ' min' : 'no'}`);
      try {
        const R = depSummary(shiftOf(Date.now()).key);
        L.push(`Salidas: registro ${P.depOn ? 'ON' : 'OFF'} · turno ${R ? shiftLabel(R.meta) : '-'} · ${R ? R.total : 0} salidas` +
          ` (${R ? R.ontime : 0} a tiempo, ${R ? R.late : 0} tarde, ${R ? R.noadt : 0} sin hora exacta, ${R ? R.inf : 0} detectadas) · turnos guardados: ${Object.keys(depDB()).length}` +
          ` · tamaño ${JSON.stringify(depDB()).length} B` +
          ` · notas: ${Object.keys(depNotes()).length}${R ? ` (${R.noNote} tarde sin nota)` : ''} · límite por SDT: ${R ? R.bySdt : 0}`);
      } catch (e) { L.push('Salidas: error ' + e.message); }
      L.push(`Peticiones de la página (${S.net.length}):`);
      S.net.slice(-15).forEach(r => L.push(`  ${r.c}× ${r.m} ${r.s} ${r.n >= 0 ? r.n + 'B' : '?'} ${r.u}`));
    }
    if (PAGE === 'TANTEI') {
      let hooked = 'desconocido';
      try { hooked = unsafeWindow.__obprioHooked ? 'sí' : 'no'; } catch (_) {}
      L.push(`Interceptor de token instalado: ${hooked}`);
    }
    L.push('--- Log (últimos 40) ---');
    const log = BUG.list().slice(-40);
    if (!log.length) L.push('(vacío)');
    log.forEach(e => L.push(`${fmtHMS(new Date(e.t))} [${e.level.toUpperCase()}] ${e.page}/${e.where}: ${e.msg}${e.extra ? ' | ' + e.extra : ''}`));
    return L.join('\n');
  }

  function copyReport() {
    copyText(buildReport())
      .then(() => toast('🐞 Reporte copiado: pégalo en el chat'))
      .catch(e => BUG.error('bug:copy', e));
  }

  const TOAST_CSS = `
    .obp-toast { position:fixed; right:16px; bottom:16px; transform:translateY(20px); opacity:0; z-index:999999; max-width:420px;
      background:#131a22; color:#fff; padding:9px 18px; border-radius:10px; font:600 12.5px 'Segoe UI',Roboto,Arial,sans-serif;
      box-shadow:0 6px 20px rgba(0,0,0,.25); transition:all .25s ease; pointer-events:none; }
    .obp-toast.on { transform:translateY(0); opacity:1; }
  `;

  /* =====================================================================
   *  MODO TANTEI: captura de token + consulta de Stages
   * ===================================================================== */
  function initTantei() {
    const hook = function () {
      if (window.__obprioHooked) return;
      window.__obprioHooked = true;
      var last = null;
      var H = 'anti-csrftoken-a2z';
      function send(tok) {
        if (!tok || tok === last) return;
        last = tok;
        window.postMessage({ __obprio: 'csrf', token: tok }, location.origin);
      }
      function fromHeaders(h) {
        try {
          if (!h) return null;
          if (typeof Headers !== 'undefined' && h instanceof Headers) return h.get(H);
          if (Array.isArray(h)) {
            for (var i = 0; i < h.length; i++) if (String(h[i][0]).toLowerCase() === H) return h[i][1];
            return null;
          }
          for (var k in h) if (k.toLowerCase() === H) return h[k];
        } catch (e) {}
        return null;
      }
      var of = window.fetch;
      window.fetch = function (input, init) {
        try {
          var url = typeof input === 'string' ? input : (input && (input.url || input.href)) || '';
          if (url.indexOf('graphql') !== -1) {
            send((input && input.headers && fromHeaders(input.headers)) || (init && fromHeaders(init.headers)));
          }
        } catch (e) {}
        return of.apply(this, arguments);
      };
      var osh = XMLHttpRequest.prototype.setRequestHeader;
      XMLHttpRequest.prototype.setRequestHeader = function (k, v) {
        try { if (String(k).toLowerCase() === H) send(v); } catch (e) {}
        return osh.apply(this, arguments);
      };
    };
    try {
      const s = document.createElement('script');
      s.textContent = '(' + hook.toString() + ')();';
      (document.head || document.documentElement).appendChild(s);
      s.remove();
    } catch (e) { BUG.error('tantei:inject', e); }

    let gotToken = false;
    window.addEventListener('message', guard('tantei:msg', ev => {
      const d = ev.data;
      if (ev.origin !== location.origin || !d || d.__obprio !== 'csrf' || !d.token) return;
      const prev = GM_getValue(K.token, null);
      const isNew = !prev || prev.token !== d.token;
      if (!isNew && !prev.invalid && Date.now() - prev.ts < 300000) { gotToken = true; return; }
      GM_setValue(K.token, { token: d.token, ts: Date.now(), invalid: false });
      if (isNew) BUG.info('tantei', 'Token CSRF capturado');
      if (!gotToken) { gotToken = true; setTimeout(() => refreshStages('tantei', true), 300); }
    }));

    setTimeout(guard('tantei:check', () => {
      if (gotToken) return;
      let hooked = 'desconocido';
      try { hooked = unsafeWindow.__obprioHooked ? 'sí' : 'no'; } catch (_) {}
      BUG.warn('tantei', 'No se capturó el token en 20 s (haz una búsqueda en Tantei para forzarlo)', `interceptor=${hooked}`);
    }), 20000);

    onReady(guard('tantei:ui', () => {
      GM_addStyle(TOAST_CSS + `
        #obprio-chip { position:fixed; left:12px; bottom:12px; z-index:99998; display:flex; align-items:center; gap:8px;
          background:linear-gradient(135deg,#131a22,#232f3e); color:#fff; padding:6px 12px; border-radius:18px;
          font:600 11.5px 'Segoe UI',Roboto,Arial,sans-serif; cursor:pointer; box-shadow:0 4px 14px rgba(0,0,0,.25); }
        #obprio-chip .dot { width:8px; height:8px; border-radius:50%; background:#22c55e; box-shadow:0 0 0 3px rgba(34,197,94,.25); }
        #obprio-chip.wait .dot { background:#f59e0b; box-shadow:0 0 0 3px rgba(245,158,11,.25); }
        #obprio-chip.err .dot { background:#ef4444; box-shadow:0 0 0 3px rgba(239,68,68,.25); }
        #obprio-chip .clk { color:#ff9900; font-family:Consolas,monospace; }
      `);
      const chip = document.createElement('div');
      chip.id = 'obprio-chip';
      chip.title = 'OB-PRIO · clic para copiar el reporte de errores';
      document.body.appendChild(chip);
      const upd = guard('tantei:chip', () => {
        const tk = GM_getValue(K.token, null);
        const st = GM_getValue(K.stages, null);
        const n = BUG.issues();
        const ok = tk && tk.token && !tk.invalid;
        chip.innerHTML = `<span class="dot"></span>OB-PRIO · ${ok ? 'token ✓' : 'esperando token'} · Stages <span class="clk">${st ? fmtHM(new Date(st.updated)) : '—'}</span> · 🐞 ${n}`;
        chip.classList.toggle('wait', !ok);
        chip.classList.toggle('err', n > 0);
      });
      chip.addEventListener('click', guard('tantei:copy', copyReport));
      BUG.onChange = upd;
      if (typeof GM_addValueChangeListener === 'function') GM_addValueChangeListener(K.stages, upd);
      setInterval(upd, 5000);
      setInterval(() => { refreshStages('tantei', false).then(upd); }, 60000);
      upd();
    }));
  }

  /* =====================================================================
   *  MODO OUTBOUND DOCK
   * ===================================================================== */
  const CLS = ['sspcpt-over', 'sspcpt-red', 'sspcpt-yellow', 'sspcpt-green', 'sspcpt-rlb', 'sspcpt-done', 'sspcpt-sdt'];
  const DEF_PREFS = { sortOn: true, doneMode: 'bottom', min: false, pos: null, tab: 'ctl', showAll: true, bgReloadMin: 0, depOn: true, depShift: null, stgMin: CONFIG.STAGES_DEFAULT_MIN,
                      stgSort: 'dest', stgOnlyLoads: false, stgAdd: {}, stgDel: {}, limitMode: 'site', limitVer: 2, depOnlyLate: true, siteByStatus: true };
  const DEF_ALERTS = { on: true, sound: true, desk: true, title: true, over: true, red: true, rlb: true,
                       stgErr: true, cross: true, overRepeatMin: 10, rlbMin: 180 };
  const P = Object.assign({}, DEF_PREFS, GM_getValue(K.prefs, {}) || {});
  P.alerts = Object.assign({}, DEF_ALERTS, P.alerts || {});
  P.snoozeUntil = P.snoozeUntil || 0;
  delete P.side;
  const savePrefs = () => GM_setValue(K.prefs, P);
  if ((P.limitVer || 0) < 2) {            // v2.7 → v2.8: el modo "más temprano" pasa a "SDT solo con caja en sitio"
    if (P.limitMode !== 'cpt') P.limitMode = 'site';
    P.limitVer = 2;
    savePrefs();
  }
  const LIMIT_NAMES = { site: 'SDT solo con caja en sitio', early: 'siempre el más temprano (CPT o SDT)', cpt: 'Solo CPT' };
  const S = { observer: null, timer: null, panel: null, busyUntil: 0, busyTimer: null, res: null,
              destInfo: {}, miss: { table: 0, dest: 0 }, lenTried: {}, justDragged: false,
              rowById: new Map(), alertInit: false, unacked: [], history: [], audio: null, baseTitle: '',
              // multi-nodo
              tabId: (() => {
                try {
                  let t = sessionStorage.getItem('obprio_tab');
                  if (!t) { t = Math.random().toString(36).slice(2, 10); sessionStorage.setItem('obprio_tab', t); }
                  return t;
                } catch (_) { return Math.random().toString(36).slice(2, 10); }
              })(),
              node: null, nodeSrc: '', remote: null, multi: 0, localVrids: new Set(), lastUnits: null,
              snapSig: '', snapAt: 0, lastFeedT: 0, net: [], depSeen: new Map(),
              stgQ: '', stgHtml: '', noteEdit: null, nodeOk: false, netNode: null, prevTotal: 0, dwLast: new Map(), dwWarn: 0,
              reloadAt: Date.now(), hiddenSince: document.hidden ? Date.now() : 0 };

  // Firefox copia sessionStorage al duplicar una pestaña → dos pestañas con el mismo id. Se detecta y se cambia.
  function ensureUniqueTab() {
    if (typeof BroadcastChannel === 'undefined') return;
    try {
      const bc = new BroadcastChannel('obprio_tabs');
      const nonce = Math.random().toString(36).slice(2);
      bc.onmessage = ev => {
        const m = ev.data || {};
        if (m.q === 'id?' && m.id === S.tabId && m.nonce !== nonce) bc.postMessage({ a: 'dup', id: m.id, nonce: m.nonce });
        if (m.a === 'dup' && m.nonce === nonce) {
          S.tabId = Math.random().toString(36).slice(2, 10);
          try { sessionStorage.setItem('obprio_tab', S.tabId); } catch (_) {}
          S.snapSig = '';
          BUG.info('cross', 'Pestaña duplicada detectada: se asignó un id nuevo');
        }
      };
      bc.postMessage({ q: 'id?', id: S.tabId, nonce });
    } catch (e) { BUG.warn('cross', 'No se pudo verificar el id de la pestaña', e.message); }
  }

  function urgency(min) {
    if (min === null) return null;
    if (min < 0) return 'over';
    if (min < CONFIG.RED_MAX) return 'red';
    if (min < CONFIG.YELLOW_MAX) return 'yellow';
    return 'green';
  }

  // Límite de carga = CPT, salvo que el SDT sea distinto y más temprano (modo 'early').
  // ¿La caja está en el sitio? SSP lo marca con ✓ junto al número de caja (columna Trailer).
  // true = ✓ detectado · false = sin ✓ · null = no hay columna Trailer
  // Marcas posibles: ✓ ✔ ☑ ✅ 🗸 🗹 y √ (raíz cuadrada, la usan algunas páginas antiguas como "palomita")
  const ONSITE_TXT = /[\u2713\u2714\u2611\u2705\u221A\u{1F5F8}\u{1F5F9}]/u;
  const ONSITE_ATTR = /check|arriv|on ?-?site|in ?-?yard|checked.?in|en sitio|lleg|present|glyphicon-ok\b|icon-ok\b|\btick\b|\bok\b|success/i;
  const ONSITE_NOT = /uncheck|not.?arriv|no.?lleg|pending|pendiente|missing|times|remove|cross|close|warn|error|danger|fail/i;
  const SKIP_OWN = '.sspcpt-badge, .sspcpt-stg';

  function attrText(e) {
    const out = [];
    try { for (const a of e.attributes || []) if (a.name !== 'style' && a.name !== 'data-agent-id') out.push(a.value); } catch (_) {}
    if (e.tagName && /^(svg|use|title)$/i.test(e.tagName)) out.push(e.textContent || '');
    return out.join(' ');
  }

  function cssMark(e) {   // marcas dibujadas con CSS (solo existen en el elemento real, no en una copia)
    try {
      const out = [];
      for (const ps of ['::before', '::after']) {
        const v = getComputedStyle(e, ps).content;
        if (v && v !== 'none' && v !== 'normal' && v !== '""') out.push(v);
      }
      const bg = getComputedStyle(e).backgroundImage;
      if (bg && bg !== 'none') out.push(bg);
      return out.join(' ');
    } catch (_) { return ''; }
  }

  // true = caja en sitio · false = sin marca · null = no hay columna Trailer
  function trailerOnSite(cell) {
    if (!cell) return null;
    const k = cell.cloneNode(true);
    k.querySelectorAll(SKIP_OWN).forEach(e => e.remove());
    if (ONSITE_TXT.test(k.textContent || '')) return true;
    const els = [cell].concat([...cell.querySelectorAll('*')].filter(e => !e.closest(SKIP_OWN)));
    for (const e of els) {
      const at = attrText(e);
      if (at && !ONSITE_NOT.test(at) && (ONSITE_ATTR.test(at) || ONSITE_TXT.test(at))) return true;
      const cm = cssMark(e);
      if (cm && !ONSITE_NOT.test(cm) && (ONSITE_TXT.test(cm) || /\\2713|\\2714|\\221a|\\e013|\\f00c|check|tick/i.test(cm))) return true;
    }
    return false;
  }

  // Diagnóstico para el reporte 🐞
  function trailerDiag(cell) {
    const k = cell.cloneNode(true);
    k.querySelectorAll(SKIP_OWN).forEach(e => e.remove());
    const chars = [...new Set([...(k.textContent || '')].filter(ch => ch.codePointAt(0) > 127))]
      .map(ch => `${ch} U+${ch.codePointAt(0).toString(16).toUpperCase().padStart(4, '0')}`);
    const css = [cell].concat([...cell.querySelectorAll('*')].filter(e => !e.closest(SKIP_OWN)))
      .map(e => { const m = cssMark(e); return m ? `${(e.tagName || '').toLowerCase()}.${String(e.className || '').trim().replace(/\s+/g, '.')}→${m}` : ''; })
      .filter(Boolean);
    return `HTML: ${k.outerHTML.replace(/\s+/g, ' ').trim().slice(0, 400)}` +
      ` | caracteres: ${chars.join(', ') || 'ninguno'} | CSS: ${css.join(' ; ').slice(0, 200) || 'nada'}`;
  }

  // Límite de carga. Modo 'site': SDT solo si es más temprano Y la caja está en el sitio.
  function loadLimit(cpt, sdt, onSite) {
    const diff = !!(cpt && sdt && Math.abs(sdt - cpt) > CONFIG.SDT_DIFF_MIN * 60000);
    const earlier = diff && sdt < cpt;
    const mode = P.limitMode;
    const useSdt = earlier && (mode === 'early' || (mode === 'site' && onSite === true));
    const wait = earlier && mode === 'site' && onSite !== true;   // manda el CPT hasta que llegue la caja
    if (useSdt) return { t: sdt, src: 'SDT', diff, wait: false };
    if (cpt) return { t: cpt, src: 'CPT', diff, wait };
    if (mode !== 'cpt' && sdt) return { t: sdt, src: 'SDT', diff: false, wait: false };   // sin CPT legible
    return { t: null, src: null, diff: false, wait: false };
  }

  const bySdtNow = lim => lim.src === 'SDT' && lim.diff;

  function isMainRow(tr, idx) {
    const need = Math.max(idx.cpt, idx.dest, idx.status);
    if (tr.cells.length <= need) return false;
    for (const c of tr.cells) if (c.colSpan > 3) return false;
    return true;
  }

  function addBadge(cell, text, cls, title) {
    if (!cell) return;
    const b = document.createElement('span');
    b.className = 'sspcpt-badge ' + (cls || '');
    b.textContent = text;
    b.title = title || 'Tiempo restante al CPT (h:mm) según la hora de este equipo';
    cell.appendChild(b);
  }

  function stageChips(key, st) {
    const nodes = CONFIG.SITES.filter(n => destList(n).includes(key));
    if (!nodes.length) return null;
    const w = document.createElement('span');
    w.className = 'sspcpt-stg';
    const age = st ? ageMin(st.updated) : null;
    if (age !== null && age > stgStaleMin()) w.classList.add('stale');
    nodes.forEach(n => {
      const v = st && st.byNode && st.byNode[n] ? st.byNode[n][key] : undefined;
      const more = st && st.more && st.more[n] && st.more[n][key];
      const a = document.createElement('a');
      a.className = `sspcpt-chip n-${n}` + (v ? '' : ' zero');
      a.textContent = `${n} ${v === undefined ? '?' : v}${more ? '+' : ''}`;
      a.href = tanteiUrl(n, key);
      a.target = '_blank';
      a.rel = 'noopener';
      a.title = v === undefined
        ? `Sin datos de STG-${key} en ${n}`
        : `STG-${key} en ${n}: ${v}${more ? '+' : ''} pallets · act. hace ${age} min (${st.source})`;
      a.addEventListener('click', e => e.stopPropagation());
      w.appendChild(a);
    });
    return w;
  }

  function sortBody(body, groups) {
    const rank = g => (g.done && P.doneMode === 'bottom') ? 1e12 + (g.min === null ? 0 : g.min)
                    : (g.min === null ? 1e11 : g.min);
    const sorted = [...groups].sort((a, b) => rank(a) - rank(b));
    if (sorted.every((g, i) => g === groups[i])) return;
    const frag = document.createDocumentFragment();
    sorted.forEach(g => g.rows.forEach(r => frag.appendChild(r)));
    body.appendChild(frag);
  }

  // Selecciona el máximo de filas por página (la tabla tiene paginación)
  function ensureAllRows() {
    if (!P.showAll) return;
    document.querySelectorAll('.dataTables_length select, select[name$="_length"]').forEach(sel => {
      const opts = [...sel.options];
      if (!opts.length) return;
      const best = opts.find(o => o.value === '-1') ||
                   opts.reduce((a, b) => ((parseInt(b.value, 10) || 0) > (parseInt(a.value, 10) || 0) ? b : a));
      if (sel.value === best.value) return;
      const key = sel.name || sel.id || 'len';
      const tried = S.lenTried[key];
      if (tried && Date.now() - tried < 60000) return;     // evita bucles si la página lo regresa
      S.lenTried[key] = Date.now();
      sel.value = best.value;
      sel.dispatchEvent(new Event('change', { bubbles: true }));
      BUG.info('ob:showAll', `Filas por página → ${best.text.trim()}`);
    });
  }

  /* ---------- Multi-nodo (TLC1 ⇄ QYY7) ---------- */
  const snapKey = n => K.snap + n;
  const getNodeOv = () => { try { return sessionStorage.getItem('obprio_node') || 'auto'; } catch (_) { return 'auto'; } };
  const otherNodes = () => (S.node ? CONFIG.SITES.filter(n => n !== S.node) : []);

  // Nodo de esta pestaña: manual > origen de Sort/Route (WTMPUTLC1->HMO3) > nodeId de las peticiones de SSP
  // > nodo anterior confiable > selector / texto (solo como pista; no se publica con esas fuentes)
  function detectNode(table, idx) {
    const ov = getNodeOv();
    if (ov !== 'auto' && CONFIG.SITES.includes(ov)) return { node: ov, src: 'manual', ok: true };
    const votes = {};
    CONFIG.SITES.forEach(n => { votes[n] = 0; });
    if (idx.dest >= 0) {
      for (const body of table.tBodies) {
        for (const tr of body.rows) {
          const origin = rawText(tr.cells[idx.dest]).toUpperCase().split(/\s*(?:->|→|=>)\s*/)[0];
          CONFIG.SITES.forEach(n => { if (origin.includes(n)) votes[n]++; });
        }
      }
    }
    const best = CONFIG.SITES.slice().sort((a, b) => votes[b] - votes[a])[0];
    if (best && votes[best] > 0) return { node: best, src: 'Sort/Route', ok: true };
    if (S.netNode) return { node: S.netNode, src: 'petición SSP', ok: true };
    if (S.node && S.nodeOk) return { node: S.node, src: S.nodeSrc, ok: true };   // tabla vacía o cargando: conservar
    const sel = [...document.querySelectorAll('select')]
      .map(x => ((x.options && x.options[x.selectedIndex]) || {}).text || x.value || '').join(' ').toUpperCase();
    const h1 = CONFIG.SITES.find(n => sel.includes(n));
    if (h1) return { node: h1, src: 'selector (sin confirmar)', ok: false };
    const head = ((document.title || '') + ' ' + ((document.body && document.body.innerText) || '').slice(0, 2000)).toUpperCase();
    const h2 = CONFIG.SITES.find(n => head.includes(n));
    if (h2) return { node: h2, src: 'texto de la página (sin confirmar)', ok: false };
    return { node: null, src: 'no detectado', ok: false };
  }

  // Datos del otro nodo publicados por la otra pestaña (solo si son recientes)
  function readRemote() {
    for (const n of otherNodes()) {
      const s = GM_getValue(snapKey(n), null);
      if (s && s.ok && Array.isArray(s.units) && Date.now() - s.updated < CONFIG.CROSS_STALE_MIN * 60000) return s;
    }
    return null;
  }

  function otherTabVisible() {
    return otherNodes().some(n => {
      const s = GM_getValue(snapKey(n), null);
      return s && s.visible && s.tab !== S.tabId && Date.now() - s.updated < 120000;
    });
  }

  // Publica las cargas de esta pestaña. Solo escribe si cambiaron (o cada minuto) para no generar bucles entre pestañas.
  function publishSnapshot(units, force) {
    if (!S.node || !S.nodeOk || !units) return;   // nunca publicar con un nodo adivinado
    const sig = JSON.stringify(units);
    const now = Date.now();
    if (!force && sig === S.snapSig && now - S.snapAt < CONFIG.SNAP_HEARTBEAT_MS) return;
    const prev = GM_getValue(snapKey(S.node), null);
    if (prev && prev.tab !== S.tabId && now - prev.updated < 90000) {
      logOnce('dup-node', 'warn', 'cross:snap',
        `Otra pestaña también muestra ${S.node}. Si cambiaste el nodo en una pestaña y la otra cambió sola, SSP no permite un nodo distinto por pestaña`);
    }
    S.snapSig = sig;
    S.snapAt = now;
    GM_setValue(snapKey(S.node), { node: S.node, tab: S.tabId, updated: now, visible: !document.hidden, ok: 1, units });
  }

  function applyOB() {
    if (S.observer) S.observer.disconnect();
    try {
      ensureAllRows();
      const found = findTable(CONFIG.HEADERS, ['cpt']);
      if (!found) {
        S.res = null;
        if (++S.miss.table === 3) BUG.warn('ob:findTable', 'No se encontró tabla con columna CPT');
        updatePanel();
        return;
      }
      S.miss.table = 0;
      const { table, idx } = found;
      const now = new Date();
      const st = GM_getValue(K.stages, null);
      const counts = { over: 0, red: 0, yellow: 0, green: 0, rlb: 0, done: 0, nocpt: 0, sdt: 0, sdtOn: 0, sdtWait: 0 };
      let siteRows = 0, siteYes = 0, siteByStatusN = 0;
      const destInfo = {};
      let total = 0, unparsed = 0, sample = '', multi = 0;
      const paused = Date.now() < S.busyUntil;
      const rowById = new Map(), cands = [], units = [], localVrids = new Set(), deps = [], seenRows = new Map();

      const nd = detectNode(table, idx);
      if (nd.node !== S.node) {
        S.snapSig = '';
        BUG.info('cross', `Nodo de la pestaña: ${nd.node || 'no detectado'} (${nd.src})`);
      }
      S.node = nd.node;
      S.nodeSrc = nd.src;
      S.nodeOk = !!nd.ok;
      const remote = readRemote();
      const remoteByVrid = new Map();
      if (remote) remote.units.forEach(u => { if (u.vrid) remoteByVrid.set(u.vrid, u); });

      for (const body of table.tBodies) {
        const groups = [];
        let cur = null;
        for (const tr of [...body.rows]) {
          if (!isMainRow(tr, idx)) { if (cur) cur.rows.push(tr); continue; }
          tr.classList.remove(...CLS);
          tr.querySelectorAll('.sspcpt-badge, .sspcpt-stg').forEach(e => e.remove());
          tr.querySelectorAll('.sspcpt-sdtcell').forEach(e => { e.classList.remove('sspcpt-sdtcell', 'wait'); e.removeAttribute('title'); });
          const c = tr.cells;
          const cptRaw = rawText(c[idx.cpt]);
          const cpt = parseCPT(cptRaw, now);
          const sdt = idx.sdt >= 0 ? parseCPT(rawText(c[idx.sdt]), now) : null;
          const chk = idx.trailer >= 0 ? trailerOnSite(c[idx.trailer]) : null;
          const byStatus = !!P.siteByStatus && idx.status >= 0 && CONFIG.ONSITE_STATUS_REGEX.test(rawText(c[idx.status]));
          const onSite = chk === true || byStatus ? true : chk;
          const siteHow = chk === true ? '✓ en Trailer' : byStatus ? 'por estado: ' + rawText(c[idx.status]).replace(/\s*since\b.*$/i, '') : '';
          if (idx.trailer >= 0 && rawText(c[idx.trailer])) { siteRows++; if (chk) siteYes++; }
          if (byStatus) siteByStatusN++;
          const lim = loadLimit(cpt, sdt, onSite);
          const done = idx.status >= 0 && CONFIG.DONE_STATUS_REGEX.test(rawText(c[idx.status]));
          const rlb = idx.carrier >= 0 ? isRLB(rawText(c[idx.carrier])) : isRLB('', rawText(tr));
          const min = lim.t ? (lim.t - now) / 60000 : null;
          const bySdt = lim.src === 'SDT';
          const siteTxt = onSite === true ? `caja en sitio (${siteHow})` : onSite === false ? 'caja NO confirmada en sitio' : 'sin columna Trailer';
          const limTitle = lim.diff
            ? `CPT ${fmtHM(cpt)} · SDT ${fmtHM(sdt)} · ${siteTxt}\n→ límite de carga: ${lim.src} ${fmtHM(lim.t)}` +
              (lim.wait ? '\nCambiará al SDT en cuanto la caja esté en el sitio' : '') +
              (P.limitMode === 'cpt' ? ' (modo Solo CPT)' : '')
            : '';
          if (lim.diff && !done) {
            tr.classList.add('sspcpt-sdt');
            counts.sdt++;
            if (bySdtNow(lim)) counts.sdtOn++;
            if (lim.wait) counts.sdtWait++;
            if (c[idx.sdt]) {
              c[idx.sdt].classList.add('sspcpt-sdtcell');
              c[idx.sdt].classList.toggle('wait', !!lim.wait);
              c[idx.sdt].title = limTitle;
            }
          }
          const dkey = idx.dest >= 0 ? destKey(rawText(c[idx.dest])) : '';
          if (cptRaw && !cpt) { unparsed++; if (!sample) sample = cptRaw; }

          const u = urgency(min);
          const cls = done ? 'done' : rlb ? 'rlb' : u;
          if (cls) { tr.classList.add('sspcpt-' + cls); counts[cls]++; } else counts.nocpt++;

          if (done) addBadge(c[idx.cpt], '✔ Completado', 'b-done');
          else if (min !== null) {
            addBadge(c[idx.cpt], (min < 0 ? `VENCIDO ${fmtDiff(min)}` : `⏱ ${fmtDiff(min)}`) + (bySdt ? ' · SDT' : ''),
              'b-' + u + (bySdt ? ' b-bysdt' : ''),
              limTitle || 'Tiempo restante al CPT (h:mm) según la hora de este equipo');
            if (lim.wait) addBadge(c[idx.cpt], `SDT ${fmtHM(sdt)} · sin caja`, 'b-sdtwait', limTitle);
          }
          if (rlb && !done) {
            addBadge(idx.carrier >= 0 ? c[idx.carrier] : c[idx.cpt], 'RLB1 · sin carrier', 'b-rlb',
              'Carga en RLB1: todavía no tiene carrier asignado');
          }

          if (idx.dest >= 0 && c[idx.dest] && !done) {
            const chips = stageChips(dkey, st);
            if (chips) c[idx.dest].appendChild(chips);
            const di = destInfo[dkey] || (destInfo[dkey] = { loads: 0, next: undefined, nextSdt: false, rlb: 0, sdt: 0 });
            di.loads++;
            if (rlb) di.rlb++;
            if (lim.diff) di.sdt++;
            if (min !== null && (di.next === undefined || min < di.next)) { di.next = min; di.nextSdt = bySdt; }
          }
          const vrid = idx.vrid >= 0 ? rawText(c[idx.vrid]) : '';
          if (P.depOn && vrid) {
            const stTxt = idx.status >= 0 ? rawText(c[idx.status]) : '';
            const adtTxt = idx.adt >= 0 ? rawText(c[idx.adt]) : '';
            const adt = adtTxt ? parseCPT(adtTxt, now) : null;
            const car = idx.carrier >= 0 ? rawText(c[idx.carrier]).slice(0, 30) : '';
            const row = { v: vrid, n: S.node || '', d: dkey, rlb, car, cpt: cpt ? cpt.getTime() : null,
                          sdt: sdt ? sdt.getTime() : null, lim: lim.t ? lim.t.getTime() : null, ls: lim.src || '',
                          adt: adt ? adt.getTime() : null, seen: now.getTime() };
            if (CONFIG.DEPARTED_REGEX.test(stTxt)) deps.push(row);                    // si SSP llegara a mostrarlas
            else if (!done) seenRows.set(vrid, Object.assign({ st: stTxt.replace(/\s*since\b.*$/i, '').slice(0, 30) }, row));
          }
          const rowId = vrid || `${idx.dest >= 0 ? rawText(c[idx.dest]) : '?'}|${cptRaw}`;
          rowById.set(rowId, tr);
          if (vrid) localVrids.add(vrid);

          // Multi-picking: el mismo VRID también está en el otro nodo
          const ru = vrid ? remoteByVrid.get(vrid) : null;
          if (ru) {
            multi++;
            const rt = ru.lim != null ? ru.lim : ru.cpt;
            const rmin = rt != null ? (rt - now.getTime()) / 60000 : null;
            addBadge(c[idx.vrid], `⇄ MULTI · ${remote.node}${ru.done ? ' ✔' : rmin !== null ? ' ⏱ ' + fmtDiff(rmin) : ''}`, 'b-multi',
              `Multi-picking: esta unidad también recoge en ${remote.node}\nEstado en ${remote.node}: ${ru.st || 'sin estado'}`);
          }

          units.push({ id: rowId, vrid, dest: dkey, cpt: cpt ? cpt.getTime() : null, done, rlb,
                       lim: lim.t ? lim.t.getTime() : null, ls: lim.src || '',
                       st: idx.status >= 0 ? rawText(c[idx.status]).replace(/\s*since\b.*$/i, '').slice(0, 40) : '' });
          if (!done && min !== null) {
            cands.push({ id: rowId, vrid, dest: dkey, min, rlb, cpt, lim: lim.t, ls: lim.src, node: S.node, multi: !!ru });
          }
          cur = { tr, rows: [tr], min, done };
          groups.push(cur);
          total++;
        }
        if (P.sortOn && !paused) sortBody(body, groups);
      }

      // Unidades del otro nodo que se van a quemar
      if (remote && P.alerts.cross) {
        const nowMs = now.getTime();
        remote.units.forEach(ru => {
          const rt = ru.lim != null ? ru.lim : ru.cpt;
          if (ru.done || rt == null) return;
          const isMulti = !!(ru.vrid && localVrids.has(ru.vrid));
          cands.push({ id: ru.id, vrid: ru.vrid, dest: ru.dest, min: (rt - nowMs) / 60000, rlb: ru.rlb,
                       cpt: ru.cpt != null ? new Date(ru.cpt) : new Date(rt), lim: new Date(rt), ls: ru.ls || 'CPT', node: remote.node, remote: true, multi: isMulti, localId: isMulti ? ru.vrid : null });
        });
      }

      if (unparsed) logOnce('cpt-parse', 'warn', 'ob:parseCPT', `${unparsed} CPT no se pudieron leer`, `Ejemplo: "${sample}"`);
      if (idx.dest < 0) { if (++S.miss.dest === 3) BUG.warn('ob:findTable', 'No se encontró columna de destino (Sort/Route)'); }
      else S.miss.dest = 0;
      // Avisos solo si faltan en 3 lecturas seguidas (al cargar, la primera tabla encontrada puede no ser la principal)
      S.miss.adt = idx.adt < 0 ? (S.miss.adt || 0) + 1 : 0;
      S.miss.car = idx.carrier < 0 ? (S.miss.car || 0) + 1 : 0;
      S.miss.node = !S.nodeOk ? (S.miss.node || 0) + 1 : 0;
      S.miss.trl = P.limitMode === 'site' && idx.trailer < 0 ? (S.miss.trl || 0) + 1 : 0;
      const noChk = P.limitMode === 'site' && idx.trailer >= 0 && siteRows >= 5 && !siteYes && !siteByStatusN;
      if (!noChk) S.chkSince = 0; else if (!S.chkSince) S.chkSince = Date.now();
      const chkWarn = noChk && Date.now() - S.chkSince > 3 * 60000 && !S.chkWarned;
      if (chkWarn) S.chkWarned = true;
      if (!noChk) S.chkWarned = false;
      if (S.miss.trl === 3) BUG.warn('limit', 'Sin columna Trailer: no se puede confirmar la caja en sitio, manda el CPT');
      if (chkWarn) BUG.warn('limit', `En 3 min no detecté ✓ en ninguna de ${siteRows} cajas. Si alguna sí está en el sitio, mándame el reporte 🐞 (pestaña 🐞 Log → 📋 Copiar reporte)`);
      S.site = { col: idx.trailer >= 0, rows: siteRows, yes: siteYes, st: siteByStatusN };
      if (P.depOn && S.miss.adt === 3) BUG.warn('dep', 'Sin columna ADT: la hora de salida se toma de cuando la unidad deja de verse');
      if (S.miss.car === 3) BUG.warn('ob:findTable', 'Sin columna Carrier: RLB1 se detecta por texto de la fila');
      if (S.miss.node === 3) BUG.warn('cross', `No se confirmó si esta pestaña es TLC1 o QYY7 (pista: ${S.node || 'ninguna'}): elígelo en ⚙ Control`);
      const lenSel = document.querySelector('.dataTables_length select, select[name$="_length"]');
      const paged = !!(lenSel && parseInt(lenSel.value, 10) > 0 && total >= parseInt(lenSel.value, 10));
      const dropped = S.prevTotal >= 6 && total < S.prevTotal * 0.5;
      guard('dep:watch', watchDepartures)(seenRows, { ok: S.nodeOk && total > 0 && !paged && !dropped, paged, dropped, total });
      S.prevTotal = total;
      S.res = { counts, found, total, paused };
      S.destInfo = destInfo;
      S.rowById = rowById;
      S.remote = remote;
      S.multi = multi;
      S.localVrids = localVrids;
      S.lastUnits = units;
      guard('dep:record', recordDepartures)(deps);
      guard('alert:check', checkAlerts)(cands);     // primero las alertas (registro compartido)…
      guard('cross:publish', publishSnapshot)(units, false);   // …después se publica para la otra pestaña
      updatePanel();
    } catch (e) {
      BUG.error('ob:apply', e);
    } finally {
      if (S.observer) S.observer.observe(document.body, { childList: true, subtree: true });
    }
  }

  function schedule() {
    clearTimeout(S.timer);
    S.timer = setTimeout(guard('ob:schedule', applyOB), 400);
  }

  function diagOB() {
    const out = [];
    out.push(`Tablas en la página: ${document.querySelectorAll('table').length}`);
    const f = findTable(CONFIG.HEADERS, ['cpt']);
    if (!f) {
      out.push('Tabla con CPT: NO encontrada. Encabezados de las primeras tablas:');
      [...document.querySelectorAll('table')].slice(0, 5).forEach((t, i) =>
        out.push(`  T${i}: ${headerTexts(t).map(s => s.trim()).filter(Boolean).slice(0, 15).join(' | ') || '(sin encabezados)'}`));
      return out;
    }
    out.push(`Encabezados: ${f.hs.map((h, i) => `${i}:${h.trim()}`).join(' | ')}`);
    out.push(`Columnas → cpt:${f.idx.cpt} sdt:${f.idx.sdt} dest:${f.idx.dest} status:${f.idx.status} vrid:${f.idx.vrid} carrier:${f.idx.carrier} adt:${f.idx.adt}`);
    out.push(`Límite de carga: ${LIMIT_NAMES[P.limitMode] || P.limitMode} · SDT ≠ CPT: ${S.res ? S.res.counts.sdt : '-'}` +
      ` (${S.res ? S.res.counts.sdtOn : '-'} manda SDT, ${S.res ? S.res.counts.sdtWait : '-'} esperan caja)` +
      ` · columna Trailer: ${f.idx.trailer >= 0 ? f.idx.trailer : 'NO'} · cajas con ✓: ${S.site ? `${S.site.yes} de ${S.site.rows}` : '-'} · en sitio por estado: ${S.site ? S.site.st : '-'}` +
      ` (${P.siteByStatus ? 'ON' : 'OFF'})`);
    const rows = [...f.table.tBodies].reduce((a, b) => a.concat([...b.rows]), []);
    const mains = rows.filter(r => isMainRow(r, f.idx));
    const len = document.querySelector('.dataTables_length select, select[name$="_length"]');
    out.push(`Filas: ${rows.length} · cargas: ${mains.length} · selector filas/página: ${len ? `${len.value} de [${[...len.options].map(o => o.value).join(',')}]` : 'no encontrado'}`);
    if (S.res) out.push(`Conteo → ${JSON.stringify(S.res.counts)}`);
    const now = new Date();
    mains.slice(0, 3).forEach((r, i) => {
      const c = r.cells;
      const cr = rawText(c[f.idx.cpt]);
      const p = parseCPT(cr, now);
      const car = f.idx.carrier >= 0 ? rawText(c[f.idx.carrier]) : '-';
      const sr = f.idx.sdt >= 0 ? rawText(c[f.idx.sdt]) : '';
      const trc = f.idx.trailer >= 0 ? c[f.idx.trailer] : null;
      const osChk = trailerOnSite(trc);
      const osSt = !!P.siteByStatus && f.idx.status >= 0 && CONFIG.ONSITE_STATUS_REGEX.test(rawText(c[f.idx.status]));
      const os = osChk === true || osSt ? true : osChk;
      const lm = loadLimit(p, sr ? parseCPT(sr, now) : null, os);
      out.push(`  Carga ${i + 1}: VRID="${f.idx.vrid >= 0 ? rawText(c[f.idx.vrid]) : '-'}" · CPT="${cr}" → ${p ? fmtDate(p) + ' ' + fmtHM(p) : 'NO LEÍDO'} · SDT="${sr || '-'}" → límite ${lm.t ? lm.src + ' ' + fmtHM(lm.t) : '-'}${lm.diff ? ' (≠)' : ''}${lm.wait ? ' (espera caja)' : ''} · Trailer="${trc ? rawText(trc) : '-'}" → ${osChk === true ? '✓ en sitio' : osSt ? 'en sitio por estado' : os === false ? 'sin ✓' : '-'} · Dest="${f.idx.dest >= 0 ? rawText(c[f.idx.dest]) : '-'}" → ${f.idx.dest >= 0 ? destKey(rawText(c[f.idx.dest])) : '-'} · Carrier="${car}" → ${isRLB(car) ? 'RLB1' : 'OK'} · Status="${f.idx.status >= 0 ? rawText(c[f.idx.status]) : '-'}"`);
    });
    const diffs = mains.map(r => {
      const c = r.cells, cp = parseCPT(rawText(c[f.idx.cpt]), now);
      const sd = f.idx.sdt >= 0 ? parseCPT(rawText(c[f.idx.sdt]), now) : null;
      const os0 = trailerOnSite(f.idx.trailer >= 0 ? c[f.idx.trailer] : null);
      const os = os0 === true || (P.siteByStatus && f.idx.status >= 0 && CONFIG.ONSITE_STATUS_REGEX.test(rawText(c[f.idx.status]))) ? true : os0;
      const lm = loadLimit(cp, sd, os);
      return lm.diff ? `${f.idx.vrid >= 0 ? rawText(c[f.idx.vrid]) : '?'} CPT ${fmtHM(cp)} SDT ${fmtHM(sd)} caja ${os === true ? '✓' : os === false ? 'no' : '?'} → ${lm.src}` : null;
    }).filter(Boolean);
    if (diffs.length) out.push(`  SDT ≠ CPT (${diffs.length}): ${diffs.slice(0, 5).join(' · ')}${diffs.length > 5 ? ' …' : ''}`);
    if (f.idx.trailer >= 0) {
      const withT = mains.map(r => r.cells[f.idx.trailer]).filter(cl => cl && rawText(cl));
      const yes = withT.find(cl => trailerOnSite(cl) === true);
      const no = withT.find(cl => trailerOnSite(cl) === false);
      out.push(`  Cajas con ✓ detectado: ${withT.filter(cl => trailerOnSite(cl) === true).length} de ${withT.length}`);
      out.push(`  Celda Trailer con ✓: ${yes ? trailerDiag(yes) : '(ninguna)'}`);
      out.push(`  Celda Trailer sin ✓: ${no ? trailerDiag(no) : '(ninguna)'}`);
      // Celdas de unidades con SDT ≠ CPT (las que importan para esta regla)
      mains.filter(r => {
        const cp = parseCPT(rawText(r.cells[f.idx.cpt]), now);
        const sd = f.idx.sdt >= 0 ? parseCPT(rawText(r.cells[f.idx.sdt]), now) : null;
        return loadLimit(cp, sd, null).diff;
      }).slice(0, 2).forEach(r => out.push(`  SDT≠CPT ${f.idx.vrid >= 0 ? rawText(r.cells[f.idx.vrid]) : '?'} → ${trailerDiag(r.cells[f.idx.trailer])}`));
    }
    out.push(`Preferencias: ${JSON.stringify(P)}`);
    return out;
  }

  /* =====================================================================
   *  ALERTAS
   * ===================================================================== */
  const AL_TYPES = {
    over: { icon: '🚨', beeps: [[1046, 0.12], [1046, 0.12], [1046, 0.12]] },
    red:  { icon: '🔴', beeps: [[880, 0.15], [880, 0.15]] },
    rlb:  { icon: '⚫', beeps: [[440, 0.28]] },
    sum:  { icon: '🔔', beeps: [[880, 0.12], [1046, 0.12]] },
    sys:  { icon: '⚠️', beeps: [[520, 0.2]] },
    upd:  { icon: '⬆️', beeps: [[660, 0.12], [880, 0.12], [1046, 0.16]] },
  };
  const alertLog = () => { const o = GM_getValue(K.alerts, {}); return o && typeof o === 'object' ? o : {}; };
  const snoozed = () => !!P.snoozeUntil && Date.now() < P.snoozeUntil;

  function audioCtx() {
    try {
      if (!S.audio) {
        const AC = window.AudioContext || window.webkitAudioContext;
        if (!AC) return null;
        S.audio = new AC();
      }
      return S.audio;
    } catch (e) { logOnce('audio-ctx', 'warn', 'alert:audio', 'No se pudo iniciar el audio', e.message); return null; }
  }

  function beep(type) {
    const ctx = audioCtx();
    if (!ctx) return;
    if (ctx.state === 'suspended') {
      ctx.resume().catch(() => {});
      logOnce('audio-susp', 'warn', 'alert:audio', 'El navegador bloqueó el sonido hasta que hagas clic en la página (una vez basta)');
    }
    let t = ctx.currentTime + 0.02;
    (AL_TYPES[type] || AL_TYPES.sys).beeps.forEach(([f, d]) => {
      const o = ctx.createOscillator();
      const g = ctx.createGain();
      o.type = 'sine';
      o.frequency.value = f;
      g.gain.setValueAtTime(0.0001, t);
      g.gain.exponentialRampToValueAtTime(0.35, t + 0.01);
      g.gain.exponentialRampToValueAtTime(0.0001, t + d);
      o.connect(g);
      g.connect(ctx.destination);
      o.start(t);
      o.stop(t + d + 0.02);
      t += d + 0.08;
    });
  }

  function desktop(title, text, onClick) {
    const click = () => { try { window.focus(); } catch (_) {} if (onClick) onClick(); };
    try {
      if (typeof GM_notification === 'function') {
        GM_notification({ title, text, timeout: 15000, silent: !!P.alerts.sound, onclick: click });
        return;
      }
    } catch (e) { logOnce('gm-notif', 'warn', 'alert:desktop', 'GM_notification falló', e.message); }
    try {
      if (!('Notification' in window)) return;
      if (Notification.permission === 'granted') {
        const n = new Notification(title, { body: text });
        n.onclick = () => { click(); n.close(); };
      } else if (Notification.permission !== 'denied') {
        Notification.requestPermission();
      }
    } catch (e) { logOnce('notif', 'warn', 'alert:desktop', 'Notificación de escritorio no disponible', e.message); }
  }

  const ntag = a => (a.node && a.node !== S.node ? `<span class="obp-ntag">🔁 ${esc(a.node)}</span>` : '');

  function bannerBox() {
    let b = document.getElementById('obp-alerts');
    if (!b) { b = document.createElement('div'); b.id = 'obp-alerts'; document.body.appendChild(b); }
    return b;
  }

  function renderBanner() {
    const b = bannerBox();
    const items = S.unacked.slice(-4).reverse();
    if (!items.length) { b.innerHTML = ''; return; }
    b.innerHTML = items.map(a => `
      <div class="obp-al t-${a.type}">
        <div class="obp-al-i">${AL_TYPES[a.type].icon}</div>
        <div class="obp-al-x"><b>${ntag(a)}${esc(a.title)}</b><span>${esc(a.text)}</span></div>
        ${a.rowId ? `<button data-al="ver" data-key="${esc(a.key)}">Ver</button>` : ''}
        <button data-al="ok" data-key="${esc(a.key)}" title="Enterado">✓</button>
      </div>`).join('') +
      (S.unacked.length > 1 ? `<div class="obp-al-all"><button data-al="all">✓ Enterado de todo (${S.unacked.length})</button></div>` : '');
  }

  function renderBell() {
    const b = S.panel && S.panel.querySelector('#obp-bellbtn');
    if (!b) return;
    const n = S.unacked.length;
    b.textContent = snoozed() ? '🔕' : `🔔${n ? ' ' + n : ''}`;
    b.classList.toggle('has', n > 0);
    S.panel.classList.toggle('alert', n > 0 || !!(S.res && S.res.counts.over));
  }

  function renderAlerts() {
    if (!S.panel) return;
    const sn = S.panel.querySelector('[data-a="snooze"]');
    if (sn) sn.textContent = snoozed() ? `🔔 Reactivar (silencio hasta ${fmtHM(new Date(P.snoozeUntil))})` : '🔕 Silenciar 15 min';
    const box = S.panel.querySelector('#obp-alhist');
    if (!box || P.tab !== 'al' || P.min) return;
    box.innerHTML = S.history.length
      ? S.history.map(a => `<div class="h t-${a.type}"${a.rowId ? ` data-a="aljump" data-id="${esc(a.rowId)}" title="Ir a la carga"` : ''}>` +
          `<span>${fmtHM(new Date(a.t))}</span> ${AL_TYPES[a.type].icon} <b>${ntag(a)}${esc(a.title)}</b><br><small>${esc(a.text)}</small></div>`).join('')
      : '<div class="obp-sub">Sin alertas en esta sesión.</div>';
  }

  function jumpRow(tr) {
    S.busyUntil = Date.now() + CONFIG.USER_PAUSE_MS;
    tr.scrollIntoView({ block: 'center', behavior: 'smooth' });
    tr.classList.remove('obp-flash');
    void tr.offsetWidth;
    tr.classList.add('obp-flash');
    setTimeout(() => tr.classList.remove('obp-flash'), 2300);
  }

  function jumpToId(id) {
    if (!id) return;
    let tr = S.rowById.get(id);
    if (!tr || !tr.isConnected) { applyOB(); tr = S.rowById.get(id); }
    if (!tr || !tr.isConnected) { toast('Esa carga ya no está en la tabla'); return; }
    jumpRow(tr);
  }

  // list = alertas para el aviso · hist = extra solo para el historial · feed = recibida de la otra pestaña
  function raise(list, hist, feed) {
    const all = list.concat(hist || []);
    if (!all.length) return;
    const now = Date.now();
    all.forEach(a => { if (!a.t) a.t = now; });
    const keys = new Set(all.map(a => a.key));
    S.history = all.concat(S.history.filter(h => !keys.has(h.key))).slice(0, 40);
    list.forEach(a => { S.unacked = S.unacked.filter(x => x.key !== a.key); S.unacked.push(a); });
    while (S.unacked.length > 20) S.unacked.shift();
    renderBanner();
    renderBell();
    renderAlerts();

    let sound = !!P.alerts.sound && !snoozed();
    if (feed) {
      // Solo suena aquí si la pestaña que la generó está oculta y delegó el sonido
      sound = sound && !!feed.delegated && !document.hidden;
    } else {
      let delegated = false;
      if (sound && document.hidden && otherTabVisible()) { delegated = true; sound = false; }
      try { GM_setValue(K.feed, { from: S.tabId, t: now, delegated, list, hist: hist || [] }); }
      catch (e) { BUG.error('alert:feed', e); }
    }
    if (snoozed()) return;
    const top = ['over', 'red', 'rlb', 'sys', 'upd'].find(t => all.some(a => a.type === t)) || 'sum';
    if (sound) beep(top);
    if (!feed && P.alerts.desk && list.length) {
      const a = list[0];
      const tag = x => (x.node ? `[${x.node}] ` : '');
      if (list.length === 1) desktop(`${AL_TYPES[a.type].icon} ${tag(a)}${a.title}`, a.text, () => jumpToId(a.rowId));
      else desktop(`🔔 ${list.length} alertas CPT`, list.slice(0, 4).map(x => tag(x) + x.title).join('\n'), () => jumpToId(a.rowId));
    }
  }

  function mkAlert(key, type, c) {
    const who = c.vrid || c.id;
    const when = c.ls === 'SDT' && c.lim
      ? `SDT ${fmtHM(c.lim)} (CPT ${fmtHM(c.cpt)})`
      : `CPT ${fmtHM(c.cpt)}`;
    const where = `${c.dest || '?'} · ${when}${c.multi ? ' · ⇄ MULTI' : ''}`;
    const base = { key, type, node: c.node || null, remote: !!c.remote, rowId: c.remote ? c.localId : c.id };
    if (type === 'over') return Object.assign(base, { title: `VENCIDO ${fmtDiff(c.min)} · ${who}`, text: `${where} · la carga no ha salido` });
    if (type === 'red') return Object.assign(base, { title: `${fmtDiff(c.min)} para el ${c.ls === 'SDT' ? 'SDT' : 'CPT'} · ${who}`, text: `${where} · se va a quemar` });
    return Object.assign(base, { title: `RLB1 sin carrier · ${who}`, text: `${where} · faltan ${fmtDiff(c.min)}` });
  }

  // Un VRID = una sola alerta, aunque esté en los dos nodos (multi-picking)
  const alertKey = (c, type) => (c.vrid ? `${c.vrid}|${type}` : `${c.node || '?'}:${c.id}|${type}`);

  function checkAlerts(cands) {
    const A = P.alerts;
    if (!A.on) return;
    const log = alertLog();
    const now = Date.now();
    const fresh = [], repeats = [];
    let dirty = false;
    for (const c of cands) {
      const evs = [];
      if (c.min < 0) { if (A.over) evs.push('over'); }
      else if (c.min < CONFIG.RED_MAX) { if (A.red) evs.push('red'); }
      if (c.rlb && A.rlb && c.min < A.rlbMin) evs.push('rlb');
      for (const type of evs) {
        const key = alertKey(c, type);
        const prev = log[key];
        if (!prev) {
          log[key] = now; dirty = true;
          fresh.push(mkAlert(key, type, c));
        } else if (type === 'over' && A.overRepeatMin > 0 && now - prev > A.overRepeatMin * 60000) {
          log[key] = now; dirty = true;
          repeats.push(c);
        }
      }
    }
    for (const k of Object.keys(log)) if (now - log[k] > 18 * 3600000) { delete log[k]; dirty = true; }
    if (dirty) GM_setValue(K.alerts, log);
    S.alertInit = true;

    const list = [];
    let hist = [];
    if (fresh.length > 3) {   // muchas a la vez (p. ej. al abrir la página) → un solo resumen
      const n = t => fresh.filter(a => a.type === t).length;
      const nRem = fresh.filter(a => a.remote).length;
      const parts = [n('over') && `${n('over')} vencidas`, n('red') && `${n('red')} en rojo`,
                     n('rlb') && `${n('rlb')} RLB1 sin carrier`,
                     nRem && `${nRem} del otro nodo`].filter(Boolean);
      const first = fresh.find(a => a.type === 'over') || fresh.find(a => a.type === 'red') || fresh[0];
      list.push({ key: 'sum|' + now, type: 'sum', node: S.node, title: `${fresh.length} cargas requieren atención`,
                  text: parts.join(' · '), rowId: first.rowId });
      hist = fresh;
    } else {
      list.push(...fresh);
    }
    if (repeats.length) {
      repeats.sort((a, b) => a.min - b.min);
      const f = repeats[0];
      list.push({
        key: 'rep|over', type: 'over', node: f.node || null,
        title: repeats.length === 1 ? `Sigue VENCIDO ${fmtDiff(f.min)} · ${f.vrid || f.id}` : `Recordatorio: ${repeats.length} cargas vencidas`,
        text: repeats.slice(0, 4).map(c => `${c.vrid || c.dest}${c.remote ? ' @' + c.node : ''} (${fmtDiff(c.min)})`).join(' · '),
        rowId: f.remote ? f.localId : f.id,
      });
    }
    raise(list, hist);
  }

  function sysAlert(code, title, text, repeatMin) {
    if (!P.alerts.on || !P.alerts.stgErr) return;
    const log = alertLog();
    const key = 'sys|' + code;
    const now = Date.now();
    if (log[key] && now - log[key] < repeatMin * 60000) return;
    log[key] = now;
    GM_setValue(K.alerts, log);
    raise([{ key, type: 'sys', title, text, rowId: null }]);
  }

  // Parpadeo del título de la pestaña cuando estás en otra pestaña y hay alertas sin atender
  function titleTick() {
    const mark = '⚠ (';
    const cur = document.title;
    const flashing = cur.startsWith(mark);
    if (!flashing) S.baseTitle = cur;
    const n = S.unacked.length;
    if (n && document.hidden && P.alerts.on && P.alerts.title && !snoozed()) {
      document.title = flashing ? S.baseTitle : `${mark}${n}) ${S.baseTitle}`;
    } else if (flashing) {
      document.title = S.baseTitle;
    }
  }

  const ALERT_CSS = `
    #obp-alerts { position:fixed; right:16px; bottom:16px; z-index:100000; width:420px; max-width:92vw; max-height:70vh;
      display:flex; flex-direction:column-reverse; gap:6px; font:12px/1.35 'Segoe UI',Roboto,Arial,sans-serif; pointer-events:none; }
    .obp-al { pointer-events:auto; display:flex; align-items:center; gap:10px; background:#fff; color:#1e293b; border-radius:10px;
      padding:9px 10px; border-left:6px solid #64748b; box-shadow:0 10px 28px rgba(15,23,42,.28); animation:obpIn .25s ease; }
    @keyframes obpIn { from { transform:translateY(12px); opacity:0; } }
    .obp-al.t-over { border-left-color:#7f0000; background:#fff1f1; }
    .obp-al.t-red { border-left-color:#e53935; }
    .obp-al.t-rlb { border-left-color:#000; }
    .obp-al.t-sum { border-left-color:#ff9900; }
    .obp-al.t-sys { border-left-color:#f59e0b; background:#fffbeb; }
    .obp-al-i { font-size:20px; }
    .obp-al-x { flex:1; min-width:0; }
    .obp-al-x b { display:block; font-size:12.5px; }
    .obp-al-x span { color:#64748b; font-size:11px; }
    .obp-al button { border:1px solid #cbd5e1; background:#f8fafc; border-radius:7px; padding:4px 10px; cursor:pointer;
      font:600 11px 'Segoe UI',Arial,sans-serif; color:#1e293b; }
    .obp-al button[data-al="ver"] { background:#ff9900; border-color:#ff9900; color:#111; }
    .obp-al-all { pointer-events:auto; text-align:right; }
    .obp-al-all button { background:#131a22; color:#fff; border:none; border-radius:7px; padding:5px 11px; cursor:pointer;
      font:600 11px 'Segoe UI',Arial,sans-serif; box-shadow:0 4px 12px rgba(0,0,0,.2); }
    .obp-swrow { display:flex; align-items:center; justify-content:space-between; gap:6px; }
    #obp-panel select { border:1px solid #cbd5e1; border-radius:6px; padding:2px 4px; font:11px 'Segoe UI',Arial,sans-serif;
      background:#fff; color:#1e293b; }
    .obp-grp { margin:2px 0 2px 4px; padding-left:8px; border-left:2px solid #f1f5f9; }
    .obp-pane.off .obp-grp { opacity:.4; pointer-events:none; }
    .obp-h { font-size:9.5px; text-transform:uppercase; letter-spacing:.05em; color:#94a3b8; font-weight:700; margin:8px 0 1px; }
    #obp-alhist { max-height:170px; overflow:auto; margin-top:8px; }
    #obp-alhist .h { padding:5px 7px; border-radius:7px; margin-bottom:3px; background:#f8fafc; border-left:3px solid #94a3b8; }
    #obp-alhist .h[data-a] { cursor:pointer; }
    #obp-alhist .h:hover { background:#eef2f7; }
    #obp-alhist .h.t-over { border-left-color:#7f0000; } #obp-alhist .h.t-red { border-left-color:#e53935; }
    #obp-alhist .h.t-rlb { border-left-color:#000; } #obp-alhist .h.t-sum { border-left-color:#ff9900; }
    #obp-alhist .h.t-sys { border-left-color:#f59e0b; }
    #obp-alhist .h span { color:#94a3b8; font-family:Consolas,monospace; }
    #obp-alhist .h small { color:#64748b; }
    .obp-title { overflow:hidden; text-overflow:ellipsis; min-width:0; }
  `;

  const CROSS_CSS = `
    .obp-st td.lo a { color:#dc2626 !important; font-weight:800; }
    .obp-st td.mid a { color:#111827 !important; font-weight:700; }
    .obp-st td.hi a { color:#16a34a !important; font-weight:800; }
    .obp-leg2 { display:flex; gap:10px; align-items:center; flex-wrap:wrap; margin-top:6px; font-size:10.5px; color:#64748b; }
    .obp-leg2 b.lo { color:#dc2626; } .obp-leg2 b.mid { color:#111827; } .obp-leg2 b.hi { color:#16a34a; }
    .sspcpt-badge.b-multi { background:#6a1b9a; }
    .obp-xstrip { display:none; margin:-4px 0 10px; padding:6px 9px; border-radius:8px; background:#f1f5f9; color:#475569;
      font-size:11px; font-weight:600; cursor:pointer; }
    .obp-xstrip.on { display:block; }
    .obp-xstrip.warn { background:#fff1f1; color:#9b1c1c; border:1px solid #fecaca; }
    .obp-rl { margin-top:5px; display:flex; flex-direction:column; gap:3px; color:#334155; }
    .obp-mtag { display:inline-block; padding:0 5px; border-radius:7px; background:#6a1b9a; color:#fff; font-size:9.5px; }
    .obp-ntag { display:inline-block; margin-right:5px; padding:0 6px; border-radius:7px; background:#6a1b9a; color:#fff;
      font-size:10px; vertical-align:1px; }
    #obp-remote { margin-top:10px; color:#334155; }
    #obp-remote small { color:#94a3b8; }
    #obp-remote .bad { color:#dc2626; }
  `;

  /* ---------- Estilos del Outbound Dock ---------- */
  const OB_CSS = TOAST_CSS + `
    /* Filas */
    tr.sspcpt-over   > td { background:#ff9e9e !important; }
    tr.sspcpt-red    > td { background:#ffe0e0 !important; }
    tr.sspcpt-yellow > td { background:#fff4c4 !important; }
    tr.sspcpt-green  > td { background:#e2f6e3 !important; }
    tr.sspcpt-rlb    > td { background:#2b2f33 !important; color:#eef2f6 !important; }
    tr.sspcpt-rlb a { color:#9fd3ff !important; }
    tr.sspcpt-done   > td { background:#eef1f4 !important; color:#7b8a97 !important; }
    tr.sspcpt-over   > td:first-child { box-shadow:inset 5px 0 #7f0000; }
    tr.sspcpt-red    > td:first-child { box-shadow:inset 5px 0 #e53935; }
    tr.sspcpt-yellow > td:first-child { box-shadow:inset 5px 0 #f9a825; }
    tr.sspcpt-green  > td:first-child { box-shadow:inset 5px 0 #2e7d32; }
    tr.sspcpt-rlb    > td:first-child { box-shadow:inset 5px 0 #000; }
    tr.sspcpt-done   > td:first-child { box-shadow:inset 5px 0 #a7b4bf; }
    tr.obp-flash > td { animation:obpFlash .7s ease 3; }
    @keyframes obpFlash { 50% { filter:brightness(.78); } }

    /* Etiquetas en la tabla */
    .sspcpt-badge { display:inline-block; margin-left:6px; padding:1px 8px; border-radius:10px; vertical-align:middle;
      font:700 11px/16px 'Segoe UI',Roboto,Arial,sans-serif; color:#fff; background:#334155; white-space:nowrap; }
    .sspcpt-badge.b-over { background:#7f0000; }
    .sspcpt-badge.b-red { background:#e53935; }
    .sspcpt-badge.b-yellow { background:#f9a825; color:#3e2700; }
    .sspcpt-badge.b-green { background:#2e7d32; }
    .sspcpt-badge.b-done { background:#a7b4bf; }
    .sspcpt-badge.b-rlb { background:#000; color:#ffd54f; border:1px solid #ffd54f; }
    .sspcpt-stg { display:inline-flex; gap:3px; margin-left:6px; vertical-align:middle; }
    .sspcpt-chip { padding:1px 7px; border-radius:10px; font:700 11px/16px 'Segoe UI',Roboto,Arial,sans-serif;
      color:#fff !important; background:#0073bb; text-decoration:none !important; white-space:nowrap; }
    .sspcpt-chip.n-QYY7 { background:#6a1b9a; }
    .sspcpt-chip.zero { background:#b0bec5; }
    .sspcpt-chip:hover { filter:brightness(1.15); }
    .sspcpt-stg.stale .sspcpt-chip { outline:2px dashed #ff6f00; outline-offset:1px; }

    /* Panel */
    #obp-panel { position:fixed; z-index:99999; width:${CONFIG.PANEL_W}px; background:#fff; color:#1e293b;
      border:1px solid #e2e8f0; border-radius:14px; overflow:hidden;
      box-shadow:0 12px 34px rgba(15,23,42,.22), 0 2px 8px rgba(15,23,42,.10);
      font:12px/1.35 'Segoe UI',Roboto,Arial,sans-serif; }
    #obp-panel * { box-sizing:border-box; }
    #obp-panel .obp-bubble { display:none; }
    #obp-panel.min { width:52px; height:52px; border-radius:50%; border:2px solid #fff;
      background:linear-gradient(135deg,#ff9900,#ffb84d); box-shadow:0 6px 18px rgba(255,153,0,.45); overflow:visible; }
    #obp-panel.min .obp-hd, #obp-panel.min .obp-bd, #obp-panel.min .obp-ft { display:none; }
    #obp-panel.min .obp-bubble { display:flex; width:100%; height:100%; align-items:center; justify-content:center;
      font-size:22px; cursor:grab; user-select:none; position:relative; }
    #obp-panel.min.alert { animation:obpPulse 1.6s infinite; }
    @keyframes obpPulse { 0% { box-shadow:0 0 0 0 rgba(229,57,53,.6); } 70% { box-shadow:0 0 0 14px rgba(229,57,53,0); } 100% { box-shadow:0 0 0 0 rgba(229,57,53,0); } }
    .obp-bub-n { position:absolute; top:-6px; right:-6px; min-width:20px; height:20px; padding:0 5px; border-radius:10px;
      background:#e53935; color:#fff; font:700 11px/16px 'Segoe UI',Arial,sans-serif; text-align:center; border:2px solid #fff; }
    .obp-bub-n:empty { display:none; }

    .obp-hd { display:flex; align-items:center; gap:6px; padding:9px 10px 9px 14px; color:#fff; cursor:grab; user-select:none;
      background:linear-gradient(135deg,#131a22,#232f3e); }
    .obp-title { flex:1; font-weight:600; font-size:13px; white-space:nowrap; }
    .obp-title small { opacity:.5; font-weight:400; margin-left:4px; }
    .obp-clock { font:700 12px Consolas,monospace; color:#ff9900; background:rgba(255,153,0,.14); padding:2px 8px; border-radius:6px; }
    .obp-ib { background:rgba(255,255,255,.10); border:none; color:#fff; border-radius:6px; padding:4px 8px;
      cursor:pointer; font:600 12px 'Segoe UI',Arial,sans-serif; }
    .obp-ib:hover { background:rgba(255,255,255,.22); }
    .obp-ib.has { background:#e53935; }

    .obp-bd { padding:12px; max-height:62vh; overflow:auto; }
    .obp-kpis { display:grid; grid-template-columns:repeat(3,1fr); gap:6px; margin-bottom:10px; }
    .obp-kpi { border-radius:10px; padding:7px 9px; cursor:pointer; transition:transform .12s, box-shadow .12s; }
    .obp-kpi:hover { transform:translateY(-1px); box-shadow:0 3px 8px rgba(0,0,0,.12); }
    .obp-kpi b { display:block; font-size:19px; line-height:1.1; }
    .obp-kpi span { font-size:10px; text-transform:uppercase; letter-spacing:.04em; opacity:.85; font-weight:600; }
    .obp-kpi.zero { opacity:.45; }
    .k-over { background:#7f0000; color:#fff; }
    .k-red { background:#ffe0e0; color:#9b1c1c; }
    .k-yellow { background:#fff4c4; color:#6d4c00; }
    .k-green { background:#e2f6e3; color:#1b5e20; }
    .k-rlb { background:#2b2f33; color:#ffd54f; }
    .k-done { background:#eef1f4; color:#546e7a; }

    .obp-tabs { display:flex; gap:2px; background:#f1f5f9; padding:3px; border-radius:9px; margin-bottom:10px; }
    .obp-tabs button { flex:1; border:none; background:transparent; padding:6px 4px; border-radius:7px; cursor:pointer;
      font:600 11.5px 'Segoe UI',Arial,sans-serif; color:#64748b; }
    .obp-tabs button.on { background:#fff; color:#0f172a; box-shadow:0 1px 3px rgba(0,0,0,.12); }
    .obp-pane { display:none; }
    .obp-pane.on { display:block; }

    .obp-sw { display:flex; align-items:center; gap:9px; padding:5px 0; cursor:pointer; font-weight:500; }
    .obp-sw input { display:none; }
    .obp-sw i { width:32px; height:18px; border-radius:9px; background:#cbd5e1; position:relative; transition:.2s; flex:none; }
    .obp-sw i::after { content:''; position:absolute; top:2px; left:2px; width:14px; height:14px; border-radius:50%;
      background:#fff; transition:.2s; box-shadow:0 1px 2px rgba(0,0,0,.25); }
    .obp-sw input:checked + i { background:#ff9900; }
    .obp-sw input:checked + i::after { left:16px; }
    .obp-row { display:flex; gap:6px; margin-top:10px; flex-wrap:wrap; }
    .obp-btn { border:1px solid #cbd5e1; background:#f8fafc; border-radius:8px; padding:6px 11px; cursor:pointer;
      font:600 11.5px 'Segoe UI',Arial,sans-serif; color:#1e293b; }
    .obp-btn:hover { background:#eef2f7; }
    .obp-btn.pri { background:#ff9900; border-color:#ff9900; color:#111; }
    .obp-btn.pri:hover { background:#ffad33; }
    .obp-info { margin-top:10px; padding:7px 9px; background:#f8fafc; border-radius:8px; color:#64748b; font-size:11px; }

    .obp-st { width:100%; border-collapse:collapse; }
    .obp-st th { background:#f1f5f9; font-size:9.5px; text-transform:uppercase; letter-spacing:.04em; padding:6px 4px;
      color:#334155; position:sticky; top:-12px; }
    .obp-st td { padding:5px 4px; text-align:center; border-bottom:1px solid #f1f5f9; font-weight:600; }
    .obp-st td:first-child, .obp-st th:first-child { text-align:left; padding-left:6px; }
    .obp-st a { color:#0073bb; text-decoration:none; }
    .obp-st td.z a { color:#b0bec5; }
    .obp-st tr.tot td { border-top:2px solid #232f3e; background:#f8fafc; }
    .obp-pill { display:inline-block; padding:1px 7px; border-radius:9px; font-size:10.5px; color:#fff; background:#94a3b8; }
    .obp-pill.u-over { background:#7f0000; } .obp-pill.u-red { background:#e53935; }
    .obp-pill.u-yellow { background:#f9a825; color:#3e2700; } .obp-pill.u-green { background:#2e7d32; }
    .obp-rlbn { display:inline-block; margin-left:3px; padding:0 5px; border-radius:7px; background:#000; color:#ffd54f; font-size:9.5px; }
    .obp-sub { color:#64748b; font-size:10.5px; margin-top:6px; }

    #obp-buglist { max-height:200px; overflow:auto; font:11px/1.4 Consolas,monospace; background:#0f172a; color:#cbd5e1;
      border-radius:8px; padding:8px; white-space:pre-wrap; }
    #obp-buglist .error { color:#fca5a5; } #obp-buglist .warn { color:#fcd34d; } #obp-buglist .info { color:#93c5fd; }

    .obp-ft { display:flex; justify-content:space-between; gap:6px; padding:7px 12px; border-top:1px solid #eef2f7;
      background:#f8fafc; color:#64748b; font-size:10.5px; }
    .obp-ft .ok { color:#16a34a; font-weight:600; } .obp-ft .bad { color:#dc2626; font-weight:600; }
  `;

  /* ---------- Panel ---------- */
  const KPI_DEF = [
    ['over', 'Vencido'], ['red', '< 1 h'], ['yellow', '1 – 3 h'],
    ['green', '> 3 h'], ['rlb', 'RLB1'], ['done', 'Completado'],
  ];

  function buildPanel() {
    GM_addStyle(OB_CSS + ALERT_CSS + CROSS_CSS + DEP_CSS + STG_CSS + SDT_CSS + UPD_CSS);
    const p = document.createElement('div');
    p.id = 'obp-panel';
    p.innerHTML = `
      <div class="obp-bubble" title="Prioridad CPT · clic para abrir (Alt+P)">⏱<span class="obp-bub-n" id="obp-bubn"></span></div>
      <div class="obp-hd" id="obp-hd">
        <div class="obp-title">⏱ Prioridad CPT<small>v${VERSION}</small></div>
        <span class="obp-clock" id="obp-clock"></span>
        <button class="obp-ib" data-a="bell" id="obp-bellbtn" title="Alertas">🔔</button>
        <button class="obp-ib" data-a="bugtab" id="obp-bugbtn" title="Bug Service">🐞 0</button>
        <button class="obp-ib" data-a="min" title="Minimizar (Alt+P)">–</button>
      </div>
      <div class="obp-bd">
        <div class="obp-kpis">
          ${KPI_DEF.map(([k, l]) => `<div class="obp-kpi k-${k}" data-a="jump" data-k="${k}" title="Ir a la primera carga"><b data-c="${k}">0</b><span>${l}</span></div>`).join('')}
        </div>
        <div class="obp-sdtcard" id="obp-sdtcard" data-a="jump" data-k="sdt" title="Ir a la primera unidad con SDT distinto al CPT"></div>
        <div class="obp-xstrip" id="obp-xstrip" data-a="tab" data-t="ctl" title="Ver detalle del otro nodo"></div>
        <div class="obp-tabs">
          <button data-a="tab" data-t="ctl">⚙ Control</button>
          <button data-a="tab" data-t="al">🔔 Alertas</button>
          <button data-a="tab" data-t="stg">📦 Stages</button>
          <button data-a="tab" data-t="dep">📋 Salidas</button>
          <button data-a="tab" data-t="bug">🐞 Log</button>
        </div>
        <div class="obp-pane" data-p="ctl">
          <label class="obp-sw"><input type="checkbox" data-pref="sortOn"><i></i>Ordenar por CPT más próximo</label>
          <label class="obp-sw"><input type="checkbox" data-pref="doneBottom"><i></i>Completados al final</label>
          <label class="obp-sw"><input type="checkbox" data-pref="showAll"><i></i>Mostrar todas las filas (sin paginar)</label>
          <div class="obp-swrow"><span>⏱ Límite de carga</span>
            <select data-limit title="Cuando el SDT es distinto al CPT (citas mal programadas)">
              <option value="site">SDT solo con caja en sitio</option>
              <option value="early">Siempre el más temprano</option>
              <option value="cpt">Solo CPT</option>
            </select></div>
          <label class="obp-sw"><input type="checkbox" data-pref="siteByStatus"><i></i>Ready / Loading = caja en sitio</label>
          <div class="obp-swrow"><span>🏷 Nodo de esta pestaña</span>
            <select data-node title="Normalmente se detecta solo por la columna Sort/Route">
              <option value="auto">Automático</option>${CONFIG.SITES.map(n => `<option value="${n}">${n}</option>`).join('')}
            </select></div>
          <div class="obp-swrow" style="margin-top:4px"><span>📦 Consultar Stages</span>
            <select data-pref2="stgMin" title="Tantei limita las consultas automáticas: mientras menos seguido, mejor">
              <option value="5">cada 5 min</option><option value="10">cada 10 min</option>
              <option value="15">cada 15 min</option><option value="30">cada 30 min</option>
              <option value="0">Solo manual (↻)</option>
            </select></div>
          <div class="obp-swrow" style="margin-top:4px"><span>🔄 Recargar si está en segundo plano</span>
            <select data-pref2="bgReloadMin" title="Mantiene frescos los datos de la pestaña del otro nodo">
              <option value="0">No</option><option value="3">cada 3 min</option>
              <option value="5">cada 5 min</option><option value="10">cada 10 min</option>
            </select></div>
          <div class="obp-row">
            <button class="obp-btn pri" data-a="refresh">↻ Actualizar</button>
            <button class="obp-btn" data-a="tantei">Abrir Tantei</button>
          </div>
          <div class="obp-updbox" id="obp-upd"></div>
          <div class="obp-info" id="obp-remote"></div>
          <div class="obp-info" id="obp-info"></div>
        </div>
        <div class="obp-pane" data-p="al">
          <label class="obp-sw"><input type="checkbox" data-apref="on"><i></i><b>Alertas activas</b></label>
          <div class="obp-grp">
            <div class="obp-h">Avisar cuando</div>
            <div class="obp-swrow">
              <label class="obp-sw"><input type="checkbox" data-apref="over"><i></i>🚨 CPT vencido</label>
              <select data-apref="overRepeatMin" title="Recordatorio mientras siga vencida">
                <option value="0">sin recordatorio</option><option value="5">repetir 5 min</option>
                <option value="10">repetir 10 min</option><option value="15">repetir 15 min</option>
                <option value="30">repetir 30 min</option>
              </select>
            </div>
            <label class="obp-sw"><input type="checkbox" data-apref="red"><i></i>🔴 Entra a rojo (menos de 1 h)</label>
            <div class="obp-swrow">
              <label class="obp-sw"><input type="checkbox" data-apref="rlb"><i></i>⚫ RLB1 sin carrier a menos de</label>
              <select data-apref="rlbMin">
                <option value="60">1 h</option><option value="120">2 h</option>
                <option value="180">3 h</option><option value="240">4 h</option>
              </select>
            </div>
            <label class="obp-sw"><input type="checkbox" data-apref="cross"><i></i>🔁 Unidades del otro nodo (TLC1 ⇄ QYY7)</label>
            <label class="obp-sw"><input type="checkbox" data-apref="stgErr"><i></i>⚠️ Token de Tantei vencido</label>
            <div class="obp-h">Cómo avisar</div>
            <label class="obp-sw"><input type="checkbox" data-apref="sound"><i></i>🔊 Sonido</label>
            <label class="obp-sw"><input type="checkbox" data-apref="desk"><i></i>🖥 Notificación de escritorio</label>
            <label class="obp-sw"><input type="checkbox" data-apref="title"><i></i>📑 Parpadear la pestaña</label>
            <div class="obp-row">
              <button class="obp-btn pri" data-a="test">▶ Probar alerta</button>
              <button class="obp-btn" data-a="snooze">🔕 Silenciar 15 min</button>
              <button class="obp-btn" data-a="aclear">Limpiar</button>
            </div>
            <div id="obp-alhist"></div>
          </div>
        </div>
        <div class="obp-pane" data-p="stg">
          <div class="obp-stgtools">
            <input type="search" id="obp-stgq" placeholder="🔍 Buscar destino…" autocomplete="off">
            <select data-stgsort title="Ordenar la lista">
              <option value="dest">A–Z</option><option value="plt">Menos pallets</option><option value="cpt">Próx. CPT</option>
            </select>
          </div>
          <label class="obp-sw"><input type="checkbox" data-pref="stgOnlyLoads"><i></i>Solo destinos con cargas</label>
          <div class="obp-stgscroll" id="obp-stgscroll"></div>
          <div id="obp-stgbox"></div>
          <details class="obp-stgadd">
            <summary>⚙ Agregar o quitar Stages</summary>
            <div class="obp-stgform">
              <input id="obp-stgnew" maxlength="6" placeholder="Código (p. ej. SXX9)" autocomplete="off">
              <select id="obp-stgnode">${CONFIG.SITES.map(n => `<option value="${n}"${n === 'QYY7' ? ' selected' : ''}>${n}</option>`).join('')}<option value="*">Ambos</option></select>
              <button class="obp-btn pri" data-a="stgadd">+ Agregar</button>
            </div>
            <div class="obp-sub">Busca STG-&lt;código&gt; en Tantei. Clic en ✕ para quitar un Stage.</div>
            <div id="obp-stglist"></div>
            <div class="obp-row"><button class="obp-btn" data-a="stgreset">Restablecer lista original</button></div>
          </details>
        </div>
        <div class="obp-pane" data-p="dep"><div id="obp-depbox"></div></div>
        <div class="obp-pane" data-p="bug">
          <div id="obp-buglist"></div>
          <div class="obp-row">
            <button class="obp-btn pri" data-a="copy">📋 Copiar reporte</button>
            <button class="obp-btn" data-a="clear">Limpiar log</button>
          </div>
        </div>
      </div>
      <div class="obp-ft"><span id="obp-ft-l"></span><span id="obp-ft-r"></span></div>`;
    document.body.appendChild(p);
    S.panel = p;

    p.addEventListener('click', guard('ob:panelClick', e => {
      const el = e.target.closest('[data-a]');
      if (!el) return;
      const a = el.dataset.a;
      if (a === 'min') setMin(true);
      else if (a === 'tab') { P.tab = el.dataset.t; savePrefs(); applyPanelPrefs(); }
      else if (a === 'bugtab') { P.tab = 'bug'; savePrefs(); applyPanelPrefs(); }
      else if (a === 'jump') jumpTo(el.dataset.k);
      else if (a === 'refresh') {
        S.busyUntil = 0; S.lenTried = {}; applyOB();
        const bo = stgBackoff();
        if (bo) toast(`↻ Tabla actualizada · Stages en pausa hasta ${fmtHM(new Date(bo.until))} (Tantei limitó las consultas)`);
        else if (Date.now() - GM_getValue(K.stgLock, 0) < CONFIG.STAGES_MIN_GAP_MS) toast('↻ Tabla actualizada · Stages se consultó hace menos de 1 min');
        else { refreshStages('directa', true).then(schedule); toast('↻ Actualizando…'); }
      }
      else if (a === 'tantei') window.open(CONFIG.TANTEI_URL, '_blank');
      else if (a === 'copy') copyReport();
      else if (a === 'clear') { BUG.clear(); onceKeys.clear(); }
      else if (a === 'stgadd') stgAdd();
      else if (a === 'stgdel') stgDel(el.dataset.n, el.dataset.d);
      else if (a === 'stgreset') {
        if (!confirm('¿Restablecer la lista de Stages a la original del script?')) return;
        P.stgAdd = {}; P.stgDel = {}; savePrefs(); resetDestCache(); renderStgList(); S.stgHtml = ''; renderStages();
        toast('Lista de Stages restablecida');
      }
      else if (a === 'updcheck') checkUpdates(true);
      else if (a === 'updinstall') installUpdate();
      else if (a === 'updpage') window.open(CONFIG.UPDATE_PAGE, '_blank');
      else if (a === 'depcopy') depCopy();
      else if (a === 'depcsv') depCsv();
      else if (a === 'deplateonly') { P.depOnlyLate = true; savePrefs(); renderDeparted(); }
      else if (a === 'noteedit') { S.noteEdit = el.dataset.v; renderDeparted(); }
      else if (a === 'notecancel') { S.noteEdit = null; renderDeparted(); }
      else if (a === 'notesave') {
        const inp = p.querySelector('#obp-noteinp');
        const v = el.dataset.v;
        setNote(v, inp ? inp.value : '');
        S.noteEdit = null;
        renderDeparted();
        toast(inp && inp.value.trim() ? `📝 Nota guardada en ${v}` : `Nota borrada en ${v}`);
      }
      else if (a === 'depxls') depExcel();
      else if (a === 'bell') { P.tab = 'al'; savePrefs(); applyPanelPrefs(); }
      else if (a === 'aljump') jumpToId(el.dataset.id);
      else if (a === 'test') {
        const keep = P.snoozeUntil;
        P.snoozeUntil = 0;
        raise([{ key: 'test|' + Date.now(), type: 'red', title: 'Prueba de alerta',
                 text: 'Si escuchaste el sonido y viste la notificación de escritorio, todo está listo', rowId: null }]);
        P.snoozeUntil = keep;
      }
      else if (a === 'snooze') {
        P.snoozeUntil = snoozed() ? 0 : Date.now() + 15 * 60000;
        savePrefs();
        renderAlerts();
        renderBell();
        toast(snoozed() ? '🔕 Alertas en silencio por 15 min (el aviso en pantalla sigue)' : '🔔 Alertas reactivadas');
      }
      else if (a === 'aclear') {
        S.history = [];
        S.unacked = [];
        renderBanner();
        renderAlerts();
        renderBell();
      }
    }));

    p.addEventListener('change', guard('ob:pref', e => {
      const lm = e.target.closest('select[data-limit]');
      if (lm) {
        P.limitMode = ['site', 'early', 'cpt'].includes(lm.value) ? lm.value : 'site';
        savePrefs();
        BUG.info('limit', `Límite de carga: ${LIMIT_NAMES[P.limitMode]}`);
        toast(`⏱ Límite de carga: ${LIMIT_NAMES[P.limitMode]}`);
        S.snapSig = '';
        applyOB();
        return;
      }
      const ss = e.target.closest('select[data-stgsort]');
      if (ss) { P.stgSort = ss.value; savePrefs(); S.stgHtml = ''; renderStages(); return; }
      const ds = e.target.closest('select[data-depsel]');
      if (ds) {
        S.noteEdit = null;
        P.depShift = ds.value === depShiftKeys()[0] ? null : ds.value;
        savePrefs();
        renderDeparted();
        return;
      }
      const ns = e.target.closest('select[data-node]');
      if (ns) {
        try { sessionStorage.setItem('obprio_node', ns.value); } catch (_) {}
        S.snapSig = '';
        applyOB();
        return;
      }
      const p2 = e.target.closest('[data-pref2]');
      if (p2) { P[p2.dataset.pref2] = parseInt(p2.value, 10) || 0; savePrefs(); updatePanel(); return; }
      const ap = e.target.closest('[data-apref]');
      if (ap) {
        const k = ap.dataset.apref;
        P.alerts[k] = ap.type === 'checkbox' ? ap.checked : (parseInt(ap.value, 10) || 0);
        savePrefs();
        applyPanelPrefs();
        if (k === 'sound' && ap.checked) beep('red');
        if (['on', 'rlb', 'rlbMin', 'red', 'over', 'cross'].includes(k)) schedule();
        return;
      }
      const inp = e.target.closest('input[data-pref]');
      if (!inp) return;
      const k = inp.dataset.pref;
      if (k === 'doneBottom') P.doneMode = inp.checked ? 'bottom' : 'inplace';
      else P[k] = inp.checked;
      if (k === 'showAll') S.lenTried = {};
      savePrefs();
      if (k === 'depOnlyLate') { renderDeparted(); return; }
      applyOB();
    }));

    const q = p.querySelector('#obp-stgq');
    q.addEventListener('input', guard('stg:search', () => { S.stgQ = q.value; S.stgHtml = ''; renderStages(); }));
    p.querySelector('#obp-stgnew').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); stgAdd(); } });
    p.addEventListener('keydown', guard('dep:noteKey', e => {
      if (!e.target || e.target.id !== 'obp-noteinp') return;
      if (e.key === 'Enter') { e.preventDefault(); const b = p.querySelector('[data-a="notesave"]'); if (b) b.click(); }
      else if (e.key === 'Escape') { e.preventDefault(); S.noteEdit = null; renderDeparted(); }
      e.stopPropagation();   // que las teclas no lleguen a SSP mientras escribes
    }));
    makeDraggable(p);
    document.addEventListener('keydown', e => {
      if (e.altKey && !e.ctrlKey && !e.shiftKey && (e.key === 'p' || e.key === 'P' || e.code === 'KeyP')) {
        e.preventDefault();
        setMin(!P.min);
      }
    });
    window.addEventListener('resize', () => clampPanel());
    setInterval(() => { const c = p.querySelector('#obp-clock'); if (c) c.textContent = fmtHMS(new Date()); }, 1000);

    applyPanelPrefs();
    if (P.pos) setPos(P.pos.left, P.pos.top);
    else setPos(window.innerWidth - CONFIG.PANEL_W - 16, 70);
  }

  /* Posición: siempre dentro de la pantalla (no se puede "perder" el panel) */
  function setPos(left, top) {
    const p = S.panel;
    const w = p.offsetWidth || CONFIG.PANEL_W;
    const h = p.offsetHeight || 52;
    const l = Math.min(Math.max(4, left), Math.max(4, window.innerWidth - w - 4));
    const t = Math.min(Math.max(4, top), Math.max(4, window.innerHeight - Math.min(h, 60) - 4));
    p.style.left = l + 'px';
    p.style.top = t + 'px';
    p.style.right = 'auto';
    p.style.bottom = 'auto';
  }
  const clampPanel = () => { const r = S.panel.getBoundingClientRect(); setPos(r.left, r.top); };
  const savePos = () => { const r = S.panel.getBoundingClientRect(); P.pos = { left: Math.round(r.left), top: Math.round(r.top) }; savePrefs(); };

  function setMin(min) {
    const p = S.panel;
    const r = p.getBoundingClientRect();
    P.min = !!min;
    applyPanelPrefs();
    // La burbuja queda en la esquina superior derecha del panel, y el panel se abre desde ahí
    if (min) setPos(r.right - 52, r.top);
    else setPos(r.right - CONFIG.PANEL_W, r.top);
    savePos();
  }

  function makeDraggable(p) {
    let st = null;
    p.addEventListener('pointerdown', e => {
      const onBub = e.target.closest('.obp-bubble');
      const onHd = e.target.closest('#obp-hd') && !e.target.closest('button');
      if (!onBub && !onHd) return;
      const r = p.getBoundingClientRect();
      st = { x: e.clientX, y: e.clientY, l: r.left, t: r.top, moved: false, bub: !!onBub };
      e.preventDefault();
    });
    document.addEventListener('pointermove', e => {
      if (!st) return;
      const dx = e.clientX - st.x, dy = e.clientY - st.y;
      if (!st.moved && Math.abs(dx) + Math.abs(dy) < 5) return;
      st.moved = true;
      setPos(st.l + dx, st.t + dy);
    });
    document.addEventListener('pointerup', () => {
      if (!st) return;
      const s = st;
      st = null;
      if (s.moved) savePos();
      else if (s.bub) setMin(false);      // clic en la burbuja → siempre restaura
    });
  }

  function jumpTo(k) {
    if (!S.res) return;
    const tr = S.res.found.table.querySelector('tr.sspcpt-' + k);
    if (!tr) { toast('Sin cargas en esta categoría'); return; }
    S.busyUntil = Date.now() + CONFIG.USER_PAUSE_MS;   // que no se reordene mientras la ves
    tr.scrollIntoView({ block: 'center', behavior: 'smooth' });
    tr.classList.remove('obp-flash');
    void tr.offsetWidth;
    tr.classList.add('obp-flash');
    setTimeout(() => tr.classList.remove('obp-flash'), 2300);
  }

  function applyPanelPrefs() {
    const p = S.panel;
    if (!p) return;
    p.classList.toggle('min', !!P.min);
    p.querySelectorAll('.obp-tabs button').forEach(b => b.classList.toggle('on', b.dataset.t === P.tab));
    p.querySelectorAll('.obp-pane').forEach(x => x.classList.toggle('on', x.dataset.p === P.tab));
    p.querySelector('[data-pref="sortOn"]').checked = !!P.sortOn;
    p.querySelector('[data-pref="doneBottom"]').checked = P.doneMode === 'bottom';
    p.querySelector('[data-pref="showAll"]').checked = !!P.showAll;
    const sbs = p.querySelector('[data-pref="siteByStatus"]');
    if (sbs) sbs.checked = !!P.siteByStatus;
    const nsel = p.querySelector('select[data-node]');
    if (nsel) nsel.value = getNodeOv();
    const bsel = p.querySelector('[data-pref2="bgReloadMin"]');
    if (bsel) bsel.value = String(P.bgReloadMin || 0);
    const lsel = p.querySelector('select[data-limit]');
    if (lsel) lsel.value = LIMIT_NAMES[P.limitMode] ? P.limitMode : 'site';
    const srt = p.querySelector('select[data-stgsort]');
    if (srt) srt.value = P.stgSort || 'dest';
    const olc = p.querySelector('[data-pref="stgOnlyLoads"]');
    if (olc) olc.checked = !!P.stgOnlyLoads;
    renderStgList();
    renderUpdate();
    const ssel = p.querySelector('[data-pref2="stgMin"]');
    if (ssel) ssel.value = String(P.stgMin);
    p.querySelectorAll('[data-apref]').forEach(el => {
      const v = P.alerts[el.dataset.apref];
      if (el.type === 'checkbox') el.checked = !!v; else el.value = String(v);
    });
    const alp = p.querySelector('[data-p="al"]');
    if (alp) alp.classList.toggle('off', !P.alerts.on);
    renderStages();
    renderDeparted();
    renderBugs();
    renderAlerts();
    renderBell();
  }

  function updatePanel() {
    const p = S.panel;
    if (!p) return;
    const info = p.querySelector('#obp-info');
    const ftl = p.querySelector('#obp-ft-l');
    if (!S.res) {
      info.textContent = '⚠ No encontré la tabla de cargas (columna "CPT") en esta vista.';
      ftl.textContent = 'Sin tabla';
    } else {
      const c = S.res.counts;
      KPI_DEF.forEach(([k]) => {
        const el = p.querySelector(`[data-c="${k}"]`);
        if (el) { el.textContent = c[k]; el.parentElement.classList.toggle('zero', !c[k]); }
      });
      const sc = p.querySelector('#obp-sdtcard');
      if (sc) {
        sc.classList.toggle('on', c.sdt > 0);
        let det;
        if (P.limitMode === 'cpt') det = 'modo <b>Solo CPT</b>';
        else if (P.limitMode === 'early') det = 'manda la hora más temprana';
        else if (S.site && !S.site.col && !P.siteByStatus) det = '<b>⚠ no encontré la columna Trailer</b> · manda el CPT';
        else det = `<b>${c.sdtOn}</b> con caja en sitio (manda SDT) · <b>${c.sdtWait}</b> sin caja (manda CPT)`;
        sc.innerHTML = c.sdt
          ? `⚠ <b>${c.sdt}</b> ${c.sdt === 1 ? 'unidad' : 'unidades'} con SDT ≠ CPT · ${det} · clic para ver`
          : '';
      }
      const { hs, idx } = S.res.found;
      const col = i => (i >= 0 ? `"${hs[i].trim()}"` : '⚠ no encontrada');
      info.innerHTML = `Columnas → CPT ${esc(col(idx.cpt))} · SDT ${esc(col(idx.sdt))} · Trailer ${esc(col(idx.trailer))} · Destino ${esc(col(idx.dest))} · Carrier ${esc(col(idx.carrier))}` +
        (S.res.paused ? '<br>⏸ Orden en pausa unos segundos (estás usando la tabla)' : '');
      ftl.textContent = `${S.res.total} cargas · ${c.over + c.red} urgentes`;
      const urgent = c.over + c.red;
      p.querySelector('#obp-bubn').textContent = urgent ? String(urgent) : '';
      p.classList.toggle('alert', c.over > 0);
    }
    const st = GM_getValue(K.stages, null);
    const tk = GM_getValue(K.token, null);
    const ftr = p.querySelector('#obp-ft-r');
    if (STG.msg) ftr.innerHTML = `<span class="bad">● ${esc(STG.msg)}</span>`;
    else if (st) ftr.innerHTML = `<span class="${ageMin(st.updated) > stgStaleMin() ? 'bad' : 'ok'}">● Stages ${fmtHM(new Date(st.updated))}</span>`;
    else ftr.textContent = !tk || !tk.token ? '● Sin token: abre Tantei' : '● Consultando Stages…';
    if (STG.msg && /token/i.test(STG.msg)) {
      sysAlert('token', 'Stages sin conexión', `${STG.msg} (botón "Abrir Tantei" en ⚙ Control)`, 60);
    }
    renderStages();
    renderRemote();
    const dbx = S.panel.querySelector('#obp-depbox');
    if (!(dbx && dbx.contains(document.activeElement))) renderDeparted();   // no re-dibujar mientras eliges un turno
    renderBugCount();
    renderBell();
  }

  function renderStages() {
    const scr = S.panel && S.panel.querySelector('#obp-stgscroll');
    const box = S.panel && S.panel.querySelector('#obp-stgbox');
    if (!scr || !box || P.tab !== 'stg' || P.min) return;
    const st = GM_getValue(K.stages, null);
    if (!st || !st.byNode) {
      scr.innerHTML = '';
      box.innerHTML = '<div class="obp-info">Sin datos de Stages todavía. Usa <b>Abrir Tantei</b> (solo la primera vez o si el token vence).</div>';
      return;
    }
    const dests = [];
    CONFIG.SITES.forEach(n => destList(n).forEach(d => { if (!dests.includes(d)) dests.push(d); }));
    const tot = {};
    const rows = dests.map(d => {
      let sum = 0, pend = false;
      const cells = CONFIG.SITES.map(n => {
        if (!destList(n).includes(d)) return { html: '<td class="z">–</td>' };
        const raw = (st.byNode[n] || {})[d];
        if (raw === undefined) {   // agregado desde el panel, todavía no consultado
          pend = true;
          return { html: `<td class="pend" title="${n} · STG-${d}: se consulta en la próxima actualización"><a href="${tanteiUrl(n, d)}" target="_blank" rel="noopener">…</a></td>` };
        }
        const v = raw || 0;
        const more = st.more && st.more[n] && st.more[n][d];
        sum += v; tot[n] = (tot[n] || 0) + v;
        const lvl = v < CONFIG.STG_LOW ? 'lo' : v > CONFIG.STG_HIGH ? 'hi' : 'mid';
        return { html: `<td class="${lvl}" title="${n} · STG-${d}: ${v}${more ? '+' : ''} pallets"><a href="${tanteiUrl(n, d)}" target="_blank" rel="noopener">${v}${more ? '+' : ''}</a></td>` };
      });
      return { d, sum, pend, cells, di: S.destInfo[d] };
    });
    const q = (S.stgQ || '').trim().toUpperCase();
    let view = rows.filter(r => (!q || r.d.includes(q)) && (!P.stgOnlyLoads || (r.di && r.di.loads)));
    const nx = r => (r.di && r.di.next !== undefined ? r.di.next : Infinity);
    if (P.stgSort === 'plt') view.sort((a, b) => a.sum - b.sum || a.d.localeCompare(b.d));
    else if (P.stgSort === 'cpt') view.sort((a, b) => nx(a) - nx(b) || a.d.localeCompare(b.d));
    else view.sort((a, b) => a.d.localeCompare(b.d));

    let html = `<table class="obp-st"><thead><tr><th>Destino</th>${CONFIG.SITES.map(x => `<th>${x}</th>`).join('')}<th>Total</th><th>Cargas</th><th>Próx. CPT</th></tr></thead><tbody>`;
    view.forEach(r => {
      const nxt = r.di && r.di.next !== undefined
        ? `<span class="obp-pill u-${urgency(r.di.next)}"${r.di.nextSdt ? ' title="Manda el SDT (más temprano que el CPT)"' : ''}>${fmtDiff(r.di.next)}${r.di.nextSdt ? ' SDT' : ''}</span>`
        : '';
      const loads = r.di ? `${r.di.loads}${r.di.rlb ? `<span class="obp-rlbn" title="Sin carrier">${r.di.rlb} RLB1</span>` : ''}` : '';
      html += `<tr><td><b>${esc(r.d)}</b></td>${r.cells.map(c => c.html).join('')}<td><b>${r.pend && !r.sum ? '…' : r.sum}</b></td><td>${loads}</td><td>${nxt}</td></tr>`;
    });
    if (!view.length) html += `<tr><td colspan="${CONFIG.SITES.length + 4}" class="obp-empty">Ningún destino coincide${q ? ` con "${esc(q)}"` : ''}${P.stgOnlyLoads ? ' (filtro: solo con cargas)' : ''}</td></tr>`;
    const all = Object.values(tot).reduce((a, b) => a + b, 0);
    html += `</tbody><tfoot><tr class="tot"><td>TOTAL</td>${CONFIG.SITES.map(n => `<td>${tot[n] || 0}</td>`).join('')}<td>${all}</td><td></td><td></td></tr></tfoot></table>`;

    const foot = `<div class="obp-sub">${view.length === rows.length ? `${rows.length} destinos` : `Mostrando ${view.length} de ${rows.length} destinos`} · TOTAL incluye todos</div>` +
      `<div class="obp-leg2">Pallets por Stage: <b class="lo">● menos de ${CONFIG.STG_LOW}</b>` +
      `<b class="mid">● ${CONFIG.STG_LOW} a ${CONFIG.STG_HIGH}</b><b class="hi">● más de ${CONFIG.STG_HIGH}</b></div>` +
      `<div class="obp-sub">Actualizado ${fmtHM(new Date(st.updated))} vía ${esc(st.source)}${ageMin(st.updated) > stgStaleMin() ? ' · ⚠ dato viejo' : ''} · clic en un número para abrir el STG en Tantei</div>`;
    // Solo se re-dibuja si cambió algo, y se conserva la posición del desplazamiento
    if (html !== S.stgHtml) {
      const top = scr.scrollTop;
      scr.innerHTML = html;
      scr.scrollTop = top;
      S.stgHtml = html;
    }
    if (box.innerHTML !== foot) box.innerHTML = foot;
  }

  function renderStgList() {
    const box = S.panel && S.panel.querySelector('#obp-stglist');
    if (!box) return;
    const base = n => CONFIG.DESTINATIONS[n] || [];
    box.innerHTML = CONFIG.SITES.map(n => `<div class="obp-stgn"><b>${n}</b> ` +
      (destList(n).map(d => `<span class="obp-stgc${base(n).includes(d) ? '' : ' new'}" title="${base(n).includes(d) ? 'Del script' : 'Agregado desde el panel'}">${esc(d)}` +
        `<button data-a="stgdel" data-n="${n}" data-d="${esc(d)}" title="Quitar STG-${esc(d)} de ${n}">✕</button></span>`).join('') || '<i>sin Stages</i>') +
      `</div>`).join('') +
      CONFIG.SITES.map(n => (P.stgDel && P.stgDel[n] && P.stgDel[n].length
        ? `<div class="obp-sub">Quitados de ${n}: ${P.stgDel[n].map(esc).join(', ')}</div>` : '')).join('');
  }

  function stgAdd() {
    const inp = S.panel.querySelector('#obp-stgnew');
    const code = (inp.value || '').trim().toUpperCase().replace(/^STG-/, '');
    const sel = S.panel.querySelector('#obp-stgnode').value;
    if (!/^[A-Z0-9]{3,6}$/.test(code)) { toast('Código no válido: usa de 3 a 6 letras o números (p. ej. SXX9)'); return; }
    const nodes = sel === '*' ? CONFIG.SITES.slice() : [sel];
    const already = nodes.filter(n => destList(n).includes(code));
    if (already.length === nodes.length) { toast(`STG-${code} ya está en ${already.join(' y ')}`); return; }
    P.stgAdd = P.stgAdd || {}; P.stgDel = P.stgDel || {};
    nodes.forEach(n => {
      P.stgDel[n] = (P.stgDel[n] || []).filter(d => d !== code);
      if (!(CONFIG.DESTINATIONS[n] || []).includes(code) && !(P.stgAdd[n] || []).includes(code)) {
        P.stgAdd[n] = (P.stgAdd[n] || []).concat(code);
      }
    });
    savePrefs();          // primero guardar (la lista se lee del almacenamiento compartido)…
    resetDestCache();     // …y luego recalcularla
    const added = nodes.filter(n => destList(n).includes(code) && !already.includes(n));
    inp.value = '';
    renderStgList();
    S.stgHtml = '';
    renderStages();
    BUG.info('stg', `Stage agregado desde el panel: STG-${code} (${added.join(', ')})`);
    toast(`📦 STG-${code} agregado en ${added.join(' y ')} · se consulta en la próxima actualización`);
    refreshStages('directa', true).then(schedule);   // respeta el límite de 1 min y la pausa por 429
  }

  function stgDel(n, d) {
    if (!n || !d) return;
    if (!confirm(`¿Quitar STG-${d} de ${n}?`)) return;
    P.stgAdd = P.stgAdd || {}; P.stgDel = P.stgDel || {};
    P.stgAdd[n] = (P.stgAdd[n] || []).filter(x => x !== d);
    if ((CONFIG.DESTINATIONS[n] || []).includes(d) && !(P.stgDel[n] || []).includes(d)) P.stgDel[n] = (P.stgDel[n] || []).concat(d);
    savePrefs();
    resetDestCache();
    renderStgList();
    S.stgHtml = '';
    renderStages();
    BUG.info('stg', `Stage quitado desde el panel: STG-${d} (${n})`);
    toast(`STG-${d} quitado de ${n}`);
  }

  function renderRemote() {
    const p = S.panel;
    if (!p) return;
    const box = p.querySelector('#obp-remote');
    const strip = p.querySelector('#obp-xstrip');
    const other = otherNodes()[0];
    const r = S.remote;
    let html = S.node
      ? `🏷 Esta pestaña: <b>${esc(S.node)}</b> <small>(${esc(S.nodeSrc)})</small>`
      : '🏷 Esta pestaña: <b class="bad">nodo no detectado</b>, elígelo arriba';
    let rUrg = 0;
    strip.className = 'obp-xstrip';
    if (other && !P.alerts.cross) {
      html += `<br>🔁 ${esc(other)}: alertas del otro nodo apagadas (🔔 Alertas)`;
    } else if (other && !r) {
      const any = GM_getValue(snapKey(other), null);
      html += `<br>🔁 ${esc(other)}: ${any ? `sin datos recientes (último hace ${ageMin(any.updated)} min)` : 'sin datos'}.` +
              ` Abre SSP Outbound de ${esc(other)} en otra pestaña.`;
      strip.textContent = `🔁 ${other}: sin datos · abre SSP Outbound de ${other} en otra pestaña`;
      strip.classList.add('on');
    } else if (r) {
      const now = Date.now();
      const lt = u => (u.lim != null ? u.lim : u.cpt);
      const act = r.units.filter(u => !u.done && lt(u) != null)
        .map(u => Object.assign({}, u, { min: (lt(u) - now) / 60000 })).sort((a, b) => a.min - b.min);
      const nOver = act.filter(u => u.min < 0).length;
      const nRed = act.filter(u => u.min >= 0 && u.min < CONFIG.RED_MAX).length;
      const nRlb = act.filter(u => u.rlb).length;
      rUrg = nOver + nRed;
      html += `<br>🔁 <b>${esc(r.node)}</b>: ${r.units.length} cargas · <b style="color:#7f0000">${nOver} vencidas</b> · ` +
              `<b style="color:#e53935">${nRed} en rojo</b> · ${nRlb} RLB1 · ${S.multi} multi · act. ${fmtHM(new Date(r.updated))}`;
      const top = act.filter(u => u.min < CONFIG.YELLOW_MAX).slice(0, 6);
      if (top.length) {
        html += '<div class="obp-rl">' + top.map(u =>
          `<div><span class="obp-pill u-${urgency(u.min)}">${fmtDiff(u.min)}</span> ${esc(u.vrid || u.id)} · ${esc(u.dest)}` +
          `${u.rlb ? ' <span class="obp-rlbn">RLB1</span>' : ''}` +
          `${u.vrid && S.localVrids.has(u.vrid) ? ' <span class="obp-mtag">⇄ MULTI</span>' : ''}</div>`).join('') + '</div>';
      }
      strip.textContent = `🔁 ${r.node}: ${nOver} vencidas · ${nRed} en rojo · ${nRlb} RLB1 · ${S.multi} multi`;
      strip.classList.add('on');
      if (rUrg) strip.classList.add('warn');
    }
    box.innerHTML = html;
    const loc = S.res ? S.res.counts.over + S.res.counts.red : 0;
    p.querySelector('#obp-bubn').textContent = loc + rUrg ? String(loc + rUrg) : '';
  }

  function renderBugCount() {
    const b = S.panel && S.panel.querySelector('#obp-bugbtn');
    if (!b) return;
    const n = BUG.issues();
    b.textContent = `🐞 ${n}`;
    b.classList.toggle('has', n > 0);
  }

  function renderBugs() {
    renderBugCount();
    const box = S.panel && S.panel.querySelector('#obp-buglist');
    if (!box || P.tab !== 'bug') return;
    const list = BUG.list().slice(-30).reverse();
    box.innerHTML = list.length
      ? list.map(e => `<div class="${e.level}">${fmtHMS(new Date(e.t))} [${e.level}] ${esc(e.page)}/${esc(e.where)}: ${esc(e.msg)}${e.extra ? '\n   ' + esc(e.extra) : ''}</div>`).join('')
      : 'Sin errores registrados ✅';
  }

  function initOB() {
    ensureUniqueTab();
    buildPanel();
    BUG.onChange = renderBugs;

    // Avisos en pantalla
    bannerBox().addEventListener('click', guard('alert:banner', e => {
      const btn = e.target.closest('[data-al]');
      if (!btn) return;
      const act = btn.dataset.al;
      if (act === 'all') S.unacked = [];
      else {
        const a = S.unacked.find(x => x.key === btn.dataset.key);
        S.unacked = S.unacked.filter(x => x.key !== btn.dataset.key);
        if (act === 'ver' && a) jumpToId(a.rowId);
      }
      renderBanner();
      renderBell();
    }));
    // El navegador solo permite sonido después de una interacción: se desbloquea con el primer clic o tecla
    const unlock = () => { const c = audioCtx(); if (c && c.state === 'suspended') c.resume().catch(() => {}); };
    document.addEventListener('pointerdown', unlock, true);
    document.addEventListener('keydown', unlock, true);
    setInterval(guard('alert:title', titleTick), 1000);
    document.addEventListener('visibilitychange', guard('alert:title', titleTick));

    // Multi-nodo: avisar a la otra pestaña si esta queda visible u oculta (para no duplicar el sonido)
    document.addEventListener('visibilitychange', guard('cross:vis', () => {
      if (document.hidden) S.hiddenSince = Date.now();
      if (S.lastUnits) publishSnapshot(S.lastUnits, true);
    }));
    // Recarga opcional en segundo plano para que los datos de esta pestaña no se queden viejos
    setInterval(guard('cross:bgReload', () => {
      const m = P.bgReloadMin;
      if (!m || !document.hidden) return;
      if (Date.now() - Math.max(S.hiddenSince || 0, S.reloadAt) > m * 60000) {
        S.reloadAt = Date.now();
        location.reload();
      }
    }), 30000);

    document.addEventListener('pointerdown', guard('ob:busy', e => {
      const t = e.target;
      if (!t || !t.closest || t.closest('#obp-panel')) return;
      if (!t.closest('table, .dataTables_wrapper')) return;
      S.busyUntil = Date.now() + CONFIG.USER_PAUSE_MS;
      clearTimeout(S.busyTimer);
      S.busyTimer = setTimeout(schedule, CONFIG.USER_PAUSE_MS + 100);
    }), true);

    S.observer = new MutationObserver(guard('ob:observer', muts => {
      if (muts.every(m => S.panel.contains(m.target) ||
          (m.target.closest && m.target.closest('.obp-toast, #obp-alerts')) ||
          [...m.addedNodes, ...m.removedNodes].every(n => n.nodeType === 1 && n.matches && n.matches('.obp-toast, #obp-alerts')))) return;
      schedule();
    }));
    S.observer.observe(document.body, { childList: true, subtree: true });

    if (typeof GM_addValueChangeListener === 'function') {
      GM_addValueChangeListener(K.stages, () => schedule());
      GM_addValueChangeListener(K.dep, (name, oldV, v, remote) => { if (remote) renderDeparted(); });
      GM_addValueChangeListener(K.notes, (name, oldV, v, remote) => { if (remote) renderDeparted(); });
      // Cargas publicadas por la pestaña del otro nodo
      CONFIG.SITES.forEach(n => GM_addValueChangeListener(snapKey(n), (name, oldV, v, remote) => {
        if (remote && v && v.tab !== S.tabId && v.node !== S.node) schedule();
      }));
      // Alertas generadas en la otra pestaña → también se muestran aquí
      GM_addValueChangeListener(K.feed, guard('alert:feed', (name, oldV, v, remote) => {
        if (!remote || !v || v.from === S.tabId || !P.alerts.on || !P.alerts.cross) return;
        if (!v.t || v.t <= S.lastFeedT || Date.now() - v.t > 60000) return;
        S.lastFeedT = v.t;
        const fix = a => Object.assign({}, a, { rowId: a.rowId && S.rowById.has(a.rowId) ? a.rowId : null });
        raise((v.list || []).map(fix), (v.hist || []).map(fix), v);
      }));
      // Preferencias de alertas cambiadas en la otra pestaña
      GM_addValueChangeListener(K.prefs, guard('prefs:sync', (name, oldV, v, remote) => {
        if (!remote || !v) return;
        P.alerts = Object.assign({}, DEF_ALERTS, v.alerts || {});
        P.snoozeUntil = v.snoozeUntil || 0;
        P.bgReloadMin = v.bgReloadMin || 0;
        if (v.stgMin !== undefined) P.stgMin = v.stgMin;
        if (v.limitMode && v.limitMode !== P.limitMode) { P.limitMode = v.limitMode; S.snapSig = ''; schedule(); }
        if (v.siteByStatus !== undefined && v.siteByStatus !== P.siteByStatus) { P.siteByStatus = v.siteByStatus; S.snapSig = ''; schedule(); }
        P.stgAdd = v.stgAdd || {};
        P.stgDel = v.stgDel || {};
        resetDestCache();
        renderStgList();
        applyPanelPrefs();
      }));
      GM_addValueChangeListener(K.token, (name, oldV, newV, remote) => {
        if (remote && newV && !newV.invalid) refreshStages('directa', true).then(schedule);
      });
    }

    const tick = guard('ob:stagesTick', () => { refreshStages('directa', false).then(schedule); });
    setInterval(guard('ob:recalc', applyOB), CONFIG.RECALC_MS);
    setInterval(tick, 60000);   // revisa cada minuto; consulta Tantei solo cuando toca (ver ⚙ Control)
    applyOB();
    tick();
    BUG.info('ob', `Script v${VERSION} iniciado`);
    updWelcome();
    renderUpdate();
    setTimeout(guard('upd:first', () => checkUpdates(false)), 15000);       // primera revisión 15 s después de cargar
    setInterval(guard('upd:tick', () => checkUpdates(false)), 30 * 60000);  // revisa cada 30 min si ya tocan las 6 h
    if (typeof GM_addValueChangeListener === 'function') {
      GM_addValueChangeListener(K.upd, (name, oldV, v, remote) => { if (remote) renderUpdate(); });
    }
  }


  /* =====================================================================
   *  REPORTE DE SALIDAS (Departed) POR TURNO
   * ===================================================================== */
  const SHIFT_NAMES = { D: 'Day', N: 'Night', F: 'Fuera de turno' };
  const atMin = (day, m) => { const x = new Date(day); x.setHours(0, m, 0, 0); return x; };

  function shiftOf(ts) {
    const d = new Date(ts);
    const mins = d.getHours() * 60 + d.getMinutes();
    const day = new Date(d);
    day.setHours(0, 0, 0, 0);
    let type;
    if (mins >= CONFIG.SHIFT_DAY_START && mins < CONFIG.SHIFT_DAY_END) type = 'D';
    else if (mins >= CONFIG.SHIFT_DAY_END) type = 'N';
    else if (mins < CONFIG.SHIFT_NIGHT_END) { type = 'N'; day.setDate(day.getDate() - 1); }
    else type = 'F';
    const start = type === 'D' ? atMin(day, CONFIG.SHIFT_DAY_START)
                : type === 'N' ? atMin(day, CONFIG.SHIFT_DAY_END) : atMin(day, CONFIG.SHIFT_NIGHT_END);
    const end = type === 'D' ? atMin(day, CONFIG.SHIFT_DAY_END)
              : type === 'N' ? atMin(day, 24 * 60 + CONFIG.SHIFT_NIGHT_END) : atMin(day, CONFIG.SHIFT_DAY_START);
    return { key: `${fmtDate(day)}-${type}`, type, start: start.getTime(), end: end.getTime(), date: fmtDate(day) };
  }
  const shiftLabel = sh => `${SHIFT_NAMES[sh.type]} ${sh.date} · ${fmtHM(new Date(sh.start))}–${fmtHM(new Date(sh.end))}`;
  const depDB = () => { const o = GM_getValue(K.dep, {}); return o && typeof o === 'object' ? o : {}; };

  // Guarda cada VRID una sola vez. Solo lee/escribe el almacenamiento si hay algo nuevo o cambió su ADT.
  function recordDepartures(list) {
    if (!P.depOn || !list.length) return;
    const fresh = list.filter(u => S.depSeen.get(u.v) !== `${u.n}|${u.adt || ''}`);
    if (!fresh.length) return;
    const db = depDB();
    let changed = false;
    fresh.forEach(u => {
      let prev = null, prevKey = null;
      for (const k in db) { if (db[k].units && db[k].units[u.v]) { prev = db[k].units[u.v]; prevKey = k; break; } }
      // Multi-picking: mismo VRID en TLC1 y QYY7 = UNA sola salida. Se combinan los datos de ambos nodos.
      const nodes = prev && prev.n ? (u.n && !prev.n.split('+').includes(u.n) ? `${prev.n}+${u.n}` : prev.n) : u.n;
      const adts = [u.adt, prev && prev.adt].filter(Boolean);
      const rec = {
        d: u.d || (prev && prev.d) || '',
        n: nodes,
        car: u.car || (prev && prev.car) || '',
        rlb: u.rlb && (!prev || prev.rlb) ? 1 : 0,           // RLB1 solo si ningún nodo tiene carrier
        cpt: (prev && prev.cpt) || u.cpt,
        sdt: (prev && prev.sdt) || u.sdt || null,
        // Límite de carga con que salió: el más temprano de los nodos (multi-picking)
        ...(() => {
          const ls = [[u.lim, u.ls], [prev && prev.lim, prev && prev.ls]].filter(x => x[0]).sort((a, b) => a[0] - b[0]);
          return ls.length ? { lim: ls[0][0], ls: ls[0][1] || 'CPT' } : { lim: null, ls: '' };
        })(),
        adt: adts.length ? Math.max(...adts) : null,          // si los ADT difieren, cuenta la última salida del sitio
        seen: prev ? Math.min(prev.seen, u.seen) : u.seen,
        inf: u.inf && (!prev || prev.inf) ? 1 : 0,                       // 1 = detectada al desaparecer de la tabla
        up: Math.max(u.up || 0, (prev && prev.up) || 0) || null,         // a más tardar salió a esta hora
      };
      const sh = shiftOf(rec.adt || rec.seen);
      if (prevKey && prevKey !== sh.key) delete db[prevKey].units[u.v];
      const box = db[sh.key] || (db[sh.key] = { key: sh.key, type: sh.type, start: sh.start, end: sh.end, date: sh.date, units: {} });
      if (!prev || JSON.stringify(prev) !== JSON.stringify(rec) || prevKey !== sh.key) { box.units[u.v] = rec; changed = true; }
      S.depSeen.set(u.v, `${u.n}|${u.adt || ''}`);
      if (!prev) BUG.info('dep', `Salida registrada: ${u.v} (${u.n || '?'} → ${u.d || '?'})`);
    });
    const limit = Date.now() - CONFIG.DEP_KEEP_H * 3600000;
    for (const k of Object.keys(db)) if (!db[k] || db[k].end < limit) { delete db[k]; changed = true; }
    if (!changed) return;
    GM_setValue(K.dep, db);
    renderDeparted();
  }

  // SSP quita la unidad de la tabla cuando sale. Se vigilan las unidades en carga / cargadas y, si desaparecen
  // en 2 lecturas seguidas (≥45 s), se registran como salida con la hora en que se vieron por última vez.
  function watchDepartures(rows, h) {
    if (!P.depOn || !S.node || !S.nodeOk) return;
    const key = K.dw + S.node;
    const W = GM_getValue(key, {}) || {};
    const now = Date.now();
    let changed = false;
    const out = [];
    for (const [v, u] of rows) {
      const elig = CONFIG.DEP_WATCH_REGEX.test(u.st) && !CONFIG.DEP_WATCH_EXCLUDE.test(u.st);
      const w = W[v];
      if (elig) {
        S.dwLast.set(v, now);
        if (!w || w.st !== u.st || w.adt !== u.adt || w.lim !== u.lim || w.miss || now - w.last > 120000) {
          W[v] = { st: u.st, d: u.d, car: u.car, rlb: u.rlb ? 1 : 0, cpt: u.cpt, sdt: u.sdt, lim: u.lim, ls: u.ls,
                   adt: u.adt, last: now, miss: 0, first: 0 };
          changed = true;
        }
      } else if (w) { delete W[v]; S.dwLast.delete(v); changed = true; }   // regresó a Scheduled / Ready: dejar de vigilar
    }
    const missing = Object.keys(W).filter(v => !rows.has(v));
    if (!h.ok) {
      if ((h.paged || h.dropped) && missing.length) {
        // La vista cambió (filtro, paginación o recarga parcial): olvidar sin contar
        missing.forEach(v => { delete W[v]; S.dwLast.delete(v); });
        changed = true;
        if (h.paged && now - S.dwWarn > 30 * 60000) {
          S.dwWarn = now;
          BUG.warn('dep', 'La tabla está paginada: no se registran salidas hasta que se vean todas las filas');
        }
      }
    } else {
      for (const v of missing) {
        const w = W[v];
        const last = Math.max(w.last, S.dwLast.get(v) || 0);
        if (now - last > CONFIG.DEP_WATCH_MAX_H * 3600000) { delete W[v]; changed = true; continue; }
        w.miss = (w.miss || 0) + 1;
        if (!w.first) w.first = now;
        changed = true;
        // Multi-picking: si sigue activa en el otro nodo, todavía no salió del sitio → esperar
        const stillOther = S.remote && S.remote.units && S.remote.units.some(x => x.vrid === v && !x.done);
        if (stillOther) continue;
        if (w.miss >= CONFIG.DEP_GONE_READS && now - w.first >= CONFIG.DEP_GONE_MS) {
          out.push({ v, n: S.node, d: w.d, rlb: !!w.rlb, car: w.car, cpt: w.cpt, sdt: w.sdt || null, lim: w.lim || null, ls: w.ls || '',
                     adt: w.adt || last, up: w.adt ? null : now, inf: w.adt ? 0 : 1, seen: last });
          delete W[v];
          S.dwLast.delete(v);
        }
      }
    }
    if (changed) GM_setValue(key, W);
    if (out.length) {
      BUG.info('dep', `${out.length} salida(s) detectada(s) en ${S.node}: ${out.map(o => o.v).join(', ')}`);
      recordDepartures(out);
    }
  }

  /* ---------- Notas por VRID (razón de late depart) ---------- */
  const depNotes = () => { const o = GM_getValue(K.notes, {}); return o && typeof o === 'object' ? o : {}; };
  function setNote(v, text) {
    const N = depNotes();
    const t = String(text || '').replace(/\s+/g, ' ').trim().slice(0, 200);
    if (t) N[v] = { t, at: Date.now() }; else delete N[v];
    const limit = Date.now() - (CONFIG.DEP_KEEP_H + 24) * 3600000;
    for (const k of Object.keys(N)) if (!N[k] || N[k].at < limit) delete N[k];
    GM_setValue(K.notes, N);
    BUG.info('dep:note', t ? `Nota en ${v}: ${t}` : `Nota borrada en ${v}`);
  }
  function noteSuggestions() {   // notas ya usadas, la más reciente primero
    const seen = new Set();
    return Object.values(depNotes()).sort((a, b) => b.at - a.at).map(n => n.t)
      .filter(t => { const k = t.toLowerCase(); if (seen.has(k)) return false; seen.add(k); return true; }).slice(0, 15);
  }

  function depSummary(key) {
    const db = depDB();
    const cur = shiftOf(Date.now());
    const meta = db[key] || (key === cur.key ? cur : null);
    if (!meta) return null;
    const tol = CONFIG.DEP_TOLERANCE_MIN * 60000;
    const notes = depNotes();
    const lateVs = (u, ref) => {                                        // null = no se puede saber
      if (!u.adt || !ref) return null;
      const lim = ref + tol;
      if (!u.inf || !u.up || u.up - u.adt <= CONFIG.DEP_EXACT_GAP_MS) return u.adt > lim;
      if (u.adt > lim) return true;        // seguía en la tabla después del límite
      if (u.up <= lim) return false;       // ya no estaba antes del límite
      return null;
    };
    const units = Object.entries((db[key] && db[key].units) || {}).map(([v, u]) => {
      const t = u.adt || u.seen;
      const late = lateVs(u, u.cpt);
      const bySdt = u.ls === 'SDT' && !!u.lim && !!u.cpt && Math.abs(u.lim - u.cpt) > CONFIG.SDT_DIFF_MIN * 60000;
      const lateL = bySdt ? lateVs(u, u.lim) : late;
      return Object.assign({ v, t, late, bySdt, lateL,
        lateMin: u.adt && u.cpt ? Math.round((u.adt - u.cpt) / 60000) : null,
        lateLMin: u.adt && (bySdt ? u.lim : u.cpt) ? Math.round((u.adt - (bySdt ? u.lim : u.cpt)) / 60000) : null,
        note: notes[v] ? notes[v].t : '', noteAt: notes[v] ? notes[v].at : null }, u);
    }).sort((a, b) => a.t - b.t);
    const R = { meta, cur: key === cur.key, units, total: units.length,
                ontime: units.filter(u => u.late === false).length, late: units.filter(u => u.late === true).length,
                noadt: units.filter(u => u.late === null).length, inf: units.filter(u => u.inf).length, multi: units.filter(u => (u.n || '').includes('+')).length,
                bySdt: units.filter(u => u.bySdt).length, lateSdt: units.filter(u => u.bySdt && u.lateL === true).length,
                anyLate: units.filter(u => u.late === true || u.lateL === true).length,
                noNote: units.filter(u => (u.late === true || u.lateL === true) && !u.note).length,
                notes: units.filter(u => u.note).length };
    const evals = R.ontime + R.late;
    R.pct = evals ? Math.round(R.ontime / evals * 100) : null;
    const dm = {};
    units.forEach(u => {
      const x = dm[u.d || '?'] || (dm[u.d || '?'] = { d: u.d || '?', n: 0, ok: 0, late: 0 });
      x.n++;
      if (u.late === true) x.late++; else if (u.late === false) x.ok++;
    });
    R.byDest = Object.values(dm).sort((a, b) => b.n - a.n || a.d.localeCompare(b.d));
    R.byHour = [];
    for (let t = meta.start; t < meta.end; t += 3600000) R.byHour.push({ h: fmtHM(new Date(t)), n: 0, late: 0 });
    units.forEach(u => {
      const i = Math.floor((u.t - meta.start) / 3600000);
      if (i >= 0 && i < R.byHour.length) { R.byHour[i].n++; if (u.late === true) R.byHour[i].late++; }
    });
    return R;
  }

  function depShiftKeys() {
    const db = depDB();
    const cur = shiftOf(Date.now()).key;
    const keys = Object.keys(db).filter(k => k !== cur).sort((a, b) => db[b].start - db[a].start);
    return [cur].concat(keys);
  }

  const depSelKey = () => {
    const keys = depShiftKeys();
    return P.depShift && keys.includes(P.depShift) ? P.depShift : keys[0];
  };

  const lateTxt = u => (u.late === true ? `Tarde +${fmtDiff(u.lateMin)}` : u.late === false ? 'A tiempo' : 'Sin hora exacta') +
    (u.inf ? ' · detectada' : '');
  const lateLTxt = u => (!u.bySdt ? 'Igual que CPT'
    : u.lateL === true ? `Tarde vs SDT +${fmtDiff(u.lateLMin)}` : u.lateL === false ? 'A tiempo vs SDT' : 'Sin hora exacta');
  const dt = ts => (ts ? `${fmtDate(new Date(ts))} ${fmtHM(new Date(ts))}` : '');
  const depAdtTxt = u => (u.adt ? `${u.inf ? '≈ ' : ''}${dt(u.adt)}` +
    (u.inf && u.up && u.up - u.adt > CONFIG.DEP_EXACT_GAP_MS ? ` a ${fmtHM(new Date(u.up))}` : '') : `(visto ${fmtHM(new Date(u.seen))})`);

  function renderDeparted() {
    const box = S.panel && S.panel.querySelector('#obp-depbox');
    if (!box || P.tab !== 'dep' || P.min) return;
    if (S.noteEdit && box.contains(document.activeElement)) return;   // no re-dibujar mientras escribes una nota
    const keys = depShiftKeys();
    const sel = depSelKey();
    const db = depDB();
    const R = depSummary(sel);
    const opts = keys.map(k => {
      const m = db[k] || shiftOf(Date.now());
      const n = db[k] ? Object.keys(db[k].units || {}).length : 0;
      return `<option value="${esc(k)}"${k === sel ? ' selected' : ''}>${esc(shiftLabel(m))}${k === keys[0] ? ' (en curso)' : ''} · ${n}</option>`;
    }).join('');
    let html = `<div class="obp-swrow"><label class="obp-sw"><input type="checkbox" data-pref="depOn"${P.depOn ? ' checked' : ''}><i></i>Registrar salidas</label></div>` +
               `<select data-depsel class="obp-depsel">${opts}</select>`;
    if (!R || !R.total) {
      html += `<div class="obp-info">${P.depOn ? 'Todavía no hay unidades Departed en este turno.' : 'El registro está apagado.'}` +
              ' Las salidas se registran mientras SSP Outbound esté abierto (una pestaña por nodo).</div>';
      box.innerHTML = html;
      return;
    }
    const left = R.cur ? Math.max(0, (R.meta.end - Date.now()) / 60000) : null;
    html += `<div class="obp-dk">
        <div><b>${R.total}</b><span>Salidas</span></div>
        <div class="ok"><b>${R.ontime}</b><span>A tiempo</span></div>
        <div class="bad"><b>${R.late}</b><span>Tarde</span></div>
        <div class="${R.pct === null ? '' : R.pct >= 95 ? 'ok' : R.pct >= 85 ? 'mid' : 'bad'}"><b>${R.pct === null ? '–' : R.pct + '%'}</b><span>% a tiempo</span></div>
      </div>
      <div class="obp-sub">${R.cur ? `Turno en curso · quedan ${fmtDiff(left)}` : 'Turno cerrado'} · a tiempo = ADT contra CPT` +
      `${R.inf ? ` · ${R.inf} detectadas al salir de la tabla` : ''}${R.noadt ? ` · ${R.noadt} sin hora exacta (no cuentan en %)` : ''}${R.multi ? ` · ${R.multi} multi-picking` : ''}</div>` +
      (R.bySdt ? `<div class="obp-sdtnote">⏱ ${R.bySdt} ${R.bySdt === 1 ? 'salió' : 'salieron'} con límite por SDT · ` +
        `<b>${R.lateSdt}</b> tarde contra el SDT (no cambia el % oficial)</div>` : '') +
      (R.noNote ? `<div class="obp-nonote" data-a="deplateonly">📝 <b>${R.noNote}</b> ${R.noNote === 1 ? 'salida tarde sin nota' : 'salidas tarde sin nota'} · clic para verlas</div>` : '');
    const maxH = Math.max(1, ...R.byHour.map(h => h.n));
    html += `<div class="obp-h">Salidas por hora</div><table class="obp-st obp-dh"><tr><th>Hora</th><th>Salidas</th><th>Tarde</th><th></th></tr>` +
      R.byHour.map(h => `<tr${h.n ? '' : ' class="e"'}><td>${h.h}</td><td>${h.n}</td><td class="${h.late ? 'lt' : ''}">${h.late}</td>` +
        `<td class="bar"><i style="width:${Math.round(h.n / maxH * 100)}%"></i><i class="l" style="width:${Math.round(h.late / maxH * 100)}%"></i></td></tr>`).join('') +
      '</table>';
    html += `<div class="obp-h">Salidas por destino</div><table class="obp-st"><tr><th>Destino</th><th>Salidas</th><th>A tiempo</th><th>Tarde</th></tr>` +
      R.byDest.map(x => `<tr><td><b>${esc(x.d)}</b></td><td>${x.n}</td><td>${x.ok}</td><td class="${x.late ? 'lt' : ''}">${x.late}</td></tr>`).join('') +
      '</table>';
    // Detalle con notas
    const list = R.units.filter(u => !P.depOnlyLate || u.late === true || u.lateL === true).slice().reverse();
    html += `<div class="obp-h obp-hrow"><span>Detalle de salidas y notas</span>` +
      `<label class="obp-sw sm"><input type="checkbox" data-pref="depOnlyLate"${P.depOnlyLate ? ' checked' : ''}><i></i>Solo tarde</label></div>`;
    html += `<datalist id="obp-notesug">${noteSuggestions().map(t => `<option value="${esc(t)}">`).join('')}</datalist>`;
    html += '<div class="obp-dlist">' + (list.length ? list.map(u => {
      const pill = u.late === true ? `<span class="obp-pill u-red">+${fmtDiff(u.lateMin)}</span>`
        : u.lateL === true ? `<span class="obp-pill u-sdt" title="A tiempo contra el CPT, tarde contra el SDT">SDT +${fmtDiff(u.lateLMin)}</span>`
        : u.late === false ? '<span class="obp-pill u-green">A tiempo</span>' : '<span class="obp-pill">¿?</span>';
      const times = `ADT ${u.adt ? (u.inf ? '≈' : '') + fmtHM(new Date(u.adt)) : '-'} · CPT ${u.cpt ? fmtHM(new Date(u.cpt)) : '-'}` +
        (u.bySdt ? ` · <b class="sdt">SDT ${fmtHM(new Date(u.lim))}</b>` : '');
      const needs = (u.late === true || u.lateL === true) && !u.note;
      let l2;
      if (S.noteEdit === u.v) {
        l2 = `<div class="obp-nedit"><input id="obp-noteinp" list="obp-notesug" maxlength="200" placeholder="Razón del late depart…" value="${esc(u.note)}">` +
          `<button class="obp-btn pri" data-a="notesave" data-v="${esc(u.v)}">Guardar</button>` +
          `<button class="obp-btn" data-a="notecancel">✕</button></div>`;
      } else if (u.note) {
        l2 = `<div class="obp-ntxt" data-a="noteedit" data-v="${esc(u.v)}" title="Clic para editar">📝 ${esc(u.note)}</div>`;
      } else {
        l2 = `<button class="obp-nbtn${needs ? ' need' : ''}" data-a="noteedit" data-v="${esc(u.v)}">+ Nota</button>`;
      }
      return `<div class="obp-dr${needs ? ' need' : ''}"><div class="l1">${pill} <b>${esc(u.v)}</b> · ${esc(u.d || '?')}` +
        `${(u.n || '').includes('+') ? ' <span class="obp-mtag">⇄</span>' : ''}<span class="tm">${times}</span></div>${l2}</div>`;
    }).join('') : `<div class="obp-sub" style="padding:8px">${P.depOnlyLate ? 'Sin salidas tarde en este turno ✅' : 'Sin salidas'}</div>`) + '</div>';
    html += `<div class="obp-row"><button class="obp-btn pri" data-a="depcopy">📋 Copiar</button>` +
      `<button class="obp-btn" data-a="depcsv">📄 CSV</button><button class="obp-btn" data-a="depxls">📊 Excel</button></div>`;
    const sc = box.querySelector('.obp-dlist');
    const top = sc ? sc.scrollTop : 0;
    box.innerHTML = html;
    const sc2 = box.querySelector('.obp-dlist');
    if (sc2) sc2.scrollTop = top;
    const inp = box.querySelector('#obp-noteinp');
    if (inp) { inp.focus(); inp.setSelectionRange(inp.value.length, inp.value.length); }
  }

  function depRows(R) {
    return R.units.map(u => [u.v, u.n || '', u.d || '', u.car || '', u.rlb ? 'Sí' : '',
      dt(u.cpt), dt(u.sdt), u.lim ? `${u.ls || 'CPT'} ${dt(u.lim)}` : '', depAdtTxt(u),
      lateTxt(u), lateLTxt(u), u.note || '']);
  }
  const DEP_COLS = ['VRID', 'Nodo', 'Destino', 'Carrier', 'RLB1', 'CPT', 'SDT', 'Límite de carga', 'ADT',
                    'Estado (vs CPT)', 'Estado vs límite', 'Nota'];

  function depCsv() {
    const R = depSummary(depSelKey());
    if (!R || !R.total) { toast('No hay salidas en este turno'); return; }
    const q = v => { const t = String(v == null ? '' : v); return /[",\n\r]/.test(t) ? `"${t.replace(/"/g, '""')}"` : t; };
    const head = ['Turno', 'VRID', 'Nodo', 'Destino', 'Carrier', 'RLB1', 'CPT', 'SDT', 'Límite de carga', 'Fuente del límite',
                  'ADT', 'ADT aproximado', 'Estado (vs CPT)', 'Min vs CPT', 'Estado vs límite', 'Min vs límite', 'Nota', 'Nota registrada'];
    const turno = shiftLabel(R.meta);
    const rows = R.units.map(u => [turno, u.v, u.n || '', u.d || '', u.car || '', u.rlb ? 'Sí' : 'No',
      dt(u.cpt), dt(u.sdt), dt(u.lim), u.ls || (u.cpt ? 'CPT' : ''),
      u.adt ? dt(u.adt) : '', u.inf ? (u.up && u.up - u.adt > CONFIG.DEP_EXACT_GAP_MS ? `Sí (a más tardar ${fmtHM(new Date(u.up))})` : 'Sí') : 'No',
      u.late === true ? 'Tarde' : u.late === false ? 'A tiempo' : 'Sin hora exacta', u.lateMin == null ? '' : u.lateMin,
      !u.bySdt ? 'Igual que CPT' : u.lateL === true ? 'Tarde' : u.lateL === false ? 'A tiempo' : 'Sin hora exacta',
      u.bySdt && u.lateLMin != null ? u.lateLMin : '', u.note || '', u.noteAt ? dt(u.noteAt) : '']);
    const csv = '\uFEFF' + [head].concat(rows).map(r => r.map(q).join(',')).join('\r\n');
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([csv], { type: 'text/csv;charset=utf-8' }));
    a.download = `Salidas_${R.meta.date}_${SHIFT_NAMES[R.meta.type].replace(/\s+/g, '_')}.csv`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 5000);
    toast(`📄 CSV descargado${R.noNote ? ` · ${R.noNote} tarde sin nota` : ''}`);
  }

  function depCopy() {
    const R = depSummary(depSelKey());
    if (!R || !R.total) { toast('No hay salidas en este turno'); return; }
    const L = [`Reporte de salidas · ${shiftLabel(R.meta)}${R.cur ? ' (en curso)' : ''}`,
      `Salidas: ${R.total} · A tiempo: ${R.ontime} · Tarde: ${R.late} · % a tiempo: ${R.pct === null ? '-' : R.pct + '%'}` +
      `${R.noadt ? ` · Sin hora exacta: ${R.noadt}` : ''}` +
      `${R.inf ? ` · Detectadas al salir de la tabla: ${R.inf} (ADT ≈ última vez vista)` : ''}` +
      `${R.bySdt ? ` · Con límite por SDT: ${R.bySdt} (${R.lateSdt} tarde vs SDT)` : ''}` +
      `${R.anyLate ? ` · Notas: ${R.notes}${R.noNote ? `, ${R.noNote} tarde sin nota` : ''}` : ''}`, '',
      'Por hora', 'Hora\tSalidas\tTarde', ...R.byHour.map(h => `${h.h}\t${h.n}\t${h.late}`), '',
      'Por destino', 'Destino\tSalidas\tA tiempo\tTarde', ...R.byDest.map(x => `${x.d}\t${x.n}\t${x.ok}\t${x.late}`), '',
      'Detalle', DEP_COLS.join('\t'), ...depRows(R).map(r => r.join('\t')), '',
      `Generado ${fmtDate(new Date())} ${fmtHMS(new Date())} · OB-PRIO v${VERSION}`];
    copyText(L.join('\n')).then(() => toast('📋 Reporte de salidas copiado')).catch(e => BUG.error('dep:copy', e));
  }

  function depExcel() {
    const R = depSummary(depSelKey());
    if (!R || !R.total) { toast('No hay salidas en este turno'); return; }
    const tbl = (head, rows, title) => `<h3>${esc(title)}</h3><table><tr>${head.map(h => `<th>${esc(h)}</th>`).join('')}</tr>` +
      rows.map(r => `<tr>${r.map(c => `<td>${esc(c)}</td>`).join('')}</tr>`).join('') + '</table><br>';
    const html = '<html><head><meta charset="UTF-8"><style>td,th{padding:4px 8px;border:1px solid #ccc;font-family:Arial;font-size:11px}' +
      'th{background:#232f3e;color:#fff}h2,h3{font-family:Arial}</style></head><body>' +
      `<h2>Reporte de salidas · ${esc(shiftLabel(R.meta))}${R.cur ? ' (en curso)' : ''}</h2>` +
      tbl(['Salidas', 'A tiempo', 'Tarde', '% a tiempo', 'Sin hora exacta', 'Multi-picking', 'Límite por SDT', 'Tarde vs SDT', 'Tarde sin nota'],
          [[R.total, R.ontime, R.late, R.pct === null ? '-' : R.pct + '%', R.noadt, R.multi, R.bySdt, R.lateSdt, R.noNote]], 'Resumen') +
      tbl(['Hora', 'Salidas', 'Tarde'], R.byHour.map(h => [h.h, h.n, h.late]), 'Por hora') +
      tbl(['Destino', 'Salidas', 'A tiempo', 'Tarde'], R.byDest.map(x => [x.d, x.n, x.ok, x.late]), 'Por destino') +
      tbl(DEP_COLS, depRows(R), 'Detalle') + '</body></html>';
    const a = document.createElement('a');
    a.href = URL.createObjectURL(new Blob([html], { type: 'application/vnd.ms-excel' }));
    a.download = `Salidas_${R.meta.date}_${SHIFT_NAMES[R.meta.type].replace(/\s+/g, '_')}.xls`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 5000);
    toast('📊 Excel descargado');
  }

  const UPD_CSS = `
    .obp-updbox { margin-top:10px; padding:8px 9px; border:1px solid #e2e8f0; border-radius:9px; background:#fff; }
    .obp-updbox b.new { color:#0b7a3e; }
    .obp-updbox .ok { color:#16a34a; font-weight:600; }
    .obp-updbox .bad { color:#dc2626; font-weight:600; font-size:11px; }
    .obp-updbox .obp-row { margin-top:6px; }
    .obp-updbox .obp-btn[disabled] { opacity:.5; cursor:default; }
    .obp-updnotes { margin:6px 0 0; padding-left:16px; color:#334155; font-size:11px; max-height:110px; overflow:auto; }
    .obp-updnotes li { margin:1px 0; }
    .obp-tabs button.upd { position:relative; }
    .obp-tabs button.upd::after { content:'⬆'; position:absolute; top:-5px; right:-2px; font-size:9px; line-height:14px;
      width:14px; height:14px; border-radius:50%; background:#16a34a; color:#fff; }
    .obp-bubble.upd::before { content:'⬆'; position:absolute; bottom:-5px; left:-5px; width:18px; height:18px; border-radius:50%;
      background:#16a34a; color:#fff; font-size:11px; line-height:18px; text-align:center; border:2px solid #fff; }
    .obp-al.t-upd { border-left-color:#16a34a; background:#f0fdf4; }
  `;

  const SDT_CSS = `
    td.sspcpt-sdtcell { outline:2px solid #ff6f00 !important; outline-offset:-2px; font-weight:700 !important; }
    tr.sspcpt-rlb td.sspcpt-sdtcell { outline-color:#ffd54f !important; }
    .sspcpt-badge.b-bysdt { box-shadow:inset 0 0 0 2px #ff6f00; }
    td.sspcpt-sdtcell.wait { outline-style:dashed !important; font-weight:600 !important; }
    .sspcpt-badge.b-sdtwait { background:#fff3e0 !important; color:#8a4b00 !important; border:1px dashed #ff6f00; }
    .obp-sdtcard { display:none; margin:-4px 0 10px; padding:6px 9px; border-radius:8px; cursor:pointer;
      background:#fff3e0; color:#8a4b00; border:1px solid #ffcc80; font-size:11px; font-weight:600; }
    .obp-sdtcard.on { display:block; }
    .obp-sdtcard:hover { background:#ffe8c7; }
  `;

  const STG_CSS = `
    .obp-stgtools { display:flex; gap:6px; margin-bottom:4px; }
    .obp-stgtools input { flex:1; min-width:0; border:1px solid #cbd5e1; border-radius:7px; padding:5px 8px;
      font:12px 'Segoe UI',Arial,sans-serif; color:#1e293b; background:#fff; }
    .obp-stgtools input:focus, #obp-stgnew:focus { outline:2px solid #ff9900; outline-offset:-1px; border-color:#ff9900; }
    .obp-stgscroll { max-height:250px; overflow:auto; border:1px solid #eef2f7; border-radius:8px; margin-top:4px;
      overscroll-behavior:contain; scrollbar-width:thin; }
    .obp-stgscroll .obp-st th { top:0; z-index:1; }
    .obp-stgscroll .obp-st tfoot td { position:sticky; bottom:0; background:#f8fafc; border-top:2px solid #232f3e; font-weight:700; }
    .obp-stgscroll::-webkit-scrollbar { width:7px; }
    .obp-stgscroll::-webkit-scrollbar-thumb { background:#cbd5e1; border-radius:4px; }
    .obp-st td.pend a { color:#94a3b8 !important; }
    .obp-st td.obp-empty { color:#94a3b8; font-weight:500; padding:12px; text-align:center !important; }
    .obp-stgadd { margin-top:8px; border-top:1px solid #eef2f7; padding-top:6px; }
    .obp-stgadd summary { cursor:pointer; font-weight:600; color:#475569; font-size:11.5px; padding:3px 0; }
    .obp-stgform { display:flex; gap:5px; margin:6px 0 2px; }
    #obp-stgnew { flex:1; min-width:0; border:1px solid #cbd5e1; border-radius:7px; padding:5px 8px; text-transform:uppercase;
      font:12px 'Segoe UI',Arial,sans-serif; }
    .obp-stgn { margin-top:6px; line-height:1.9; }
    .obp-stgn b { display:inline-block; min-width:38px; color:#334155; }
    .obp-stgc { display:inline-flex; align-items:center; gap:2px; margin:0 3px 3px 0; padding:0 2px 0 7px; border-radius:9px;
      background:#f1f5f9; border:1px solid #e2e8f0; font-size:10.5px; font-weight:600; color:#334155; }
    .obp-stgc.new { background:#fff4e5; border-color:#ffcc80; }
    .obp-stgc button { border:none; background:transparent; color:#94a3b8; cursor:pointer; font-size:10px; padding:0 4px; line-height:16px; }
    .obp-stgc button:hover { color:#dc2626; }
  `;

  const DEP_CSS = `
    .obp-tabs button { padding:6px 2px; font-size:11px; }
    .obp-depsel { width:100%; margin:4px 0 8px; padding:4px !important; }
    .obp-dk { display:grid; grid-template-columns:repeat(4,1fr); gap:5px; }
    .obp-dk div { background:#f1f5f9; border-radius:9px; padding:6px 7px; text-align:center; }
    .obp-dk b { display:block; font-size:17px; line-height:1.1; color:#0f172a; }
    .obp-dk span { font-size:9.5px; text-transform:uppercase; letter-spacing:.03em; color:#64748b; font-weight:600; }
    .obp-dk .ok { background:#e2f6e3; } .obp-dk .ok b { color:#1b5e20; }
    .obp-dk .bad { background:#ffe0e0; } .obp-dk .bad b { color:#9b1c1c; }
    .obp-dk .mid { background:#fff4c4; } .obp-dk .mid b { color:#6d4c00; }
    .obp-st td.lt { color:#dc2626; font-weight:800; }
    .obp-dh tr.e td { color:#cbd5e1; }
    .obp-dh td.bar { width:42%; position:relative; padding:0 6px; }
    .obp-dh td.bar i { display:block; height:7px; border-radius:4px; background:#0073bb; }
    .obp-dh td.bar i.l { background:#e53935; margin-top:2px; height:4px; }
    .obp-dh td.bar i[style="width:0%"] { display:none; }
    .obp-sdtnote { margin-top:6px; padding:5px 8px; border-radius:7px; background:#fff3e0; color:#8a4b00; font-size:11px; }
    .obp-nonote { margin-top:6px; padding:5px 8px; border-radius:7px; background:#ffe0e0; color:#9b1c1c; font-size:11px;
      font-weight:600; cursor:pointer; }
    .obp-nonote:hover { background:#ffd0d0; }
    .obp-hrow { display:flex; align-items:center; justify-content:space-between; }
    .obp-sw.sm { padding:0; font-size:10.5px; text-transform:none; letter-spacing:0; color:#475569; gap:6px; }
    .obp-sw.sm i { width:26px; height:15px; } .obp-sw.sm i::after { width:11px; height:11px; }
    .obp-sw.sm input:checked + i::after { left:13px; }
    .obp-dlist { max-height:230px; overflow:auto; border:1px solid #eef2f7; border-radius:8px; margin-top:4px;
      overscroll-behavior:contain; scrollbar-width:thin; }
    .obp-dr { padding:6px 8px; border-bottom:1px solid #f1f5f9; }
    .obp-dr:last-child { border-bottom:none; }
    .obp-dr.need { background:#fffafa; box-shadow:inset 3px 0 #e53935; }
    .obp-dr .l1 { display:flex; flex-wrap:wrap; align-items:center; gap:4px; font-size:11.5px; }
    .obp-dr .tm { margin-left:auto; color:#64748b; font-size:10.5px; }
    .obp-dr .tm b.sdt { color:#b45309; }
    .obp-pill.u-sdt { background:#ff6f00; }
    .obp-ntxt { margin-top:3px; font-size:11px; color:#334155; background:#f8fafc; border-radius:6px; padding:3px 7px; cursor:pointer; }
    .obp-ntxt:hover { background:#eef2f7; }
    .obp-nbtn { margin-top:3px; border:1px dashed #cbd5e1; background:#fff; border-radius:6px; padding:2px 8px; cursor:pointer;
      font:600 10.5px 'Segoe UI',Arial,sans-serif; color:#64748b; }
    .obp-nbtn.need { border-color:#e53935; color:#c62828; }
    .obp-nedit { display:flex; gap:4px; margin-top:4px; }
    .obp-nedit input { flex:1; min-width:0; border:1px solid #ff9900; border-radius:6px; padding:4px 7px; font:11.5px 'Segoe UI',Arial,sans-serif; }
    .obp-nedit .obp-btn { padding:3px 8px; }
  `;

  /* =====================================================================
   *  ACTUALIZACIONES DESDE GITHUB
   * ===================================================================== */
  const updState = () => { const o = GM_getValue(K.upd, {}); return o && typeof o === 'object' ? o : {}; };
  const setUpd = patch => { const u = Object.assign(updState(), patch); GM_setValue(K.upd, u); return u; };

  // Compara versiones por partes: 2.10 > 2.9, 3.0 > 2.9.1
  function cmpVer(a, b) {
    const pa = String(a || '0').split('.').map(x => parseInt(x, 10) || 0);
    const pb = String(b || '0').split('.').map(x => parseInt(x, 10) || 0);
    for (let i = 0; i < Math.max(pa.length, pb.length); i++) {
      const d = (pa[i] || 0) - (pb[i] || 0);
      if (d) return d > 0 ? 1 : -1;
    }
    return 0;
  }

  function fetchText(url) {
    return new Promise((resolve, reject) => {
      const u = url + (url.includes('?') ? '&' : '?') + 't=' + Date.now();   // evita la caché de GitHub
      if (typeof GM_xmlhttpRequest === 'function') {
        GM_xmlhttpRequest({
          method: 'GET', url: u, timeout: 15000, headers: { 'Cache-Control': 'no-cache' },
          onload: r => (r.status >= 200 && r.status < 300 ? resolve(r.responseText)
            : reject(Object.assign(new Error('HTTP ' + r.status), { status: r.status }))),
          onerror: () => reject(new Error('Sin conexión con GitHub')),
          ontimeout: () => reject(new Error('GitHub tardó demasiado en responder')),
        });
      } else {
        fetch(u, { cache: 'no-store' }).then(r => (r.ok ? r.text() : Promise.reject(Object.assign(new Error('HTTP ' + r.status), { status: r.status }))))
          .then(resolve, reject);
      }
    });
  }

  // Lee @version y las notas "CAMBIOS vX" del archivo publicado
  function parseRemote(text) {
    const m = /^\/\/\s*@version\s+(\S+)/m.exec(text);
    if (!m) return null;
    const ver = m[1];
    const notes = [];
    const re = /^ \* CAMBIOS v(\S+)\s*$/gm;
    let x;
    while ((x = re.exec(text))) {
      if (cmpVer(x[1], VERSION) <= 0) continue;               // solo lo que es nuevo para esta copia
      const block = text.slice(x.index + x[0].length).split(/\n \*\s*\n| \* CAMBIOS v|\*\//)[0];
      block.split('\n').map(l => l.replace(/^\s*\*\s*-?\s*/, '').trim()).filter(Boolean)
        .forEach(l => notes.push(`v${x[1]}: ${l}`));
    }
    return { ver, notes: notes.slice(0, 12) };
  }

  let updBusy = false;
  async function checkUpdates(manual) {
    if (updBusy) return;
    const st = updState();
    if (!manual && st.checked && Date.now() - st.checked < CONFIG.UPDATE_EVERY_H * 3600000) { renderUpdate(); return; }
    updBusy = true;
    setUpd({ checked: Date.now() });                           // reserva la revisión para que otra pestaña no la repita
    renderUpdate('Buscando…');
    try {
      const r = parseRemote(await fetchText(CONFIG.UPDATE_URL));
      if (!r) throw new Error('El archivo de GitHub no tiene @version');
      const u = setUpd({ remote: r.ver, notes: r.notes, err: '', checked: Date.now() });
      const cmp = cmpVer(r.ver, VERSION);
      if (cmp > 0) {
        if (u.notified !== r.ver) {
          setUpd({ notified: r.ver });
          raise([{ key: 'upd|' + r.ver, type: 'upd', title: `Nueva versión v${r.ver} disponible`,
                   text: (r.notes[0] || 'Ve a ⚙ Control → Buscar actualizaciones').replace(/^v[\d.]+:\s*/, ''), rowId: null }]);
        }
        if (manual) toast(`⬆ v${r.ver} disponible (tienes v${VERSION})`);
      } else if (manual) {
        toast(cmp === 0 ? `✅ Tienes la última versión (v${VERSION})` : `GitHub tiene v${r.ver} y esta copia es v${VERSION}: sube la versión nueva`);
      }
      BUG.info('upd', `GitHub: v${r.ver} · local: v${VERSION}`);
    } catch (e) {
      const msg = e.status === 404 ? 'No encontré el archivo en GitHub (revisa la ruta o que el repositorio sea accesible)'
                : e.message || String(e);
      setUpd({ err: msg, checked: Date.now() });
      BUG.warn('upd', `No se pudo revisar actualizaciones: ${msg}`);
      if (manual) toast(`⚠ ${msg}`);
    } finally {
      updBusy = false;
      renderUpdate();
    }
  }

  function installUpdate() {
    if (/\.user\.js(\?|$)/i.test(CONFIG.UPDATE_URL)) { window.open(CONFIG.UPDATE_URL, '_blank'); return; }
    // El archivo no termina en .user.js: Tampermonkey no abre el instalador desde el enlace,
    // pero sí actualiza con su propia revisión (usa @updateURL).
    const box = S.panel && S.panel.querySelector('#obp-updhow');
    if (box) box.hidden = false;
    toast('Tampermonkey → menú de la extensión → "Buscar actualizaciones de userscripts"');
  }

  function renderUpdate(busyMsg) {
    const p = S.panel;
    if (!p) return;
    const st = updState();
    const newer = st.remote && cmpVer(st.remote, VERSION) > 0;
    const tabBtn = p.querySelector('.obp-tabs button[data-t="ctl"]');
    if (tabBtn) tabBtn.classList.toggle('upd', !!newer);
    const bub = p.querySelector('.obp-bubble');
    if (bub) bub.classList.toggle('upd', !!newer);
    const box = p.querySelector('#obp-upd');
    if (!box) return;
    let status;
    if (busyMsg) status = `<span class="obp-sub">${esc(busyMsg)}</span>`;
    else if (st.err) status = `<span class="bad">⚠ ${esc(st.err)}</span>`;
    else if (!st.remote) status = '<span class="obp-sub">Sin revisar todavía</span>';
    else if (newer) status = `<b class="new">⬆ v${esc(st.remote)} disponible</b>`;
    else if (cmpVer(st.remote, VERSION) === 0) status = '<span class="ok">✅ Última versión</span>';
    else status = `<span class="obp-sub">GitHub tiene v${esc(st.remote)} (esta copia es más nueva: súbela)</span>`;
    box.innerHTML = `
      <div class="obp-swrow"><span>⬆ Versión <b>v${VERSION}</b></span>${status}</div>
      ${newer && st.notes && st.notes.length ? `<ul class="obp-updnotes">${st.notes.map(n => `<li>${esc(n)}</li>`).join('')}</ul>` : ''}
      <div class="obp-row">
        ${newer ? '<button class="obp-btn pri" data-a="updinstall">⬆ Instalar actualización</button>' : ''}
        <button class="obp-btn${newer ? '' : ' pri'}" data-a="updcheck"${busyMsg ? ' disabled' : ''}>🔄 Buscar actualizaciones</button>
        <button class="obp-btn" data-a="updpage" title="Abrir el archivo en GitHub">GitHub</button>
      </div>
      <div class="obp-info" id="obp-updhow" hidden>
        Para instalar: ícono de <b>Tampermonkey</b> en el navegador → <b>Buscar actualizaciones de userscripts</b>
        (o Panel de control → Utilidades). Luego recarga esta página.
      </div>
      <div class="obp-sub">${st.checked ? `Última revisión ${fmtHM(new Date(st.checked))}` : ''} · revisa sola cada ${CONFIG.UPDATE_EVERY_H} h</div>`;
  }

  // Aviso único después de actualizar
  function updWelcome() {
    const st = updState();
    if (st.ran && cmpVer(VERSION, st.ran) > 0) {
      const notes = (st.notes || []).filter(n => cmpVer(n.slice(1).split(':')[0], st.ran) > 0);
      toast(`✅ Actualizado a v${VERSION}`);
      BUG.info('upd', `Actualizado de v${st.ran} a v${VERSION}${notes.length ? ' · ' + notes.join(' | ') : ''}`);
    }
    if (st.ran !== VERSION) setUpd({ ran: VERSION });
  }

  /* ---------- Registro de peticiones de SSP (solo ruta y tamaño; nunca cuerpos ni encabezados) ---------- */
  function redactUrl(u) {
    try {
      const x = new URL(u, location.href);
      if (x.origin !== location.origin) return null;
      if (/\.(js|css|png|jpe?g|gif|svg|woff2?|ttf|ico|map)$/i.test(x.pathname)) return null;
      [...x.searchParams.keys()].forEach(k => { if (/token|csrf|auth|session|key|sig/i.test(k)) x.searchParams.set(k, '***'); });
      return (x.pathname + x.search).slice(0, 180);
    } catch (_) { return null; }
  }

  function hookNetOB() {
    const hook = function () {
      if (window.__obprioNet) return;
      window.__obprioNet = true;
      function rec(m, u, s, n) {
        try { window.postMessage({ __obprio: 'net', m: String(m || 'GET'), u: String(u || ''), s: s, n: n }, location.origin); } catch (e) {}
      }
      var of = window.fetch;
      if (of) {
        window.fetch = function (input, init) {
          var u = typeof input === 'string' ? input : (input && input.url) || '';
          var m = (init && init.method) || (input && input.method) || 'GET';
          return of.apply(this, arguments).then(function (r) {
            rec(m, u, r.status, +(r.headers.get('content-length') || -1));
            return r;
          });
        };
      }
      var oo = XMLHttpRequest.prototype.open, os = XMLHttpRequest.prototype.send;
      XMLHttpRequest.prototype.open = function (m, u) { this.__obp = [m, u]; return oo.apply(this, arguments); };
      XMLHttpRequest.prototype.send = function () {
        var x = this;
        x.addEventListener('loadend', function () {
          var n = -1;
          try { n = (x.responseText || '').length; } catch (e) {}
          rec(x.__obp && x.__obp[0], x.__obp && x.__obp[1], x.status, n);
        });
        return os.apply(this, arguments);
      };
    };
    try {
      const sc = document.createElement('script');
      sc.textContent = '(' + hook.toString() + ')();';
      (document.head || document.documentElement).appendChild(sc);
      sc.remove();
    } catch (e) { BUG.error('ob:netHook', e); }
    window.addEventListener('message', ev => {
      const d = ev.data;
      if (ev.origin !== location.origin || !d || d.__obprio !== 'net') return;
      const u = redactUrl(d.u);
      if (!u) return;
      const nm = /[?&]node(?:Id)?=([A-Za-z0-9]{4})\b/.exec(u);
      if (nm && CONFIG.SITES.includes(nm[1].toUpperCase())) S.netNode = nm[1].toUpperCase();
      const k = d.m + ' ' + u.split('?')[0];
      const prev = S.net.find(r => r.k === k);
      if (prev) { prev.c++; prev.s = d.s; prev.n = d.n; prev.u = u; prev.t = Date.now(); }
      else S.net.push({ k, m: d.m, u, s: d.s, n: d.n, c: 1, t: Date.now() });
      S.net.sort((a, b) => a.t - b.t);
      while (S.net.length > 20) S.net.shift();
    });
  }

  /* ===================== ARRANQUE ===================== */
  try {
    if (PAGE === 'TANTEI') initTantei();
    else {
      hookNetOB();
      onReady(() => setTimeout(guard('ob:init', initOB), 500));
    }
  } catch (e) {
    BUG.error('init', e);
  }
})();
