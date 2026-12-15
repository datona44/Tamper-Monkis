// ==UserScript==
// @name         GTDR - Detector de defectos duplicados (mismo AA)
// @namespace    tlc1-gtdr-tools
// @version      1.9.1
// @description  Recopila los defectos del dashboard GTDR, detecta reportes duplicados del mismo AA y exporta CSV/JSON para el dashboard.
// @match        https://www.amazonlogistics.com/gtdr/*
// @run-at       document-start
// @grant        GM_setValue
// @grant        GM_getValue
// @grant        unsafeWindow
// @grant        GM_xmlhttpRequest
// @connect      raw.githubusercontent.com
// @author       datonat
// @homepageURL  https://github.com/datona44/Tamper-Monkis
// @updateURL    https://raw.githubusercontent.com/datona44/Tamper-Monkis/main/gtdr_detector_duplicados.user.js
// @downloadURL  https://raw.githubusercontent.com/datona44/Tamper-Monkis/main/gtdr_detector_duplicados.user.js
// @noframes
// Para la entrega al dashboard de Harmony: agregar aquí una línea @match con la URL del dashboard cuando exista.
// ==/UserScript==
// CHANGELOG v1.9.1: Botón "Escanear" con nota de cómo funciona · aviso de defectos nuevos · buscar un VRID o login en el historial · copiar la disputa desde la tarjeta de GTDR · decisiones de duplicado compartidas con el dashboard.
// CHANGELOG v1.9.0: Escaneo automático por la API de GTDR (QYY7 y TLC1, 3 vistas, en segundos) · estado de la disputa y días para vencer · entrega de datos al dashboard de Harmony · las fotos se suman, ya no se reemplazan.
// CHANGELOG v1.8.6: Actualización desde GitHub con banner · empate por causa del comentario · autoasignados por recapturar en "Nuestros" · aviso azul si se disputó el reporte más antiguo.
// CHANGELOG v1.8.5: Pestaña "Nuestros": autoasignados, reportados a otros sitios y duplicados de nuestros AA.
// CHANGELOG v1.8.4: Tarjetas con ISAID · defectos inbound separados · sin registros dobles con y sin foto.

(function () {
  'use strict';
  // 1.8.0 – Barreras nuevas:
  //   · El encabezado del detalle ("Stacking Defect | Pallets Leaning" y "Defect found at: MID1") debe coincidir con la tarjeta.
  //   · Se lee el subtipo y se usa para la causa cuando el comentario no dice nada.
  //   · R1 baja a "Probable" si hay más de CFG.ventanaDupMin min entre reportes, causas distintas o falta el subtipo.
  //   · Los reportes que ya tienen disputa en GTDR no se vuelven a sugerir, y el otro reporte del grupo se mantiene.
  //   · La clave del registro incluye el tipo (misma foto + tipo distinto ya no se pisan).
  //   · R2 usa solo la foto de DEFECTO (la foto de carga es la misma para todo el VRID).
  //   · "No Upstream event found" deja vacío el sitio que liberó (no se rellena con el del panel).
  //   · El panel muestra tipo, subtipo, causa y la disputa existente de cada reporte.
  // 1.8.1 – "tarima de lado" cuenta como "Tarima inclinada / estiba ladeada".
  //   · Si la disputa existente NO es por duplicado, el reporte que queda se mantiene solo mientras se resuelve
  //     esa disputa, y el panel ofrece el texto de disputa por si GTDR la rechaza.
  // 1.8.2 – Si TODOS los reportes de un grupo están disputados, alerta roja (no "no disputes el que queda").
  //   · R1 acepta subtipo vacío: vacío = "no se sabe", no "distinto". Sale como "Probable".
  //     R3 solo si el tipo es distinto, o si los dos tienen subtipo y son distintos.
  //   · Desempate por posLista cuando dos reportes tienen la misma fecha (igual que Harmony).
  // 1.8.3 – Defecto real (igual que Harmony): un reporte disputado como duplicado deja de ser defecto real solo si
  //     está en un grupo. Si TODOS los reportes del grupo están disputados como duplicado, el original sigue contando.
  //     Disputado como duplicado sin otro reporte del mismo VRID = sigue siendo defecto real, con aviso.
  // 1.8.4 – Dirección: un defecto es INBOUND (no cuenta contra nuestro sitio) si la tarjeta dice ISAID, o si lo
  //     reportó uno de nuestros sitios y el origen no es OTRO de nuestros sitios. Los inbound no entran a duplicados,
  //     defectos reales, incidencias ni al CSV simple. Columna nueva "direccion" al final del CSV completo.
  //   · Se leen las tarjetas con ISAID (antes se perdían o se mezclaban).
  //   · El mismo reporte guardado con y sin foto de defecto se une en un solo registro (antes salía como duplicado falso).
  //   · El sitio que liberó ya NO se rellena con el del panel: solo se toma de GTDR.
  // 1.8.5 – Nuestros reportes (lo que reportan nuestros AA), en 3 categorías (columna "categoria"):
  //     · Contra nosotros: lo reportó otro sitio (la métrica de siempre).
  //     · Autoasignado: lo reportó nuestro sitio y GTDR nos lo asignó (sale en Assigned/Disputed). SÍ nos pega
  //       mientras la disputa no se resuelva, así que se cuenta aparte (no se esconde).
  //     · Reportado a otro sitio: lo reportó nuestro sitio contra otro sitio o proveedor (sale solo en Reported).
  //   · Duplicados de nuestros AA (R1/R2/R3/R6 dentro de nuestros reportes), solo informativo.
  //   · Pestaña nueva "Nuestros reportes". Se guardan todas las vistas donde salió cada defecto (columna "vistas").
  //   · Columnas nuevas al final del CSV completo: categoria, tipoId, vistas, gruposPropios.
  // 1.8.6 – Actualización en línea desde GitHub (banner abajo a la derecha, crece hacia arriba).
  //   · Empate (misma hora al segundo): se mantiene el reporte cuyo subtipo coincide con la causa del comentario.
  //   · Los autoasignados no confiables (BAJA) salen en "Nuestros" para recapturar, pero no entran a desgloses,
  //     duplicados propios ni a "Lo que nos pega hoy".
  //   · Se corrigió el aviso "Entre sitios propios" que salía en los inbound.
  //   · "Se disputó el reporte más antiguo" ahora es un aviso informativo (azul) con lo que debe decir la disputa.
  //   · "retiba" cuenta como estiba, y "estiba / retiba mal ..." es causa explícita (no se quita por genérica).

  // =====================================================================
  // 1. CONFIGURACIÓN (ajusta aquí si la página cambia)
  // =====================================================================
  // 1.8.6: actualización en línea (GitHub)
  const VERSION = '1.9.1';
  const UPDATE_URL = 'https://raw.githubusercontent.com/datona44/Tamper-Monkis/main/gtdr_detector_duplicados.user.js';
  const UPDATE_CHECK_MIN = 30;                               // revisar GitHub como máximo cada 30 min

  const CFG = {
    storeKey: 'gtdr_defects_v1',
    ventanaMin: 120,        // R4: minutos entre reportes del mismo AA para considerarlos "ráfaga"
    ventanaDupMin: 30,
    sitiosPropios: ['QYY7', 'TLC1'],
    // 1.9.0: escaneo por la API de GTDR (la misma consulta que hace la página con tu sesión; solo lectura)
    api: {
      activo: true,
      url: '/gtdr/graphql',
      cadaMin: 120,           // escaneo automático al abrir GTDR y cada 2 h mientras siga abierto
      esperaInicialMs: 5000,  // espera a que cargue GTDR antes del primer escaneo
      maxPaginas: 50,
      // [estado en la API, segmento de la URL, nombre de la vista]. El orden importa: el último gana el estado.
      estados: [['REPORTED', 'reported', 'Reported'], ['ASSIGNED', 'assigned', 'Assigned'], ['OPEN_DISPUTE', 'disputes', 'Disputed']],
      fotoBase: 'https://photo-storage-bucket-1967922-454812383501-us-east-1.s3.amazonaws.com/',
      motivos: {
        INVALID_DEFECT: 'Invalid defect - incorrect defect details or photos specified.',
        SITE_FOLLOWED_STANDARD_WORK: "Site followed standard work. Defect is not this site's responsibility. (SOP specified in comments)",
        INCORRECT_ORIGIN_SITE: 'This site is not the origin for this load. Wrong site assigned.',
      },
    },
    // 1.9.0: entrega de datos al dashboard de Harmony (evento "gtdr:import" en la página del dashboard)
    puente: { intentos: 10, cadaMs: 3000 }, // 1.8.4: un defecto reportado por estos sitios es inbound (salvo que venga de OTRO sitio propio)
    // 1.8.5: cómo se reconoce cada vista de GTDR por la dirección (URL) de la página
    vistasGTDR: [['Reported', /report/i], ['Disputed', /disput/i], ['Assigned', /assign/i]],      // R1: si hay más minutos que esto entre los reportes, el grupo baja a "Probable"
    pausaClickMs: 400,      // pausa mínima tras abrir cada defecto
    esperaDetalleMs: 3500,  // máximo a esperar que el panel de detalle cambie
    maxLoadMore: 60,        // máximo de clics a "Load more defects"
    formatoFecha: 'MDY',    // la página muestra 11-12-2026 = 12 de noviembre (MM-DD-YYYY)
    // ---- BARRERAS DE CONFIABILIDAD ----
    capturaRed: false,          // la red de GTDR no trae los defectos (solo autenticación): apagado para no tocar tokens
    lecturasEstables: 2,        // lecturas idénticas seguidas del detalle antes de guardarlo
    diasMaxAntiguedad: 120,     // reportes más viejos que esto quedan con aviso
    umbralScanNoConfiable: 0.3, // si falla más del 30% de un escaneo, todo el escaneo baja a confianza MEDIA
    tamanoAuditoria: 5,         // registros al azar que el botón "Auditar" te pide revisar a mano
    tiposConocidos: ['Stacking Defect', 'Securement Defect'], // un tipo que no esté aquí queda con aviso
    // CAUSAS: se buscan en el comentario del reporte (sin acentos, minúsculas). Se toman máximo 2.
    // Edita / agrega categorías aquí. El orden importa: las primeras tienen prioridad.
    // Si el comentario dice explícitamente que la estiba estuvo mal, "Estiba mal armada" NO se quita por ser genérica
    estibaExplicita: /(estib|retib)\w*[^.]{0,30}\bmal\b|\bmal\b[^.]{0,15}(estib|retib|armad|apilad)/,
    causas: [
      ['Peso mal distribuido (pesado arriba)', /pesad\w*[^.]{0,30}(arriba|alta|encima|superior)|ligero[^.]{0,15}abajo/],
      ['Emplaye deficiente', /emplay|emplaz|empla[iy]|playo|film|stretch|wrap|envoltura/],
      ['Sling / cincho suelto o faltante', /sling|eslinga|cincho|strap|correa|matraca|ratchet/],
      ['Falta de aseguramiento (barra / load lock)', /load ?lock|barra|asegur|amarr|sujet|sujec/],
      ['Tarima inclinada / estiba ladeada', /inclinad|ladea|ladra|ladead|lean|chuec|desnivel|recargad|\bde lado\b/],
      ['Carga caída / colapsada', /\bcaid[ao]s?\b|se cayo|derrumb|colaps|volcad|tirad/],
      ['Espacio vacío en la carga', /\bnulo|hueco|vacio|espacio libre/],
      ['Tarima dañada', /(tarima|pallet|ballet)[^.]{0,15}(rota|roto|danad|quebrad)/],
      ['Producto o cajas dañadas', /aplast|danad|mojad|abiert|rot[ao]s?\b/],
      ['Estiba mal armada', /estib|retib|apilad|acomod|stack/],   // genérica: solo si no hay otra causa (salvo que sea explícita)
    ],
    // Columnas del CSV simple (botón "Exportar CSV"). Puedes agregar: 'Tipo', 'Subtipo', 'Sitio que reporta', 'Sitio que liberó',
    // 'Duplicado', 'Disputado por', 'Confianza', 'Avisos'
    columnasSimple: ['Fecha reporte', 'VRID', 'Login AA', 'Causa'],
    labels: {               // textos exactos de las etiquetas en la página
      sitio: 'Defect reporting site',
      isaid: 'ISAID',                         // 1.8.4: las tarjetas inbound muestran ISAID en lugar de VRID
      vrid: 'VRID',
      reportadoPor: 'Defect reported by',
      fecha: 'Defect date',
      comentario: 'Defect comments',
      disputadoPor: 'Disputed by',
      comentarioDisputa: 'Dispute defect comments',
      motivoDisputa: 'Dispute defect reason code',
      cargarMas: 'Load more defects',
      liberacion: 'Last TDR release at',
      filtro: 'Filter By',
      encontradoEn: 'Defect found at',        // encabezado del detalle: "Defect found at: MID1"
      sinUpstream: 'No Upstream event found', // GTDR no encontró la liberación de origen
    },
  };

  const W = typeof unsafeWindow !== 'undefined' ? unsafeWindow : window;
  // 1.9.0: en GTDR el script escanea; en cualquier otra página donde corra (el dashboard) solo entrega los datos
  const ES_GTDR = /(^|\.)amazonlogistics\.com$/i.test(location.hostname) && /^\/gtdr(\/|$)/.test(location.pathname);
  const LABEL_SET = new Set(Object.values(CFG.labels).map(s => norm(s)));

  // =====================================================================
  // 2. UTILIDADES
  // =====================================================================
  function norm(s) {
    return (s == null ? '' : String(s)).trim().toLowerCase()
      .normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/\s+/g, ' ');
  }
  const normAA = s => norm(s).replace(/@amazon\.com$/, '');
  const normFoto = u => (u || '').split('?')[0].split('#')[0];
  // Las URLs de fotos traen un token temporal (X-Amz-Security-Token). NUNCA se guarda: solo la ruta.
  const limpiarFoto = normFoto;
  // .../<uuid>/PhotoAdhocDefect2  -> foto del DEFECTO (el uuid identifica el registro del defecto)
  // .../<uuid>/PhotoUndockingIndoor -> foto de CARGA tomada al liberar el tráiler en el sitio de origen
  function infoFoto(u) {
    const m = String(u || '').split('?')[0].match(/\/([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})\/([^\/?#]+)$/i);
    return m ? { id: m[1].toLowerCase(), nombre: m[2], carga: /undock|load|carga|tdr/i.test(m[2]) } : null;
  }
  const redactar = t => String(t)
    .replace(/("(?:Token|token|IdToken|AccessToken|SessionToken|SecretKey|Credentials)"\s*:\s*)"[^"]*"/g, '$1"[OCULTO]"')
    .replace(/X-Amz-[A-Za-z-]+=[^&\s"]+/g, 'X-Amz=[OCULTO]');
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  function parseFecha(s) {
    if (!s) return null;
    if (typeof s === 'number') return s < 1e12 ? s * 1000 : s;
    const m = String(s).match(/(\d{1,4})[-\/](\d{1,2})[-\/](\d{1,4})[ T]+(\d{1,2}):(\d{2})(?::(\d{2}))?\s*(AM|PM)?/i);
    if (m) {
      let [, a, b, c, h, mi, se, ap] = m;
      let y, mo, d;
      if (a.length === 4) { y = +a; mo = +b; d = +c; }
      else if (CFG.formatoFecha === 'MDY') { mo = +a; d = +b; y = +c; }
      else { d = +a; mo = +b; y = +c; }
      h = +h;
      if (ap) { if (/pm/i.test(ap) && h < 12) h += 12; if (/am/i.test(ap) && h === 12) h = 0; }
      return new Date(y, mo - 1, d, h, +mi, +(se || 0)).getTime();
    }
    const t = Date.parse(s);
    return isNaN(t) ? null : t;
  }

  // =====================================================================
  // 3. ALMACENAMIENTO (persiste entre recargas y pestañas)
  // =====================================================================
  let DB = {};
  try { DB = JSON.parse(GM_getValue(CFG.storeKey, '{}')) || {}; } catch (e) { DB = {}; }
  const guardar = () => GM_setValue(CFG.storeKey, JSON.stringify(DB));
  // Migración: quitar tokens de URLs guardadas por versiones anteriores
  Object.values(DB).forEach(r => { if (Array.isArray(r.fotos)) r.fotos = r.fotos.map(limpiarFoto); });
  guardar();
  // Migración 1.8.0: las claves "foto|id|vrid" pasan a "foto|id|vrid|tipo"
  (function migrarClaves() {
    let cambios = 0;
    Object.keys(DB).forEach(k => {
      const r = DB[k];
      if (!k.startsWith('foto|') || k.split('|').length !== 3) return;
      const nk = claveRegistro(r);
      if (nk === k) return;
      if (!DB[nk] || (r.capturado || '') > (DB[nk].capturado || '')) DB[nk] = Object.assign({}, r, { _k: nk });
      delete DB[k]; cambios++;
    });
    if (cambios) guardar();
  })();
  // Migración 1.8.4: se ejecuta más abajo, cuando ya existen las funciones de identidad
  // Decisiones humanas sobre grupos de duplicados (confirmado / descartado)
  let DEC = {};
  try { DEC = JSON.parse(GM_getValue('gtdr_decisiones', '{}')) || {}; } catch (e) { DEC = {}; }
  const guardarDec = () => GM_setValue('gtdr_decisiones', JSON.stringify(DEC));
  // Claves pendientes de auditoría manual
  let AUD = [];
  try { AUD = JSON.parse(GM_getValue('gtdr_auditoria', '[]')) || []; } catch (e) { AUD = []; }
  const guardarAud = () => GM_setValue('gtdr_auditoria', JSON.stringify(AUD));

  function claveRegistro(r) {
    // Sin detalle verificado: la clave solo usa lo que se ve en la tarjeta
    if (r.verificado === false) return ['nv', norm(r.vrid), norm(r.tipo), norm(r.sitio)].join('|');
    // ID estable: el uuid de la foto del defecto (no cambia entre escaneos ni entre pestañas)
    // 1.8.0: incluye el tipo, para que un mismo reporte con 2 tipos (misma foto) no se pise
    // 1.9.0: va antes que el ID de GTDR para que los registros de la API caigan en la misma clave que los ya guardados
    if (r.idFotoDefecto) return ['foto', r.idFotoDefecto, norm(r.vrid), norm(r.tipo)].join('|');
    if (r.idDefecto) return 'id:' + r.idDefecto;
    return [norm(r.vrid), norm(r.tipo), norm(r.sitio), normAA(r.aa), r.fecha || ''].join('|');
  }

  // 1.8.5: nombre corto de la vista de GTDR (Assigned / Disputed / Reported)
  function tipoVista(v) {
    const seg = String(v || '').split(' | ')[0];
    const m = CFG.vistasGTDR.find(([, re]) => re.test(seg));
    return m ? m[0] : '';
  }
  const vistasDe = r => [...new Set([...(Array.isArray(r.vistas) ? r.vistas : String(r.vistas || '').split(' | ')), tipoVista(r.vista)].filter(Boolean))];
  // 1.8.4: identidad de un reporte (sin la foto). Sirve para unir el mismo reporte guardado con y sin foto de defecto.
  const identidad = r => [norm(r.vrid), norm(r.tipo), norm(r.sitio), normAA(r.aa), r.fecha || ''].join('|');
  function unirGemelo(conservar, quitar) {
    const a = DB[conservar], b = DB[quitar];
    if (!a || !b || conservar === quitar) return;
    const fotos = [...new Set([...(a.fotos || []), ...(b.fotos || [])])];
    const vistas = [...new Set([...vistasDe(a), ...vistasDe(b)])];
    DB[conservar] = Object.assign({}, limpiar(b), a, { fotos, vistas, _k: conservar,
      fuente: [...new Set(((a.fuente || '') + '+' + (b.fuente || '')).split('+').filter(Boolean))].join('+') });
    ['idFotoCarga', 'disputadoPor', 'comentarioDisputa', 'motivoDisputa', 'subtipo', 'tipoDetalle', 'sitioDetalle']
      .forEach(c => { if (!DB[conservar][c] && b[c]) DB[conservar][c] = b[c]; });
    delete DB[quitar];
  }
  // Limpia los gemelos que ya estaban guardados (versiones anteriores)
  function limpiarGemelos() {
    const porId = new Map();
    Object.values(DB).forEach(r => {
      if (r.verificado === false || !r.aa || !r.fecha) return;
      const id = identidad(r);
      if (!porId.has(id)) porId.set(id, []);
      porId.get(id).push(r);
    });
    let n = 0;
    porId.forEach(g => {
      const conFoto = g.filter(r => r.idFotoDefecto), sinFoto = g.filter(r => !r.idFotoDefecto);
      if (!sinFoto.length || g.length < 2) return;
      const destino = (conFoto[0] || sinFoto[0])._k;
      sinFoto.forEach(r => { if (r._k !== destino) { unirGemelo(destino, r._k); n++; } });
    });
    return n;
  }

  if (limpiarGemelos()) guardar();

  function upsert(r, fuente, vistosEnEscaneo) {
    // Multi-sitio: si el registro no trae el sitio que liberó el tráiler, usar el configurado en el panel
    const sitioCfg = (GM_getValue('gtdr_sitio_liberacion', '') || '').trim().toUpperCase();
    // 1.8.0: si GTDR dice "No Upstream event found", NO se rellena con el del panel (sería un dato inventado)
    // 1.8.4: el sitio que liberó ya NO se rellena con el del panel. Solo se toma de GTDR ("Last TDR release at").
    // Barrera: el sitio que muestra la página debe coincidir con el del panel
    // 1.8.5: en la vista Reported el origen es el OTRO sitio (al que le reportamos): no se compara con el panel
    // 1.9.0: la API trae el sitio exacto de cada consulta: no se compara con el panel
    if (fuente !== 'api' && r.sitioLiberacion && sitioCfg && r.sitioLiberacion !== sitioCfg && tipoVista(r.vista) !== 'Reported')
      r = Object.assign({}, r, { avisoSitio: 'La página dice ' + r.sitioLiberacion + ' y el panel dice ' + sitioCfg });
    let k = claveRegistro(r);
    // 1.8.4: el mismo reporte con y sin foto de defecto no se guarda dos veces
    let quitarGemelos = [];
    if (r.verificado !== false && r.aa && r.fecha) {
      const idn = identidad(r);
      const gemelos = Object.values(DB).filter(e => e._k !== k && e.verificado !== false && e.aa && e.fecha && identidad(e) === idn);
      if (r.idFotoDefecto) quitarGemelos = gemelos.filter(e => !e.idFotoDefecto).map(e => e._k);
      else { const conFoto = gemelos.find(e => e.idFotoDefecto); if (conFoto) k = conFoto._k; }
    }
    // Misma foto de defecto en dos tarjetas del mismo VRID = el MISMO defecto listado dos veces: no se cuenta doble
    if (vistosEnEscaneo && k.startsWith('foto|')) {
      if (vistosEnEscaneo.has(k)) { if (DB[k]) DB[k].vecesEnLista = (DB[k].vecesEnLista || 1) + 1; return; }
      vistosEnEscaneo.add(k);
      r = Object.assign({}, r, { vecesEnLista: 1 });
    } else if (vistosEnEscaneo) {
      let n = 1, base = k;
      while (vistosEnEscaneo.has(k)) k = base + '#' + (++n);
      vistosEnEscaneo.add(k);
    }
    const prev = DB[k] || {};
    // Barrera: si el registro ya existía verificado, comparar la nueva lectura con la anterior
    let discrepancia = prev.discrepancia || '';
    let dif = [];
    if (prev.verificado === true && r.verificado === true) {
      // 1.9.0: la hora puede variar 1 s entre la página y la API (redondeo): no es discrepancia
      dif = ['aa', 'fecha', 'comentario', 'tipo', 'sitio'].filter(c => prev[c] && r[c] && (c === 'fecha'
        ? Math.abs((parseFecha(prev[c]) || 0) - (parseFecha(r[c]) || 0)) > 2000 : norm(prev[c]) !== norm(r[c])));
      if (dif.length) {
        const txt = dif.map(c => c + ': "' + String(prev[c]).slice(0, 40) + '" -> "' + String(r[c]).slice(0, 40) + '"').join('; ');
        discrepancia = (fuente === 'manual' ? 'Corregido en captura manual: ' : fuente === 'api' ? 'Corregido por GTDR: ' : '') + txt;
      } else if (fuente === 'manual' || fuente === 'api') discrepancia = '';
    }
    const fuenteNueva = prev.fuente && prev.fuente !== fuente ? [...new Set((prev.fuente + '+' + fuente).split('+'))].join('+') : fuente;
    DB[k] = Object.assign({}, prev, limpiar(r), { _k: k, fuente: fuenteNueva, capturado: new Date().toISOString(),
      vistas: [...new Set([...vistasDe(prev), ...vistasDe(r)])],
      // 1.9.0: las fotos se suman (antes una lectura sin foto de defecto borraba la URL guardada)
      fotos: [...new Set([...(Array.isArray(prev.fotos) ? prev.fotos : []), ...(Array.isArray(r.fotos) ? r.fotos : [])])] });
    if (!DB[k].fotos.length) delete DB[k].fotos;
    // 1.9.0: si la hora solo difiere por redondeo, se conserva la ya guardada (los grupos "mismo segundo" no cambian)
    if (prev.fecha && r.fecha && prev.fecha !== r.fecha && Math.abs((parseFecha(prev.fecha) || 0) - (parseFecha(r.fecha) || 0)) <= 2000) DB[k].fecha = prev.fecha;
    DB[k].discrepancia = discrepancia;
    quitarGemelos.forEach(q => unirGemelo(k, q));
    // Auditoría: una captura manual de un registro pendiente de auditar lo marca OK o DISCREPANCIA
    if (fuente === 'manual' && AUD.includes(k)) {
      DB[k].auditado = dif.length ? 'DISCREPANCIA' : 'OK';
      AUD = AUD.filter(x => x !== k); guardarAud();
    }
    return k;
  }
  function limpiar(r) {
    const o = {};
    Object.keys(r).forEach(k => { if (r[k] !== '' && r[k] != null && !(Array.isArray(r[k]) && !r[k].length)) o[k] = r[k]; });
    return o;
  }


  // =====================================================================
  // 3b. ESCANEO POR LA API DE GTDR (1.9.0)
  // La página de GTDR pide los defectos a /gtdr/graphql con tu sesión. El script hace la MISMA consulta
  // (solo lectura) para QYY7 y TLC1 en Assigned, Disputed y Reported. No abre tarjetas ni cambia el sitio.
  // =====================================================================
  const GQL_DEFECTS = "query defects($siteId: String!, $nextPageToken: String, $status: DefectStatusFilter!, $type: String) {\n  LoadDefectData: defects(input: {siteId: $siteId, nextPageToken: $nextPageToken, filter: {status: $status, type: $type}}) {\n    defects {\n      defectId createdByUser createdAtTime expirationTime originSite discoveredAtSite disputingSite defectType defectSubType\n      name defectDescription lastEventUserId\n      loadIdentifier { type value __typename }\n      disputeContext { disputeReason disputeComment __typename }\n      photoReferences { description location { authority identifier __typename } __typename }\n      upstreamTDREvent { siteId photoReference { description location { authority identifier __typename } __typename } __typename }\n      __typename\n    }\n    nextPageToken\n    __typename\n  }\n}";
  let escaneandoApi = false;
  const fmtGtdrParts = new Intl.DateTimeFormat('en-US', { timeZone: 'America/Mexico_City', year: 'numeric', month: '2-digit',
    day: '2-digit', hour: 'numeric', minute: '2-digit', second: '2-digit', hour12: true });
  // Mismo formato que muestra GTDR: "12-02-2026 11:09:30 PM CST"
  function fmtGtdr(ms) {
    if (!ms) return '';
    const p = {};
    fmtGtdrParts.formatToParts(new Date(Math.floor(ms / 1000) * 1000)).forEach(x => { p[x.type] = x.value; });
    return `${p.month}-${p.day}-${p.year} ${+p.hour}:${p.minute}:${p.second} ${String(p.dayPeriod || '').toUpperCase()} CST`;
  }
  const tipoLegible = t => String(t || '').replace(/([a-z])([A-Z])/g, '$1 $2').trim();
  const uuidDe = ident => { const m = String(ident || '').match(/^([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})\//i); return m ? m[1].toLowerCase() : ''; };

  function desdeGraphql(d, sitioConsulta, est, pos, ahoraIso) {
    const [estApi, segUrl, nombreVista] = est;
    const ident = p => p && p.location && p.location.identifier;
    const fotosDef = (d.photoReferences || []).map(ident).filter(Boolean);
    const up = d.upstreamTDREvent;
    const fotoCarga = up && ident(up.photoReference);
    const dc = d.disputeContext;
    const hayDisputa = !!(dc && (dc.disputeReason || dc.disputeComment));
    const tipo = tipoLegible(d.defectType);
    const li = d.loadIdentifier || {};
    const reportado = estApi === 'REPORTED';
    const r = {
      idDefecto: d.defectId || '',
      tipo, subtipo: d.defectSubType || '', tipoDetalle: tipo, sitioDetalle: d.discoveredAtSite || '',
      sinUpstream: !up, sitio: d.discoveredAtSite || '',
      // En Reported el "origen" es el sitio al que le reportamos
      sitioLiberacion: reportado ? (d.originSite || '') : ((up && up.siteId) || ''),
      sitioAsignado: d.originSite || '',
      vrid: String(li.value || '').toUpperCase(), tipoId: li.type === 'ISAID' ? 'ISAID' : 'VRID',
      aa: d.createdByUser || '', fecha: fmtGtdr(d.createdAtTime),
      comentario: d.defectDescription || '',
      fotos: [...fotosDef, fotoCarga].filter(Boolean).map(f => CFG.api.fotoBase + f),
      idFotoDefecto: fotosDef.map(uuidDe).find(Boolean) || '', idFotoCarga: uuidDe(fotoCarga),
      verificado: true, estadoCaptura: 'OK (lectura directa de GTDR)',
      vista: segUrl + ' | API ' + sitioConsulta, vistas: [nombreVista],
      vence: d.expirationTime ? new Date(d.expirationTime).toISOString() : '',
      estadoApi: estApi, vistoApi: ahoraIso, sitioConsulta, posLista: pos + 1, vecesEnLista: 1,
    };
    if (hayDisputa) {
      const datos = { disputadoPor: d.lastEventUserId || '', comentarioDisputa: dc.disputeComment || '',
        motivoDisputa: CFG.api.motivos[dc.disputeReason] || dc.disputeReason || '' };
      // En Assigned, una disputa que todavía aparece ya no está vigente (el defecto volvió a contar)
      if (estApi === 'ASSIGNED') r.disputaAnterior = [datos.disputadoPor, datos.motivoDisputa, datos.comentarioDisputa].filter(Boolean).join(' · ');
      else Object.assign(r, datos);
    }
    return r;
  }

  async function consultarGtdr(sitio, estApi, token) {
    const res = await W.fetch(location.origin + CFG.api.url, {
      method: 'POST', credentials: 'include', headers: { 'content-type': 'application/json' },
      body: JSON.stringify({ operationName: 'defects', query: GQL_DEFECTS, variables: { siteId: sitio, nextPageToken: token || null, status: estApi, type: null } }),
    });
    if (!res.ok) throw new Error('HTTP ' + res.status);
    const txt = await res.text();
    let j;
    try { j = JSON.parse(txt); } catch (e) { throw new Error('respuesta no válida (¿se venció la sesión?)'); }
    if (j.errors && j.errors.length) throw new Error(String(j.errors[0].message || 'error de GTDR').slice(0, 140));
    const d = j.data && j.data.LoadDefectData;
    if (!d) throw new Error('respuesta sin datos');
    return d;
  }

  // Lee las 3 vistas de cada sitio propio y guarda todo con las mismas reglas de siempre (upsert por _k)
  async function escanearApi(origen) {
    if (escaneandoApi || escaneando) return null;
    if (origen === 'auto' && Date.now() - (+GM_getValue('gtdr_api_lock', 0) || 0) < 90000) return null; // otra pestaña está escaneando
    GM_setValue('gtdr_api_lock', Date.now());
    escaneandoApi = true;
    const t0 = Date.now(), ahoraIso = new Date().toISOString();
    const resumen = {}, errores = [], completos = new Set(), recibidos = [], vistos = new Set(), nuevos = [];
    let info = null;
    try {
      // Primero se lee lo que otras pestañas hayan guardado, para no pisarlo
      try { DB = JSON.parse(GM_getValue(CFG.storeKey, '{}')) || {}; } catch (e) { /* se queda lo que hay en memoria */ }
      for (const est of CFG.api.estados) for (const sitio of CFG.sitiosPropios) {
        const clave = sitio + ' ' + est[2];
        let tok = null, pag = 0, ok = true;
        const lote = [];
        try {
          do {
            const d = await consultarGtdr(sitio, est[0], tok);
            const defs = d.defects || [];
            defs.forEach(x => lote.push(x));
            tok = d.nextPageToken; pag++;
            if (!defs.length) break;
          } while (tok && pag < CFG.api.maxPaginas);
          if (tok && pag >= CFG.api.maxPaginas) { ok = false; errores.push(clave + ': demasiadas páginas'); }
        } catch (e) { ok = false; errores.push(clave + ': ' + e.message); }
        resumen[clave] = ok ? lote.length : 'error';
        if (ok) completos.add(sitio + '|' + est[0]);
        lote.forEach((x, i) => recibidos.push({ x, sitio, est, i }));
      }
      const antes = new Set(Object.keys(DB));
      recibidos.forEach(({ x, sitio, est, i }) => {
        const r = desdeGraphql(x, sitio, est, i, ahoraIso);
        const k = upsert(r, 'api');
        const rec = k && DB[k];
        if (!rec) return;
        vistos.add(k);
        if (!antes.has(k) && !nuevos.includes(k)) nuevos.push(k);
        const hist = Array.isArray(rec.estadosApi) ? rec.estadosApi : String(rec.estadosApi || '').split(' | ').filter(Boolean);
        if (hist[hist.length - 1] !== est[0]) hist.push(est[0]);
        rec.estadosApi = hist;
        delete rec.ausenteApi;
        // Volvió a Assigned: la disputa que tenía guardada ya no está vigente
        if (est[0] === 'ASSIGNED' && rec.disputadoPor) {
          rec.disputaAnterior = rec.disputaAnterior || [rec.disputadoPor, rec.motivoDisputa, rec.comentarioDisputa].filter(Boolean).join(' · ');
          delete rec.disputadoPor; delete rec.comentarioDisputa; delete rec.motivoDisputa;
        }
      });
      // Lo que ya no aparece en una consulta completa se marca (sirve para deducir si la disputa se resolvió)
      Object.values(DB).forEach(rec => {
        if (!rec.estadoApi || vistos.has(rec._k) || rec.ausenteApi) return;
        if (completos.has((rec.sitioConsulta || '') + '|' + rec.estadoApi)) rec.ausenteApi = ahoraIso;
      });
      guardar();
      // 1.9.1: aviso de defectos nuevos (no en el primer escaneo de un navegador vacío)
      if (antes.size && nuevos.length) {
        const pend = listaNuevos();
        nuevos.forEach(k => { if (!pend.some(x => x.k === k)) pend.push({ k, ts: ahoraIso }); });
        GM_setValue('gtdr_nuevos', JSON.stringify(pend.slice(-100)));
      }
      info = { ts: ahoraIso, ms: Date.now() - t0, resumen, errores, total: vistos.size, nuevos: nuevos.length, origen: origen || 'manual' };
      GM_setValue('gtdr_api_ultimo', JSON.stringify(info));
    } finally {
      escaneandoApi = false;
      GM_setValue('gtdr_api_lock', 0);
    }
    return info;
  }

  // Estado del defecto en GTDR, deducido de los escaneos por API (la API no dice si una disputa se aceptó)
  function estadoGtdr(r) {
    if (!r.estadoApi) return '';
    const ahora = Date.now(), vence = r.vence ? Date.parse(r.vence) : 0;
    const dias = vence ? Math.ceil((vence - ahora) / 86400000) : null;
    const txtVence = dias == null ? '' : dias > 0 ? ' · vence en ' + dias + ' d' : ' · vencido';
    const hist = Array.isArray(r.estadosApi) ? r.estadosApi : String(r.estadosApi || '').split(' | ');
    if (r.ausenteApi) {
      const fuera = Date.parse(r.ausenteApi);
      if (vence && fuera >= vence) return 'Ya no aparece en GTDR (venció o se resolvió antes del siguiente escaneo)';
      if (r.estadoApi === 'OPEN_DISPUTE') return 'Salió de Disputed antes de vencer: disputa resuelta (deducido)';
      if (r.estadoApi === 'ASSIGNED') return 'Salió de Assigned antes de vencer (deducido)';
      return 'Ya no aparece en GTDR';
    }
    if (r.estadoApi === 'OPEN_DISPUTE') return 'En disputa' + txtVence;
    if (r.estadoApi === 'ASSIGNED') return (hist.includes('OPEN_DISPUTE') ? 'Regresó a Assigned: disputa rechazada (deducido)' : 'Asignado sin disputa') + txtVence;
    if (r.estadoApi === 'REPORTED') return 'Reportado a otro sitio' + txtVence;
    return '';
  }

  // Escaneo automático: al abrir GTDR y luego cada CFG.api.cadaMin minutos
  function ultimoApi() { try { return JSON.parse(GM_getValue('gtdr_api_ultimo', '') || 'null'); } catch (e) { return null; } }
  async function escanearApiConAviso(origen) {
    if (escaneandoApi) return;
    if (origen !== 'auto') estado('Escaneando GTDR…', 'info');
    let info = null;
    try { info = await escanearApi(origen); } catch (e) { estado('⚠ No se pudo leer GTDR: ' + e.message + '. Puedes usar el escaneo con clics.', 'aviso'); return; }
    if (!info) return;
    if (info.errores.length) estado('⚠ Escaneo incompleto: ' + info.errores.join(' · '), 'aviso');
    else estado(`Listo: ${info.total} defectos leídos de GTDR en ${(info.ms / 1000).toFixed(1)} s` + (info.nuevos ? ` (${info.nuevos} nuevos)` : '') + '.', 'ok');
    programarRender();
  }
  let autoApiIniciado = false;
  function iniciarAutoApi() {
    if (autoApiIniciado || !CFG.api.activo || !ES_GTDR) return;
    autoApiIniciado = true;
    const toca = () => { const u = ultimoApi(); return !u || !u.ts || Date.now() - Date.parse(u.ts) >= CFG.api.cadaMin * 60000 - 60000; };
    setTimeout(() => { if (toca()) escanearApiConAviso('auto'); }, CFG.api.esperaInicialMs);
    setInterval(() => { if (toca()) escanearApiConAviso('auto'); }, 10 * 60000);
  }

  // =====================================================================
  // 3c. ENTREGA AL DASHBOARD DE HARMONY (1.9.0)
  // En la página del dashboard el script no muestra panel: le pasa los registros a la página con el evento
  // "gtdr:import" (detail = texto JSON) y espera "gtdr:import:result". La página los guarda con su propia sesión.
  // =====================================================================
  function filasParaDashboard() {
    const { recs } = detectar();
    return recs.map(r => { const o = {}; COLS.forEach(c => { const v = r[c]; o[c] = Array.isArray(v) ? v.join(' | ') : (v && typeof v === 'object') ? JSON.stringify(v) : (v == null ? '' : String(v)); }); return o; });
  }
  function avisoPuente(txt, ok) {
    if (!document.body) return;
    let d = document.getElementById('gtdr-puente-aviso');
    if (!d) {
      d = document.createElement('div');
      d.id = 'gtdr-puente-aviso';
      d.setAttribute('role', 'status');
      d.style.cssText = 'position:fixed;right:16px;bottom:16px;z-index:2147483646;background:#232f3e;color:#fff;font:13px/1.4 Arial,sans-serif;padding:10px 14px;border-radius:8px;box-shadow:0 4px 14px rgba(0,0,0,.3);max-width:360px';
      document.body.appendChild(d);
    }
    d.style.borderLeft = '4px solid ' + (ok ? '#1d8102' : '#ff9900');
    d.textContent = txt;
    clearTimeout(d._t); d._t = setTimeout(() => d.remove(), 9000);
  }
  function iniciarPuente() {
    let respondido = false, intentos = 0, enviadas = 0;
    const enviar = () => {
      let filas;
      try { filas = filasParaDashboard(); } catch (e) { console.warn('[GTDR-dup] No se pudieron preparar los datos para el dashboard:', e); return; }
      enviadas = filas.length;
      const detail = JSON.stringify({ source: 'gtdr-tm', version: VERSION, exportedAt: new Date().toISOString(), ultimoEscaneoApi: (ultimoApi() || {}).ts || '', rows: filas,
        decisiones: decisionesParaDashboard() });
      document.dispatchEvent(new CustomEvent('gtdr:import', { detail }));
    };
    document.addEventListener('gtdr:import:result', ev => {
      let d = {};
      try { d = typeof ev.detail === 'string' ? JSON.parse(ev.detail) : (ev.detail || {}); } catch (e) { d = {}; }
      respondido = true;
      // 1.9.1: el dashboard puede devolver sus decisiones en la misma respuesta
      const nDec = aplicarDecisiones(d.decisiones);
      const res = { ts: new Date().toISOString(), host: location.host, enviados: enviadas, recibidos: d.received, nuevos: d.inserted, actualizados: d.updated, errores: (d.errors || []).length };
      GM_setValue('gtdr_puente_ultimo', JSON.stringify(res));
      const ok = !res.errores;
      avisoPuente('GTDR → dashboard: ' + (d.received != null ? d.received : enviadas) + ' registros' + (d.inserted != null ? ` (${d.inserted} nuevos, ${d.updated || 0} actualizados)` : '') + (nDec ? ` · ${nDec} decisión(es) recibidas` : '') + (ok ? '.' : ` · ${res.errores} con error.`), ok);
    });
    // La página puede pedir los datos cuando su receptor esté listo
    const pedir = () => { respondido = false; intentos = 0; enviar(); };
    // 1.9.1: decisiones tomadas en el dashboard (detail = texto JSON {"decisiones":[{firma, estado, fecha, por}]})
    document.addEventListener('gtdr:decisions', ev => {
      let d = {};
      try { d = typeof ev.detail === 'string' ? JSON.parse(ev.detail) : (ev.detail || {}); } catch (e) { d = {}; }
      const n = aplicarDecisiones(d.decisiones);
      if (n) avisoPuente('Dashboard → GTDR: ' + n + ' decisión(es) de duplicado actualizadas.', true);
    });
    document.addEventListener('gtdr:ready', pedir);
    document.addEventListener('gtdr:request', pedir);
    const ciclo = () => {
      if (respondido) return;
      if (intentos >= CFG.puente.intentos) { console.info('[GTDR-dup] El dashboard no respondió a "gtdr:import".'); return; }
      intentos++; enviar();
      setTimeout(ciclo, CFG.puente.cadaMs);
    };
    if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', () => setTimeout(ciclo, 1500));
    else setTimeout(ciclo, 1500);
  }


  // =====================================================================
  // 3d. HERRAMIENTAS 1.9.1: defectos nuevos, búsqueda en el historial y decisiones compartidas
  // =====================================================================
  function listaNuevos() { try { return JSON.parse(GM_getValue('gtdr_nuevos', '[]')) || []; } catch (e) { return []; } }
  const fechaTxt = r => { const ts = r.ts || parseFecha(r.fecha); return ts ? new Date(ts).toLocaleString('es-MX', { timeZone: 'America/Mexico_City', day: '2-digit', month: 'short', hour: '2-digit', minute: '2-digit' }) : (r.fecha || ''); };

  // Busca por VRID, ISAID o login en TODO lo guardado (también lo que GTDR ya borró)
  function buscarHistorial(q) {
    const n = norm(q).replace(/@amazon\.com$/, '');
    if (n.length < 3) return [];
    const base = (ultimo && ultimo.recs) || Object.values(DB);
    return base.filter(r => norm(r.vrid).includes(n) || normAA(r.aa).includes(n) || normAA(r.disputadoPor).includes(n))
      .sort((a, b) => (b.ts || parseFecha(b.fecha) || 0) - (a.ts || parseFecha(a.fecha) || 0));
  }
  function htmlBusqueda(q) {
    const res = buscarHistorial(q);
    if (norm(q).length < 3) return '<p class="muted">Escribe al menos 3 caracteres.</p>';
    if (!res.length) return '<p class="muted">No hay registros guardados con "' + esc(q) + '".</p>';
    const enGtdr = r => r.ausenteApi || (r.vence && Date.parse(r.vence) < Date.now()) ? '<span class="badge s-BAJA">Ya no está en GTDR</span>' : r.estadoApi ? '<span class="badge c-ALTA">En GTDR</span>' : '';
    return `<p class="muted">${res.length} registro(s)${res.length > 25 ? ', se muestran 25' : ''}.</p><ul class="lista">` + res.slice(0, 25).map(r => `<li>
      <b>${esc(r.vrid || '?')}</b>${r.tipoId === 'ISAID' ? ' (ISAID)' : ''} · ${esc([r.tipo, r.subtipo].filter(Boolean).join(' · '))} ${enGtdr(r)}<br>
      <span class="det">${esc(fechaTxt(r))} · ${esc(normAA(r.aa))} · ${esc(r.sitio || '')}${r.sitioLiberacion ? ' ← ' + esc(r.sitioLiberacion) : ''} · ${esc(r.categoria || '')}</span>
      ${r.comentario ? `<br><span class="det">"${esc(String(r.comentario).slice(0, 140))}"</span>` : ''}
      ${r.disputadoPor ? `<br><span class="det disp">⚑ ${esc(normAA(r.disputadoPor))}: ${esc(r.comentarioDisputa || r.motivoDisputa || '')}</span>` : r.disputaAnterior ? `<br><span class="det">Disputa anterior: ${esc(r.disputaAnterior)}</span>` : ''}
      ${r.estadoDisputa ? `<br><span class="det">${esc(r.estadoDisputa)}</span>` : ''}
      ${r.grupos && r.grupos.length ? `<br><span class="det">Grupo ${esc(r.grupos.join(', '))} · ${esc(r.accion || '')}</span>` : ''}</li>`).join('') + '</ul>';
  }

  // Decisiones de duplicado compartidas con el dashboard: gana la más reciente
  function decisionesParaDashboard() {
    const porFirma = new Map(((ultimo && ultimo.grupos) || detectar().grupos).map(g => [g.firma, g]));
    return Object.entries(DEC).map(([firma, d]) => ({ firma, claves: firma.split('||'), estado: d.estado, fecha: d.fecha || '', origen: d.origen || 'script',
      grupo: porFirma.has(firma) ? porFirma.get(firma).regla.split(' ')[0] : '' }));
  }
  function aplicarDecisiones(lista) {
    let n = 0;
    (Array.isArray(lista) ? lista : []).forEach(d => {
      if (!d || typeof d.firma !== 'string' || !/^(confirmado|descartado|pendiente)$/.test(d.estado || '')) return;
      const firma = d.firma.split('||').filter(Boolean).sort().join('||');
      const actual = DEC[firma];
      if (actual && String(actual.fecha || '') >= String(d.fecha || '')) return;
      DEC[firma] = { estado: d.estado, fecha: String(d.fecha || new Date().toISOString()), origen: 'dashboard' + (d.por ? ' (' + String(d.por).slice(0, 40) + ')' : '') };
      n++;
    });
    if (n) guardarDec();
    return n;
  }

  // =====================================================================
  // 4. CAPTURA POR RED (lee las respuestas JSON que la página ya descarga)
  // =====================================================================
  function aplanar(o, p = '', out = {}) {
    if (o && typeof o === 'object' && !Array.isArray(o)) {
      Object.keys(o).forEach(k => aplanar(o[k], p ? p + '.' + k : k, out));
    } else if (Array.isArray(o) && o.every(x => typeof x !== 'object')) {
      out[p] = o;
    } else if (Array.isArray(o)) {
      o.forEach((x, i) => aplanar(x, p + '[' + i + ']', out));
    } else out[p] = o;
    return out;
  }

  function desdeApi(o) {
    const f = aplanar(o);
    const keys = Object.keys(f);
    const get = (...res) => {
      for (const re of res) {
        const k = keys.find(k => re.test(k) && f[k] !== '' && f[k] != null && typeof f[k] !== 'object');
        if (k) return f[k];
      }
      return '';
    };
    const fotos = [];
    keys.forEach(k => {
      const vals = Array.isArray(f[k]) ? f[k] : [f[k]];
      vals.forEach(v => { if (typeof v === 'string' && /^https?:\/\//.test(v) && (/\.(jpe?g|png|webp|heic)(\?|$)/i.test(v) || /image|photo|picture|img/i.test(k))) fotos.push(limpiarFoto(v)); });
    });
    const fechaRaw = get(/defect.?(date|time)/i, /report\w*(date|time)/i, /created/i, /(date|time)/i);
    return {
      idDefecto: get(/^defect.?id$/i, /(^|\.)defect.?id$/i, /^id$/i),
      tipo: get(/defect.?type/i, /^type$/i, /category/i),
      subtipo: get(/sub.?type/i, /sub.?category/i, /defect.?reason/i),
      sitio: get(/report\w*site/i, /report\w*(node|fc|warehouse)/i, /^site/i),
      sitioLiberacion: get(/release\w*site/i, /tdr\w*site/i, /origin/i, /source\w*site/i),
      vrid: get(/vrid/i),
      aa: get(/report\w*by/i, /created.?by/i, /reporter/i, /submitted.?by/i),
      fecha: fechaRaw ? String(fechaRaw) : '',
      ts: parseFecha(fechaRaw),
      comentario: get(/defect.?comment/i, /^comment/i, /description/i, /notes?$/i),
      disputadoPor: get(/disput\w*by/i),
      comentarioDisputa: get(/disput\w*comment/i),
      motivoDisputa: get(/reason.?code/i, /disput\w*reason/i),
      estadoDisputa: get(/disput\w*status/i, /^status$/i),
      fotos: [...new Set(fotos)],
    };
  }

  function ingerirJson(url, data) {
    // Bitácora de TODAS las respuestas JSON (para el Diagnóstico), tengan o no VRID
    try {
      W.__gtdrRed = W.__gtdrRed || [];
      const muestra = Array.isArray(data) ? data[0] : data;
      W.__gtdrRed.push({
        url: String(url).slice(0, 200),
        tipo: Array.isArray(data) ? 'lista(' + data.length + ')' : 'objeto',
        claves: muestra && typeof muestra === 'object' ? Object.keys(muestra).slice(0, 40) : [],
        ejemplo: redactar(JSON.stringify(muestra)).slice(0, 1500),
      });
      if (W.__gtdrRed.length > 25) W.__gtdrRed.shift();
    } catch (e) { /* ignorar */ }
    const encontrados = [];
    (function walk(o, d) {
      if (!o || d > 7) return;
      if (Array.isArray(o)) { o.forEach(x => walk(x, d + 1)); return; }
      if (typeof o === 'object') {
        const ks = Object.keys(o);
        if (ks.some(k => /vrid|vehicle.?run|defect.?id/i.test(k))) encontrados.push(o);
        else ks.forEach(k => walk(o[k], d + 1));
      }
    })(data, 0);
    if (!encontrados.length) return;
    W.__gtdrMuestraApi = { url, ejemplo: encontrados.slice(0, 3) };
    console.log('[GTDR-dup] API capturada:', url, encontrados.length, 'registros. Ejemplo:', encontrados[0]);
    encontrados.forEach(o => upsert(desdeApi(o), 'api'));
    guardar();
    programarRender();
  }

  if (CFG.capturaRed) try {
    const oFetch = W.fetch;
    if (oFetch) {
      W.fetch = function (...args) {
        return oFetch.apply(this, args).then(res => {
          try {
            const url = (args[0] && args[0].url) || String(args[0]);
            const ct = (res.headers && res.headers.get('content-type')) || '';
            if (/json/i.test(ct)) res.clone().json().then(j => ingerirJson(url, j)).catch(() => {});
          } catch (e) { /* ignorar */ }
          return res;
        });
      };
    }
    const XP = W.XMLHttpRequest && W.XMLHttpRequest.prototype;
    if (XP) {
      const oOpen = XP.open, oSend = XP.send;
      XP.open = function (m, url) { this.__gtdrUrl = url; return oOpen.apply(this, arguments); };
      XP.send = function () {
        this.addEventListener('load', function () {
          try {
            let j = null;
            if (this.responseType === 'json') j = this.response;
            else if (this.responseType === '' || this.responseType === 'text') {
              const t = this.responseText || '';
              if (/^\s*[\[{]/.test(t)) j = JSON.parse(t);
            }
            if (j) ingerirJson(this.__gtdrUrl, j);
          } catch (e) { /* ignorar */ }
        });
        return oSend.apply(this, arguments);
      };
    }
  } catch (e) { console.warn('[GTDR-dup] No se pudo interceptar la red; se usará solo el escaneo de pantalla.', e); }

  // =====================================================================
  // 5. CAPTURA POR PANTALLA (abre cada tarjeta y lee el detalle)
  // =====================================================================
  const enPanel = el => !!el.closest('#gtdr-dup-panel');

  // Texto visible de la página SIN el texto del panel del script
  function textoPagina() {
    const t = document.body ? (document.body.innerText || '') : '';
    const p = document.getElementById('gtdr-dup-panel');
    if (!p) return t;
    const pl = new Set((p.innerText || '').split('\n').map(s => s.trim()).filter(Boolean));
    return t.split('\n').filter(l => !pl.has(l.trim())).join('\n');
  }

  function hojasConTexto(label) {
    const objetivo = norm(label);
    return [...document.querySelectorAll('body *')].filter(el =>
      el.childElementCount === 0 && !enPanel(el) && norm(el.textContent).replace(/:$/, '') === objetivo);
  }

  function valorDeEtiqueta(labelEl) {
    // a) valor en el siguiente hermano
    const sib = labelEl.nextElementSibling;
    if (sib && sib.textContent.trim() && !LABEL_SET.has(norm(sib.textContent))) return sib.textContent.trim();
    // b) valor dentro del mismo contenedor
    const p = labelEl.parentElement;
    if (p) {
      const lineas = (p.innerText || '').split('\n').map(s => s.trim()).filter(Boolean);
      const i = lineas.findIndex(l => norm(l) === norm(labelEl.textContent));
      if (i >= 0 && lineas[i + 1] && !LABEL_SET.has(norm(lineas[i + 1]))) return lineas[i + 1];
      // c) diseño en filas: fila de etiquetas y debajo fila de valores
      const fila = p.nextElementSibling;
      const idx = [...p.children].indexOf(labelEl);
      if (fila && fila.children[idx]) return fila.children[idx].textContent.trim();
    }
    return '';
  }

  function leerEtiqueta(label) {
    const els = hojasConTexto(label).filter(el => !tarjetaDe(el));
    for (const el of els) { const v = valorDeEtiqueta(el); if (v) return v; }
    return '';
  }

  function leerAlguna(lista) {
    for (const l of lista) { const v = leerEtiqueta(l); if (v) return v; }
    return '';
  }

  // Lee TODOS los pares "etiqueta → valor" fuera de la lista de tarjetas (panel de detalle).
  // Sirve para el Diagnóstico y para autodetectar campos cuyo nombre exacto no conocemos.
  function camposDetalle() {
    const tarjetas = obtenerTarjetas();
    const out = {};
    [...document.querySelectorAll('body *')].forEach(el => {
      if (el.childElementCount !== 0 || enPanel(el)) return;
      const t = (el.textContent || '').trim().replace(/:$/, '');
      if (!t || t.length > 45 || /@|https?:/.test(t) || !/^[A-ZÁÉÍÓÚ]/.test(t)) return;
      if (tarjetas.some(c => c.contains(el))) return;
      const v = valorDeEtiqueta(el);
      if (v && v.length < 200 && norm(v) !== norm(t) && !(t in out)) out[t] = v;
    });
    return out;
  }

  function tarjetaDe(el) {
    // Una tarjeta contiene "Defect reporting site" una sola vez y no contiene "Defect reported by"
    let c = el;
    const L = CFG.labels;
    const cuenta = (t, s) => t.split(s).length - 1;
    while (c && c !== document.body) {
      const t = c.innerText || '';
      if (t.includes(L.reportadoPor)) return null;
      if (t.includes(L.sitio) && (t.includes(L.vrid) || t.includes(L.isaid))) {
        // subir mientras el padre siga siendo una sola tarjeta (para incluir el título)
        while (c.parentElement && c.parentElement !== document.body) {
          const pt = c.parentElement.innerText || '';
          if (cuenta(pt, L.sitio) > 1 || pt.includes(L.reportadoPor) || pt.includes(L.cargarMas)) break;
          c = c.parentElement;
        }
        // Es tarjeta de la lista solo si su contenedor tiene otras tarjetas o el botón "Load more"
        // (así se evita confundir un bloque del panel de detalle con una tarjeta)
        const padre = (c.parentElement && c.parentElement.innerText) || '';
        if (cuenta(padre, L.sitio) > 1 || padre.includes(L.cargarMas)) return c;
        return null;
      }
      c = c.parentElement;
    }
    return null;
  }

  function obtenerTarjetas() {
    const set = new Set();
    hojasConTexto(CFG.labels.sitio).forEach(l => { const t = tarjetaDe(l); if (t) set.add(t); });
    return [...set];
  }

  function leerTarjeta(card) {
    const lineas = (card.innerText || '').split('\n').map(s => s.trim()).filter(Boolean);
    const valores = lineas.filter(l => !LABEL_SET.has(norm(l)));
    const tipo = valores[0] || '';
    const resto = valores.slice(1);
    const sitio = resto.find(v => /^[A-Z]{3}\d{1,2}$/.test(v)) || '';
    // 1.8.4: las tarjetas inbound muestran ISAID (solo números) en lugar de VRID
    const tipoId = lineas.some(l => norm(l) === norm(CFG.labels.isaid)) ? 'ISAID' : 'VRID';
    const reId = tipoId === 'ISAID' ? /^\d{6,16}$/ : /^[0-9A-Z]{8,11}$/;
    const vrid = resto.find(v => reId.test(v) && /\d/.test(v) && v !== sitio) || '';
    return { tipo, sitio, vrid, tipoId };
  }

  function fotosDetalle() {
    return [...document.images]
      .filter(img => !enPanel(img) && !tarjetaDe(img) && (img.naturalWidth || img.width) >= 200)
      .map(img => limpiarFoto(img.currentSrc || img.src))
      .filter(Boolean);
  }

  // Encabezado del detalle: "Stacking Defect | Pallets Leaning", "Defect found at: MID1" y "No Upstream event found"
  const escRe = t => t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  function encabezadoDetalle() {
    const t = textoPagina();
    const h = t.match(/^[ \t]*([A-Za-z][A-Za-z ]*Defect)[ \t]*\|[ \t]*([^\n|]+?)[ \t]*$/m);
    const s = t.match(new RegExp(escRe(CFG.labels.encontradoEn) + '\\s*:?\\s*([A-Z]{3}\\d{1,2})\\b'));
    return {
      tipoDetalle: h ? h[1].trim() : '',
      subtipo: h ? h[2].trim() : '',
      sitioDetalle: s ? s[1] : '',
      sinUpstream: new RegExp(escRe(CFG.labels.sinUpstream), 'i').test(t),
    };
  }

  // Barrera 1.8.0: el encabezado del detalle debe decir el mismo tipo y sitio que la tarjeta
  function contraTarjeta(base, det) {
    if (det.tipoDetalle && base.tipo && norm(det.tipoDetalle) !== norm(base.tipo))
      return 'el detalle dice "' + det.tipoDetalle + '" y la tarjeta "' + base.tipo + '"';
    if (det.sitioDetalle && base.sitio && det.sitioDetalle !== base.sitio)
      return 'el detalle dice sitio ' + det.sitioDetalle + ' y la tarjeta ' + base.sitio;
    return '';
  }

  function firmaDetalle() {
    const e = encabezadoDetalle();
    return [leerEtiqueta(CFG.labels.reportadoPor), leerEtiqueta(CFG.labels.fecha), leerEtiqueta(CFG.labels.comentario), fotosDetalle().join(','),
      e.tipoDetalle, e.subtipo, e.sitioDetalle].join('|');
  }

  function leerDetalle() {
    const L = CFG.labels;
    let aa = leerEtiqueta(L.reportadoPor);
    if (!/@|^[a-z0-9]{3,12}$/i.test(aa)) {
      const m = (document.body.innerText || '').split(L.reportadoPor)[1];
      const em = m && m.match(/[a-z0-9._-]+@amazon\.com/i);
      if (em) aa = em[0];
    }
    const fecha = leerEtiqueta(L.fecha);
    const campos = camposDetalle();
    // Sitio que liberó el tráiler: campo del detalle si existe; si no, texto libre; si no, el del panel (en upsert)
    const kSitio = Object.keys(campos).find(k => norm(k).startsWith(norm(CFG.labels.liberacion))) || Object.keys(campos).find(k => /releas|liberad|tdr|origin|origen/i.test(k) && /site|sitio|node/i.test(k));
    const enc = encabezadoDetalle();
    let sitioLib = kSitio ? campos[kSitio] : '';
    if (!sitioLib && !enc.sinUpstream) {
      // Texto libre tipo "... last TDR release ... QYY7"
      const m = textoPagina().match(/(?:TDR|[Rr]eleas\w*)[^\n]{0,80}?\b([A-Z]{3}\d{1,2})\b/);
      if (m) sitioLib = m[1];
    }
    const fotos = [...new Set(fotosDetalle())];
    const infos = fotos.map(infoFoto).filter(Boolean);
    const fDef = infos.find(i => !i.carga), fCar = infos.find(i => i.carga);
    return {
      idFotoDefecto: fDef ? fDef.id : '',
      idFotoCarga: fCar ? fCar.id : '',
      vista: vistaActual(),
      aa, fecha, ts: parseFecha(fecha),
      comentario: leerEtiqueta(L.comentario),
      disputadoPor: leerEtiqueta(L.disputadoPor),
      comentarioDisputa: leerEtiqueta(L.comentarioDisputa),
      motivoDisputa: leerEtiqueta(L.motivoDisputa),
      sitioLiberacion: (sitioLib.match(/\b[A-Z]{3}\d{1,2}\b/) || [''])[0],
      tipoDetalle: enc.tipoDetalle, subtipo: enc.subtipo, sitioDetalle: enc.sitioDetalle, sinUpstream: enc.sinUpstream,
      camposDetalle: campos,
      fotos,
    };
  }

  // Lectura ESTABLE: el detalle debe leerse igual N veces seguidas (evita leer a medio cargar)
  async function lecturaEstable() {
    const clave = d => JSON.stringify([d.aa, d.fecha, d.comentario, d.idFotoDefecto, d.idFotoCarga, d.motivoDisputa, d.disputadoPor,
      d.tipoDetalle, d.subtipo, d.sitioDetalle, d.sinUpstream]);
    let prev = null, iguales = 0;
    for (let i = 0; i < 10 && iguales < CFG.lecturasEstables; i++) {
      if (i) await sleep(300);
      const d = leerDetalle();
      if (!d.aa || !d.fecha) { prev = null; iguales = 0; continue; }
      if (prev && clave(d) === clave(prev)) iguales++; else { prev = d; iguales = 1; }
    }
    if (prev) delete prev.camposDetalle;
    return iguales >= CFG.lecturasEstables ? prev : null;
  }

  function vistaActual() {
    const f = leerEtiqueta(CFG.labels.filtro);
    return (location.pathname.split('/').filter(Boolean).slice(-1)[0] || '') + (f ? ' | ' + f : '');
  }

  async function esperarCambio(firmaPrevia, maxMs) {
    const t0 = Date.now();
    await sleep(CFG.pausaClickMs);
    while (Date.now() - t0 < (maxMs || CFG.esperaDetalleMs)) {
      const f = firmaDetalle();
      if (f !== firmaPrevia && f.replace(/\|/g, '')) { await sleep(300); return true; }
      await sleep(200);
    }
    return false;
  }

  // Clic "realista": secuencia completa de eventos de puntero/ratón sobre el centro del elemento.
  // Muchas páginas (React) ignoran un .click() simple.
  function clicReal(el) {
    if (!el) return;
    el.scrollIntoView({ block: 'center' });
    const r = el.getBoundingClientRect();
    const x = r.left + Math.min(r.width / 2, 60), y = r.top + r.height / 2;
    const o = { bubbles: true, cancelable: true, view: W, clientX: x, clientY: y, button: 0, buttons: 1 };
    const P = W.PointerEvent || W.MouseEvent;
    try { el.dispatchEvent(new P('pointerover', o)); el.dispatchEvent(new P('pointerdown', o)); } catch (e) { /* */ }
    el.dispatchEvent(new W.MouseEvent('mouseover', o));
    el.dispatchEvent(new W.MouseEvent('mousedown', o));
    if (el.focus) try { el.focus({ preventScroll: true }); } catch (e) { /* */ }
    try { el.dispatchEvent(new P('pointerup', Object.assign({}, o, { buttons: 0 }))); } catch (e) { /* */ }
    el.dispatchEvent(new W.MouseEvent('mouseup', Object.assign({}, o, { buttons: 0 })));
    el.dispatchEvent(new W.MouseEvent('click', Object.assign({}, o, { buttons: 0 })));
  }

  // Posibles objetivos de clic dentro / alrededor de la tarjeta
  function objetivosClic(card) {
    const r = card.getBoundingClientRect();
    const enPunto = document.elementFromPoint(r.left + Math.min(r.width / 2, 60), r.top + r.height / 2);
    const lista = [
      card.querySelector('a, button, [role="button"], [role="option"], [role="tab"], [tabindex]'),
      enPunto && card.contains(enPunto) ? enPunto : null,
      card,
      card.parentElement,
      card.firstElementChild,
    ];
    return [...new Set(lista.filter(Boolean))];
  }

  // Texto del panel de detalle (todo lo visible que NO es tarjeta de la lista ni el panel del script)
  function textoDetalle() {
    const tarjetas = obtenerTarjetas();
    return [...document.querySelectorAll('body *')]
      .filter(el => el.childElementCount === 0 && !enPanel(el) && !tarjetas.some(c => c.contains(el)))
      .map(el => (el.textContent || '').trim()).filter(Boolean).join('\n');
  }
  const RE_VRID = /\b(?=[0-9A-Z]{9,10}\b)(?=[0-9A-Z]*\d)(?=[0-9A-Z]*[A-Z])[0-9A-Z]{9,10}\b/g;

  // ¿El detalle mostrado corresponde a esta tarjeta?
  // true = el detalle muestra el mismo VRID · false = muestra OTRO VRID · null = el detalle no muestra VRID
  function detalleCoincide(vrid) {
    const toks = (textoDetalle().match(RE_VRID) || []).filter(t => !/^[A-Z]{3}\d{1,2}$/.test(t));
    if (!toks.length || !vrid) return null;
    return toks.includes(vrid);
  }

  async function abrirTarjeta(card, firmaPrevia) {
    for (const el of objetivosClic(card)) {
      clicReal(el);
      if (await esperarCambio(firmaPrevia)) return true;
    }
    return false;
  }

  function botonCargarMas() {
    return [...document.querySelectorAll('button, a, [role="button"]')]
      .find(b => !enPanel(b) && norm(b.textContent) === norm(CFG.labels.cargarMas) && !b.disabled);
  }

  async function cargarTodo() {
    for (let i = 0; i < CFG.maxLoadMore; i++) {
      const b = botonCargarMas();
      if (!b) break;
      const antes = obtenerTarjetas().length;
      b.click();
      estado(`Cargando más defectos... (${antes})`);
      const t0 = Date.now();
      while (Date.now() - t0 < 6000 && obtenerTarjetas().length === antes) await sleep(300);
      if (obtenerTarjetas().length === antes) break;
    }
  }

  let escaneando = false;
  async function escanear(cargarTodos) {
    if (escaneando) return;
    escaneando = true;
    try {
      if (cargarTodos) await cargarTodo();
      const tarjetas = obtenerTarjetas();
      if (!tarjetas.length) { estado('No encontré tarjetas de defectos en pantalla.'); return; }
      const vistos = new Set();
      const scanId = Date.now();
      let ok = 0, sinCambio = 0, noCoincide = 0, inestable = 0, idFotoPrev = '', basePrev = null;
      // Abrir primero OTRA tarjeta para que la primera también tenga que cambiar el detalle
      if (tarjetas.length > 1) { await abrirTarjeta(tarjetas[tarjetas.length - 1], firmaDetalle()); }
      let firma = firmaDetalle();
      for (let i = 0; i < tarjetas.length; i++) {
        const card = tarjetas[i];
        const base = leerTarjeta(card);
        const cambio = tarjetas.length === 1 ? true : await abrirTarjeta(card, firma);
        const coincide = base.tipoId === 'ISAID' ? null : detalleCoincide(base.vrid);
        let reg;
        if (!cambio) {
          sinCambio++;
          reg = Object.assign({}, base, { verificado: false, estadoCaptura: 'NO VERIFICADO: el detalle no cambió al abrir la tarjeta' });
        } else if (coincide === false) {
          noCoincide++;
          reg = Object.assign({}, base, { verificado: false, estadoCaptura: 'NO VERIFICADO: el detalle muestra otro VRID' });
        } else {
          const det = await lecturaEstable();
          if (!det) {
            inestable++;
            reg = Object.assign({}, base, { verificado: false, estadoCaptura: 'NO VERIFICADO: lectura inestable (el detalle seguía cambiando o venía incompleto)' });
          } else if (contraTarjeta(base, det)) {
            noCoincide++;
            reg = Object.assign({}, base, { verificado: false, estadoCaptura: 'NO VERIFICADO: ' + contraTarjeta(base, det) });
          } else if (det.idFotoDefecto && det.idFotoDefecto === idFotoPrev && !(
            // Excepción: mismo VRID con OTRO tipo y el encabezado confirma el tipo de esta tarjeta = mismo reporte con 2 tipos
            basePrev && basePrev.vrid === base.vrid && norm(basePrev.tipo) !== norm(base.tipo) &&
            det.tipoDetalle && norm(det.tipoDetalle) === norm(base.tipo))) {
            sinCambio++;
            reg = Object.assign({}, base, { verificado: false, estadoCaptura: 'NO VERIFICADO: misma foto de defecto que la tarjeta anterior' });
          } else {
            ok++;
            idFotoPrev = det.idFotoDefecto || idFotoPrev;
            basePrev = base;
            reg = Object.assign({}, base, det, {
              verificado: true, scanNoConfiable: false,
              estadoCaptura: det.tipoDetalle && det.sitioDetalle ? 'OK (tipo y sitio confirmados en el detalle)'
                : coincide === true ? 'OK (VRID confirmado en el detalle)' : 'OK (detalle cambió y lectura estable)',
            });
          }
          firma = firmaDetalle();
        }
        delete reg.camposDetalle;
        if (reg.verificado) delete DB[claveRegistro(Object.assign({}, base, { verificado: false }))];
        upsert(Object.assign(reg, { posLista: i + 1, scanId }), 'dom', vistos);
        estado(`Escaneando ${i + 1}/${tarjetas.length}... (ok ${ok}, sin verificar ${sinCambio + noCoincide})`);
      }
      // Barrera: si falla demasiado, el escaneo completo no es confiable
      const fallas = sinCambio + noCoincide + inestable;
      const malo = fallas / tarjetas.length > CFG.umbralScanNoConfiable;
      if (malo) Object.values(DB).filter(r => r.scanId === scanId && r.verificado).forEach(r => { r.scanNoConfiable = true; });
      guardar();
      render();
      estado(`Listo: ${tarjetas.length} tarjetas. Verificadas: ${ok}.` +
        (fallas ? ` NO verificadas: ${fallas} (ábrelas a mano con "Captura manual" activa).` : '') +
        (malo ? ' ⚠ ESCANEO POCO CONFIABLE: más del ' + Math.round(CFG.umbralScanNoConfiable * 100) + '% falló; sus datos quedan en confianza MEDIA.' : ''));
    } finally { escaneando = false; }
  }

  // Captura MANUAL: cuando TÚ das clic en una tarjeta, el script guarda el detalle que se abre.
  // Es la forma más confiable: el clic es real y el detalle siempre corresponde a la tarjeta.
  let tarjetaManual = null, firmaManual = '', timerManual = null;
  document.addEventListener('click', ev => {
    if (!ES_GTDR || !ev.isTrusted || escaneando || enPanel(ev.target)) return;
    if (!GM_getValue('gtdr_captura_manual', true)) return;
    const card = tarjetaDe(ev.target);
    if (!card) return;
    tarjetaManual = card; firmaManual = firmaDetalle();
    clearTimeout(timerManual);
    const t0 = Date.now();
    (async function esperar() {
      while (Date.now() - t0 < 6000) {
        await sleep(250);
        if (tarjetaManual !== card) return;
        if (firmaDetalle() !== firmaManual) {
          await sleep(300);
          const base = leerTarjeta(card);
          if (base.tipoId !== 'ISAID' && detalleCoincide(base.vrid) === false) { estado('Captura manual: el detalle muestra otro VRID, no se guardó.'); return; }
          const det = await lecturaEstable();
          if (!det) { estado('Captura manual: la lectura no fue estable, vuelve a dar clic en la tarjeta.'); return; }
          const errT = contraTarjeta(base, det);
          if (errT) { estado('Captura manual: ' + errT + ', no se guardó. Vuelve a dar clic en la tarjeta.'); return; }
          const reg = Object.assign({}, base, det, { verificado: true, scanNoConfiable: false, estadoCaptura: 'OK (captura manual)' });
          // Si existía como NO VERIFICADO, se reemplaza
          delete DB[claveRegistro(Object.assign({}, base, { verificado: false }))];
          upsert(reg, 'manual');
          guardar(); render();
          const g = DB[claveRegistro(reg)] || {};
          estado('Captura manual guardada: ' + base.vrid + ' · ' + (normAA(reg.aa) || '?') +
            (g.auditado ? ' · Auditoría: ' + g.auditado : '') +
            (g.discrepancia ? ' · ⚠ Difiere de la lectura anterior: ' + g.discrepancia : ''));
          return;
        }
      }
      estado('Captura manual: el detalle no cambió (¿ya estaba abierto este defecto?).');
    })();
  }, true);

  // =====================================================================
  // 6. LÓGICA DE DUPLICADOS
  // =====================================================================
  // R1 ALTA : mismo AA + mismo VRID + mismo tipo de defecto           -> duplicado
  // R2 ALTA : la misma foto aparece en dos reportes distintos          -> duplicado / evidencia reciclada
  // R3 MEDIA: mismo AA + mismo VRID con tipos distintos               -> posible doble conteo del mismo problema
  // R4 BAJA : mismo AA + mismo tipo + mismo comentario, VRIDs distintos,
  //           dentro de CFG.ventanaMin minutos                        -> posible copia/pega o VRID equivocado
  // Dentro de cada grupo, el reporte más antiguo se toma como ORIGINAL; los demás se sugieren para disputa.
  const PESO = { ALTA: 3, MEDIA: 2, BAJA: 1 };
  const RANGO = a => !a ? -1 : a.startsWith('Ya disputado') ? 5 : a.startsWith('Disputar') ? 4 : a.startsWith('Pendiente de confirmar') ? 3
    : a.startsWith('Revisar') ? 2 : (a.startsWith('Original') || a.startsWith('Mantener')) ? 1 : 0;
  // 1.8.3: un "Ya disputado como duplicado" solo cuenta como duplicado si tiene sustento (dupSoportado)
  const esDup = r => !!r.dupSoportado || (!!r.accion && (r.accion.startsWith('Disputar') || r.accion.startsWith('Pendiente de confirmar')));
  const yaDisputado = r => !!norm(r.disputadoPor);
  // 1.8.4: dirección del defecto
  const esPropio = x => !!x && CFG.sitiosPropios.some(p => norm(p) === norm(x));
  function direccionDe(r) {
    if (r.tipoId === 'ISAID') return 'Inbound';
    const vs = vistasDe(r);
    if (vs.length && vs.every(v => v === 'Reported')) return 'Inbound'; // en Reported todo lo reportó nuestro sitio
    if (esPropio(r.sitio) && !(esPropio(r.sitioLiberacion) && norm(r.sitioLiberacion) !== norm(r.sitio))) return 'Inbound';
    return 'Outbound';
  }
  // 1.8.5: categoría del defecto
  function categoriaDe(r) {
    if (r.direccion !== 'Inbound') return 'Contra nosotros';
    const vs = vistasDe(r);
    if (vs.includes('Assigned') || vs.includes('Disputed')) return 'Autoasignado';
    if (vs.includes('Reported')) return 'Reportado a otro sitio';
    return 'Autoasignado'; // vista desconocida: se trata como asignado (es lo que más nos pega), con aviso
  }
  function motivoInbound(r) {
    if (r.tipoId === 'ISAID') return 'Carga de proveedor (ISAID)';
    if (r.sinUpstream) return 'Sin sitio de origen (No Upstream event found)';
    if (r.sitioLiberacion && norm(r.sitioLiberacion) === norm(r.sitio)) return 'Tráiler liberado por nuestro mismo sitio';
    return 'Reportado por nuestro sitio';
  }
  const dispDuplicado = r => yaDisputado(r) && /duplic/.test(norm(r.comentarioDisputa));
  const fmtMin = m => m < 60 ? m + ' min' : Math.floor(m / 60) + ' h ' + (m % 60) + ' min';

  // Cada registro recibe CONFIANZA: ALTA (todo cuadra), MEDIA (algún aviso), BAJA (error: no se usa)
  const SITIO_RE = /^[A-Z]{3}\d{1,2}$/, VRID_RE = /^(?=.*\d)(?=.*[A-Z])[0-9A-Z]{8,11}$/, AA_RE = /^[a-z0-9._-]{2,20}$/;
  function validarTodos(todos) {
    const ahora = Date.now();
    const cargaPorId = {}, cargaPorVrid = {};
    todos.forEach(r => {
      if (!r.idFotoCarga || r.verificado === false) return;
      (cargaPorId[r.idFotoCarga] = cargaPorId[r.idFotoCarga] || new Set()).add(r.vrid);
      (cargaPorVrid[r.vrid] = cargaPorVrid[r.vrid] || new Set()).add(r.idFotoCarga);
    });
    todos.forEach(r => {
      const err = [], av = [];
      if (r.verificado === false) err.push(r.estadoCaptura || 'No verificado');
      if (r.errorCaptura) err.push(r.errorCaptura);
      if (r.direccion === 'Inbound' ? !/^[0-9A-Z]{6,16}$/.test(r.vrid || '') : !VRID_RE.test(r.vrid || '')) err.push('VRID con formato inválido');
      if (r.direccion === 'Inbound') av.push(r.categoria + ': ' + (r.tipoId === 'ISAID' ? 'tarjeta con ISAID' : 'lo reportó nuestro sitio (' + r.sitio + ')'));
      if (r.direccion === 'Inbound' && !vistasDe(r).length) av.push('No se sabe en qué vista salió');
      if (r.direccion !== 'Inbound' && esPropio(r.sitio)) av.push('Entre sitios propios: ' + r.sitioLiberacion + ' → ' + r.sitio);
      if (r.verificado !== false) {
        if (!AA_RE.test(normAA(r.aa))) err.push('Login del AA inválido o vacío');
        const ts = r.ts || parseFecha(r.fecha);
        if (!ts) err.push('Fecha ilegible');
        else {
          if (ts > ahora + 3600000) err.push('Fecha en el futuro');
          if (ts < ahora - CFG.diasMaxAntiguedad * 86400000) av.push('Reporte con más de ' + CFG.diasMaxAntiguedad + ' días');
        }
        if (r.discrepancia) (r.discrepancia.startsWith('Corregido') ? av : err).push('Discrepancia: ' + r.discrepancia);
        if (r.auditado === 'DISCREPANCIA') err.push('Auditoría con discrepancia');
        if (!norm(r.comentario)) av.push('Sin comentario');
        if (!r.idFotoDefecto) av.push('Sin foto de defecto');
        if (!r.idFotoCarga) av.push('Sin foto de carga');
        if (r.idFotoCarga && cargaPorId[r.idFotoCarga].size > 1) av.push('Foto de carga compartida con otro VRID');
        if (cargaPorVrid[r.vrid] && cargaPorVrid[r.vrid].size > 1) av.push('El VRID tiene más de una foto de carga');
        if (!CFG.causas.some(([n]) => (r.causa || '').includes(n))) av.push('Causa no clasificada');
        if (r.scanNoConfiable) av.push('Escaneo con muchas fallas');
        if (!r.tipoDetalle || !r.sitioDetalle) av.push('No se pudo comparar el detalle con la tarjeta (tipo / sitio)');
        if (r.sinUpstream) av.push('GTDR no encontró la liberación de origen (No Upstream event found)');
      }
      if (!SITIO_RE.test(r.sitio || '')) av.push('Sitio que reporta inválido o vacío');
      if (r.avisoSitio) av.push(r.avisoSitio);
      if (r.direccion !== 'Inbound' && !r.sitioLiberacion && !r.sinUpstream && r.verificado !== false) av.push('Sin sitio de origen: GTDR no lo mostró');
      if (r.sitio && r.sitioLiberacion && r.sitio === r.sitioLiberacion) av.push('El sitio que reporta es el mismo que liberó');
      if (r.tipo && !CFG.tiposConocidos.some(t => norm(t) === norm(r.tipo))) av.push('Tipo de defecto nuevo: ' + r.tipo);
      r.confianza = err.length ? 'BAJA' : av.length ? 'MEDIA' : 'ALTA';
      r.avisos = err.concat(av).join('; ');
      if (err.length && !r.accion) r.accion = 'Recapturar (' + err[0] + ')';
    });
  }

  // Causa concreta a partir del comentario (máx. 2 causas). Si no hay coincidencia: subtipo o tipo.
  function causaDe(r) {
    const n = norm(r.comentario);
    const out = [];
    CFG.causas.forEach(([nombre, re]) => { if (n && re.test(n) && !out.includes(nombre)) out.push(nombre); });
    // 1.8.0: si el comentario no dice nada útil, probar con el subtipo del encabezado (ej. "Pallets Leaning")
    if (!out.length && r.subtipo) {
      const ns = norm(r.subtipo);
      CFG.causas.forEach(([nombre, re]) => { if (re.test(ns) && !out.includes(nombre)) out.push(nombre); });
    }
    const gen = 'Estiba mal armada';
    if (out.length > 1 && out.includes(gen) && !CFG.estibaExplicita.test(n)) out.splice(out.indexOf(gen), 1);
    return out.slice(0, 2).join(' + ') || r.subtipo || r.tipo || 'Otro / revisar';
  }
  const pad2 = n => String(n).padStart(2, '0');
  function fechaCorta(r) {
    const t = r.ts || parseFecha(r.fecha);
    if (!t) return r.fecha || '';
    const d = new Date(t);
    return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())} ${pad2(d.getHours())}:${pad2(d.getMinutes())}`;
  }

  // 1.8.6: ¿el subtipo apunta a la misma causa que el comentario? (sirve para desempatar reportes de la misma hora)
  function subtipoCoincide(r) {
    if (!r.subtipo || !norm(r.comentario)) return false;
    const ns = norm(r.subtipo), nc = norm(r.comentario);
    return CFG.causas.some(([, re]) => re.test(ns) && re.test(nc));
  }
  // Orden de un grupo: fecha → (misma fecha) el que coincide con la causa del comentario → posLista → clave
  const ordenGrupo = (a, b) => ((a.ts || 0) - (b.ts || 0)) || ((+subtipoCoincide(b)) - (+subtipoCoincide(a))) ||
    ((+a.posLista || 0) - (+b.posLista || 0)) || String(a._k).localeCompare(String(b._k));

  function agrupar(recs, fn) {
    const m = new Map();
    recs.forEach(r => { const k = fn(r); if (!k) return; if (!m.has(k)) m.set(k, []); m.get(k).push(r); });
    return [...m.values()].filter(g => g.length > 1);
  }

  function detectar() {
    const todos = Object.values(DB);
    todos.forEach(r => { r.grupos = []; r.severidad = ''; r.accion = ''; r.errorCaptura = ''; r.confirmacion = ''; r.todoDisputado = false; r.dupSoportado = false; r.sinOriginal = false; r.causa = causaDe(r);
      r.direccion = direccionDe(r); r.categoria = categoriaDe(r); r.vistas = vistasDe(r); r.gruposPropios = []; r.esDupPropio = false;
      r.estadoDisputa = estadoGtdr(r); // 1.9.0
      if (!r.ts && r.fecha) r.ts = parseFecha(r.fecha); });

    // R0 – ERROR DE CAPTURA: el mismo AA + misma fecha al SEGUNDO + mismo comentario en VRIDs distintos
    // es imposible en la práctica (nadie sube varios reportes en el mismo segundo): significa que el script
    // leyó el mismo detalle para varias tarjetas. Esos registros NO se usan para detectar duplicados.
    agrupar(todos.filter(r => r.verificado !== false), r => r.aa && r.fecha ? [normAA(r.aa), r.fecha, norm(r.comentario)].join('|') : null)
      .filter(g => new Set(g.map(r => norm(r.vrid))).size > 1)
      .forEach(g => g.forEach(r => {
        r.errorCaptura = 'Mismo AA, fecha y comentario en ' + new Set(g.map(x => x.vrid)).size + ' VRIDs distintos';
        r.accion = 'Recapturar (error de captura)';
      }));
    todos.filter(r => r.verificado === false).forEach(r => { r.accion = 'Recapturar (no verificado)'; });
    // R0b – ERROR DE CAPTURA: la misma foto de DEFECTO (mismo ID) en VRIDs distintos
    agrupar(todos.filter(r => r.verificado !== false && r.idFotoDefecto), r => r.idFotoDefecto)
      .filter(g => new Set(g.map(r => norm(r.vrid))).size > 1)
      .forEach(g => g.forEach(r => {
        r.errorCaptura = (r.errorCaptura ? r.errorCaptura + '; ' : '') + 'Misma foto de defecto en ' + new Set(g.map(x => x.vrid)).size + ' VRIDs distintos';
        r.accion = 'Recapturar (error de captura)';
      }));
    validarTodos(todos);
    // Solo confianza ALTA o MEDIA entra a la detección de duplicados
    // 1.8.4: los inbound no cuentan contra nuestro sitio: no entran a duplicados ni a defectos reales
    const recs = todos.filter(r => r.confianza !== 'BAJA' && r.direccion !== 'Inbound');
    todos.filter(r => r.direccion === 'Inbound' && r.confianza !== 'BAJA').forEach(r => {
      r.accion = r.categoria === 'Reportado a otro sitio' ? 'Informativo: lo reportamos a otro sitio'
        : yaDisputado(r) ? 'Autoasignado: ya disputado (por ' + normAA(r.disputadoPor) + ')'
        : 'Autoasignado: revisar si se disputa';
    });
    const grupos = [];
    const firmasG = new Map();
    const add = (regla, sev, g, notas) => {
      // Desempate (igual que Harmony): misma fecha → posLista → clave
      const orden = [...g].sort(ordenGrupo);
      const firmaG = orden.map(r => r._k).sort().join('||');
      // 1.8.0: el mismo conjunto de reportes puede caer en varias reglas (R1/R3/R2): se queda la primera y se suman las notas
      if (firmasG.has(firmaG)) {
        const gx = firmasG.get(firmaG);
        (notas || []).forEach(n => { if (!gx.notas.includes(n)) gx.notas.push(n); });
        return;
      }
      const id = 'G' + (grupos.length + 1);
      // Barrera humana: nada pasa a "Disputar" hasta que una persona confirme el grupo
      const dec = DEC[firmaG] && DEC[firmaG].estado !== 'pendiente' ? DEC[firmaG].estado : ''; // 1.9.1: 'pendiente' = se deshizo
      // Barrera 1.8.0: reportes del grupo que YA tienen una disputa en GTDR
      const disp = orden.filter(yaDisputado);
      const resto = orden.filter(r => !yaDisputado(r));
      const gr = { id, regla, sev, recs: orden, firma: firmaG, decision: dec, notas: [...(notas || [])], disputados: disp };
      // Si solo queda 1 reporte sin disputa, el grupo ya está resuelto: ese reporte se mantiene
      if (disp.length && resto.length <= 1) gr.decision = 'disputado';
      // 1.8.2: TODOS los reportes del grupo están disputados (incluido el que debía mantenerse)
      gr.todoDisputado = disp.length > 0 && resto.length === 0;
      // 1.8.3: los reportes disputados como duplicado son los duplicados del grupo. Si TODOS lo están,
      // el original (el más antiguo) se protege: sigue contando como defecto real.
      const dispDup = orden.filter(dispDuplicado);
      gr.protegido = dispDup.length === orden.length ? orden[0] : null;
      dispDup.forEach(r => { if (r !== gr.protegido) r.dupSoportado = true; });
      grupos.push(gr); firmasG.set(firmaG, gr);
      orden.forEach(r => r.grupos.push(id + ' ' + regla.split(' ')[0]));
      disp.forEach(r => {
        const acc = (r === gr.protegido ? 'Ya disputado como duplicado, pero es el original: cuenta como defecto real'
          : dispDuplicado(r) ? 'Ya disputado como duplicado' : 'Ya disputado') + ' (por ' + normAA(r.disputadoPor) + ')';
        if (RANGO(acc) > RANGO(r.accion)) r.accion = acc;
        r.confirmacion = 'Ya disputado en GTDR';
        if (gr.todoDisputado) r.todoDisputado = true;
        if (!r.severidad || PESO[sev] > PESO[r.severidad]) r.severidad = sev;
      });
      // 1.8.1: ¿alguna de las disputas existentes es por duplicado?
      gr.dispPorDup = disp.some(dispDuplicado);
      if (gr.decision === 'disputado') {
        const quien = [...new Set(disp.map(r => normAA(r.disputadoPor)))].join(', ');
        resto.forEach(r => {
          const acc = gr.dispPorDup ? 'Mantener (otro reporte del grupo ya está disputado como duplicado)'
            : 'Mantener mientras se resuelve la disputa de ' + quien + '. Si la rechazan, disputa este como duplicado';
          if (RANGO(acc) > RANGO(r.accion)) r.accion = acc;
          if (!r.confirmacion) r.confirmacion = 'Resuelto por disputa existente';
        });
        return;
      }
      resto.forEach((r, i) => {
        if (dec === 'descartado') {
          if (RANGO(r.accion) < 0) r.accion = 'No es duplicado (descartado en revisión)';
          if (!r.confirmacion) r.confirmacion = 'Descartado';
          return;
        }
        if (!r.severidad || PESO[sev] > PESO[r.severidad]) r.severidad = sev;
        const ref = (resto[0].vrid || '') + ' / ' + (resto[0].fecha || '');
        const acc = i === 0 ? 'Original (mantener)'
          : dec === 'confirmado' ? 'Disputar como duplicado de ' + ref
          : sev === 'BAJA' ? 'Revisar' : 'Pendiente de confirmar: posible duplicado de ' + ref;
        if (RANGO(acc) > RANGO(r.accion)) r.accion = acc;
        if (dec === 'confirmado') r.confirmacion = 'Confirmado';
        else if (!r.confirmacion) r.confirmacion = 'Pendiente';
      });
    };

    // Barrera 1.8.0: diferencias que sugieren DOS problemas reales del mismo tráiler y no un duplicado
    const diferencias = g => {
      const out = [];
      const ts = g.map(r => r.ts).filter(Boolean);
      if (ts.length === g.length) {
        const min = Math.round((Math.max(...ts) - Math.min(...ts)) / 60000);
        if (min > CFG.ventanaDupMin) out.push('hay ' + fmtMin(min) + ' entre los reportes');
      }
      if (new Set(g.map(r => r.causa || '')).size > 1) out.push('las causas son distintas');
      if (g.some(r => !norm(r.subtipo))) out.push('no se pudo leer el subtipo de todos');
      return out;
    };

    // R1 – mismo AA + VRID + tipo, con subtipos COMPATIBLES. 1.8.2: un subtipo vacío significa "no se sabe",
    // así que es compatible con cualquiera. ALTA solo si no hay diferencias; si las hay, baja a MEDIA ("Probable").
    agrupar(recs, r => r.aa && r.vrid ? [normAA(r.aa), norm(r.vrid), norm(r.tipo)].join('|') : null)
      .forEach(g => {
        const subs = [...new Set(g.map(r => norm(r.subtipo)).filter(Boolean))];
        const sinSub = g.filter(r => !norm(r.subtipo));
        const conjuntos = subs.length ? subs.map(x => g.filter(r => norm(r.subtipo) === x).concat(sinSub)) : [g];
        conjuntos.filter(c => c.length > 1).forEach(c => {
          const d = diferencias(c);
          add('R1 Mismo AA + VRID + tipo', d.length ? 'MEDIA' : 'ALTA', c,
            d.length ? ['Bajó a "Probable" porque ' + d.join(', ') + '. Puede ser otro problema del mismo tráiler.'] : []);
        });
      });

    // R3 – mismo AA + VRID con tipo distinto, o con subtipos distintos cuando los dos lo tienen
    // (va antes que R2 para que la explicación sea la correcta)
    const conflicto = g => g.some((a, i) => g.slice(i + 1).some(b => norm(a.tipo) !== norm(b.tipo) ||
      (norm(a.subtipo) && norm(b.subtipo) && norm(a.subtipo) !== norm(b.subtipo))));
    agrupar(recs, r => r.aa && r.vrid ? [normAA(r.aa), norm(r.vrid)].join('|') : null)
      .filter(conflicto)
      .forEach(g => {
        // Mismo envío: 5 min o menos de diferencia, o la MISMA foto de defecto → un solo reporte contado 2 veces → ALTA
        const ts = g.map(r => r.ts).filter(Boolean);
        const mismaFoto = g.every(r => r.idFotoDefecto) && new Set(g.map(r => r.idFotoDefecto)).size === 1;
        const mismoEnvio = mismaFoto || (ts.length === g.length && (Math.max(...ts) - Math.min(...ts)) <= 5 * 60000);
        const notas = mismaFoto ? ['Los reportes usan la misma foto de defecto.'] : mismoEnvio ? [] : diferencias(g).length ? ['Diferencias: ' + diferencias(g).join(', ') + '.'] : [];
        add(mismoEnvio ? 'R3 Mismo AA + VRID, tipo distinto (mismo envío)' : 'R3 Mismo AA + VRID, tipo distinto',
          mismoEnvio ? 'ALTA' : 'MEDIA', g, notas);
      });

    // R2 – la misma foto de DEFECTO en reportes distintos. 1.8.0: la foto de CARGA ya no cuenta,
    // porque es la misma para todos los defectos del VRID y marcaba duplicados falsos.
    agrupar(recs.filter(r => r.idFotoDefecto), r => r.idFotoDefecto)
      .forEach(g => add('R2 Misma foto de defecto en reportes distintos', 'ALTA', g, ['Los reportes usan la misma foto de defecto.']));

    agrupar(recs, r => r.aa && norm(r.comentario).length >= 5 ? [normAA(r.aa), norm(r.tipo), norm(r.comentario)].join('|') : null)
      .forEach(g => {
        const o = g.filter(r => r.ts).sort((a, b) => a.ts - b.ts);
        let cl = [];
        const cerrar = () => { if (cl.length > 1 && new Set(cl.map(r => norm(r.vrid))).size > 1) add('R4 Mismo AA + comentario en ' + CFG.ventanaMin + ' min', 'BAJA', cl); };
        o.forEach(r => {
          if (cl.length && (r.ts - cl[cl.length - 1].ts) > CFG.ventanaMin * 60000) { cerrar(); cl = []; }
          cl.push(r);
        });
        cerrar();
      });

    // R5 – MEDIA: la misma tarjeta (VRID + tipo + sitio) aparece 2+ veces en la lista DE UN MISMO escaneo.
    // Funciona aunque el detalle no se haya podido verificar. Hay que confirmar el AA abriendo ambas.
    const porTarjeta = new Map();
    todos.forEach(r => {
      if (!r.vrid || !r.scanId) return;
      const k = [r.scanId, norm(r.vrid), norm(r.tipo), norm(r.sitio)].join('|');
      if (!porTarjeta.has(k)) porTarjeta.set(k, []);
      porTarjeta.get(k).push(r);
    });
    porTarjeta.forEach(g => {
      if (g.length < 2 || g.some(r => r.grupos.length)) return; // ya cubierto por R1-R4
      if (g.every(r => r.verificado !== false && !r.errorCaptura)) return; // verificados: lo cubre R6
      const id = 'G' + (grupos.length + 1);
      grupos.push({ id, regla: 'R5 Misma tarjeta repetida (VRID + tipo + sitio)', sev: 'MEDIA', recs: g });
      g.forEach((r, i) => {
        r.grupos.push(id + ' R5');
        if (!r.severidad) r.severidad = 'MEDIA';
        if (!r.accion || r.accion.startsWith('Recapturar')) r.accion = i === 0 ? 'Verificar AA y fecha (posible original)' : 'Verificar AA y fecha (posible duplicado)';
      });
    });

    // R6 – BAJA: mismo VRID + tipo + sitio, reportado por AA DISTINTOS (registros verificados).
    // No es "mismo AA", pero el sitio recibe 2 defectos por el mismo tráiler: revisar si es el mismo problema.
    agrupar(recs.filter(r => !r.grupos.length), r => r.vrid ? [norm(r.vrid), norm(r.tipo), norm(r.sitio)].join('|') : null)
      .filter(g => new Set(g.map(r => normAA(r.aa))).size > 1)
      .forEach(g => add('R6 Mismo VRID + tipo, distinto AA', 'BAJA', g));

    // 1.8.3: disputado como duplicado, pero sin otro reporte del mismo VRID en los datos → sigue siendo defecto real
    recs.forEach(r => {
      if (r.grupos.length || !dispDuplicado(r)) return;
      r.sinOriginal = true;
      r.accion = 'Ya disputado como duplicado, sin reporte original en los datos: cuenta como defecto real (por ' + normAA(r.disputadoPor) + ')';
      r.confirmacion = 'Ya disputado en GTDR';
    });

    // 1.8.5: duplicados de NUESTROS AA (dentro de nuestros reportes). Solo informativo: no cambia acciones de disputa.
    const propios = todos.filter(r => r.direccion === 'Inbound' && r.confianza !== 'BAJA');
    const gruposPropios = [], firmasP = new Set();
    const addP = (regla, sev, g) => {
      const orden = [...g].sort(ordenGrupo);
      const f = orden.map(r => r._k).sort().join('||');
      if (firmasP.has(f)) return;
      firmasP.add(f);
      const id = 'P' + (gruposPropios.length + 1);
      gruposPropios.push({ id, regla, sev, recs: orden });
      orden.forEach((r, i) => { r.gruposPropios.push(id + ' ' + regla.split(' ')[0]); if (i > 0 && sev !== 'BAJA') r.esDupPropio = true; });
    };
    agrupar(propios, r => r.aa && r.vrid ? [normAA(r.aa), norm(r.vrid), norm(r.tipo)].join('|') : null)
      .forEach(g => addP('R1 Mismo AA + ID + tipo', 'ALTA', g));
    agrupar(propios, r => r.aa && r.vrid ? [normAA(r.aa), norm(r.vrid)].join('|') : null).filter(conflicto)
      .forEach(g => addP('R3 Mismo AA + ID, tipo distinto', 'MEDIA', g));
    agrupar(propios.filter(r => r.idFotoDefecto), r => r.idFotoDefecto)
      .forEach(g => addP('R2 Misma foto de defecto', 'ALTA', g));
    agrupar(propios.filter(r => !r.gruposPropios.length), r => r.vrid ? [norm(r.vrid), norm(r.tipo)].join('|') : null)
      .filter(g => new Set(g.map(r => normAA(r.aa))).size > 1)
      .forEach(g => addP('R6 Mismo ID + tipo, distinto AA', 'BAJA', g));
    propios.filter(r => r.esDupPropio).forEach(r => { r.accion += ' · posible duplicado de nuestro AA'; });

    return { recs: todos, grupos, verificados: recs, gruposPropios };
  }

  // =====================================================================
  // 7. EXPORTAR (CSV para el dashboard / JSON)
  // =====================================================================
  const COLS = ['_k', 'idDefecto', 'tipo', 'subtipo', 'tipoDetalle', 'sitioDetalle', 'sinUpstream', 'sitio', 'sitioLiberacion', 'vrid', 'aa', 'fecha', 'causa', 'comentario',
    'disputadoPor', 'comentarioDisputa', 'motivoDisputa', 'estadoDisputa', 'fotos', 'grupos', 'severidad', 'accion',
    'confirmacion', 'confianza', 'avisos', 'verificado', 'estadoCaptura', 'errorCaptura', 'discrepancia', 'auditado',
    'idFotoDefecto', 'idFotoCarga', 'vista', 'vecesEnLista', 'fuente', 'posLista', 'capturado', 'direccion', 'categoria', 'tipoId', 'vistas', 'gruposPropios',
    // 1.9.0: datos de la API de GTDR
    'sitioAsignado', 'vence', 'estadosApi', 'vistoApi', 'ausenteApi', 'disputaAnterior'];

  function descargar(nombre, contenido, tipo) {
    const blob = new Blob([contenido], { type: tipo });
    const a = document.createElement('a');
    a.href = URL.createObjectURL(blob); a.download = nombre;
    document.body.appendChild(a); a.click();
    setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 1000);
  }
  const sello = () => new Date().toISOString().slice(0, 16).replace(/[:T]/g, '-');

  const celdaCSV = v => { const s = Array.isArray(v) ? v.join(' | ') : (v && typeof v === 'object') ? JSON.stringify(v) : (v == null ? '' : String(v)); return '"' + s.replace(/"/g, '""') + '"'; };

  // CSV SIMPLE: solo registros verificados, columnas cortas
  function exportarCSVSimple() {
    const { recs } = detectar();
    // Barrera: solo confianza ALTA y MEDIA. BAJA nunca sale en el CSV simple.
    const ok = recs.filter(r => (r.confianza === 'ALTA' || r.confianza === 'MEDIA') && r.direccion !== 'Inbound');
    const excluidos = recs.length - ok.length;
    const nA = ok.filter(r => r.confianza === 'ALTA').length;
    const dupTxt = r => !r.accion ? 'No' : r.accion.startsWith('Ya disputado') ? 'Ya disputado' : r.accion.startsWith('Disputar') ? 'Sí' : r.accion.startsWith('Pendiente de confirmar') ? 'Por confirmar' : r.accion.startsWith('Revisar') ? 'Revisar' : 'No';
    const valor = {
      'Fecha reporte': fechaCorta,
      'VRID': r => r.vrid,
      'Login AA': r => normAA(r.aa),
      'Causa': r => r.causa,
      'Tipo': r => r.tipo,
      'Subtipo': r => r.subtipo,
      'Disputado por': r => normAA(r.disputadoPor),
      'Sitio que reporta': r => r.sitio,
      'Sitio que liberó': r => r.sitioLiberacion,
      'Duplicado': dupTxt,
      'Confianza': r => r.confianza,
      'Avisos': r => r.avisos,
    };
    const cols = CFG.columnasSimple.filter(c => valor[c]);
    ok.sort((a, b) => (a.ts || 0) - (b.ts || 0));
    const filas = [cols.map(celdaCSV).join(',')].concat(ok.map(r => cols.map(c => celdaCSV(valor[c](r))).join(',')));
    descargar(`gtdr_defectos_${sello()}.csv`, '\ufeff' + filas.join('\r\n'), 'text/csv;charset=utf-8');
    estado(`CSV exportado: ${ok.length} defectos (ALTA ${nA}, MEDIA ${ok.length - nA}).` + (excluidos ? ` ${excluidos} excluidos por confianza BAJA.` : ''));
  }

  function exportarCSV() {
    const { recs } = detectar();
    const celda = v => { const s = Array.isArray(v) ? v.join(' | ') : (v && typeof v === 'object') ? JSON.stringify(v) : (v == null ? '' : String(v)); return '"' + s.replace(/"/g, '""') + '"'; };
    const filas = [COLS.join(',')].concat(recs.map(r => COLS.map(c => celda(r[c])).join(',')));
    descargar(`gtdr_defectos_completo_${sello()}.csv`, '\ufeff' + filas.join('\r\n'), 'text/csv;charset=utf-8');
  }
  function exportarJSON() {
    const { recs, grupos } = detectar();
    descargar(`gtdr_defectos_${sello()}.json`, JSON.stringify({
      generado: new Date().toISOString(),
      defectos: recs,
      gruposDuplicados: grupos.map(g => ({ id: g.id, regla: g.regla, severidad: g.sev, claves: g.recs.map(r => r._k) })),
    }, null, 2), 'application/json');
  }

  // =====================================================================
  // 8. PANEL EN PANTALLA (diseño accesible: pestañas, pasos y lenguaje sencillo)
  // =====================================================================
  let panel, minimizado = !!GM_getValue('gtdr_ui_min', false), renderTimer = null;
  let tabActual = GM_getValue('gtdr_ui_tab', 'inicio');
  let filtroGrupos = 'pend';
  let exportadoN = -1;
  let atajoListo = false;
  const programarRender = () => { clearTimeout(renderTimer); renderTimer = setTimeout(render, 400); };

  // Mensaje de estado siempre visible (se lee en voz alta con lectores de pantalla)
  function estado(msg, tipo) {
    const e = panel && panel.querySelector('#gtdr-estado');
    if (!e) return;
    tipo = tipo || (/⚠|no se guardó|no fue estable|NO verificad|POCO CONFIABLE|no cambió|No encontré|No hay|Primero/i.test(msg) ? 'aviso'
      : /^Listo|guardad|exportado|borrados|copiado/i.test(msg) ? 'ok' : 'info');
    e.className = 'gtdr-msg gtdr-msg-' + tipo;
    e.textContent = msg;
  }

  // ---------- Textos en lenguaje sencillo ----------
  const SEV_TXT = { ALTA: 'Alta probabilidad', MEDIA: 'Probable', BAJA: 'Revisar' };
  const REGLA_TXT = {
    R1: 'El mismo AA reportó el mismo VRID con el mismo tipo de defecto.',
    R2: 'La misma foto de defecto aparece en más de un reporte.',
    R3: 'El mismo AA reportó el mismo VRID con tipos de defecto distintos.',
    R4: 'El mismo AA usó el mismo comentario en VRIDs distintos en poco tiempo (posible copia o VRID equivocado).',
    R5: 'La misma tarjeta aparece repetida en la lista. Abre ambas para ver si es el mismo AA.',
    R6: 'Dos AA distintos reportaron el mismo VRID con el mismo tipo. No es del mismo AA: compara las fotos.',
  };
  function explicarRegla(g) {
    const k = g.regla.split(' ')[0];
    let t = REGLA_TXT[k] || g.regla;
    if (k === 'R3' && /mismo envío/.test(g.regla)) t += ' Se registró en el mismo momento: es un solo reporte contado dos veces.';
    return t;
  }
  const MESES = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
  function fmtFecha(r) {
    const t = r.ts || parseFecha(r.fecha);
    if (!t) return r.fecha || 'Sin fecha';
    const d = new Date(t);
    return `${d.getDate()} ${MESES[d.getMonth()]} ${d.getFullYear()}, ${pad2(d.getHours())}:${pad2(d.getMinutes())}`;
  }

  // Texto listo para pegar en la disputa de GTDR (usa la fecha tal como la muestra GTDR)
  // ref: reporte que se toma como original. Por defecto, el más antiguo sin disputa.
  // Si la disputa existente NO es por duplicado y la rechazan, el original es el reporte disputado.
  function textoDisputa(g, ref) {
    const o = ref || g.recs.find(r => !yaDisputado(r)) || g.recs[0], k = g.regla.split(' ')[0];
    const aa = normAA(o.aa), tipos = [...new Set(g.recs.map(r => r.tipo).filter(Boolean))].join(' y ');
    let t;
    if (k === 'R3') t = `Mismo AA (${aa}) y mismo VRID (${o.vrid}), registrado ${g.recs.length} veces con tipos distintos (${tipos}) el ${o.fecha}.`;
    else if (k === 'R2') t = `Se usó la misma foto de evidencia que en el reporte original del VRID ${o.vrid} del ${o.fecha}.`;
    else if (k === 'R1' || k === 'R5') t = `Mismo AA (${aa}), mismo VRID (${o.vrid}) y mismo tipo (${o.tipo}) que el reporte original del ${o.fecha}.`;
    else t = `Mismo problema reportado previamente en el VRID ${o.vrid} el ${o.fecha} por ${aa}.`;
    return 'Defecto duplicado. ' + t + ' Se solicita invalidar este registro duplicado.';
  }
  async function copiar(t) {
    try { await navigator.clipboard.writeText(t); return true; } catch (e) {
      const ta = document.createElement('textarea');
      ta.value = t; ta.style.cssText = 'position:fixed;opacity:0;top:0;left:0';
      document.body.appendChild(ta); ta.select();
      let ok = false; try { ok = document.execCommand('copy'); } catch (e2) { /* */ }
      ta.remove(); return ok;
    }
  }

  // Barras horizontales simples (texto + número; la barra es solo apoyo visual)
  function barras(lista, vacio) {
    if (!lista.length) return `<p class="muted">${vacio || 'Sin datos todavía.'}</p>`;
    const max = Math.max(1, ...lista.map(x => x[1]));
    return '<ul class="bars">' + lista.map(([t, n]) => `<li><span class="bl">${esc(t)}</span>` +
      `<span class="bt" aria-hidden="true"><span class="bf" style="width:${Math.max(4, Math.round(n / max * 100))}%"></span></span>` +
      `<span class="bn">${n}</span></li>`).join('') + '</ul>';
  }

  const CSS = `
    #gtdr-dup-panel{position:fixed;bottom:12px;right:12px;width:480px;max-width:calc(100vw - 24px);max-height:82vh;z-index:2147483647;
      background:#fff;color:#16191f;border:1px solid #545b64;border-radius:10px;box-shadow:0 6px 24px rgba(0,0,0,.3);
      font:14px/1.5 "Amazon Ember",Arial,sans-serif;display:flex;flex-direction:column;text-align:left}
    #gtdr-dup-panel[data-pos="izq"]{right:auto;left:12px}
    #gtdr-dup-panel[data-size="g"]{font-size:16px;width:580px}
    #gtdr-dup-panel *{box-sizing:border-box;font-family:inherit;letter-spacing:normal}
    #gtdr-dup-panel [hidden]{display:none !important}
    #gtdr-dup-panel .hd{background:#232f3e;color:#fff;padding:8px 10px;display:flex;align-items:center;gap:6px;border-radius:10px 10px 0 0}
    #gtdr-dup-panel .hd h2{font-size:1.05em;margin:0;flex:1;color:#fff;font-weight:bold}
    #gtdr-dup-panel .hd .pill{background:#ff9900;color:#16191f;border-radius:10px;padding:0 8px;font-size:.85em;font-weight:bold}
    #gtdr-dup-panel .hd button{background:transparent;color:#fff;border:1px solid #8d99a8;border-radius:6px;padding:2px 8px;min-height:30px;cursor:pointer;font-size:.85em}
    #gtdr-dup-panel .hd button:hover{background:#37475a}
    #gtdr-dup-panel .pasos{display:flex;gap:4px;padding:8px 10px;background:#f2f3f3;border-bottom:1px solid #d5dbdb;margin:0;list-style:none}
    #gtdr-dup-panel .pasos li{flex:1;text-align:center;font-size:.82em;padding:4px 2px;border-radius:6px;background:#fff;border:1px solid #d5dbdb;color:#545b64}
    #gtdr-dup-panel .pasos li.hecho{background:#e9f6e5;border-color:#1d8102;color:#1d6b0d;font-weight:bold}
    #gtdr-dup-panel .pasos li.actual{background:#fff3e0;border-color:#ec7211;color:#8a3b00;font-weight:bold}
    #gtdr-dup-panel [role=tablist]{display:flex;border-bottom:2px solid #d5dbdb;padding:0 6px;background:#fff}
    #gtdr-dup-panel [role=tab]{flex:1;background:none;border:0;border-bottom:3px solid transparent;margin-bottom:-2px;padding:8px 2px;cursor:pointer;color:#545b64;font-size:.88em;font-weight:bold}
    #gtdr-dup-panel [role=tab]:hover{color:#16191f}
    #gtdr-dup-panel [role=tab][aria-selected=true]{color:#16191f;border-bottom-color:#ec7211}
    #gtdr-dup-panel [role=tab] .n{display:inline-block;min-width:18px;padding:0 5px;border-radius:9px;background:#d13212;color:#fff;font-size:.8em;margin-left:3px}
    #gtdr-dup-panel .cuerpo{padding:6px 12px 12px;overflow:auto;flex:1}
    #gtdr-dup-panel h3{font-size:1em;margin:14px 0 6px;color:#16191f}
    #gtdr-dup-panel p{margin:4px 0}
    #gtdr-dup-panel .muted{color:#545b64;font-size:.9em}
    #gtdr-dup-panel button.b{min-height:34px;padding:6px 12px;margin:3px 4px 3px 0;border:1px solid #545b64;border-radius:6px;background:#fff;color:#16191f;cursor:pointer;font-size:.95em}
    #gtdr-dup-panel button.b:hover{background:#f2f3f3}
    #gtdr-dup-panel button.prim{background:#ff9900;border-color:#ec7211;font-weight:bold}
    #gtdr-dup-panel button.prim:hover{background:#ec7211}
    #gtdr-dup-panel button.ok{background:#e9f6e5;border-color:#1d8102;color:#1d6b0d;font-weight:bold}
    #gtdr-dup-panel button.peligro{border-color:#d13212;color:#b0251a}
    #gtdr-dup-panel button:disabled{opacity:.55;cursor:not-allowed}
    #gtdr-dup-panel button:focus-visible,#gtdr-dup-panel input:focus-visible,#gtdr-dup-panel summary:focus-visible{outline:3px solid #0073bb;outline-offset:2px}
    #gtdr-dup-panel .campo{display:flex;align-items:center;gap:8px;flex-wrap:wrap;margin:8px 0}
    #gtdr-dup-panel .campo input{width:96px;padding:5px 8px;border:2px solid #545b64;border-radius:6px;font-size:1em;text-transform:uppercase;font-weight:bold;color:#16191f;background:#fff}
    #gtdr-dup-panel .chk{display:flex;gap:8px;align-items:flex-start;margin:8px 0;cursor:pointer}
    #gtdr-dup-panel .chk input{width:18px;height:18px;margin-top:3px;flex:none}
    #gtdr-dup-panel .gtdr-msg{padding:8px 10px;border-radius:6px;margin:8px 0;border-left:5px solid #0073bb;background:#f1faff}
    #gtdr-dup-panel .gtdr-msg-ok{border-left-color:#1d8102;background:#e9f6e5}
    #gtdr-dup-panel .gtdr-msg-aviso{border-left-color:#ec7211;background:#fff3e0}
    #gtdr-dup-panel .gtdr-msg-error{border-left-color:#d13212;background:#fde8e6}
    #gtdr-dup-panel .siguiente{padding:10px 12px;border-radius:8px;background:#232f3e;color:#fff;margin:8px 0}
    #gtdr-dup-panel .siguiente .lbl{font-size:.75em;color:#d5dbdb;text-transform:uppercase;font-weight:bold}
    #gtdr-dup-panel .siguiente b{color:#ff9900}
    #gtdr-dup-panel .siguiente button.b{margin-top:6px}
    #gtdr-dup-panel .kpis{display:grid;grid-template-columns:repeat(2,1fr);gap:6px;margin:8px 0}
    #gtdr-dup-panel .kpi{border:1px solid #d5dbdb;border-radius:8px;padding:8px 10px;background:#fff}
    #gtdr-dup-panel .kpi b{display:block;font-size:1.6em;line-height:1.15}
    #gtdr-dup-panel .kpi span{font-size:.86em;color:#545b64}
    #gtdr-dup-panel .badge{display:inline-block;padding:1px 8px;border-radius:10px;font-weight:bold;font-size:.84em;border:1px solid;margin:2px 2px 2px 0}
    #gtdr-dup-panel .s-ALTA{background:#fde8e6;color:#b0251a;border-color:#d13212}
    #gtdr-dup-panel .s-MEDIA{background:#fff3e0;color:#8a3b00;border-color:#ec7211}
    #gtdr-dup-panel .s-BAJA{background:#eaeded;color:#3b4450;border-color:#879596}
    #gtdr-dup-panel .c-ALTA{background:#e9f6e5;color:#1d6b0d;border-color:#1d8102}
    #gtdr-dup-panel .c-MEDIA{background:#fff3e0;color:#8a3b00;border-color:#ec7211}
    #gtdr-dup-panel .c-BAJA{background:#fde8e6;color:#b0251a;border-color:#d13212}
    #gtdr-dup-panel .grupo{border:1px solid #d5dbdb;border-left:6px solid #879596;border-radius:8px;padding:8px 10px;margin:8px 0}
    #gtdr-dup-panel .grupo.g-ALTA{border-left-color:#d13212}
    #gtdr-dup-panel .grupo.g-MEDIA{border-left-color:#ec7211}
    #gtdr-dup-panel .grupo.hecho{background:#fafafa}
    #gtdr-dup-panel .grupo ul,#gtdr-dup-panel .lista{list-style:none;padding:0;margin:6px 0}
    #gtdr-dup-panel .grupo li,#gtdr-dup-panel .lista li{padding:5px 0;border-top:1px solid #eaeded}
    #gtdr-dup-panel .tag{display:inline-block;font-size:.72em;font-weight:bold;padding:0 6px;border-radius:4px;margin-right:4px}
    #gtdr-dup-panel .t-orig{background:#e9f6e5;color:#1d6b0d}
    #gtdr-dup-panel .t-dup{background:#fde8e6;color:#b0251a}
    #gtdr-dup-panel .t-disp{background:#e8eaed;color:#16191f;border:1px solid #545b64}
    #gtdr-dup-panel .det.disp{color:#16191f}
    #gtdr-dup-panel .notas{background:#f2f8fd;border-left:4px solid #0073bb;padding:4px 8px;margin:6px 0;font-size:.92em}
    #gtdr-dup-panel .vrid{font-family:Consolas,"Courier New",monospace;font-weight:bold;font-size:1.05em}
    #gtdr-dup-panel .det{color:#545b64;font-size:.9em}
    #gtdr-dup-panel .filtros{display:flex;gap:4px;margin:6px 0}
    #gtdr-dup-panel .filtros button[aria-pressed=true]{background:#232f3e;color:#fff;border-color:#232f3e}
    #gtdr-dup-panel .conf{display:flex;height:14px;border-radius:7px;overflow:hidden;margin:6px 0;border:1px solid #d5dbdb;background:#eaeded}
    #gtdr-dup-panel .conf span{display:block;height:100%}
    #gtdr-dup-panel .bars{list-style:none;padding:0;margin:4px 0}
    #gtdr-dup-panel .bars li{display:grid;grid-template-columns:1fr 36px;grid-template-areas:"l l" "t n";gap:2px 6px;margin:7px 0}
    #gtdr-dup-panel .bl{grid-area:l;font-size:.92em}
    #gtdr-dup-panel .bt{grid-area:t;background:#eaeded;border-radius:4px;height:12px;align-self:center}
    #gtdr-dup-panel .bf{display:block;height:100%;background:#0073bb;border-radius:4px}
    #gtdr-dup-panel .bn{grid-area:n;font-weight:bold;text-align:right}
    #gtdr-dup-panel details{border:1px solid #d5dbdb;border-radius:8px;padding:6px 10px;margin:10px 0}
    #gtdr-dup-panel summary{cursor:pointer;font-weight:bold}
    #gtdr-dup-panel pre{white-space:pre-wrap;background:#f2f3f3;padding:8px;max-height:240px;overflow:auto;font-size:.8em;border-radius:6px;font-family:Consolas,monospace}
    #gtdr-dup-panel .herr{display:grid;grid-template-columns:auto 1fr;gap:6px 10px;align-items:center}
    #gtdr-dup-panel .herr button.b{margin:0}
    #gtdr-dup-panel .herr span{font-size:.88em;color:#545b64}
    #gtdr-dup-panel .sr{position:absolute;width:1px;height:1px;overflow:hidden;clip:rect(0 0 0 0);white-space:nowrap}
    #gtdr-dup-panel[data-min="1"] .cuerpo,#gtdr-dup-panel[data-min="1"] .pasos,#gtdr-dup-panel[data-min="1"] [role=tablist]{display:none}
    #gtdr-dup-panel[data-min="1"] .hd{border-radius:10px}
    .gtdr-marca-ALTA{outline:3px solid #d13212 !important;outline-offset:-3px}
    .gtdr-marca-MEDIA{outline:3px solid #ec7211 !important;outline-offset:-3px}
    .gtdr-marca-BAJA{outline:2px dashed #545b64 !important;outline-offset:-2px}
    .gtdr-marca-AUD{box-shadow:inset 0 0 0 4px #0073bb !important}
    [data-gtdr-label]::before{content:attr(data-gtdr-label);display:block;font:bold 12px/1.6 Arial,sans-serif;color:#fff;background:#b0251a;
      padding:1px 8px;border-radius:4px;margin-bottom:4px;width:max-content;max-width:100%}
    [data-gtdr-tono="NUEVO"]::before{background:#1d8102}
    .gtdr-card-acc{margin-top:6px}
    .gtdr-card-btn{font:bold 12px/1.4 Arial,sans-serif;background:#ff9900;color:#232f3e;border:1px solid #c45500;border-radius:4px;padding:3px 8px;cursor:pointer}
    .gtdr-card-btn:hover,.gtdr-card-btn:focus{background:#ec7211;outline:2px solid #232f3e}
    [data-gtdr-tono="MEDIA"]::before{background:#8a3b00}
    [data-gtdr-tono="BAJA"]::before{background:#3b4450}
    [data-gtdr-tono="AUD"]::before{background:#0073bb}
    #gtdr-upd{position:fixed;right:12px;bottom:12px;z-index:2147483647;width:320px;max-width:calc(100vw - 24px);background:#0b1220;color:#e2e8f0;
      border:1px solid #ff9900;border-radius:12px;box-shadow:0 14px 40px rgba(0,0,0,.5);padding:10px 12px;font:12px/1.45 "Amazon Ember",Arial,sans-serif;
      animation:gtdrUpIn .22s ease-out;box-sizing:border-box}
    #gtdr-upd *{box-sizing:border-box;font-family:inherit}
    #gtdr-upd.hide{display:none}
    #gtdr-upd.done{border-color:#22c55e}
    #gtdr-upd .uh{display:flex;align-items:center;gap:7px}
    #gtdr-upd .ui{width:22px;height:22px;border-radius:6px;display:grid;place-items:center;background:#ff9900;color:#111;font-weight:900;flex:none}
    #gtdr-upd.done .ui{background:#22c55e}
    #gtdr-upd .uv{color:#94a3b8;font-size:11px;margin-left:auto}
    #gtdr-upd .ux{background:none;border:0;color:#94a3b8;cursor:pointer;font-size:13px;padding:0 2px}
    #gtdr-upd .ux:hover{color:#fff}
    #gtdr-upd ul{margin:8px 0 2px;padding-left:16px;color:#cbd5e1;max-height:120px;overflow:auto}
    #gtdr-upd li{margin:2px 0}
    #gtdr-upd .ua{display:flex;gap:6px;justify-content:flex-end;margin-top:8px}
    #gtdr-upd .ub{background:#1e293b;border:1px solid #2b3a55;color:#e2e8f0;border-radius:8px;height:24px;padding:0 8px;cursor:pointer;font-size:11px;font-weight:600}
    #gtdr-upd .ub:hover{background:#273449}
    #gtdr-upd .ub.pri{background:#ff9900;color:#111;border-color:#ff9900}
    #gtdr-upd .ub.pri:hover{background:#ffad33}
    @keyframes gtdrUpIn{from{opacity:0;transform:translateY(12px)}to{opacity:1;transform:none}}`;

  // =====================================================================
  // ACTUALIZACIONES (1.8.6): revisa GitHub y muestra un banner abajo a la derecha que crece hacia arriba
  // =====================================================================
  const cmpVer = (a, b) => {
    const x = String(a).split('.').map(n => parseInt(n, 10) || 0), y = String(b).split('.').map(n => parseInt(n, 10) || 0);
    for (let i = 0; i < Math.max(x.length, y.length); i++) { const d = (x[i] || 0) - (y[i] || 0); if (d) return d > 0 ? 1 : -1; }
    return 0;
  };
  const leerUpd = () => { try { const v = GM_getValue('gtdr_upd', '{}'); return typeof v === 'string' ? JSON.parse(v) : (v || {}); } catch (e) { return {}; } };
  const guardarUpd = o => GM_setValue('gtdr_upd', JSON.stringify(o));

  // Lee el archivo de GitHub (GM_xmlhttpRequest evita el bloqueo de CSP de la página)
  function leerRemoto() {
    const url = UPDATE_URL + '?t=' + Date.now();
    if (typeof GM_xmlhttpRequest === 'function') {
      return new Promise((res, rej) => GM_xmlhttpRequest({
        method: 'GET', url, timeout: 15000, headers: { 'Cache-Control': 'no-cache' },
        onload: r => (r.status >= 200 && r.status < 300) ? res(r.responseText) : rej(new Error('HTTP ' + r.status)),
        onerror: () => rej(new Error('sin conexión')), ontimeout: () => rej(new Error('tardó demasiado')),
      }));
    }
    return fetch(url, { cache: 'no-store' }).then(r => { if (!r.ok) throw new Error('HTTP ' + r.status); return r.text(); });
  }
  function parseRemoto(txt) {
    const head = (txt.match(/\/\/ ==UserScript==([\s\S]*?)\/\/ ==\/UserScript==/) || [])[1] || '';
    const ver = (head.match(/@version\s+([\d.]+)/) || [])[1];
    const notas = [];
    const re = /^\/\/\s*CHANGELOG\s+v?([\d.]+)\s*:\s*(.+)$/gm;
    let m;
    while ((m = re.exec(txt))) notas.push({ v: m[1], t: m[2].trim() });
    return ver ? { ver, notas } : null;
  }
  const notasEntre = (notas, desde, hasta) => (notas || []).filter(n => cmpVer(n.v, desde) > 0 && cmpVer(n.v, hasta) <= 0)
    .sort((a, b) => cmpVer(b.v, a.v)).slice(0, 4);

  async function revisarActualizacion(manual) {
    const st = leerUpd();
    if (!manual && st.ts && Date.now() - st.ts < UPDATE_CHECK_MIN * 60000) {
      if (st.ver && cmpVer(st.ver, VERSION) > 0 && st.descartada !== st.ver) mostrarNueva(st);
      return;
    }
    try {
      const r = parseRemoto(await leerRemoto());
      if (!r) throw new Error('no se encontró @version en GitHub');
      const nst = { ts: Date.now(), ver: r.ver, notas: r.notas, descartada: st.descartada || '' };
      guardarUpd(nst);
      if (cmpVer(r.ver, VERSION) > 0) { if (manual || nst.descartada !== r.ver) mostrarNueva(nst); }
      else if (manual) estado('Ya tienes la última versión (v' + VERSION + ').', 'ok');
    } catch (e) {
      guardarUpd(Object.assign({}, st, { ts: Date.now() }));   // si GitHub falla, no reintentar en cada página
      if (manual) estado('No se pudo revisar GitHub: ' + e.message, 'aviso');
    }
  }

  function bannerUpd() {
    let b = document.getElementById('gtdr-upd');
    if (!b && document.body) {
      b = document.createElement('div');
      b.id = 'gtdr-upd'; b.className = 'hide';
      b.setAttribute('role', 'status'); b.setAttribute('aria-live', 'polite');
      b.addEventListener('click', e => {
        const x = e.target.closest('[data-upd]');
        if (!x) return;
        const a = x.dataset.upd;
        if (a === 'ahora') { window.open(UPDATE_URL, '_blank'); ocultarBanner(); estado('Confirma "Actualizar" en Tampermonkey y recarga GTDR. Tus datos guardados se conservan.', 'info'); }
        else if (a === 'despues') { const st = leerUpd(); st.descartada = st.ver; guardarUpd(st); ocultarBanner(); }
        else if (a === 'cerrar') ocultarBanner();
      });
      document.body.appendChild(b);
    }
    return b;
  }
  function mostrarBanner(html, tipo, autoOcultarMs) {
    const b = bannerUpd();
    if (!b) return;
    b.className = tipo;
    b.innerHTML = html;
    colocarBanner();
    clearTimeout(b._t);
    if (autoOcultarMs) b._t = setTimeout(ocultarBanner, autoOcultarMs);
  }
  function ocultarBanner() { const b = document.getElementById('gtdr-upd'); if (b) { b.className = 'hide'; b.innerHTML = ''; } }

  // Abajo a la derecha y crece hacia arriba. Si el panel está a la derecha, va encima de él;
  // si no cabe encima, va a su izquierda (nunca lo tapa).
  function colocarBanner() {
    const b = document.getElementById('gtdr-upd');
    if (!b || b.className === 'hide') return;
    b.style.right = '12px'; b.style.bottom = '12px';
    if (!panel || panel.dataset.pos === 'izq') return;
    const r = panel.getBoundingClientRect();
    if (!r.height) return;
    const alto = b.offsetHeight || 140;
    if (r.top - 12 >= alto + 10) b.style.bottom = (window.innerHeight - r.top + 10) + 'px';
    else b.style.right = (window.innerWidth - r.left + 10) + 'px';
  }

  function mostrarNueva(st) {
    const lista = notasEntre(st.notas, VERSION, st.ver);
    mostrarBanner(`
      <div class="uh"><span class="ui">⬆</span><b>Nueva versión v${esc(st.ver)}</b><span class="uv">tienes v${esc(VERSION)}</span><button class="ux" data-upd="despues" title="Recordar con la próxima versión" aria-label="Cerrar">✕</button></div>
      ${lista.length ? `<ul>${lista.map(n => `<li><b>v${esc(n.v)}</b> ${esc(n.t)}</li>`).join('')}</ul>` : ''}
      <div class="ua"><button class="ub pri" data-upd="ahora">Actualizar</button><button class="ub" data-upd="despues">Después</button></div>`, 'new');
  }
  // Después de instalar una versión nueva: aviso verde "Actualizado", se cierra solo a los 9 s
  function avisoActualizado() {
    const vista = GM_getValue('gtdr_ver_vista', '');
    GM_setValue('gtdr_ver_vista', VERSION);
    if (!vista || cmpVer(VERSION, vista) <= 0) return;
    const lista = notasEntre(leerUpd().notas, vista, VERSION);
    mostrarBanner(`
      <div class="uh"><span class="ui">✓</span><b>Actualizado a v${esc(VERSION)}</b><span class="uv">antes v${esc(vista)}</span><button class="ux" data-upd="cerrar" aria-label="Cerrar">✕</button></div>
      ${lista.length ? `<ul>${lista.map(n => `<li><b>v${esc(n.v)}</b> ${esc(n.t)}</li>`).join('')}</ul>` : ''}`, 'done', 9000);
  }
  let updIniciado = false;
  function iniciarActualizaciones() {
    if (updIniciado) return;
    updIniciado = true;
    avisoActualizado();
    setTimeout(() => revisarActualizacion(false), 4000);       // no compite con la carga de GTDR
    setInterval(() => { if (!document.hidden) revisarActualizacion(false); }, UPDATE_CHECK_MIN * 60000);
    window.addEventListener('resize', colocarBanner);
  }

  const TABS = [['inicio', 'Inicio'], ['dup', 'Duplicados'], ['cal', 'Calidad'], ['inc', 'Incidencias'], ['prop', 'Nuestros'], ['herr', 'Herramientas']];

  function crearPanel() {
    if (panel || !document.body) return;
    if (!document.getElementById('gtdr-css')) {
      const css = document.createElement('style');
      css.id = 'gtdr-css';
      css.textContent = CSS;
      (document.head || document.documentElement).appendChild(css);
    }
    panel = document.createElement('section');
    panel.id = 'gtdr-dup-panel';
    panel.setAttribute('aria-label', 'Detector de duplicados GTDR');
    panel.dataset.pos = GM_getValue('gtdr_ui_pos', 'der');
    panel.dataset.size = GM_getValue('gtdr_ui_size', 'n');
    panel.dataset.min = minimizado ? '1' : '0';
    panel.innerHTML = `
      <div class="hd">
        <h2>GTDR · Duplicados</h2>
        <span class="pill" id="gtdr-pill" hidden></span>
        <button data-accion="size" title="Cambiar tamaño de letra" aria-label="Cambiar tamaño de letra">${panel.dataset.size === 'g' ? 'A−' : 'A+'}</button>
        <button data-accion="pos" title="Mover el panel a la izquierda o a la derecha" aria-label="Mover el panel al otro lado">⇆</button>
        <button data-accion="min" id="gtdr-btn-min" title="Mostrar u ocultar (Alt+Shift+G)" aria-expanded="${!minimizado}">${minimizado ? 'Abrir' : 'Minimizar'}</button>
      </div>
      <ol class="pasos" id="gtdr-pasos" aria-label="Pasos del proceso"></ol>
      <div role="tablist" aria-label="Secciones del panel">
        ${TABS.map(([id, t]) => `<button role="tab" id="gtdr-t-${id}" data-tab="${id}" aria-controls="gtdr-p-${id}">${t}<span class="n" id="gtdr-n-${id}" hidden></span></button>`).join('')}
      </div>
      <div class="cuerpo">
        <div id="gtdr-estado" role="status" aria-live="polite" class="gtdr-msg gtdr-msg-info">Listo para empezar.</div>

        <div role="tabpanel" id="gtdr-p-inicio" aria-labelledby="gtdr-t-inicio">
          <div id="gtdr-api-din"></div>
          <details class="gtdr-manual-scan"><summary><b>Escaneo con clics (respaldo)</b></summary>
          <div class="campo">
            <label for="gtdr-sitio"><b>1. Sitio que liberó</b></label>
            <input id="gtdr-sitio" type="text" placeholder="QYY7" maxlength="6" autocomplete="off" aria-describedby="gtdr-sitio-ayuda">
            <span class="muted" id="gtdr-sitio-ayuda">Cámbialo antes de escanear otro sitio.</span>
          </div>
          <p><b>2. Leer los defectos</b></p>
          <button class="b" data-accion="scan-all">Escanear todo</button>
          <button class="b" data-accion="scan-vis">Solo los visibles</button>
          <label class="chk"><input type="checkbox" id="gtdr-manual">
            <span><b>Captura manual</b><br><span class="muted">Guarda el defecto cada vez que tú das clic en una tarjeta.</span></span></label>
          </details>
          <div id="gtdr-inicio-din"></div>
        </div>

        <div role="tabpanel" id="gtdr-p-dup" aria-labelledby="gtdr-t-dup" hidden></div>
        <div role="tabpanel" id="gtdr-p-cal" aria-labelledby="gtdr-t-cal" hidden></div>
        <div role="tabpanel" id="gtdr-p-inc" aria-labelledby="gtdr-t-inc" hidden></div>
        <div role="tabpanel" id="gtdr-p-prop" aria-labelledby="gtdr-t-prop" hidden></div>

        <div role="tabpanel" id="gtdr-p-herr" aria-labelledby="gtdr-t-herr" hidden>
          <h3>Buscar en el historial</h3>
          <div class="campo">
            <label for="gtdr-buscar">VRID, ISAID o login</label>
            <input id="gtdr-buscar" type="search" placeholder="111CBW3V9 o hoduarte" autocomplete="off" aria-describedby="gtdr-buscar-ayuda">
            <span class="muted" id="gtdr-buscar-ayuda">Incluye los defectos que GTDR ya borró (a los 14 días).</span>
          </div>
          <div id="gtdr-buscar-out" aria-live="polite"></div>
          <h3>Exportar</h3>
          <div class="herr">
            <button class="b prim" data-accion="csv">Exportar CSV</button><span>4 columnas: fecha, VRID, login y causa. Solo datos confiables.</span>
            <button class="b" data-accion="csv-full">CSV completo</button><span>Todas las columnas. Respaldo: el dashboard recibe los datos solo cuando lo abres.</span>
            <button class="b" data-accion="json">JSON</button><span>Respaldo técnico.</span>
          </div>
          <h3>Revisión técnica</h3>
          <div class="herr">
            <button class="b" data-accion="diag">Diagnóstico</button><span>Abre un defecto antes. Muestra lo que el script logra leer.</span>
            <button class="b peligro" data-accion="limpiar">Borrar datos</button><span>Borra los defectos guardados. Tus confirmaciones se conservan.</span>
          </div>
          <pre id="gtdr-diag-out" hidden></pre>
          <details><summary>¿Qué significa cada etiqueta y color?</summary>
            <p><b>En la página de GTDR</b>, las tarjetas sospechosas llevan una etiqueta arriba:</p>
            <p><span class="badge s-ALTA">⚠ Posible duplicado (alta)</span> <span class="badge s-MEDIA">⚠ Posible duplicado</span>
              <span class="badge s-BAJA">ⓘ Revisar</span> <span class="badge" style="background:#e6f2fb;color:#005a94;border-color:#0073bb">🔍 Auditar: da clic aquí</span></p>
            <p><b>Confianza de cada registro:</b></p>
            <p><span class="badge c-ALTA">✓ Confiable</span> todo cuadra.<br>
              <span class="badge c-MEDIA">! Con aviso</span> falta algún dato, pero se puede usar.<br>
              <span class="badge c-BAJA">✗ No confiable</span> no se usa para duplicados ni sale en el CSV.</p>
            <p><b>En los grupos:</b> <span class="tag t-orig">ORIGINAL</span> es el reporte más antiguo y se mantiene.
              <span class="tag t-dup">POSIBLE DUPLICADO</span> es el que se podría disputar, solo si tú lo confirmas.</p>
          </details>
          <h3>Versión</h3>
          <div class="herr">
            <button class="b" data-accion="upd-check">⬆ Buscar actualización</button><span>Tienes la v${VERSION}. Se revisa sola al abrir GTDR y cada ${UPDATE_CHECK_MIN} min.</span>
          </div>
          <p class="muted">Atajo de teclado: <b>Alt + Shift + G</b> muestra u oculta el panel.</p>
        </div>
      </div>`;
    document.body.appendChild(panel);
    iniciarActualizaciones();

    // 1.9.1: búsqueda en el historial
    const inpBuscar = panel.querySelector('#gtdr-buscar'), outBuscar = panel.querySelector('#gtdr-buscar-out');
    let tBuscar = null;
    const hacerBusqueda = () => { outBuscar.innerHTML = inpBuscar.value.trim() ? htmlBusqueda(inpBuscar.value.trim()) : ''; };
    inpBuscar.addEventListener('input', () => { clearTimeout(tBuscar); tBuscar = setTimeout(hacerBusqueda, 250); });
    inpBuscar.addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); hacerBusqueda(); } });

    // Sitio
    const inpSitio = panel.querySelector('#gtdr-sitio');
    inpSitio.value = GM_getValue('gtdr_sitio_liberacion', '');
    const guardarSitio = () => {
      const v = inpSitio.value.trim().toUpperCase();
      inpSitio.value = v;
      if (v && !/^[A-Z]{3}\d{1,2}$/.test(v)) { estado('El sitio "' + v + '" no parece válido. Usa 3 letras y 1 o 2 números, por ejemplo QYY7.', 'aviso'); return; }
      GM_setValue('gtdr_sitio_liberacion', v);
      estado(v ? 'Sitio guardado: ' + v + '. Ahora presiona Escanear todo.' : 'Escribe el sitio que liberó.', v ? 'ok' : 'aviso');
      render();
    };
    inpSitio.addEventListener('change', guardarSitio);
    inpSitio.addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); inpSitio.blur(); } });

    // Captura manual
    const chkManual = panel.querySelector('#gtdr-manual');
    chkManual.checked = GM_getValue('gtdr_captura_manual', true);
    chkManual.onchange = () => {
      GM_setValue('gtdr_captura_manual', chkManual.checked);
      estado(chkManual.checked ? 'Captura manual activada.' : 'Captura manual desactivada.', 'info');
    };

    // Pestañas con teclado (flechas, Inicio, Fin)
    panel.querySelector('[role=tablist]').addEventListener('keydown', e => {
      const ids = TABS.map(t => t[0]);
      let i = ids.indexOf(tabActual);
      if (e.key === 'ArrowRight') i = (i + 1) % ids.length;
      else if (e.key === 'ArrowLeft') i = (i - 1 + ids.length) % ids.length;
      else if (e.key === 'Home') i = 0;
      else if (e.key === 'End') i = ids.length - 1;
      else return;
      e.preventDefault();
      elegirTab(ids[i], true);
    });

    // Todos los botones del panel
    panel.addEventListener('click', async e => {
      const b = e.target.closest('button');
      if (!b || !panel.contains(b)) return;
      if (b.dataset.tab && !b.dataset.accion) { elegirTab(b.dataset.tab); return; }
      const acc = b.dataset.accion;
      if (acc === 'ir') elegirTab(b.dataset.tab, true);
      else if (acc === 'api-scan') escanearApiConAviso('manual');
      else if (acc === 'nuevos-ok') { GM_setValue('gtdr_nuevos', '[]'); render(); estado('Listo. Los defectos nuevos quedaron como vistos.', 'ok'); }
      else if (acc === 'scan-all') iniciarEscaneo(true);
      else if (acc === 'scan-vis') iniciarEscaneo(false);
      else if (acc === 'csv') { exportarCSVSimple(); exportadoN = Object.keys(DB).length; render(); }
      else if (acc === 'csv-full') { exportarCSV(); exportadoN = Object.keys(DB).length; estado('CSV completo exportado.', 'ok'); render(); }
      else if (acc === 'json') { exportarJSON(); estado('JSON exportado.', 'ok'); }
      else if (acc === 'diag') diagnostico();
      else if (acc === 'upd-check') { estado('Revisando GitHub…', 'info'); revisarActualizacion(true); }
      else if (acc === 'copiar-resp') {
        const g = ultimo.grupos[+b.dataset.g];
        if (!g) return;
        const ok = await copiar(textoDisputa(g, g.disputados[0]));
        estado(ok ? 'Texto copiado. Úsalo solo si GTDR rechaza la disputa existente, para disputar el reporte que queda.' : 'No se pudo copiar el texto.', ok ? 'ok' : 'aviso');
      }
      else if (acc === 'aud') iniciarAuditoria();
      else if (acc === 'limpiar') {
        if (confirm('¿Borrar todos los defectos guardados por el script?\n\nTus confirmaciones de duplicados se conservan.')) {
          DB = {}; AUD = []; guardar(); guardarAud(); exportadoN = -1; render(); estado('Datos borrados.', 'ok');
        }
      }
      else if (acc === 'filtro') { filtroGrupos = b.dataset.f; render(); }
      else if (acc === 'dec') {
        const g = ultimo.grupos[+b.dataset.g];
        if (!g || !g.firma) return;
        // 1.9.1: deshacer también se guarda con fecha, para que el dashboard reciba el cambio
        DEC[g.firma] = { estado: b.dataset.dec === 'reset' ? 'pendiente' : b.dataset.dec, fecha: new Date().toISOString(), origen: 'script' };
        guardarDec(); render();
        estado(b.dataset.dec === 'confirmado' ? `${g.id} confirmado como duplicado. Ya puedes copiar el texto de disputa.`
          : b.dataset.dec === 'descartado' ? `${g.id} descartado: no se disputará.` : `${g.id} regresó a "Por revisar".`,
          b.dataset.dec === 'reset' ? 'info' : 'ok');
      }
      else if (acc === 'copiar') {
        const g = ultimo.grupos[+b.dataset.g];
        if (!g) return;
        const ok = await copiar(textoDisputa(g));
        estado(ok ? 'Texto de disputa copiado. Pégalo en la disputa del duplicado en GTDR.' : 'No se pudo copiar. Selecciona el texto en Diagnóstico.', ok ? 'ok' : 'aviso');
      }
      else if (acc === 'size') {
        panel.dataset.size = panel.dataset.size === 'g' ? 'n' : 'g';
        GM_setValue('gtdr_ui_size', panel.dataset.size);
        b.textContent = panel.dataset.size === 'g' ? 'A−' : 'A+';
      }
      else if (acc === 'pos') {
        panel.dataset.pos = panel.dataset.pos === 'izq' ? 'der' : 'izq';
        GM_setValue('gtdr_ui_pos', panel.dataset.pos);
        colocarBanner();
      }
      else if (acc === 'min') alternarMin();
    });

    if (!atajoListo) {
      atajoListo = true;
      document.addEventListener('keydown', e => {
        if (e.altKey && e.shiftKey && (e.key === 'G' || e.key === 'g')) { e.preventDefault(); alternarMin(); }
      });
    }
    new MutationObserver(() => { if (!escaneando) programarResaltado(); }).observe(document.body, { childList: true, subtree: true });
    elegirTab(tabActual, false, true);
    render();
  }

  function alternarMin() {
    if (!panel) return;
    minimizado = !minimizado;
    GM_setValue('gtdr_ui_min', minimizado);
    panel.dataset.min = minimizado ? '1' : '0';
    const b = panel.querySelector('#gtdr-btn-min');
    b.textContent = minimizado ? 'Abrir' : 'Minimizar';
    b.setAttribute('aria-expanded', String(!minimizado));
    colocarBanner();
  }

  function elegirTab(id, foco, inicial) {
    if (!panel || !TABS.some(t => t[0] === id)) id = 'inicio';
    tabActual = id;
    GM_setValue('gtdr_ui_tab', id);
    if (minimizado && !inicial) alternarMin();
    TABS.forEach(([t]) => {
      const btn = panel.querySelector('#gtdr-t-' + t), pan = panel.querySelector('#gtdr-p-' + t);
      const sel = t === id;
      btn.setAttribute('aria-selected', String(sel));
      btn.tabIndex = sel ? 0 : -1;
      pan.hidden = !sel;
    });
    if (foco) panel.querySelector('#gtdr-t-' + id).focus();
  }

  async function iniciarEscaneo(todos) {
    if (escaneando) { estado('Ya hay un escaneo en curso. Espera a que termine.', 'aviso'); return; }
    const sitio = (GM_getValue('gtdr_sitio_liberacion', '') || '').trim();
    if (!sitio) {
      estado('Primero escribe el sitio que liberó (por ejemplo QYY7).', 'aviso');
      elegirTab('inicio'); panel.querySelector('#gtdr-sitio').focus();
      return;
    }
    const botones = [...panel.querySelectorAll('[data-accion^="scan"]')];
    const prim = panel.querySelector('[data-accion="scan-all"]');
    const txt = prim.textContent;
    botones.forEach(x => { x.disabled = true; });
    prim.textContent = 'Escaneando… no cambies de página';
    try { await escanear(todos); } finally {
      botones.forEach(x => { x.disabled = false; });
      prim.textContent = txt;
    }
  }

  function iniciarAuditoria() {
    const cand = Object.values(DB).filter(r => r.direccion !== 'Inbound').filter(r => r.confianza && r.confianza !== 'BAJA' && !/manual/.test(r.fuente || '') && !r.auditado);
    if (!cand.length) { estado('No hay registros por auditar. Escanea primero.', 'aviso'); return; }
    const n = Math.min(CFG.tamanoAuditoria, cand.length);
    AUD = cand.sort(() => Math.random() - 0.5).slice(0, n).map(r => r._k);
    guardarAud();
    // La auditoría necesita la captura manual
    GM_setValue('gtdr_captura_manual', true);
    const chk = panel.querySelector('#gtdr-manual'); if (chk) chk.checked = true;
    render();
    estado(`Auditoría iniciada: da clic en las ${n} tarjetas con la etiqueta azul "Auditar" en la página.`, 'info');
  }

  function diagnostico() {
    const out = panel.querySelector('#gtdr-diag-out');
    if (!out.hidden) { out.hidden = true; return; }
    const det = leerDetalle();
    const red = (W.__gtdrRed || []).slice(-8);
    const lineasTDR = [...new Set(textoPagina().split('\n').map(x => x.trim())
      .filter(x => x.length < 200 && /tdr|releas|liberad|\bload|cargad|upload|subid|photo|foto/i.test(x)))].slice(0, 20);
    out.textContent =
      '== Campos del detalle (abre un defecto antes) ==\n' +
      (Object.entries(det.camposDetalle || {}).map(([k, v]) => k + ' → ' + v).join('\n') || '(ninguno)') +
      '\n\n== Detectado ==\nAA que reportó: ' + (det.aa || '—') +
      '\nEncabezado del detalle: ' + (det.tipoDetalle ? det.tipoDetalle + ' | ' + (det.subtipo || '(sin subtipo)') : '— NO ENCONTRADO') +
      '\nDefect found at: ' + (det.sitioDetalle || '— NO ENCONTRADO') +
      '\nNo Upstream event found: ' + (det.sinUpstream ? 'SÍ' : 'no') +
      '\nDisputado por: ' + (det.disputadoPor || '—') +
      '\nSitio de liberación: ' + (det.sitioLiberacion || (det.sinUpstream ? '— (GTDR no encontró la liberación)' : GM_getValue('gtdr_sitio_liberacion', '') + ' (del panel)') || '—') +
      '\nID foto de defecto: ' + (det.idFotoDefecto || '— NO ENCONTRADO') +
      '\nID foto de carga: ' + (det.idFotoCarga || '— NO ENCONTRADO') +
      '\nVista: ' + (det.vista || '—') +
      '\n\n== Texto de la página con TDR / release / load / upload / photo ==\n' + (lineasTDR.join('\n') || '(ninguno)') +
      '\n\n== Fotos del detalle (sin tokens) ==\n' + ((det.fotos || []).map(f => f.slice(0, 250)).join('\n') || '(ninguna)') +
      '\n\n== Respuestas de red (' + (W.__gtdrRed || []).length + ') ==\n' +
      (red.length ? red.map(r => '• ' + r.url + '  [' + r.tipo + ']\n  claves: ' + r.claves.join(', ') + '\n  ejemplo: ' + r.ejemplo).join('\n\n')
        : (CFG.capturaRed ? 'Ninguna. Recarga la página (F5) con el script activo.' : 'Desactivada: GTDR no envía los defectos por esta vía.'));
    out.hidden = false;
    estado('Diagnóstico listo (abajo, en Herramientas).', 'info');
  }

  let resaltarTimer = null;
  const programarResaltado = () => { clearTimeout(resaltarTimer); resaltarTimer = setTimeout(resaltar, 600); };
  let ultimo = { recs: [], grupos: [] };

  // Marca las tarjetas en la página con color Y con una etiqueta de texto (no solo color)
  function resaltar() {
    const sevPorVrid = {}, dispSet = new Set(), todoSet = new Set(), inbMap = new Map();
    ultimo.recs.forEach(r => {
      if (r.direccion === 'Inbound' && r.vrid) {
        const k = norm(r.vrid) + '|' + norm(r.tipo), p = inbMap.get(k) || {};
        inbMap.set(k, { categoria: p.categoria || r.categoria, dup: p.dup || r.esDupPropio });
        return;
      }
      if (!r.severidad || !r.vrid) return;
      const k = norm(r.vrid) + '|' + norm(r.tipo);
      // 1.8.0: reportes de grupos ya resueltos por una disputa existente no se marcan como "posible duplicado"
      if (r.todoDisputado) { todoSet.add(k); return; }
      if (/^(Ya disputado|Mantener)/.test(r.accion || '')) { dispSet.add(k); return; }
      if (!sevPorVrid[k] || PESO[r.severidad] > PESO[sevPorVrid[k]]) sevPorVrid[k] = r.severidad;
    });
    const audSet = new Set(AUD.map(k => DB[k]).filter(Boolean).map(r => [norm(r.vrid), norm(r.tipo), norm(r.sitio)].join('|')));
    // 1.9.1: defectos nuevos desde la última visita y reportes que se pueden disputar desde la tarjeta
    const nuevoSet = new Set(listaNuevos().map(x => DB[x.k]).filter(Boolean).map(r => norm(r.vrid) + '|' + norm(r.tipo)));
    const dispMap = new Map();
    (ultimo.grupos || []).forEach(g => {
      if (!g.firma || g.decision === 'descartado' || g.decision === 'disputado' || g.todoDisputado) return;
      const resto = g.recs.filter(r => !yaDisputado(r));
      resto.slice(1).forEach(r => { if (r.direccion === 'Inbound') return; const k = norm(r.vrid) + '|' + norm(r.tipo); (dispMap.get(k) || dispMap.set(k, []).get(k)).push({ g, r }); });
    });
    obtenerTarjetas().forEach(c => {
      tarjetaAccion(c, dispMap.get(norm(leerTarjeta(c).vrid) + '|' + norm(leerTarjeta(c).tipo)));
      c.classList.remove('gtdr-marca-ALTA', 'gtdr-marca-MEDIA', 'gtdr-marca-BAJA', 'gtdr-marca-AUD');
      c.removeAttribute('data-gtdr-label'); c.removeAttribute('data-gtdr-tono');
      const t = leerTarjeta(c);
      let label = '', tono = '';
      const sv = sevPorVrid[norm(t.vrid) + '|' + norm(t.tipo)];
      const inb = inbMap.get(norm(t.vrid) + '|' + norm(t.tipo));
      if (inb || t.tipoId === 'ISAID' || esPropio(t.sitio)) {
        const cat = inb ? inb.categoria : tipoVista(vistaActual()) === 'Reported' ? 'Reportado a otro sitio' : 'Autoasignado';
        label = cat === 'Reportado a otro sitio' ? '↗ Lo reportamos a otro sitio' : '↩ Autoasignado: lo reportó nuestro sitio (va en "Nuestros")';
        if (inb && inb.dup) label += ' · posible duplicado de nuestro AA';
        tono = inb && inb.dup ? 'MEDIA' : 'BAJA';
        c.classList.add(inb && inb.dup ? 'gtdr-marca-MEDIA' : 'gtdr-marca-BAJA');
      } else if (sv) {
        c.classList.add('gtdr-marca-' + sv);
        label = sv === 'BAJA' ? 'ⓘ Revisar' : sv === 'ALTA' ? '⚠ Posible duplicado (alta)' : '⚠ Posible duplicado';
        tono = sv;
      } else if (todoSet.has(norm(t.vrid) + '|' + norm(t.tipo))) {
        c.classList.add('gtdr-marca-ALTA');
        label = '⚠ Todo el grupo está disputado: revisa cuál era el original';
        tono = 'ALTA';
      } else if (dispSet.has(norm(t.vrid) + '|' + norm(t.tipo))) {
        c.classList.add('gtdr-marca-BAJA');
        label = '⚑ Ya disputado: no disputes el otro reporte';
        tono = 'BAJA';
      }
      if (audSet.has([norm(t.vrid), norm(t.tipo), norm(t.sitio)].join('|'))) {
        c.classList.add('gtdr-marca-AUD');
        label = '🔍 Auditar: da clic aquí' + (label ? ' · ' + label : '');
        tono = 'AUD';
      }
      if (nuevoSet.has(norm(t.vrid) + '|' + norm(t.tipo))) { label = '🆕 Nuevo' + (label ? ' · ' + label : ''); tono = tono || 'NUEVO'; }
      if (label) { c.setAttribute('data-gtdr-label', label); c.setAttribute('data-gtdr-tono', tono); c.title = 'GTDR: ' + label; }
    });
  }

  // 1.9.1: botón dentro de la tarjeta de GTDR para copiar el texto de la disputa (y confirmar el duplicado)
  const horaCorta = r => { const ts = r.ts || parseFecha(r.fecha); return ts ? new Date(ts).toLocaleTimeString('es-MX', { timeZone: 'America/Mexico_City', hour: '2-digit', minute: '2-digit' }) : ''; };
  function tarjetaAccion(card, items) {
    const prev = card.querySelector(':scope > .gtdr-card-acc');
    const it = items && items[0];
    const id = it ? it.g.firma + '#' + it.r._k + '#' + (it.g.decision || '') + '#' + items.length : '';
    if (prev && prev.dataset.id === id) return;     // sin cambios: no tocar la página (evita ciclos con el observador)
    if (prev) prev.remove();
    if (!it) return;
    const caja = document.createElement('div');
    caja.className = 'gtdr-card-acc';
    caja.dataset.id = id;
    const varios = items.length > 1 || it.g.recs.filter(r => norm(r.vrid) === norm(it.r.vrid) && norm(r.tipo) === norm(it.r.tipo)).length > 1;
    const cuando = varios ? ' del reporte de las ' + horaCorta(it.r) : '';
    const b = document.createElement('button');
    b.type = 'button';
    b.className = 'gtdr-card-btn';
    b.textContent = (it.g.decision === 'confirmado' ? '📋 Copiar disputa' : '✓ Es duplicado · copiar disputa') + cuando;
    b.title = 'Duplicado de ' + it.g.recs.filter(r => !yaDisputado(r))[0].vrid + ' (' + it.g.id + ' ' + it.g.regla.split(' ')[0] + '). Copia el texto; tú haces la disputa en GTDR.';
    const parar = e => { e.stopPropagation(); };
    ['pointerdown', 'mousedown', 'pointerup', 'mouseup'].forEach(t => b.addEventListener(t, parar));
    b.addEventListener('click', async e => {
      e.preventDefault(); e.stopPropagation();
      const g = (ultimo.grupos || []).find(x => x.firma === it.g.firma);
      if (!g) { estado('Ese grupo cambió. Vuelve a escanear.', 'aviso'); return; }
      if (g.decision !== 'confirmado') { DEC[g.firma] = { estado: 'confirmado', fecha: new Date().toISOString(), origen: 'script' }; guardarDec(); }
      const ok = await copiar(textoDisputa(g));
      render();
      estado(ok ? `${g.id} confirmado como duplicado y texto copiado. Pégalo en la disputa de esta tarjeta${cuando}.` : 'No se pudo copiar el texto. Usa el botón en la pestaña Duplicados.', ok ? 'ok' : 'aviso');
    });
    caja.appendChild(b);
    card.appendChild(caja);
  }

  function grupoHtml(g, gi) {
    const estadoTxt = g.decision === 'confirmado' ? '<span class="badge c-ALTA">✓ Confirmado</span>'
      : g.decision === 'descartado' ? '<span class="badge s-BAJA">✗ Descartado</span>'
      : g.todoDisputado ? '<span class="badge c-BAJA">⚠ Todo el grupo disputado</span>'
      : g.decision === 'disputado' ? '<span class="badge c-MEDIA">⚑ Ya disputado en GTDR</span>'
      : !g.firma ? '<span class="badge s-BAJA">Verifica abriendo las tarjetas</span>'
      : '<span class="badge s-MEDIA">Por revisar</span>';
    const resto = g.recs.filter(r => !yaDisputado(r));
    const etiqueta = r => r === g.protegido ? ['t-disp', 'YA DISPUTADO · ES EL ORIGINAL']
      : yaDisputado(r) ? ['t-disp', r.dupSoportado ? 'YA DISPUTADO · DUPLICADO' : 'YA DISPUTADO']
      : g.decision === 'disputado' ? ['t-orig', 'MANTENER']
      : resto.indexOf(r) === 0 ? ['t-orig', 'ORIGINAL'] : ['t-dup', 'POSIBLE DUPLICADO'];
    const filas = g.recs.map(r => {
      const [cls, txt] = etiqueta(r);
      const tipo = [r.tipo, r.subtipo].filter(Boolean).join(' · ') || 'sin tipo';
      const disp = yaDisputado(r)
        ? `<br><span class="det disp">Disputado por <b>${esc(normAA(r.disputadoPor))}</b>${r.comentarioDisputa ? ': "' + esc(r.comentarioDisputa) + '"' : ''}${r.motivoDisputa ? ' (' + esc(String(r.motivoDisputa).slice(0, 70)) + ')' : ''}</span>` : '';
      return `<li>
        <span class="tag ${cls}">${txt}</span>
        <span class="vrid">${esc(r.vrid || '?')}</span> · ${esc(r.sitio || '?')}<br>
        <span class="det">${esc(fmtFecha(r))} · ${esc(normAA(r.aa) || 'sin AA')}</span><br>
        <span class="det"><b>Tipo:</b> ${esc(tipo)}<br><b>Causa:</b> ${esc(r.causa || 'sin causa')}</span>${disp}</li>`;
    }).join('');
    const notas = (g.notas || []).length ? `<p class="notas">ⓘ ${esc(g.notas.join(' '))}</p>` : '';
    let aviso = '';
    if (g.todoDisputado) {
      const quien = [...new Set(g.disputados.map(r => normAA(r.disputadoPor)))].join(', ');
      aviso = '<p class="gtdr-msg gtdr-msg-error"><b>Se disputaron todos los reportes del grupo</b> (por ' + esc(quien) + '), ' +
        'incluido el que debía mantenerse como original. Si GTDR revisa las disputas juntas, puede rechazarlas todas. ' +
        'Revisa con quien disputó cuál era el original y deja disputado solo el duplicado. ' +
        'Mientras tanto, el original (' + esc(fmtFecha(g.recs[0])) + ', ' + esc(normAA(g.recs[0].aa)) + ') sigue contando como defecto real.</p>';
    } else if (g.decision === 'disputado' && !g.dispPorDup) {
      // 1.8.1: la disputa existente es por OTRO motivo (ej. "No se aprecia el defecto")
      const d = g.disputados[0];
      aviso = '<p class="gtdr-msg gtdr-msg-aviso">La disputa de <b>' + esc(normAA(d.disputadoPor)) + '</b> no es por duplicado' +
        (d.comentarioDisputa ? ' ("' + esc(d.comentarioDisputa) + '")' : '') + '. Mantén el otro reporte mientras GTDR la resuelve. ' +
        '<b>Si la rechazan, los dos reportes siguen contando:</b> entonces disputa el que queda como duplicado.</p>';
    } else if (g.decision === 'disputado') {
      aviso = '<p class="gtdr-msg gtdr-msg-aviso">No disputes el reporte que queda: si lo haces, se caen los dos.</p>' +
        (g.disputados.includes(g.recs[0]) && g.recs.some(r => !yaDisputado(r))
          ? '<p class="gtdr-msg gtdr-msg-info">Se disputó el reporte más antiguo. Es válido, pero el texto de la disputa debe mencionar el reporte que se queda (VRID y hora), para que GTDR no la rechace.</p>' : '');
    } else if ((g.disputados || []).length) {
      aviso = '<p class="gtdr-msg gtdr-msg-aviso">Uno de estos reportes ya tiene disputa en GTDR. Decide solo sobre los demás.</p>';
    }
    const acciones = !g.firma ? ''
      : g.decision === 'disputado'
        ? (!g.dispPorDup && resto.length ? `<button class="b" data-accion="copiar-resp" data-g="${gi}">Copiar texto por si rechazan la disputa</button>` : '')
      : g.decision
        ? (g.decision === 'confirmado' ? `<button class="b prim" data-accion="copiar" data-g="${gi}">Copiar texto de disputa</button>` : '') +
          `<button class="b" data-accion="dec" data-dec="reset" data-g="${gi}">Deshacer</button>`
        : `<button class="b ok" data-accion="dec" data-dec="confirmado" data-g="${gi}" aria-label="${g.id}: sí, es duplicado">Sí, es duplicado</button>` +
          `<button class="b" data-accion="dec" data-dec="descartado" data-g="${gi}" aria-label="${g.id}: no es duplicado">No es duplicado</button>`;
    return `<article class="grupo g-${g.sev}${g.decision ? ' hecho' : ''}" aria-label="Grupo ${g.id}">
        <div><span class="badge s-${g.sev}">● ${SEV_TXT[g.sev] || g.sev}</span> <b>${g.id}</b> ${estadoTxt}</div>
        <p>${esc(explicarRegla(g))}</p>
        ${notas}
        <ul>${filas}</ul>
        ${aviso}
        <div>${acciones}</div>
      </article>`;
  }

  function render() {
    if (!panel) return;
    ultimo = detectar();
    const { recs: todosRecs, grupos, verificados, gruposPropios } = ultimo;
    // 1.8.4: los contadores del panel son solo de lo que otros sitios nos reportan; lo nuestro va en "Nuestros"
    const recs = todosRecs.filter(r => r.direccion !== 'Inbound');
    const nInb = todosRecs.length - recs.length;
    // 1.8.5: nuestros reportes
    // 1.8.6: los no confiables (BAJA) cuentan en el total y salen en la lista para recapturar, pero NO en los desgloses
    // ni en "Lo que nos pega hoy" (el AA y la disputa salen del detalle y pueden venir mal)
    const propTodos = todosRecs.filter(r => r.direccion === 'Inbound');
    const propOk = propTodos.filter(r => r.confianza !== 'BAJA');
    const autoTodos = propTodos.filter(r => r.categoria === 'Autoasignado');
    const autoA = propOk.filter(r => r.categoria === 'Autoasignado');
    const autoBaja = autoTodos.filter(r => r.confianza === 'BAJA');
    const aOtrosTodos = propTodos.filter(r => r.categoria === 'Reportado a otro sitio');
    const aOtros = propOk.filter(r => r.categoria === 'Reportado a otro sitio');
    const otrosBaja = aOtrosTodos.filter(r => r.confianza === 'BAJA');
    const autoDisp = autoA.filter(yaDisputado).length;
    const hayReported = todosRecs.some(r => vistasDe(r).includes('Reported'));
    const nDup = recs.filter(r => r.accion && r.accion.startsWith('Disputar')).length;
    const nAlta = recs.filter(r => r.confianza === 'ALTA').length;
    const nMedia = recs.filter(r => r.confianza === 'MEDIA').length;
    const nBaja = recs.filter(r => r.confianza === 'BAJA').length;
    const scanMalo = recs.some(r => r.scanNoConfiable);
    const audPend = AUD.map(k => DB[k]).filter(Boolean);
    const audOK = recs.filter(r => r.auditado === 'OK').length, audMal = recs.filter(r => r.auditado === 'DISCREPANCIA').length;
    const auditHecha = audOK + audMal > 0;
    const contar = (arr, fn) => { const m = {}; arr.forEach(r => { const k = fn(r) || 'Sin dato'; m[k] = (m[k] || 0) + 1; }); return Object.entries(m).sort((a, b) => b[1] - a[1]); };
    const porAA = {};
    verificados.forEach(r => { const k = normAA(r.aa) || '(sin AA)'; porAA[k] = porAA[k] || { total: 0, dup: 0 }; porAA[k].total++; if (esDup(r)) porAA[k].dup++; });
    const topAA = Object.entries(porAA).filter(([, v]) => v.dup > 0).sort((a, b) => b[1].dup - a[1].dup).slice(0, 5);
    const validos = verificados.filter(r => !esDup(r));
    const porCausa = contar(validos.flatMap(r => (r.causa || 'Sin dato').split(' + ').map(c => ({ c }))), x => x.c).slice(0, 8);
    const porDestino = contar(validos, r => r.sitio).slice(0, 8);
    const vridsRepetidos = contar(verificados.filter(r => r.vrid), r => r.vrid).filter(([, n]) => n > 1).slice(0, 8);
    const topAvisos = contar(recs.filter(r => r.avisos).flatMap(r => r.avisos.split('; ').map(a => ({ a: a.split(':')[0] }))), x => x.a).slice(0, 5);
    grupos.sort((a, b) => PESO[b.sev] - PESO[a.sev]);
    const pendG = grupos.filter(g => !g.decision);
    const sitio = (GM_getValue('gtdr_sitio_liberacion', '') || '').trim();

    // ---- Pasos ----
    const p1 = !!sitio, p2 = recs.length > 0, p3 = p2 && !pendG.length && !nBaja && !audPend.length, p4 = p3 && exportadoN === todosRecs.length;
    const pasos = [['Leer GTDR', p2], ['Revisar', p3], ['Exportar', p4]]; // 1.9.0: el sitio ya no es un paso (el escaneo lee QYY7 y TLC1)
    const actual = pasos.findIndex(x => !x[1]);
    panel.querySelector('#gtdr-pasos').innerHTML = pasos.map(([t, ok], i) =>
      `<li class="${ok ? 'hecho' : i === actual ? 'actual' : ''}">${ok ? '✓' : i + 1}. ${t}<span class="sr">${ok ? ' (hecho)' : i === actual ? ' (paso actual)' : ''}</span></li>`).join('');

    // ---- Contadores en pestañas y encabezado ----
    const marcar = (id, n) => { const e = panel.querySelector('#gtdr-n-' + id); e.hidden = !n; e.textContent = n || ''; };
    marcar('dup', pendG.length);
    marcar('cal', nBaja + audPend.length);
    marcar('prop', autoA.length - autoDisp + autoBaja.length + otrosBaja.length);
    const pill = panel.querySelector('#gtdr-pill');
    // 1.9.1: los nuevos desde la última visita también salen en el encabezado
    const nuevosRecs = listaNuevos().map(x => todosRecs.find(r => r._k === x.k)).filter(Boolean);
    pill.hidden = !pendG.length && !nuevosRecs.length;
    pill.textContent = [nuevosRecs.length ? '🆕 ' + nuevosRecs.length + ' nuevo(s)' : '', pendG.length ? pendG.length + ' por revisar' : ''].filter(Boolean).join(' · ');

    // ---- Inicio: escaneo (1.9.0) ----
    const apiDin = panel.querySelector('#gtdr-api-din');
    if (apiDin) {
      const u = ultimoApi();
      const cuando = t => t ? new Date(t).toLocaleString('es-MX', { timeZone: 'America/Mexico_City', day: '2-digit', month: 'short', hour: '2-digit', minute: '2-digit' }) : '';
      const porSitio = u && u.resumen ? CFG.sitiosPropios.map(s => `<b>${esc(s)}</b>: ` + CFG.api.estados.map(([, , v]) => {
        const n = u.resumen[s + ' ' + v]; return (n === 'error' ? '⚠' : (n == null ? '–' : n)) + ' ' + ({ Assigned: 'asignados', Disputed: 'en disputa', Reported: 'reportados' }[v]);
      }).join(' · ')).join('<br>') : '';
      const vigentesA = todosRecs.filter(r => r.estadoApi === 'ASSIGNED' && !r.ausenteApi && r.direccion !== 'Inbound')
        .sort((a, b) => String(a.vence || '').localeCompare(String(b.vence || '')));
      const dias = r => r.vence ? Math.ceil((Date.parse(r.vence) - Date.now()) / 86400000) : null;
      const pu = (() => { try { return JSON.parse(GM_getValue('gtdr_puente_ultimo', '') || 'null'); } catch (e) { return null; } })();
      apiDin.innerHTML = `
        <button class="b prim" data-accion="api-scan"${escaneandoApi ? ' disabled' : ''}>${escaneandoApi ? 'Escaneando…' : 'Escanear'}</button>
        <p class="muted">Lee los defectos de QYY7 y TLC1 (Assigned, Disputed y Reported) directo de GTDR, con tu sesión. Solo lee: no disputa ni cambia nada. Se actualiza solo al abrir GTDR y cada ${CFG.api.cadaMin / 60} h.</p>
        ${u ? `<p class="muted">Último: <b>${esc(cuando(u.ts))}</b> (${(u.ms / 1000).toFixed(1)} s, ${esc(u.total)} defectos${u.nuevos ? ', ' + esc(u.nuevos) + ' nuevos' : ''})<br>${porSitio}</p>` : '<p class="muted">Todavía no hay escaneo.</p>'}
        ${u && u.errores && u.errores.length ? `<p class="gtdr-msg gtdr-msg-aviso">⚠ ${u.errores.map(esc).join('<br>')}</p>` : ''}
        ${nuevosRecs.length ? `<div class="gtdr-msg gtdr-msg-ok"><b>🆕 ${nuevosRecs.length} defecto(s) nuevo(s) desde tu última visita</b><br>${nuevosRecs.slice(0, 6).map(r =>
          `${esc(r.vrid)} · ${esc(r.tipo)} · ${esc(r.sitio)} · ${esc(normAA(r.aa))} · <b>${esc(r.categoria === 'Contra nosotros' ? (r.estadoDisputa || 'nuevo').split(' · ')[0] : r.categoria)}</b>`).join('<br>')}${nuevosRecs.length > 6 ? '<br>…y ' + (nuevosRecs.length - 6) + ' más' : ''}
          <br><button class="b" data-accion="nuevos-ok">Entendido</button> <span class="muted">En la página llevan la etiqueta verde "🆕 Nuevo".</span></div>` : ''}
        ${vigentesA.length ? `<p class="gtdr-msg gtdr-msg-aviso"><b>${vigentesA.length} asignado(s) sin disputa.</b> GTDR los borra al vencer:<br>${vigentesA.slice(0, 5).map(r =>
          `${esc(r.vrid)} · ${esc(r.tipo)} · ${esc(normAA(r.aa))} · <b>${dias(r) == null ? 'sin fecha' : dias(r) > 0 ? 'vence en ' + dias(r) + ' d' : 'vencido'}</b>`).join('<br>')}${vigentesA.length > 5 ? '<br>…y ' + (vigentesA.length - 5) + ' más' : ''}</p>` : ''}
        ${pu ? `<p class="muted">Dashboard: último envío ${esc(cuando(pu.ts))}, ${esc(pu.recibidos != null ? pu.recibidos : pu.enviados)} registros${pu.nuevos != null ? ' (' + esc(pu.nuevos) + ' nuevos)' : ''}.</p>` : ''}`;
    }

    // ---- Inicio ----
    let sig, btn = '';
    if (!recs.length) sig = 'Presiona <b>Escanear</b>. Lee QYY7 y TLC1 en unos segundos.';
    else if (audPend.length) { sig = `Termina la <b>auditoría</b>: da clic en las ${audPend.length} tarjetas con la etiqueta azul en la página.`; btn = '<button class="b" data-accion="ir" data-tab="cal">Ver auditoría</button>'; }
    else if (nBaja) { sig = `Hay <b>${nBaja} registro(s) no confiables</b>. Vuelve a capturarlos.`; btn = '<button class="b" data-accion="ir" data-tab="cal">Ver cuáles</button>'; }
    else if (pendG.length) { sig = `Revisa <b>${pendG.length} grupo(s)</b> de posibles duplicados.`; btn = '<button class="b" data-accion="ir" data-tab="dup">Revisar duplicados</button>'; }
    else if (!auditHecha && recs.length >= CFG.tamanoAuditoria) { sig = 'Recomendado: haz una <b>auditoría rápida</b> antes de exportar.'; btn = '<button class="b" data-accion="aud">Iniciar auditoría</button>'; }
    else if (exportadoN !== todosRecs.length) { sig = 'Todo revisado. Ya puedes <b>exportar el CSV</b>.'; btn = '<button class="b prim" data-accion="csv">Exportar CSV</button>'; }
    else sig = 'Listo. El CSV está exportado y puedes subirlo a Harmony.';
    panel.querySelector('#gtdr-inicio-din').innerHTML = `
      <div class="siguiente"><div class="lbl">Qué hacer ahora</div>${sig}${btn ? '<br>' + btn : ''}</div>
      <div class="kpis">
        <div class="kpi"><b>${recs.length}</b><span>defectos leídos</span></div>
        <div class="kpi"><b>${pendG.length}</b><span>grupos por revisar</span></div>
        <div class="kpi"><b>${nDup}</b><span>confirmados para disputar</span></div>
        <div class="kpi"><b>${nBaja}</b><span>no confiables</span></div>
      </div>
      ${nInb ? `<p class="gtdr-msg gtdr-msg-info">Nuestros reportes (no se cuentan arriba): <b>${autoTodos.length} autoasignado(s)</b>${autoTodos.length ? ' (' + autoDisp + ' disputados' + (autoBaja.length ? ', ' + autoBaja.length + ' por recapturar' : '') + ')' : ''} · <b>${aOtrosTodos.length}</b> reportado(s) a otros sitios. <button class="b" data-accion="ir" data-tab="prop">Ver</button></p>` : ''}
      <p><b>3. Revisar</b><br>
        <button class="b" data-accion="ir" data-tab="dup">Duplicados</button><button class="b" data-accion="ir" data-tab="cal">Calidad</button><button class="b" data-accion="ir" data-tab="inc">Incidencias</button></p>
      <p><b>4. Exportar</b><br><button class="b prim" data-accion="csv">Exportar CSV</button></p>`;

    // ---- Duplicados ----
    const lista = filtroGrupos === 'pend' ? pendG : grupos;
    panel.querySelector('#gtdr-p-dup').innerHTML = `
      <p class="muted">Nada pasa a "Disputar" hasta que tú lo confirmes. Revisa las fotos en GTDR antes de decidir.</p>
      ${recs.some(r => r.sinOriginal) ? `<p class="gtdr-msg gtdr-msg-aviso">${recs.filter(r => r.sinOriginal).length} defecto(s) se disputaron como duplicado, pero no hay otro reporte del mismo VRID en los datos: <b>${esc([...new Set(recs.filter(r => r.sinOriginal).map(r => r.vrid))].join(', '))}</b>. Siguen contando como defectos reales. Revisa si el original está en otra vista o en otro periodo.</p>` : ''}
      ${grupos.some(g => g.todoDisputado) ? `<p class="gtdr-msg gtdr-msg-error">⚠ ${grupos.filter(g => g.todoDisputado).length} grupo(s) tienen <b>todos</b> sus reportes disputados. Revísalos en "Todos".</p>` : ''}
      ${grupos.some(g => g.decision === 'disputado') ? `<p class="gtdr-msg gtdr-msg-info">${grupos.filter(g => g.decision === 'disputado').length} grupo(s) ya tienen una disputa en GTDR. Los ves en "Todos".</p>` : ''}
      <div class="filtros" role="group" aria-label="Filtrar grupos">
        <button class="b" data-accion="filtro" data-f="pend" aria-pressed="${filtroGrupos === 'pend'}">Por revisar (${pendG.length})</button>
        <button class="b" data-accion="filtro" data-f="todos" aria-pressed="${filtroGrupos === 'todos'}">Todos (${grupos.length})</button>
      </div>
      ${lista.length ? lista.map(g => grupoHtml(g, grupos.indexOf(g))).join('')
        : `<p class="gtdr-msg gtdr-msg-ok">${grupos.length ? 'No hay grupos pendientes. Todo está revisado.' : recs.length ? 'No se encontraron posibles duplicados.' : 'Escanea primero para buscar duplicados.'}</p>`}`;

    // ---- Calidad ----
    const tot = Math.max(1, recs.length);
    const bajas = recs.filter(r => r.confianza === 'BAJA');
    panel.querySelector('#gtdr-p-cal').innerHTML = `
      <h3>Confianza de los datos</h3>
      ${nInb ? `<p class="gtdr-msg gtdr-msg-info">${nInb} defecto(s) los reportó nuestro sitio (o tienen ISAID). No se mezclan con los que nos reportan otros sitios: están en la pestaña "Nuestros".</p>` : ''}
      ${recs.length ? `
        <div class="conf" role="img" aria-label="Confiables ${nAlta}, con aviso ${nMedia}, no confiables ${nBaja}">
          <span style="width:${nAlta / tot * 100}%;background:#1d8102"></span><span style="width:${nMedia / tot * 100}%;background:#ec7211"></span><span style="width:${nBaja / tot * 100}%;background:#d13212"></span></div>
        <p><span class="badge c-ALTA">✓ Confiables: ${nAlta}</span> <span class="badge c-MEDIA">! Con aviso: ${nMedia}</span> <span class="badge c-BAJA">✗ No confiables: ${nBaja}</span></p>
        <p class="muted">Los no confiables no se usan para buscar duplicados ni salen en el CSV.</p>`
        : '<p class="muted">Escanea primero para ver la calidad de los datos.</p>'}
      ${scanMalo ? `<p class="gtdr-msg gtdr-msg-error">⚠ Un escaneo falló en más del ${Math.round(CFG.umbralScanNoConfiable * 100)}% de las tarjetas. Vuelve a escanear o usa la captura manual.</p>` : ''}
      ${topAvisos.length ? `<h3>Avisos más comunes</h3>${barras(topAvisos)}` : ''}
      <h3>Auditoría (comprobación a mano)</h3>
      <p class="muted">El script elige ${CFG.tamanoAuditoria} registros al azar. Tú les das clic en la página y se compara con lo que se guardó.</p>
      <button class="b prim" data-accion="aud">${audPend.length ? 'Elegir otros registros' : 'Iniciar auditoría'}</button>
      ${audPend.length ? `<div class="gtdr-msg gtdr-msg-info">Da clic en estas tarjetas (llevan la etiqueta azul en la página):<ul class="lista">${audPend.map(r => `<li><span class="vrid">${esc(r.vrid)}</span> · ${esc(r.sitio || '?')}</li>`).join('')}</ul></div>` : ''}
      ${auditHecha ? `<p><span class="badge c-ALTA">✓ ${audOK} coinciden</span> <span class="badge c-BAJA">✗ ${audMal} con diferencia</span></p>` : ''}
      ${audMal ? '<p class="gtdr-msg gtdr-msg-error">Hubo diferencias: no confíes en el escaneo automático de esta vista. Usa la captura manual.</p>' : ''}
      ${bajas.length ? `<h3>Por volver a capturar (${bajas.length})</h3>
        <p class="muted">Con la captura manual activa, da clic en cada una de estas tarjetas en la página.</p>
        <ul class="lista">${bajas.slice(0, 20).map(r => `<li><span class="vrid">${esc(r.vrid || '?')}</span> · ${esc(r.sitio || '?')}<br><span class="det">${esc((r.avisos || '').split('; ')[0])}</span></li>`).join('')}</ul>
        ${bajas.length > 20 ? `<p class="muted">…y ${bajas.length - 20} más.</p>` : ''}` : ''}`;

    // ---- Incidencias ----
    panel.querySelector('#gtdr-p-inc').innerHTML = `
      <p class="muted">Solo defectos confiables, sin duplicados ni pendientes de confirmar.</p>
      <p><b>${validos.length} defectos reales</b> de ${verificados.length} confiables.</p>
      ${autoA.length ? `<p class="gtdr-msg gtdr-msg-aviso">Lo que nos pega hoy: <b>${validos.length + autoA.length - autoDisp}</b> = ${validos.length} reales de otros sitios + ${autoA.length - autoDisp} autoasignado(s) sin disputa${autoDisp ? ` (y ${autoDisp} autoasignado(s) en disputa)` : ''}.</p>` : ''}
      <h3>Causas más frecuentes</h3>${barras(porCausa)}
      <h3>Por sitio que reporta</h3>${barras(porDestino)}
      <h3>VRIDs con más de un reporte</h3>${barras(vridsRepetidos, 'Ningún VRID tiene más de un reporte.')}
      <h3>AA que reportan con más duplicados</h3>${barras(topAA.map(([aa, v]) => [aa + ' (' + v.dup + ' de ' + v.total + ' reportes)', v.dup]), 'Ningún AA tiene duplicados.')}`;

    // ---- Nuestros reportes (1.8.5) ----
    const lineaRec = r => `<li><span class="vrid">${esc(r.vrid || '?')}</span>${r.tipoId === 'ISAID' ? ' (ISAID)' : ''} · ${esc(normAA(r.aa) || '?')} · ${esc(fechaCorta(r))}<br>
      <span class="det">${esc(r.tipo || '')}${r.subtipo ? ' · ' + esc(r.subtipo) : ''}${r.comentario ? ' · "' + esc(String(r.comentario).slice(0, 60)) + '"' : ''}</span><br>
      <span class="det">${yaDisputado(r) ? '⚑ Disputado por ' + esc(normAA(r.disputadoPor)) + (r.comentarioDisputa ? ' ("' + esc(r.comentarioDisputa) + '")' : '') : 'Sin disputa'}${r.esDupPropio ? ' · <b>posible duplicado de nuestro AA</b>' : ''}</span></li>`;
    const porRecapturar = arr => arr.length ? `<div class="gtdr-msg gtdr-msg-aviso"><b>${arr.length} por recapturar</b> (no confiables): no se usan en los desgloses hasta que los vuelvas a capturar. Activa la captura manual y da clic en cada tarjeta:
      <ul class="lista">${arr.slice(0, 10).map(r => `<li><span class="vrid">${esc(r.vrid || '?')}</span>${r.tipoId === 'ISAID' ? ' (ISAID)' : ''} · ${esc(r.tipo || '')}<br><span class="det">${esc((r.avisos || '').split('; ')[0])}</span></li>`).join('')}</ul></div>` : '';
    const destino = r => r.tipoId === 'ISAID' ? 'Proveedor (ISAID)' : (r.sitioAsignado && !esPropio(r.sitioAsignado)) ? r.sitioAsignado : r.sinUpstream ? 'Sin sitio de origen' : r.sitioLiberacion || 'Sin dato';
    panel.querySelector('#gtdr-p-prop').innerHTML = `
      <p class="muted">Defectos que reportaron <b>nuestros AA</b> (${esc(CFG.sitiosPropios.join(', '))}). No entran a los duplicados ni a los defectos reales de las otras pestañas.</p>
      <h3>Autoasignados (${autoTodos.length})</h3>
      <p class="muted">Los reportó nuestro sitio y GTDR <b>nos los asignó</b>. Nos pegan en la métrica mientras la disputa no se resuelva.</p>
      ${porRecapturar(autoBaja)}
      ${autoA.length ? `
        <p><span class="badge c-MEDIA">Sin disputa: ${autoA.length - autoDisp}</span> <span class="badge c-BAJA">Disputados: ${autoDisp}</span>${autoBaja.length ? ` <span class="badge c-BAJA">✗ Por recapturar: ${autoBaja.length}</span>` : ''}</p>
        <h3>Por qué nos los asignaron</h3>${barras(contar(autoA, motivoInbound))}
        <h3>AA que los reportan</h3>${barras(contar(autoA, r => normAA(r.aa)))}
        <h3>Tipo de defecto</h3>${barras(contar(autoA, r => r.tipo))}
        <ul class="lista">${autoA.slice(0, 15).map(lineaRec).join('')}</ul>
        ${autoA.length > 15 ? `<p class="muted">…y ${autoA.length - 15} más (están en el CSV completo).</p>` : ''}`
        : autoBaja.length ? '' : '<p class="gtdr-msg gtdr-msg-ok">No hay defectos autoasignados.</p>'}
      <h3>Reportados a otros sitios (${aOtrosTodos.length})</h3>
      ${porRecapturar(otrosBaja)}
      ${!hayReported ? '<p class="gtdr-msg gtdr-msg-info">Escanea la vista <b>Reported</b> para ver lo que nuestros AA reportan a otros sitios.</p>' : aOtros.length ? `
        <h3>A qué sitio</h3>${barras(contar(aOtros, destino))}
        <h3>AA que reportan</h3>${barras(contar(aOtros, r => normAA(r.aa)))}
        <h3>Tipo de defecto</h3>${barras(contar(aOtros, r => r.tipo))}` : '<p class="muted">No hay reportes a otros sitios en los datos.</p>'}
      <h3>Posibles duplicados de nuestros AA (${gruposPropios.length})</h3>
      <p class="muted">Lo mismo que les pedimos a otros sitios: no reportar dos veces el mismo problema. Solo informativo.</p>
      ${gruposPropios.length ? `<ul class="lista">${gruposPropios.map(g => `<li><b>${esc(g.id)}</b> · <span class="badge c-${g.sev}">${esc(g.regla)}</span><br>
        <span class="det">${g.recs.map(r => esc(r.vrid) + ' · ' + esc(normAA(r.aa)) + ' · ' + esc(fechaCorta(r)) + ' · ' + esc(r.categoria)).join('<br>')}</span></li>`).join('')}</ul>`
        : '<p class="gtdr-msg gtdr-msg-ok">No se encontraron duplicados en nuestros reportes.</p>'}`;

    resaltar();
    colocarBanner();
  }

  // 1.9.0: fuera de GTDR (página del dashboard) solo se entregan los datos
  if (!ES_GTDR) { iniciarPuente(); return; }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', crearPanel);
  else crearPanel();
  // Las SPAs pueden reemplazar el body: reintentar
  setInterval(() => { if (!document.getElementById('gtdr-dup-panel')) { panel = null; crearPanel(); } }, 3000);
  iniciarAutoApi();
})();
