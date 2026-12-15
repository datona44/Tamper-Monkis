// ==UserScript==
// @name         FCLM Intradays
// @namespace    http://tampermonkey.net/
// @version      3.9
// @description  Intraday shift buttons + Node switcher (TLC1 / QYY7) — Smart URL navigation
// @author       Datonat / refactored by Quick
// @match        https://fclm-portal-iad.iad.proxy.amazon.com/*
// @match        https://fclm-portal.amazon.com/*
// @icon         https://fclm-portal-iad.iad.proxy.amazon.com/resources/images/icon.jpg
// @grant        none
// @noframes
// @homepageURL  https://github.com/datona44/Tamper-Monkis
// @supportURL   https://github.com/datona44/Tamper-Monkis/issues
// @updateURL    https://raw.githubusercontent.com/datona44/Tamper-Monkis/main/FCLM_Intradays.user.js
// @downloadURL  https://raw.githubusercontent.com/datona44/Tamper-Monkis/main/FCLM_Intradays.user.js
// ==/UserScript==

/*
 * CHANGELOG v3.9
 *  - Nuevo dominio de FCLM: fclm-portal-iad.iad.proxy.amazon.com.
 *    Se mantiene fclm-portal.amazon.com mientras dura la transición
 *    (quitar esa línea @match cuando el dominio viejo deje de usarse).
 *
 * CHANGELOG v3.8
 *  - Auto-actualización desde GitHub (datona44/Tamper-Monkis, rama main).
 *    Para publicar una nueva versión: sube el archivo y AUMENTA @version.
 *
 * CHANGELOG v3.7
 *  - Banner flotante de nodo arrastrable (desde el asa ⠿ NODE). La posición se
 *    guarda; doble clic en el asa lo regresa a su lugar original.
 *  - Botón "Banner" en el toolbar para mostrar/ocultar el banner flotante.
 *  - Toolbar en una sola línea: turnos se ajustan al ancho y el grupo
 *    Ahora / Banner / ⚙ queda alineado a la derecha. El indicador "Ahora" es
 *    compacto (icono); el nombre y horario del turno salen en el tooltip.
 *
 * CHANGELOG v3.6 (limpieza técnica)
 *  - @noframes + guarda de iframe: el script solo corre en la ventana principal.
 *  - Guarda contra doble ejecución (si Tampermonkey inyecta el script dos veces).
 *  - sanitizeBooleanFields() ya no acumula listeners: cada checkbox/form se
 *    registra una sola vez (marcado con data-fclm-*).
 *  - Estilos se inyectan una sola vez (id fijo).
 *
 * CHANGELOG v3.5
 *  - Horarios default: Day 07:00–19:00, Night 19:00–05:30.
 *  - Migración única: borra horarios viejos guardados para que tomen los nuevos defaults.
 *  - Resaltado del turno actual con horas Y minutos; después de medianoche marca
 *    "Night Yesterday"; entre turnos (05:30–07:00) muestra "Fuera de turno".
 *  - Indicador "Ahora: ..." en el toolbar + refresco automático cada minuto.
 *  - Los botones leen fecha y horarios al momento del clic (ya no se quedan viejos
 *    si la página pasa la medianoche o si guardas configuración sin recargar).
 *  - Checkboxes "Adjust for intradays" / "Hide empty lines" ahora se guardan y
 *    se aplican al formulario (adjustPlanHours / hideEmptyLineItems).
 */

(function () {
    'use strict';

    // ── Guardas: solo ventana principal y una sola ejecución ──
    if (window.top !== window.self) return;
    if (window.__fclmIntradaysLoaded) return;
    window.__fclmIntradaysLoaded = true;

    // ─────────────────────────────────────────────
    //  CONFIGURACIÓN DE NODOS (sin URLs fijas)
    // ─────────────────────────────────────────────
    const NODES = [
        { id: 'TLC1', label: 'TLC1' },
        { id: 'QYY7', label: 'QYY7' }
    ];

    // ─────────────────────────────────────────────
    //  VALORES DEFAULT DE TURNOS
    //  Minutos = ÍNDICE del select: 0=:00, 1=:15, 2=:30, 3=:45
    // ─────────────────────────────────────────────
    const DEFAULTS = {
        ds_start_hour: 7,  ds_start_minute: 0,   // 07:00
        ds_end_hour: 19,   ds_end_minute: 0,     // 19:00
        ns_start_hour: 19, ns_start_minute: 0,   // 19:00
        ns_end_hour: 5,    ns_end_minute: 2      // 05:30
    };

    // Opciones del reporte (checkboxes del panel) → campo del formulario FCLM
    const OPTION_FIELDS = {
        adjustPlan: { storageKey: 'fclm_opt_adjust_plan', field: 'adjustPlanHours' },
        hideEmpty:  { storageKey: 'fclm_opt_hide_empty',  field: 'hideEmptyLineItems' }
    };

    // Subir este número solo cuando cambien los DEFAULTS y se quiera forzar el reset
    const CONFIG_SCHEMA = '2';
    const CONFIG_SCHEMA_KEY = 'fclm_cfg_schema';

    // Banner flotante: posición y visibilidad
    const BANNER_POS_KEY = 'fclm_banner_pos';
    const BANNER_VISIBLE_KEY = 'fclm_banner_visible';
    const BANNER_DEFAULT_POS = { x: 12, y: 12 };

    // ─────────────────────────────────────────────
    //  ESTILOS CSS
    // ─────────────────────────────────────────────
    const STYLES = `
        :root {
            --fclm-primary: #232f3e;
            --fclm-accent: #ff9900;
            --fclm-accent-hover: #e88a00;
            --fclm-success: #1a9c6e;
            --fclm-day-bg: linear-gradient(135deg, #fbbf24, #f59e0b);
            --fclm-night: #6366f1;
            --fclm-night-bg: linear-gradient(135deg, #818cf8, #6366f1);
            --fclm-radius: 8px;
            --fclm-shadow: 0 2px 8px rgba(0,0,0,0.12);
            --fclm-transition: all 0.2s ease;
        }

        .fclm-top-banner {
            position: fixed;
            top: 12px;
            left: 12px;
            z-index: 99990;
            display: flex;
            align-items: center;
            gap: 6px;
            padding: 6px 10px;
            background: var(--fclm-primary);
            border-radius: var(--fclm-radius);
            box-shadow: 0 4px 16px rgba(0,0,0,0.25);
            user-select: none;
            transition: box-shadow 0.2s, opacity 0.2s;
        }

        .fclm-top-banner.dragging {
            opacity: 0.92;
            box-shadow: 0 10px 28px rgba(0,0,0,0.35);
        }

        .fclm-top-banner.fclm-hidden { display: none; }

        .fclm-drag-handle {
            display: flex;
            align-items: center;
            gap: 4px;
            cursor: grab;
            touch-action: none;
            padding: 4px 2px;
            border-radius: 4px;
        }

        .fclm-drag-handle:hover { background: rgba(255,255,255,0.06); }
        .fclm-top-banner.dragging .fclm-drag-handle { cursor: grabbing; }

        .fclm-drag-grip {
            font-size: 13px;
            line-height: 1;
            color: rgba(255,255,255,0.35);
        }

        .fclm-top-banner .fclm-banner-label {
            font-size: 11px;
            font-weight: 600;
            color: rgba(255,255,255,0.45);
            letter-spacing: 0.5px;
            text-transform: uppercase;
            margin-right: 4px;
            font-family: 'Amazon Ember', Arial, sans-serif;
        }

        .fclm-toolbar {
            display: flex;
            align-items: center;
            gap: 8px;
            padding: 10px 14px;
            background: var(--fclm-primary);
            border-radius: var(--fclm-radius);
            box-shadow: var(--fclm-shadow);
            flex-wrap: nowrap;
            margin-top: 10px;
        }

        .fclm-toolbar > .fclm-node-switcher,
        .fclm-toolbar > .fclm-divider { flex: 0 0 auto; }

        .fclm-shift-group {
            display: flex;
            align-items: center;
            gap: 6px;
            flex: 1 1 auto;
            min-width: 0;
        }

        .fclm-toolbar-right {
            display: flex;
            align-items: center;
            gap: 6px;
            flex: 0 0 auto;
            margin-left: auto;
        }

        .fclm-node-switcher {
            display: flex;
            align-items: center;
            gap: 4px;
            background: rgba(255,255,255,0.08);
            border-radius: 6px;
            padding: 3px;
            margin-right: 6px;
        }

        .fclm-node-btn {
            padding: 6px 14px;
            border: none;
            border-radius: 5px;
            font-size: 12px;
            font-weight: 700;
            letter-spacing: 0.5px;
            cursor: pointer;
            transition: var(--fclm-transition);
            background: transparent;
            color: rgba(255,255,255,0.5);
            font-family: 'Amazon Ember', Arial, sans-serif;
        }

        .fclm-node-btn:hover {
            background: rgba(255,255,255,0.1);
            color: rgba(255,255,255,0.8);
        }

        .fclm-node-btn.active {
            background: var(--fclm-accent);
            color: #000;
            box-shadow: 0 2px 6px rgba(255,153,0,0.3);
        }

        .fclm-divider {
            width: 1px;
            height: 28px;
            background: rgba(255,255,255,0.15);
            margin: 0 4px;
        }

        .fclm-shift-btn {
            display: inline-flex;
            align-items: center;
            justify-content: center;
            flex: 1 1 auto;
            min-width: 0;
            height: 32px;
            gap: 6px;
            padding: 0 12px;
            border: none;
            border-radius: 6px;
            font-size: 11.5px;
            font-weight: 600;
            cursor: pointer;
            transition: var(--fclm-transition);
            font-family: 'Amazon Ember', Arial, sans-serif;
            white-space: nowrap;
            position: relative;
            overflow: hidden;
        }

        .fclm-shift-btn::before {
            content: '';
            position: absolute;
            inset: 0;
            opacity: 0;
            background: rgba(255,255,255,0.15);
            transition: opacity 0.2s;
        }

        .fclm-shift-btn:hover::before { opacity: 1; }
        .fclm-shift-btn:active { transform: scale(0.97); }

        .fclm-shift-btn.day {
            background: var(--fclm-day-bg);
            color: #000;
            text-shadow: 0 1px 0 rgba(255,255,255,0.2);
        }

        .fclm-shift-btn.night {
            background: var(--fclm-night-bg);
            color: #fff;
            text-shadow: 0 1px 2px rgba(0,0,0,0.2);
        }

        .fclm-shift-btn.current-shift {
            box-shadow: 0 0 0 2px #fff, 0 0 0 4px var(--fclm-accent);
        }

        .fclm-shift-icon { font-size: 14px; line-height: 1; flex: 0 0 auto; }
        .fclm-shift-text { overflow: hidden; text-overflow: ellipsis; }

        .fclm-shift-status {
            display: inline-flex;
            align-items: center;
            height: 32px;
            box-sizing: border-box;
            font-size: 11px;
            font-weight: 600;
            padding: 0 10px;
            border-radius: 5px;
            background: rgba(255,255,255,0.08);
            color: rgba(255,255,255,0.75);
            white-space: nowrap;
            font-family: 'Amazon Ember', Arial, sans-serif;
        }

        .fclm-shift-status.off { color: #fbbf24; }

        .fclm-settings-btn,
        .fclm-toggle-btn {
            display: inline-flex;
            align-items: center;
            justify-content: center;
            height: 32px;
            box-sizing: border-box;
            border: 1px solid rgba(255,255,255,0.15);
            border-radius: 6px;
            background: rgba(255,255,255,0.05);
            color: rgba(255,255,255,0.6);
            cursor: pointer;
            transition: var(--fclm-transition);
            font-family: 'Amazon Ember', Arial, sans-serif;
        }

        .fclm-settings-btn { width: 32px; font-size: 16px; padding: 0; }

        .fclm-toggle-btn {
            gap: 6px;
            padding: 0 10px;
            font-size: 11px;
            font-weight: 600;
            white-space: nowrap;
        }

        .fclm-settings-btn:hover,
        .fclm-toggle-btn:hover {
            background: rgba(255,255,255,0.12);
            color: #fff;
            border-color: rgba(255,255,255,0.3);
        }

        .fclm-toggle-dot {
            width: 8px;
            height: 8px;
            border-radius: 50%;
            background: rgba(255,255,255,0.25);
            transition: var(--fclm-transition);
        }

        .fclm-toggle-btn.on { color: #fff; border-color: rgba(255,153,0,0.55); }
        .fclm-toggle-btn.on .fclm-toggle-dot {
            background: var(--fclm-accent);
            box-shadow: 0 0 6px rgba(255,153,0,0.7);
        }

        .fclm-config-overlay {
            display: none;
            position: fixed;
            inset: 0;
            background: rgba(0,0,0,0.5);
            backdrop-filter: blur(4px);
            z-index: 99998;
            animation: fclm-fadeIn 0.2s ease;
        }

        .fclm-config-overlay.visible {
            display: flex;
            align-items: center;
            justify-content: center;
        }

        .fclm-config-panel {
            background: #fff;
            border-radius: 12px;
            box-shadow: 0 20px 60px rgba(0,0,0,0.3);
            width: 380px;
            max-width: 92vw;
            overflow: hidden;
            animation: fclm-slideUp 0.3s ease;
        }

        .fclm-config-header {
            display: flex;
            align-items: center;
            justify-content: space-between;
            padding: 16px 20px;
            background: var(--fclm-primary);
            color: #fff;
        }

        .fclm-config-header h3 {
            margin: 0;
            font-size: 15px;
            font-weight: 700;
            font-family: 'Amazon Ember', Arial, sans-serif;
        }

        .fclm-config-close {
            background: none;
            border: none;
            color: rgba(255,255,255,0.6);
            font-size: 20px;
            cursor: pointer;
            padding: 0 4px;
            transition: color 0.2s;
        }

        .fclm-config-close:hover { color: #fff; }

        .fclm-config-body { padding: 20px; }
        .fclm-config-section { margin-bottom: 16px; }
        .fclm-config-section:last-child { margin-bottom: 0; }

        .fclm-config-label {
            display: flex;
            align-items: center;
            gap: 8px;
            font-size: 13px;
            font-weight: 700;
            color: var(--fclm-primary);
            margin-bottom: 10px;
            font-family: 'Amazon Ember', Arial, sans-serif;
        }

        .fclm-badge {
            display: inline-flex;
            align-items: center;
            gap: 4px;
            padding: 2px 8px;
            border-radius: 4px;
            font-size: 11px;
            font-weight: 700;
        }

        .fclm-badge.day-badge   { background: #fef3c7; color: #92400e; }
        .fclm-badge.night-badge { background: #e0e7ff; color: #3730a3; }

        .fclm-time-row {
            display: flex;
            align-items: center;
            gap: 8px;
            margin-bottom: 8px;
        }

        .fclm-time-label {
            font-size: 12px;
            color: #64748b;
            min-width: 40px;
            font-weight: 600;
        }

        .fclm-select {
            padding: 6px 10px;
            border: 1px solid #e2e8f0;
            border-radius: 6px;
            font-size: 13px;
            background: #f8fafc;
            color: #334155;
            cursor: pointer;
            transition: border-color 0.2s;
            font-family: 'Amazon Ember', Arial, sans-serif;
        }

        .fclm-select:focus {
            outline: none;
            border-color: var(--fclm-accent);
            box-shadow: 0 0 0 3px rgba(255,153,0,0.15);
        }

        .fclm-config-divider { height: 1px; background: #e2e8f0; margin: 16px 0; }
        .fclm-config-options { display: flex; flex-direction: column; gap: 8px; }

        .fclm-config-hint {
            font-size: 11px;
            color: #94a3b8;
            font-family: 'Amazon Ember', Arial, sans-serif;
        }

        .fclm-checkbox-label {
            display: flex;
            align-items: center;
            gap: 8px;
            font-size: 12.5px;
            color: #475569;
            cursor: pointer;
            font-family: 'Amazon Ember', Arial, sans-serif;
        }

        .fclm-checkbox-label input[type="checkbox"] {
            accent-color: var(--fclm-accent);
            width: 16px;
            height: 16px;
        }

        .fclm-config-footer { display: flex; gap: 8px; padding: 0 20px 20px; }

        .fclm-btn {
            flex: 1;
            padding: 9px 16px;
            border: none;
            border-radius: 6px;
            font-size: 13px;
            font-weight: 600;
            cursor: pointer;
            transition: var(--fclm-transition);
            font-family: 'Amazon Ember', Arial, sans-serif;
        }

        .fclm-btn-primary { background: var(--fclm-accent); color: #000; }
        .fclm-btn-primary:hover { background: var(--fclm-accent-hover); box-shadow: 0 2px 8px rgba(255,153,0,0.3); }
        .fclm-btn-secondary { background: #f1f5f9; color: #475569; }
        .fclm-btn-secondary:hover { background: #e2e8f0; }

        .fclm-toast {
            position: fixed;
            bottom: 20px;
            right: 20px;
            padding: 12px 20px;
            border-radius: 8px;
            font-size: 13px;
            font-weight: 600;
            color: #fff;
            z-index: 99999;
            transform: translateY(80px);
            opacity: 0;
            transition: all 0.35s cubic-bezier(0.4, 0, 0.2, 1);
            font-family: 'Amazon Ember', Arial, sans-serif;
            box-shadow: 0 4px 20px rgba(0,0,0,0.2);
        }

        .fclm-toast.show { transform: translateY(0); opacity: 1; }
        .fclm-toast.success { background: var(--fclm-success); }
        .fclm-toast.info    { background: var(--fclm-night); }
        .fclm-toast.warn    { background: #f59e0b; color: #000; }

        @keyframes fclm-fadeIn  { from { opacity: 0; } to { opacity: 1; } }
        @keyframes fclm-slideUp { from { transform: translateY(20px); opacity: 0; } to { transform: translateY(0); opacity: 1; } }
    `;

    // ─────────────────────────────────────────────
    //  UTILIDADES
    // ─────────────────────────────────────────────

    function injectStyles(css) {
        if (document.getElementById('fclm-intradays-styles')) return;
        const style = document.createElement('style');
        style.id = 'fclm-intradays-styles';
        style.textContent = css;
        (document.head || document.documentElement).appendChild(style);
    }

    function getActiveNode() {
        const params = new URLSearchParams(window.location.search);
        return params.get('warehouseId') || '';
    }

    /**
     * Navegación inteligente: reemplaza SOLO warehouseId en la URL actual,
     * conservando path y todos los demás query params.
     */
    function buildNodeSwitchUrl(targetNodeId) {
        const url = new URL(window.location.href);
        url.searchParams.set('warehouseId', targetNodeId);
        return url.toString();
    }

    // ── Configuración de horarios ──

    /**
     * Migración única: si los horarios guardados son de una versión anterior
     * (defaults viejos 06:30/17:15/18:30/05:00), se borran para usar los nuevos.
     */
    function migrateConfig() {
        if (localStorage.getItem(CONFIG_SCHEMA_KEY) !== CONFIG_SCHEMA) {
            clearShiftConfig();
            localStorage.setItem(CONFIG_SCHEMA_KEY, CONFIG_SCHEMA);
            console.log('[FCLM Intradays] Config migrated to schema ' + CONFIG_SCHEMA + ' (new defaults).');
        }
    }

    function loadShiftConfig() {
        const config = {};
        for (const [key, def] of Object.entries(DEFAULTS)) {
            const stored = localStorage.getItem(key);
            const parsed = stored !== null ? parseInt(stored, 10) : NaN;
            config[key] = isNaN(parsed) ? def : parsed;
        }
        return config;
    }

    function saveShiftConfig(config) {
        for (const [key, val] of Object.entries(config)) {
            localStorage.setItem(key, val);
        }
    }

    function clearShiftConfig() {
        for (const key of Object.keys(DEFAULTS)) {
            localStorage.removeItem(key);
        }
    }

    // ── Opciones del reporte (checkboxes) ──

    function loadOptions() {
        var opts = {};
        Object.keys(OPTION_FIELDS).forEach(function(k) {
            opts[k] = localStorage.getItem(OPTION_FIELDS[k].storageKey) === 'true';
        });
        return opts;
    }

    function saveOptions(opts) {
        Object.keys(OPTION_FIELDS).forEach(function(k) {
            localStorage.setItem(OPTION_FIELDS[k].storageKey, opts[k] ? 'true' : 'false');
        });
    }

    function clearOptions() {
        Object.keys(OPTION_FIELDS).forEach(function(k) {
            localStorage.removeItem(OPTION_FIELDS[k].storageKey);
        });
    }

    /**
     * Marca en el formulario de FCLM los checkboxes habilitados en el panel.
     * Solo MARCA (no desmarca) para no pisar lo que elegiste a mano en la página.
     * Regresa la lista de campos que no se encontraron en la página.
     */
    function applyReportOptions(opts) {
        var missing = [];
        Object.keys(OPTION_FIELDS).forEach(function(k) {
            if (!opts[k]) return;
            var fieldName = OPTION_FIELDS[k].field;
            var el = document.querySelector(
                'input[type="checkbox"]#' + fieldName + ', input[type="checkbox"][name="' + fieldName + '"]'
            );
            if (!el) {
                missing.push(fieldName);
                return;
            }
            if (!el.checked) {
                el.checked = true;
                el.dispatchEvent(new Event('change', { bubbles: true }));
            }
        });
        if (missing.length) {
            console.warn('[FCLM Intradays] Campos no encontrados en esta página:', missing.join(', '));
        }
        return missing;
    }

    // ── Tiempo ──

    function generateHourOptions() {
        return Array.from({ length: 24 }, (_, i) =>
            '<option value="' + i + '">' + String(i).padStart(2, '0') + '</option>'
        ).join('');
    }

    function generateMinuteOptions() {
        return ['00', '15', '30', '45']
            .map(function(label, i) { return '<option value="' + i + '">' + label + '</option>'; })
            .join('');
    }

    function formatDate(date) {
        var dd = String(date.getDate()).padStart(2, '0');
        var mm = String(date.getMonth() + 1).padStart(2, '0');
        var yyyy = date.getFullYear();
        return yyyy + '/' + mm + '/' + dd;
    }

    /** Convierte hora + índice de minuto (0..3) a minutos desde medianoche. */
    function toMinutes(hour, minuteIndex) {
        return hour * 60 + minuteIndex * 15;
    }

    /** Formato 24 h: HH:MM */
    function formatTime(hour, minuteIndex) {
        return String(hour).padStart(2, '0') + ':' + String(minuteIndex * 15).padStart(2, '0');
    }

    /** ¿cur está en [start, end)? Soporta rangos que cruzan medianoche. */
    function inRange(cur, start, end) {
        if (start <= end) return cur >= start && cur < end;
        return cur >= start || cur < end;
    }

    function nightCrossesMidnight(config) {
        return toMinutes(config.ns_start_hour, config.ns_start_minute) >
               toMinutes(config.ns_end_hour, config.ns_end_minute);
    }

    /**
     * Turno en curso según hora Y minutos.
     *  - Day:   dsStart <= ahora < dsEnd                    → 'ds-today'
     *  - Night: ahora >= nsStart                            → 'ns-today'
     *           ahora <  nsEnd (después de medianoche)      → 'ns-yesterday'
     *  - Hueco entre turnos (ej. 05:30–07:00)               → null (fuera de turno)
     */
    function getCurrentShiftId(config) {
        var now = new Date();
        var cur = now.getHours() * 60 + now.getMinutes();

        var dsS = toMinutes(config.ds_start_hour, config.ds_start_minute);
        var dsE = toMinutes(config.ds_end_hour, config.ds_end_minute);
        var nsS = toMinutes(config.ns_start_hour, config.ns_start_minute);
        var nsE = toMinutes(config.ns_end_hour, config.ns_end_minute);

        if (inRange(cur, dsS, dsE)) return 'ds-today';

        if (nsS > nsE) {
            if (cur >= nsS) return 'ns-today';
            if (cur < nsE) return 'ns-yesterday';
        } else if (inRange(cur, nsS, nsE)) {
            return 'ns-today';
        }
        return null;
    }

    /**
     * Definición de los 4 turnos, calculada al momento (fecha y config frescas).
     */
    function buildShifts(config) {
        var today = new Date();
        var yesterday = new Date(today);
        yesterday.setDate(today.getDate() - 1);
        var tomorrow = new Date(today);
        tomorrow.setDate(today.getDate() + 1);

        var t = formatDate(today);
        var y = formatDate(yesterday);
        var tm = formatDate(tomorrow);
        var crosses = nightCrossesMidnight(config);

        return [
            { id: 'ds-yesterday', label: 'Day Yesterday',   icon: '\u2600\uFE0F',   cls: 'day',
              sd: y, ed: y,
              sh: config.ds_start_hour, sm: config.ds_start_minute, eh: config.ds_end_hour, em: config.ds_end_minute },
            { id: 'ns-yesterday', label: 'Night Yesterday', icon: '\uD83C\uDF19', cls: 'night',
              sd: y, ed: crosses ? t : y,
              sh: config.ns_start_hour, sm: config.ns_start_minute, eh: config.ns_end_hour, em: config.ns_end_minute },
            { id: 'ds-today',     label: 'Day Today',       icon: '\u2600\uFE0F',   cls: 'day',
              sd: t, ed: t,
              sh: config.ds_start_hour, sm: config.ds_start_minute, eh: config.ds_end_hour, em: config.ds_end_minute },
            { id: 'ns-today',     label: 'Night Today',     icon: '\uD83C\uDF19', cls: 'night',
              sd: t, ed: crosses ? tm : t,
              sh: config.ns_start_hour, sm: config.ns_start_minute, eh: config.ns_end_hour, em: config.ns_end_minute }
        ];
    }

    function showToast(message, type, duration) {
        type = type || 'success';
        duration = duration || 2500;
        var toast = document.getElementById('fclm-toast');
        if (!toast) {
            toast = document.createElement('div');
            toast.id = 'fclm-toast';
            toast.className = 'fclm-toast';
            document.body.appendChild(toast);
        }
        toast.textContent = message;
        toast.className = 'fclm-toast ' + type;
        void toast.offsetWidth;
        toast.classList.add('show');
        clearTimeout(toast._timeout);
        toast._timeout = setTimeout(function() { toast.classList.remove('show'); }, duration);
    }

    function createSafeButton(className, innerHTML, onClick) {
        var btn = document.createElement('button');
        btn.type = 'button';
        btn.className = className;
        btn.innerHTML = innerHTML;
        btn.addEventListener('click', function (e) {
            e.preventDefault();
            e.stopPropagation();
            onClick(e);
        });
        return btn;
    }

    // ─────────────────────────────────────────────
    //  Sanitizar campos booleanos
    // ─────────────────────────────────────────────

    function sanitizeBooleanFields() {
        var booleanFields = ['privateView'];
        booleanFields.forEach(function(fieldName) {
            var el = document.getElementById(fieldName);
            if (!el) {
                var byName = document.getElementsByName(fieldName);
                if (byName.length > 0) el = byName[0];
            }
            if (!el) return;

            if (el.type === 'checkbox') {
                var form = el.closest('form');
                if (form) {
                    var getHidden = function() {
                        var h = form.querySelector('input[type="hidden"][name="' + fieldName + '"]');
                        if (!h) {
                            h = document.createElement('input');
                            h.type = 'hidden';
                            h.name = fieldName;
                            h.value = 'false';
                            el.parentNode.insertBefore(h, el);
                        }
                        return h;
                    };

                    // Registrar el listener UNA sola vez por checkbox
                    if (!el.dataset.fclmSanitized) {
                        el.dataset.fclmSanitized = '1';
                        el.addEventListener('change', function() {
                            getHidden().value = el.checked ? 'true' : 'false';
                        });
                    }
                    getHidden().value = el.checked ? 'true' : 'false';
                }
            } else if (el.type === 'hidden' || el.type === 'text') {
                if (el.value === '' || el.value === null || el.value === undefined) {
                    el.value = 'false';
                }
            }
        });

        var forms = document.querySelectorAll('form');
        forms.forEach(function(form) {
            // Registrar el guard de submit UNA sola vez por formulario
            if (form.dataset.fclmSubmitGuard) return;
            form.dataset.fclmSubmitGuard = '1';
            form.addEventListener('submit', function() {
                booleanFields.forEach(function(fieldName) {
                    var inputs = form.querySelectorAll('[name="' + fieldName + '"]');
                    inputs.forEach(function(input) {
                        if (input.value === '' || input.value === null) {
                            input.value = 'false';
                        }
                    });
                });
            }, true);
        });
    }

    // ─────────────────────────────────────────────
    //  FUNCIONES DE INTRADAY
    // ─────────────────────────────────────────────

    /**
     * Llena el formulario con el turno indicado y aplica las opciones del panel.
     * Regresa { ok: boolean, missing: string[] }.
     */
    function applyIntraday(shift) {
        try {
            var spanTypes = document.getElementsByName('spanType');
            if (spanTypes.length > 0) {
                spanTypes[spanTypes.length - 1].checked = true;
            }

            sanitizeBooleanFields();

            var fields = { startDateIntraday: shift.sd, endDateIntraday: shift.ed };
            for (var id in fields) {
                var el = document.getElementById(id);
                if (el) el.value = fields[id];
            }

            var selects = {
                startHourIntraday: shift.sh,
                startMinuteIntraday: shift.sm,
                endHourIntraday: shift.eh,
                endMinuteIntraday: shift.em
            };
            for (var selId in selects) {
                var selEl = document.getElementById(selId);
                if (selEl) selEl.selectedIndex = selects[selId];
            }

            var missing = applyReportOptions(loadOptions());
            return { ok: true, missing: missing };
        } catch (err) {
            console.error('[FCLM Intradays] Error applying intraday:', err);
            return { ok: false, missing: [] };
        }
    }

    // ─────────────────────────────────────────────
    //  NODE SWITCHER REUTILIZABLE
    // ─────────────────────────────────────────────

    function buildNodeSwitcher() {
        var activeNode = getActiveNode();
        var nodeSwitcher = document.createElement('div');
        nodeSwitcher.className = 'fclm-node-switcher';

        NODES.forEach(function(node) {
            var isActive = activeNode.toUpperCase() === node.id;
            var btn = createSafeButton(
                'fclm-node-btn' + (isActive ? ' active' : ''),
                node.label,
                function() {
                    if (!isActive) {
                        showToast('Cambiando a ' + node.label + '...', 'info');
                        setTimeout(function() {
                            window.location.href = buildNodeSwitchUrl(node.id);
                        }, 400);
                    }
                }
            );
            btn.title = 'Cambiar a ' + node.label;
            nodeSwitcher.appendChild(btn);
        });

        return nodeSwitcher;
    }

    // ─────────────────────────────────────────────
    //  CONSTRUCCIÓN DE LA UI
    // ─────────────────────────────────────────────

    function createDivider() {
        var div = document.createElement('div');
        div.className = 'fclm-divider';
        return div;
    }

    // ── Banner flotante: posición, visibilidad y arrastre ──

    function isBannerVisible() {
        return localStorage.getItem(BANNER_VISIBLE_KEY) !== 'false';
    }

    function loadBannerPos() {
        try {
            var p = JSON.parse(localStorage.getItem(BANNER_POS_KEY));
            if (p && typeof p.x === 'number' && typeof p.y === 'number') return p;
        } catch (e) { /* valor corrupto → default */ }
        return null;
    }

    function saveBannerPos(x, y) {
        localStorage.setItem(BANNER_POS_KEY, JSON.stringify({ x: Math.round(x), y: Math.round(y) }));
    }

    /** Coloca el banner en (x, y) sin dejar que se salga de la ventana. */
    function placeBanner(banner, x, y) {
        var maxX = Math.max(4, window.innerWidth  - banner.offsetWidth  - 4);
        var maxY = Math.max(4, window.innerHeight - banner.offsetHeight - 4);
        x = Math.min(Math.max(4, x), maxX);
        y = Math.min(Math.max(4, y), maxY);
        banner.style.left = x + 'px';
        banner.style.top  = y + 'px';
        return { x: x, y: y };
    }

    function restoreBannerPos(banner) {
        var p = loadBannerPos() || BANNER_DEFAULT_POS;
        placeBanner(banner, p.x, p.y);
    }

    function setBannerVisible(visible) {
        localStorage.setItem(BANNER_VISIBLE_KEY, visible ? 'true' : 'false');
        var banner = document.getElementById('fclm-top-banner');
        if (banner) {
            banner.classList.toggle('fclm-hidden', !visible);
            if (visible) restoreBannerPos(banner);
        }
        updateBannerToggleBtn();
    }

    function updateBannerToggleBtn() {
        var btn = document.getElementById('fclm-banner-toggle');
        if (!btn) return;
        var on = isBannerVisible();
        btn.classList.toggle('on', on);
        btn.setAttribute('aria-pressed', on ? 'true' : 'false');
        btn.title = on ? 'Ocultar banner flotante de nodo' : 'Mostrar banner flotante de nodo';
    }

    /** Arrastre con pointer events desde el asa (no interfiere con los botones TLC1/QYY7). */
    function makeDraggable(banner, handle) {
        var startX = 0, startY = 0, origX = 0, origY = 0;
        var dragging = false, moved = false;

        handle.addEventListener('pointerdown', function(e) {
            if (e.button !== 0) return;
            e.preventDefault();
            var rect = banner.getBoundingClientRect();
            startX = e.clientX; startY = e.clientY;
            origX = rect.left;  origY = rect.top;
            dragging = true; moved = false;
            try { handle.setPointerCapture(e.pointerId); } catch (_) {}
            banner.classList.add('dragging');
        });

        handle.addEventListener('pointermove', function(e) {
            if (!dragging) return;
            var dx = e.clientX - startX, dy = e.clientY - startY;
            if (!moved && Math.abs(dx) + Math.abs(dy) < 3) return;
            moved = true;
            placeBanner(banner, origX + dx, origY + dy);
        });

        function endDrag(e) {
            if (!dragging) return;
            dragging = false;
            banner.classList.remove('dragging');
            try { handle.releasePointerCapture(e.pointerId); } catch (_) {}
            if (moved) {
                var r = banner.getBoundingClientRect();
                saveBannerPos(r.left, r.top);
            }
        }
        handle.addEventListener('pointerup', endDrag);
        handle.addEventListener('pointercancel', endDrag);

        handle.addEventListener('dblclick', function(e) {
            e.preventDefault();
            localStorage.removeItem(BANNER_POS_KEY);
            placeBanner(banner, BANNER_DEFAULT_POS.x, BANNER_DEFAULT_POS.y);
            showToast('Banner regresado a su posici\u00F3n original', 'info');
        });
    }

    /** Banner flotante: asa de arrastre + node switcher. */
    function buildTopBanner() {
        var banner = document.createElement('div');
        banner.className = 'fclm-top-banner' + (isBannerVisible() ? '' : ' fclm-hidden');
        banner.id = 'fclm-top-banner';

        var handle = document.createElement('div');
        handle.className = 'fclm-drag-handle';
        handle.title = 'Arrastra para mover \u00B7 doble clic para regresar a la posici\u00F3n original';

        var grip = document.createElement('span');
        grip.className = 'fclm-drag-grip';
        grip.textContent = '\u283F';
        handle.appendChild(grip);

        var label = document.createElement('span');
        label.className = 'fclm-banner-label';
        label.textContent = 'Node';
        handle.appendChild(label);

        banner.appendChild(handle);
        banner.appendChild(buildNodeSwitcher());
        makeDraggable(banner, handle);
        return banner;
    }

    /**
     * Refresca resaltado del turno actual, indicador "Ahora" y tooltips
     * de los botones. Se llama al montar, al guardar/resetear y cada minuto.
     */
    function refreshToolbarState() {
        var toolbar = document.getElementById('fclm-intraday-toolbar');
        if (!toolbar) return;

        var config = loadShiftConfig();
        var shifts = buildShifts(config);
        var currentId = getCurrentShiftId(config);
        var currentShift = null;

        shifts.forEach(function(shift) {
            var btn = document.getElementById('fclm-' + shift.id);
            if (!btn) return;
            var isCurrent = shift.id === currentId;
            btn.classList.toggle('current-shift', isCurrent);
            btn.title = shift.sd + ' ' + formatTime(shift.sh, shift.sm) +
                        '  \u2192  ' + shift.ed + ' ' + formatTime(shift.eh, shift.em) +
                        (isCurrent ? '  (turno actual)' : '');
            if (isCurrent) currentShift = shift;
        });

        var status = document.getElementById('fclm-shift-status');
        if (status) {
            // Compacto para que todo quepa en una línea; el detalle va en el tooltip
            if (currentShift) {
                status.textContent = 'Ahora ' + currentShift.icon;
                status.title = 'Turno actual: ' + currentShift.label + ' (' +
                    formatTime(currentShift.sh, currentShift.sm) + '\u2013' +
                    formatTime(currentShift.eh, currentShift.em) + ')';
                status.className = 'fclm-shift-status';
            } else {
                status.textContent = 'Fuera de turno';
                status.title = 'Entre turnos: no hay Day ni Night en curso';
                status.className = 'fclm-shift-status off';
            }
        }
    }

    function buildToolbar() {
        var toolbar = document.createElement('div');
        toolbar.className = 'fclm-toolbar';
        toolbar.id = 'fclm-intraday-toolbar';

        toolbar.appendChild(buildNodeSwitcher());
        toolbar.appendChild(createDivider());

        var shiftGroup = document.createElement('div');
        shiftGroup.className = 'fclm-shift-group';

        buildShifts(loadShiftConfig()).forEach(function(shift) {
            var btn = createSafeButton(
                'fclm-shift-btn ' + shift.cls,
                '<span class="fclm-shift-icon">' + shift.icon + '</span>' +
                '<span class="fclm-shift-text">' + shift.label + '</span>',
                function() {
                    // Fecha y horarios frescos al momento del clic
                    var fresh = buildShifts(loadShiftConfig()).filter(function(s) {
                        return s.id === shift.id;
                    })[0];
                    var result = applyIntraday(fresh);
                    if (!result.ok) {
                        showToast('Error al aplicar intraday', 'warn');
                    } else if (result.missing.length) {
                        showToast(fresh.label + ' aplicado \u2713 — no encontr\u00E9: ' + result.missing.join(', '), 'warn', 4000);
                    } else {
                        showToast(fresh.label + ' aplicado \u2713', 'success');
                    }
                }
            );
            btn.id = 'fclm-' + shift.id;
            shiftGroup.appendChild(btn);
        });

        toolbar.appendChild(shiftGroup);
        toolbar.appendChild(createDivider());

        var right = document.createElement('div');
        right.className = 'fclm-toolbar-right';

        var status = document.createElement('span');
        status.id = 'fclm-shift-status';
        status.className = 'fclm-shift-status';
        right.appendChild(status);

        var bannerBtn = createSafeButton(
            'fclm-toggle-btn',
            '<span class="fclm-toggle-dot"></span>Banner',
            function() {
                var next = !isBannerVisible();
                setBannerVisible(next);
                showToast(next ? 'Banner flotante visible' : 'Banner flotante oculto', 'info');
            }
        );
        bannerBtn.id = 'fclm-banner-toggle';
        right.appendChild(bannerBtn);

        var settingsBtn = createSafeButton(
            'fclm-settings-btn',
            '\u2699',
            function() { toggleConfigPanel(true); }
        );
        settingsBtn.title = 'Configurar horarios de turnos';
        right.appendChild(settingsBtn);

        toolbar.appendChild(right);

        return toolbar;
    }

    function buildConfigPanel() {
        var overlay = document.createElement('div');
        overlay.className = 'fclm-config-overlay';
        overlay.id = 'fclm-config-overlay';

        overlay.addEventListener('click', function(e) {
            if (e.target === overlay) {
                e.stopPropagation();
                toggleConfigPanel(false);
            }
        });

        var hourOpts = generateHourOptions();
        var minOpts = generateMinuteOptions();

        overlay.innerHTML =
        '<div class="fclm-config-panel">' +
            '<div class="fclm-config-header">' +
                '<h3>\u2699 Shift Configuration</h3>' +
                '<button type="button" class="fclm-config-close" id="fclm-config-close">&times;</button>' +
            '</div>' +
            '<div class="fclm-config-body">' +
                '<div class="fclm-config-section">' +
                    '<div class="fclm-config-label">' +
                        '<span class="fclm-badge day-badge">\u2600\uFE0F Day Shift</span>' +
                    '</div>' +
                    '<div class="fclm-time-row">' +
                        '<span class="fclm-time-label">Start</span>' +
                        '<select class="fclm-select" id="cfg-ds-start-h">' + hourOpts + '</select>' +
                        '<span>:</span>' +
                        '<select class="fclm-select" id="cfg-ds-start-m">' + minOpts + '</select>' +
                    '</div>' +
                    '<div class="fclm-time-row">' +
                        '<span class="fclm-time-label">End</span>' +
                        '<select class="fclm-select" id="cfg-ds-end-h">' + hourOpts + '</select>' +
                        '<span>:</span>' +
                        '<select class="fclm-select" id="cfg-ds-end-m">' + minOpts + '</select>' +
                    '</div>' +
                '</div>' +
                '<div class="fclm-config-divider"></div>' +
                '<div class="fclm-config-section">' +
                    '<div class="fclm-config-label">' +
                        '<span class="fclm-badge night-badge">\uD83C\uDF19 Night Shift</span>' +
                    '</div>' +
                    '<div class="fclm-time-row">' +
                        '<span class="fclm-time-label">Start</span>' +
                        '<select class="fclm-select" id="cfg-ns-start-h">' + hourOpts + '</select>' +
                        '<span>:</span>' +
                        '<select class="fclm-select" id="cfg-ns-start-m">' + minOpts + '</select>' +
                    '</div>' +
                    '<div class="fclm-time-row">' +
                        '<span class="fclm-time-label">End</span>' +
                        '<select class="fclm-select" id="cfg-ns-end-h">' + hourOpts + '</select>' +
                        '<span>:</span>' +
                        '<select class="fclm-select" id="cfg-ns-end-m">' + minOpts + '</select>' +
                    '</div>' +
                '</div>' +
                '<div class="fclm-config-divider"></div>' +
                '<div class="fclm-config-options">' +
                    '<label class="fclm-checkbox-label">' +
                        '<input type="checkbox" id="cfg-adjust-plan" />' +
                        'Adjust for intradays' +
                    '</label>' +
                    '<label class="fclm-checkbox-label">' +
                        '<input type="checkbox" id="cfg-hide-empty" />' +
                        'Hide empty lines' +
                    '</label>' +
                    '<div class="fclm-config-hint">Se marcan en el formulario al dar clic en un turno.</div>' +
                '</div>' +
            '</div>' +
            '<div class="fclm-config-footer">' +
                '<button type="button" class="fclm-btn fclm-btn-secondary" id="fclm-config-clear">Reset Defaults</button>' +
                '<button type="button" class="fclm-btn fclm-btn-primary" id="fclm-config-save">Save</button>' +
            '</div>' +
        '</div>';

        return overlay;
    }

    function fillConfigPanel(config, opts) {
        document.getElementById('cfg-ds-start-h').value = config.ds_start_hour;
        document.getElementById('cfg-ds-start-m').value = config.ds_start_minute;
        document.getElementById('cfg-ds-end-h').value = config.ds_end_hour;
        document.getElementById('cfg-ds-end-m').value = config.ds_end_minute;
        document.getElementById('cfg-ns-start-h').value = config.ns_start_hour;
        document.getElementById('cfg-ns-start-m').value = config.ns_start_minute;
        document.getElementById('cfg-ns-end-h').value = config.ns_end_hour;
        document.getElementById('cfg-ns-end-m').value = config.ns_end_minute;
        document.getElementById('cfg-adjust-plan').checked = !!opts.adjustPlan;
        document.getElementById('cfg-hide-empty').checked = !!opts.hideEmpty;
    }

    function toggleConfigPanel(show) {
        var overlay = document.getElementById('fclm-config-overlay');
        if (!overlay) return;

        if (show) {
            fillConfigPanel(loadShiftConfig(), loadOptions());
            overlay.classList.add('visible');
        } else {
            overlay.classList.remove('visible');
        }
    }

    function protectConfigSelects() {
        var overlay = document.getElementById('fclm-config-overlay');
        if (!overlay) return;

        overlay.querySelectorAll('select.fclm-select').forEach(function(sel) {
            sel.addEventListener('change', function(e) { e.stopPropagation(); });
            sel.addEventListener('click', function(e) { e.stopPropagation(); });
            sel.addEventListener('mousedown', function(e) { e.stopPropagation(); });
        });

        overlay.querySelectorAll('input[type="checkbox"]').forEach(function(cb) {
            cb.addEventListener('change', function(e) { e.stopPropagation(); });
            cb.addEventListener('click', function(e) { e.stopPropagation(); });
        });
    }

    function setupConfigEvents() {
        var closeBtn = document.getElementById('fclm-config-close');
        if (closeBtn) {
            closeBtn.addEventListener('click', function(e) {
                e.preventDefault();
                e.stopPropagation();
                toggleConfigPanel(false);
            });
        }

        var saveBtn = document.getElementById('fclm-config-save');
        if (saveBtn) {
            saveBtn.addEventListener('click', function(e) {
                e.preventDefault();
                e.stopPropagation();
                var newConfig = {
                    ds_start_hour:   parseInt(document.getElementById('cfg-ds-start-h').value, 10),
                    ds_start_minute: parseInt(document.getElementById('cfg-ds-start-m').value, 10),
                    ds_end_hour:     parseInt(document.getElementById('cfg-ds-end-h').value, 10),
                    ds_end_minute:   parseInt(document.getElementById('cfg-ds-end-m').value, 10),
                    ns_start_hour:   parseInt(document.getElementById('cfg-ns-start-h').value, 10),
                    ns_start_minute: parseInt(document.getElementById('cfg-ns-start-m').value, 10),
                    ns_end_hour:     parseInt(document.getElementById('cfg-ns-end-h').value, 10),
                    ns_end_minute:   parseInt(document.getElementById('cfg-ns-end-m').value, 10)
                };
                saveShiftConfig(newConfig);
                saveOptions({
                    adjustPlan: document.getElementById('cfg-adjust-plan').checked,
                    hideEmpty:  document.getElementById('cfg-hide-empty').checked
                });
                toggleConfigPanel(false);
                refreshToolbarState();
                showToast('Configuration saved \u2713', 'success');
            });
        }

        var clearBtn = document.getElementById('fclm-config-clear');
        if (clearBtn) {
            clearBtn.addEventListener('click', function(e) {
                e.preventDefault();
                e.stopPropagation();
                clearShiftConfig();
                clearOptions();
                fillConfigPanel(DEFAULTS, { adjustPlan: false, hideEmpty: false });
                refreshToolbarState();
                showToast('Defaults restored \u2713', 'info');
            });
        }
    }

    // ─────────────────────────────────────────────
    //  INICIALIZACIÓN
    // ─────────────────────────────────────────────

    function init() {
        migrateConfig();
        injectStyles(STYLES);

        // ── Banner flotante — visible en TODAS las páginas ──
        var bannerInterval = setInterval(function() {
            if (document.body && !document.getElementById('fclm-top-banner')) {
                clearInterval(bannerInterval);
                var banner = buildTopBanner();
                document.body.appendChild(banner);
                if (isBannerVisible()) restoreBannerPos(banner);

                // Si la ventana cambia de tamaño, mantener el banner dentro de pantalla
                window.addEventListener('resize', function() {
                    if (!isBannerVisible()) return;
                    var r = banner.getBoundingClientRect();
                    placeBanner(banner, r.left, r.top);
                });
                console.log('[FCLM Intradays] Top banner mounted.');
            }
        }, 100);

        // ── Toolbar completo — solo en páginas de reportes ──
        var MAX_RETRIES = 100;
        var retries = 0;

        var interval = setInterval(function() {
            retries++;

            if (retries > MAX_RETRIES) {
                clearInterval(interval);
                console.warn('[FCLM Intradays] Timeout: report elements not found (banner still active).');
                return;
            }

            var submitRow = document.getElementsByClassName('cp-submit-row')[0];
            var hasTable = document.getElementsByTagName('table')[0];

            if (!submitRow || !hasTable) return;
            if (document.getElementById('fclm-intraday-toolbar')) return;

            clearInterval(interval);

            try {
                var disclaimer = document.getElementsByClassName('disclaimer')[0];
                if (disclaimer) disclaimer.style.display = 'none';

                var legacyLink = document.getElementsByClassName('legacy-link')[0];
                if (legacyLink) legacyLink.remove();

                sanitizeBooleanFields();

                var toolbar = buildToolbar();
                submitRow.appendChild(toolbar);

                var configPanel = buildConfigPanel();
                document.body.appendChild(configPanel);

                setupConfigEvents();
                protectConfigSelects();

                refreshToolbarState();
                updateBannerToggleBtn();
                setInterval(refreshToolbarState, 60 * 1000);

                console.log('[FCLM Intradays] v3.9 toolbar initialized.');
            } catch (err) {
                console.error('[FCLM Intradays] Init error:', err);
            }
        }, 100);
    }

    init();

})();
