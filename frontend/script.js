/* ==========================================================================
   Inversión Abierta · SSI Extractor (MEF) — Lógica Frontend (Vanilla JS)
   ========================================================================== */

(() => {
  "use strict";

  // Si abres con Live Server (5500) o como archivo local, apunta al backend FastAPI (8000).
  // En producción (AWS Amplify + EC2), puedes definir window.SSI_API_BASE antes de este script.
  const API_BASE =
    window.SSI_API_BASE ||
    localStorage.getItem("ssi_api_base") ||
    (window.location.port === "5500" || window.location.protocol === "file:"
      ? "http://127.0.0.1:8000"
      : "");

  // 192 CUIs reales extraídos de proyectos_actualizados.xlsx
  const REAL_192_CUIS = [
    "2558786", "2559071", "2435333", "2558584", "2558582", "2558585", "2001621", "2650022",
    "2532678", "2532763", "2542271", "2545188", "2539202", "2542639", "2446345", "2503297",
    "2496772", "2503389", "2505813", "2499925", "2501225", "2501395", "2501291", "2505100",
    "2498426", "2498739", "2499886", "2497405", "2497426", "2497573", "2497906", "2500094",
    "2506324", "2501802", "2509655", "2501721", "2501657", "2499818", "2505954", "2506092",
    "2527677", "2529233", "2529418", "2524692", "2525796", "2506112", "2508708", "2515100",
    "2555698", "2514822", "2521484", "2521997", "2511840", "2514708", "2524317", "2510795",
    "2537950", "2520459", "2524730", "2514628", "2509868", "2513671", "2517877", "2572478",
    "2515287", "2321591", "2386533", "2386577", "2502968", "2502647", "2502864", "2483109",
    "2511978", "2502615", "2386498", "2362485", "2502755", "2512142", "2512573", "2427546",
    "2522289", "2428577", "2428652", "2428669", "2428687", "2428726", "2428729", "2428736",
    "2513024", "2513466", "2513467", "2513468", "2513471", "2428578", "2428581", "2428584",
    "2428585", "2428588", "2428627", "2428635", "2428716", "2513470", "2513474", "2513475",
    "2428686", "2428689", "2428747", "2428765", "2509290", "2513476", "2514106", "2515005",
    "2515636", "2428628", "2428651", "2513465", "2428725", "2515563", "2503358", "2503622",
    "2502993", "2503125", "2503176", "2503066", "2503213", "2502892", "2503195", "2503076",
    "2503626", "2503124", "2502653", "2503222", "2503086", "2509643", "2509474", "2508148",
    "2514692", "2514793", "2524218", "2524156", "2510162", "2537876", "2518952", "2520180",
    "2524447", "2514159", "2524311", "2524387", "2511533", "2513577", "2515140", "2643849",
    "2503352", "2503220", "2503615", "2503451", "2503217", "2503208", "2428685", "2503624",
    "2503752", "2503356", "2503218", "2503353", "2502300", "2503757", "2503006", "2502654",
    "2502990", "2503010", "2502989", "2502861", "2502855", "2513473", "2502652", "2327041",
    "2349398", "2503013", "2561743", "2562866", "2568882", "2595209", "2615816", "2637859",
    "2639851", "2653145", "2664145", "2676726", "2428658", "2464103", "2597478", "2000270"
  ];

  const SAMPLE_3_CUIS = ["2192834", "2451029", "2504118"];

  // Catálogo modular de las 8 secciones del SSI (48 campos)
  const SSI_SECTIONS = [
    {
      id: "general",
      title: "Datos Generales",
      source: "Banco de Inversiones · Invierte.pe",
      fields: [
        { key: "cui", name: "Código Único (CUI)", desc: "Identificador único asignado en Invierte.pe" },
        { key: "codigo_snip", name: "Código SNIP", desc: "Código histórico del anterior SNIP si aplica" },
        { key: "nombre_inversion", name: "Nombre de la Inversión", desc: "Denominación oficial del proyecto o IOARR" },
        { key: "estado_inversion", name: "Estado de la Inversión", desc: "Activo, Cerrado o Desactivado" },
        { key: "situacion", name: "Situación", desc: "Viable, Aprobado o En Formulación" },
        { key: "fecha_viabilidad", name: "Fecha de Viabilidad", desc: "Fecha de declaratoria de viabilidad / aprobación" },
        { key: "monto_viable", name: "Monto Viable", desc: "Costo original declarado viable (soles)" },
        { key: "costo_actualizado", name: "Costo Actualizado", desc: "Costo de inversión actualizado vigente (soles)" },
        { key: "unidad_formuladora", name: "Unidad Formuladora (UF)", desc: "Entidad encargada de formular la inversión" },
        { key: "unidad_ejecutora", name: "Unidad Ejecutora (UEI)", desc: "Órgano responsable de la ejecución" },
        { key: "cadena_funcional", name: "Cadena Funcional", desc: "Función, división y grupo funcional" },
        { key: "beneficiarios", name: "Beneficiarios", desc: "Población objetivo estimada del proyecto" }
      ]
    },
    {
      id: "financiera",
      title: "Ejecución Financiera",
      source: "Portal de Transparencia Económica · SIAF",
      fields: [
        { key: "pia", name: "PIA", desc: "Presupuesto Institucional de Apertura del año" },
        { key: "pim", name: "PIM", desc: "Presupuesto Institucional Modificado vigente" },
        { key: "certificado", name: "Certificado", desc: "Monto presupuestal certificado anual" },
        { key: "compromiso_anual", name: "Compromiso Anual", desc: "Crédito presupuestario comprometido" },
        { key: "devengado_anio_vigente", name: "Devengado del Año", desc: "Ejecución devengada en el ejercicio actual" },
        { key: "devengado_acumulado", name: "Devengado Acumulado", desc: "Ejecución financiera histórica total" },
        { key: "avance_financiero_pct", name: "Avance Financiero (%)", desc: "Porcentaje devengado acumulado vs. costo" },
        { key: "saldo_por_devengar", name: "Saldo por Devengar", desc: "Monto pendiente para culminar financiamiento" }
      ]
    },
    {
      id: "contrataciones",
      title: "Contrataciones",
      source: "SEACE (OECE) y Obras por Impuestos (OxI)",
      fields: [
        { key: "procedimientos_seleccion", name: "Procesos SEACE", desc: "Cantidad de procedimientos de selección convocados" },
        { key: "contratos_suscritos", name: "Contratos Suscritos", desc: "Número total de contratos firmados" },
        { key: "monto_adjudicado", name: "Monto Adjudicado", desc: "Suma total adjudicada en contratos (soles)" },
        { key: "contratista_principal", name: "Contratista Principal", desc: "Razón social y RUC del proveedor adjudicado" },
        { key: "fecha_suscripcion", name: "Última Fecha de Contrato", desc: "Fecha de suscripción del contrato vigente" },
        { key: "obras_por_impuestos_oxi", name: "Obras por Impuestos (OxI)", desc: "Indica si participa bajo modalidad OxI" }
      ]
    },
    {
      id: "seguimiento",
      title: "Ejecución Física (12-B)",
      source: "Seguimiento a la Ejecución de Inversiones · F-12B",
      fields: [
        { key: "avance_fisico_pct", name: "Avance Físico (%)", desc: "Porcentaje físico reportado en el Formato 12-B" },
        { key: "fecha_inicio_obra", name: "Inicio de Obra", desc: "Fecha programada o real de inicio físico" },
        { key: "fecha_termino_actualizada", name: "Término Vigente", desc: "Fecha estimada de culminación actualizada" },
        { key: "estado_situacional_obra", name: "Situación de la Obra", desc: "En ejecución, Paralizada, Culminada, etc." },
        { key: "modalidad_ejecucion", name: "Modalidad de Ejecución", desc: "Contrata o Administración Directa" },
        { key: "problematica_registrada", name: "Problemática / Riesgos", desc: "Resumen de alertas o restricciones reportadas" }
      ]
    },
    {
      id: "modificaciones",
      title: "Modificaciones (08-A)",
      source: "Registros en Fase de Ejecución · F-08A",
      fields: [
        { key: "nro_modificaciones", name: "Nro. Modificaciones F-08A", desc: "Cantidad de registros de variación de costo/meta" },
        { key: "variacion_costo_pct", name: "Variación de Costo (%)", desc: "Incremento porcentual respecto al monto viable" },
        { key: "fecha_ultimo_f08a", name: "Fecha Último F-08A", desc: "Último registro de consistencia o modificación" },
        { key: "consistencia_et", name: "Consistencia ET", desc: "Estado del informe de consistencia del Expediente" }
      ]
    },
    {
      id: "geoinvierte",
      title: "Geoinvierte y Ubicación",
      source: "Sistema Georreferenciado MEF",
      fields: [
        { key: "departamento", name: "Departamento", desc: "Región / departamento de ubicación" },
        { key: "provincia", name: "Provincia", desc: "Provincia donde se ejecuta la obra" },
        { key: "distrito", name: "Distrito", desc: "Distrito beneficiario de la inversión" },
        { key: "ubigeo", name: "Código UBIGEO", desc: "Identificador geográfico oficial INEI" },
        { key: "coordenadas_lat_lon", name: "Coordenadas (Lat, Lon)", desc: "Geolocalización registrada en Geoinvierte" }
      ]
    },
    {
      id: "cierre",
      title: "Cierre y Liquidación (F-09)",
      source: "Banco de Inversiones · Formato 09",
      fields: [
        { key: "estado_cierre_f9", name: "Estado Cierre F-09", desc: "Registrado o Pendiente de cierre" },
        { key: "fecha_registro_cierre", name: "Fecha de Cierre F-09", desc: "Fecha de registro de culminación y liquidación" },
        { key: "liquidacion_financiera_monto", name: "Monto Liquidado", desc: "Monto final de liquidación financiera aprobada" },
        { key: "entidad_receptora", name: "Entidad Receptora", desc: "Institución encargada de operación y mantenimiento" }
      ]
    },
    {
      id: "alertas",
      title: "Alertas y Metadatos SSI",
      source: "Control Interno del Scraper Playwright",
      fields: [
        { key: "alerta_detectada_texto", name: "Alerta SSI Detectada", desc: "Texto de aviso emergente cerrado automáticamente" },
        { key: "fecha_actualizacion_ssi", name: "Última Actualización SSI", desc: "Fecha de corte mostrada por el portal MEF" },
        { key: "enlace_ficha_oficial", name: "Enlace Ficha Oficial", desc: "URL directa consultada en ofi5.mef.gob.pe/ssi/" }
      ]
    }
  ];

  const PRESETS = {
    basic: [
      "cui", "nombre_inversion", "estado_inversion", "costo_actualizado",
      "pim", "devengado_anio_vigente", "avance_financiero_pct",
      "avance_fisico_pct", "departamento"
    ],
    paralyzed: [
      "cui", "nombre_inversion", "estado_inversion", "costo_actualizado",
      "pim", "devengado_anio_vigente", "avance_financiero_pct",
      "avance_fisico_pct", "estado_situacional_obra", "problematica_registrada",
      "departamento"
    ],
    overcost: [
      "cui", "nombre_inversion", "monto_viable", "costo_actualizado",
      "nro_modificaciones", "variacion_costo_pct", "fecha_ultimo_f08a",
      "devengado_acumulado"
    ]
  };

  // Estado principal de la aplicación
  const state = {
    activeSectionId: "general",
    showAllSections: false,
    fieldFilter: "",
    selectedFields: new Set(PRESETS.basic),
    cuiQueue: [...SAMPLE_3_CUIS],
    queueFilter: "",
    queuePage: 1,
    queuePageSize: 20,
    excelWorkbook: null, // { sheetNames, sheets }
    isRunning: false,
    currentJobId: null,
    eventSource: null,
    results: [],
    resultsSearch: "",
    resultsPage: 1,
    resultsPageSize: 25,
    extractionStartMs: null
  };

  // Helpers
  const $ = (id) => document.getElementById(id);

  function t(key, fallback) {
    if (window.I18N && typeof window.I18N.t === "function") {
      const val = window.I18N.t(key);
      if (val && val !== key) return val;
    }
    if (typeof window.t === "function") {
      const val = window.t(key);
      if (val && val !== key) return val;
    }
    return fallback !== undefined ? fallback : key;
  }

  function escapeHtml(value) {
    return String(value ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function getFieldLabel(key) {
    for (const sec of SSI_SECTIONS) {
      const f = sec.fields.find((item) => item.key === key);
      if (f) return f.name;
    }
    return key;
  }

  function getOrderedSelectedFields() {
    const ordered = [];
    for (const sec of SSI_SECTIONS) {
      for (const f of sec.fields) {
        if (state.selectedFields.has(f.key)) ordered.push(f.key);
      }
    }
    return ordered;
  }

  function parseCuisFromText(rawText) {
    const tokens = String(rawText || "")
      .split(/[\s,;|\n\r\t]+/)
      .map((s) => s.split(".")[0].trim())
      .filter(Boolean);
    const valid = [];
    const invalid = [];
    const seen = new Set();

    for (const tok of tokens) {
      if (/^\d{4,10}$/.test(tok)) {
        if (!seen.has(tok)) {
          seen.add(tok);
          valid.push(tok);
        }
      } else {
        invalid.push(tok);
      }
    }
    return { valid, invalid };
  }

  function setFeedback(el, message, type = "") {
    if (!el) return;
    el.textContent = message;
    el.className = `inline-feedback${type ? " " + type : ""}`;
  }

  function updateHeaderSummary() {
    const summaryEl = $("header-selected-summary");
    const countEl = $("cui-queue-count");
    if (summaryEl) {
      summaryEl.textContent = `${state.selectedFields.size} campos · ${state.cuiQueue.length} CUIs`;
    }
    if (countEl) {
      countEl.textContent = `${state.cuiQueue.length} CUIs`;
    }
  }

  // =========================================================================
  // 1. Tema Oscuro, Idioma y Ajustes Iniciales
  // =========================================================================
  function initThemeAndLinks() {
    // Asegurar enlace de prueba SSI si se abrió desde puerto 5500
    const mockLink = document.querySelector('a[href="/mock-ssi"]');
    if (mockLink && API_BASE) {
      mockLink.href = `${API_BASE}/mock-ssi`;
    }

    const savedTheme = localStorage.getItem("ssi_theme");
    if (savedTheme === "dark") {
      document.documentElement.classList.add("dark");
    }
    updateThemeButtonText();

    $("theme-toggle")?.addEventListener("click", () => {
      const isDark = document.documentElement.classList.toggle("dark");
      localStorage.setItem("ssi_theme", isDark ? "dark" : "light");
      updateThemeButtonText();
    });

    // Re-renderizar partes dinámicas si cambia el idioma
    $("lang-select")?.addEventListener("change", () => {
      setTimeout(() => {
        updateThemeButtonText();
        renderSectionTabs();
        renderSectionFields();
        renderCuiQueue();
        renderResultsTable();
      }, 0);
    });
  }

  function updateThemeButtonText() {
    const textEl = $("theme-toggle-text");
    if (!textEl) return;
    const isDark = document.documentElement.classList.contains("dark");
    textEl.textContent = isDark
      ? t("header.lightMode", "Modo claro")
      : t("header.darkMode", "Modo oscuro");
  }

  // =========================================================================
  // 2. Secciones SSI y Selección Granular de Campos + Presets Ciudadanos
  // =========================================================================
  function renderSectionTabs() {
    const container = $("section-tabs");
    if (!container) return;

    const filter = state.fieldFilter.trim().toLowerCase();
    container.innerHTML = SSI_SECTIONS.map((sec) => {
      const selectedCount = sec.fields.filter((f) => state.selectedFields.has(f.key)).length;
      const isActive = !state.showAllSections && state.activeSectionId === sec.id;
      const matchesCount = filter
        ? sec.fields.filter(
            (f) =>
              f.name.toLowerCase().includes(filter) ||
              f.key.toLowerCase().includes(filter) ||
              f.desc.toLowerCase().includes(filter)
          ).length
        : sec.fields.length;

      return `
        <button
          type="button"
          class="section-tab-btn ${isActive ? "active" : ""}"
          data-section-id="${sec.id}"
          title="${escapeHtml(sec.title)} (${selectedCount}/${sec.fields.length})"
        >
          <span class="section-tab-name">${escapeHtml(sec.title)}</span>
          <span class="section-tab-meta">${selectedCount}/${sec.fields.length} campos${
            filter ? ` · ${matchesCount} coinc.` : ""
          }</span>
        </button>
      `;
    }).join("");

    container.querySelectorAll(".section-tab-btn").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.showAllSections = false;
        state.activeSectionId = btn.dataset.sectionId;
        $("expand-all-sections-btn")?.classList.remove("active");
        renderSectionTabs();
        renderSectionFields();
      });
    });
  }

  function renderSectionFields() {
    const container = $("section-fields-container");
    if (!container) return;

    const filter = state.fieldFilter.trim().toLowerCase();
    const sectionsToRender =
      state.showAllSections || filter
        ? SSI_SECTIONS
        : SSI_SECTIONS.filter((s) => s.id === state.activeSectionId);

    const blocksHtml = sectionsToRender
      .map((sec) => {
        const visibleFields = filter
          ? sec.fields.filter(
              (f) =>
                f.name.toLowerCase().includes(filter) ||
                f.key.toLowerCase().includes(filter) ||
                f.desc.toLowerCase().includes(filter) ||
                sec.title.toLowerCase().includes(filter)
            )
          : sec.fields;

        if (visibleFields.length === 0) return "";

        const fieldsHtml = visibleFields
          .map((f) => {
            const checked = state.selectedFields.has(f.key) ? "checked" : "";
            return `
              <label class="field-item">
                <input
                  type="checkbox"
                  data-field-key="${escapeHtml(f.key)}"
                  ${checked}
                />
                <div class="field-item-body">
                  <div class="field-item-title-row">
                    <span class="field-item-name">${escapeHtml(f.name)}</span>
                    <span class="field-item-key">${escapeHtml(f.key)}</span>
                  </div>
                  <span class="field-item-desc">${escapeHtml(f.desc)}</span>
                </div>
              </label>
            `;
          })
          .join("");

        return `
          <div class="section-block" data-block-section="${sec.id}">
            <div class="section-block-header">
              <div class="section-block-title-wrap">
                <h3 class="section-block-title">${escapeHtml(sec.title)}</h3>
                <span class="section-block-source">${escapeHtml(sec.source)}</span>
              </div>
              <div class="section-block-controls">
                <button type="button" class="text-link-btn js-mark-sec" data-sec="${sec.id}">
                  Marcar sección
                </button>
                <button type="button" class="text-link-btn js-unmark-sec" data-sec="${sec.id}">
                  Desmarcar
                </button>
              </div>
            </div>
            <div class="fields-grid">${fieldsHtml}</div>
          </div>
        `;
      })
      .filter(Boolean)
      .join("");

    container.innerHTML =
      blocksHtml ||
      `<div class="empty-state"><p class="empty-title">Sin coincidencias</p><p class="empty-desc">No hay campos que coincidan con "${escapeHtml(
        state.fieldFilter
      )}".</p></div>`;

    container.querySelectorAll('input[type="checkbox"][data-field-key]').forEach((cb) => {
      cb.addEventListener("change", () => {
        const key = cb.dataset.fieldKey;
        if (cb.checked) state.selectedFields.add(key);
        else state.selectedFields.delete(key);
        clearPresetChips();
        renderSectionTabs();
        updateHeaderSummary();
      });
    });

    container.querySelectorAll(".js-mark-sec").forEach((btn) => {
      btn.addEventListener("click", () => {
        const sec = SSI_SECTIONS.find((s) => s.id === btn.dataset.sec);
        if (!sec) return;
        sec.fields.forEach((f) => state.selectedFields.add(f.key));
        clearPresetChips();
        renderSectionTabs();
        renderSectionFields();
        updateHeaderSummary();
      });
    });

    container.querySelectorAll(".js-unmark-sec").forEach((btn) => {
      btn.addEventListener("click", () => {
        const sec = SSI_SECTIONS.find((s) => s.id === btn.dataset.sec);
        if (!sec) return;
        sec.fields.forEach((f) => state.selectedFields.delete(f.key));
        clearPresetChips();
        renderSectionTabs();
        renderSectionFields();
        updateHeaderSummary();
      });
    });

    updateHeaderSummary();
  }

  function clearPresetChips() {
    $("preset-paralyzed-btn")?.classList.remove("active");
    $("preset-overcost-btn")?.classList.remove("active");
  }

  function applyFieldPreset(fieldList, activeChipId = null) {
    state.selectedFields = new Set(fieldList);
    clearPresetChips();
    if (activeChipId) $(activeChipId)?.classList.add("active");
    renderSectionTabs();
    renderSectionFields();
    updateHeaderSummary();
  }

  function initSectionControls() {
    $("preset-basic-btn")?.addEventListener("click", () => applyFieldPreset(PRESETS.basic));
    $("preset-paralyzed-btn")?.addEventListener("click", () =>
      applyFieldPreset(PRESETS.paralyzed, "preset-paralyzed-btn")
    );
    $("preset-overcost-btn")?.addEventListener("click", () =>
      applyFieldPreset(PRESETS.overcost, "preset-overcost-btn")
    );
    $("preset-all-btn")?.addEventListener("click", () => {
      const all = SSI_SECTIONS.flatMap((s) => s.fields.map((f) => f.key));
      applyFieldPreset(all);
    });
    $("preset-clear-btn")?.addEventListener("click", () => applyFieldPreset([]));

    $("expand-all-sections-btn")?.addEventListener("click", (e) => {
      state.showAllSections = !state.showAllSections;
      e.currentTarget.classList.toggle("active", state.showAllSections);
      renderSectionTabs();
      renderSectionFields();
    });

    $("field-filter-input")?.addEventListener("input", (e) => {
      state.fieldFilter = e.target.value;
      renderSectionTabs();
      renderSectionFields();
    });

    $("field-filter-clear")?.addEventListener("click", () => {
      state.fieldFilter = "";
      if ($("field-filter-input")) $("field-filter-input").value = "";
      renderSectionTabs();
      renderSectionFields();
    });
  }

  // =========================================================================
  // 3. Carga Masiva de CUIs (Texto, Excel y Cola Paginada)
  // =========================================================================
  function addCuisToQueue(newCuis, replace = false) {
    if (replace) {
      state.cuiQueue = [];
    }
    const existing = new Set(state.cuiQueue);
    let added = 0;
    for (const c of newCuis) {
      if (!existing.has(c) && state.cuiQueue.length < 2000) {
        existing.add(c);
        state.cuiQueue.push(c);
        added++;
      }
    }
    state.queuePage = 1;
    renderCuiQueue();
    updateHeaderSummary();
    return added;
  }

  function renderCuiQueue() {
    const listEl = $("cui-queue-list");
    const pagEl = $("cui-queue-pagination");
    const pageLabelEl = $("queue-page-label");
    if (!listEl) return;

    const qFilter = state.queueFilter.trim();
    const filtered = qFilter
      ? state.cuiQueue.filter((c) => c.includes(qFilter))
      : state.cuiQueue;

    if (filtered.length === 0) {
      listEl.innerHTML = `<span class="cui-queue-empty">No hay CUIs en la cola${
        qFilter ? " para esa búsqueda" : ""
      }.</span>`;
      pagEl?.classList.add("hidden");
      updateHeaderSummary();
      return;
    }

    const totalPages = Math.max(1, Math.ceil(filtered.length / state.queuePageSize));
    state.queuePage = Math.min(Math.max(1, state.queuePage), totalPages);

    const start = (state.queuePage - 1) * state.queuePageSize;
    const slice = filtered.slice(start, start + state.queuePageSize);

    listEl.innerHTML = slice
      .map(
        (cui) => `
      <span class="cui-token">
        <span>${escapeHtml(cui)}</span>
        <button type="button" class="cui-token-remove" data-remove-cui="${escapeHtml(cui)}" title="Quitar">×</button>
      </span>
    `
      )
      .join("");

    listEl.querySelectorAll(".cui-token-remove").forEach((btn) => {
      btn.addEventListener("click", () => {
        const target = btn.dataset.removeCui;
        state.cuiQueue = state.cuiQueue.filter((c) => c !== target);
        renderCuiQueue();
        updateHeaderSummary();
      });
    });

    if (totalPages > 1) {
      pagEl?.classList.remove("hidden");
      if (pageLabelEl) pageLabelEl.textContent = `${state.queuePage} / ${totalPages}`;
    } else {
      pagEl?.classList.add("hidden");
    }

    updateHeaderSummary();
  }

  function initCuiControls() {
    // Tabs Por Texto / Desde Excel
    $("tab-cui-text")?.addEventListener("click", () => {
      $("tab-cui-text")?.classList.add("active");
      $("tab-cui-excel")?.classList.remove("active");
      $("cui-mode-text")?.classList.remove("hidden");
      $("cui-mode-excel")?.classList.add("hidden");
    });

    $("tab-cui-excel")?.addEventListener("click", () => {
      $("tab-cui-excel")?.classList.add("active");
      $("tab-cui-text")?.classList.remove("active");
      $("cui-mode-excel")?.classList.remove("hidden");
      $("cui-mode-text")?.classList.add("hidden");
    });

    // Barra superior: CUI rápido
    const handleQuickAdd = () => {
      const inp = $("quick-cui-input");
      if (!inp) return;
      const { valid } = parseCuisFromText(inp.value);
      if (valid.length === 0) {
        setFeedback($("cui-parse-feedback"), "Ingresa un CUI válido (4 a 10 dígitos).", "error");
        return;
      }
      const added = addCuisToQueue(valid);
      inp.value = "";
      setFeedback(
        $("cui-parse-feedback"),
        added > 0 ? `CUI ${valid[0]} agregado a la cola.` : `El CUI ${valid[0]} ya estaba en la cola.`,
        "success"
      );
    };

    $("quick-cui-btn")?.addEventListener("click", handleQuickAdd);
    $("quick-cui-input")?.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        handleQuickAdd();
      }
    });

    // Validar y agregar desde textarea
    $("add-cuis-text-btn")?.addEventListener("click", () => {
      const textarea = $("cui-textarea");
      const fb = $("cui-parse-feedback");
      if (!textarea) return;
      const { valid, invalid } = parseCuisFromText(textarea.value);
      if (valid.length === 0) {
        setFeedback(fb, "No se detectaron CUIs válidos (deben tener entre 4 y 10 dígitos).", "error");
        return;
      }
      const added = addCuisToQueue(valid);
      const msg = `${added} CUI(s) nuevos agregados (${valid.length} válidos en texto${
        invalid.length ? `, ${invalid.length} ignorados` : ""
      }).`;
      setFeedback(fb, msg, "success");
    });

    // Ejemplo (3)
    $("load-sample-cuis-btn")?.addEventListener("click", () => {
      if ($("cui-textarea")) $("cui-textarea").value = SAMPLE_3_CUIS.join("\n");
      addCuisToQueue(SAMPLE_3_CUIS, true);
      setFeedback($("cui-parse-feedback"), "Cargados 3 CUIs de ejemplo.", "success");
    });

    // Lote (192 CUIs reales del Excel)
    $("load-batch-192-btn")?.addEventListener("click", () => {
      if ($("cui-textarea")) $("cui-textarea").value = REAL_192_CUIS.join("\n");
      addCuisToQueue(REAL_192_CUIS, true);
      setFeedback(
        $("cui-parse-feedback"),
        `Cargados los ${REAL_192_CUIS.length} CUIs reales de tu cartera Excel.`,
        "success"
      );
    });

    // Vaciar cola
    $("clear-cui-queue-btn")?.addEventListener("click", () => {
      state.cuiQueue = [];
      if ($("cui-textarea")) $("cui-textarea").value = "";
      renderCuiQueue();
      setFeedback($("cui-parse-feedback"), "Cola vaciada.", "");
    });

    // Filtro y paginación de cola
    $("queue-filter-input")?.addEventListener("input", (e) => {
      state.queueFilter = e.target.value;
      state.queuePage = 1;
      renderCuiQueue();
    });

    $("queue-prev-btn")?.addEventListener("click", () => {
      if (state.queuePage > 1) {
        state.queuePage--;
        renderCuiQueue();
      }
    });

    $("queue-next-btn")?.addEventListener("click", () => {
      state.queuePage++;
      renderCuiQueue();
    });

    // Descargar plantilla Excel
    $("download-template-btn")?.addEventListener("click", () => {
      window.open(`${API_BASE}/api/excel-template`, "_blank");
    });

    // Subida de Excel / CSV
    const dropzone = $("excel-dropzone");
    const fileInput = $("excel-file-input");

    dropzone?.addEventListener("click", () => fileInput?.click());
    dropzone?.addEventListener("keydown", (e) => {
      if (e.key === "Enter" || e.key === " ") {
        e.preventDefault();
        fileInput?.click();
      }
    });
    dropzone?.addEventListener("dragover", (e) => {
      e.preventDefault();
      dropzone.classList.add("dragover");
    });
    dropzone?.addEventListener("dragleave", () => dropzone.classList.remove("dragover"));
    dropzone?.addEventListener("drop", (e) => {
      e.preventDefault();
      dropzone.classList.remove("dragover");
      const file = e.dataTransfer?.files?.[0];
      if (file) handleExcelUpload(file);
    });

    fileInput?.addEventListener("change", () => {
      const file = fileInput.files?.[0];
      if (file) handleExcelUpload(file);
    });

    $("excel-sheet-select")?.addEventListener("change", populateExcelColumnSelect);
    $("excel-col-select")?.addEventListener("change", updateExcelPreviewCount);

    $("import-excel-cuis-btn")?.addEventListener("click", () => {
      const cuis = getSelectedExcelCuis();
      if (cuis.length === 0) {
        setFeedback($("cui-parse-feedback"), "La columna elegida no contiene CUIs válidos.", "error");
        return;
      }
      const added = addCuisToQueue(cuis, true);
      setFeedback(
        $("cui-parse-feedback"),
        `Importados ${added} CUIs únicos desde el archivo Excel.`,
        "success"
      );
    });
  }

  function handleExcelUpload(file) {
    const fb = $("cui-parse-feedback");
    setFeedback(fb, `Leyendo ${file.name}...`);

    const reader = new FileReader();
    reader.onload = async () => {
      try {
        const dataUrl = String(reader.result || "");
        const base64 = dataUrl.includes(",") ? dataUrl.split(",")[1] : dataUrl;

        const resp = await fetch(`${API_BASE}/api/parse-excel`, {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify({ fileName: file.name, dataBase64: base64 })
        });
        if (!resp.ok) {
          const err = await resp.json().catch(() => ({}));
          throw new Error(err.detail || err.error || `HTTP ${resp.status}`);
        }

        state.excelWorkbook = await resp.json();
        const sheetSel = $("excel-sheet-select");
        if (sheetSel && state.excelWorkbook.sheetNames) {
          sheetSel.innerHTML = state.excelWorkbook.sheetNames
            .map((name) => `<option value="${escapeHtml(name)}">${escapeHtml(name)}</option>`)
            .join("");
          $("excel-column-mapper")?.classList.remove("hidden");
          populateExcelColumnSelect();
          setFeedback(fb, `Archivo "${file.name}" leído correctamente.`, "success");
        }
      } catch (err) {
        setFeedback(fb, `Error al leer Excel: ${err.message}`, "error");
      }
    };
    reader.readAsDataURL(file);
  }

  function populateExcelColumnSelect() {
    const sheetName = $("excel-sheet-select")?.value;
    const colSel = $("excel-col-select");
    if (!sheetName || !colSel || !state.excelWorkbook) return;

    const sheet = state.excelWorkbook.sheets?.[sheetName];
    const headers = sheet?.headers || [];
    colSel.innerHTML = headers
      .map((h) => `<option value="${escapeHtml(h)}">${escapeHtml(h)}</option>`)
      .join("");

    // Autodetectar columna llamada CUI / Código / SNIP
    const match = headers.find((h) => /^(cui|cod|codigo|snip)/i.test(String(h).trim()));
    if (match) colSel.value = match;

    updateExcelPreviewCount();
  }

  function getSelectedExcelCuis() {
    const sheetName = $("excel-sheet-select")?.value;
    const colName = $("excel-col-select")?.value;
    if (!sheetName || !colName || !state.excelWorkbook) return [];
    const rows = state.excelWorkbook.sheets?.[sheetName]?.rows || [];
    const rawValues = rows.map((r) => r[colName]).join("\n");
    return parseCuisFromText(rawValues).valid;
  }

  function updateExcelPreviewCount() {
    const el = $("excel-preview-count");
    if (!el) return;
    const cuis = getSelectedExcelCuis();
    el.textContent = `${cuis.length} CUIs válidos`;
  }

  // =========================================================================
  // 4. Favicon Personalizado, Consideraciones y Modales
  // =========================================================================
  function initUiHelpers() {
    // Restaurar favicon guardado si existe
    const savedFavicon = localStorage.getItem("ssi_custom_favicon");
    if (savedFavicon) {
      if ($("favicon-link")) $("favicon-link").href = savedFavicon;
      if ($("favicon-preview-img")) $("favicon-preview-img").src = savedFavicon;
    }

    $("favicon-file-input")?.addEventListener("change", (e) => {
      const file = e.target.files?.[0];
      if (!file) return;
      const reader = new FileReader();
      reader.onload = () => {
        const url = String(reader.result || "");
        if ($("favicon-link")) $("favicon-link").href = url;
        if ($("favicon-preview-img")) $("favicon-preview-img").src = url;
        try {
          localStorage.setItem("ssi_custom_favicon", url);
        } catch {
          // Si supera cuota localStorage, se mantiene en memoria para la sesión
        }
        setFeedback($("favicon-feedback"), "Icono de pestaña actualizado.", "success");
      };
      reader.readAsDataURL(file);
    });

    $("favicon-reset-btn")?.addEventListener("click", () => {
      localStorage.removeItem("ssi_custom_favicon");
      if ($("favicon-link")) $("favicon-link").href = "logo.png";
      if ($("favicon-preview-img")) $("favicon-preview-img").src = "logo.png";
      setFeedback($("favicon-feedback"), "Icono restaurado.", "");
    });

    // Ocultar / Mostrar consideraciones
    $("toggle-considerations")?.addEventListener("click", (e) => {
      const list = $("considerations-list");
      if (!list) return;
      const hidden = list.classList.toggle("hidden");
      e.currentTarget.textContent = hidden
        ? t("considerations.toggleShow", "Mostrar")
        : t("considerations.toggleHide", "Ocultar");
    });

    // Scroll suave hacia Configuración
    $("scroll-config-btn")?.addEventListener("click", () => {
      $("scraper-config-panel")?.scrollIntoView({ behavior: "smooth", block: "center" });
    });

    // Modal Vista Resumen
    const closeSummary = () => $("summary-modal")?.classList.add("hidden");
    $("summary-view-btn")?.addEventListener("click", () => {
      const body = $("summary-modal-body");
      if (body) {
        const bySection = SSI_SECTIONS.map((s) => {
          const picked = s.fields.filter((f) => state.selectedFields.has(f.key));
          return picked.length
            ? `<li><strong>${escapeHtml(s.title)}</strong> (${picked.length}): ${picked
                .map((p) => escapeHtml(p.name))
                .join(", ")}</li>`
            : "";
        })
          .filter(Boolean)
          .join("");

        body.innerHTML = `
          <p><strong>CUIs en cola:</strong> ${state.cuiQueue.length}</p>
          <p><strong>Campos seleccionados:</strong> ${state.selectedFields.size}</p>
          <ul class="summary-section-list">${bySection || "<li>Ningún campo seleccionado.</li>"}</ul>
        `;
      }
      $("summary-modal")?.classList.remove("hidden");
    });
    $("summary-modal-close")?.addEventListener("click", closeSummary);
    $("summary-modal-ok")?.addEventListener("click", closeSummary);

    // Modal AWS e Impacto Social
    const openAws = () => $("aws-impact-modal")?.classList.remove("hidden");
    const closeAws = () => $("aws-impact-modal")?.classList.add("hidden");
    $("impact-aws-btn")?.addEventListener("click", openAws);
    $("footer-aws-impact-btn")?.addEventListener("click", openAws);
    $("aws-impact-close")?.addEventListener("click", closeAws);
    $("aws-impact-ok")?.addEventListener("click", closeAws);
  }

  // =========================================================================
  // 5. Ejecución Playwright (POST /api/scrape/start + SSE Stream)
  // =========================================================================
  function appendLog(message, level = "info") {
    const box = $("extraction-log");
    if (!box) return;
    const now = new Date().toTimeString().slice(0, 8);
    const cls =
      level === "ok"
        ? "log-level-ok"
        : level === "warn"
        ? "log-level-warn"
        : level === "err"
        ? "log-level-err"
        : "";
    const row = document.createElement("div");
    row.className = "log-entry";
    row.innerHTML = `<span class="log-time">[${now}]</span><span class="${cls}">${escapeHtml(message)}</span>`;
    box.appendChild(row);
    box.scrollTop = box.scrollHeight;
  }

  function updateMetricsUI(metrics) {
    const processed = metrics.processed || 0;
    const total = metrics.total || state.cuiQueue.length || 0;

    if ($("metric-processed")) $("metric-processed").textContent = `${processed} / ${total}`;
    if ($("metric-success")) $("metric-success").textContent = String(metrics.success || 0);
    if ($("metric-alerts")) $("metric-alerts").textContent = String(metrics.alerts || 0);
    if ($("metric-retries")) $("metric-retries").textContent = String(metrics.retries || 0);
    if ($("metric-errors")) $("metric-errors").textContent = String(metrics.errors || 0);

    const pct = total > 0 ? Math.min(100, Math.round((processed / total) * 100)) : 0;
    const fill = $("extraction-progress-fill");
    if (fill) fill.style.width = `${pct}%`;
    document.querySelector(".progress-track")?.setAttribute("aria-valuenow", String(pct));

    updateEtaMetric(processed, total);
  }

  function updateEtaMetric(processed, total) {
    const el = $("metric-eta");
    if (!el) return;
    if (!state.extractionStartMs || processed <= 0) {
      el.textContent = "--";
      return;
    }
    if (processed >= total && total > 0) {
      el.textContent = "0s";
      return;
    }
    const elapsedSec = (Date.now() - state.extractionStartMs) / 1000;
    const rem = Math.round((elapsedSec / processed) * (total - processed));
    const m = Math.floor(rem / 60);
    const s = rem % 60;
    el.textContent = m > 0 ? `${m}m ${s}s` : `${s}s`;
  }

  function setRunningState(running) {
    state.isRunning = running;
    if ($("start-extraction-btn")) $("start-extraction-btn").disabled = running;
    $("stop-extraction-btn")?.classList.toggle("hidden", !running);
  }

  function buildPayloadConfig() {
    return {
      target: $("scrape-target-select")?.value === "local" ? "local" : "mef",
      autoDismissAlerts: Boolean($("auto-dismiss-alerts")?.checked),
      timeoutSeconds: Number($("timeout-seconds-input")?.value) || 45,
      maxRetries: Number($("max-retries-input")?.value) || 3,
      retryDelaySeconds: Number($("retry-delay-input")?.value) || 2,
      concurrency: Number($("concurrency-input")?.value) || 2
    };
  }

  async function startExtraction() {
    const selectedFields = getOrderedSelectedFields();
    if (selectedFields.length === 0) {
      appendLog("Selecciona al menos un campo SSI antes de iniciar.", "err");
      return;
    }
    if (state.cuiQueue.length === 0) {
      appendLog("Agrega al menos un CUI a la cola antes de iniciar.", "err");
      return;
    }

    if (state.eventSource) {
      state.eventSource.close();
      state.eventSource = null;
    }

    state.results = [];
    state.resultsPage = 1;
    state.extractionStartMs = Date.now();
    $("retry-failed-btn")?.classList.add("hidden");
    if ($("export-xlsx-btn")) $("export-xlsx-btn").disabled = true;
    if ($("export-csv-btn")) $("export-csv-btn").disabled = true;
    renderResultsTable();

    const cfg = buildPayloadConfig();
    updateMetricsUI({ processed: 0, total: state.cuiQueue.length, success: 0, alerts: 0, retries: 0, errors: 0 });
    appendLog(
      `Starting Playwright job (${cfg.target}) · ${state.cuiQueue.length} CUIs · timeout=${cfg.timeoutSeconds}s · retries=${cfg.maxRetries}`,
      "info"
    );

    setRunningState(true);

    try {
      const resp = await fetch(`${API_BASE}/api/scrape/start`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({
          cuis: state.cuiQueue,
          selectedFields,
          config: cfg
        })
      });

      if (!resp.ok) {
        const err = await resp.json().catch(() => ({}));
        throw new Error(err.detail || err.error || `HTTP ${resp.status}`);
      }

      const { jobId } = await resp.json();
      state.currentJobId = jobId;

      const es = new EventSource(`${API_BASE}/api/scrape/stream/${jobId}`);
      state.eventSource = es;

      es.addEventListener("log", (ev) => {
        const data = JSON.parse(ev.data);
        appendLog(data.message, data.level || "info");
      });

      es.addEventListener("progress", (ev) => {
        const data = JSON.parse(ev.data);
        if (data.metrics) updateMetricsUI(data.metrics);
        if (data.row) {
          state.results.push(data.row);
          renderResultsTable();
        }
      });

      es.addEventListener("done", (ev) => {
        const data = JSON.parse(ev.data);
        if (data.metrics) updateMetricsUI(data.metrics);
        appendLog(data.message || "Extracción finalizada.", "ok");
        es.close();
        state.eventSource = null;
        setRunningState(false);

        const hasRows = state.results.length > 0;
        if ($("export-xlsx-btn")) $("export-xlsx-btn").disabled = !hasRows;
        if ($("export-csv-btn")) $("export-csv-btn").disabled = !hasRows;

        const failedCuis = state.results.filter((r) => r.status === "error").map((r) => r.cui);
        toggleRetryFailedButton(failedCuis);
      });

      es.onerror = () => {
        if (state.isRunning) {
          appendLog("Conexión de progreso interrumpida con el servidor.", "err");
          setRunningState(false);
        }
        es.close();
        state.eventSource = null;
      };
    } catch (err) {
      appendLog(`Error starting job: ${err.message}`, "err");
      setRunningState(false);
    }
  }

  function toggleRetryFailedButton(failedCuis) {
    const btn = $("retry-failed-btn");
    if (!btn) return;
    if (failedCuis.length > 0) {
      btn.classList.remove("hidden");
      btn.textContent = `${t("results.retryFailed", "Reintentar fallidos")} (${failedCuis.length})`;
      btn.onclick = () => {
        addCuisToQueue(failedCuis, true);
        if ($("cui-textarea")) $("cui-textarea").value = failedCuis.join("\n");
        startExtraction();
      };
    } else {
      btn.classList.add("hidden");
    }
  }

  // =========================================================================
  // 6. Semáforo de Riesgo Ciudadano y Tabla Paginada de Resultados
  // =========================================================================
  function computeCitizenRisk(row) {
    if (row.status === "error") {
      return { cls: "risk-badge--gap", label: "Error de carga" };
    }
    const d = row.data || {};
    const num = (v) => parseFloat(String(v || "0").replace(/[,%]/g, "")) || 0;
    const sit = String(d.estado_situacional_obra || "").toUpperCase();
    const pim = num(d.pim);
    const devAnio = num(d.devengado_anio_vigente);
    const avFis = num(d.avance_fisico_pct);
    const avFin = num(d.avance_financiero_pct);
    const varCosto = num(d.variacion_costo_pct);

    if (sit.includes("PARALIZ") || (pim > 0 && devAnio === 0 && d.devengado_anio_vigente !== undefined)) {
      return { cls: "risk-badge--paralyzed", label: "Posible paralización" };
    }
    if ((d.avance_fisico_pct && d.avance_financiero_pct && Math.abs(avFis - avFin) > 15) || varCosto > 20) {
      return { cls: "risk-badge--gap", label: "Alerta de brecha" };
    }
    return { cls: "risk-badge--normal", label: "Normal" };
  }

  function renderResultsTable() {
    const emptyEl = $("results-empty-state");
    const tableEl = $("results-table");
    const theadEl = $("results-thead");
    const tbodyEl = $("results-tbody");
    const pagBar = $("results-pagination-bar");
    if (!emptyEl || !tableEl || !theadEl || !tbodyEl) return;

    if (state.results.length === 0) {
      emptyEl.classList.remove("hidden");
      tableEl.classList.add("hidden");
      pagBar?.classList.add("hidden");
      return;
    }

    emptyEl.classList.add("hidden");
    tableEl.classList.remove("hidden");

    const cols = Array.from(new Set(["cui", ...getOrderedSelectedFields()]));
    const search = state.resultsSearch.trim().toLowerCase();

    const filtered = search
      ? state.results.filter((r) => {
          const text = `${r.cui} ${r.status} ${JSON.stringify(r.data || {})}`.toLowerCase();
          return text.includes(search);
        })
      : state.results;

    const totalPages = Math.max(1, Math.ceil(filtered.length / state.resultsPageSize));
    state.resultsPage = Math.min(Math.max(1, state.resultsPage), totalPages);
    const startIdx = (state.resultsPage - 1) * state.resultsPageSize;
    const pageRows = filtered.slice(startIdx, startIdx + state.resultsPageSize);

    theadEl.innerHTML = `
      <tr>
        ${cols.map((c) => `<th>${escapeHtml(getFieldLabel(c))}</th>`).join("")}
        <th>Indicador Ciudadano</th>
        <th>Estado</th>
        <th>Alertas</th>
      </tr>
    `;

    tbodyEl.innerHTML = pageRows
      .map((r) => {
        const risk = computeCitizenRisk(r);
        const statusCls = r.status === "ok" ? "status-text-ok" : "status-text-err";
        const statusLabel = r.status === "ok" ? "OK" : r.status === "no_data" ? "SIN DATOS" : "ERROR";
        const cells = cols
          .map((c) => {
            const val = r.data?.[c] ?? "";
            const isNum = /^[\d,.]+%?$/.test(String(val).trim());
            return `<td class="${isNum ? "num" : ""}">${escapeHtml(val || "—")}</td>`;
          })
          .join("");
        return `
          <tr>
            ${cells}
            <td><span class="risk-badge ${risk.cls}">${escapeHtml(risk.label)}</span></td>
            <td class="${statusCls}" title="${escapeHtml(r.error || "")}">${statusLabel}</td>
            <td class="num">${r.alertsClosed || 0}</td>
          </tr>
        `;
      })
      .join("");

    if (filtered.length > 0) {
      pagBar?.classList.remove("hidden");
      const endIdx = Math.min(filtered.length, startIdx + state.resultsPageSize);
      if ($("results-range-label")) {
        $("results-range-label").textContent = `${startIdx + 1}-${endIdx} de ${filtered.length}`;
      }
      if ($("results-page-label")) {
        $("results-page-label").textContent = `${state.resultsPage} / ${totalPages}`;
      }
    } else {
      pagBar?.classList.add("hidden");
    }
  }

  function initResultsAndActions() {
    $("start-extraction-btn")?.addEventListener("click", startExtraction);

    $("stop-extraction-btn")?.addEventListener("click", async () => {
      if (!state.currentJobId) return;
      try {
        await fetch(`${API_BASE}/api/scrape/cancel/${state.currentJobId}`, { method: "POST" });
        appendLog("Extracción detenida por el usuario.", "warn");
      } catch {
        // Ignorar error de red al cancelar
      } finally {
        state.eventSource?.close();
        state.eventSource = null;
        setRunningState(false);
      }
    });

    $("clear-log-btn")?.addEventListener("click", () => {
      if ($("extraction-log")) $("extraction-log").innerHTML = "";
    });

    $("export-xlsx-btn")?.addEventListener("click", () => {
      if (state.currentJobId) {
        window.open(`${API_BASE}/api/scrape/export/${state.currentJobId}?format=xlsx`, "_blank");
      }
    });

    $("export-csv-btn")?.addEventListener("click", () => {
      if (state.currentJobId) {
        window.open(`${API_BASE}/api/scrape/export/${state.currentJobId}?format=csv`, "_blank");
      }
    });

    $("export-python-config-btn")?.addEventListener("click", () => {
      const payload = {
        cuis: state.cuiQueue,
        selectedFields: getOrderedSelectedFields(),
        config: buildPayloadConfig()
      };
      const blob = new Blob([JSON.stringify(payload, null, 2)], { type: "application/json" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = "ssi_extraction_config.json";
      a.click();
      URL.revokeObjectURL(url);
    });

    $("results-search-input")?.addEventListener("input", (e) => {
      state.resultsSearch = e.target.value;
      state.resultsPage = 1;
      renderResultsTable();
    });

    $("results-page-size")?.addEventListener("change", (e) => {
      state.resultsPageSize = Number(e.target.value) || 25;
      state.resultsPage = 1;
      renderResultsTable();
    });

    $("results-prev-btn")?.addEventListener("click", () => {
      if (state.resultsPage > 1) {
        state.resultsPage--;
        renderResultsTable();
      }
    });

    $("results-next-btn")?.addEventListener("click", () => {
      state.resultsPage++;
      renderResultsTable();
    });
  }

  // =========================================================================
  // Inicialización
  // =========================================================================
  document.addEventListener("DOMContentLoaded", () => {
    initThemeAndLinks();
    initSectionControls();
    initCuiControls();
    initUiHelpers();
    initResultsAndActions();

    renderSectionTabs();
    renderSectionFields();
    renderCuiQueue();
    renderResultsTable();

    appendLog(
      `Plataforma lista (${API_BASE || window.location.origin}). Selecciona campos y CUIs para iniciar.`,
      "info"
    );
  });
})();