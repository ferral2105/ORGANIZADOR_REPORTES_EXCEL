/**
 * ORGANIZADOR DE REPORTES EXCEL — Lógica de interfaz visual
 * - Administrador completo de perfiles JSON independientes (FORMATO RD, FORMATO TRANSFERENCIA, FORMATO DS + personalizados)
 * - Encabezados de UNA SOLA FILA en REPORTE FINAL (sin encabezados agrupados ni celdas combinadas)
 * - Carga de archivos .xlsx, .xls y .xml
 * - Casillas de verificación (checkbox) para selección individual de columnas
 * - Reordenamiento estable (▲/▼, número directo, arrastrar y soltar) con renumeración automática
 * - Vista previa en vivo con banner institucional, indicadores KPI y filtros Excel
 */

const state = {
  sessionId: null,
  fileInfo: null,
  configs: [],
  activeConfigId: null,
  currentConfigId: null,
  themes: [],
  columns: [],
  rawExcelColumns: [],
  previewRows: [],
  columnSums: {},
  orderMode: "institucional", // 'institucional' | 'original' | 'personalizado'
  tableExpanded: false,
  options: {
    tema: "llamkasun",
    titulo_reporte: "",
    incluir_encabezado_superior: true,
    incluir_resumen_indicadores: true,
    incluir_correlativo: false,
    incluir_totales: false,
    zebra_striping: true,
    orientacion: "landscape",
    ajustar_una_pagina_ancho: true,
    repetir_encabezados: true,
  },
  filterMode: "all",
  searchQuery: "",
  previewLimit: 20,
  dragSourceColIndex: null,
  nameModalMode: null, // 'rename' | 'duplicate'
};

const els = {
  dropzone: document.getElementById("dropzone"),
  fileInput: document.getElementById("file-input"),
  sampleFilesList: document.getElementById("sample-files-list"),
  sheetSelectorWrap: document.getElementById("sheet-selector-wrap"),
  sheetSelect: document.getElementById("sheet-select"),
  fileStatsBar: document.getElementById("file-stats-bar"),
  fileSummaryPill: document.getElementById("file-summary-pill"),
  statFilename: document.getElementById("stat-filename"),
  statFormat: document.getElementById("stat-format"),
  statRecords: document.getElementById("stat-records"),
  statOrigCols: document.getElementById("stat-orig-cols"),
  statSelCols: document.getElementById("stat-sel-cols"),
  statActiveProfile: document.getElementById("stat-active-profile"),
  workspace: document.getElementById("workspace"),

  configSelect: document.getElementById("config-select"),
  configMetaInfo: document.getElementById("config-meta-info"),
  btnApplyConfig: document.getElementById("btn-apply-config"),
  btnSetDefault: document.getElementById("btn-set-default"),
  btnSaveCurrent: document.getElementById("btn-save-current"),
  btnCreateNew: document.getElementById("btn-create-new"),
  btnSaveAsNew: document.getElementById("btn-save-as-new"),
  btnDuplicateConfig: document.getElementById("btn-duplicate-config"),
  btnRenameConfig: document.getElementById("btn-rename-config"),
  btnResetProfile: document.getElementById("btn-reset-profile"),
  btnDeleteConfig: document.getElementById("btn-delete-config"),

  btnResetDefault: document.getElementById("btn-reset-default"),
  btnResetOriginal: document.getElementById("btn-reset-original"),
  orderModeBadge: document.getElementById("order-mode-badge"),
  columnsLiveSummary: document.getElementById("columns-live-summary"),
  colSearch: document.getElementById("col-search"),
  filterPills: document.querySelectorAll(".filter-pills .pill"),
  countAll: document.getElementById("count-all"),
  countSelected: document.getElementById("count-selected"),
  countUnselected: document.getElementById("count-unselected"),
  btnToggleExpand: document.getElementById("btn-toggle-expand"),
  btnPackSelected: document.getElementById("btn-pack-selected"),
  btnSelectAll: document.getElementById("btn-select-all"),
  btnDeselectAll: document.getElementById("btn-deselect-all"),
  columnTableWrap: document.getElementById("column-table-wrap"),
  columnsTbody: document.getElementById("columns-tbody"),

  optTitulo: document.getElementById("opt-titulo"),
  optTema: document.getElementById("opt-tema"),
  optOrientacion: document.getElementById("opt-orientacion"),
  optEncabezadoSuperior: document.getElementById("opt-encabezado-superior"),
  optResumenKpis: document.getElementById("opt-resumen-kpis"),
  optCorrelativo: document.getElementById("opt-correlativo"),
  optTotales: document.getElementById("opt-totales"),
  optZebra: document.getElementById("opt-zebra"),

  previewLimitSelect: document.getElementById("preview-limit-select"),
  btnExport: document.getElementById("btn-export"),
  previewBanner: document.getElementById("preview-banner"),
  previewTitleBar: document.getElementById("preview-title-bar"),
  previewSubtitleBar: document.getElementById("preview-subtitle-bar"),
  previewKpiBar: document.getElementById("preview-kpi-bar"),
  previewTable: document.getElementById("preview-table"),
  previewThead: document.getElementById("preview-thead"),
  previewTbody: document.getElementById("preview-tbody"),
  previewTfoot: document.getElementById("preview-tfoot"),
  tabOrigInfo: document.getElementById("tab-orig-info"),
  tabFinalInfo: document.getElementById("tab-final-info"),
  previewFooterNote: document.getElementById("preview-footer-note"),

  modalNewConfig: document.getElementById("modal-new-config"),
  modalTitle: document.getElementById("modal-title"),
  btnCloseModal: document.getElementById("btn-close-modal"),
  btnCancelModal: document.getElementById("btn-cancel-modal"),
  btnConfirmNewCfg: document.getElementById("btn-confirm-new-cfg"),
  newCfgName: document.getElementById("new-cfg-name"),
  newCfgDesc: document.getElementById("new-cfg-desc"),
  newCfgDefault: document.getElementById("new-cfg-default"),
  newCfgModeRadios: document.querySelectorAll('input[name="new-cfg-mode"]'),
  newCfgSourceWrap: document.getElementById("new-cfg-source-wrap"),
  newCfgSource: document.getElementById("new-cfg-source"),

  modalNameAction: document.getElementById("modal-name-action"),
  modalNameTitle: document.getElementById("modal-name-title"),
  modalNameHelp: document.getElementById("modal-name-help"),
  nameActionInput: document.getElementById("name-action-input"),
  btnCloseNameModal: document.getElementById("btn-close-name-modal"),
  btnCancelNameModal: document.getElementById("btn-cancel-name-modal"),
  btnConfirmNameModal: document.getElementById("btn-confirm-name-modal"),

  loadingOverlay: document.getElementById("loading-overlay"),
  loadingText: document.getElementById("loading-text"),
  toastContainer: document.getElementById("toast-container"),
};

// ---------------- Utilidades ----------------

function showLoading(message = "Procesando archivo...") {
  els.loadingText.textContent = message;
  els.loadingOverlay.classList.remove("hidden");
}

function hideLoading() {
  els.loadingOverlay.classList.add("hidden");
}

function showToast(message, type = "success") {
  const toast = document.createElement("div");
  toast.className = `toast ${type}`;
  toast.textContent = message;
  els.toastContainer.appendChild(toast);
  setTimeout(() => {
    toast.style.opacity = "0";
    toast.style.transition = "opacity 0.25s";
    setTimeout(() => toast.remove(), 260);
  }, 4600);
}

function deepClone(obj) {
  return JSON.parse(JSON.stringify(obj));
}

function escapeHtml(str) {
  return String(str ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function renumberColumns() {
  state.columns.forEach((col, idx) => {
    col.order = idx + 1;
  });
}

function getSelectedConfigObject() {
  const selId = els.configSelect.value || state.currentConfigId;
  return state.configs.find((c) => c.id === selId) || null;
}

function setOrderMode(mode) {
  state.orderMode = mode;
  const cfg = getSelectedConfigObject();
  const cfgName = cfg ? cfg.nombre : "Perfil";
  els.orderModeBadge.classList.remove("mode-institucional", "mode-original", "mode-personalizado");
  if (mode === "institucional") {
    els.orderModeBadge.classList.add("mode-institucional");
    els.orderModeBadge.textContent = `🏛 Orden del perfil: ${cfgName}`;
  } else if (mode === "original") {
    els.orderModeBadge.classList.add("mode-original");
    els.orderModeBadge.textContent = "📄 Orden original Excel";
  } else {
    els.orderModeBadge.classList.add("mode-personalizado");
    els.orderModeBadge.textContent = `✏️ Orden personalizado (${cfgName})`;
  }
}

// ---------------- Inicialización ----------------

async function initApp() {
  try {
    const res = await fetch("/api/init");
    const data = await res.json();
    state.configs = data.configuraciones || [];
    state.activeConfigId = data.active_config_id;
    state.currentConfigId = data.active_config_id;
    state.themes = data.themes || [];

    renderThemeSelect();
    renderConfigSelect();
    renderSampleFiles(data.sample_files || []);
  } catch (err) {
    showToast("No se pudo inicializar la aplicación: " + err.message, "error");
  }
}

function renderThemeSelect() {
  els.optTema.innerHTML = "";
  state.themes.forEach((t) => {
    const opt = document.createElement("option");
    opt.value = t.id;
    opt.textContent = t.name;
    els.optTema.appendChild(opt);
  });
}

function renderConfigSelect() {
  els.configSelect.innerHTML = "";
  state.configs.forEach((cfg) => {
    const opt = document.createElement("option");
    opt.value = cfg.id;
    const star = cfg.id === state.activeConfigId ? "★ " : "";
    const tag = cfg.es_sistema ? " [Sistema]" : " [Personalizada]";
    const colCount = (cfg.columnas || []).filter((c) => c.selected !== false).length;
    opt.textContent = `${star}${cfg.nombre}${tag} (${colCount} cols)`;
    if (cfg.id === state.currentConfigId) {
      opt.selected = true;
    }
    els.configSelect.appendChild(opt);
  });
  updateConfigMetaAndButtons();
}

function updateConfigMetaAndButtons() {
  const cfg = getSelectedConfigObject();
  if (!cfg) {
    els.configMetaInfo.textContent = "Sin perfiles disponibles";
    return;
  }
  const colCount = (cfg.columnas || []).filter((c) => c.selected !== false).length;
  const prot = cfg.es_sistema ? "Sistema · Protegida contra eliminación" : "Personalizada · Editable y eliminable";
  const upd = cfg.actualizado_en || "—";
  els.configMetaInfo.textContent = `${colCount} columnas configuradas · Última modificación: ${upd} · ${prot}`;

  if (els.statActiveProfile) {
    els.statActiveProfile.textContent = cfg.nombre;
  }

  // Proteger FORMATO RD, FORMATO TRANSFERENCIA y FORMATO DS contra eliminación accidental y renombrado del nombre oficial
  els.btnDeleteConfig.disabled = !!cfg.es_sistema;
  els.btnRenameConfig.disabled = !!cfg.es_sistema;
  els.btnSaveCurrent.disabled = !state.sessionId;
  els.btnSaveAsNew.disabled = !state.sessionId;
  els.btnApplyConfig.disabled = !state.sessionId;
}

function renderSampleFiles(files) {
  if (!files.length) {
    els.sampleFilesList.innerHTML = `<span class="muted small">No se encontraron archivos en la carpeta pruebas/.</span>`;
    return;
  }
  els.sampleFilesList.innerHTML = "";
  files.forEach((f) => {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "sample-btn";
    btn.innerHTML = `📄 <span>${escapeHtml(f.name)}</span> <span class="size-tag">(${f.size_kb} KB)</span>`;
    btn.addEventListener("click", () => loadSampleFile(f.name));
    els.sampleFilesList.appendChild(btn);
  });
}

// ---------------- Carga de archivo Excel / XML ----------------

async function uploadFile(file) {
  const formData = new FormData();
  formData.append("file", file);
  const targetCfg = els.configSelect.value || state.activeConfigId;
  if (targetCfg) {
    formData.append("config_id", targetCfg);
  }
  showLoading(`Analizando "${file.name}"...`);
  try {
    const res = await fetch("/api/upload", { method: "POST", body: formData });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || "Error al cargar el archivo.");
    hydrateSession(data);
    showToast(
      `"${data.file_info.file_name}" cargado (${data.file_info.total_records.toLocaleString("es-PE")} registros, ${data.file_info.total_columns} encabezados) con perfil "${data.applied_config.config_name}".`
    );
  } catch (err) {
    showToast(err.message, "error");
  } finally {
    hideLoading();
  }
}

async function loadSampleFile(sampleName) {
  const formData = new FormData();
  formData.append("sample_file", sampleName);
  const targetCfg = els.configSelect.value || state.activeConfigId;
  if (targetCfg) {
    formData.append("config_id", targetCfg);
  }
  showLoading(`Cargando "${sampleName}"...`);
  try {
    const res = await fetch("/api/upload", { method: "POST", body: formData });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || "Error al cargar archivo de prueba.");
    hydrateSession(data);
    showToast(
      `"${sampleName}" cargado (${data.file_info.total_records.toLocaleString("es-PE")} registros, ${data.file_info.total_columns} encabezados) con perfil "${data.applied_config.config_name}".`
    );
  } catch (err) {
    showToast(err.message, "error");
  } finally {
    hideLoading();
  }
}

function syncOptionsUI(optsObj) {
  state.options = {
    tema: optsObj?.tema || "llamkasun",
    titulo_reporte: optsObj?.titulo_reporte || "",
    incluir_encabezado_superior: optsObj?.incluir_encabezado_superior !== false,
    incluir_resumen_indicadores: optsObj?.incluir_resumen_indicadores !== false,
    incluir_correlativo: !!optsObj?.incluir_correlativo,
    incluir_totales: !!optsObj?.incluir_totales,
    zebra_striping: optsObj?.zebra_striping !== false,
    orientacion: optsObj?.orientacion || "landscape",
    ajustar_una_pagina_ancho: optsObj?.ajustar_una_pagina_ancho !== false,
    repetir_encabezados: optsObj?.repetir_encabezados !== false,
  };

  els.optTitulo.value = state.options.titulo_reporte;
  els.optTema.value = state.options.tema;
  els.optOrientacion.value = state.options.orientacion;
  els.optEncabezadoSuperior.checked = state.options.incluir_encabezado_superior;
  els.optResumenKpis.checked = state.options.incluir_resumen_indicadores;
  els.optCorrelativo.checked = state.options.incluir_correlativo;
  els.optTotales.checked = state.options.incluir_totales;
  els.optZebra.checked = state.options.zebra_striping;
}

function hydrateSession(data) {
  state.sessionId = data.session_id;
  state.fileInfo = data.file_info;
  state.rawExcelColumns = data.raw_excel_columns || [];
  state.previewRows = data.preview_rows || [];
  state.columnSums = data.column_sums || {};
  state.columns = deepClone(data.columns || []);
  renumberColumns();

  state.filterMode = "all";
  state.searchQuery = "";
  els.colSearch.value = "";
  els.filterPills.forEach((b) => b.classList.toggle("active", b.dataset.filter === "all"));

  state.currentConfigId = data.applied_config.config_id;
  syncOptionsUI(data.applied_config.opciones);

  if (state.fileInfo.sheet_names && state.fileInfo.sheet_names.length > 1) {
    els.sheetSelect.innerHTML = "";
    state.fileInfo.sheet_names.forEach((sn) => {
      const opt = document.createElement("option");
      opt.value = sn;
      opt.textContent = sn;
      if (sn === state.fileInfo.sheet_name) opt.selected = true;
      els.sheetSelect.appendChild(opt);
    });
    els.sheetSelectorWrap.classList.remove("hidden");
  } else {
    els.sheetSelectorWrap.classList.add("hidden");
  }

  els.statFilename.textContent = state.fileInfo.file_name;
  els.statFormat.textContent = state.fileInfo.source_format_label || "Excel (.xlsx)";
  els.statRecords.textContent = state.fileInfo.total_records.toLocaleString("es-PE");
  els.statOrigCols.textContent = state.fileInfo.total_columns;
  els.statActiveProfile.textContent = data.applied_config.config_name;

  els.fileSummaryPill.textContent = `✓ ${state.fileInfo.file_name}`;
  els.fileSummaryPill.classList.remove("hidden");
  els.fileStatsBar.classList.remove("hidden");
  els.workspace.classList.remove("hidden");

  renderConfigSelect();
  setOrderMode(data.applied_config.order_mode || "institucional");
  renderAll();
}

// ---------------- Tabla de columnas ----------------

function renderAll() {
  updateCounts();
  renderColumnsTable();
  renderPreview();
}

function updateCounts() {
  const total = state.columns.length;
  const sel = state.columns.filter((c) => c.selected).length;
  const unsel = total - sel;
  els.countAll.textContent = total;
  els.countSelected.textContent = sel;
  els.countUnselected.textContent = unsel;
  els.statSelCols.textContent = sel + (state.options.incluir_correlativo ? " (+N°)" : "");
  els.btnExport.disabled = sel === 0;

  const visibleCount = getVisibleColumns().length;
  els.columnsLiveSummary.textContent =
    `Mostrando ${visibleCount} de ${total} encabezados originales · ${sel} marcados para REPORTE FINAL · ${unsel} disponibles sin marcar`;
}

function getVisibleColumns() {
  const q = state.searchQuery.trim().toLowerCase();
  return state.columns.filter((col) => {
    if (state.filterMode === "selected" && !col.selected) return false;
    if (state.filterMode === "unselected" && col.selected) return false;
    if (q) {
      const matchOrig = (col.original_header || "").toLowerCase().includes(q);
      const matchFinal = (col.final_header || "").toLowerCase().includes(q);
      if (!matchOrig && !matchFinal) return false;
    }
    return true;
  });
}

function moveColumnByDelta(colIndex, delta) {
  const pos = state.columns.findIndex((c) => c.col_index === colIndex);
  if (pos === -1) return;
  const targetPos = pos + delta;
  if (targetPos < 0 || targetPos >= state.columns.length) return;
  const [moved] = state.columns.splice(pos, 1);
  state.columns.splice(targetPos, 0, moved);
  renumberColumns();
  setOrderMode("personalizado");
  renderAll();
}

function moveColumnToOrder(colIndex, newOrderNumber) {
  const pos = state.columns.findIndex((c) => c.col_index === colIndex);
  if (pos === -1) return;
  const clamped = Math.max(1, Math.min(state.columns.length, Math.floor(newOrderNumber)));
  const targetPos = clamped - 1;
  if (targetPos === pos) {
    renderColumnsTable();
    return;
  }
  const [moved] = state.columns.splice(pos, 1);
  state.columns.splice(targetPos, 0, moved);
  renumberColumns();
  setOrderMode("personalizado");
  renderAll();
}

function moveColumnRelativeToTarget(sourceColIndex, targetColIndex, insertAfter) {
  if (sourceColIndex === targetColIndex) return;
  const srcPos = state.columns.findIndex((c) => c.col_index === sourceColIndex);
  if (srcPos === -1) return;
  const [moved] = state.columns.splice(srcPos, 1);
  let tgtPos = state.columns.findIndex((c) => c.col_index === targetColIndex);
  if (tgtPos === -1) {
    state.columns.push(moved);
  } else {
    if (insertAfter) tgtPos += 1;
    state.columns.splice(tgtPos, 0, moved);
  }
  renumberColumns();
  setOrderMode("personalizado");
  renderAll();
}

function renderColumnsTable() {
  const visible = getVisibleColumns();
  const totalCount = state.columns.length;
  els.columnsTbody.innerHTML = "";

  if (!visible.length) {
    const tr = document.createElement("tr");
    tr.innerHTML = `<td colspan="7" style="text-align:center; padding:24px; color:#64748b;">No hay columnas que coincidan con el filtro actual.</td>`;
    els.columnsTbody.appendChild(tr);
    return;
  }

  const frag = document.createDocumentFragment();

  visible.forEach((col) => {
    const tr = document.createElement("tr");
    tr.className = col.selected ? "row-selected" : "row-unselected";
    tr.dataset.colIndex = String(col.col_index);
    tr.draggable = true;

    const sampleStr = (col.sample_values || [])
      .filter((v) => v !== "" && v !== null && v !== undefined)
      .slice(0, 2)
      .map((v) => String(v).slice(0, 36))
      .join(" | ");

    const widthDisplay = col.width !== null && col.width !== undefined && col.width !== "" ? col.width : "";

    tr.innerHTML = `
      <td class="w-sel">
        <input
          type="checkbox"
          class="col-checkbox"
          ${col.selected ? "checked" : ""}
          aria-label="Incluir columna ${escapeHtml(col.original_header)} en REPORTE FINAL"
        />
      </td>
      <td class="w-drag">
        <span class="drag-handle" title="Arrastre para mover esta columna">⠿</span>
      </td>
      <td class="w-order">
        <div class="order-cell">
          <input type="number" class="order-input" min="1" max="${totalCount}" value="${col.order}" aria-label="Orden de ${escapeHtml(col.original_header)}" />
          <button type="button" class="move-btn btn-up" title="Subir posición" ${col.order === 1 ? "disabled" : ""}>▲</button>
          <button type="button" class="move-btn btn-down" title="Bajar posición" ${col.order === totalCount ? "disabled" : ""}>▼</button>
        </div>
      </td>
      <td class="w-orig">
        <span class="orig-header-name" title="${escapeHtml(col.original_header)}">${escapeHtml(col.original_header)}</span>
        ${sampleStr ? `<span class="orig-sample" title="${escapeHtml(sampleStr)}">Ej: ${escapeHtml(sampleStr)}</span>` : ""}
      </td>
      <td class="w-final">
        <input type="text" class="cell-input final-input" value="${escapeHtml(col.final_header)}" placeholder="Encabezado final..." />
      </td>
      <td class="w-fmt">
        <select class="cell-select fmt-select">
          <option value="auto" ${col.format === "auto" ? "selected" : ""}>Automático</option>
          <option value="text" ${col.format === "text" ? "selected" : ""}>Texto</option>
          <option value="code" ${col.format === "code" ? "selected" : ""}>Código (00...)</option>
          <option value="currency" ${col.format === "currency" ? "selected" : ""}>Moneda (S/)</option>
          <option value="integer" ${col.format === "integer" ? "selected" : ""}>Entero</option>
          <option value="date" ${col.format === "date" ? "selected" : ""}>Fecha</option>
        </select>
      </td>
      <td class="w-width">
        <input type="number" class="width-input" min="6" max="80" step="1" value="${escapeHtml(widthDisplay)}" placeholder="Auto" title="Ancho en Excel (dejar vacío para automático)" />
      </td>
    `;

    const chk = tr.querySelector(".col-checkbox");
    chk.addEventListener("change", () => {
      col.selected = chk.checked;
      tr.className = col.selected ? "row-selected" : "row-unselected";
      setOrderMode("personalizado");
      if (state.filterMode === "all") {
        updateCounts();
        renderPreview();
      } else {
        renderAll();
      }
    });

    tr.querySelector(".btn-up").addEventListener("click", () => moveColumnByDelta(col.col_index, -1));
    tr.querySelector(".btn-down").addEventListener("click", () => moveColumnByDelta(col.col_index, 1));

    const orderInput = tr.querySelector(".order-input");
    orderInput.addEventListener("change", () => {
      const val = parseInt(orderInput.value, 10);
      if (!isNaN(val)) {
        moveColumnToOrder(col.col_index, val);
      } else {
        orderInput.value = col.order;
      }
    });
    orderInput.addEventListener("keydown", (e) => {
      if (e.key === "Enter") {
        e.preventDefault();
        orderInput.blur();
      }
    });

    tr.querySelector(".final-input").addEventListener("input", (e) => {
      col.final_header = e.target.value;
      setOrderMode("personalizado");
      renderPreview();
    });

    tr.querySelector(".fmt-select").addEventListener("change", (e) => {
      col.format = e.target.value;
      setOrderMode("personalizado");
      renderPreview();
    });

    tr.querySelector(".width-input").addEventListener("change", (e) => {
      const v = parseFloat(e.target.value);
      col.width = !isNaN(v) && v >= 6 ? Math.min(80, v) : null;
      setOrderMode("personalizado");
    });

    tr.querySelectorAll("input, select, button").forEach((inp) => {
      inp.addEventListener("mousedown", (e) => e.stopPropagation());
    });

    tr.addEventListener("dragstart", (e) => {
      state.dragSourceColIndex = col.col_index;
      tr.classList.add("dragging");
      e.dataTransfer.effectAllowed = "move";
      e.dataTransfer.setData("text/plain", String(col.col_index));
    });
    tr.addEventListener("dragend", () => {
      state.dragSourceColIndex = null;
      tr.classList.remove("dragging");
      els.columnsTbody.querySelectorAll("tr").forEach((r) => {
        r.classList.remove("drag-over-top", "drag-over-bottom");
      });
    });
    tr.addEventListener("dragover", (e) => {
      if (state.dragSourceColIndex === null || state.dragSourceColIndex === col.col_index) return;
      e.preventDefault();
      e.dataTransfer.dropEffect = "move";
      const rect = tr.getBoundingClientRect();
      const isAfter = e.clientY > rect.top + rect.height / 2;
      tr.classList.toggle("drag-over-bottom", isAfter);
      tr.classList.toggle("drag-over-top", !isAfter);
    });
    tr.addEventListener("dragleave", () => {
      tr.classList.remove("drag-over-top", "drag-over-bottom");
    });
    tr.addEventListener("drop", (e) => {
      e.preventDefault();
      const rect = tr.getBoundingClientRect();
      const isAfter = e.clientY > rect.top + rect.height / 2;
      tr.classList.remove("drag-over-top", "drag-over-bottom");
      if (state.dragSourceColIndex !== null) {
        moveColumnRelativeToTarget(state.dragSourceColIndex, col.col_index, isAfter);
      }
    });

    frag.appendChild(tr);
  });

  els.columnsTbody.appendChild(frag);
}

// ---------------- Vista previa en vivo (UNA SOLA FILA DE ENCABEZADOS) ----------------

function formatPreviewValue(val, fmt) {
  if (val === null || val === undefined || val === "") {
    if (fmt === "currency") return { text: "", align: "align-right" };
    if (fmt === "code" || fmt === "integer" || fmt === "date") return { text: "", align: "align-center" };
    return { text: "", align: "align-left" };
  }
  if (fmt === "code") return { text: String(val), align: "align-center" };
  if (fmt === "currency") {
    const num = Number(val);
    if (!isNaN(num) && val !== "") {
      return {
        text: "S/ " + num.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 }),
        align: "align-right",
      };
    }
  }
  if (fmt === "integer") {
    const num = Number(val);
    if (!isNaN(num) && val !== "") {
      return { text: Math.round(num).toLocaleString("en-US"), align: "align-center" };
    }
  }
  if (fmt === "date") return { text: String(val), align: "align-center" };

  if (typeof val === "number") {
    return {
      text: Number.isInteger(val) ? val.toLocaleString("en-US") : val.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 }),
      align: Number.isInteger(val) ? "align-center" : "align-right",
    };
  }
  return { text: String(val), align: "align-left" };
}

function normKeyJs(text) {
  return String(text || "")
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .toUpperCase()
    .trim();
}

function renderPreviewKpis(effectiveCols) {
  if (!state.options.incluir_resumen_indicadores || !effectiveCols.length) {
    els.previewKpiBar.classList.add("hidden");
    els.previewKpiBar.innerHTML = "";
    return;
  }

  const totalRecs = state.fileInfo?.total_records || 0;
  const cards = [{ label: "TOTAL DE REGISTROS", value: totalRecs.toLocaleString("en-US") }];

  const findSum = (predicate) => {
    const col = effectiveCols.find((c) => !c.isCorrelativo && predicate(normKeyJs(c.original_header), normKeyJs(c.final_header)));
    if (!col) return null;
    const val = state.columnSums[String(col.col_index)];
    return typeof val === "number" ? val : 0;
  };

  const aporte = findSum((o, f) => o === "TOTALAPORTEPROGRAMA" || o === "APORTEDELPROGRAMA" || (f.includes("APORTE") && f.includes("PROGRAMA")));
  if (aporte !== null) {
    cards.push({
      label: "TOTAL APORTE DEL PROGRAMA",
      value: "S/ " + aporte.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 }),
    });
  }

  const cofin = findSum((o, f) => o === "TOTALCOFINANCIADO" || o === "COFINANCIAMIENTO" || f.includes("COFINANCIAMIENTO") || f.includes("COFINANCIADO"));
  if (cofin !== null) {
    cards.push({
      label: "TOTAL COFINANCIAMIENTO",
      value: "S/ " + cofin.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 }),
    });
  }

  const empleos = findSum((o, f) => o === "NUME_EMPLEOS_PROGRAMADOS" || f.includes("EMPLEO"));
  if (empleos !== null) {
    cards.push({
      label: "TOTAL EMPLEOS PROGRAMADOS",
      value: Math.round(empleos).toLocaleString("en-US"),
    });
  }

  els.previewKpiBar.innerHTML = cards
    .map(
      (c) => `
      <div class="excel-kpi-card">
        <div class="excel-kpi-card-label">${escapeHtml(c.label)}</div>
        <div class="excel-kpi-card-val">${escapeHtml(c.value)}</div>
      </div>`
    )
    .join("");
  els.previewKpiBar.classList.remove("hidden");
}

function renderPreview() {
  const selectedCols = state.columns.filter((c) => c.selected);

  if (state.fileInfo) {
    els.tabOrigInfo.textContent = `(${state.fileInfo.total_columns} cols × ${state.fileInfo.total_records.toLocaleString("es-PE")} reg.)`;
  }
  const effectiveCols = [];
  if (state.options.incluir_correlativo) {
    effectiveCols.push({
      isCorrelativo: true,
      col_index: null,
      original_header: "N°",
      final_header: "N°",
      format: "integer",
    });
  }
  selectedCols.forEach((c) => effectiveCols.push({ ...c, isCorrelativo: false }));

  els.tabFinalInfo.textContent = `(${effectiveCols.length} cols × ${(state.fileInfo?.total_records || 0).toLocaleString("es-PE")} reg.)`;
  els.previewTable.className = `excel-preview-table theme-${state.options.tema || "llamkasun"} ${state.options.zebra_striping ? "zebra" : ""}`;

  if (state.options.incluir_encabezado_superior && selectedCols.length) {
    const titulo = (state.options.titulo_reporte || "").trim() ||
      (state.fileInfo?.detected_title || "REPORTE DE ACTIVIDADES DE INTERVENCIÓN INMEDIATA / PROYECTOS DE INVERSIÓN");
    const now = new Date();
    const pad = (n) => String(n).padStart(2, "0");
    const fechaTxt = `${pad(now.getDate())}/${pad(now.getMonth() + 1)}/${now.getFullYear()} ${pad(now.getHours())}:${pad(now.getMinutes())}`;
    els.previewTitleBar.textContent = titulo;
    els.previewSubtitleBar.textContent = `Programa: Llamkasun Perú   |   Fecha de generación: ${fechaTxt}`;
    els.previewBanner.classList.remove("hidden");
  } else {
    els.previewBanner.classList.add("hidden");
  }

  renderPreviewKpis(effectiveCols);

  els.previewThead.innerHTML = "";
  els.previewTbody.innerHTML = "";
  els.previewTfoot.innerHTML = "";

  if (!selectedCols.length) {
    const cfg = getSelectedConfigObject();
    const hint = cfg && !(cfg.columnas || []).length
      ? `El perfil "${cfg.nombre}" aún no tiene columnas configuradas. Marque las casillas que necesita en el Paso 2 y presione "💾 Guardar cambios".`
      : `Marque al menos una casilla en el Paso 2 para visualizar la vista previa de la Hoja 2 (REPORTE FINAL).`;
    els.previewTbody.innerHTML = `<tr><td class="empty-preview">${escapeHtml(hint)}</td></tr>`;
    els.previewFooterNote.textContent = "Sin columnas marcadas";
    return;
  }

  // UNA SOLA FILA DE ENCABEZADOS (azul oscuro, texto blanco centrado, filtro Excel)
  const trTop = document.createElement("tr");
  trTop.className = "hdr-top";
  effectiveCols.forEach((col) => {
    const th = document.createElement("th");
    th.innerHTML = `${escapeHtml(col.final_header || col.original_header)}<span class="filter-arrow" title="Filtro Excel activo">▾</span>`;
    trTop.appendChild(th);
  });
  els.previewThead.appendChild(trTop);

  const rowsToShow = state.previewRows.slice(0, state.previewLimit);
  const bodyFrag = document.createDocumentFragment();
  rowsToShow.forEach((rowObj, idx) => {
    const tr = document.createElement("tr");
    effectiveCols.forEach((col) => {
      const td = document.createElement("td");
      const rawVal = col.isCorrelativo ? idx + 1 : rowObj[String(col.col_index)];
      const formatted = formatPreviewValue(rawVal, col.format);
      td.className = formatted.align;
      td.textContent = formatted.text;
      td.title = formatted.text;
      tr.appendChild(td);
    });
    bodyFrag.appendChild(tr);
  });
  els.previewTbody.appendChild(bodyFrag);

  const nonSummable = new Set(["N°", "N", "NO", "NRO", "NRO.", "ITEM", "ORDEN"]);
  if (state.options.incluir_totales && rowsToShow.length) {
    const trFoot = document.createElement("tr");
    effectiveCols.forEach((col, cIdx) => {
      const td = document.createElement("td");
      const hKey = String(col.final_header || col.original_header || "").trim().toUpperCase();
      const canSum = !col.isCorrelativo && !nonSummable.has(hKey);
      const fullSum = col.col_index ? state.columnSums[String(col.col_index)] : null;
      if (cIdx === 0) {
        td.textContent = "TOTAL";
        td.className = "align-center";
      } else if (canSum && col.format === "currency" && typeof fullSum === "number") {
        td.textContent = "S/ " + fullSum.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
        td.className = "align-right";
      } else if (canSum && col.format === "integer" && typeof fullSum === "number") {
        td.textContent = Math.round(fullSum).toLocaleString("en-US");
        td.className = "align-center";
      } else {
        td.textContent = "";
      }
      trFoot.appendChild(td);
    });
    els.previewTfoot.appendChild(trFoot);
  }

  const totalRecs = state.fileInfo?.total_records || 0;
  els.previewFooterNote.textContent = `Mostrando ${rowsToShow.length} de ${totalRecs.toLocaleString("es-PE")} registros reales · Encabezado único con filtros Excel activos.`;
}

// ---------------- Administración de Configuraciones ----------------

function buildColumnsPayloadForSave() {
  const selected = state.columns.filter((c) => c.selected);
  return selected.map((c, idx) => ({
    original_header: c.original_header,
    aliases: [],
    final_header: (c.final_header || c.original_header).trim(),
    format: c.format || "auto",
    width: c.width || null,
    selected: true,
    order: idx + 1,
  }));
}

function applyAppliedConfigResponse(data) {
  state.currentConfigId = data.applied_config.config_id;
  state.columns = deepClone(data.columns || []);
  renumberColumns();
  syncOptionsUI(data.applied_config.opciones);
  renderConfigSelect();
  setOrderMode(data.applied_config.order_mode || "institucional");
  renderAll();
}

async function applySelectedConfig(configId, sheetNameOverride = null) {
  state.currentConfigId = configId;
  updateConfigMetaAndButtons();
  if (!state.sessionId) return;

  showLoading("Cargando parámetros de la configuración...");
  try {
    const res = await fetch(`/api/session/${state.sessionId}/apply-config`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        config_id: configId,
        sheet_name: sheetNameOverride || state.fileInfo?.sheet_name,
      }),
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || "Error al aplicar configuración.");

    if (data.file_info) {
      hydrateSession(data);
    } else {
      applyAppliedConfigResponse(data);
    }
    const selCount = state.columns.filter((c) => c.selected).length;
    showToast(`Configuración "${data.applied_config.config_name}" aplicada (${selCount} columnas seleccionadas).`, "info");
  } catch (err) {
    showToast(err.message, "error");
  } finally {
    hideLoading();
  }
}

async function saveChangesToCurrentConfig() {
  if (!state.sessionId) return;
  const cfgId = els.configSelect.value;
  const cfgObj = state.configs.find((c) => c.id === cfgId);
  const colsPayload = buildColumnsPayloadForSave();

  try {
    const res = await fetch(`/api/configs/${encodeURIComponent(cfgId)}`, {
      method: "PUT",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        columnas: colsPayload,
        opciones: state.options,
      }),
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || "No se pudo guardar la configuración.");
    state.configs = data.all.configuraciones;
    state.activeConfigId = data.all.active_config_id;
    state.currentConfigId = cfgId;
    renderConfigSelect();
    setOrderMode(cfgObj?.id === "formato_rd" ? "institucional" : "personalizado");
    showToast(data.message);
  } catch (err) {
    showToast(err.message, "error");
  }
}

function openNewConfigModal(defaultMode = "current") {
  els.modalTitle.textContent =
    defaultMode === "current" ? "Guardar como nueva configuración" : "Crear nueva configuración";
  els.newCfgName.value = "";
  els.newCfgDesc.value = "";
  els.newCfgDefault.checked = true;

  // Poblar selector de configuración base
  els.newCfgSource.innerHTML = "";
  state.configs.forEach((c) => {
    const opt = document.createElement("option");
    opt.value = c.id;
    opt.textContent = c.nombre;
    if (c.id === (els.configSelect.value || state.currentConfigId)) opt.selected = true;
    els.newCfgSource.appendChild(opt);
  });

  // Si no hay archivo cargado, "current" no tiene sentido -> usar "from_config" o "blank"
  const effectiveMode = !state.sessionId && defaultMode === "current" ? "blank" : defaultMode;
  els.newCfgModeRadios.forEach((r) => {
    if (r.value === "current") {
      r.disabled = !state.sessionId;
    }
    r.checked = r.value === effectiveMode;
  });
  els.newCfgSourceWrap.classList.toggle("hidden", effectiveMode !== "from_config");

  els.modalNewConfig.classList.remove("hidden");
  setTimeout(() => els.newCfgName.focus(), 50);
}

function closeNewConfigModal() {
  els.modalNewConfig.classList.add("hidden");
}

async function confirmCreateNewConfig() {
  const nombre = els.newCfgName.value.trim();
  if (!nombre) {
    showToast("Ingrese un nombre para la nueva configuración.", "error");
    els.newCfgName.focus();
    return;
  }

  const mode = Array.from(els.newCfgModeRadios).find((r) => r.checked)?.value || "current";
  const payload = {
    nombre,
    descripcion: els.newCfgDesc.value.trim(),
    mode,
    source_config_id: mode === "from_config" ? els.newCfgSource.value : null,
    columnas: mode === "current" ? buildColumnsPayloadForSave() : [],
    opciones: state.options,
    activar: els.newCfgDefault.checked,
  };

  try {
    const res = await fetch("/api/configs", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || "Error al crear la nueva configuración.");

    state.configs = data.all.configuraciones;
    state.activeConfigId = data.all.active_config_id;
    state.currentConfigId = data.config.id;
    renderConfigSelect();
    closeNewConfigModal();
    showToast(data.message);

    // Aplicar inmediatamente el nuevo perfil sobre el archivo cargado
    if (state.sessionId) {
      await applySelectedConfig(data.config.id);
    }
  } catch (err) {
    showToast(err.message, "error");
  }
}

function openNameActionModal(mode) {
  const cfg = getSelectedConfigObject();
  if (!cfg) return;
  if (mode === "rename" && cfg.es_sistema) {
    showToast(`"${cfg.nombre}" es una configuración del sistema. Use "Duplicar" para crear una copia con otro nombre.`, "info");
    return;
  }

  state.nameModalMode = mode;
  if (mode === "rename") {
    els.modalNameTitle.textContent = `Cambiar nombre de "${cfg.nombre}"`;
    els.modalNameHelp.textContent = "El cambio de nombre aplica únicamente a este perfil personalizado.";
    els.nameActionInput.value = cfg.nombre;
  } else {
    els.modalNameTitle.textContent = `Duplicar "${cfg.nombre}"`;
    els.modalNameHelp.textContent = "Se creará un perfil independiente con todas las columnas, encabezados, orden y formatos del perfil origen.";
    els.nameActionInput.value = `${cfg.nombre} (Copia)`;
  }
  els.modalNameAction.classList.remove("hidden");
  setTimeout(() => {
    els.nameActionInput.focus();
    els.nameActionInput.select();
  }, 50);
}

function closeNameActionModal() {
  els.modalNameAction.classList.add("hidden");
  state.nameModalMode = null;
}

async function confirmNameActionModal() {
  const cfg = getSelectedConfigObject();
  if (!cfg) return;
  const newName = els.nameActionInput.value.trim();
  if (!newName) {
    showToast("Ingrese un nombre válido.", "error");
    return;
  }

  try {
    if (state.nameModalMode === "rename") {
      const res = await fetch(`/api/configs/${encodeURIComponent(cfg.id)}/rename`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ nombre: newName }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || "No se pudo cambiar el nombre.");
      state.configs = data.all.configuraciones;
      state.currentConfigId = data.config.id;
      renderConfigSelect();
      setOrderMode(state.orderMode);
      closeNameActionModal();
      showToast(data.message);
    } else if (state.nameModalMode === "duplicate") {
      const res = await fetch(`/api/configs/${encodeURIComponent(cfg.id)}/duplicate`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ nombre: newName, activar: true }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || "No se pudo duplicar la configuración.");
      state.configs = data.all.configuraciones;
      state.activeConfigId = data.all.active_config_id;
      state.currentConfigId = data.config.id;
      renderConfigSelect();
      closeNameActionModal();
      showToast(data.message);
      if (state.sessionId) {
        await applySelectedConfig(data.config.id);
      }
    }
  } catch (err) {
    showToast(err.message, "error");
  }
}

async function resetSelectedProfileDefaults() {
  const cfg = getSelectedConfigObject();
  if (!cfg) return;
  const confirmMsg = cfg.es_sistema
    ? `¿Desea recuperar los valores predeterminados originales de "${cfg.nombre}"?`
    : `¿Desea recargar la última versión guardada de "${cfg.nombre}" descartando cambios no guardados?`;
  if (!confirm(confirmMsg)) return;

  try {
    if (state.sessionId) {
      const res = await fetch(`/api/session/${state.sessionId}/reset-institutional`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ config_id: cfg.id, persist: !!cfg.es_sistema }),
      });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || "No se pudieron recuperar los valores predeterminados.");
      if (data.all) {
        state.configs = data.all.configuraciones;
        state.activeConfigId = data.all.active_config_id;
      }
      applyAppliedConfigResponse(data);
      showToast(`Valores predeterminados de "${cfg.nombre}" recuperados.`, "info");
    } else {
      const res = await fetch(`/api/configs/${encodeURIComponent(cfg.id)}/reset`, { method: "POST" });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || "Error al restaurar.");
      state.configs = data.all.configuraciones;
      renderConfigSelect();
      showToast(data.message, "info");
    }
  } catch (err) {
    showToast(err.message, "error");
  }
}

async function setSelectedAsDefault() {
  const cfgId = els.configSelect.value;
  try {
    const res = await fetch(`/api/configs/${encodeURIComponent(cfgId)}/activate`, { method: "POST" });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || "No se pudo cambiar la configuración predeterminada.");
    state.activeConfigId = data.active_config_id;
    renderConfigSelect();
    showToast(data.message);
  } catch (err) {
    showToast(err.message, "error");
  }
}

async function deleteSelectedConfig() {
  const cfg = getSelectedConfigObject();
  if (!cfg || cfg.es_sistema) return;
  if (!confirm(`¿Está seguro de eliminar permanentemente la configuración personalizada "${cfg.nombre}"?`)) return;

  try {
    const res = await fetch(`/api/configs/${encodeURIComponent(cfg.id)}`, { method: "DELETE" });
    const data = await res.json();
    if (!res.ok) throw new Error(data.error || "No se pudo eliminar.");
    state.configs = data.all.configuraciones;
    state.activeConfigId = data.all.active_config_id;
    state.currentConfigId = state.activeConfigId;
    renderConfigSelect();
    showToast(data.message, "info");
    if (state.sessionId) {
      await applySelectedConfig(state.currentConfigId);
    }
  } catch (err) {
    showToast(err.message, "error");
  }
}

// ---------------- Exportación de REPORTE_ORGANIZADO.xlsx ----------------

async function exportExcel() {
  if (!state.sessionId) return;
  const selected = state.columns.filter((c) => c.selected);
  if (!selected.length) {
    showToast("Marque al menos una columna para generar REPORTE_ORGANIZADO.xlsx.", "error");
    return;
  }

  showLoading("Generando REPORTE_ORGANIZADO.xlsx (Hoja 1: ORIGINAL + Hoja 2: REPORTE FINAL)...");
  try {
    const res = await fetch("/api/export", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        session_id: state.sessionId,
        columns: state.columns,
        options: state.options,
      }),
    });

    if (!res.ok) {
      const errData = await res.json().catch(() => ({}));
      throw new Error(errData.error || "No se pudo generar el archivo Excel.");
    }

    const totalRecords = res.headers.get("X-Total-Records") || state.fileInfo.total_records;
    const selCount = res.headers.get("X-Selected-Columns") || selected.length;

    const blob = await res.blob();
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "REPORTE_ORGANIZADO.xlsx";
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1500);

    showToast(
      `REPORTE_ORGANIZADO.xlsx descargado: Hoja 1 (ORIGINAL íntegra) + Hoja 2 (REPORTE FINAL: ${selCount} cols, ${Number(totalRecords).toLocaleString("es-PE")} registros).`
    );
  } catch (err) {
    showToast(err.message, "error");
  } finally {
    hideLoading();
  }
}

// ---------------- Eventos ----------------

function bindEvents() {
  els.dropzone.addEventListener("click", () => els.fileInput.click());
  els.dropzone.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      els.fileInput.click();
    }
  });
  els.fileInput.addEventListener("change", () => {
    if (els.fileInput.files.length) {
      uploadFile(els.fileInput.files[0]);
      els.fileInput.value = "";
    }
  });
  els.dropzone.addEventListener("dragover", (e) => {
    e.preventDefault();
    els.dropzone.classList.add("dragover");
  });
  els.dropzone.addEventListener("dragleave", () => els.dropzone.classList.remove("dragover"));
  els.dropzone.addEventListener("drop", (e) => {
    e.preventDefault();
    els.dropzone.classList.remove("dragover");
    if (e.dataTransfer.files.length) {
      uploadFile(e.dataTransfer.files[0]);
    }
  });

  els.sheetSelect.addEventListener("change", () => {
    applySelectedConfig(state.currentConfigId, els.sheetSelect.value);
  });

  // Cambio directo en el selector aplica automáticamente ese perfil al reporte cargado
  els.configSelect.addEventListener("change", () => {
    applySelectedConfig(els.configSelect.value);
  });
  els.btnApplyConfig.addEventListener("click", () => applySelectedConfig(els.configSelect.value));
  els.btnSetDefault.addEventListener("click", setSelectedAsDefault);
  els.btnSaveCurrent.addEventListener("click", saveChangesToCurrentConfig);
  els.btnCreateNew.addEventListener("click", () => openNewConfigModal("blank"));
  els.btnSaveAsNew.addEventListener("click", () => openNewConfigModal("current"));
  els.btnDuplicateConfig.addEventListener("click", () => openNameActionModal("duplicate"));
  els.btnRenameConfig.addEventListener("click", () => openNameActionModal("rename"));
  els.btnResetProfile.addEventListener("click", resetSelectedProfileDefaults);
  els.btnDeleteConfig.addEventListener("click", deleteSelectedConfig);

  // Modal nueva configuración
  els.newCfgModeRadios.forEach((r) => {
    r.addEventListener("change", () => {
      els.newCfgSourceWrap.classList.toggle("hidden", r.value !== "from_config");
    });
  });
  els.btnCloseModal.addEventListener("click", closeNewConfigModal);
  els.btnCancelModal.addEventListener("click", closeNewConfigModal);
  els.btnConfirmNewCfg.addEventListener("click", confirmCreateNewConfig);
  els.newCfgName.addEventListener("keydown", (e) => {
    if (e.key === "Enter") confirmCreateNewConfig();
  });

  // Modal renombrar / duplicar
  els.btnCloseNameModal.addEventListener("click", closeNameActionModal);
  els.btnCancelNameModal.addEventListener("click", closeNameActionModal);
  els.btnConfirmNameModal.addEventListener("click", confirmNameActionModal);
  els.nameActionInput.addEventListener("keydown", (e) => {
    if (e.key === "Enter") confirmNameActionModal();
  });

  els.btnResetDefault.addEventListener("click", resetSelectedProfileDefaults);
  els.btnResetOriginal.addEventListener("click", () => {
    state.columns.sort((a, b) => a.col_index - b.col_index);
    renumberColumns();
    setOrderMode("original");
    renderAll();
    showToast("Columnas mostradas en el orden original del archivo Excel.", "info");
  });

  els.btnToggleExpand.addEventListener("click", () => {
    state.tableExpanded = !state.tableExpanded;
    els.columnTableWrap.classList.toggle("expanded", state.tableExpanded);
    els.btnToggleExpand.textContent = state.tableExpanded ? "⤡ Vista compacta" : "⤢ Expandir lista";
  });

  els.btnPackSelected.addEventListener("click", () => {
    const sel = state.columns.filter((c) => c.selected);
    const unsel = state.columns.filter((c) => !c.selected);
    state.columns = [...sel, ...unsel];
    renumberColumns();
    setOrderMode("personalizado");
    renderAll();
  });

  els.btnSelectAll.addEventListener("click", () => {
    state.columns.forEach((c) => (c.selected = true));
    setOrderMode("personalizado");
    renderAll();
  });

  els.btnDeselectAll.addEventListener("click", () => {
    state.columns.forEach((c) => (c.selected = false));
    setOrderMode("personalizado");
    renderAll();
  });

  els.colSearch.addEventListener("input", (e) => {
    state.searchQuery = e.target.value;
    updateCounts();
    renderColumnsTable();
  });

  els.filterPills.forEach((btn) => {
    btn.addEventListener("click", () => {
      els.filterPills.forEach((b) => b.classList.remove("active"));
      btn.classList.add("active");
      state.filterMode = btn.dataset.filter;
      updateCounts();
      renderColumnsTable();
    });
  });

  els.optTitulo.addEventListener("input", (e) => {
    state.options.titulo_reporte = e.target.value;
    renderPreview();
  });
  els.optTema.addEventListener("change", (e) => {
    state.options.tema = e.target.value;
    renderPreview();
  });
  els.optOrientacion.addEventListener("change", (e) => {
    state.options.orientacion = e.target.value;
  });
  els.optEncabezadoSuperior.addEventListener("change", (e) => {
    state.options.incluir_encabezado_superior = e.target.checked;
    renderPreview();
  });
  els.optResumenKpis.addEventListener("change", (e) => {
    state.options.incluir_resumen_indicadores = e.target.checked;
    renderPreview();
  });
  els.optCorrelativo.addEventListener("change", (e) => {
    state.options.incluir_correlativo = e.target.checked;
    updateCounts();
    renderPreview();
  });
  els.optTotales.addEventListener("change", (e) => {
    state.options.incluir_totales = e.target.checked;
    renderPreview();
  });
  els.optZebra.addEventListener("change", (e) => {
    state.options.zebra_striping = e.target.checked;
    renderPreview();
  });

  els.previewLimitSelect.addEventListener("change", (e) => {
    state.previewLimit = parseInt(e.target.value, 10) || 20;
    renderPreview();
  });
  els.btnExport.addEventListener("click", exportExcel);
}

bindEvents();
initApp();
