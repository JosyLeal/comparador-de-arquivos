const state = {
  fileA: null,
  fileB: null,
  sourceA: null,
  sourceB: null,
  selectedSheetA: null,
  selectedSheetB: null,
  tableA: null,
  tableB: null,
  comparison: null,
  analytics: null,
  dimensionStats: null,
  dimensionColumn: null,
  chartMetricColumn: null,
  rowFilter: "all",
  activeFilters: { column: null, dimensionValue: null, rowIndex: null },
  rawTableA: null,
  rawTableB: null,
  compareMode: "rows",
  columnMode: "all",
  selectedCompareColumns: [],
  groupByColumn: null,
  ignoredColumns: [],
  contextColumn: null,
};

const els = {
  fileA: document.getElementById("file-a"),
  fileB: document.getElementById("file-b"),
  hintA: document.getElementById("hint-a"),
  hintB: document.getElementById("hint-b"),
  cardA: document.getElementById("card-a"),
  cardB: document.getElementById("card-b"),
  clearA: document.getElementById("clear-a"),
  clearB: document.getElementById("clear-b"),
  compareBtn: document.getElementById("compare-btn"),
  resetBtn: document.getElementById("reset-btn"),
  sheetSection: document.getElementById("sheet-section"),
  sheetGrid: document.getElementById("sheet-grid"),
  sheetSubtitle: document.getElementById("sheet-subtitle"),
  confirmSheetBtn: document.getElementById("confirm-sheet-btn"),
  cancelSheetBtn: document.getElementById("cancel-sheet-btn"),
  optionsSection: document.getElementById("options-section"),
  columnPicker: document.getElementById("column-picker"),
  columnPickerList: document.getElementById("column-picker-list"),
  columnsSelectAll: document.getElementById("columns-select-all"),
  columnsSelectNone: document.getElementById("columns-select-none"),
  ignoreColumnList: document.getElementById("ignore-column-list"),
  ignoreSuggestBtn: document.getElementById("ignore-suggest-btn"),
  ignoreClearBtn: document.getElementById("ignore-clear-btn"),
  contextColumnSelect: document.getElementById("context-column-select"),
  aggregateOptions: document.getElementById("aggregate-options"),
  groupBySelect: document.getElementById("group-by-select"),
  aggregateSumPreview: document.getElementById("aggregate-sum-preview"),
  startCompareBtn: document.getElementById("start-compare-btn"),
  cancelOptionsBtn: document.getElementById("cancel-options-btn"),
  detailTitle: document.getElementById("detail-title"),
  resultsSection: document.getElementById("results-section"),
  emptyState: document.getElementById("empty-state"),
  contextBar: document.getElementById("context-bar"),
  kpiGrid: document.getElementById("kpi-grid"),
  insightsNarrative: document.getElementById("insights-narrative"),
  panelDimension: document.getElementById("panel-dimension"),
  filterChips: document.getElementById("filter-chips"),
  diffTable: document.getElementById("diff-table"),
  focusBtn: document.getElementById("focus-btn"),
  filterButtons: document.querySelectorAll("[data-filter]"),
};

const TABLE_EXTENSIONS = new Set(["csv", "tsv", "txt", "xlsx", "xls", "json"]);
const EXCEL_EXTENSIONS = new Set(["xlsx", "xls"]);

const DIMENSION_KEYWORDS = [
  "projeto", "project", "cliente", "client", "filial", "regiao", "região",
  "centro", "custo", "departamento", "area", "área", "sku", "produto",
  "id", "codigo", "código", "nome", "unidade", "loja", "contrato",
];

const IGNORE_COLUMN_KEYWORDS = [
  "mes", "mês", "month", "periodo", "período", "competencia", "competência",
  "referencia", "referência", "data ref", "dt_", "date", "ano", "year", "semana", "week",
];

function getFileName(side) {
  const file = side === "a" ? state.fileA : state.fileB;
  return file?.name || (side === "a" ? "Arquivo A" : "Arquivo B");
}

function getFileDisplayName(side, maxLength = 0) {
  const name = getFileName(side);
  if (!maxLength || name.length <= maxLength) return escapeHtml(name);
  return escapeHtml(`${name.slice(0, maxLength - 1)}…`);
}

function getFileLabelWithSheet(side) {
  const sheet = side === "a" ? state.comparison?.stats?.sheetA : state.comparison?.stats?.sheetB;
  const name = getFileName(side);
  return sheet ? `${name} · ${sheet}` : name;
}

function formatBytes(bytes) {
  if (bytes === 0) return "0 B";
  const units = ["B", "KB", "MB", "GB"];
  const i = Math.floor(Math.log(bytes) / Math.log(1024));
  return `${(bytes / Math.pow(1024, i)).toFixed(i === 0 ? 0 : 1)} ${units[i]}`;
}

function escapeHtml(text) {
  return String(text ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function getExtension(name) {
  const parts = name.toLowerCase().split(".");
  return parts.length > 1 ? parts.pop() : "";
}

function isExcelFile(file) {
  return EXCEL_EXTENSIONS.has(getExtension(file.name));
}

function readFileAsText(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = () => reject(reader.error);
    reader.readAsText(file, "UTF-8");
  });
}

function readFileAsArrayBuffer(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = () => reject(reader.error);
    reader.readAsArrayBuffer(file);
  });
}

function detectDelimiter(text) {
  const firstLine = text.split(/\r?\n/)[0] || "";
  const counts = {
    ",": (firstLine.match(/,/g) || []).length,
    ";": (firstLine.match(/;/g) || []).length,
    "\t": (firstLine.match(/\t/g) || []).length,
  };
  const best = Object.entries(counts).sort((a, b) => b[1] - a[1])[0];
  return best[1] > 0 ? best[0] : ",";
}

function parseDelimitedText(text, delimiter) {
  const rows = [];
  let row = [];
  let field = "";
  let inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const char = text[i];
    const next = text[i + 1];

    if (inQuotes) {
      if (char === '"' && next === '"') {
        field += '"';
        i++;
      } else if (char === '"') {
        inQuotes = false;
      } else {
        field += char;
      }
      continue;
    }

    if (char === '"') {
      inQuotes = true;
    } else if (char === delimiter) {
      row.push(field);
      field = "";
    } else if (char === "\n" || (char === "\r" && next === "\n")) {
      row.push(field);
      rows.push(row);
      row = [];
      field = "";
      if (char === "\r") i++;
    } else if (char !== "\r") {
      field += char;
    }
  }

  if (field.length > 0 || row.length > 0) {
    row.push(field);
    rows.push(row);
  }

  return rows.filter((r) => r.some((cell) => String(cell).trim() !== ""));
}

function rowsToTable(rows, sheetName = null) {
  if (!rows.length) return { headers: [], rows: [], sheetName };

  const headers = rows[0].map((h, i) => {
    const value = String(h ?? "").trim();
    return value || `Coluna ${i + 1}`;
  });

  const dataRows = rows.slice(1).map((row) => {
    const normalized = [...row];
    while (normalized.length < headers.length) normalized.push("");
    return normalized.slice(0, headers.length).map((v) => String(v ?? "").trim());
  });

  return { headers, rows: dataRows, sheetName };
}

function getSheetInfo(workbook, sheetName) {
  const sheet = workbook.Sheets[sheetName];
  if (!sheet || !sheet["!ref"]) return { rows: 0, cols: 0 };
  const range = XLSX.utils.decode_range(sheet["!ref"]);
  return { rows: range.e.r - range.s.r + 1, cols: range.e.c - range.s.c + 1 };
}

function parseJsonTable(text) {
  const data = JSON.parse(text);
  const list = Array.isArray(data) ? data : data?.data || data?.rows || [];
  if (!Array.isArray(list) || !list.length) throw new Error("JSON inválido para comparação tabular.");
  if (Array.isArray(list[0])) return rowsToTable(list);
  const headers = Object.keys(list[0]);
  const rows = list.map((item) => headers.map((h) => String(item[h] ?? "").trim()));
  return { headers, rows, sheetName: null };
}

async function loadFileSource(file) {
  const ext = getExtension(file.name);

  if (isExcelFile(file)) {
    const buffer = await readFileAsArrayBuffer(file);
    const workbook = XLSX.read(buffer, { type: "array" });
    return {
      type: "excel",
      fileName: file.name,
      workbook,
      sheets: workbook.SheetNames.map((name) => ({ name, ...getSheetInfo(workbook, name) })),
    };
  }

  const text = await readFileAsText(file);
  if (ext === "json") return { type: "text", fileName: file.name, table: parseJsonTable(text) };

  const delimiter = ext === "tsv" ? "\t" : detectDelimiter(text);
  const table = rowsToTable(parseDelimitedText(text.replace(/^\uFEFF/, ""), delimiter));
  table.delimiter = delimiter === "\t" ? "TAB" : delimiter;
  return { type: "text", fileName: file.name, table };
}

function tableFromExcelSource(source, sheetName) {
  const sheet = source.workbook.Sheets[sheetName];
  if (!sheet) throw new Error(`A aba "${sheetName}" não foi encontrada.`);
  return rowsToTable(XLSX.utils.sheet_to_json(sheet, { header: 1, defval: "", raw: false }), sheetName);
}

function resolveTable(source, selectedSheet) {
  if (source.type === "excel") {
    if (!selectedSheet) throw new Error("Selecione uma aba da planilha.");
    return tableFromExcelSource(source, selectedSheet);
  }
  return source.table;
}

function needsSheetSelection(sourceA, sourceB) {
  return sourceA.type === "excel" || sourceB.type === "excel";
}

function findDefaultSheet(source, otherSource, otherSelectedSheet) {
  if (source.type !== "excel" || !source.sheets.length) return null;
  if (otherSource?.type === "excel" && otherSelectedSheet) {
    const match = source.sheets.find((s) => s.name === otherSelectedSheet);
    if (match) return match.name;
  }
  for (const name of ["Dados", "Data", "Planilha1", "Sheet1", "Plan1"]) {
    const match = source.sheets.find((s) => s.name === name);
    if (match) return match.name;
  }
  return source.sheets[0].name;
}

function renderSheetPanel(source, side, selectedSheet, otherSource, otherSelectedSheet) {
  const panelClass = side === "a" ? "sheet-panel--a" : "sheet-panel--b";
  const label = escapeHtml(source.fileName || getFileName(side));
  const inputName = `sheet-${side}`;

  if (source.type !== "excel") {
    return `
      <article class="sheet-panel ${panelClass}">
        <div class="sheet-panel__header">
          <h3>${label}</h3>
          <span class="sheet-panel__file">${escapeHtml(source.fileName)}</span>
          <span class="sheet-panel__note">Arquivo sem abas — será usado inteiro</span>
        </div>
        <div class="sheet-empty">Este formato não possui abas.</div>
      </article>`;
  }

  const options = source.sheets.map((sheet) => {
    const checked = sheet.name === selectedSheet ? "checked" : "";
    const selectedClass = sheet.name === selectedSheet ? "is-selected" : "";
    const sameAsOther = otherSource?.type === "excel" && otherSelectedSheet && sheet.name === otherSelectedSheet;
    return `
      <li>
        <label class="sheet-option ${selectedClass}">
          <input type="radio" name="${inputName}" value="${escapeHtml(sheet.name)}" ${checked}>
          <div class="sheet-option__content">
            <div class="sheet-option__name">
              ${escapeHtml(sheet.name)}
              ${sameAsOther ? '<span class="sheet-option__badge">mesmo nome em B</span>' : ""}
            </div>
            <div class="sheet-option__meta">${sheet.rows} linha(s) · ${sheet.cols} coluna(s)</div>
          </div>
        </label>
      </li>`;
  }).join("");

  return `
    <article class="sheet-panel ${panelClass}">
      <div class="sheet-panel__header">
        <h3>${label}</h3>
        <span class="sheet-panel__file">${escapeHtml(source.fileName)}</span>
        <span class="sheet-panel__note">${source.sheets.length} aba(s) encontrada(s)</span>
      </div>
      <ul class="sheet-list">${options}</ul>
    </article>`;
}

function updateSheetSelectionStyles(side) {
  const panel = els.sheetGrid.querySelector(`.sheet-panel--${side}`);
  if (!panel) return;
  panel.querySelectorAll(".sheet-option").forEach((option) => {
    option.classList.toggle("is-selected", option.querySelector("input").checked);
  });
}

function getSelectedSheet(side) {
  const input = els.sheetGrid.querySelector(`input[name="sheet-${side}"]:checked`);
  return input ? input.value : null;
}

function updateConfirmSheetButton() {
  const readyA = state.sourceA?.type !== "excel" || Boolean(getSelectedSheet("a"));
  const readyB = state.sourceB?.type !== "excel" || Boolean(getSelectedSheet("b"));
  els.confirmSheetBtn.disabled = !(readyA && readyB);
}

function renderSheetSelection() {
  if (!state.sourceA || !state.sourceB) return;
  if (!state.selectedSheetA) state.selectedSheetA = findDefaultSheet(state.sourceA, state.sourceB, state.selectedSheetB);
  if (!state.selectedSheetB) state.selectedSheetB = findDefaultSheet(state.sourceB, state.sourceA, state.selectedSheetA);

  els.sheetSubtitle.textContent = "As abas foram mapeadas. Escolha quais deseja comparar.";
  els.sheetGrid.innerHTML =
    renderSheetPanel(state.sourceA, "a", state.selectedSheetA, state.sourceB, state.selectedSheetB) +
    renderSheetPanel(state.sourceB, "b", state.selectedSheetB, state.sourceA, state.selectedSheetA);

  els.sheetGrid.querySelectorAll('input[type="radio"]').forEach((input) => {
    input.addEventListener("change", (e) => {
      const side = e.target.name === "sheet-a" ? "a" : "b";
      if (side === "a") state.selectedSheetA = e.target.value;
      else state.selectedSheetB = e.target.value;
      updateSheetSelectionStyles("a");
      updateSheetSelectionStyles("b");
      updateConfirmSheetButton();
    });
  });
  updateConfirmSheetButton();
}

function showSheetSelection() {
  els.sheetSection.hidden = false;
  els.resultsSection.hidden = true;
  els.emptyState.hidden = true;
  renderSheetSelection();
}

function hideSheetSelection() {
  els.sheetSection.hidden = true;
}

function hideCompareOptions() {
  els.optionsSection.hidden = true;
}

function shouldSuggestIgnoreColumn(colName) {
  const lower = colName.toLowerCase();
  return IGNORE_COLUMN_KEYWORDS.some((k) => lower.includes(k));
}

function getUnionColumns(tableA, tableB) {
  const set = new Set([...tableA.headers, ...tableB.headers]);
  return [...set];
}

function parseNumeric(value) {
  const raw = String(value ?? "").trim();
  if (!raw) return null;

  if (/^\d{1,3}(\.\d{3})*,\d+$/.test(raw)) {
    return parseFloat(raw.replace(/\./g, "").replace(",", "."));
  }
  if (/^\d+,\d+$/.test(raw)) {
    return parseFloat(raw.replace(",", "."));
  }
  if (/^\d+\.\d+$/.test(raw)) {
    return parseFloat(raw);
  }

  const cleaned = raw.replace(/[^\d.-]/g, "");
  if (!cleaned) return null;
  const n = parseFloat(cleaned);
  return Number.isFinite(n) ? n : null;
}

function formatChartLabel(value) {
  if (!Number.isFinite(value)) return "0";
  const rounded = Math.round(value);
  const abs = Math.abs(rounded);
  const formatted = String(abs).replace(/\B(?=(\d{3})+(?!\d))/g, ".");
  return rounded < 0 ? `-${formatted}` : formatted;
}

function formatChartVariation(delta) {
  if (!Number.isFinite(delta) || Math.abs(delta) < 0.0001) return "—";
  const sign = delta > 0 ? "+" : "";
  return `${sign}${formatChartLabel(delta)}`;
}

function formatChartVariationPercent(valueA, valueB) {
  if (!Number.isFinite(valueA) || !Number.isFinite(valueB)) return "—";
  if (Math.abs(valueA) < 0.0001) {
    if (Math.abs(valueB) < 0.0001) return "0%";
    const sign = valueB > 0 ? "+" : "";
    return `${sign}100%`;
  }
  const pct = Math.round(((valueB - valueA) / Math.abs(valueA)) * 100);
  if (pct === 0) return "0%";
  const sign = pct > 0 ? "+" : "";
  return `${sign}${pct}%`;
}

function buildBridgeConnector(barA, barB) {
  const xA = 24;
  const xB = 76;
  const yA = 100 - barA;
  const yB = 100 - barB;
  const gap = 5.5;
  const yStopA = Math.max(4, yA - gap);
  const yStopB = Math.max(4, yB - gap);
  const yBridge = Math.max(6, Math.min(yStopA, yStopB) - 14);
  const tipSize = 2.6;

  const tipPath = (x, y) =>
    `M ${x - tipSize} ${y - tipSize * 0.35} L ${x + tipSize} ${y - tipSize * 0.35} L ${x} ${y + tipSize} Z`;

  return {
    yBridge,
    path: `M ${xA} ${yStopA} L ${xA} ${yBridge} L ${xB} ${yBridge} L ${xB} ${yStopB}`,
    tipA: tipPath(xA, yStopA),
    tipB: tipPath(xB, yStopB),
  };
}

function formatAggregateNumber(value) {
  if (!Number.isFinite(value)) return "0";
  if (Math.abs(value - Math.round(value)) < 0.0001) {
    return String(Math.round(value));
  }
  return value.toFixed(2).replace(".", ",");
}

function isNumericColumn(table, colName) {
  const idx = table.headers.indexOf(colName);
  if (idx < 0) return false;

  let numeric = 0;
  let total = 0;
  const sample = table.rows.slice(0, Math.min(table.rows.length, 100));

  for (const row of sample) {
    const v = row[idx];
    if (v === "" || v == null) continue;
    total++;
    if (parseNumeric(v) !== null) numeric++;
  }

  return total > 0 && numeric / total >= 0.7;
}

function getNumericColumns(tableA, tableB, columns, excludeCol) {
  return columns.filter(
    (col) => col !== excludeCol && (isNumericColumn(tableA, col) || isNumericColumn(tableB, col))
  );
}

function filterTableColumns(table, selectedColumns) {
  if (!selectedColumns) return table;

  const headers = selectedColumns.filter((col) => table.headers.includes(col));
  const rows = table.rows.map((row) =>
    headers.map((col) => {
      const idx = table.headers.indexOf(col);
      return idx >= 0 ? row[idx] : "";
    })
  );

  return { ...table, headers, rows };
}

function aggregateTable(table, groupByCol, sumColumns) {
  const groupIdx = table.headers.indexOf(groupByCol);
  if (groupIdx < 0) throw new Error(`Coluna "${groupByCol}" não encontrada.`);

  const groups = new Map();

  for (const row of table.rows) {
    const key = normalizeCell(row[groupIdx]) || "(vazio)";
    if (!groups.has(key)) {
      groups.set(key, {
        sums: Object.fromEntries(sumColumns.map((col) => [col, 0])),
        rowCount: 0,
      });
    }

    const group = groups.get(key);
    group.rowCount++;

    for (const col of sumColumns) {
      const idx = table.headers.indexOf(col);
      const num = idx >= 0 ? parseNumeric(row[idx]) : null;
      if (num !== null) group.sums[col] += num;
    }
  }

  const sumHeaders = sumColumns.map((col) => `${col} (∑)`);
  const headers = [groupByCol, ...sumHeaders, "Qtd. linhas"];
  const rows = [...groups.entries()]
    .sort((a, b) => a[0].localeCompare(b[0], "pt-BR"))
    .map(([key, group]) => [
      key,
      ...sumColumns.map((col) => formatAggregateNumber(group.sums[col])),
      String(group.rowCount),
    ]);

  return {
    headers,
    rows,
    sheetName: table.sheetName,
    isAggregated: true,
    groupByCol,
    sumColumns,
  };
}

function prepareTablesForComparison(tableA, tableB, config) {
  const unionCols = getUnionColumns(tableA, tableB);
  const selectedCols =
    config.columnMode === "all"
      ? null
      : config.selectedColumns.filter((col) => unionCols.includes(col));

  if (config.columnMode === "choose" && (!selectedCols || !selectedCols.length)) {
    throw new Error("Selecione pelo menos uma coluna para comparar.");
  }

  if (config.compareMode === "aggregate") {
    if (!config.groupByColumn) {
      throw new Error("Escolha a coluna para agrupar o resumo (ex.: Projeto).");
    }

    const colsForAgg = selectedCols || unionCols;
    if (!colsForAgg.includes(config.groupByColumn)) {
      throw new Error("A coluna de agrupamento precisa estar entre as colunas selecionadas.");
    }

    const sumColumns = getNumericColumns(tableA, tableB, colsForAgg, config.groupByColumn);
    if (!sumColumns.length) {
      throw new Error("Nenhuma coluna numérica encontrada para somar. Selecione colunas com valores numéricos.");
    }

    return {
      tableA: aggregateTable(tableA, config.groupByColumn, sumColumns),
      tableB: aggregateTable(tableB, config.groupByColumn, sumColumns),
      meta: { compareMode: "aggregate", groupByColumn: config.groupByColumn, sumColumns },
    };
  }

  return {
    tableA: filterTableColumns(tableA, selectedCols),
    tableB: filterTableColumns(tableB, selectedCols),
    meta: { compareMode: "rows", groupByColumn: null, sumColumns: [] },
  };
}

function renderColumnPicker() {
  const columns = getUnionColumns(state.rawTableA, state.rawTableB);

  els.columnPickerList.innerHTML = columns
    .map(
      (col) => `
      <label class="column-check">
        <input type="checkbox" name="compare-col" value="${escapeHtml(col)}" checked>
        <span>${escapeHtml(col)}</span>
      </label>`
    )
    .join("");

  updateAggregatePreview();
}

function renderIgnoreColumnPicker() {
  if (!els.ignoreColumnList) return;
  const columns = getUnionColumns(state.rawTableA, state.rawTableB);

  els.ignoreColumnList.innerHTML = columns.length
    ? columns
        .map(
          (col) => `
      <label class="column-check column-check--ignore">
        <input type="checkbox" name="ignore-col" value="${escapeHtml(col)}" ${shouldSuggestIgnoreColumn(col) ? "checked" : ""}>
        <span>${escapeHtml(col)}</span>
      </label>`
        )
        .join("")
    : `<p class="options-inline-note">Nenhuma coluna disponível.</p>`;
}

function getSelectedIgnoreColumns() {
  if (!els.ignoreColumnList) return [];
  return [...els.ignoreColumnList.querySelectorAll('input[name="ignore-col"]:checked')].map(
    (input) => input.value
  );
}

function populateContextColumnSelect() {
  if (!els.contextColumnSelect) return;
  const columns = getUnionColumns(state.rawTableA, state.rawTableB);
  const ignored = new Set(getSelectedIgnoreColumns());

  els.contextColumnSelect.innerHTML = columns
    .filter((col) => !ignored.has(col))
    .map((col) => `<option value="${escapeHtml(col)}">${escapeHtml(col)}</option>`)
    .join("");

  const preferred = columns.find(
    (col) =>
      !ignored.has(col) &&
      DIMENSION_KEYWORDS.some((k) => col.toLowerCase().includes(k))
  );
  if (preferred) els.contextColumnSelect.value = preferred;
}

function getContextColumnOption() {
  return els.contextColumnSelect?.value || null;
}

function getSelectedCompareColumns() {
  return [...els.columnPickerList.querySelectorAll('input[name="compare-col"]:checked')].map(
    (input) => input.value
  );
}

function getColumnMode() {
  return document.querySelector('input[name="column-mode"]:checked')?.value || "all";
}

function getCompareModeOption() {
  return document.querySelector('input[name="compare-mode"]:checked')?.value || "rows";
}

function populateGroupBySelect() {
  const columnMode = getColumnMode();
  const columns =
    columnMode === "all"
      ? getUnionColumns(state.rawTableA, state.rawTableB)
      : getSelectedCompareColumns();

  const candidates = columns.length ? columns : getUnionColumns(state.rawTableA, state.rawTableB);

  els.groupBySelect.innerHTML = candidates
    .map((col) => `<option value="${escapeHtml(col)}">${escapeHtml(col)}</option>`)
    .join("");

  const preferred = candidates.find((col) =>
    DIMENSION_KEYWORDS.some((k) => col.toLowerCase().includes(k))
  );
  if (preferred) els.groupBySelect.value = preferred;
}

function updateAggregatePreview() {
  const columnMode = getColumnMode();
  const compareMode = getCompareModeOption();
  if (compareMode !== "aggregate") return;

  const columns =
    columnMode === "all"
      ? getUnionColumns(state.rawTableA, state.rawTableB)
      : getSelectedCompareColumns();
  const groupBy = els.groupBySelect.value;
  const sumCols = getNumericColumns(state.rawTableA, state.rawTableB, columns, groupBy);

  els.aggregateSumPreview.innerHTML = sumCols.length
    ? `<strong>Colunas que serão somadas:</strong> ${sumCols.map((c) => escapeHtml(c)).join(", ")}`
    : `<span class="aggregate-warning">Nenhuma coluna numérica disponível para somar (excluindo "${escapeHtml(groupBy)}").</span>`;
}

function syncOptionsUI() {
  const columnMode = getColumnMode();
  const compareMode = getCompareModeOption();

  els.columnPicker.hidden = columnMode !== "choose";
  els.aggregateOptions.hidden = compareMode !== "aggregate";

  if (compareMode === "aggregate") {
    populateGroupBySelect();
    updateAggregatePreview();
  }

  populateContextColumnSelect();
}

function showCompareOptions(tableA, tableB, sheetA, sheetB) {
  state.rawTableA = tableA;
  state.rawTableB = tableB;
  state.selectedSheetA = sheetA ?? state.selectedSheetA;
  state.selectedSheetB = sheetB ?? state.selectedSheetB;

  hideSheetSelection();
  els.resultsSection.hidden = true;
  els.emptyState.hidden = true;

  document.querySelector('input[name="column-mode"][value="all"]').checked = true;
  document.querySelector('input[name="compare-mode"][value="rows"]').checked = true;

  renderColumnPicker();
  renderIgnoreColumnPicker();
  syncOptionsUI();

  els.optionsSection.hidden = false;
  els.optionsSection.scrollIntoView({ behavior: "smooth", block: "start" });
}

async function loadTablesForOptions(sheetA, sheetB) {
  const tableA = resolveTable(state.sourceA, sheetA ?? state.selectedSheetA);
  const tableB = resolveTable(state.sourceB, sheetB ?? state.selectedSheetB);

  if (!tableA.headers.length && !tableA.rows.length) {
    throw new Error("A aba da planilha A está vazia.");
  }
  if (!tableB.headers.length && !tableB.rows.length) {
    throw new Error("A aba da planilha B está vazia.");
  }

  return { tableA, tableB };
}

function executeComparison() {
  const contextColumn = getContextColumnOption();
  const ignoredColumns = getSelectedIgnoreColumns().filter((col) => col !== contextColumn);

  const config = {
    columnMode: getColumnMode(),
    selectedColumns: getSelectedCompareColumns(),
    compareMode: getCompareModeOption(),
    groupByColumn: els.groupBySelect.value,
    ignoredColumns,
    contextColumn,
  };

  try {
    const { tableA, tableB, meta } = prepareTablesForComparison(
      state.rawTableA,
      state.rawTableB,
      config
    );

    state.compareMode = meta.compareMode;
    state.columnMode = config.columnMode;
    state.selectedCompareColumns = config.selectedColumns;
    state.groupByColumn = meta.groupByColumn;
    state.ignoredColumns = ignoredColumns;
    state.contextColumn = contextColumn;
    state.tableA = tableA;
    state.tableB = tableB;
    state.comparison = compareTables(tableA, tableB, { ignoredColumns });
    state.comparison.meta = { ...meta, ignoredColumns, contextColumn };
    state.analytics = buildAnalytics(state.comparison);
    state.dimensionColumn =
      contextColumn ||
      state.analytics.dimensionCandidates[0]?.key ||
      getGroupableColumns(state.comparison)[0]?.key ||
      null;
    state.chartMetricColumn = getNumericMetricCandidates(state.comparison)[0]?.key || null;
    state.dimensionStats = state.dimensionColumn
      ? buildDimensionStats(state.comparison, state.dimensionColumn, state.chartMetricColumn)
      : null;
    state.rowFilter = "all";
    state.activeFilters = { column: null, dimensionValue: null, rowIndex: null };

    hideCompareOptions();
    renderInsightsCenter();
    els.resultsSection.hidden = false;
    els.emptyState.hidden = true;
  } catch (err) {
    alert(err.message || "Erro ao configurar a comparação.");
    console.error(err);
  }
}

function normalizeCell(value) {
  return String(value ?? "").trim();
}

function isCellEmpty(value) {
  return normalizeCell(value) === "";
}

function resolveMatchedCellStatus(valA, valB) {
  const strA = normalizeCell(valA);
  const strB = normalizeCell(valB);
  if (strA === strB) return "equal";

  const emptyA = isCellEmpty(strA);
  const emptyB = isCellEmpty(strB);
  const numA = parseNumeric(strA);
  const numB = parseNumeric(strB);

  if (numA !== null && numB !== null) {
    if (Math.abs(numA - numB) < 0.0001) return "equal";
    if (Math.abs(numA) > 0.0001 && Math.abs(numB) < 0.0001) return "value-removed";
    if (Math.abs(numA) < 0.0001 && Math.abs(numB) > 0.0001) return "value-added";
    return "changed";
  }

  if (numA !== null && emptyB) return "value-removed";
  if (emptyA && numB !== null) return "value-added";
  if (!emptyA && emptyB) return "value-removed";
  if (emptyA && !emptyB) return "value-added";

  return "changed";
}

function isRemovalStatus(status) {
  return status === "removed" || status === "col-removed" || status === "value-removed";
}

function buildColumnMap(headersA, headersB) {
  const columns = [];
  const usedB = new Set();

  headersA.forEach((header, indexA) => {
    const exact = headersB.findIndex((h, i) => !usedB.has(i) && h === header);
    if (exact >= 0) {
      usedB.add(exact);
      columns.push({ key: header, indexA, indexB: exact, status: "match" });
    } else {
      columns.push({ key: header, indexA, indexB: -1, status: "removed" });
    }
  });

  headersB.forEach((header, indexB) => {
    if (!usedB.has(indexB)) columns.push({ key: header, indexA: -1, indexB, status: "added" });
  });

  return columns;
}

function resolveRowStatus(rowA, rowB, cells) {
  if (!rowA && rowB) return "added";
  if (rowA && !rowB) return "removed";

  const hasDataChange = cells.some(
    (c) =>
      c.status === "changed" ||
      c.status === "added" ||
      c.status === "removed" ||
      c.status === "value-removed" ||
      c.status === "value-added"
  );
  if (hasDataChange) return "changed";

  const hasStructuralChange = cells.some(
    (c) => c.status === "col-added" || c.status === "col-removed"
  );
  if (hasStructuralChange) return "structural";

  return "equal";
}

function isRowModified(row) {
  return row.status === "changed" || row.status === "added" || row.status === "removed";
}

function getSeverity(pct) {
  if (pct >= 20) return { level: "high", label: "Alta", class: "sev--high" };
  if (pct >= 5) return { level: "medium", label: "Média", class: "sev--medium" };
  return { level: "low", label: "Baixa", class: "sev--low" };
}

function compareTables(tableA, tableB, options = {}) {
  const columns = buildColumnMap(tableA.headers, tableB.headers);
  const ignoredSet = new Set(options.ignoredColumns || []);
  const maxRows = Math.max(tableA.rows.length, tableB.rows.length);
  const rowResults = [];
  let equalRows = 0, changedRows = 0, addedRows = 0, removedRows = 0;
  let changedCells = 0, equalCells = 0;
  const changedCellRefs = [];

  for (let rowIndex = 0; rowIndex < maxRows; rowIndex++) {
    const rowA = tableA.rows[rowIndex];
    const rowB = tableB.rows[rowIndex];
    const cells = [];
    let rowHasDiff = false;

    if (!rowA && rowB) { addedRows++; rowHasDiff = true; }
    else if (rowA && !rowB) { removedRows++; rowHasDiff = true; }

    for (const col of columns) {
      const valA = col.indexA >= 0 && rowA ? normalizeCell(rowA[col.indexA]) : "";
      const valB = col.indexB >= 0 && rowB ? normalizeCell(rowB[col.indexB]) : "";

      let status = "equal";
      if (col.status === "added") status = "col-added";
      else if (col.status === "removed") status = "col-removed";
      else if (!rowA && rowB) status = "added";
      else if (rowA && !rowB) status = "removed";
      else if (valA !== valB) status = resolveMatchedCellStatus(valA, valB);

      const ignored = ignoredSet.has(col.key);
      const isStructural = status === "col-added" || status === "col-removed";
      const compareStatus = ignored && !isStructural ? "equal" : status;

      if (compareStatus !== "equal") {
        rowHasDiff = true;
        changedCells++;
        changedCellRefs.push({
          column: col.key, row: rowIndex + 1, valA, valB, status: compareStatus,
          label: `${col.key} (linha ${rowIndex + 1})`,
        });
      } else {
        equalCells++;
      }
      cells.push({
        key: col.key,
        valA,
        valB,
        status: compareStatus,
        ignored,
        rawStatus: ignored && status !== compareStatus ? status : undefined,
      });
    }

    if (rowA && rowB) {
      const rowStatus = resolveRowStatus(rowA, rowB, cells);
      if (rowStatus === "equal" || rowStatus === "structural") equalRows++;
      else if (rowStatus === "changed") changedRows++;
    }

    rowResults.push({
      rowIndex,
      rowNumA: rowA ? rowIndex + 1 : null,
      rowNumB: rowB ? rowIndex + 1 : null,
      status: resolveRowStatus(rowA, rowB, cells),
      cells,
    });
  }

  const totalCells = Math.max(changedCells + equalCells, 1);
  const variation = Math.round((changedCells / totalCells) * 100);
  const identical = changedCells === 0 && columns.every((c) => c.status === "match");

  return {
    columns, rowResults, identical, changedCellRefs,
    stats: {
      rowsA: tableA.rows.length, rowsB: tableB.rows.length,
      colsA: tableA.headers.length, colsB: tableB.headers.length,
      equalRows, changedRows, addedRows, removedRows,
      changedCells, equalCells, similarity: 100 - variation,
      variation, totalCells,
      sheetA: tableA.sheetName, sheetB: tableB.sheetName,
    },
  };
}

function detectDimensionColumns(columns, rowResults) {
  return columns
    .filter((c) => c.status === "match")
    .map((col) => {
      const values = new Set();
      for (const row of rowResults) {
        const cell = row.cells.find((c) => c.key === col.key);
        const v = cell?.valB || cell?.valA;
        if (v) values.add(v);
      }
      const nameLower = col.key.toLowerCase();
      const keywordBoost = DIMENSION_KEYWORDS.some((k) => nameLower.includes(k)) ? 20 : 0;
      const cardinalityScore = values.size >= 2 && values.size <= rowResults.length ? 10 : 0;
      return { key: col.key, uniqueCount: values.size, score: keywordBoost + cardinalityScore };
    })
    .filter((c) => c.uniqueCount >= 2)
    .sort((a, b) => b.score - a.score || a.uniqueCount - b.uniqueCount);
}

function buildAnalytics(comparison) {
  const { columns, rowResults, stats, changedCellRefs } = comparison;

  const columnStats = columns.map((col) => {
    let changed = 0, total = 0;
    for (const row of rowResults) {
      const cell = row.cells.find((c) => c.key === col.key);
      if (!cell || cell.status === "col-added" || cell.status === "col-removed") {
        if (cell && cell.status !== "equal") changed++;
        continue;
      }
      total++;
      if (cell.status !== "equal") changed++;
    }
    const pctColumn = Math.round((changed / Math.max(total, 1)) * 100);
    return {
      key: col.key, status: col.status, changed, total,
      pctColumn,
      pctOfTotal: stats.changedCells ? Math.round((changed / stats.changedCells) * 100) : 0,
      severity: getSeverity(pctColumn),
    };
  }).sort((a, b) => b.changed - a.changed);

  let cumulative = 0, paretoCount = 0;
  for (const col of columnStats.filter((c) => c.changed > 0)) {
    cumulative += col.pctOfTotal;
    paretoCount++;
    if (cumulative >= 80) break;
  }

  const rowStats = rowResults
    .map((row) => ({
      rowIndex: row.rowIndex, rowNumA: row.rowNumA, rowNumB: row.rowNumB,
      changed: row.cells.filter((c) => c.status !== "equal").length,
      status: row.status,
    }))
    .filter((r) => r.changed > 0)
    .sort((a, b) => b.changed - a.changed);

  const legendStats = {
    unchanged: stats.equalCells,
    modified: changedCellRefs.filter((c) => c.status === "changed").length,
    novo: changedCellRefs.filter((c) => ["value-added", "added", "col-added"].includes(c.status)).length,
    excluded: {
      cellValue: changedCellRefs.filter((c) => c.status === "value-removed").length,
      row: stats.removedRows,
      column: columns.filter((c) => c.status === "removed").length,
    },
  };
  legendStats.excluded.total =
    legendStats.excluded.cellValue + legendStats.excluded.row + legendStats.excluded.column;

  const dimensionCandidates = detectDimensionColumns(columns, rowResults);
  const stableColumns = columnStats.filter((c) => c.changed === 0 && c.status === "match");

  return {
    columnStats, rowStats, legendStats, dimensionCandidates, stableColumns,
    paretoCount: paretoCount || columnStats.filter((c) => c.changed > 0).length,
    topColumns: columnStats.filter((c) => c.changed > 0).slice(0, 5),
    bottomColumns: [...columnStats].reverse().filter((c) => c.changed === 0).slice(0, 5),
  };
}

function getGroupableColumns(comparison) {
  const { columns, rowResults } = comparison;
  return columns
    .filter((c) => c.status === "match")
    .map((col) => {
      const values = new Set();
      for (const row of rowResults) {
        const cell = row.cells.find((c) => c.key === col.key);
        const v = cell?.valB || cell?.valA;
        if (v) values.add(v);
      }
      return { key: col.key, uniqueCount: values.size };
    })
    .filter((c) => c.uniqueCount >= 1)
    .sort((a, b) => a.key.localeCompare(b.key, "pt-BR"));
}

function getNumericMetricCandidates(comparison) {
  const { columns, rowResults } = comparison;
  return columns
    .filter((c) => c.status === "match" && c.key !== state.dimensionColumn)
    .map((col) => {
      let numericCount = 0;
      for (const row of rowResults) {
        const cell = row.cells.find((c) => c.key === col.key);
        if (cell && (parseNumeric(cell.valA) !== null || parseNumeric(cell.valB) !== null)) numericCount++;
      }
      return { key: col.key, numericCount };
    })
    .filter((c) => c.numericCount > 0)
    .sort((a, b) => b.numericCount - a.numericCount || a.key.localeCompare(b.key, "pt-BR"));
}

function buildDimensionStats(comparison, dimensionKey, metricKey = null) {
  const { rowResults, stats } = comparison;
  const groups = new Map();

  for (const row of rowResults) {
    const dimCell = row.cells.find((c) => c.key === dimensionKey);
    const dimValue = dimCell?.valB || dimCell?.valA || "(vazio)";
    const changed = row.cells.filter((c) => c.status !== "equal" && c.key !== dimensionKey).length;
    const total = row.cells.filter(
      (c) => c.key !== dimensionKey && c.status !== "col-added" && c.status !== "col-removed"
    ).length;

    if (!groups.has(dimValue)) {
      groups.set(dimValue, {
        value: dimValue,
        changed: 0,
        total: 0,
        rows: 0,
        rowsAffected: 0,
        sumA: 0,
        sumB: 0,
        isNumeric: false,
        textA: "",
        textB: "",
      });
    }
    const g = groups.get(dimValue);
    g.rows++;
    g.total += total;
    g.changed += changed;
    if (changed > 0) g.rowsAffected++;

    if (metricKey) {
      const metricCell = row.cells.find((c) => c.key === metricKey);
      if (metricCell) {
        const numA = parseNumeric(metricCell.valA);
        const numB = parseNumeric(metricCell.valB);
        if (numA !== null || numB !== null) {
          g.isNumeric = true;
          g.sumA += numA ?? 0;
          g.sumB += numB ?? 0;
        } else {
          g.textA = metricCell.valA || "—";
          g.textB = metricCell.valB || "—";
        }
      }
    }
  }

  const all = Array.from(groups.values())
    .map((g) => {
      let chartValue = 0;
      let displayA = g.textA || "—";
      let displayB = g.textB || "—";
      let variationText = "—";

      if (metricKey && g.isNumeric) {
        chartValue = g.sumB - g.sumA;
        displayA = formatChartLabel(g.sumA);
        displayB = formatChartLabel(g.sumB);
        variationText = formatChartVariation(chartValue);
      } else if (metricKey) {
        chartValue = displayA !== displayB ? 1 : 0;
        variationText = displayA === displayB ? "—" : "Alterado";
      } else {
        chartValue = g.changed;
      }

      return {
        ...g,
        displayA,
        displayB,
        variationText,
        pctOfTotal: stats.changedCells ? Math.round((g.changed / stats.changedCells) * 100) : 0,
        pctGroup: g.total ? Math.round((g.changed / g.total) * 100) : 0,
        chartValue,
      };
    })
    .sort((a, b) => Math.abs(b.chartValue) - Math.abs(a.chartValue) || b.changed - a.changed);

  return {
    all,
    metricKey,
    top: all.filter((g) => g.changed > 0).slice(0, 5),
    bottom: [...all].reverse().filter((g) => g.changed === 0).slice(0, 5),
  };
}

function renderBar(pct, className = "") {
  return `<div class="bar-track ${className}"><div class="bar-fill" style="width:${Math.min(pct, 100)}%"></div></div>`;
}

function renderRankMedal(index) {
  return ["🥇", "🥈", "🥉", "4º", "5º"][index] || `${index + 1}º`;
}

function renderContextBar() {
  const { stats } = state.comparison;
  const sheetA = stats.sheetA ? ` · aba "${stats.sheetA}"` : "";
  const sheetB = stats.sheetB ? ` · aba "${stats.sheetB}"` : "";
  els.contextBar.innerHTML = `
    <span class="context-bar__item context-bar__item--a">A: ${escapeHtml(state.fileA.name)}${sheetA}</span>
    <span class="context-bar__vs">×</span>
    <span class="context-bar__item context-bar__item--b">B: ${escapeHtml(state.fileB.name)}${sheetB}</span>
  `;
}

function renderExcludedBreakdown(excluded) {
  const parts = [];
  if (excluded.cellValue > 0) {
    parts.push(`${excluded.cellValue} valor${excluded.cellValue !== 1 ? "es" : ""} de célula`);
  }
  if (excluded.row > 0) {
    parts.push(`${excluded.row} linha${excluded.row !== 1 ? "s" : ""}`);
  }
  if (excluded.column > 0) {
    parts.push(`${excluded.column} coluna${excluded.column !== 1 ? "s" : ""}`);
  }
  return parts.join(" · ") || "Nenhuma exclusão";
}

function renderKpis() {
  const { stats } = state.comparison;
  const { legendStats } = state.analytics;
  const { unchanged, modified, novo, excluded } = legendStats;
  const varClass = stats.variation >= 20 ? "kpi--danger" : stats.variation >= 5 ? "kpi--warn" : "kpi--ok";

  els.kpiGrid.innerHTML = `
    <div class="kpi-card kpi-card--global ${varClass}">
      <div class="kpi-card__value">${stats.variation}%</div>
      <div class="kpi-card__label">Variação global</div>
      ${renderBar(stats.variation, "bar-track--lg")}
    </div>
    <div class="kpi-card kpi-card--excluded">
      <div class="kpi-card__value">${excluded.total}</div>
      <div class="kpi-card__label">Excluído</div>
      <div class="kpi-card__detail">${renderExcludedBreakdown(excluded)}</div>
    </div>
    <div class="kpi-card kpi-card--modified">
      <div class="kpi-card__value">${modified}</div>
      <div class="kpi-card__label">Modificado</div>
      <div class="kpi-card__detail">Valor alterado</div>
    </div>
    <div class="kpi-card kpi-card--novo">
      <div class="kpi-card__value">${novo}</div>
      <div class="kpi-card__label">Novo</div>
      <div class="kpi-card__detail">Linha, coluna ou valor incluído</div>
    </div>
    <div class="kpi-card kpi-card--unchanged">
      <div class="kpi-card__value">${unchanged}</div>
      <div class="kpi-card__label">Sem alteração</div>
      <div class="kpi-card__detail">Células iguais</div>
    </div>
  `;
}

function getNarrativePeriodLabel(side) {
  const raw = getFileName(side).replace(/\.[^.]+$/, "");
  const lower = raw
    .toLowerCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "");

  const patterns = [
    [/\b(janeiro|jan)\b/, "janeiro"],
    [/\b(fevereiro|fev)\b/, "fevereiro"],
    [/\b(marco|mar)\b/, "março"],
    [/\b(abril|abr)\b/, "abril"],
    [/\b(maio|mai)\b/, "maio"],
    [/\b(junho|jun)\b/, "junho"],
    [/\b(julho|jul)\b/, "julho"],
    [/\b(agosto|ago)\b/, "agosto"],
    [/\b(setembro|set)\b/, "setembro"],
    [/\b(outubro|out)\b/, "outubro"],
    [/\b(novembro|nov)\b/, "novembro"],
    [/\b(dezembro|dez)\b/, "dezembro"],
  ];

  for (const [pattern, label] of patterns) {
    if (pattern.test(lower)) return label;
  }

  return raw.length > 28 ? `${raw.slice(0, 27)}…` : raw;
}

function getNarrativeMetricColumns(comparison) {
  const contextKey = comparison.meta?.contextColumn || state.contextColumn;
  const ignored = new Set(comparison.meta?.ignoredColumns || state.ignoredColumns || []);
  const { columns, rowResults } = comparison;

  const metricScore = (key) => {
    const lower = key.toLowerCase();
    if (/valor|receita|faturamento|total|amount|value/.test(lower)) return 100;
    if (/^hc$|\bhc\b|headcount|head count|funcionario|funcionário|colaborador/.test(lower)) return 90;
    return 0;
  };

  return columns
    .filter((c) => c.status === "match" && c.key !== contextKey && !ignored.has(c.key))
    .map((col) => {
      let numericCount = 0;
      for (const row of rowResults) {
        const cell = row.cells.find((c) => c.key === col.key);
        if (cell && (parseNumeric(cell.valA) !== null || parseNumeric(cell.valB) !== null)) {
          numericCount++;
        }
      }
      return { key: col.key, numericCount, score: metricScore(col.key) };
    })
    .filter((c) => c.numericCount > 0)
    .sort(
      (a, b) =>
        b.score - a.score || b.numericCount - a.numericCount || a.key.localeCompare(b.key, "pt-BR")
    );
}

function sumMetricByContext(comparison, contextKey, metricKey) {
  const groups = new Map();

  for (const row of comparison.rowResults) {
    const ctxCell = row.cells.find((c) => c.key === contextKey);
    const ctx = normalizeCell(ctxCell?.valB) || normalizeCell(ctxCell?.valA) || "(vazio)";
    const metricCell = row.cells.find((c) => c.key === metricKey);
    if (!metricCell) continue;

    if (!groups.has(ctx)) groups.set(ctx, { sumA: 0, sumB: 0 });
    const group = groups.get(ctx);
    group.sumA += parseNumeric(metricCell.valA) ?? 0;
    group.sumB += parseNumeric(metricCell.valB) ?? 0;
  }

  return groups;
}

function sumMetricTotal(comparison, metricKey) {
  let sumA = 0;
  let sumB = 0;

  for (const row of comparison.rowResults) {
    const cell = row.cells.find((c) => c.key === metricKey);
    if (!cell) continue;
    sumA += parseNumeric(cell.valA) ?? 0;
    sumB += parseNumeric(cell.valB) ?? 0;
  }

  return { sumA, sumB };
}

function rankContextByVariation(comparison, contextKey, metricKeys) {
  const totals = new Map();

  for (const metricKey of metricKeys) {
    const groups = sumMetricByContext(comparison, contextKey, metricKey);
    for (const [ctx, { sumA, sumB }] of groups) {
      totals.set(ctx, (totals.get(ctx) || 0) + Math.abs(sumB - sumA));
    }
  }

  return [...totals.entries()]
    .sort((a, b) => b[1] - a[1])
    .slice(0, 3)
    .map(([ctx, variationScore]) => ({ ctx, variationScore }));
}

function formatContextEntity(contextKey, ctxValue) {
  const keyLower = contextKey.toLowerCase();
  if (keyLower.includes("projeto")) {
    return `projeto <strong>${escapeHtml(ctxValue)}</strong>`;
  }
  if (keyLower.includes("cliente")) {
    return `cliente <strong>${escapeHtml(ctxValue)}</strong>`;
  }
  return `<strong>${escapeHtml(contextKey)} ${escapeHtml(ctxValue)}</strong>`;
}

function formatMetricNarrativeLine(metricKey, sumA, sumB, labelA, labelB, options = {}) {
  const { isFirst = false, isTotal = false, contextKey = "", contextValue = "", rank = 0 } = options;
  const valA = formatChartLabel(sumA);
  const valB = formatChartLabel(sumB);
  const pct = formatChartVariationPercent(sumA, sumB);
  const metricLabel = `<strong>${escapeHtml(metricKey)}</strong>`;

  if (isTotal) {
    if (isFirst) {
      return `No total, em <strong>${labelA}</strong> o ${metricLabel} foi <strong>${valA}</strong> e em <strong>${labelB}</strong> <strong>${valB}</strong>, uma variação de <strong>${pct}</strong>.`;
    }
    return `O ${metricLabel} também mudou de <strong>${valA}</strong> para <strong>${valB}</strong>, uma variação de <strong>${pct}</strong>.`;
  }

  const entity = formatContextEntity(contextKey, contextValue);
  if (isFirst) {
    const intro =
      rank === 0
        ? `O ${entity} foi o que teve mais variação`
        : `O ${entity}`;
    return `${intro}: em <strong>${labelA}</strong> o ${metricLabel} foi <strong>${valA}</strong> e em <strong>${labelB}</strong> <strong>${valB}</strong>, uma variação de <strong>${pct}</strong>.`;
  }

  return `O ${metricLabel} também mudou de <strong>${valA}</strong> para <strong>${valB}</strong>, uma variação de <strong>${pct}</strong>.`;
}

function narrativeHeading(text) {
  return { type: "heading", html: escapeHtml(text) };
}

function buildNaturalNarrative(comparison) {
  const { stats } = comparison;
  const contextKey = comparison.meta?.contextColumn || state.contextColumn;
  const ignored = comparison.meta?.ignoredColumns || state.ignoredColumns || [];
  const sentences = [];
  const labelA = escapeHtml(getNarrativePeriodLabel("a"));
  const labelB = escapeHtml(getNarrativePeriodLabel("b"));
  const metricCols = getNarrativeMetricColumns(comparison);

  if (ignored.length) {
    sentences.push(
      `Colunas ignoradas na comparação: ${ignored.map((c) => `<strong>${escapeHtml(c)}</strong>`).join(", ")}.`
    );
  }

  if (contextKey && metricCols.length) {
    const metricKeys = metricCols.map((m) => m.key);
    const topContexts = rankContextByVariation(comparison, contextKey, metricKeys);

    topContexts.forEach(({ ctx }, rank) => {
      metricCols.forEach((metric, idx) => {
        const groups = sumMetricByContext(comparison, contextKey, metric.key);
        const data = groups.get(ctx) || { sumA: 0, sumB: 0 };
        sentences.push(
          formatMetricNarrativeLine(metric.key, data.sumA, data.sumB, labelA, labelB, {
            isFirst: idx === 0,
            isTotal: false,
            contextKey,
            contextValue: ctx,
            rank,
          })
        );
      });
    });
  } else if (!metricCols.length) {
    sentences.push("Não encontramos colunas numéricas para montar o resumo detalhado.");
  }

  if (metricCols.length) {
    sentences.push(narrativeHeading("Total"));
    metricCols.forEach((metric, idx) => {
      const { sumA, sumB } = sumMetricTotal(comparison, metric.key);
      sentences.push(
        formatMetricNarrativeLine(metric.key, sumA, sumB, labelA, labelB, {
          isFirst: idx === 0,
          isTotal: true,
        })
      );
    });
  }

  sentences.push(
    `Em resumo, <strong>${stats.variation}%</strong> das células mudaram (${stats.changedCells} de ${stats.totalCells} no total).`
  );

  return sentences;
}

function renderNarrativeItem(item) {
  if (item && typeof item === "object" && item.type === "heading") {
    return `<p class="insights-narrative__section"><strong>${item.html}</strong></p>`;
  }
  return `<p>${item}</p>`;
}

function renderNarrative() {
  const { identical } = state.comparison;
  const { topColumns } = state.analytics;

  if (identical) {
    els.insightsNarrative.className = "insights-narrative insights-narrative--equal";
    els.insightsNarrative.innerHTML = `
      <p class="insights-narrative__mode"><strong>Resumo</strong></p>
      <div class="insights-narrative__lead">
        <p>Comparando <strong>${getFileDisplayName("a")}</strong> e <strong>${getFileDisplayName("b")}</strong>, não encontramos diferenças — as planilhas estão iguais.</p>
      </div>
    `;
    els.focusBtn.hidden = true;
    return;
  }

  const sentences = buildNaturalNarrative(state.comparison);
  const contextKey = state.contextColumn;
  const modeLabel = contextKey
    ? `Resumo por ${escapeHtml(contextKey)}`
    : "Resumo";

  els.insightsNarrative.className = "insights-narrative insights-narrative--different";
  els.insightsNarrative.innerHTML = `
    <p class="insights-narrative__mode"><strong>${modeLabel}</strong></p>
    <div class="insights-narrative__lead">
      ${sentences.map((s) => renderNarrativeItem(s)).join("")}
    </div>
  `;
  els.focusBtn.hidden = !topColumns[0];
}

function getComparableColumns(comparison) {
  return comparison.columns
    .filter((c) => c.status === "match")
    .map((c) => c.key)
    .sort((a, b) => a.localeCompare(b, "pt-BR"));
}

function renderColumnBarChart(dimensionStats) {
  const { all, metricKey } = dimensionStats;
  const numericData = all.filter((g) => g.isNumeric);

  if (!metricKey) {
    return "";
  }

  if (!numericData.length) {
    return `<p class="col-bar-chart__note">Selecione uma coluna numérica para ver o gráfico de colunas.</p>`;
  }

  const maxVal = Math.max(
    ...numericData.flatMap((g) => [Math.abs(g.sumA), Math.abs(g.sumB)]),
    1
  );
  const fileA = getFileDisplayName("a", 18);
  const fileB = getFileDisplayName("b", 18);
  const needsScroll = numericData.length > 7;
  const scrollHint = needsScroll
    ? `<p class="col-bar-chart__scroll-hint">${numericData.length} categorias — arraste a barra abaixo para ver todas</p>`
    : "";

  return `
    <div class="col-bar-chart">
      <div class="col-bar-chart__legend">
        <span class="col-bar-chart__legend-item col-bar-chart__legend-item--a">
          <span class="col-bar-chart__swatch col-bar-chart__swatch--a"></span>${fileA}
        </span>
        <span class="col-bar-chart__legend-item col-bar-chart__legend-item--b">
          <span class="col-bar-chart__swatch col-bar-chart__swatch--b"></span>${fileB}
        </span>
        <span class="col-bar-chart__legend-item col-bar-chart__legend-item--var">
          <span class="col-bar-chart__swatch col-bar-chart__swatch--var"></span>Variação %
        </span>
      </div>
      ${scrollHint}
      <div class="col-bar-chart__plot-area${needsScroll ? " col-bar-chart__plot-area--scroll" : ""}">
        <div class="col-bar-chart__plot" role="img" aria-label="Gráfico de colunas com variação percentual de A para B">
          ${numericData
          .map((g) => {
            const hA = Math.round((Math.abs(g.sumA) / maxVal) * 100);
            const hB = Math.round((Math.abs(g.sumB) / maxVal) * 100);
            const BAR_SCALE = 0.65;
            const barA = Math.max(Math.round(Math.max(hA, 3) * BAR_SCALE), 4);
            const barB = Math.max(Math.round(Math.max(hB, 3) * BAR_SCALE), 4);
            const delta = g.chartValue;
            const varClass =
              delta < 0 ? "is-down" : delta > 0 ? "is-up" : "is-flat";
            const labelA = formatChartLabel(g.sumA);
            const labelB = formatChartLabel(g.sumB);
            const pctLabel = formatChartVariationPercent(g.sumA, g.sumB);
            const bridge = buildBridgeConnector(barA, barB);
            return `
          <button type="button" class="col-bar-chart__group" data-action="filter-dimension" data-value="${escapeHtml(g.value)}" title="${escapeHtml(g.value)}: ${fileA} ${labelA} → ${fileB} ${labelB} (${pctLabel})">
            <div class="col-bar-chart__bars">
              <div class="col-bar-chart__chart-body">
                <svg class="col-bar-chart__connector" viewBox="0 0 100 100" preserveAspectRatio="none" aria-hidden="true">
                  <path class="col-bar-chart__connector-path ${varClass}" d="${bridge.path}"></path>
                  <path class="col-bar-chart__connector-tip ${varClass}" d="${bridge.tipA}"></path>
                  <path class="col-bar-chart__connector-tip ${varClass}" d="${bridge.tipB}"></path>
                </svg>
                <span class="col-bar-chart__bridge-pill ${varClass}" style="top:${bridge.yBridge}%">${escapeHtml(pctLabel)}</span>
                <div class="col-bar-chart__bar-track">
                  <div class="col-bar-chart__bar col-bar-chart__bar--a" style="height:${barA}%">
                    <span class="col-bar-chart__bar-value">${labelA}</span>
                  </div>
                  <div class="col-bar-chart__bar col-bar-chart__bar--b" style="height:${barB}%">
                    <span class="col-bar-chart__bar-value">${labelB}</span>
                  </div>
                </div>
              </div>
            </div>
            <span class="col-bar-chart__label">${escapeHtml(g.value)}</span>
          </button>`;
          })
          .join("")}
        </div>
      </div>
    </div>
  `;
}

function renderColumnCompareChart(dimensionStats, maxRows = 15) {
  const { all, metricKey } = dimensionStats;

  if (!metricKey) {
    return `<p class="panel-empty">Selecione a coluna para comparar.</p>`;
  }

  const data = all
    .filter((g) => g.variationText !== "—" || g.changed > 0)
    .slice(0, maxRows);

  if (!data.length) {
    return `<p class="panel-empty">Nenhuma variação para exibir no gráfico.</p>`;
  }

  const fileA = getFileDisplayName("a", 24);
  const fileB = getFileDisplayName("b", 24);

  return `
    <div class="compare-chart">
      <div class="compare-chart__head">
        <span class="compare-chart__corner"></span>
        <span class="compare-chart__col compare-chart__col--a">${fileA}</span>
        <span class="compare-chart__col compare-chart__col--b">${fileB}</span>
        <span class="compare-chart__col compare-chart__col--var">Variação</span>
      </div>
      ${data
        .map((g) => {
          let varClass = "compare-chart__var--equal";
          if (g.variationText !== "—") {
            if (g.isNumeric && g.chartValue < 0) varClass = "compare-chart__var--down";
            else varClass = "compare-chart__var--changed";
          }
          return `
        <button type="button" class="compare-chart__row" data-action="filter-dimension" data-value="${escapeHtml(g.value)}">
          <span class="compare-chart__label" title="${escapeHtml(g.value)}">${escapeHtml(g.value)}</span>
          <span class="compare-chart__val compare-chart__val--a">${escapeHtml(g.displayA)}</span>
          <span class="compare-chart__val compare-chart__val--b">${escapeHtml(g.displayB)}</span>
          <span class="compare-chart__var ${varClass}">${escapeHtml(g.variationText)}</span>
        </button>`;
        })
        .join("")}
    </div>
  `;
}

function renderDimensionPanel() {
  const groupable = getGroupableColumns(state.comparison);
  if (!groupable.length) {
    els.panelDimension.innerHTML = `<p class="panel-empty">Nenhuma coluna disponível para agrupar.</p>`;
    return;
  }

  if (!state.dimensionColumn || !groupable.some((c) => c.key === state.dimensionColumn)) {
    state.dimensionColumn = groupable[0].key;
  }

  const numericColumns = getNumericMetricCandidates(state.comparison);
  if (!state.chartMetricColumn || !numericColumns.some((c) => c.key === state.chartMetricColumn)) {
    state.chartMetricColumn = numericColumns[0]?.key || null;
  }

  state.dimensionStats = buildDimensionStats(
    state.comparison,
    state.dimensionColumn,
    state.chartMetricColumn
  );

  const groupOptions = groupable
    .map(
      (c) =>
        `<option value="${escapeHtml(c.key)}" ${c.key === state.dimensionColumn ? "selected" : ""}>${escapeHtml(c.key)} (${c.uniqueCount} valor${c.uniqueCount !== 1 ? "es" : ""})</option>`
    )
    .join("");

  const metricOptions = numericColumns.length
    ? numericColumns
        .map(
          (col) =>
            `<option value="${escapeHtml(col.key)}" ${col.key === state.chartMetricColumn ? "selected" : ""}>${escapeHtml(col.key)}</option>`
        )
        .join("")
    : `<option value="">Nenhuma coluna numérica disponível</option>`;

  els.panelDimension.innerHTML = `
    <p class="panel-hint">Agrupe por uma coluna (ex.: Projeto) e escolha qual coluna comparar. Cada linha mostra o valor em A, em B e a variação.</p>
    <div class="dimension-controls dimension-controls--chart">
      <label class="dimension-select-label">
        Agrupar por
        <select id="dimension-select" class="dimension-select">${groupOptions}</select>
      </label>
      <label class="dimension-select-label">
        Coluna para comparar
        <select id="chart-metric-select" class="dimension-select">${metricOptions}</select>
      </label>
    </div>
    <div class="panel-block panel-block--full">
      <h4>Gráfico — ${escapeHtml(state.chartMetricColumn || "Comparativo")}</h4>
      ${renderColumnBarChart(state.dimensionStats)}
    </div>
    <div class="panel-block panel-block--full">
      <h4>Tabela — ${escapeHtml(state.chartMetricColumn || "Comparativo")}</h4>
      ${renderColumnCompareChart(state.dimensionStats)}
    </div>
  `;

  const updateChart = () => {
    state.activeFilters.dimensionValue = null;
    renderDimensionPanel();
    renderNarrative();
    renderFilterChips();
    renderTableDiff();
  };

  document.getElementById("dimension-select")?.addEventListener("change", (e) => {
    state.dimensionColumn = e.target.value;
    const metrics = getNumericMetricCandidates(state.comparison);
    if (!metrics.some((c) => c.key === state.chartMetricColumn)) {
      state.chartMetricColumn = metrics[0]?.key || null;
    }
    updateChart();
  });

  document.getElementById("chart-metric-select")?.addEventListener("change", (e) => {
    state.chartMetricColumn = e.target.value || null;
    updateChart();
  });

  bindPanelActions(els.panelDimension);
}

function bindPanelActions(container) {
  container.querySelectorAll("[data-action]").forEach((el) => {
    el.addEventListener("click", () => {
      const action = el.dataset.action;
      if (action === "filter-column") applyColumnFilter(el.dataset.column);
      if (action === "filter-dimension") applyDimensionFilter(el.dataset.value);
      if (action === "filter-row") {
        state.activeFilters.rowIndex = Number(el.dataset.row);
        state.rowFilter = "all";
        updateFilterButtons();
        renderFilterChips();
        renderTableDiff();
        scrollToDetail();
      }
    });
  });
}

function applyColumnFilter(column) {
  state.activeFilters.column = column;
  state.rowFilter = "modified";
  updateFilterButtons();
  renderFilterChips();
  renderTableDiff();
  scrollToDetail();
}

function applyDimensionFilter(value) {
  state.activeFilters.dimensionValue = value;
  if (!state.dimensionColumn && state.analytics.dimensionCandidates[0]) {
    state.dimensionColumn = state.analytics.dimensionCandidates[0].key;
  }
  state.rowFilter = "modified";
  updateFilterButtons();
  renderFilterChips();
  renderTableDiff();
  scrollToDetail();
}

function applyFocusFilter() {
  const topCol = state.analytics.topColumns[0];
  if (topCol) state.activeFilters.column = topCol.key;
  if (state.dimensionStats?.top[0]) {
    state.activeFilters.dimensionValue = state.dimensionStats.top[0].value;
  }
  state.rowFilter = "modified";
  updateFilterButtons();
  renderFilterChips();
  renderTableDiff();
  scrollToDetail();
}

function clearFilters(rerenderAll = true) {
  state.activeFilters = { column: null, dimensionValue: null, rowIndex: null };
  if (rerenderAll) {
    renderFilterChips();
    renderTableDiff();
  }
}

function renderFilterChips() {
  const chips = [];
  if (state.activeFilters.column) {
    chips.push(`<button type="button" class="filter-chip" data-clear="column">Coluna: ${escapeHtml(state.activeFilters.column)} ×</button>`);
  }
  if (state.activeFilters.dimensionValue && state.dimensionColumn) {
    chips.push(`<button type="button" class="filter-chip" data-clear="dimension">${escapeHtml(state.dimensionColumn)}: ${escapeHtml(state.activeFilters.dimensionValue)} ×</button>`);
  }
  if (state.activeFilters.rowIndex !== null) {
    const row = state.comparison.rowResults[state.activeFilters.rowIndex];
    const label = row?.rowNumA ?? row?.rowNumB ?? state.activeFilters.rowIndex + 1;
    chips.push(`<button type="button" class="filter-chip" data-clear="row">Linha ${label} ×</button>`);
  }
  if (chips.length) {
    chips.push(`<button type="button" class="filter-chip filter-chip--clear" data-clear="all">Limpar filtros</button>`);
  }
  els.filterChips.innerHTML = chips.join("");

  els.filterChips.querySelectorAll("[data-clear]").forEach((btn) => {
    btn.addEventListener("click", () => {
      if (btn.dataset.clear === "all") clearFilters();
      else if (btn.dataset.clear === "column") { state.activeFilters.column = null; renderFilterChips(); renderTableDiff(); }
      else if (btn.dataset.clear === "dimension") { state.activeFilters.dimensionValue = null; renderFilterChips(); renderTableDiff(); }
      else if (btn.dataset.clear === "row") { state.activeFilters.rowIndex = null; renderFilterChips(); renderTableDiff(); }
    });
  });
}

function getFilteredRows() {
  let rows = state.comparison.rowResults;

  if (state.activeFilters.column) {
    rows = rows.filter((row) => row.cells.some((c) => c.key === state.activeFilters.column && c.status !== "equal"));
  }

  if (state.activeFilters.dimensionValue && state.dimensionColumn) {
    rows = rows.filter((row) => {
      const cell = row.cells.find((c) => c.key === state.dimensionColumn);
      return (cell?.valB || cell?.valA || "(vazio)") === state.activeFilters.dimensionValue;
    });
  }

  if (state.activeFilters.rowIndex !== null) {
    rows = rows.filter((row) => row.rowIndex === state.activeFilters.rowIndex);
  }

  if (state.rowFilter === "modified") {
    rows = rows.filter(isRowModified);
  }

  return rows;
}

function computeVariation(cell) {
  if (cell.ignored) {
    const valA = cell.status === "col-added" ? "" : (cell.valA ?? "");
    const valB = cell.status === "col-removed" ? "" : (cell.valB ?? "");
    const differs = normalizeCell(valA) !== normalizeCell(valB);
    return { text: differs ? "Ignorado" : "—", diff: false, ignored: true };
  }

  const valA = cell.status === "col-added" ? "" : (cell.valA ?? "");
  const valB = cell.status === "col-removed" ? "" : (cell.valB ?? "");

  if (cell.status === "col-added") return { text: "Col. nova", diff: true };
  if (cell.status === "col-removed") return { text: "Col. removida", diff: true };
  if (cell.status === "added") return { text: "Linha nova", diff: true };
  if (cell.status === "removed") return { text: "Linha removida", diff: true };

  if (cell.status === "value-removed") {
    const numA = parseNumeric(valA);
    const numB = parseNumeric(valB);
    if (numA !== null && Math.abs(numA) > 0.0001) {
      const effectiveB = numB !== null ? numB : 0;
      const delta = effectiveB - numA;
      return {
        text: `${formatAggregateNumber(delta)} (−100%)`,
        diff: true,
      };
    }
    return { text: "Excluído", diff: true };
  }

  if (cell.status === "value-added") {
    const numB = parseNumeric(valB);
    if (numB !== null && Math.abs(numB) > 0.0001) {
      return { text: `+${formatAggregateNumber(numB)} (novo)`, diff: true };
    }
    return { text: "Novo valor", diff: true };
  }

  const numA = parseNumeric(valA);
  const numB = parseNumeric(valB);

  if (numA !== null && numB !== null) {
    const delta = numB - numA;
    if (Math.abs(delta) < 0.0001) return { text: "—", diff: false };
    const pct = numA !== 0 ? (delta / Math.abs(numA)) * 100 : (numB !== 0 ? 100 : 0);
    const sign = delta > 0 ? "+" : "";
    const pctRounded = Math.round(pct);
    const pctSign = pctRounded > 0 ? "+" : "";
    return {
      text: `${sign}${formatAggregateNumber(delta)} (${pctSign}${pctRounded}%)`,
      diff: true,
    };
  }

  if (normalizeCell(valA) === normalizeCell(valB)) return { text: "—", diff: false };
  return { text: "Alterado", diff: true };
}

function renderSheetCell(cell, side, highlightCol) {
  const isA = side === "a";
  const raw = isA
    ? (cell.status === "col-added" ? "" : cell.valA)
    : (cell.status === "col-removed" ? "" : cell.valB);
  const display = raw !== "" && raw != null ? raw : "—";
  const focus = cell.key === highlightCol && cell.status !== "equal" ? " cell-sheet--focus" : "";

  let statusClass = "";
  if (cell.ignored) {
    statusClass = "cell-sheet--ignored";
  } else if (isRemovalStatus(cell.status)) {
    statusClass = "cell-sheet--removed";
  } else if (cell.status === "changed") {
    statusClass = "cell-sheet--changed";
  } else if (cell.status === "value-added" || cell.status === "added" || cell.status === "col-added") {
    statusClass = side === "b" ? "cell-sheet--added" : "cell-sheet--missing";
  }

  const cls = [
    isA ? "cell-sheet-a" : "cell-sheet-b",
    statusClass,
    focus,
  ]
    .filter(Boolean)
    .join(" ");

  return `<td class="${cls}">${escapeHtml(display)}</td>`;
}

function renderVariationCell(cell) {
  const variation = computeVariation(cell);
  let statusClass = "cell-var--equal";

  if (variation.ignored) {
    statusClass = "cell-var--ignored";
  } else if (isRemovalStatus(cell.status)) {
    statusClass = "cell-var--removed";
  } else if (cell.status === "value-added" || cell.status === "added" || cell.status === "col-added") {
    statusClass = "cell-var--added";
  } else if (cell.status === "changed" || variation.diff) {
    statusClass = "cell-var--changed";
  }

  return `<td class="cell-var ${statusClass}">${escapeHtml(variation.text)}</td>`;
}

function renderSplitCells(cell, highlightCol) {
  return (
    renderSheetCell(cell, "a", highlightCol) +
    renderSheetCell(cell, "b", highlightCol) +
    renderVariationCell(cell)
  );
}

function renderCompareLegendFooter() {
  const labelA = escapeHtml(getFileLabelWithSheet("a"));
  const labelB = escapeHtml(getFileLabelWithSheet("b"));

  return `
    <div class="compare-legend-footer">
      <div class="compare-legend-footer__group">
        <div class="compare-legend-footer__item">
          <span class="legend-swatch legend-swatch--a"></span>
          <span><strong>${labelA}</strong></span>
        </div>
        <div class="compare-legend-footer__item">
          <span class="legend-swatch legend-swatch--b"></span>
          <span><strong>${labelB}</strong></span>
        </div>
        <div class="compare-legend-footer__item">
          <span class="legend-swatch legend-swatch--var"></span>
          <span><strong>Variação</strong> — Δ e % para números</span>
        </div>
      </div>
      <div class="compare-legend-footer__group compare-legend-footer__group--status">
        <div class="compare-legend-footer__item">
          <span class="legend-swatch legend-swatch--status-changed"></span>
          <span><strong>Modificado</strong> — valor alterado</span>
        </div>
        <div class="compare-legend-footer__item">
          <span class="legend-swatch legend-swatch--status-added"></span>
          <span><strong>Novo</strong> — linha ou coluna incluída</span>
        </div>
        <div class="compare-legend-footer__item">
          <span class="legend-swatch legend-swatch--status-removed"></span>
          <span><strong>Excluído</strong> — valor removido, zerado ou linha/coluna ausente</span>
        </div>
      </div>
    </div>`;
}

function renderTableDiff() {
  if (!state.comparison) return;

  const { columns } = state.comparison;
  const visibleRows = getFilteredRows();
  const highlightCol = state.activeFilters.column;

  const tableTop = `<div class="table-scroll">`;

  if (!visibleRows.length) {
    els.diffTable.innerHTML =
      tableTop +
      `<div class="table-empty">Nenhuma linha corresponde aos filtros atuais.</div></div>` +
      renderCompareLegendFooter();
    return;
  }

  const ignoredSet = new Set(state.ignoredColumns || []);
  const groupHeaderHtml = columns
    .map((col) => {
      const cls = [
        "col-group-head",
        col.status === "added" ? "col-head--added" : "",
        col.status === "removed" ? "col-head--removed" : "",
        col.key === highlightCol ? "col-head--active" : "",
        ignoredSet.has(col.key) ? "col-head--ignored" : "",
      ]
        .filter(Boolean)
        .join(" ");
      const ignoredTag = ignoredSet.has(col.key)
        ? `<span class="col-head__tag">ignorada</span>`
        : "";
      return `<th colspan="3" class="${cls}">${escapeHtml(col.key)}${ignoredTag}</th>`;
    })
    .join("");

  const fileNameA = getFileName("a");
  const fileNameB = getFileName("b");

  const subHeaderHtml = columns
    .map(
      () => `
      <th class="sub-head sub-head--a" title="${escapeHtml(fileNameA)}">${getFileDisplayName("a", 28)}</th>
      <th class="sub-head sub-head--b" title="${escapeHtml(fileNameB)}">${getFileDisplayName("b", 28)}</th>
      <th class="sub-head sub-head--var">Variação</th>`
    )
    .join("");

  const bodyHtml = visibleRows
    .map((row) => {
      const hasValueRemoval = row.cells.some((cell) => isRemovalStatus(cell.status));
      const rowClass =
        row.status === "added"
          ? "row--added"
          : hasValueRemoval || row.status === "removed"
            ? "row--removed"
            : row.status === "changed"
              ? "row--changed"
              : "";
      const cellsHtml = row.cells.map((cell) => renderSplitCells(cell, highlightCol)).join("");

      return `
        <tr class="${rowClass}">
          ${cellsHtml}
        </tr>`;
    })
    .join("");

  els.diffTable.innerHTML = `
    ${tableTop}
      <table class="data-table data-table--split">
        <thead>
          <tr>
            ${groupHeaderHtml}
          </tr>
          <tr>${subHeaderHtml}</tr>
        </thead>
        <tbody>${bodyHtml}</tbody>
      </table>
    </div>
    <div class="table-meta-bar">${visibleRows.length} linha(s) exibida(s)${state.rowFilter === "modified" ? " · somente modificadas" : ""}</div>
    ${renderCompareLegendFooter()}
  `;
}

function renderInsightsCenter() {
  els.detailTitle.textContent =
    state.compareMode === "aggregate"
      ? `Detalhe por grupo — ${state.groupByColumn}`
      : "Detalhe linha a linha";

  renderContextBar();
  renderKpis();
  renderNarrative();
  renderDimensionPanel();
  renderFilterChips();
  renderTableDiff();
  updateFilterButtons();
}

function setRowFilter(filter) {
  state.rowFilter = filter;
  updateFilterButtons();
  renderTableDiff();
}

function updateFilterButtons() {
  document.querySelectorAll(".view-toggle [data-filter]").forEach((btn) => {
    const active = btn.dataset.filter === state.rowFilter;
    btn.classList.toggle("is-active", active);
    btn.setAttribute("aria-selected", active);
  });
}

function scrollToDetail() {
  document.querySelector(".detail-section")?.scrollIntoView({ behavior: "smooth", block: "start" });
}

function updateFileUI(side, file) {
  const hint = side === "a" ? els.hintA : els.hintB;
  const card = side === "a" ? els.cardA : els.cardB;
  const clearBtn = side === "a" ? els.clearA : els.clearB;

  if (file) {
    const sheetNote = EXCEL_EXTENSIONS.has(getExtension(file.name)) ? " · Excel" : "";
    hint.textContent = `${file.name} (${formatBytes(file.size)}${sheetNote})`;
    card.classList.add("has-file");
    clearBtn.hidden = false;
  } else {
    hint.textContent = "CSV, TSV, XLSX ou JSON";
    card.classList.remove("has-file");
    clearBtn.hidden = true;
  }
  els.compareBtn.disabled = !(state.fileA && state.fileB);
}

async function handleFileSelect(side, file) {
  if (!file) return;
  if (!TABLE_EXTENSIONS.has(getExtension(file.name))) {
    alert(`Formato não suportado. Use CSV, TSV, XLSX, XLS ou JSON.`);
    return;
  }
  if (side === "a") { state.fileA = file; state.sourceA = null; state.selectedSheetA = null; }
  else { state.fileB = file; state.sourceB = null; state.selectedSheetB = null; }
  hideSheetSelection();
  hideCompareOptions();
  els.resultsSection.hidden = true;
  els.emptyState.hidden = false;
  state.comparison = null;
  updateFileUI(side, file);
}

function clearFile(side) {
  if (side === "a") { state.fileA = null; state.sourceA = null; state.selectedSheetA = null; els.fileA.value = ""; updateFileUI("a", null); }
  else { state.fileB = null; state.sourceB = null; state.selectedSheetB = null; els.fileB.value = ""; updateFileUI("b", null); }
  state.comparison = null;
  hideSheetSelection();
  hideCompareOptions();
  els.resultsSection.hidden = true;
  els.emptyState.hidden = false;
}

function resetAll() { clearFile("a"); clearFile("b"); }

async function proceedAfterSheets(sheetA, sheetB) {
  if (!state.sourceA || !state.sourceB) return;

  els.confirmSheetBtn.disabled = true;
  els.confirmSheetBtn.textContent = "Carregando...";

  try {
    const { tableA, tableB } = await loadTablesForOptions(sheetA, sheetB);
    showCompareOptions(tableA, tableB, sheetA, sheetB);
  } catch (err) {
    alert(err.message || "Erro ao carregar as tabelas.");
    console.error(err);
  } finally {
    els.confirmSheetBtn.disabled = false;
    els.confirmSheetBtn.textContent = "Continuar";
  }
}

async function prepareComparison() {
  if (!state.fileA || !state.fileB) return;
  els.compareBtn.disabled = true;
  els.compareBtn.textContent = "Mapeando abas...";
  try {
    const [sourceA, sourceB] = await Promise.all([loadFileSource(state.fileA), loadFileSource(state.fileB)]);
    state.sourceA = sourceA;
    state.sourceB = sourceB;
    state.selectedSheetA = null;
    state.selectedSheetB = null;
    if (needsSheetSelection(sourceA, sourceB)) {
      showSheetSelection();
      return;
    }
    await proceedAfterSheets(null, null);
  } catch (err) {
    alert(err.message || "Erro ao ler os arquivos.");
    console.error(err);
  } finally {
    els.compareBtn.disabled = !(state.fileA && state.fileB);
    els.compareBtn.textContent = "Comparar tabelas";
  }
}

function setupDragDrop(card, input, side) {
  ["dragenter", "dragover"].forEach((ev) => card.addEventListener(ev, (e) => { e.preventDefault(); card.classList.add("is-dragover"); }));
  ["dragleave", "drop"].forEach((ev) => card.addEventListener(ev, (e) => { e.preventDefault(); card.classList.remove("is-dragover"); }));
  card.addEventListener("drop", (e) => {
    const file = e.dataTransfer.files[0];
    if (file) { const dt = new DataTransfer(); dt.items.add(file); input.files = dt.files; handleFileSelect(side, file); }
  });
}

els.fileA.addEventListener("change", (e) => handleFileSelect("a", e.target.files[0]));
els.fileB.addEventListener("change", (e) => handleFileSelect("b", e.target.files[0]));
els.clearA.addEventListener("click", () => clearFile("a"));
els.clearB.addEventListener("click", () => clearFile("b"));
els.compareBtn.addEventListener("click", prepareComparison);
els.confirmSheetBtn.addEventListener("click", () => {
  proceedAfterSheets(getSelectedSheet("a"), getSelectedSheet("b"));
});
els.cancelSheetBtn.addEventListener("click", () => { hideSheetSelection(); els.emptyState.hidden = false; });
els.startCompareBtn.addEventListener("click", executeComparison);
els.cancelOptionsBtn.addEventListener("click", () => {
  hideCompareOptions();
  if (needsSheetSelection(state.sourceA, state.sourceB)) {
    showSheetSelection();
  } else {
    els.emptyState.hidden = false;
  }
});

document.querySelectorAll('input[name="column-mode"]').forEach((input) => {
  input.addEventListener("change", syncOptionsUI);
});
document.querySelectorAll('input[name="compare-mode"]').forEach((input) => {
  input.addEventListener("change", syncOptionsUI);
});
els.groupBySelect?.addEventListener("change", updateAggregatePreview);
els.columnPickerList?.addEventListener("change", updateAggregatePreview);
els.columnsSelectAll?.addEventListener("click", () => {
  els.columnPickerList.querySelectorAll('input[name="compare-col"]').forEach((i) => { i.checked = true; });
  updateAggregatePreview();
});
els.columnsSelectNone?.addEventListener("click", () => {
  els.columnPickerList.querySelectorAll('input[name="compare-col"]').forEach((i) => { i.checked = false; });
  updateAggregatePreview();
});
els.ignoreSuggestBtn?.addEventListener("click", () => {
  els.ignoreColumnList.querySelectorAll('input[name="ignore-col"]').forEach((input) => {
    if (shouldSuggestIgnoreColumn(input.value)) input.checked = true;
  });
  populateContextColumnSelect();
});
els.ignoreClearBtn?.addEventListener("click", () => {
  els.ignoreColumnList.querySelectorAll('input[name="ignore-col"]').forEach((input) => {
    input.checked = false;
  });
  populateContextColumnSelect();
});
els.ignoreColumnList?.addEventListener("change", populateContextColumnSelect);
els.contextColumnSelect?.addEventListener("change", () => {
  const contextCol = getContextColumnOption();
  if (!contextCol) return;
  els.ignoreColumnList.querySelectorAll('input[name="ignore-col"]').forEach((input) => {
    if (input.value === contextCol) input.checked = false;
  });
});
els.resetBtn.addEventListener("click", resetAll);
els.focusBtn.addEventListener("click", applyFocusFilter);

document.querySelector(".view-toggle")?.addEventListener("click", (event) => {
  const btn = event.target.closest("[data-filter]");
  if (!btn) return;
  setRowFilter(btn.dataset.filter);
});

setupDragDrop(els.cardA, els.fileA, "a");
setupDragDrop(els.cardB, els.fileB, "b");
