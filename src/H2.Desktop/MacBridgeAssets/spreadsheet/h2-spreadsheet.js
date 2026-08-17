(function () {
  const stateText = document.getElementById("stateText");
  const titleText = document.getElementById("workbookTitle");
  const saveButton = document.getElementById("saveButton");
  const reloadButton = document.getElementById("reloadButton");
  let currentWorkbook = null;
  let activeSheetName = "Sheet1";
  let loadingSheet = false;
  let dirty = false;
  let revision = 0;
  let savePromise = null;
  let loadVersion = 0;
  let autoFitTimer = null;
  let adjustingRows = false;
  const viewStates = new Map();

  function setState(text) {
    stateText.textContent = text;
  }

  function normalizeSpreadsheetText(value) {
    return String(value == null ? "" : value)
      .replace(/_x005f_x000d__x005f_x000a_/gi, "\n")
      .replace(/_x005f_x000a__x005f_x000d_/gi, "\n")
      .replace(/_x005f_x000d_(?:\r\n?|\n)/gi, "\n")
      .replace(/_x000d_(?:_x000a_|\r\n?|\n)/gi, "\n")
      .replace(/_x005f_x000[ad]_/gi, "\n")
      .replace(/_x000[ad]_/gi, "\n")
      .replace(/\r\n?/g, "\n");
  }

  function cellValue(cell) {
    if (!cell) return "";
    if (cell.v !== undefined && cell.v !== null) return normalizeSpreadsheetText(cell.v);
    if (cell.m !== undefined && cell.m !== null) return normalizeSpreadsheetText(cell.m);
    return "";
  }

  function fileName(path) {
    if (!path) return "H2 Spreadsheet";
    return path.split(/[\\/]/).pop() || path;
  }

  function normalizedPath(path) {
    return String(path || "").replace(/\\/g, "/").toLowerCase();
  }

  function cellFormula(cell) {
    if (!cell || cell.f === undefined || cell.f === null) return null;
    const formula = String(cell.f).trim();
    return formula ? formula.replace(/^=/, "") : null;
  }

  function fontFamilyIndex(name) {
    const normalized = String(name || "").toLowerCase();
    if (normalized === "times new roman") return 0;
    if (normalized === "arial") return 1;
    if (normalized === "tahoma") return 2;
    if (normalized === "verdana") return 3;
    if (normalized.includes("microsoft") || normalized.includes("aptos")) return 4;
    return 1;
  }

  function horizontalAlignment(value) {
    const normalized = String(value || "").toLowerCase();
    if (normalized === "center" || normalized === "centercontinuous") return 0;
    if (normalized === "right") return 2;
    return 1;
  }

  function verticalAlignment(value) {
    const normalized = String(value || "").toLowerCase();
    if (normalized === "top") return 1;
    if (normalized === "bottom") return 2;
    return 0;
  }

  function applyCellFormat(cell, format, header) {
    if (!format) {
      cell.bg = header ? "#eef2f7" : null;
      cell.bl = header ? 1 : 0;
      cell.tb = 2;
      cell.ct = { fa: "General", t: "g" };
      cell.fc = "#0f172a";
      return cell;
    }

    cell.h2StyleIndex = Number(format.styleIndex || 0);
    cell.h2FontName = format.fontName || null;
    if (format.fontName) cell.ff = fontFamilyIndex(format.fontName);
    if (Number(format.fontSize) > 0) cell.fs = Number(format.fontSize);
    if (format.fontColor) cell.fc = format.fontColor;
    cell.bl = format.bold ? 1 : 0;
    cell.it = format.italic ? 1 : 0;
    cell.un = format.underline ? 1 : 0;
    cell.cl = format.strike ? 1 : 0;
    if (format.fillColor) cell.bg = format.fillColor;
    cell.ht = horizontalAlignment(format.horizontalAlignment);
    cell.vt = verticalAlignment(format.verticalAlignment);
    cell.tb = format.wrapText ? 2 : 0;
    cell.ct = { fa: format.numberFormat || "General", t: "g" };
    return cell;
  }

  function buildCell(value, header, formula, format) {
    const text = normalizeSpreadsheetText(value);
    const cell = applyCellFormat({
      v: text,
      m: text
    }, format, header);
    if (formula) cell.f = `=${String(formula).replace(/^=/, "")}`;
    return cell;
  }

  function columnWidth(columnIndex, columnLengths) {
    const configured = Number(columnLengths && columnLengths[columnIndex]);
    if (Number.isFinite(configured) && configured > 0) return configured;
    return columnIndex === 0 ? 210 : columnIndex === 1 ? 280 : columnIndex === 2 ? 190 : 96;
  }

  function wrappedLineCount(value, width) {
    const text = String(value == null ? "" : value).replace(/\r\n?/g, "\n");
    const charactersPerLine = Math.max(4, Math.floor((width - 14) / 7));
    return text.split("\n").reduce((total, line) =>
      total + Math.max(1, Math.ceil(Math.max(1, line.length) / charactersPerLine)), 0);
  }

  function rowHeightForValues(values, columnLengths, isHeader) {
    let lines = 1;
    for (let columnIndex = 0; columnIndex < values.length; columnIndex += 1) {
      lines = Math.max(lines, wrappedLineCount(values[columnIndex], columnWidth(columnIndex, columnLengths)));
    }
    return Math.min(360, Math.max(isHeader ? 28 : 26, lines * 19 + 8));
  }

  function buildRowLengths(rows, columnLengths, configuredHeights) {
    const rowLengths = {};
    for (let rowIndex = 0; rowIndex < rows.length; rowIndex += 1) {
      const calculated = rowHeightForValues(rows[rowIndex] || [], columnLengths, rowIndex === 0);
      const configured = Number(configuredHeights && configuredHeights[rowIndex]);
      rowLengths[rowIndex] = Number.isFinite(configured) && configured > 0
        ? Math.max(configured, calculated)
        : calculated;
    }
    return rowLengths;
  }

  function liveRowValues(sheet) {
    const data = sheet && sheet.data ? sheet.data : [];
    return data.map(row => (row || []).map(cellValue));
  }

  function autoFitActiveSheetRows() {
    if (adjustingRows ||
        typeof luckysheet.getSheet !== "function" ||
        typeof luckysheet.setRowHeight !== "function") return;
    const sheet = luckysheet.getSheet();
    if (!sheet) return;

    const config = sheet.config || {};
    const next = buildRowLengths(liveRowValues(sheet), config.columnlen || {});
    const current = config.rowlen || {};
    const changed = {};
    Object.keys(next).forEach(key => {
      if (Math.abs(Number(current[key] || 0) - Number(next[key])) > 0.5) changed[key] = next[key];
    });
    if (Object.keys(changed).length === 0) return;

    adjustingRows = true;
    try {
      const order = Number.isFinite(Number(sheet.order)) ? Number(sheet.order) : undefined;
      luckysheet.setRowHeight(changed, order === undefined ? {} : { order });
    } finally {
      adjustingRows = false;
    }
  }

  function queueAutoFitRows(delay) {
    window.clearTimeout(autoFitTimer);
    autoFitTimer = window.setTimeout(autoFitActiveSheetRows, delay == null ? 100 : delay);
  }

  function workbookSheets(workbook) {
    if (workbook.sheets && workbook.sheets.length > 0) return workbook.sheets;
    return [{
      name: workbook.sheetName || "Sheet1",
      headers: workbook.headers || [],
      rows: workbook.rows || [],
      formulas: workbook.formulas || []
    }];
  }

  function sheetName(sheet, index) {
    return sheet.name || `Sheet${index + 1}`;
  }

  function resolveActiveSheetName(workbook, sheets, preferredName) {
    const requested = preferredName || workbook.sheetName || activeSheetName;
    const activeSheet = sheets.find(sheet => sheet.name === requested) || sheets[0];
    return activeSheet ? activeSheet.name : "Sheet1";
  }

  function buildLuckysheetSheet(sheet, index, activeName) {
    const headers = sheet.headers || [];
    const rows = sheet.rows || [];
    const allRows = [headers].concat(rows);
    const formulas = sheet.formulas || [];
    const formats = sheet.cellFormats || [];
    const columnCount = Math.max(1, ...allRows.map(row => row.length));
    const rowCount = Math.max(24, allRows.length + 8);
    const cells = [];
    const columnLengths = {};
    const configuredWidths = sheet.columnWidths || [];
    for (let columnIndex = 0; columnIndex < columnCount; columnIndex += 1) {
      const configured = Number(configuredWidths[columnIndex]);
      columnLengths[columnIndex] = Number.isFinite(configured) && configured > 0
        ? configured
        : columnIndex === 0 ? 210 : columnIndex === 1 ? 280 : columnIndex === 2 ? 190 : 96;
    }

    for (let r = 0; r < allRows.length; r += 1) {
      const row = allRows[r] || [];
      for (let c = 0; c < columnCount; c += 1) {
        const value = row[c] == null ? "" : row[c];
        const formula = formulas[r] && formulas[r][c] ? formulas[r][c] : null;
        const format = formats[r] && formats[r][c] ? formats[r][c] : null;
        if (value !== "" || formula || format || r === 0) {
          cells.push({ r, c, v: buildCell(value, r === 0, formula, format) });
        }
      }
    }

    return {
      name: sheetName(sheet, index),
      index: String(index),
      order: index,
      status: sheetName(sheet, index) === activeName ? 1 : 0,
      row: rowCount,
      column: Math.max(12, columnCount + 4),
      h2ColumnCount: columnCount,
      h2RowCount: allRows.length,
      celldata: cells,
      config: {
        columnlen: columnLengths,
        rowlen: buildRowLengths(allRows, columnLengths, sheet.rowHeights || [])
      },
      calcChain: []
    };
  }

  function buildLuckysheetData(workbook, preferredActiveName) {
    const sheets = workbookSheets(workbook);
    const activeName = resolveActiveSheetName(workbook, sheets, preferredActiveName);
    return sheets.map((sheet, index) => buildLuckysheetSheet(sheet, index, activeName));
  }

  function viewStateKey(name) {
    return `${normalizedPath(currentWorkbook && currentWorkbook.workbookPath)}|${String(name || "").toLowerCase()}`;
  }

  function captureViewState() {
    if (!currentWorkbook || typeof luckysheet.getSheet !== "function") return null;
    const sheet = luckysheet.getSheet();
    if (!sheet) return null;
    const name = sheetName(sheet, Number(sheet.order) || 0);
    const ranges = typeof luckysheet.getRange === "function" ? luckysheet.getRange() : [];
    const snapshot = {
      sheetName: name,
      ranges: JSON.parse(JSON.stringify(ranges || [])),
      scrollLeft: Number(sheet.scrollLeft || 0),
      scrollTop: Number(sheet.scrollTop || 0)
    };
    viewStates.set(viewStateKey(name), snapshot);
    activeSheetName = name;
    currentWorkbook.sheetName = name;
    return snapshot;
  }

  function restoreViewState(name) {
    const snapshot = viewStates.get(viewStateKey(name));
    if (!snapshot) return false;
    window.setTimeout(() => {
      const sheet = typeof luckysheet.getSheet === "function" ? luckysheet.getSheet() : null;
      if (!sheet || String(sheet.name).toLowerCase() !== String(name).toLowerCase()) return;
      sheet.scrollLeft = snapshot.scrollLeft;
      sheet.scrollTop = snapshot.scrollTop;
      if (snapshot.ranges && snapshot.ranges.length > 0) {
        sheet.luckysheet_select_save = JSON.parse(JSON.stringify(snapshot.ranges));
        if (typeof luckysheet.setRangeShow === "function") {
          luckysheet.setRangeShow(snapshot.ranges[0], { show: true });
        } else if (typeof luckysheet.setluckysheet_select_save === "function") {
          luckysheet.setluckysheet_select_save(snapshot.ranges);
          if (typeof luckysheet.selectHightlightShow === "function") luckysheet.selectHightlightShow();
        }
      }
      if (typeof luckysheet.luckysheetrefreshgrid === "function") {
        luckysheet.luckysheetrefreshgrid(snapshot.scrollLeft, snapshot.scrollTop);
      }
    }, 30);
    return true;
  }

  function createSheet(workbook, preferredActiveName) {
    const sheets = workbookSheets(workbook);
    activeSheetName = resolveActiveSheetName(workbook, sheets, preferredActiveName);
    workbook.sheetName = activeSheetName;
    const data = buildLuckysheetData(workbook, activeSheetName);
    currentWorkbook = workbook;
    dirty = false;
    revision = 0;
    const count = sheets.length;
    titleText.textContent = `${fileName(workbook.workbookPath)} - ${count} sheet${count === 1 ? "" : "s"}`;
    loadingSheet = true;
    luckysheet.destroy();
    luckysheet.create({
      container: "luckysheet",
      lang: "en",
      data,
      allowEdit: true,
      showinfobar: false,
      showsheetbar: true,
      showsheetbarConfig: {
        add: false,
        menu: false,
        sheet: true
      },
      showtoolbarConfig: {
        image: false,
        chart: false,
        pivotTable: false,
        frozenMode: true
      },
      forceCalculation: true,
      hook: {
        sheetActivate: function (index) {
          const liveSheets = luckysheet.getAllSheets() || [];
          const active = liveSheets.find(sheet => String(sheet.index) === String(index)) || liveSheets[index];
          if (!active) return;
          activeSheetName = sheetName(active, index);
          currentWorkbook.sheetName = activeSheetName;
          setState(`Sheet: ${activeSheetName}`);
          restoreViewState(activeSheetName);
        },
        updated: function () {
          if (loadingSheet) return;
          dirty = true;
          revision += 1;
          setState("Chua luu");
          if (!adjustingRows) queueAutoFitRows(120);
        }
      }
    });
    window.setTimeout(() => {
      loadingSheet = false;
      restoreViewState(activeSheetName);
    }, 350);
  }

  function activateSheet(name) {
    captureViewState();
    const requested = String(name || "").toLowerCase();
    const liveSheets = luckysheet.getAllSheets() || [];
    const targetIndex = liveSheets.findIndex(sheet =>
      String(sheetName(sheet, 0)).toLowerCase() === requested);
    if (targetIndex < 0) return false;

    const target = liveSheets[targetIndex];
    const order = Number.isFinite(Number(target.order)) ? Number(target.order) : targetIndex;
    activeSheetName = sheetName(target, targetIndex);
    if (currentWorkbook) currentWorkbook.sheetName = activeSheetName;

    const current = typeof luckysheet.getSheet === "function" ? luckysheet.getSheet() : null;
    if (current && String(current.name).toLowerCase() === requested) {
      restoreViewState(activeSheetName);
      return true;
    }

    loadingSheet = true;
    try {
      luckysheet.setSheetActive(order);
    } finally {
      loadingSheet = false;
    }
    setState(`Sheet: ${activeSheetName}`);
    restoreViewState(activeSheetName);
    return true;
  }

  async function loadWorkbook(preferredActiveName) {
    const requestVersion = ++loadVersion;
    setState("Dang tai DLDA...");
    const response = await fetch("/api/workbook", { cache: "no-store" });
    if (!response.ok) throw new Error(await response.text());
    const workbook = await response.json();
    if (requestVersion !== loadVersion) return;
    if (!workbook || !workbook.workbookPath) {
      createSheet({ workbookPath: "", sheetName: "Sheet1", headers: ["Field", "Value"], rows: [], sheets: [] });
      setState("Chua chon DLDA");
      return;
    }

    createSheet(workbook, preferredActiveName);
    setState("San sang");
  }

  function fontFamilyName(value, fallback) {
    if (fallback) return fallback;
    return ["Times New Roman", "Arial", "Tahoma", "Verdana", "Aptos Narrow"][Number(value)] || "Arial";
  }

  function readCellFormat(cell) {
    if (!cell) return null;
    const hasOriginalStyle = cell.h2StyleIndex !== undefined && cell.h2StyleIndex !== null;
    const hasLiveStyle = cell.ff !== undefined || cell.fs !== undefined || cell.fc || cell.bg ||
      cell.bl || cell.it || cell.un || cell.cl || cell.ht !== undefined || cell.vt !== undefined || cell.tb;
    if (!hasOriginalStyle && !hasLiveStyle) return null;

    const horizontal = Number(cell.ht) === 0 ? "center" : Number(cell.ht) === 2 ? "right" : "left";
    const vertical = Number(cell.vt) === 1 ? "top" : Number(cell.vt) === 2 ? "bottom" : "center";
    return {
      styleIndex: Number(cell.h2StyleIndex || 0),
      fontName: fontFamilyName(cell.ff, cell.h2FontName),
      fontSize: Number(cell.fs) > 0 ? Number(cell.fs) : null,
      fontColor: cell.fc || null,
      bold: Number(cell.bl) === 1,
      italic: Number(cell.it) === 1,
      underline: Number(cell.un) === 1,
      strike: Number(cell.cl) === 1,
      fillColor: cell.bg || null,
      numberFormat: cell.ct && cell.ct.fa ? cell.ct.fa : "General",
      horizontalAlignment: horizontal,
      verticalAlignment: vertical,
      wrapText: Number(cell.tb) === 2
    };
  }

  function indexedLengths(source, count) {
    const values = [];
    for (let index = 0; index < count; index += 1) {
      const value = Number(source && source[index]);
      values.push(Number.isFinite(value) && value > 0 ? value : null);
    }
    return values;
  }

  function readRowsFromSheet(sheet) {
    const data = sheet && sheet.data ? sheet.data : [];
    const rows = [];
    const formulas = [];
    const cellFormats = [];
    for (let r = 0; r < data.length; r += 1) {
      const sourceRow = data[r] || [];
      const row = [];
      const formulaRow = [];
      const formatRow = [];
      for (let c = 0; c < sourceRow.length; c += 1) {
        row.push(cellValue(sourceRow[c]));
        formulaRow.push(cellFormula(sourceRow[c]));
        formatRow.push(readCellFormat(sourceRow[c]));
      }
      while (row.length > 0
        && row[row.length - 1] === ""
        && !formulaRow[formulaRow.length - 1]
        && !formatRow[formatRow.length - 1]) {
        row.pop();
        formulaRow.pop();
        formatRow.pop();
      }
      rows.push(row);
      formulas.push(formulaRow);
      cellFormats.push(formatRow);
    }

    while (rows.length > 0
      && rows[rows.length - 1].length === 0
      && formulas[formulas.length - 1].length === 0
      && cellFormats[cellFormats.length - 1].length === 0) {
      rows.pop();
      formulas.pop();
      cellFormats.pop();
    }
    const config = sheet && sheet.config ? sheet.config : {};
    const columnCount = Math.max(Number(sheet && sheet.h2ColumnCount) || 0,
      ...rows.map(row => row.length), 0);
    const rowCount = Math.max(Number(sheet && sheet.h2RowCount) || 0, rows.length);
    return {
      rows,
      formulas,
      cellFormats,
      columnWidths: indexedLengths(config.columnlen || {}, columnCount),
      rowHeights: indexedLengths(config.rowlen || {}, rowCount)
    };
  }

  function readWorkbookFromLuckysheet() {
    const sheets = (luckysheet.getAllSheets() || []).map((sheet, index) => {
      const sheetData = readRowsFromSheet(sheet);
      const headers = sheetData.rows.length > 0 ? sheetData.rows[0] : [];
      const bodyRows = sheetData.rows.slice(1);
      return {
        name: sheetName(sheet, index),
        headers,
        rows: bodyRows,
        formulas: sheetData.formulas,
        cellFormats: sheetData.cellFormats,
        columnWidths: sheetData.columnWidths,
        rowHeights: sheetData.rowHeights,
        status: sheet.status
      };
    });

    if (sheets.length === 0) {
      const sheetData = readRowsFromSheet({ data: luckysheet.getSheetData() });
      sheets.push({
        name: currentWorkbook.sheetName || "Sheet1",
        headers: sheetData.rows.length > 0 ? sheetData.rows[0] : [],
        rows: sheetData.rows.slice(1),
        formulas: sheetData.formulas,
        cellFormats: sheetData.cellFormats,
        columnWidths: sheetData.columnWidths,
        rowHeights: sheetData.rowHeights,
        status: 1
      });
    }

    const liveActive = typeof luckysheet.getSheet === "function" ? luckysheet.getSheet() : null;
    const active = sheets.find(sheet => sheet.name === liveActive?.name)
      || sheets.find(sheet => sheet.status === 1)
      || sheets.find(sheet => sheet.name === activeSheetName)
      || sheets[0];
    activeSheetName = active.name;
    currentWorkbook.sheetName = active.name;
    return { sheets, active };
  }

  async function saveWorkbook() {
    if (!currentWorkbook) {
      setState("Chua co DLDA de luu");
      return;
    }

    if (savePromise) return savePromise;
    if (!dirty) {
      setState("Da luu");
      return;
    }

    const savedRevision = revision;
    savePromise = (async () => {
      const workbookData = readWorkbookFromLuckysheet();
      const active = workbookData.active;
      const payload = {
        workbookPath: currentWorkbook.workbookPath,
        sheetName: active.name,
        headers: active.headers,
        rows: active.rows,
        formulas: active.formulas,
        cellFormats: active.cellFormats,
        columnWidths: active.columnWidths,
        rowHeights: active.rowHeights,
        sheets: workbookData.sheets.map(sheet => ({
          name: sheet.name,
          headers: sheet.headers,
          rows: sheet.rows,
          formulas: sheet.formulas,
          cellFormats: sheet.cellFormats,
          columnWidths: sheet.columnWidths,
          rowHeights: sheet.rowHeights
        }))
      };

      setState("Dang luu...");
      const response = await fetch("/api/workbook/save", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload)
      });

      if (!response.ok) throw new Error(await response.text());
      currentWorkbook = payload;
      dirty = revision !== savedRevision;
      setState(dirty ? "Chua luu" : "Da luu");
    })();

    try {
      await savePromise;
    } finally {
      savePromise = null;
    }
  }

  saveButton.addEventListener("click", () => saveWorkbook().catch(error => setState(error.message)));
  reloadButton.addEventListener("click", () => loadWorkbook(activeSheetName).catch(error => setState(error.message)));
  document.getElementById("luckysheet").addEventListener("pointerup", () => queueAutoFitRows(80));
  window.h2HasUnsavedChanges = function () {
    return dirty;
  };
  window.h2SuspendView = function () {
    return captureViewState();
  };
  window.h2ResumeView = function () {
    const restored = restoreViewState(activeSheetName);
    return { sheetName: activeSheetName, restored };
  };
  window.h2OpenState = "idle";
  window.h2OpenWorkbook = async function (workbookPath, preferredSheet, forceReload) {
    window.h2OpenState = "opening";
    try {
      const sameWorkbook = currentWorkbook &&
        normalizedPath(currentWorkbook.workbookPath) === normalizedPath(workbookPath);
      if (!sameWorkbook) viewStates.clear();
      if (forceReload || !sameWorkbook)
        await loadWorkbook(preferredSheet);

      if (!activateSheet(preferredSheet)) {
        await loadWorkbook(preferredSheet);
        if (!activateSheet(preferredSheet))
          throw new Error(`Khong tim thay sheet: ${preferredSheet}`);
      }
      window.h2OpenState = "ready";
    } catch (error) {
      window.h2OpenState = `error:${error && error.message ? error.message : String(error)}`;
      throw error;
    }
  };
  window.h2SaveState = "idle";
  window.h2SaveWorkbook = async function () {
    window.h2SaveState = "saving";
    try {
      await saveWorkbook();
      window.h2SaveState = "saved";
    } catch (error) {
      window.h2SaveState = `error:${error && error.message ? error.message : String(error)}`;
      throw error;
    }
  };
  window.addEventListener("beforeunload", event => {
    if (!dirty) return;
    event.preventDefault();
    event.returnValue = "";
  });

  loadWorkbook().catch(error => setState(error.message));
})();
