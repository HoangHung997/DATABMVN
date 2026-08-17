import assert from "node:assert/strict";

const elements = new Map();
function element(id) {
  if (!elements.has(id)) {
    elements.set(id, {
      textContent: "",
      listeners: new Map(),
      addEventListener(name, handler) {
        this.listeners.set(name, handler);
      }
    });
  }
  return elements.get(id);
}

globalThis.document = { getElementById: element };
globalThis.window = globalThis;
globalThis.window.addEventListener = () => {};

let createCount = 0;
let saveRequestCount = 0;
let activeOrder = 0;
let liveSheets = [];
let hooks = {};
let selectedRanges = [{ row: [0, 0], column: [0, 0] }];
let serverWorkbook = {
  workbookPath: "C:\\Test\\data.dlda",
  sheetName: "TTC",
  headers: ["Field", "Value"],
  rows: [["TenDuAn", "Project"]],
  sheets: [
    {
      name: "TTC",
      headers: ["Field", "Value"],
      rows: [["TenDuAn", "Project"]],
      formulas: [],
      cellFormats: [
        [{ styleIndex: 8, fontName: "Arial", fontSize: 11, bold: true, fontColor: "#FF0000", horizontalAlignment: "center", wrapText: true }],
        [null, { styleIndex: 18, fontName: "Times New Roman", fontSize: 14, fontColor: "#0000FF", horizontalAlignment: "right", wrapText: true }]
      ],
      columnWidths: [88, 240],
      rowHeights: [32, 58]
    },
    { name: "DL", headers: ["Field", "Value"], rows: [["DiaDiem", "Ha Noi"]], formulas: [] }
  ]
};

function materializeSheet(sheet) {
  const data = Array.from({ length: sheet.row }, () => Array(sheet.column).fill(null));
  for (const cell of sheet.celldata || []) data[cell.r][cell.c] = cell.v;
  return { ...sheet, data };
}

globalThis.luckysheet = {
  destroy() {
    liveSheets = [];
  },
  create(options) {
    createCount += 1;
    hooks = options.hook || {};
    liveSheets = options.data.map(materializeSheet);
    activeOrder = Math.max(0, liveSheets.findIndex(sheet => sheet.status === 1));
  },
  getAllSheets() {
    return liveSheets;
  },
  getSheet() {
    return liveSheets[activeOrder] || null;
  },
  getSheetData() {
    return liveSheets[activeOrder]?.data || [];
  },
  getRange() {
    return structuredClone(selectedRanges);
  },
  setRangeShow(range) {
    selectedRanges = [structuredClone(range)];
  },
  luckysheetrefreshgrid(scrollLeft, scrollTop) {
    if (liveSheets[activeOrder]) {
      liveSheets[activeOrder].scrollLeft = scrollLeft;
      liveSheets[activeOrder].scrollTop = scrollTop;
    }
  },
  setSheetActive(order) {
    activeOrder = order;
    liveSheets.forEach((sheet, index) => { sheet.status = index === order ? 1 : 0; });
    hooks.sheetActivate?.(liveSheets[order].index);
    return liveSheets[order];
  }
};

globalThis.fetch = async (url, options = {}) => {
  if (options.method === "POST") {
    saveRequestCount += 1;
    serverWorkbook = JSON.parse(options.body);
    return { ok: true, text: async () => "" };
  }
  return { ok: true, json: async () => structuredClone(serverWorkbook), text: async () => "" };
};

const scriptUrl = new URL(
  "../../src/H2.Desktop/MacBridgeAssets/spreadsheet/h2-spreadsheet.js",
  import.meta.url
);
await import(`${scriptUrl.href}?test=${Date.now()}`);

for (let attempt = 0; attempt < 50 && createCount === 0; attempt += 1)
  await new Promise(resolve => setTimeout(resolve, 10));
await new Promise(resolve => setTimeout(resolve, 400));

assert.equal(createCount, 1);
assert.equal(window.h2HasUnsavedChanges(), false);
assert.equal(liveSheets[0].data[1][1].h2StyleIndex, 18);
assert.equal(liveSheets[0].data[1][1].ff, 0);
assert.equal(liveSheets[0].data[1][1].fc, "#0000FF");
assert.equal(liveSheets[0].config.columnlen[1], 240);
assert.equal(liveSheets[0].config.rowlen[1], 58);

selectedRanges = [{ row: [7, 7], column: [1, 1] }];
liveSheets[0].scrollLeft = 34;
liveSheets[0].scrollTop = 260;

await window.h2OpenWorkbook(serverWorkbook.workbookPath, "DL", false);
assert.equal(createCount, 1, "same-workbook sheet switch must not recreate Luckysheet");
assert.equal(luckysheet.getSheet().name, "DL");

await window.h2OpenWorkbook(serverWorkbook.workbookPath, "TTC", false);
await new Promise(resolve => setTimeout(resolve, 60));
assert.deepEqual(selectedRanges, [{ row: [7, 7], column: [1, 1] }]);
assert.equal(luckysheet.getSheet().scrollLeft, 34);
assert.equal(luckysheet.getSheet().scrollTop, 260);

hooks.updated();
assert.equal(window.h2HasUnsavedChanges(), true);
await window.h2SaveWorkbook();
assert.equal(saveRequestCount, 1);
assert.equal(window.h2HasUnsavedChanges(), false);
assert.equal(serverWorkbook.sheets[0].cellFormats[1][1].styleIndex, 18);
assert.equal(serverWorkbook.sheets[0].columnWidths[1], 240);
assert.equal(serverWorkbook.sheets[0].rowHeights[1], 58);

await window.h2SaveWorkbook();
assert.equal(saveRequestCount, 1, "clean workbook must not be posted again");

console.log("h2-spreadsheet session test passed");
