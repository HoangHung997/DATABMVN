import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";

const scriptUrl = new URL("../../src/H2.Desktop/MacBridgeAssets/word/taskpane.js", import.meta.url);
const source = fs.readFileSync(scriptUrl, "utf8");
const hooks = {};
const elements = {
  status: { textContent: "" },
  reconnectButton: { addEventListener() {} }
};
const context = {
  console,
  Date,
  Intl,
  Map,
  Number,
  Object,
  RegExp,
  String,
  WebSocket: class {},
  document: { getElementById: id => elements[id] },
  Office: { onReady() {} },
  __H2_WORD_FORMAT_TESTS__: hooks
};
context.globalThis = context;

vm.runInNewContext(source, context, { filename: scriptUrl.pathname });

assert.equal(hooks.normalizeFieldFormat("Rutgon0,Upper"), "RUTGON0,UPPER");
assert.equal(hooks.normalizeFieldFormat("rutgon1,#,##0vi"), "RUTGON1,#,##0VN");
assert.equal(hooks.applyMergeFormat("abc", "upper", ["abc"]), "ABC");
assert.equal(hooks.applyMergeFormat("2026-07-09", "dd/mm/yyyy", ["2026-07-09"]), "09/07/2026");
assert.equal(hooks.applyMergeFormat("1234567", "#.##vn", ["1234567"]), "1.234.567");
assert.equal(hooks.applyMergeFormat("1234567", "#.###en", ["1234567"]), "1,234,567");
assert.equal(hooks.applyMergeFormat("1234567.89", "#.###,00vn", ["1234567.89"]), "1.234.567,89");
assert.equal(hooks.applyMergeFormat("1234567.89", "#,###.00en", ["1234567.89"]), "1,234,567.89");
assert.equal(hooks.normalizeWordText("Dong 1_x000d__x000a_Dong 2"), "Dong 1\nDong 2");
assert.equal(hooks.normalizeWordText("Dong 1_x000A_Dong 2"), "Dong 1\nDong 2");
assert.equal(hooks.applyMergeFormat(
  "primary",
  "rutgon0",
  ["primary", "Dong 1_x005F_x000A_Dong 2"]),
"Dong 1\nDong 2");
assert.equal(
  hooks.migratedFieldCode(
    ' MERGEFIELD TC_TenDuAn \\@ "UPPER" ',
    [{ oldField: "TC_TenDuAn", newField: "TenDuAn" }]),
  ' MERGEFIELD TenDuAn \\@ "UPPER" ');
assert.equal(
  hooks.migratedFieldCode(
    " MERGEFIELD OLD ",
    [{ oldField: "old", newField: "Field Moi" }]),
  ' MERGEFIELD "Field Moi" ');
assert.equal(
  hooks.migratedFieldCode(
    " MERGEFIELD UNLISTED ",
    [{ oldField: "OLD", newField: "NEW" }]),
  null);

console.log("H2 Word format tests passed.");
