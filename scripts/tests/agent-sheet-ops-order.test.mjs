// A list of Agent operations is read once and then run one by one. A sheet
// operation (add, rename, copy, move, delete) holds the place of its sheet as a
// number, and an earlier operation of the same list may change that place. The
// same moveSheet sent twice moved a second sheet (live run of 2026-12-24).
// Runs the real batch reader of src/modules/agent/contracts.js, the real
// resolvers of normalization.js and the real sheet operations (no browser).
import test from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import vm from "node:vm";

const read = (path) => readFileSync(new URL(`../../src/modules/${path}`, import.meta.url), "utf8");
function fn(source, name) {
  const match = new RegExp(`^(?:async )?function ${name}\\(`, "m").exec(source);
  assert.ok(match, name);
  const rest = source.slice(match.index + 10);
  const end = /^(?:\/\/ |async function |function |export )/m.exec(rest);
  return source.slice(match.index, end ? match.index + 10 + end.index : source.length);
}
const REAL = [
  ["agent/contracts.js", ["normalizeCwsAgentOpsBatch", "projectAgentSheetOperation", "withCwsAgentOpSemantic", "cwsAgentOpsMayChangeSheetStructure"]],
  ["agent/operations.js", ["cwsAgentResolveOperationForApply"]],
  ["agent/normalization.js", ["normalizeCwsAgentAddSheetOp", "normalizeCwsAgentRenameSheetOp", "normalizeCwsAgentMoveSheetOp",
    "normalizeCwsAgentDeleteSheetOp", "cwsAgentTargetSheetIndexForOp", "cwsAgentNamedSheetIndex", "cwsAgentSheetIndexByName",
    "cwsAgentSheetInsertIndexForOp", "cwsAgentHasSheetPlacementTarget", "cwsAgentSheetNameText", "cwsAgentInteger"]],
  ["agent/shapes-and-sheet-operations.js", ["applyCwsAgentAddSheetOp", "applyCwsAgentRenameSheetOp", "applyCwsAgentMoveSheetOp",
    "applyCwsAgentDeleteSheetOp"]],
];
// The order of the sheets only: what a change does to the formulas that refer to
// them is tested in excel-table-references.test.mjs.
const ORDER = {
  assertStructureWritable() {},
  insertSheetModels(model, index, added) { model.sheets.splice(index, 0, ...added); },
  moveSheetModel(model, from, to) { model.sheets.splice(to, 0, ...model.sheets.splice(from, 1)); },
  removeSheetModels(model, indexes) { model.sheets = model.sheets.filter((_sheet, index) => !indexes.includes(index)); },
  changeSheetOrder(_model, _order, { rename }) { rename.sheet.name = rename.name; },
};

function host(names) {
  const state = { model: { sheets: names.map((name) => ({ name, cells: {} })) }, activeSheetIndex: 0, selectionRange: null, selectionRanges: [] };
  const noop = () => {};
  const context = {
    ...ORDER, state, cwsAgentOperationSources: new WeakMap(), cloneJsonLikeValue: (value) => JSON.parse(JSON.stringify(value)),
    normalizeSemantic: (value) => value ?? null, validateCwsAgentOpsContract: noop, setStatus: noop, clearSheetSelectionState: noop,
    refreshCwsAgentWorkbookAfterSheetStructureChange: noop, pushSheetMoveHistory: noop, pushSheetInsertHistory: noop,
    pushSheetDeleteHistory: noop, pushHistory: noop, ensureActiveSheetVisible: noop, captureSheetsForHistory: noop,
    activeSelectionRange: () => null, activeSelectionRanges: () => [], isSheetVisible: () => true,
    visibleSheetIndexes: () => state.model.sheets.map((_sheet, index) => index), createBlankSheet: (name) => ({ name, cells: {} }),
    uniqueSheetName: (taken) => `Sheet${taken.length + 1}`,
    validateSheetName: (name, own) => state.model.sheets.some((sheet, index) => sheet.name === name && index !== own)
      ? { valid: false, message: `duplicate ${name}` } : { valid: true, name },
  };
  vm.createContext(context);
  vm.runInContext(`${REAL.map(([path, list]) => list.map((name) => fn(read(path), name)).join("\n")).join("\n")}
    // The two dispatchers of the page, for the operations this test sends.
    function normalizeCwsAgentOp(op, index) {
      const type = String(op.type).toLowerCase();
      if (type === "addsheet") return normalizeCwsAgentAddSheetOp(op, index);
      if (type === "renamesheet") return normalizeCwsAgentRenameSheetOp(op, index);
      if (type === "movesheet") return normalizeCwsAgentMoveSheetOp(op, index);
      if (type === "deletesheet") return normalizeCwsAgentDeleteSheetOp(op, index);
      if (type === "setcell") return { type: "setCell", sheetIndex: cwsAgentSheetIndexByName(op.sheetName), value: op.value };
      throw new Error("unexpected " + op.type);
    }
    function applyCwsAgentOp(op) {
      op = cwsAgentResolveOperationForApply(op);
      if (op.type === "addSheet") return applyCwsAgentAddSheetOp(op);
      if (op.type === "renameSheet") return applyCwsAgentRenameSheetOp(op);
      if (op.type === "moveSheet") return applyCwsAgentMoveSheetOp(op);
      if (op.type === "deleteSheet") return applyCwsAgentDeleteSheetOp(op);
      if (op.type === "setCell") { state.model.sheets[op.sheetIndex].cells.A1 = op.value; return op; }
      throw new Error("unexpected " + op.type);
    }
    this.run = (ops) => normalizeCwsAgentOpsBatch(ops).map((op) => applyCwsAgentOp(op));
    this.names = () => state.model.sheets.map((sheet) => sheet.name).join(",");`, context);
  return context;
}

test("the same moveSheet sent again leaves every other sheet where it is", () => {
  const api = host(["A", "B", "C", "D", "E"]);
  const move = { type: "moveSheet", sheetName: "E", afterSheetName: "A" };
  api.run([move, { ...move }, { ...move }]);
  assert.equal(api.names(), "A,E,B,C,D");
});

test("a move after another move takes the sheet it names", () => {
  const api = host(["A", "B", "C", "D"]);
  api.run([{ type: "moveSheet", sheetName: "D", afterSheetName: "A" }, { type: "moveSheet", sheetName: "C", beforeSheetName: "A" }]);
  assert.equal(api.names(), "C,A,D,B");
});

test("a delete or a rename after a move acts on the sheet it names", () => {
  const api = host(["A", "B", "C", "D"]);
  api.run([{ type: "moveSheet", sheetName: "D", beforeSheetName: "A" }, { type: "deleteSheet", sheetName: "B" },
    { type: "renameSheet", sheetName: "C", newName: "C2" }]);
  assert.equal(api.names(), "D,A,C2");
});

test("a sheet added after a move goes where its neighbour is by then", () => {
  const api = host(["A", "B", "C"]);
  api.run([{ type: "moveSheet", sheetName: "A", afterSheetName: "C" }, { type: "addSheet", name: "N", afterSheetName: "A" }]);
  assert.equal(api.names(), "B,C,A,N");
});

test("a sheet the list adds can be moved, renamed and written by the same list", () => {
  const api = host(["A", "B", "C"]);
  api.run([{ type: "addSheet", name: "N" }, { type: "moveSheet", sheetName: "N", afterSheetName: "A" },
    { type: "setCell", sheetName: "N", value: "x" }, { type: "renameSheet", sheetName: "N", newName: "N2" }]);
  assert.equal(api.names(), "A,N2,B,C");
  assert.equal(api.state.model.sheets[1].cells.A1, "x");
});

test("what an operation says about its content is kept when it is read again", () => {
  const api = host(["A", "B"]);
  const [, op] = api.run([{ type: "addSheet", name: "N" }, { type: "setCell", sheetName: "N", value: "x", semantic: { role: "heading" } }]);
  assert.deepEqual(JSON.parse(JSON.stringify(op.semantic)), { role: "heading" });
});

test("a list that takes away a sheet twice, or writes into one it took away, is refused before anything runs", () => {
  for (const last of [{ type: "deleteSheet", sheetName: "B" }, { type: "moveSheet", sheetName: "B", position: "end" }]) {
    const api = host(["A", "B", "C"]);
    assert.throws(() => api.run([{ type: "moveSheet", sheetName: "A", position: "end" }, { type: "deleteSheet", sheetName: "B" }, last]), /シート/);
    assert.equal(api.names(), "A,B,C");
  }
});

test("a sheet operation that still names no sheet when it runs is refused then", () => {
  const api = host(["A", "B"]);
  assert.throws(() => api.run([{ type: "addSheet", name: "N" }, { type: "moveSheet", sheetName: "Missing", afterSheetName: "A" }]), /移動元シート/);
  // The first sheet operation of a list is read against the workbook as it is.
  assert.throws(() => host(["A", "B"]).run([{ type: "deleteSheet", sheetName: "Missing" }]), /シートが見つかりません/);
});
