// Agent preview history must describe every streamed chunk, including chunks
// that add, remove or rename sheets, whichever operation caused it. Runs the
// real preview functions of src/modules/agent/contracts.js against a small
// in-memory workbook (no browser). The last tests are about the pause between
// two operations, in a page that is seen and in one that is not.
import test from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import vm from "node:vm";

const source = readFileSync(new URL("../../src/modules/agent/contracts.js", import.meta.url), "utf8");
function fn(name) {
  const match = new RegExp(`^(?:async )?function ${name}\\(`, "m").exec(source);
  assert.ok(match, name);
  const rest = source.slice(match.index + 10);
  const end = /^(?:async function |function |export )/m.exec(rest);
  return source.slice(match.index, end ? match.index + 10 + end.index : source.length);
}
const REAL = [
  "previewCwsAgentOps", "previewCwsAgentOpsProgressively", "appendCwsAgentPreviewOpsProgressively",
  "cwsAgentSheetStructureMark", "cwsAgentSheetStructureChanged", "cwsAgentWorkbookSheetsFromSheetSnapshots",
  "cwsAgentWorkbookSheetsBeforeForStructure", "cwsAgentRestoreSheetsBeforePreview", "cwsAgentKeepForeignWorkbookRevision",
  "cwsAgentOpsMayChangeSheetStructure", "setCwsAgentPreviewVisible", "commitCwsAgentPreview", "clearCwsAgentPreview",
  "cwsAgentPreviewForId", "cwsAgentCurrentPreview", "cwsAgentPreviewWorkbookReplaced", "withCwsAgentPreviewMutation",
  "cwsAgentWorkbookRevisionSnapshot",
  "cwsAgentRestoreWorkbookRevisionSnapshot",
];
const PAUSE = ["cwsAgentDelay", "cwsAgentPageHidden", "cwsAgentEventLoopTurn", "cwsAgentProgressivePreviewDelayMs"];
const clone = (value) => JSON.parse(JSON.stringify(value));

function host({ onDelay, page } = {}) {
  const state = { model: { sheets: [{ name: "S1", cells: {} }], definedNames: [] }, activeSheetIndex: 0, selectionRange: null,
    selectionRanges: [], isRestoringHistory: false, cwsAgentPreview: null, cwsAgentPersistenceSnapshot: null,
    workbookRevision: 10, workbookSavedRevision: 10 };
  const history = [];
  const ctx = {
    state, history, CWS_AGENT_MAX_OPS: 1000,
    // Same shapes as editing/structure-and-history.js: one snapshot per sheet;
    // a per-sheet restore mutates the live sheet object in place.
    cwsAgentCaptureWorkbookSheetsSnapshot: () => state.model.sheets.map(clone),
    cwsAgentRestoreWorkbookSheetsSnapshot: (snapshot) => { state.model.sheets = snapshot.map(clone); },
    captureSheetsForHistory: (indexes) => [...new Set(indexes)].filter((index) => state.model.sheets[index])
      .map((index) => ({ index, sheet: clone(state.model.sheets[index]) })),
    restoreSheetsFromHistory: (snapshots) => (snapshots || []).forEach((snapshot) => {
      const sheet = state.model.sheets[snapshot.index];
      if (!sheet) return;
      for (const key of Object.keys(sheet)) delete sheet[key];
      Object.assign(sheet, clone(snapshot.sheet));
    }),
    applyHistoryEntry: (entry, direction) => {
      if (entry.workbookSheetsBefore || entry.workbookSheetsAfter) {
        ctx.cwsAgentRestoreWorkbookSheetsSnapshot(direction === "undo" ? entry.workbookSheetsBefore : entry.workbookSheetsAfter);
      } else {
        ctx.restoreSheetsFromHistory(direction === "undo" ? entry.sheetsBefore : entry.sheetsAfter);
      }
      state.activeSheetIndex = direction === "undo" ? entry.activeSheetBefore : entry.activeSheetAfter;
    },
    pushHistory: (entry) => { history.push(entry); state.workbookRevision += 1; },
    applyCwsAgentOp: (op) => {
      state.workbookRevision += 1; // every real operation marks the workbook changed
      if (op.type === "fail") throw new Error("host geometry failed");
      if (op.type === "addSheet" || op.type === "createPivotTable" || op.type === "createForecastSheet") {
        state.model.sheets.push({ name: op.name, cells: {} });
        state.activeSheetIndex = state.model.sheets.length - 1;
      } else if (op.type === "renameSheet") {
        state.model.sheets.find((sheet) => sheet.name === op.sheet).name = op.name;
      } else if (op.type === "deleteSheet") {
        state.model.sheets.splice(state.model.sheets.findIndex((sheet) => sheet.name === op.sheet), 1);
        state.activeSheetIndex = 0;
      } else {
        state.model.sheets.find((sheet) => sheet.name === op.sheet).cells[op.cell] = op.value;
      }
      return { ok: true };
    },
    normalizeCwsAgentOpsBatch: (ops) => ops, beginCwsAgentPreviewPersistence: () => { state.cwsAgentPersistenceSnapshot = {}; },
    cloneDefinedNames: clone, cwsAgentCloneRange: (range) => range, cwsAgentCloneRanges: (ranges) => ranges || [],
    declaredTableRanges: () => [], withDeclaredTableRanges: (_declarations, callback) => callback(),
    validateCwsAgentAppliedBranchGeometry: () => {}, renderCwsAgentProgressivePreviewStep: () => {},
    cwsAgentDelay: async () => { if (onDelay) onDelay(state); }, cwsAgentProgressivePreviewDelayMs: () => 0,
    cwsAgentRestoreSelectionSnapshot: () => {}, buildFormulaEngine: () => ({}), renderWorkbook: () => {},
    updateSelectionUi: () => {}, updateFormulaBarForSelection: () => {}, setStatus: () => {},
  };
  // With a page, the pause between two operations is the real one.
  const real = page ? [...REAL, ...PAUSE] : REAL;
  if (page) {
    for (const name of PAUSE) delete ctx[name];
    Object.assign(ctx, { window: page.window, document: page.document, MessageChannel: page.MessageChannel, CWS_AGENT_PROGRESSIVE_PREVIEW_DELAY_MS: 90 });
  }
  vm.createContext(ctx);
  vm.runInContext(`${real.map(fn).join("\n")}
    this.api = { preview: previewCwsAgentOps, progressive: previewCwsAgentOpsProgressively, append: appendCwsAgentPreviewOpsProgressively,
      visible: setCwsAgentPreviewVisible, commit: commitCwsAgentPreview, clear: clearCwsAgentPreview, structural: cwsAgentOpsMayChangeSheetStructure };`, ctx);
  const book = () => state.model.sheets.map((sheet) => `${sheet.name}${JSON.stringify(sheet.cells)}`).join(" | ");
  return { ...ctx.api, state, history, book, undo: (entry) => ctx.applyHistoryEntry(entry, "undo"), redo: (entry) => ctx.applyHistoryEntry(entry, "redo") };
}
const set = (sheet, cell, value) => ({ type: "set", sheet, cell, value });
const ORIGINAL = "S1{}";

test("a first chunk that adds a sheet: later chunks stay in hide/show, commit, undo and redo", async () => {
  const h = host();
  const first = await h.progressive([{ type: "addSheet", name: "Doc" }, set("Doc", "A1", "title")], { messageId: "m" });
  await h.append([set("Doc", "A2", "chunk 2")], { messageId: "m" });
  await h.append([{ type: "addSheet", name: "Appendix" }, set("Appendix", "A1", "chunk 3")], { messageId: "m" });
  const full = 'S1{} | Doc{"A1":"title","A2":"chunk 2"} | Appendix{"A1":"chunk 3"}';
  assert.equal(h.book(), full);
  h.visible(first.previewId, false);
  assert.equal(h.book(), ORIGINAL);
  h.visible(first.previewId, true);
  assert.equal(h.book(), full, "Showing the preview again must not fall back to the first chunk");
  h.visible(first.previewId, false);
  const committed = h.commit(first.previewId, { expectedOpsCount: 5 });
  assert.equal(committed.applied, 5);
  assert.equal(h.book(), full, "A commit from the hidden state applies every chunk");
  h.undo(h.history[0]);
  assert.equal(h.book(), ORIGINAL);
  h.redo(h.history[0]);
  assert.equal(h.book(), full);
});

test("a later chunk that adds a sheet after a plain first chunk is removed by hide, rollback and undo", async () => {
  for (const start of ["preview", "progressive"]) {
    const h = host();
    const first = await h[start]([set("S1", "A1", "chunk 1")], { messageId: "m" });
    assert.equal(h.state.cwsAgentPreview.historyEntry.workbookSheetsBefore, undefined, "A plain chunk needs no workbook snapshot");
    await h.append([{ type: "addSheet", name: "Summary" }, set("Summary", "A1", "chunk 2")], { messageId: "m" });
    const full = 'S1{"A1":"chunk 1"} | Summary{"A1":"chunk 2"}';
    assert.equal(h.book(), full);
    h.visible(first.previewId, false);
    assert.equal(h.book(), ORIGINAL, `${start}: the added sheet must not survive "show before"`);
    h.visible(first.previewId, true);
    assert.equal(h.book(), full);
    await h.append([set("Summary", "A2", "chunk 3")], { messageId: "m" });
    h.visible(first.previewId, false);
    h.visible(first.previewId, true);
    assert.equal(h.book(), 'S1{"A1":"chunk 1"} | Summary{"A1":"chunk 2","A2":"chunk 3"}');
    h.clear({ restore: true, quiet: true });
    assert.equal(h.book(), ORIGINAL, `${start}: rollback removes the sheet`);
    assert.equal(h.state.cwsAgentPreview, null);
  }
});

test("sheet-creating operations outside the structural list are detected by what they did", async () => {
  for (const type of ["createPivotTable", "createForecastSheet"]) {
    const probe = host();
    assert.equal(probe.structural([{ type }]), false, `${type} is not predicted by the operation list`);
    for (const start of ["preview", "progressive"]) {
      const h = host();
      const first = await h[start]([set("S1", "A1", "data"), { type, name: "Generated" }], { messageId: "m" });
      assert.equal(h.book(), 'S1{"A1":"data"} | Generated{}');
      h.visible(first.previewId, false);
      assert.equal(h.book(), ORIGINAL, `${type}/${start}: the generated sheet is undone`);
      h.visible(first.previewId, true);
      assert.equal(h.book(), 'S1{"A1":"data"} | Generated{}');
    }
    const appended = host();
    const first = await appended.progressive([set("S1", "A1", "data")], { messageId: "m" });
    await appended.append([{ type, name: "Generated" }], { messageId: "m" });
    appended.visible(first.previewId, false);
    assert.equal(appended.book(), ORIGINAL, `${type}: appended later`);
    appended.commit(first.previewId, { expectedOpsCount: 2 });
    assert.equal(appended.book(), 'S1{"A1":"data"} | Generated{}');
    appended.undo(appended.history[0]);
    assert.equal(appended.book(), ORIGINAL);
  }
});

test("renaming and deleting sheets in a later chunk are restored exactly", async () => {
  const h = host();
  h.state.model.sheets.push({ name: "S2", cells: { A1: "keep" } });
  const before = h.book();
  const first = await h.progressive([set("S1", "A1", "x")], { messageId: "m" });
  await h.append([{ type: "renameSheet", sheet: "S1", name: "Renamed" }, { type: "deleteSheet", sheet: "S2" }], { messageId: "m" });
  assert.equal(h.book(), 'Renamed{"A1":"x"}');
  h.visible(first.previewId, false);
  assert.equal(h.book(), before);
  h.visible(first.previewId, true);
  assert.equal(h.book(), 'Renamed{"A1":"x"}');
});

test("a failing chunk rolls back the whole preview, including sheets it or earlier chunks added", async () => {
  const appended = host();
  await appended.progressive([set("S1", "A1", "chunk 1")], { messageId: "m" });
  await assert.rejects(appended.append([{ type: "createPivotTable", name: "Pivot" }, { type: "fail" }], { messageId: "m" }), /host geometry failed/);
  assert.equal(appended.book(), ORIGINAL);
  assert.equal(appended.state.cwsAgentPreview, null);
  assert.equal(appended.state.cwsAgentPersistenceSnapshot, null);
  for (const start of ["preview", "progressive"]) {
    const h = host();
    await assert.rejects(Promise.resolve().then(() => h[start]([{ type: "createPivotTable", name: "Pivot" }, { type: "fail" }], { messageId: "m" })), /host geometry failed/);
    assert.equal(h.book(), ORIGINAL, `${start}: an unpredicted sheet is removed on failure`);
    assert.equal(h.state.cwsAgentPreview, null);
  }
});

test("the Agent's own operations never move the workbook revision; an edit during the animation wait keeps its own", async () => {
  const quiet = host();
  const first = await quiet.progressive([set("S1", "A1", "a"), set("S1", "A2", "b"), set("S1", "A3", "c")], { messageId: "m" });
  await quiet.append([set("S1", "A4", "d"), set("S1", "A5", "e")], { messageId: "m" });
  quiet.visible(first.previewId, false);
  quiet.visible(first.previewId, true);
  assert.equal(quiet.state.workbookRevision, 10);
  let edits = 0;
  const edited = host({ onDelay: (state) => { if (edits === 0) { edits += 1; state.workbookRevision += 1; } } });
  await edited.progressive([set("S1", "A1", "a"), set("S1", "A2", "b"), set("S1", "A3", "c")], { messageId: "m" });
  assert.equal(edited.state.workbookRevision, 11, "The manual edit stays visible to recovery");
  edits = 0;
  await edited.append([set("S1", "A4", "d"), set("S1", "A5", "e")], { messageId: "m" });
  assert.equal(edited.state.workbookRevision, 12);
});

// The user may open another file while a preview is shown or still animating.
// The preview then belongs to a workbook that is no longer open.
test("a preview is never shown, hidden, rolled back, committed or continued in another workbook", async () => {
  const other = () => ({ sheets: [{ name: "Other", cells: { A1: "theirs" } }], definedNames: [] });
  const OTHER = 'Other{"A1":"theirs"}';
  const gone = /変更プレビューはもう利用できません/;
  for (const act of ["hide", "show", "commit", "clear", "append", "preview"]) {
    const h = host();
    const first = await h.progressive([set("S1", "A1", "agent")], { messageId: "m" });
    if (act === "show") h.visible(first.previewId, false);
    h.state.model = other();
    h.state.workbookRevision = 77; h.state.workbookSavedRevision = 70;
    if (act === "hide") assert.throws(() => h.visible(first.previewId, false), gone);
    if (act === "show") assert.throws(() => h.visible(first.previewId, true), gone);
    if (act === "commit") assert.throws(() => h.commit(first.previewId, { expectedOpsCount: 1 }), gone);
    if (act === "clear") assert.deepEqual(clone(h.clear({ restore: true, quiet: true })), { ok: true, cleared: false });
    if (act === "append" || act === "preview") {
      // A new chunk starts a preview of its own on the workbook that is open.
      const next = act === "append" ? await h.append([set("Other", "B1", "new")], { messageId: "m" })
        : h.preview([set("Other", "B1", "new")], { messageId: "m" });
      assert.notEqual(next.previewId, first.previewId);
      assert.equal(h.book(), 'Other{"A1":"theirs","B1":"new"}');
      h.visible(next.previewId, false);
      assert.equal(h.book(), OTHER, `${act}: hiding the new preview returns to the other workbook as it was`);
      continue;
    }
    assert.equal(h.book(), OTHER, `${act}: the other workbook is untouched`);
    assert.equal(h.state.cwsAgentPreview, null, `${act}: the stale preview is dropped`);
    assert.equal(h.state.cwsAgentPersistenceSnapshot, null, `${act}: autosave is no longer held at the old workbook`);
    assert.deepEqual([h.state.workbookRevision, h.state.workbookSavedRevision], [77, 70]);
    assert.equal(h.history.length, 0);
  }
});

test("an animated preview stops when another workbook is opened while it waits, and writes nothing into it", async () => {
  const OTHER = 'Other{"A1":"theirs"}';
  const replaced = /別のブックが開かれたため/;
  const open = (state) => {
    if (state.model.sheets[0].name === "Other") return;
    // What opening a file does: a new model, and the preview state dropped.
    state.model = { sheets: [{ name: "Other", cells: { A1: "theirs" } }], definedNames: [] };
    state.cwsAgentPreview = null; state.cwsAgentPersistenceSnapshot = null;
    state.workbookRevision = 77; state.workbookSavedRevision = 70;
  };
  const first = host({ onDelay: open });
  await assert.rejects(first.progressive([set("S1", "A1", "one"), set("S1", "A2", "two"), set("S1", "A3", "three")], { messageId: "m" }), replaced);
  assert.equal(first.book(), OTHER);
  assert.equal(first.state.cwsAgentPreview, null);
  assert.deepEqual([first.state.workbookRevision, first.state.workbookSavedRevision, first.state.isRestoringHistory], [77, 70, false]);

  let armed = false;
  const later = host({ onDelay: (state) => { if (armed) open(state); } });
  const shown = await later.progressive([set("S1", "A1", "one")], { messageId: "m" });
  armed = true;
  await assert.rejects(later.append([set("S1", "A2", "two"), set("S1", "A3", "three")], { messageId: "m" }), replaced);
  assert.equal(later.book(), OTHER, "Neither the new chunk nor the rollback of the old preview reached the other workbook");
  assert.equal(later.state.cwsAgentPreview, null);
  assert.deepEqual([later.state.workbookRevision, later.state.workbookSavedRevision, later.state.isRestoringHistory], [77, 70, false]);
  assert.throws(() => later.visible(shown.previewId, false), /変更プレビューはもう利用できません/);
  assert.equal(later.book(), OTHER);
});

// The host's own part of the same rule: wherever it replaces the workbook, it
// first lets go of the Agent's preview and of the autosave snapshot held for
// it. Both belong to the workbook that is replaced.
test("replacing the workbook drops the Agent's preview before the new model is in place", () => {
  const importSource = readFileSync(new URL("../../src/modules/workbook/import-model.js", import.meta.url), "utf8");
  const start = importSource.indexOf("\nfunction applyPersistedWorkbookSnapshot(snapshot) {");
  assert.ok(start >= 0, "applyPersistedWorkbookSnapshot");
  const end = importSource.indexOf("\n}\n", start);
  const body = importSource.slice(start, end + 3);
  // The real function among stand-ins: every other name it uses is a function
  // that does nothing, so only what it does to `state` is observed.
  const seen = [];
  const state = { cwsAgentPreview: { id: "p1" }, cwsAgentPersistenceSnapshot: { model: {} }, old: true };
  let model = { sourceName: "old.xlsx", sheets: [] };
  Object.defineProperty(state, "model", {
    get: () => model,
    set: (value) => { seen.push([state.cwsAgentPreview, state.cwsAgentPersistenceSnapshot]); model = value; },
  });
  const nothing = new Proxy(function () {}, { get: (target, key) => (key === Symbol.toPrimitive ? () => 0 : nothing), apply: () => nothing });
  const known = { state, normalizePersistedWorkbookModel: (value) => value, Symbol, undefined };
  const scope = new Proxy(known, { has: () => true, get: (target, key) => (key in target ? target[key] : key === Symbol.unscopables ? undefined : nothing) });
  const apply = new Function("scope", `with (scope) { ${body}; return applyPersistedWorkbookSnapshot; }`)(scope);
  const next = { sourceName: "new.xlsx", sheets: [] };
  apply({ model: next });
  assert.equal(state.model, next);
  assert.deepEqual(seen, [[null, null]], "The preview and its snapshot must be gone when the new model is assigned");
  assert.equal(state.cwsAgentPreview, null); assert.equal(state.cwsAgentPersistenceSnapshot, null);
  // Opening a file puts the model it has read in place in another function.
  // There the same two statements stand right before the assignment.
  const assignment = "\n    state.model = model;\n";
  const assigned = importSource.indexOf(assignment) + 1;
  assert.ok(assigned > 0 && importSource.indexOf(assignment, assigned) < 0, "one place puts the model of an opened file in place");
  const before = importSource.slice(Math.max(0, assigned - 400), assigned);
  assert.match(before, /state\.cwsAgentPreview = null;\s*state\.cwsAgentPersistenceSnapshot = null;\s*$/);
});

// The pause between two operations. A page as the pause sees it: timers that
// fire only when the test lets time pass, a visibility state with its event,
// and message ports whose messages the test delivers.
function testPage({ hidden = false, ports = true } = {}) {
  const timers = new Map();
  const listeners = new Set();
  const posted = [];
  let nextTimer = 1, now = 0;
  const page = {
    timers, listeners, posted, timersSet: 0,
    window: {
      setTimeout: (callback, ms) => { page.timersSet += 1; timers.set(nextTimer, { callback, ms, at: now + ms }); return nextTimer++; },
      clearTimeout: (id) => { timers.delete(id); },
    },
    document: {
      visibilityState: hidden ? "hidden" : "visible",
      addEventListener: (type, listener) => { assert.equal(type, "visibilitychange"); listeners.add(listener); },
      removeEventListener: (type, listener) => { assert.equal(type, "visibilitychange"); listeners.delete(listener); },
    },
    MessageChannel: ports ? class {
      constructor() {
        const port1 = { onmessage: null, closed: false, close() { this.closed = true; } };
        this.port1 = port1;
        this.port2 = { postMessage: () => { posted.push(port1); } };
      }
    } : undefined,
    waiting: () => [...timers.values()].map((timer) => timer.ms),
    async show(visible) {
      page.document.visibilityState = visible ? "visible" : "hidden";
      for (const listener of [...listeners]) listener();
      await settled();
    },
    async pass(ms) {
      now += ms;
      for (const [id, timer] of [...timers]) if (timer.at <= now) { timers.delete(id); timer.callback(); }
      await settled();
    },
    async deliver() {
      const port = posted.shift();
      port.onmessage({ data: null });
      await settled();
      return port;
    },
  };
  return page;
}
// Everything the operations loop can do without a timer or a message.
const settled = () => new Promise((resolve) => setImmediate(resolve));
const cells = (count, from = 1) => Array.from({ length: count }, (_item, index) => set("S1", `A${from + index}`, index + from));
const written = (h) => Object.keys(h.state.model.sheets[0].cells).length;

test("in a page that is seen, every operation waits for the pause that was asked for", async () => {
  for (const [options, pause] of [[{ stepDelayMs: 300 }, 300], [{}, 90], [{ stepDelayMs: 9000 }, 500]]) {
    const page = testPage();
    const h = host({ page });
    const done = h.progressive(cells(3), { messageId: "m", ...options });
    await settled();
    assert.equal(written(h), 1);
    assert.deepEqual(page.waiting(), [pause]);
    assert.equal(page.listeners.size, 1);
    await page.pass(pause - 1);
    assert.equal(written(h), 1, "The next operation is not applied before the pause is over");
    await page.pass(1);
    assert.equal(written(h), 2);
    assert.deepEqual(page.waiting(), [pause]);
    await page.pass(pause);
    await done;
    assert.equal(written(h), 3);
    assert.deepEqual([page.waiting(), page.listeners.size, page.posted.length], [[], 0, 0], "Nothing is left waiting or listening");
  }
  // A visibility event of a page that is still seen is not the end of a pause.
  const page = testPage();
  const h = host({ page });
  const done = h.progressive(cells(2), { messageId: "m", stepDelayMs: 300 });
  await settled();
  await page.show(true);
  assert.equal(written(h), 1);
  assert.deepEqual([page.waiting(), page.listeners.size], [[300], 1]);
  await page.pass(300);
  await done;
});

test("in a page nobody sees, the operations follow each other without a timer", async () => {
  for (const start of ["progressive", "append"]) {
    const page = testPage({ hidden: true });
    const h = host({ page });
    let from = 1;
    if (start === "append") {
      // The chunks of a streamed run after the first one.
      const first = h.progressive(cells(1), { messageId: "m", stepDelayMs: 300 });
      await first;
      from = 2;
    }
    const done = h[start](cells(40, from), { messageId: "m", stepDelayMs: 300 });
    await settled();
    assert.equal(written(h), from, `${start}: one operation, then a turn of the event loop`);
    assert.equal(page.posted.length, 1);
    let turns = 0;
    while (page.posted.length) {
      const port = await page.deliver();
      turns += 1;
      assert.equal(port.closed, true, "The port of a turn is closed again");
      assert.equal(written(h), from + turns, `${start}: one operation a turn`);
    }
    await done;
    assert.equal(turns, 39);
    assert.equal(written(h), from + 39);
    assert.deepEqual([page.timersSet, page.listeners.size], [0, 0], `${start}: no timer is set in a hidden page`);
  }
});

test("a pause that is running ends when the page is hidden, and is back when the page is seen again", async () => {
  const page = testPage();
  const h = host({ page });
  const done = h.progressive(cells(4), { messageId: "m", stepDelayMs: 300 });
  await settled();
  assert.deepEqual([written(h), page.waiting(), page.listeners.size], [1, [300], 1]);
  await page.show(false);
  assert.equal(written(h), 2, "The pause ended without its timer");
  assert.deepEqual([page.waiting(), page.listeners.size, page.posted.length], [[], 0, 1], "The timer and the listener are released");
  await page.show(true);
  assert.equal(written(h), 2);
  await page.deliver();
  assert.equal(written(h), 3);
  assert.deepEqual([page.waiting(), page.posted.length], [[300], 0], "A page that is seen again is paced by the timer again");
  await page.pass(300);
  await done;
  assert.equal(written(h), 4);
  assert.deepEqual([page.waiting(), page.listeners.size, page.posted.length], [[], 0, 0]);
});

test("a hidden page still notices another workbook between two operations, and works without message ports", async () => {
  const page = testPage({ hidden: true });
  const h = host({ page });
  const done = h.progressive(cells(3), { messageId: "m", stepDelayMs: 300 });
  const refused = assert.rejects(done, /別のブックが開かれたため/);
  await settled();
  h.state.model = { sheets: [{ name: "Other", cells: { A1: "theirs" } }], definedNames: [] };
  h.state.cwsAgentPreview = null; h.state.cwsAgentPersistenceSnapshot = null;
  await page.deliver();
  await refused;
  assert.equal(h.book(), 'Other{"A1":"theirs"}');
  assert.equal(page.posted.length, 0);

  const plain = testPage({ hidden: true, ports: false });
  const old = host({ page: plain });
  const finished = old.progressive(cells(3), { messageId: "m", stepDelayMs: 300 });
  await settled();
  assert.deepEqual([written(old), plain.waiting()], [1, [0]], "Without message ports the turn is a timer of no length");
  await plain.pass(0);
  await plain.pass(0);
  await finished;
  assert.equal(written(old), 3);
});
