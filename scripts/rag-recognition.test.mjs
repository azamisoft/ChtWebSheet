import { test } from "node:test";
import assert from "node:assert/strict";
import { exportUnits, coverageOf, unitsToMarkdown } from "../src/rag-export/units.js";
import { sequenceFixture, borderlessFixture } from "./fixtures/rag-recognition.mjs";

for (const headers of ["cells", "shapes", "mixed"]) for (const lifelines of ["cells", "shapes", "mixed"]) {
  test(`sequence with ${headers} participants and ${lifelines} lifelines`, () => {
    const model = sequenceFixture({ headers, lifelines, labelCells: lifelines !== "shapes", sharedBorders: true });
    const before = structuredClone(model), { units, report } = exportUnits(model);
    const sequence = units.find((u) => u.meta.diagram_type === "sequence");
    assert.ok(sequence, JSON.stringify(report.sheets[0].recognition));
    assert.match(sequence.body, /participant p1 as クライアント/);
    assert.match(sequence.body, /p1->>p2: 要求を送信\n  p2-->>p1: 処理結果を返す/);
    assert.equal(units.filter((u) => u.type === "diagram").length, 1);
    assert.equal(report.sheets[0].looseLines, 0);
    assert.equal(report.sheets[0].sequences, 1);
    assert.deepEqual(coverageOf(model, units).flatMap((s) => s.missing), []);
    assert.deepEqual(model, before);
  });
}

test("empty border-only style ranges, including shared style zero, form lifelines", () => {
  const model = sequenceFixture({ compactStyles: true });
  assert.equal(exportUnits(model).report.sheets[0].sequences, 1);
});

test("border grids and swimlane separators without connecting messages are not sequences", () => {
  const model = sequenceFixture();
  model.sheets[0].images = [];
  assert.equal(exportUnits(model).report.sheets[0].sequences, 0);
  model.sheets[0].images = sequenceFixture().sheets[0].images.map((line) => ({ ...line, tl: { ...line.tl, nativeColOff: line.tl.nativeColOff + 30 * 9525 } }));
  assert.equal(exportUnits(model).report.sheets[0].sequences, 0);
});

test("ambiguous message order keeps text, drawing sources, and no invented Mermaid", () => {
  const model = sequenceFixture({ headers: "shapes", lifelines: "shapes", labelCells: false });
  model.sheets[0].images.find((o) => o.id === "response").tl = structuredClone(model.sheets[0].images.find((o) => o.id === "request").tl);
  const { units, report } = exportUnits(model);
  assert.equal(report.sheets[0].sequences, 0);
  const original = units.find((u) => u.type === "source-region");
  assert.ok(original);
  assert.match(original.body, /要求を送信/);
  assert.match(original.body, /処理結果を返す/);
  assert.doesNotMatch(unitsToMarkdown(units), /```mermaid/);
  assert.ok(original.meta.source.objects.some((o) => o.id === "response"));
});

test("unsupported conditional fragments and activation timing remain raw", () => {
  for (const fragment of [true, false]) {
    const model = sequenceFixture({ headers: "shapes", lifelines: "shapes", labelCells: false });
    const object = structuredClone(model.sheets[0].images.find((o) => o.id === "request-label"));
    object.id = "complex"; object.shape.type = "rect"; object.shape.text = fragment ? "alt valid" : "";
    object.tl.nativeColOff = (fragment ? 100 : 75) * 9525; object.tl.nativeRowOff = 150 * 9525;
    object.ext = { width: fragment ? 200 : 10, height: 80 };
    model.sheets[0].images.push(object);
    const { units } = exportUnits(model);
    assert.equal(units.filter((u) => u.meta.diagram_type === "sequence").length, 0);
    assert.ok(units.find((u) => u.type === "source-region")?.meta.source.objects.some((o) => o.id === "complex"));
  }
});

test("the own work of a participant is a step in its place in time", () => {
  const model = sequenceFixture({ headers: "shapes", lifelines: "shapes", labelCells: false }), images = model.sheets[0].images;
  const work = structuredClone(images.find((o) => o.id === "server"));
  work.id = "work"; work.shape.text = "在庫を引き当てる"; work.tl.nativeRowOff = 150 * 9525; work.ext = { width: 80, height: 30 };
  work.semantic = { version: 1, kind: "sequence", regionId: "sequence:test", role: "activation", participant: "p1" };
  images.push(work);
  const { units, report } = exportUnits(model), sequence = units.find((u) => u.meta.diagram_type === "sequence");
  assert.ok(sequence, JSON.stringify(report.sheets[0].recognition));
  assert.match(sequence.body, /p1->>p2: 要求を送信\n  p2->>p2: 在庫を引き当てる\n  p2-->>p1: 処理結果を返す/);
  assert.equal(sequence.body.split("在庫を引き当てる").length, 2, "the text of the box is not repeated as a remark");
  delete work.semantic;
  assert.match(exportUnits(model).units.find((u) => u.meta.diagram_type === "sequence").body, /p2->>p2: 在庫を引き当てる/, "its place says it, with or without the marker");
  const remark = (change) => { const other = structuredClone(model); change(other.sheets[0].images.find((o) => o.id === "work")); return exportUnits(other).units.map((u) => u.body).join("\n"); };
  for (const [why, change] of Object.entries({ "beside the lifeline": (o) => { o.tl.nativeColOff += 30 * 9525; }, "over both lifelines": (o) => { o.tl.nativeColOff = 40 * 9525; o.ext.width = 320; },
    "a text without a box": (o) => { Object.assign(o.shape, { type: "textBox", fillColor: "none", outlineColor: "none" }); } })) {
    const body = remark(change);
    assert.doesNotMatch(body, /p2->>p2/, why);
    assert.match(body, /在庫を引き当てる/, `${why}: the text stays`);
  }
});

test("merged participant perimeter can live on edge cells", () => {
  const model = sequenceFixture(), sheet = model.sheets[0];
  for (const col of [2, 8]) {
    const sides = sheet.cells[`2:${col}`].borders;
    sheet.cells[`2:${col}`].borders = { left: sides.left, top: sides.top };
    sheet.cells[`2:${col + 1}`] = { row: 2, col: col + 1, borders: { right: sides.right, top: sides.top } };
    sheet.cells[`3:${col}`] = { row: 3, col, borders: { left: sides.left, bottom: sides.bottom } };
    sheet.cells[`3:${col + 1}`] = { row: 3, col: col + 1, borders: { right: sides.right, bottom: sides.bottom } };
  }
  assert.equal(exportUnits(model).report.sheets[0].sequences, 1);
});

test("mixed sequence geometry uses actual row heights and column widths", () => {
  const model = sequenceFixture({ headers: "mixed", lifelines: "mixed" }), sheet = model.sheets[0];
  const widths = Array.from({ length: 15 }, (_, i) => [1,2].includes(i) ? 60 : [7,8].includes(i) ? 80 : 40);
  const heights = Array.from({ length: 30 }, (_, i) => i === 0 ? 36 : [1,2].includes(i) ? 28 : 20);
  const position = (px, original, sizes) => { const n = Math.floor(px / original); return sizes.slice(0,n).reduce((a,b) => a+b,0) + (px / original - n) * sizes[n]; };
  for (const o of sheet.images) {
    const x = o.tl.nativeColOff / 9525, y = o.tl.nativeRowOff / 9525;
    const nextX = position(x,40,widths), nextY = position(y,20,heights);
    o.ext.width = position(x + o.ext.width,40,widths) - nextX;
    o.ext.height = position(y + o.ext.height,20,heights) - nextY;
    o.tl.nativeColOff = nextX * 9525; o.tl.nativeRowOff = nextY * 9525;
  }
  sheet.columns = widths.map((width) => ({ width })); sheet.rows = heights.map((height) => ({ height }));
  assert.equal(exportUnits(model).report.sheets[0].sequences, 1);
});

test("borderless table columns respect merged logical fields", () => {
  const model = borderlessFixture(), sheet = model.sheets[0], mapped = {};
  for (const c of Object.values(sheet.cells)) {
    const col = (c.col - 2) * 2 + 2;
    mapped[`${c.row}:${col}`] = { ...c, col };
    sheet.merges.push({ top: c.row, bottom: c.row, left: col, right: col + 1 });
  }
  sheet.cells = mapped;
  const { units } = exportUnits(model, { inlineTableChars: 0 });
  assert.match(units.find((u) => u.type === "table").body, /\| USER_ID \| varchar \| 20 \| 用户标识 \|/);
  assert.deepEqual(coverageOf(model, units).flatMap((s) => s.missing), []);
});

test("stale direction markers are evidence to review, not permission to reverse a message", () => {
  const model = sequenceFixture({ headers: "shapes", lifelines: "shapes", labelCells: false });
  for (const image of model.sheets[0].images) if (["client", "server"].includes(image.id)) image.semantic = { version: 1, kind: "sequence", regionId: "seq", role: "participant", key: image.id };
  model.sheets[0].images.find((i) => i.id === "request").semantic = { version: 1, kind: "sequence", regionId: "seq", role: "message", from: "server", to: "client" };
  const { units, report } = exportUnits(model);
  assert.equal(report.sheets[0].sequences, 0);
  assert.ok(report.sheets[0].recognition.some((r) => r.reasons.includes("stale-semantic-marker")));
  assert.match(unitsToMarkdown(units), /要求を送信/);
});

test("disconnected diagrams on one row are separate sequences", () => {
  const model = sequenceFixture({ headers: "shapes", lifelines: "shapes", labelCells: false }), sheet = model.sheets[0];
  sheet.colCount = 30;
  sheet.images.push(...structuredClone(sheet.images).map((o) => ({ ...o, id: o.id + "-second", tl: { ...o.tl, nativeColOff: o.tl.nativeColOff + 500 * 9525 } })));
  assert.equal(exportUnits(model).report.sheets[0].sequences, 2);
});

test("extra sequence annotations remain in readable output and retrieval text", () => {
  const model = sequenceFixture({ headers: "shapes", lifelines: "shapes", labelCells: false });
  const note = structuredClone(model.sheets[0].images.find((o) => o.id === "request-label"));
  note.id = "note"; note.shape.text = "重要な補足条件"; note.tl.nativeRowOff = 250 * 9525;
  model.sheets[0].images.push(note);
  const sequence = exportUnits(model).units.find((u) => u.meta.diagram_type === "sequence");
  assert.match(sequence.body, /重要な補足条件/);
  assert.ok(sequence.search.includes("重要な補足条件"));
});

test("uniformly shaded numbered prose does not supply table-header evidence", () => {
  const model = borderlessFixture(), sheet = model.sheets[0]; sheet.cells = {};
  for (let row = 1; row <= 5; row++) for (const [col, raw] of [[1, row], [2, `操作手順 ${row}`]]) sheet.cells[`${row}:${col}`] = { row, col, raw, css: { backgroundColor: "#eee" } };
  assert.equal(exportUnits(model).report.sheets[0].inlineTables, 0);
});

test("incomplete cell-only semantic regions preserve their text", () => {
  const model = sequenceFixture(), sheet = model.sheets[0];
  sheet.images = [];
  sheet.cells["2:2"].semantic = { version: 1, kind: "sequence", regionId: "incomplete", role: "participant", rowSpan: 2, colSpan: 2 };
  const { units } = exportUnits(model);
  assert.match(units.find((u) => u.type === "source-region").body, /クライアント/);
});

test("native borderless tables respect declared range and headerless first data row", () => {
  const model = borderlessFixture(), sheet = model.sheets[0];
  sheet.tables = [{ name: "Fields", range: { top: 2, left: 2, bottom: 5, right: 5 }, hasHeaders: false, showHeaderRow: false }];
  const { units } = exportUnits(model, { inlineTableChars: 0 });
  const table = units.find((u) => u.type === "table");
  assert.equal(table.meta.rows, 4);
  assert.equal(table.meta.recognition.evidence, "native-table");
  assert.match(table.body, /\| 字段名 \| 类型 \| 长度 \| 说明 \|/);
});

test("aligned records with field headers become a borderless table", () => {
  const model = borderlessFixture();
  const { units, report } = exportUnits(model, { inlineTableChars: 0 });
  const table = units.find((u) => u.type === "table");
  assert.ok(table);
  assert.equal(table.meta.rows, 3);
  assert.match(table.body, /\| USER_ID \| varchar \| 20 \| 用户标识 \|/);
  assert.ok(report.sheets[0].recognition.some((r) => r.evidence === "aligned-records-and-header"));
  assert.deepEqual(coverageOf(model, units).flatMap((s) => s.missing), []);
});

test("aligned prose and numbered instructions stay original text", () => {
  const model = borderlessFixture(), sheet = model.sheets[0];
  sheet.cells = {};
  for (let row = 1; row <= 5; row++) {
    sheet.cells[`${row}:1`] = { row, col: 1, raw: row };
    sheet.cells[`${row}:2`] = { row, col: 2, raw: `第 ${row} 行是一段独立的操作说明。` };
  }
  const { units, report } = exportUnits(model);
  assert.equal(units.filter((u) => u.type === "table").length, 0);
  assert.equal(report.sheets[0].inlineTables, 0);
  assert.match(unitsToMarkdown(units), /第 5 行是一段独立的操作说明。/);
  assert.ok(report.sheets[0].recognition.some((r) => r.status === "uncertain"));
});

test("two neighboring native tables do not consume the paragraph between or after them", () => {
  const model = borderlessFixture(), sheet = model.sheets[0];
  sheet.tables = [{ range: { top: 2, bottom: 5, left: 2, right: 3 } }, { range: { top: 2, bottom: 5, left: 4, right: 5 } }];
  sheet.cells["3:8"] = { row: 3, col: 8, raw: "独立说明文字" };
  const { units } = exportUnits(model, { inlineTableChars: 0 });
  assert.equal(units.filter((u) => u.type === "table").length, 2);
  assert.match(unitsToMarkdown(units), /独立说明文字/);
  assert.deepEqual(coverageOf(model, units).flatMap((s) => s.missing), []);
});
