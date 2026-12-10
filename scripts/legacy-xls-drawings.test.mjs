import assert from "node:assert/strict";
import test from "node:test";
import { parseLegacyXlsDrawings, LEGACY_XLS_SHAPE_TYPES, legacyXlsLineCorners } from "../src/legacy-xls-drawings.js";

const cat = (...parts) => Buffer.concat(parts.flat(Infinity));
const words = (...values) => { const b = Buffer.alloc(values.length * 2); values.forEach((v, i) => b.writeUInt16LE(v, i * 2)); return b; };
const longs = (...values) => { const b = Buffer.alloc(values.length * 4); values.forEach((v, i) => b.writeUInt32LE(v, i * 4)); return b; };
const biff = (type, data = Buffer.alloc(0)) => cat(words(type, data.length), data);
const art = (type, data = Buffer.alloc(0), instance = 0, version = 0) => cat(words((instance << 4) | version, type), longs(data.length), data);
const container = (type, ...children) => art(type, cat(children), 0, 15);
const fsp = (id, preset, flags = 0xa00) => art(0xf00a, longs(id, flags), preset, 2);
const property = (id, value) => art(0xf00b, cat(words(id), longs(value)), 1, 3);
const anchor = () => art(0xf010, words(3, 2, 512, 54, 128, 8, 0, 56, 0));
const object = (id, type = 30) => biff(0x5d, cat(words(0x15, 18, type, id), Buffer.alloc(12), words(0, 0, 0)));

function workbook(sheetRecords, { version = 0x0600, defaults = [] } = {}) {
  const name = Buffer.from("流程", "utf16le");
  const bound = (offset) => biff(0x85, cat(longs(offset), words(0), Buffer.from([2, 1]), name));
  const bof = (type) => biff(0x809, words(version, type));
  const dgg = defaults.length ? biff(0xeb, container(0xf000, defaults)) : Buffer.alloc(0);
  const prefix = cat(bof(5), bound(0), dgg, biff(0xa));
  return cat(bof(5), bound(prefix.length), dgg, biff(0xa), bof(0x10), sheetRecords, biff(0xa));
}

function fixture({ corrupt = false } = {}) {
  const textShape = container(0xf004, fsp(1025, 116), property(0x1bf, 0x00100000), anchor(), art(0xf011), art(0xf00d));
  const line = container(0xf004, fsp(1026, 32, 0xb00), anchor(), art(0xf011));
  const patriarch = container(0xf004, fsp(1024, 0, 5));
  const comment = container(0xf004, fsp(1027, 202), anchor(), art(0xf011));
  const rules = container(0xf005, art(0xf012, longs(1, 1025, 0, 1026, 2, 0xffffffff), 0, 1));
  const drawing = container(0xf002, container(0xf003, patriarch, textShape, line, comment), rules);
  const endData = 16 + patriarch.length + textShape.length - 8;
  const txo = biff(0x1b6, cat(words(0x24), Buffer.alloc(8), words(3, 16, 0), words(0)));
  const runs = cat(words(0, 5), longs(0), words(3, 0), longs(0));
  if (corrupt) drawing.writeUInt32LE(drawing.length + 100, 4);
  return workbook([
    biff(0xec, drawing.subarray(0, endData)), object(1),
    biff(0x3c, drawing.subarray(endData, endData + 8)), txo,
    // Encoding may change at a BIFF text continuation boundary.
    biff(0x3c, Buffer.from([0, 0x80])), biff(0x3c, cat(Buffer.from([1]), Buffer.from("開始", "utf16le"))),
    biff(0x3c, runs.subarray(0, 8)), biff(0x3c, runs.subarray(8)),
    biff(0x3c, line), object(2), biff(0x3c, comment), object(3, 0x19), biff(0x3c, rules),
  ], { defaults: [property(0x1bf, 0x00100010), property(0x181, 0x08000041)] });
}

test("recovers interleaved OfficeArt CONTINUE, Unicode TxO and connector rules", () => {
  const result = parseLegacyXlsDrawings(fixture());
  assert.equal(result.sheets.length, 1);
  const sheet = result.sheets[0];
  assert.equal(sheet.name, "流程");
  assert.equal(sheet.error, undefined);
  assert.equal(sheet.shapes.length, 2, "exclude the patriarch and cell comment");
  const shape = sheet.shapes[0];
  assert.equal(shape.text.value, "\u0080開始", "compressed BIFF Unicode is not Windows-1252");
  assert.deepEqual(shape.text.runs, [{ start: 0, fontIndex: 5 }, { start: 3, fontIndex: 0 }]);
  assert.deepEqual(shape.anchor.from, { col: 2, dx: 512, row: 54, dy: 128 });
  assert.equal(shape.props[0x181], 0x08000041, "inherit document drawing defaults");
  assert.equal(shape.props[0x1bf] & 16, 0, "explicit no-fill overrides the document default");
  assert.deepEqual(sheet.connectors, [{ startId: 1025, endId: 0, shapeId: 1026, startSite: 2, endSite: 0xffffffff }]);
});

test("malformed OfficeArt produces a sheet diagnostic instead of partial shapes", () => {
  const sheet = parseLegacyXlsDrawings(fixture({ corrupt: true })).sheets[0];
  assert.match(sheet.error, /Truncated OfficeArt/);
  assert.deepEqual(sheet.shapes, []);
});

test("handles empty BIFF8 and older workbook streams without manufacturing shapes", () => {
  assert.deepEqual(parseLegacyXlsDrawings(workbook([])).sheets[0].shapes, []);
  assert.deepEqual(parseLegacyXlsDrawings(workbook([], { version: 0x0500 })).sheets[0].shapes, []);
  assert.throws(() => parseLegacyXlsDrawings(cat(words(0x809, 50), words(0x600))), /Truncated BIFF/);
});

test("uses the MSOSPT flowchart geometry numbers", () => {
  assert.equal(LEGACY_XLS_SHAPE_TYPES[109], "flowProcess");
  assert.equal(LEGACY_XLS_SHAPE_TYPES[110], "flowDecision");
  assert.equal(LEGACY_XLS_SHAPE_TYPES[111], "flowData");
  assert.equal(LEGACY_XLS_SHAPE_TYPES[116], "flowTerminator");
});

test("keeps rotated and flipped connector endpoints in sheet coordinates", () => {
  const up = legacyXlsLineCorners(32, 0, -90);
  assert.deepEqual(up.start, { x: 0, y: 1 });
  assert.deepEqual(up.end, { x: 1, y: 0 });
  const elbow = legacyXlsLineCorners(33, 0, 90);
  assert.deepEqual(elbow.start, { x: 1, y: 0 });
  assert.deepEqual(elbow.corner, { x: 1, y: 1 });
  assert.deepEqual(elbow.end, { x: 0, y: 1 });
  const flipped = legacyXlsLineCorners(33, 64, -90);
  assert.deepEqual(flipped.start, { x: 1, y: 1 });
  assert.deepEqual(flipped.corner, { x: 1, y: 0 });
  assert.deepEqual(flipped.end, { x: 0, y: 0 });
});
