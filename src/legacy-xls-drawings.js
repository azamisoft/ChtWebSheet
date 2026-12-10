// BIFF8 / OfficeArt drawings are not carried through SheetJS's XLS -> XLSX
// bridge. Read them from the original Workbook stream, before that conversion.
// References: MS-XLS MsoDrawing, TxO, OfficeArtClientAnchorSheet;
// MS-ODRAW OfficeArtSpContainer, FOPT and FConnectorRule.
const u16 = (b, p) => new DataView(b.buffer, b.byteOffset, b.byteLength).getUint16(p, true);
const i16 = (b, p) => new DataView(b.buffer, b.byteOffset, b.byteLength).getInt16(p, true);
const u32 = (b, p) => new DataView(b.buffer, b.byteOffset, b.byteLength).getUint32(p, true);
const i32 = (b, p) => new DataView(b.buffer, b.byteOffset, b.byteLength).getInt32(p, true);
const utf16 = (b) => new TextDecoder("utf-16le").decode(b).replace(/\0+$/, "");
function join(parts) {
  const result = new Uint8Array(parts.reduce((size, part) => size + part.length, 0));
  let offset = 0;
  for (const part of parts) { result.set(part, offset); offset += part.length; }
  return result;
}

function officeArtRecords(bytes, start = 0, end = bytes.length, depth = 0, budget = { left: 100000 }) {
  if (depth > 64) throw new Error("OfficeArt nesting limit exceeded");
  const records = [];
  for (let offset = start; offset < end;) {
    if (offset + 8 > end || --budget.left < 0) throw new Error("Invalid OfficeArt header");
    const tag = u16(bytes, offset), type = u16(bytes, offset + 2);
    const next = offset + 8 + u32(bytes, offset + 4);
    if (next > end) throw new Error("Truncated OfficeArt record");
    records.push({
      type, instance: tag >>> 4, end: next, data: bytes.subarray(offset + 8, next),
      children: (tag & 15) === 15 ? officeArtRecords(bytes, offset + 8, next, depth + 1, budget) : [],
    });
    offset = next;
  }
  return records;
}

function properties(records, inherited = {}) {
  const result = { ...inherited };
  for (const record of records.filter((r) => [0xf00b, 0xf121, 0xf122].includes(r.type))) {
    let complexOffset = record.instance * 6;
    if (complexOffset > record.data.length) throw new Error("Truncated OfficeArt properties");
    for (let index = 0; index < record.instance; index++) {
      const opid = u16(record.data, index * 6), id = opid & 0x3fff;
      const value = u32(record.data, index * 6 + 2);
      if (opid & 0x8000) {
        if (complexOffset + value > record.data.length) throw new Error("Truncated OfficeArt complex property");
        result[id] = record.data.slice(complexOffset, complexOffset + value);
        complexOffset += value;
      } else if ((id & 0x3f) === 0x3f) {
        // Boolean properties carry a separate use bit for each value bit.
        const mask = value >>> 16;
        result[id] = (((result[id] || 0) & ~mask) | (value & mask) | (value & 0xffff0000)) >>> 0;
      } else result[id] = value;
    }
  }
  return result;
}

function completeObject(bytes) {
  for (let offset = 0; offset + 4 <= bytes.length;) {
    const type = u16(bytes, offset), length = u16(bytes, offset + 2);
    if (offset + 4 + length > bytes.length) return false;
    if (type === 0) return true;
    offset += 4 + length;
  }
  return false;
}

function continueText(text, bytes) {
  if (text.remainingText) {
    if (!bytes.length) throw new Error("Missing TxO text encoding");
    const wide = bytes[0] & 1;
    const count = Math.min(text.remainingText, Math.floor((bytes.length - 1) / (wide ? 2 : 1)));
    const end = 1 + count * (wide ? 2 : 1);
    // Compressed BIFF Unicode uses the low byte of each Unicode code unit,
    // not the workbook's ANSI code page (nor Windows-1252).
    text.value += wide ? utf16(bytes.subarray(1, end)) : Array.from(bytes.subarray(1, end), (c) => String.fromCharCode(c)).join("");
    text.remainingText -= count;
    if (end !== bytes.length) throw new Error("Invalid TxO text continuation");
  } else {
    if (bytes.length > text.remainingRuns) throw new Error("Invalid TxO formatting continuation");
    text.runParts.push(bytes);
    text.remainingRuns -= bytes.length;
  }
}

function sheetDrawings(sheet, defaults) {
  const shapes = [], connectors = [];
  function visit(records, parentId = null) {
    let groupId = parentId;
    for (const record of records) {
      if (record.type === 0xf004) {
        const fsp = record.children.find((r) => r.type === 0xf00a);
        if (!fsp || fsp.data.length < 8) continue;
        const id = u32(fsp.data, 0), flags = u32(fsp.data, 4);
        if (flags & 4) continue; // worksheet patriarch, not a visible shape
        if (flags & 8) continue; // deleted
        const anchor = record.children.find((r) => r.type === 0xf010);
        const childAnchor = record.children.find((r) => r.type === 0xf00f);
        const group = record.children.find((r) => r.type === 0xf009);
        const clientData = record.children.find((r) => r.type === 0xf011);
        const textbox = record.children.find((r) => r.type === 0xf00d);
        const object = sheet.objects.get(clientData?.end);
        if (object?.type === 0x19) continue; // comments are imported separately
        const text = sheet.texts.get(textbox?.end);
        if (text && (text.remainingText || text.remainingRuns)) throw new Error("Truncated TxO text");
        const runs = text ? join(text.runParts) : new Uint8Array();
        const props = properties(record.children, defaults);
        const shape = {
          id, preset: fsp.instance, flags, parentId, props,
          name: props[0x380] instanceof Uint8Array ? utf16(props[0x380]) : `図形 ${object?.id || id}`,
          anchor: anchor?.data.length >= 18 ? {
            flags: u16(anchor.data, 0),
            from: { col: u16(anchor.data, 2), dx: i16(anchor.data, 4), row: u16(anchor.data, 6), dy: i16(anchor.data, 8) },
            to: { col: u16(anchor.data, 10), dx: i16(anchor.data, 12), row: u16(anchor.data, 14), dy: i16(anchor.data, 16) },
          } : null,
          childAnchor: childAnchor?.data.length >= 16 ? [0, 4, 8, 12].map((p) => i32(childAnchor.data, p)) : null,
          groupRect: group?.data.length >= 16 ? [0, 4, 8, 12].map((p) => i32(group.data, p)) : null,
          text: text ? { value: text.value, flags: text.flags, fontIndex: text.fontIndex, runs: [] } : null,
        };
        for (let offset = 0; offset + 8 <= runs.length; offset += 8) {
          shape.text.runs.push({ start: u16(runs, offset), fontIndex: u16(runs, offset + 2) });
        }
        shapes.push(shape);
        if (flags & 1) groupId = id;
      } else if (record.type === 0xf012 && record.data.length >= 24) {
        connectors.push({ startId: u32(record.data, 4), endId: u32(record.data, 8), shapeId: u32(record.data, 12), startSite: u32(record.data, 16), endSite: u32(record.data, 20) });
      } else if (record.children.length) visit(record.children, groupId);
    }
  }
  visit(officeArtRecords(join(sheet.parts)));
  return { name: sheet.name, shapes, connectors };
}

export function parseLegacyXlsDrawings(bytes) {
  const sheets = [], bounds = new Map(), fonts = [], palette = {}, globalParts = [];
  let sheet = null, depth = 0, kind = "", text = null, objectParts = [], biff8 = false;
  for (let offset = 0; offset + 4 <= bytes.length;) {
    const type = u16(bytes, offset), length = u16(bytes, offset + 2), start = offset;
    offset += length + 4;
    if (offset > bytes.length) throw new Error("Truncated BIFF record");
    const data = bytes.subarray(start + 4, offset);
    if (type === 0x0809 && length >= 4) {
      if (depth) depth++;
      else if (u16(data, 2) === 0x0010) {
        depth = 1;
        sheet = { name: bounds.get(start), parts: [], size: 0, objects: new Map(), texts: new Map() };
        sheets.push(sheet);
      } else if (u16(data, 2) === 5) biff8 = u16(data, 0) === 0x0600;
      kind = "";
    } else if (type === 0x000a) {
      if (depth && --depth === 0) sheet = null;
      kind = "";
    } else if (!depth) {
      if (type === 0x0085 && length >= 8 && biff8) {
        const size = data[6], wide = data[7] & 1;
        const name = wide ? utf16(data.subarray(8, 8 + size * 2)) : Array.from(data.subarray(8, 8 + size), (c) => String.fromCharCode(c)).join("");
        bounds.set(u32(data, 0), name);
      }
      if (type === 0x0031) fonts.push(data.slice());
      if (type === 0x0092 && length >= 2) {
        for (let index = 0; index < u16(data, 0) && 2 + index * 4 + 4 <= length; index++) {
          palette[index + 8] = `#${Array.from(data.subarray(2 + index * 4, 5 + index * 4), (c) => c.toString(16).padStart(2, "0")).join("")}`;
        }
      }
      if (type === 0x00eb || (type === 0x003c && kind === "globalDrawing")) {
        globalParts.push(data); kind = "globalDrawing";
      } else kind = "";
    } else if (depth === 1 && biff8) {
      if (type === 0x00ec || (type === 0x003c && kind === "drawing")) {
        sheet.parts.push(data); sheet.size += length; kind = "drawing";
      } else if (type === 0x005d && length >= 8) {
        sheet.objects.set(sheet.size, { type: u16(data, 4), id: u16(data, 6) });
        objectParts = [data];
        kind = completeObject(data) ? "drawing" : "object";
      } else if (type === 0x003c && kind === "object") {
        objectParts.push(data);
        if (completeObject(join(objectParts))) kind = "drawing";
      } else if (type === 0x01b6 && length >= 16) {
        text = { value: "", flags: u16(data, 0), fontIndex: u16(data, 14), remainingText: u16(data, 10), remainingRuns: u16(data, 12), runParts: [] };
        sheet.texts.set(sheet.size, text);
        kind = text.remainingText || text.remainingRuns ? "text" : "drawing";
      } else if (type === 0x003c && kind === "text") {
        continueText(text, data);
        // Excel can label subsequent OfficeArt fragments as CONTINUE even
        // after OBJ / TxO. Only the declared text and run bytes belong to TxO.
        if (!text.remainingText && !text.remainingRuns) kind = "drawing";
      } else kind = "";
    }
  }
  const globalRecords = officeArtRecords(join(globalParts));
  const defaults = properties(globalRecords.flatMap((r) => r.type === 0xf000 ? r.children : [r]));
  return { fonts, palette, sheets: sheets.map((value) => {
    try { return sheetDrawings(value, defaults); }
    catch (error) { return { name: value.name, shapes: [], connectors: [], error: error.message }; }
  }) };
}

// CWS equivalents for OfficeArt preset geometry (MSOSPT). Unknown presets
// are reported to the user instead of silently treated as rectangles.
export const LEGACY_XLS_SHAPE_TYPES = {
  1: "rect", 2: "roundRect", 3: "oval", 4: "diamond", 5: "triangle", 6: "rightTriangle",
  7: "parallelogram", 8: "trapezoid", 9: "hexagon", 10: "octagon", 11: "cross",
  12: "star5", 13: "rightBlockArrow", 15: "homePlate", 16: "cube", 19: "arc", 20: "line",
  21: "plaque", 22: "can", 23: "donut", 32: "line", 33: "elbowConnector", 34: "elbowConnector",
  37: "curvedConnector", 38: "curvedConnector", 55: "chevron", 56: "pentagon", 57: "noSymbol",
  61: "calloutRect", 62: "calloutRoundRect", 63: "calloutOval", 64: "wave", 65: "foldedCorner",
  66: "leftBlockArrow", 67: "downBlockArrow", 68: "upBlockArrow", 69: "leftRightBlockArrow",
  73: "lightningBolt", 74: "heart", 76: "quadArrow", 85: "leftBracket", 86: "rightBracket",
  87: "leftBrace", 88: "rightBrace", 95: "blockArc", 96: "smileyFace", 109: "flowProcess",
  110: "flowDecision", 111: "flowData", 112: "flowPredefinedProcess", 113: "flowInternalStorage",
  114: "flowDocument", 115: "flowMultiDocument", 116: "flowTerminator",
  117: "flowPreparation", 118: "flowManualInput", 119: "flowManualOperation", 120: "flowConnector",
  123: "flowSummingJunction", 124: "flowOr", 130: "flowStoredData",
  134: "flowDisplay", 135: "flowDelay", 176: "flowOffpageConnector", 202: "textBox",
};

export function legacyXlsLineCorners(preset, flags, rotation = 0) {
  let start = { x: 0, y: 0 }, end = { x: 1, y: 1 }, corner = { x: 1, y: 0 };
  const angle = ((rotation % 360) + 360) % 360;
  if (preset === 20 || preset === 32) {
    // Straight connectors use rotation as the direction of a horizontal
    // source line, while the sheet anchor already contains its bounding box.
    start = { x: angle > 90 && angle < 270 ? 1 : 0, y: angle >= 180 ? 1 : 0 };
    end = { x: 1 - start.x, y: 1 - start.y };
  } else {
    const turns = Math.round(angle / 90) % 4;
    const rotate = (point) => {
      for (let i = 0; i < turns; i++) point = { x: 1 - point.y, y: point.x };
      return point;
    };
    start = rotate(start); end = rotate(end); corner = rotate(corner);
  }
  const flip = (point) => ({ x: flags & 64 ? 1 - point.x : point.x, y: flags & 128 ? 1 - point.y : point.y });
  return { start: flip(start), end: flip(end), corner: flip(corner) };
}
