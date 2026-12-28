// Conservative structural recognition. Cell borders and drawing objects share
// one pixel coordinate system. Markers are evidence, never permission to invent
// missing messages or to discard the original text.
export function normalizeSemantic(value) {
  if (!value || value.version !== 1 || !["sequence", "table", "flowchart"].includes(value.kind)) return null;
  const roles = { sequence: ["participant", "lifeline", "message", "message-label", "activation", "fragment"], table: ["table", "header", "data"], flowchart: ["node", "edge", "edge-label"] };
  if (!roles[value.kind].includes(value.role) || typeof value.regionId !== "string" || !value.regionId.trim()) return null;
  const result = { version: 1, kind: value.kind, regionId: Array.from(value.regionId).slice(0, 160).join(""), role: value.role };
  for (const key of ["key", "participant", "from", "to"]) if (typeof value[key] === "string") result[key] = Array.from(value[key]).slice(0, 160).join("");
  if (Number.isInteger(value.order) && value.order >= 0) result.order = value.order;
  if (typeof value.hasHeaders === "boolean") result.hasHeaders = value.hasHeaders;
  return result;
}

const present = (side) => !!side && (typeof side === "string" ? !/^(none|transparent)$/i.test(side) : side.style !== "none" && !!(side.style || side.width || side.weight));
const dashed = (value) => /dash|dot/i.test(String(value?.style || value || ""));
const intersects = (a, b) => a.left <= b.right && a.right >= b.left && a.top <= b.bottom && a.bottom >= b.top;
const inRange = (c, r) => c.row <= r.bottom && c.bottom >= r.top && c.col <= r.right && c.right >= r.left;
const bounds = (boxes) => ({ x: Math.min(...boxes.map((b) => b.x)), y: Math.min(...boxes.map((b) => b.y)), r: Math.max(...boxes.map((b) => b.x + b.w)), b: Math.max(...boxes.map((b) => b.y + b.h)) });
const contains = (b, n, padding = 2) => n.x >= b.x - padding && n.y >= b.y - padding && n.x + n.w <= b.r + padding && n.y + n.h <= b.b + padding;
const unique = (values) => [...new Set(values)];
function cellSemanticRegions(sheet) {
  return Object.entries(sheet.cells || {}).flatMap(([key, c]) => {
    const semantic = normalizeSemantic(c.semantic);
    if (!semantic) return [];
    const [row, col] = key.split(":").map(Number);
    const merge = (sheet.merges || []).find((r) => r.top === row && r.left === col);
    const rows = Math.max(1, Math.min(100000, Number(c.semantic.rowSpan) || 1)), cols = Math.max(1, Math.min(16384, Number(c.semantic.colSpan) || 1));
    return [{ ...semantic, range: merge || { top: row, left: col, bottom: row + rows - 1, right: col + cols - 1 } }];
  });
}

/** Inputs are filtered text rows and positioned drawings in worksheet pixels. */
export function recognizeSequences(sheet, { rows, list, colX, rowY, isLine, options = {} }) {
  const rowHeight = Math.max(8, Number(sheet.defaultRowHeight) || 20), tolerance = Math.max(3, rowHeight * .2);
  const cellBox = (r) => ({ x: colX(r.left - 1), y: rowY(r.top - 1), w: colX(r.right) - colX(r.left - 1), h: rowY(r.bottom) - rowY(r.top - 1) });
  const tags = [...(sheet.semanticRegions || []), ...cellSemanticRegions(sheet)].filter((r) => normalizeSemantic(r) && r.kind === "sequence" && r.range);
  const texts = rows.flatMap((r) => r.cells.map((c) => {
    const range = { top: c.row, left: c.col, bottom: c.bottom, right: c.right };
    const tag = tags.find((t) => t.range.top === c.row && t.range.left === c.col);
    return { ...cellBox(range), id: `cell:${c.row}:${c.col}`, text: c.text, range, semantic: tag, cell: true };
  }));
  const objects = list.map((o) => ({ ...o, text: String(o.shape?.text || ""), semantic: normalizeSemantic(o.semantic || o.shape?.semantic) }));
  const lines = objects.filter((o) => isLine(o.shape)).map((o) => {
    const p = o.shape.points || { x1: 0, y1: 0, x2: 1, y2: 1 };
    const explicit = o.shape.lineStartArrow != null || o.shape.lineEndArrow != null;
    return { ...o, x1: o.x + p.x1 * o.w, y1: o.y + p.y1 * o.h, x2: o.x + p.x2 * o.w, y2: o.y + p.y2 * o.h,
      startArrow: explicit ? !!o.shape.lineStartArrow : o.shape.type === "doubleArrow",
      endArrow: explicit ? !!o.shape.lineEndArrow : /arrow/i.test(o.shape.type), dashed: dashed(o.shape.lineDash), refs: [o.id] };
  });

  // Only inspect cell borders near actual message candidates. Large design
  // books contain thousands of formatting ranges unrelated to any diagram.
  const arrows = lines.filter((l) => l.startArrow || l.endArrow);
  if (!arrows.length && !objects.some((o) => o.semantic?.kind === "sequence") && !tags.length) return { regions: [], warnings: [] };
  const zones = arrows.map((l) => ({ top: Math.max(1, rowY.index(Math.min(l.y1, l.y2) - rowHeight * 30, sheet.rowCount || 100000) + 1),
    bottom: rowY.index(Math.max(l.y1, l.y2) + rowHeight * 30, sheet.rowCount || 100000) + 1,
    left: Math.max(1, colX.index(Math.min(l.x1, l.x2) - 256, sheet.colCount || 10000) + 1),
    right: colX.index(Math.max(l.x1, l.x2) + 256, sheet.colCount || 10000) + 1 }));
  const inZones = (row, col) => zones.some((z) => row >= z.top && row <= z.bottom && col >= z.left && col <= z.right);
  const candidateRanges = (sheet.styleRanges || []).filter((r) => zones.some((z) => intersects(z, r)));
  const rangesAtRow = new Map(), mergesAtRow = new Map();
  const bordersAt = (cell, row, col) => {
    if (!rangesAtRow.has(row)) rangesAtRow.set(row, candidateRanges.filter((r) => row >= r.top && row <= r.bottom));
    const borders = {};
    for (const r of rangesAtRow.get(row)) if (col >= r.left && col <= r.right) Object.assign(borders, sheet.styleTable?.[r.styleId]?.borders, r.borders);
    return Object.assign(borders, sheet.styleTable?.[cell.styleId]?.borders, cell.borders);
  };

  // Include empty styled cells: a lifeline often has no cell value at all.
  // Style-range expansion is bounded; skipped ranges cannot justify recognition.
  const keys = new Set(Object.keys(sheet.cells || {}).filter((key) => inZones(...key.split(":").map(Number)))), scanWarnings = [];
  let expanded = 0;
  for (const original of candidateRanges) {
    const b = { ...sheet.styleTable?.[original.styleId]?.borders, ...original.borders };
    if (!Object.values(b).some(present)) continue;
    for (const zone of zones.filter((z) => intersects(z, original))) {
    const r = { top: Math.max(zone.top, original.top), bottom: Math.min(zone.bottom, original.bottom), left: Math.max(zone.left, original.left), right: Math.min(zone.right, original.right) };
    const area = (r.bottom - r.top + 1) * (r.right - r.left + 1);
    if (area + expanded > 200000) { scanWarnings.push({ kind: "sequence", status: "uncertain", reason: "border-scan-limit", range: r }); continue; }
    for (let row = r.top; row <= r.bottom; row++) for (let col = r.left; col <= r.right; col++) { const key = `${row}:${col}`; if (!keys.has(key)) { keys.add(key); expanded++; } }
    }
  }
  const borderSegments = [], seenBorders = new Set();
  for (const key of keys) {
    const [row, col] = key.split(":").map(Number);
    if (!Number.isFinite(row) || !Number.isFinite(col) || row < 1 || col < 1) continue;
    if (!options.includeHidden && (sheet.rows?.[row - 1]?.hidden || sheet.columns?.[col - 1]?.hidden)) continue;
    const cell = sheet.cells?.[key] || {}, b = bordersAt(cell, row, col);
    if (!Object.values(b).some(present)) continue;
    if (!mergesAtRow.has(row)) mergesAtRow.set(row, (sheet.merges || []).filter((m) => row >= m.top && row <= m.bottom));
    const merge = mergesAtRow.get(row).find((m) => col >= m.left && col <= m.right);
    const master = merge && row === merge.top && col === merge.left;
    const range = master ? merge : { top: row, left: col, bottom: row, right: col };
    const box = cellBox(range), x = box.x, y = box.y, right = x + box.w, bottom = y + box.h;
    for (const [side, points] of Object.entries({ left: [x, y, x, bottom], right: [right, y, right, bottom], top: [x, y, right, y], bottom: [x, bottom, right, bottom] })) {
      if (!present(b[side])) continue;
      if (merge && !master && ((side === "left" && col !== merge.left) || (side === "right" && col !== merge.right) || (side === "top" && row !== merge.top) || (side === "bottom" && row !== merge.bottom))) continue;
      const id = points.join(":");
      if (seenBorders.has(id)) continue;
      seenBorders.add(id);
      borderSegments.push({ x1: points[0], y1: points[1], x2: points[2], y2: points[3], refs: [`cell:${key}:${side}`], dashed: dashed(b[side]), cell: true });
    }
  }
  const borderIndex = [new Map(), new Map()];
  for (const s of borderSegments) {
    const vertical = s.x1 === s.x2, key = (vertical ? s.x1 : s.y1).toFixed(3), index = borderIndex[vertical ? 1 : 0];
    if (!index.has(key)) index.set(key, []);
    index.get(key).push(vertical ? [s.y1, s.y2] : [s.x1, s.x2]);
  }
  for (const index of borderIndex) for (const intervals of index.values()) intervals.sort((a, b) => a[0] - b[0]);
  const coverage = (coordinate, start, end, vertical) => {
    const intervals = borderIndex[vertical ? 1 : 0].get(coordinate.toFixed(3)) || [];
    let covered = 0, last = start;
    for (const [a, b] of intervals) { const l = Math.max(start, a, last), r = Math.min(end, b); if (r > l) { covered += r - l; last = r; } }
    return covered / Math.max(1, end - start);
  };
  const headers = [...objects.filter((o) => !isLine(o.shape) && o.text.trim() && o.w >= rowHeight && o.h <= rowHeight * 8),
    ...texts.filter((t) => t.semantic?.role === "participant" || (t.w >= rowHeight && t.h <= rowHeight * 8 &&
      coverage(t.x, t.y, t.y + t.h, true) > .8 && coverage(t.x + t.w, t.y, t.y + t.h, true) > .8 &&
      coverage(t.y, t.x, t.x + t.w, false) > .8 && coverage(t.y + t.h, t.x, t.x + t.w, false) > .8))];
  const vertical = [...lines.filter((l) => !l.startArrow && !l.endArrow && Math.abs(l.x1 - l.x2) <= tolerance), ...borderSegments.filter((s) => s.x1 === s.x2)]
    .map((l) => ({ x: (l.x1 + l.x2) / 2, top: Math.min(l.y1, l.y2), bottom: Math.max(l.y1, l.y2), refs: l.refs, dashed: l.dashed, semantic: l.semantic, cell: l.cell }));
  vertical.sort((a, b) => a.x - b.x || a.top - b.top);
  const shafts = [];
  for (const v of vertical) {
    const last = shafts.at(-1);
    if (last && Math.abs(last.x - v.x) < 1 && v.top <= last.bottom + rowHeight * .55) {
      last.bottom = Math.max(last.bottom, v.bottom); last.refs.push(...v.refs); last.dashed ||= v.dashed;
    } else shafts.push({ ...v, refs: [...v.refs] });
  }
  const participants = [];
  for (const life of shafts.filter((l) => l.bottom - l.top >= rowHeight * 3)) {
    const candidates = headers.filter((h) => Math.abs(h.x + h.w / 2 - life.x) <= Math.max(tolerance, Math.min(12, h.w * .16))
      && life.top >= h.y + h.h - tolerance && life.top - h.y - h.h <= rowHeight * 3)
      .map((h) => ({ h, d: Math.abs(h.x + h.w / 2 - life.x) + Math.abs(life.top - h.y - h.h) })).sort((a, b) => a.d - b.d);
    if (!candidates.length || (candidates[1] && Math.abs(candidates[0].d - candidates[1].d) < 1 && candidates[0].h.text !== candidates[1].h.text)) continue;
    const header = candidates[0].h;
    participants.push({ id: header.semantic?.key || header.id, label: header.text.trim(), header, life });
  }
  const groups = [];
  for (const p of participants.sort((a, b) => a.header.y - b.header.y || a.life.x - b.life.x)) {
    const group = groups.find((g) => Math.abs(g[0].header.y - p.header.y) <= rowHeight * 1.5 && Math.min(g[0].life.bottom, p.life.bottom) - Math.max(g[0].life.top, p.life.top) >= rowHeight * 2);
    if (group) group.push(p); else groups.push([p]);
  }
  // Two independent diagrams can have headers on the same row. Split them by
  // actual message connectivity, except where one explicit region says otherwise.
  const connectedGroups = groups.flatMap((group) => {
    if (group.every((p) => p.header.semantic?.kind === "sequence") && new Set(group.map((p) => p.header.semantic.regionId)).size === 1) return [group];
    const neighbors = new Map(group.map((p) => [p, new Set()]));
    const at = (x, y) => group.filter((p) => Math.abs(p.life.x - x) <= tolerance + rowHeight / 2 && y >= p.life.top - tolerance && y <= p.life.bottom + tolerance);
    for (const l of arrows) {
      const a = at(l.x1, l.y1), b = at(l.x2, l.y2);
      if (a.length === 1 && b.length === 1 && a[0] !== b[0] && Math.abs(l.y1 - l.y2) <= tolerance) { neighbors.get(a[0]).add(b[0]); neighbors.get(b[0]).add(a[0]); }
    }
    const done = new Set(), components = [];
    for (const p of group) {
      if (done.has(p)) continue;
      const component = [], queue = [p];
      while (queue.length) { const n = queue.pop(); if (done.has(n)) continue; done.add(n); component.push(n); queue.push(...neighbors.get(n)); }
      components.push(component);
    }
    return components;
  });
  const result = [], consumed = new Set();
  for (const group of connectedGroups.filter((g) => g.length >= 2)) {
    const people = group.sort((a, b) => a.life.x - b.life.x);
    if (new Set(people.map((p) => p.header.id)).size !== people.length) continue;
    const marked = people.every((p) => p.header.semantic?.kind === "sequence") && new Set(people.map((p) => p.header.semantic.regionId)).size === 1;
    // Work a participant does on its own is a labelled box centred on its lifeline: it
    // covers no other lifeline and no message runs through it. In the text it is a step
    // of the participant to itself, in its place in time.
    const shown = (color) => !/^(?:none|transparent)?$/i.test(String(color || ""));
    const ownWork = objects.filter((o) => !isLine(o.shape) && o.text.trim() && (shown(o.shape?.fillColor) || shown(o.shape?.outlineColor))
      && !people.some((p) => p.header.id === o.id) && !/^(alt|opt|loop|par|break|critical|ref)\b/i.test(o.text.trim()) && o.semantic?.role !== "fragment").flatMap((o) => {
      const over = people.filter((p) => p.life.x >= o.x - tolerance && p.life.x <= o.x + o.w + tolerance);
      const on = over.length === 1 && Math.abs(o.x + o.w / 2 - over[0].life.x) <= tolerance && o.y >= over[0].life.top - tolerance && o.y + o.h <= over[0].life.bottom + tolerance;
      return on && !arrows.some((l) => l.y1 > o.y && l.y1 < o.y + o.h && Math.min(l.x1, l.x2) < o.x + o.w && Math.max(l.x1, l.x2) > o.x)
        ? [{ from: over[0].id, to: over[0].id, label: o.text.trim(), y: o.y + o.h / 2, dashed: false, self: true, id: o.id, labelRefs: [] }] : [];
    });
    const activations = objects.filter((o) => !isLine(o.shape) && !o.text && o.w <= rowHeight * 1.5 && o.h >= o.w * 2);
    const endpoint = (x, y, connection) => {
      const candidates = people.filter((p) => y >= p.life.top - tolerance && y <= p.life.bottom + tolerance &&
        (Math.abs(x - p.life.x) <= tolerance || activations.some((a) => Math.abs(a.x + a.w / 2 - p.life.x) <= tolerance && y >= a.y && y <= a.y + a.h && Math.min(Math.abs(x - a.x), Math.abs(x - a.x - a.w)) <= tolerance)))
        .map((p) => ({ p, direct: p.header.id === connection?.imageId || p.life.refs.includes(connection?.imageId) }));
      return candidates.length === 1 ? candidates[0].p : candidates.filter((c) => c.direct).length === 1 ? candidates.find((c) => c.direct).p : null;
    };
    const messages = [], rejected = [], labels = new Set();
    for (const l of lines.filter((l) => l.startArrow || l.endArrow)) {
      const a = endpoint(l.x1, l.y1, l.shape.connections?.start), b = endpoint(l.x2, l.y2, l.shape.connections?.end);
      if (!a || !b) continue;
      const self = a === b && /elbow/i.test(l.shape.type) && l.w > tolerance * 2;
      if ((!self && Math.abs(l.y1 - l.y2) > tolerance) || (a === b && !self)) continue;
      let from = l.startArrow && !l.endArrow ? b : a, to = l.startArrow && !l.endArrow ? a : b;
      let label = l.text.trim(), labelRefs = [];
      if (!label) {
        const x1 = Math.min(l.x1, l.x2), x2 = self ? x1 + l.w : Math.max(l.x1, l.x2), y = Math.min(l.y1, l.y2);
        const margin = Math.max(tolerance, Math.min(40, (x2 - x1) * .15));
        const options = [...objects.filter((o) => !isLine(o.shape) && !people.some((p) => p.header.id === o.id) && !ownWork.some((w) => w.id === o.id)), ...texts.filter((t) => !people.some((p) => p.header.id === t.id))]
          .filter((t) => t.text.trim() && !labels.has(t.id) && t.x >= x1 - margin && t.x + t.w <= x2 + margin && t.y + t.h <= y + tolerance && y - t.y - t.h <= rowHeight * 2.5)
          .map((t) => ({ t, d: Math.abs(y - t.y - t.h) })).sort((a, b) => a.d - b.d);
        if (options.length && !(options[1] && Math.abs(options[0].d - options[1].d) < 1 && options[0].t.text !== options[1].t.text)) {
          label = options[0].t.text.trim(); labelRefs = [options[0].t.id]; labels.add(options[0].t.id);
        }
      }
      const tag = l.semantic;
      const stale = tag?.kind === "sequence" && ((tag.from && tag.from !== from.id) || (tag.to && tag.to !== to.id));
      const message = { from: from.id, to: to.id, label, y: Math.min(l.y1, l.y2), dashed: l.dashed, self, id: l.id, labelRefs };
      messages.push(message);
      if (!label || (l.startArrow && l.endArrow) || stale) rejected.push(!label ? "unread-message-label" : stale ? "stale-semantic-marker" : "bidirectional-message");
    }
    if (!messages.length && !marked) continue; // Border grids alone are never diagrams.
    messages.sort((a, b) => a.y - b.y);
    if (messages.some((m, i) => { const tag = objects.find((o) => o.id === m.id)?.semantic; return tag?.kind === "sequence" && tag.order != null && tag.order !== i; })) rejected.push("stale-message-order");
    if (messages.some((m, i) => i && Math.abs(m.y - messages[i - 1].y) < tolerance)) rejected.push("ambiguous-message-order");
    const box = bounds(people.map((p) => ({ x: p.header.x, y: p.header.y, w: p.header.w, h: p.life.bottom - p.header.y })));
    const own = objects.filter((o) => contains(box, o, rowHeight));
    // Conditional fragments cannot safely be flattened into a linear sequence.
    if ([...own, ...texts.filter((t) => contains(box, t))].some((o) => /^(alt|opt|loop|par|break|critical|ref)\b/i.test(o.text.trim()) || o.semantic?.role === "fragment")) rejected.push("unsupported-sequence-fragment");
    if (activations.some((o) => contains(box, o) && people.some((p) => Math.abs(o.x + o.w / 2 - p.life.x) <= tolerance))) rejected.push("unsupported-activation-timing");
    const unknownArrows = own.filter((o) => isLine(o.shape) && (o.shape.lineEndArrow || o.shape.lineStartArrow) && !messages.some((m) => m.id === o.id));
    if (unknownArrows.length) rejected.push("unresolved-sequence-message");
    const usedPeople = new Set(messages.flatMap((m) => [m.from, m.to]));
    if (usedPeople.size !== people.length) rejected.push("unconnected-participant");
    if (messages.length < (marked ? 1 : 2)) rejected.push("insufficient-message-evidence");
    const range = { top: rowY.index(box.y, sheet.rowCount || 100000) + 1, left: colX.index(box.x, sheet.colCount || 10000) + 1,
      bottom: rowY.index(Math.max(box.y, box.b - .01), sheet.rowCount || 100000) + 1, right: colX.index(Math.max(box.x, box.r - .01), sheet.colCount || 10000) + 1 };
    if (result.some((r) => intersects(r.range, range))) continue;
    const objectIds = own.map((o) => o.id);
    objectIds.forEach((id) => consumed.add(id));
    result.push({ kind: "sequence", status: rejected.length ? "uncertain" : "recognized", reasons: unique(rejected),
      evidence: marked ? "declared-and-verified" : "participants-lifelines-messages", range, objectIds,
      participants: people.map((p) => ({ id: p.id, label: p.label, sources: unique([p.header.id, ...p.life.refs]) })), messages: [...messages, ...ownWork].sort((a, b) => a.y - b.y),
      raw: { objects: own.map((o) => ({ id: o.id, text: o.text, x: o.x, y: o.y, width: o.w, height: o.h, shape: o.shape })), cells: texts.filter((t) => intersects(range, t.range)).map((t) => ({ range: t.range, text: t.text })) } });
  }
  // Incomplete explicit diagrams must also stay raw, never fall through as flowcharts.
  const unresolvedIds = [...objects.filter((o) => o.semantic?.kind === "sequence" && !consumed.has(o.id)).map((o) => o.semantic.regionId),
    ...tags.filter((t) => !result.some((r) => intersects(r.range, t.range))).map((t) => t.regionId)];
  for (const regionId of unique(unresolvedIds)) {
    const own = objects.filter((o) => o.semantic?.regionId === regionId && !consumed.has(o.id));
    const ownCells = tags.filter((t) => t.regionId === regionId);
    if (!own.length && !ownCells.length) continue;
    const b = bounds([...own, ...ownCells.map((t) => cellBox(t.range))]), range = { top: rowY.index(b.y, sheet.rowCount || 100000) + 1, left: colX.index(b.x, sheet.colCount || 10000) + 1,
      bottom: rowY.index(b.b, sheet.rowCount || 100000) + 1, right: colX.index(b.r, sheet.colCount || 10000) + 1 };
    result.push({ kind: "sequence", status: "uncertain", reasons: ["incomplete-semantic-region"], evidence: "declared", range,
      objectIds: own.map((o) => o.id), raw: { objects: own.map((o) => ({ id: o.id, text: o.text, x: o.x, y: o.y, width: o.w, height: o.h, shape: o.shape })),
        cells: texts.filter((t) => intersects(range, t.range)).map((t) => ({ range: t.range, text: t.text })) } });
  }
  return { regions: result, warnings: scanWarnings };
}

const mermaidText = (value) => String(value).replace(/[&<>;"`]/g, (c) => ({ "&": "#38;", "<": "#60;", ">": "#62;", ";": "#59;", '"': "#quot;", "`": "#96;" })[c]).replace(/\r?\n/g, "<br/>");
export function sequenceMermaid(region) {
  const ids = new Map(region.participants.map((p, i) => [p.id, `p${i + 1}`]));
  return ["sequenceDiagram", ...region.participants.map((p) => `  participant ${ids.get(p.id)} as ${mermaidText(p.label)}`),
    ...region.messages.map((m) => `  ${ids.get(m.from)}${m.dashed ? "-->>" : "->>"}${ids.get(m.to)}: ${mermaidText(m.label)}`)].join("\n");
}

const HEADER = /^(?:no\.?|id|name|type|length|size|description|value|date|amount|quantity|price|unit|status|code|field|item|remarks?|番号|項番|名称|項目(?:名|ID)?|フィールド(?:名|ID)?|型|桁数|長さ|説明|内容|値|日付|数量|単価|金額|備考|区分|単位|必須|字段(?:名)?|类型|长度|说明|名称|数值|日期|数量|单价|金额|备注|编号|状态|编码|单位)$/i;
const dataType = (text) => /^[-+]?\d[\d,.]*(?:%|円|元)?$/.test(text) ? "number" : /^\d{4}[-/]\d{1,2}[-/]\d{1,2}/.test(text) ? "date" : /^(?:int(?:eger)?|varchar|char|number|date|text|string|bool(?:ean)?|decimal|float)(?:\(\d+(?:,\d+)?\))?$/i.test(text) ? "datatype" : /^[A-Z][A-Z0-9_]{2,}$/.test(text) ? "identifier" : "text";

/** Tables are local cell ranges. Uncertain candidates stay in the normal text stream. */
export function recognizeTables(sheet, rows, excludedRanges = []) {
  const regions = [], claimed = new Set(), uncertain = [];
  const all = rows.flatMap((r) => r.cells), key = (c) => `${c.row}:${c.col}`;
  const add = (range, source, hasHeaders, cells, columns) => {
    if (!cells.length || regions.some((r) => intersects(r.range, range))) return;
    regions.push({ kind: "table", status: "recognized", evidence: source, range, hasHeaders, cells, columns });
    cells.forEach((c) => claimed.add(key(c)));
  };
  for (const t of [...(sheet.tables || []).map((t) => ({ ...t, evidence: "native-table" })),
    ...[...(sheet.semanticRegions || []), ...cellSemanticRegions(sheet)].filter((t) => normalizeSemantic(t)?.kind === "table" && t.role === "table").map((t) => ({ ...t, evidence: "declared-table" }))]) {
    const r = t.range;
    if (!r || excludedRanges.some((e) => intersects(r, e))) continue;
    const cells = all.filter((c) => inRange(c, r));
    // Stale ranges cutting through merged cells must not redefine their contents.
    if (cells.some((c) => c.col < r.left || c.right > r.right || c.row < r.top || c.bottom > r.bottom)) { uncertain.push({ kind: "table", status: "uncertain", range: r, reasons: ["range-cuts-merged-cell"] }); continue; }
    add(r, t.evidence, t.hasHeaders !== false && t.showHeaderRow !== false, cells,
      t.evidence === "native-table" ? Array.from({ length: r.right - r.left + 1 }, (_, i) => ({ left: r.left + i, right: r.left + i, label: t.columns?.[i]?.name })) : null);
  }
  const available = rows.map((r) => ({ ...r, cells: r.cells.filter((c) => !claimed.has(key(c)) && !excludedRanges.some((e) => inRange(c, e))) })).filter((r) => r.cells.length);
  for (let i = 0; i < available.length; i++) {
    const head = available[i];
    if (head.cells.length < 2 || head.cells.every((c) => c.box) || head.cells.some((c) => claimed.has(key(c)))) continue;
    // Split side-by-side blocks where a blank column separates two complete groups.
    const groups = [[]];
    for (const [n, c] of head.cells.entries()) {
      const current = groups.at(-1), previous = current.at(-1);
      if (previous && c.col - previous.right > 1 && current.length >= 2 && head.cells.length - n >= 2) groups.push([]);
      groups.at(-1).push(c);
    }
    for (const headings of groups.filter((g) => g.length >= 2 && g.every((c) => c.text.length <= 80))) {
      const columns = headings.map((c, n) => ({ left: c.col, right: headings[n + 1] ? headings[n + 1].col - 1 : c.right, label: c.text }));
      const left = columns[0].left, right = columns.at(-1).right;
      const block = [headings]; let last = Math.max(...headings.map((c) => c.bottom));
      for (let j = i + 1; j < available.length; j++) {
        const row = available[j], cells = row.cells.filter((c) => c.col >= left && c.col <= right);
        if (row.row > last + 1 || !cells.length || cells.some((c) => claimed.has(key(c)) || !columns.some((col) => c.col === col.left && c.right <= col.right))) break;
        if (cells.filter((c) => c.box).length >= 2 || cells.length < Math.ceil(columns.length * .6)) break;
        block.push(cells); last = Math.max(last, ...cells.map((c) => c.bottom));
      }
      if (block.length < 3) continue;
      const headerHits = headings.filter((c) => HEADER.test(c.text.trim())).length;
      const headerStyle = headings.filter((c) => (c.bold || c.fill) && block.slice(1).some((r) => {
        const data = r.find((d) => d.col === c.col); return data && (data.bold !== c.bold || data.fill !== c.fill);
      })).length >= Math.ceil(headings.length * .75);
      const stable = columns.map((col) => block.slice(1).map((r) => r.find((c) => c.col === col.left)?.text).filter(Boolean));
      const typed = stable.filter((values) => values.length >= 2 && ["number", "date", "datatype", "identifier"].some((type) => values.filter((v) => dataType(v) === type).length >= values.length * .8)).length;
      const hasHeaders = headerHits >= Math.min(2, headings.length) || (headerStyle && typed >= 1);
      const confident = hasHeaders && (typed >= 1 || block.length >= 4) && !headings.some((h) => /[。！？!?]/.test(h.text));
      const range = { top: head.row, left, bottom: last, right }, cells = block.flat();
      if (confident) add(range, "aligned-records-and-header", true, cells, columns);
      else if (!uncertain.some((r) => intersects(r.range, range))) uncertain.push({ kind: "table", status: "uncertain", range, reasons: ["alignment-without-record-evidence"] });
    }
  }
  return { regions, uncertain, claimed };
}

export function recognizedTableData(region) {
  const { cells, range } = region;
  const header = cells.filter((c) => c.row === range.top);
  const columns = region.columns || header.map((c, i) => ({ left: c.col, right: header[i + 1] ? header[i + 1].col - 1 : Math.max(c.right, range.right), label: c.text }));
  if (!columns.length) return { columns: [], records: [] };
  const headBottom = region.hasHeaders ? Math.max(range.top, ...header.map((c) => c.bottom)) : range.top - 1;
  const names = columns.map((c, i) => ({ ...c, label: region.hasHeaders ? header.find((h) => h.col <= c.left && h.right >= c.left)?.text || c.label || `Column ${i + 1}` : `Column ${i + 1}` }));
  const rowNumbers = unique(cells.filter((c) => c.row > headBottom).map((c) => c.row)).sort((a, b) => a - b);
  const records = rowNumbers.map((row) => ({ row, last: row, revs: new Set(), values: names.map((col) => cells.filter((c) => c.row <= row && c.bottom >= row && c.col >= col.left && c.col <= col.right).map((c) => c.text).join("\n")) }));
  return { columns: names, records };
}
