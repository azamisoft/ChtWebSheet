import { child, children, xml } from "./excel-xml.js";
import { axisStyle, retainedFill, retainedTooltip } from "./excel-style-state.js";

// Compare the effective properties at the destination rather than style
// indices. ExcelJS interns/renumbers styles and coalesces adjacent columns.
const flag = (node, name, fallback = false) =>
  node?.hasAttribute(name) ? /^(1|true|on)$/i.test(node.getAttribute(name)) : fallback;
function colorMatches(expected, node) {
  if (!expected) return true;
  if (!node) return false;
  return ["theme", "indexed", "argb", "tint"].every(
    (k) =>
      expected[k] == null ||
      (k === "argb"
        ? String(expected[k]).toUpperCase() === node.getAttribute("rgb")?.toUpperCase()
        : node.hasAttribute(k) && +node.getAttribute(k) === +expected[k]),
  );
}
function fillMatches(fill, node) {
  if (fill.type !== "gradient") {
    const pattern = child(node, "patternFill");
    return (
      pattern?.getAttribute("patternType") === fill.pattern &&
      colorMatches(fill.fgColor, child(pattern, "fgColor")) &&
      colorMatches(fill.bgColor, child(pattern, "bgColor"))
    );
  }
  const gradient = child(node, "gradientFill");
  if (!gradient) return false;
  const path = fill.gradient === "path";
  if (path !== (gradient.getAttribute("type") === "path")) return false;
  if (path) {
    for (const side of ["left", "right", "top", "bottom"])
      if (Number(fill.center?.[side] ?? 0) !== Number(gradient.getAttribute(side))) return false;
  } else if (Number(fill.degree ?? 0) !== Number(gradient.getAttribute("degree"))) return false;
  const stops = children(gradient, "stop");
  return (
    stops.length === fill.stops.length &&
    stops.every(
      (stop, i) =>
        +stop.getAttribute("position") === fill.stops[i].position &&
        colorMatches(fill.stops[i].color, child(stop, "color")),
    )
  );
}

function matchesDiagonal(diagonal, node) {
  const edge = child(node, "diagonal");
  return (
    edge?.getAttribute("style") === diagonal.style &&
    flag(node, "diagonalUp") === !!diagonal.up &&
    flag(node, "diagonalDown") === !!diagonal.down &&
    colorMatches(diagonal.color, child(edge, "color"))
  );
}

export function styleExpectations(sheet, columnName) {
  const rows = new Map(),
    cols = new Map(),
    cells = new Map(),
    tips = new Map();
  sheet.rows?.forEach((r, i) => {
    if (r?.excelStyle) rows.set(i + 1, r.excelStyle.native);
  });
  sheet.columns?.forEach((c, i) => {
    if (c?.excelStyle) cols.set(i + 1, c.excelStyle.native);
  });
  for (const cell of Object.values(sheet.cells || {})) {
    if (!cell) continue;
    const numFmt = cell.numFmt && cell.numFmt !== "General" && sheet.tables?.some(({range:r}) =>
      r && r.top <= cell.row && cell.row <= r.bottom && r.left <= cell.col && cell.col <= r.right)
      ? cell.numFmt : undefined;
    const protection = cell.protection;
    const diagonal = cell.excelDecoration?.diagonal,
      fill = retainedFill(cell),
      tooltip = retainedTooltip(cell);
    const axis = rows.size || cols.size ? axisStyle(sheet, cell.row, cell.col) : null;
    if (!numFmt && !protection && !diagonal && !fill && tooltip == null && !axis?.native?.protection) continue;
    const addr = columnName(cell.col) + cell.row;
    if (tooltip != null) tips.set(addr, tooltip);
    if (numFmt || protection || diagonal || fill || axis?.native?.protection)
      cells.set(addr, {
        numFmt,
        protection: protection ?? (Object.hasOwn(cell, "protection") ? {} : axis?.native?.protection),
        border: { diagonal },
        fill,
      });
  }
  const hidden = sheet.excelMetadata?.sheetFormatPr?.zeroHeight;
  if (rows.size || cols.size || cells.size || tips.size || hidden != null)
    return { rows, cols, cells, tips, hidden };
}

function stylesIndex(styles, defaults) {
  const formats = new Map(
    children(child(styles, "numFmts"), "numFmt").map((n) => [
      +n.getAttribute("numFmtId"),
      n.getAttribute("formatCode"),
    ]),
  );
  return {
    xf: children(child(styles, "cellXfs"), "xf"),
    border: children(child(styles, "borders"), "border"),
    fill: children(child(styles, "fills"), "fill"),
    format: (id) => formats.get(id) ?? defaults?.[id],
  };
}

export function auditSheetStyles(expected, source, styles, loss, parse = xml) {
  const { rows, cols, cells, tips, hidden } = expected;
  function verify(where, style, id) {
    const xf = styles.xf[id];
    if (!xf) {
      loss(where, "style");
      return;
    }
    const protection = child(xf, "protection");
    if (
      style.protection &&
      (flag(protection, "locked", true) !== (style.protection.locked !== false) ||
        flag(protection, "hidden") !== !!style.protection.hidden ||
        (protection && !flag(xf, "applyProtection", true)))
    )
      loss(where, "protection");
    const diagonal = style.border?.diagonal;
    if (diagonal?.style && !matchesDiagonal(diagonal, styles.border[+xf.getAttribute("borderId")]))
      loss(where, "diagonal");
    if (
      style.fill &&
      (style.fill.type === "gradient" ||
        (style.fill.pattern && !["none", "solid"].includes(style.fill.pattern))) &&
      !fillMatches(style.fill, styles.fill[+xf.getAttribute("fillId")])
    )
      loss(where, "fill");
    if (style.numFmt && style.numFmt !== "General") {
      const num = +xf.getAttribute("numFmtId");
      const actual = styles.format(num);
      if (!num || (actual != null && actual !== style.numFmt) || (num >= 164 && actual == null))
        loss(where, "number format");
    }
  }
  // Only inspect row and cell start tags. Never build a DOM for the grid.
  const header = source.replace(
    /<(?:\w+:)?sheetData\b[^>]*>[\s\S]*?<\/(?:\w+:)?sheetData\s*>/,
    "<sheetData/>",
  );
  const root = parse(header);
  if (hidden != null && flag(child(root, "sheetFormatPr"), "zeroHeight") !== /^(true|1|on)$/i.test(hidden))
    loss("sheet", "zeroHeight");
  for (const link of children(child(root, "hyperlinks"), "hyperlink")) {
    const ref = link.getAttribute("ref");
    if (tips.has(ref) && tips.get(ref) === link.getAttribute("tooltip")) tips.delete(ref);
  }
  for (const addr of tips.keys()) loss(addr, "tooltip");
  for (const col of children(child(root, "cols"), "col")) {
    if (!cols.size) break;
    const first = Number(col.getAttribute("min")),
      last = Math.min(16384, +col.getAttribute("max"));
    for (let n = Math.max(1, first); n <= last; n++)
      if (cols.has(n)) {
        verify("column " + n, cols.get(n), +col.getAttribute("style"));
        cols.delete(n);
      }
  }
  for (const n of cols.keys()) loss("column " + n, "style");
  if (!rows.size && !cells.size) return;
  for (const match of source.matchAll(/<(?:\w+:)?(row|c)\s+([^>]+)>/g)) {
    const row = match[1] === "row",
      map = row ? rows : cells;
    if (!map.size) continue;
    const r = /(?:^|\s)r=["']([^"']+)["']/.exec(match[2])?.[1];
    const key = row ? Number(r) : r;
    if (!map.has(key)) continue;
    const index = Number(/(?:^|\s)s=["'](\d+)["']/.exec(match[2])?.[1] ?? 0);
    verify(row ? "row " + r : r, map.get(key), index);
    map.delete(key);
    if (!rows.size && !cells.size) break;
  }
  for (const r of rows.keys()) loss("row " + r, "style");
  for (const a of cells.keys()) loss(a, "cell style");
}

export async function verifyExportedStyles(zip, model, report, columnName, defaults, parse = xml) {
  let styles;
  for (const [i, sheet] of model.sheets.entries()) {
    const expected = styleExpectations(sheet, columnName);
    if (!expected) continue;
    const loss = (position, property) => report("loss", sheet.name + "!" + position + " / " + property);
    try {
      styles ??= stylesIndex(parse(await zip.file("xl/styles.xml").async("string")), defaults);
      const source = await zip.file("xl/worksheets/sheet" + (i + 1) + ".xml").async("string");
      auditSheetStyles(expected, source, styles, loss, parse);
    } catch {
      loss("sheet", "style verification");
    }
  }
}
