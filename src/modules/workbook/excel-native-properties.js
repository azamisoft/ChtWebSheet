import { child, children, add, xml } from "./excel-xml.js";

// OOXML properties whose Excel meaning isn't expressible by the grid CSS.
// Keep only these deltas. Normal fonts and borders must stay compact, and
// source style IDs cannot be used after ExcelJS has interned the new styles.
const on = (value) => /^(?:1|true|on)$/i.test(value);
const rowFlags = ["ph", "thickTop", "thickBot"];
const fontFlags = ["strike", "outline", "shadow", "condense", "extend"];
const sides = ["left", "right", "top", "bottom"];
const complexLine = /^(?:hair|dashDot|dashDotDot|mediumDashDot|mediumDashDotDot|slantDashDot)$/;
const flag = (el, key) => on(el?.getAttribute(key));
const partNames = { font: "fonts", fill: "fills", border: "borders", xf: "cellXfs" };
const openingTags = /<(?:[\w.-]+:)?(c|row|col)\s+[^>]*>/g;
const attr = (tag, name) => new RegExp("\\s" + name + "=[\"']([^\"']*)[\"']").exec(tag)?.[1];
function setIndex(tag, name, value) {
  const field = new RegExp("(\\s" + name + "=)[\"'][^\"']*[\"']");
  return field.test(tag)
    ? tag.replace(field, (_, prefix) => prefix + '"' + value + '"')
    : tag.replace(/\/?>$/, (end) => " " + name + '="' + value + '"' + end);
}
const visible = (font, key) => {
  const node = child(font, key);
  return node && (!node.hasAttribute("val") || flag(node, "val"));
};
function indexStyles(root) {
  const parts = {};
  for (const [name, list] of Object.entries(partNames)) parts[name] = children(child(root, list), name);
  return parts;
}

// Keep the native selector independently of its current screen color.
// A string key keeps shared style caching and final XML comparisons exact.
function readTheme(data, key, node) {
  if (!node?.hasAttribute("theme")) return;
  const theme = node.getAttribute("theme");
  const tint = node.getAttribute("tint") ?? "";
  if (/^\d+$/.test(theme) && Number.isFinite(+tint) && Math.abs(+tint) <= 1)
    data[key] = theme + ":" + tint;
}

function writeTheme(node, tag, value) {
  const [theme, tint] = value.split(":");
  const color = child(node, tag) || add(node, tag, {}, child(node, "extLst") || child(node, "bgColor"));
  for (const key of ["rgb", "indexed", "auto", "tint"]) color.removeAttribute(key);
  color.setAttribute("theme", theme);
  if (tint) color.setAttribute("tint", tint);
}

function sourceProperties(parts, xf) {
  const data = {};
  const font = parts.font[+xf.getAttribute("fontId")];
  const border = parts.border[+xf.getAttribute("borderId")];
  const alignment = child(xf, "alignment");
  const pattern = child(parts.fill[+xf.getAttribute("fillId")], "patternFill");
  if (pattern?.getAttribute("patternType") === "solid") readTheme(data, "fillTheme", child(pattern, "fgColor"));
  readTheme(data, "fontTheme", child(font, "color"));
  for (const side of sides) {
    const edge = child(border, side);
    if (edge?.getAttribute("style")) readTheme(data, side + "Theme", child(edge, "color"));
  }
  if (flag(xf, "quotePrefix")) data.quotePrefix = 1;
  for (const key of fontFlags) if (visible(font, key)) data[key] = 1;
  const pos = child(font, "vertAlign")?.getAttribute("val");
  if (pos === "superscript" || pos === "subscript") data.vertAlign = pos;
  const line = child(font, "u")?.getAttribute("val");
  if (line === "singleAccounting" || line === "doubleAccounting") data.u = line;
  const vertical = alignment?.getAttribute("vertical");
  if (vertical === "distributed" || vertical === "justify") data.vertical = vertical;
  if (flag(alignment, "justifyLastLine")) data.justifyLastLine = 1;
  const indent = alignment?.getAttribute("relativeIndent");
  if (indent != null && Number.isInteger(+indent) && +indent !== 0) data.relativeIndent = +indent;
  for (const side of sides) {
    const style = child(border, side)?.getAttribute("style");
    if (complexLine.test(style)) data[side] = style;
  }
  return Object.keys(data).length ? data : null;
}

const lineKey = (line) => (line ? [line.style, line.width, line.weight].join("/") : "");
const underline = (css) =>
  String(css?.textDecoration || "").includes("underline")
    ? css.textDecoration.includes("double")
      ? 2
      : 1
    : 0;
const strike = (css) => String(css?.textDecoration || "").includes("line-through");
function snapshot(props, cell) {
  const css = cell?.css || {};
  const before = {};
  if (props.fontTheme) before.fontTheme = css.color || "";
  if (props.fillTheme) before.fillTheme = css.backgroundColor || "";
  for (const side of sides) {
    const key = side + "Theme";
    if (props[key]) before[key] = cell?.borders?.[side]?.color || "";
  }
  if (props.u) before.u = underline(css);
  if (props.strike) before.strike = strike(css);
  if (props.vertical) before.vertical = css.verticalAlign || "";
  if (props.justifyLastLine || props.relativeIndent) before.horizontal = css.textAlign || "";
  for (const side of sides) if (props[side]) before[side] = lineKey(cell?.borders?.[side]);
  return { props, before };
}

// A user change to one edge, or to underlining, must not discard the rest
// of the font, alignment or border. Clearing formats drops the entire snapshot.
export function retainedProperties(record, cell) {
  if (!record?.props) return null;
  const data = { ...record.props },
    before = record.before || {};
  if (cell) {
    const css = cell.css || {};
    if (before.fontTheme !== (css.color || "")) delete data.fontTheme;
    if (before.fillTheme !== (css.backgroundColor || "")) delete data.fillTheme;
    for (const side of sides) {
      const key = side + "Theme";
      if (before[key] !== (cell.borders?.[side]?.color || "")) delete data[key];
    }
    if (before.u !== underline(css)) delete data.u;
    if (before.strike !== strike(css)) delete data.strike;
    if (before.vertical !== (css.verticalAlign || "")) delete data.vertical;
    if (before.horizontal !== (css.textAlign || "")) {
      delete data.justifyLastLine;
      delete data.relativeIndent;
    }
    for (const side of sides) if (before[side] !== lineKey(cell.borders?.[side])) delete data[side];
    if (cell.formula || (cell.raw != null && typeof cell.raw !== "string")) delete data.quotePrefix;
  }
  return Object.keys(data).length ? data : null;
}

export function nativePropertyReader(styles, decodeCell) {
  const parts = indexStyles(styles);
  const map = parts.xf.map((xf) => sourceProperties(parts, xf));
  const styled = map.some(Boolean);
  return (sheet, source) => {
    const blankSnapshots = new WeakMap();
    if (!styled && !/\s(?:thickBot|thickTop|ph)=/.test(source)) return;
    for (const [tag, kind] of source.matchAll(openingTags)) {
      if (kind === "row") {
        const row = sheet.rows[+attr(tag, "r") - 1];
        if (!row) continue;
        const flags = rowFlags.filter((k) => on(attr(tag, k)));
        if (flags.length) row.excelRowFlags = flags;
        const props = map[+attr(tag, "s")];
        if (props) row.excelNative = snapshot(props, row.excelStyle);
      } else if (kind === "col") {
        const props = map[+attr(tag, "style")];
        if (!props) continue;
        const last = Math.min(sheet.columns.length, +attr(tag, "max"));
        for (let i = Math.max(1, +attr(tag, "min")); i <= last; i++) {
          const col = sheet.columns[i - 1];
          if (col) col.excelNative = snapshot(props, col.excelStyle);
        }
      } else if (styled) {
        const props = map[+attr(tag, "s")];
        if (!props) continue;
        const at = decodeCell(attr(tag, "r") || "");
        if (!at) continue;
        const key = at.row + ":" + at.col;
        // Captured after normal cell compaction. A styled blank needs no
        // empty CSS/border objects. Share its immutable source record.
        const cell = sheet.cells[key];
        if (cell) cell.excelNative = snapshot(props, {
          css: { ...sheet.defaultCellCss, ...cell.css }, borders: cell.borders,
        });
        else {
          if (!blankSnapshots.has(props)) blankSnapshots.set(props, snapshot(props, {css:sheet.defaultCellCss}));
          sheet.cells[key] = { row: at.row, col: at.col, excelNative: blankSnapshots.get(props) };
        }
      }
    }
  };
}

// An export may use one style ID for visually identical cells. Clone a
// record before restoring the source-only fields, never edit a shared XF.
function writer(styles) {
  const parts = indexStyles(styles);
  const cache = new Map();
  function append(name, node) {
    const parent = child(styles, partNames[name]);
    const id = parts[name].length;
    parent.appendChild(node);
    parts[name].push(node);
    parent.setAttribute("count", String(id + 1));
    return id;
  }
  function amend(kind, id, patch, update) {
    const key = kind + ":" + id + ":" + JSON.stringify(patch);
    if (!cache.has(key)) {
      const node = parts[kind][id].cloneNode(true);
      update(node);
      cache.set(key, node.isEqualNode(parts[kind][id]) ? id : append(kind, node));
    }
    return cache.get(key);
  }
  return (id, fields) =>
    amend("xf", id, fields, (xf) => {
      if (fields.fillTheme) {
        const next = amend("fill", +xf.getAttribute("fillId"), fields.fillTheme, node => {
          const pattern = child(node, "patternFill") || add(node, "patternFill");
          pattern.setAttribute("patternType", "solid");
          writeTheme(pattern, "fgColor", fields.fillTheme);
        });
        xf.setAttribute("fillId", String(next));
        xf.setAttribute("applyFill", "1");
      }
      const font = Object.fromEntries(
        [...fontFlags, "u", "vertAlign", "fontTheme"].filter((k) => fields[k] != null).map((k) => [k, fields[k]]),
      );
      if (Object.keys(font).length) {
        const next = amend("font", +xf.getAttribute("fontId"), font, (node) => {
          for (const [key, value] of Object.entries(font)) {
            if (key === "fontTheme") {
              writeTheme(node, "color", value);
              continue;
            }
            if (fontFlags.includes(key) && visible(node, key)) continue;
            const prop = child(node, key) || add(node, key);
            prop.setAttribute("val", String(value));
          }
        });
        xf.setAttribute("fontId", String(next));
        xf.setAttribute("applyFont", "1");
      }
      const edges = Object.fromEntries(
        sides.filter(k => complexLine.test(fields[k]) || fields[k + "Theme"])
          .map(k => [k, {style:fields[k], theme:fields[k + "Theme"]}]),
      );
      if (Object.keys(edges).length) {
        const next = amend("border", +xf.getAttribute("borderId"), edges, (node) => {
          for (const [side, value] of Object.entries(edges)) {
            const edge = child(node, side);
            if (!edge) continue;
            if (value.style) edge.setAttribute("style", value.style);
            if (value.theme) writeTheme(edge, "color", value.theme);
          }
        });
        xf.setAttribute("borderId", String(next));
        xf.setAttribute("applyBorder", "1");
      }
      if (fields.quotePrefix) xf.setAttribute("quotePrefix", "1");
      if (fields.vertical || fields.justifyLastLine || fields.relativeIndent) {
        const node =
          child(xf, "alignment") || add(xf, "alignment", {}, child(xf, "protection") || child(xf, "extLst"));
        for (const key of ["vertical", "justifyLastLine", "relativeIndent"])
          if (fields[key] != null) node.setAttribute(key, String(fields[key]));
        xf.setAttribute("applyAlignment", "1");
      }
    });
}

function expectedLocations(sheet, columnName) {
  const locations = new Map();
  const put = (key, record, cell, flags = []) => {
    const data = retainedProperties(record, cell);
    if (data || flags.length) locations.set(key, { data, flags });
  };
  sheet.rows?.forEach((row, i) => {
    if (row?.excelNative || row?.excelRowFlags)
      put(
        "row " + (i + 1),
        row.excelNative,
        null,
        rowFlags.filter((k) => row.excelRowFlags?.includes(k)),
      );
  });
  sheet.columns?.forEach((col, i) => {
    if (col?.excelNative) put("column " + (i + 1), col.excelNative);
  });
  for (const cell of Object.values(sheet.cells || {})) {
    if (!cell?.excelNative) continue;
    put(columnName(cell.col) + cell.row, cell.excelNative, {
      ...cell,
      css: { ...sheet.defaultCellCss, ...cell.css },
    });
  }
  return locations;
}

// The only sheet markup rewritten here is the start tag of a cell, row,
// or column. No reconstruction of shared strings, formulas or rich text.
function visit(source, locations, process) {
  return source.replace(openingTags, (tag, kind) => {
    if (kind === "col") {
      const last = Math.min(+attr(tag, "max"), 16384);
      let result = tag;
      for (let i = Math.max(1, +attr(tag, "min")); i <= last; i++) {
        const key = "column " + i;
        if (locations.has(key)) result = process(result, "style", key);
      }
      return result;
    }
    const key = (kind === "row" ? "row " : "") + attr(tag, "r");
    return locations.has(key) ? process(tag, "s", key) : tag;
  });
}

export async function restoreNativeProperties(zip, model, styles, columnName) {
  const plans = [];
  let write;
  for (const [index, sheet] of model.sheets.entries()) {
    const locations = expectedLocations(sheet, columnName);
    if (!locations.size) continue;
    const path = "xl/worksheets/sheet" + (index + 1) + ".xml";
    plans.push({ name: sheet.name, locations, path });
    const text = await zip.file(path).async("string");
    write ??= writer(styles);
    const updated = visit(text, locations, (tag, field, key) => {
      const { data, flags } = locations.get(key);
      for (const flag of flags) tag = setIndex(tag, flag, 1);
      if (!data) return tag;
      const id = +(attr(tag, field) || 0);
      const next = write(id, data);
      return id === next ? tag : setIndex(tag, field, next);
    });
    if (updated !== text) zip.file(path, updated);
  }
  return plans;
}

// Re-read the final package, not the repaired DOM. Compare by location and
// meaning so harmless table reordering never becomes a loss warning.
export async function verifyNativeProperties(zip, plans, report, parse = xml) {
  if (!plans.length) return;
  let parts;
  for (const { name, locations, path } of plans) {
    const lost = (key, property) => report("loss", name + "!" + key + " / " + property);
    try {
      parts ??= indexStyles(parse(await zip.file("xl/styles.xml").async("string")));
      const seen = new Set();
      const actual = new Map();
      visit(await zip.file(path).async("string"), locations, (tag, field, key) => {
        seen.add(key);
        const { data, flags } = locations.get(key);
        for (const flag of flags) if (!on(attr(tag, flag))) lost(key, flag);
        if (data) {
          const id = +(attr(tag, field) || 0);
          const xf = parts.xf[id];
          if (!xf) {
            lost(key, "style");
            return tag;
          }
          if (!actual.has(id)) actual.set(id, sourceProperties(parts, xf) || {});
          for (const [property, value] of Object.entries(data)) {
            const section =
              property === "quotePrefix"
                ? null
                : property === "fillTheme" ? "applyFill"
                : sides.includes(property) || sides.some(side => property === side + "Theme")
                  ? "applyBorder"
                  : ["vertical", "justifyLastLine", "relativeIndent"].includes(property)
                    ? "applyAlignment"
                    : "applyFont";
            if (
              actual.get(id)[property] !== value ||
              (section && xf.hasAttribute(section) && !flag(xf, section))
            )
              lost(key, property);
          }
        }
        return tag;
      });
      for (const key of locations.keys()) if (!seen.has(key)) lost(key, "original properties");
    } catch {
      lost("sheet", "original property verification");
    }
  }
}
