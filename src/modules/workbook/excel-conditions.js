import { x14, extensionContainer, readScale, dataBar, conditionalIcon } from "./excel-conditional-effects.js";
import { child, children, descendants, xml, serialize, add } from "./excel-xml.js";
import { parseDxfFillColor, parseDxfFontColor, excelStyleColorNodeToCss } from "./ooxml-drawings.js";
import { shiftFormulaReferences } from "../editing/autofill.js";
import { state } from "../../app-core.js";

// Keep the XML independent of ExcelJS's rule subset. Differential style ids are
// workbook-local, and get rebound after ExcelJS and filter styles are written.
export function readConditions(root, dxfs, theme) {
  const primary = children(root, "conditionalFormatting");
  const extra = descendants(child(root, "extLst"), "conditionalFormatting").filter(
    (g) => g.namespaceURI === x14 && child(g, "sqref"),
  );
  // A standard rule and an x14 extension describe a single effect. Merge
  // only the rendering model. Keep both original XML nodes for round trips.
  const binding = (type,id) => id && type + ":" + id.trim().toUpperCase();
  const ids = new Set(extra.flatMap(g => children(g, "cfRule")
    .filter(n => child(n, n.getAttribute("type")))
    .map(n => binding(n.getAttribute("type"), n.getAttribute("id")))).filter(Boolean));
  const fallback = new Map();
  return [...primary, ...extra].map((group) => {
    const extended = group.namespaceURI === x14;
    const styles = {};
    const rules = children(group, "cfRule").map((rule) => {
      const type = rule.getAttribute("type");
      const base = extended ? fallback.get(binding(type,rule.getAttribute("id"))) : null;
      const attr = name => rule.getAttribute(name) ?? base?.rule.getAttribute(name);
      const dxf = child(rule, "dxf") || dxfs[attr("dxfId")];
      if (dxf && !extended) styles[attr("dxfId")] = serialize(dxf);
      const font = child(dxf, "font");
      const css = {};
      const fill = parseDxfFillColor(dxf, theme);
      const color = parseDxfFontColor(dxf, theme);
      if (fill) css.backgroundColor = fill;
      if (color) css.color = color;
      if (child(font, "b")) css.fontWeight = child(font, "b").getAttribute("val") === "0" ? "normal" : "bold";
      if (child(font, "i")) css.fontStyle = "italic";
      let scale = child(rule, type);
      const linked = binding(type, descendants(rule, "id").find(n => n.namespaceURI === x14)?.textContent);
      if (!extended && linked) fallback.set(linked, {rule,scale});
      if (base?.scale && scale) {
        scale = scale.cloneNode(true);
        for (const a of base.scale.attributes)
          if (!a.namespaceURI && !scale.hasAttribute(a.name)) scale.setAttribute(a.name, a.value);
        if (!children(scale,"cfvo").length)
          for (const point of children(base.scale,"cfvo")) scale.appendChild(point.cloneNode(true));
        if (!child(scale,"fillColor") && !child(scale,"color") && child(base.scale,"color"))
          scale.appendChild(child(base.scale,"color").cloneNode(true));
      }
      return {
        ...readScale(scale, theme),
        fallbackOnly: extended ? !!base && !scale : !!linked && ids.has(linked),
        type: attr("type"),
        op: attr("operator"),
        priority: Number(attr("priority")) || Number.MAX_SAFE_INTEGER,
        stop: /^(true|1)$/.test(attr("stopIfTrue")),
        css,
        rank: Number(attr("rank")),
        text: attr("text"),
        bottom: attr("bottom") === "1",
        percent: attr("percent") === "1",
        above: attr("aboveAverage") !== "0",
        reverse: /^(true|1)$/.test(scale?.getAttribute("reverse")),
        hide: /^(false|0)$/.test(scale?.getAttribute("showValue")),
        formulas: children(rule, extended ? "f" : "formula").map((el) => el.textContent),
        points: children(scale, "cfvo").map((el) => ({
          type: el.getAttribute("type"),
          value: el.getAttribute("val") ?? child(el, "f")?.textContent,
          strict: el.getAttribute("gte") === "0",
        })),
        colors: children(scale, "color").map((el) => excelStyleColorNodeToCss(el, theme)),
      };
    });
    return {
      extended,
      ref: extended ? child(group, "sqref").textContent.trim() : group.getAttribute("sqref"),
      xml: serialize(group),
      styles,
      rules,
    };
  });
}

export function restoreConditions(sheet, root, styles, styleIds) {
  const groups = sheet.excelConditions || [];
  if (!groups.length) return;
  const before = children(root).find((el) =>
    /^(dataValidations|hyperlinks|printOptions|pageMargins|pageSetup|headerFooter|rowBreaks|colBreaks|customProperties|cellWatches|ignoredErrors|drawing|legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)$/.test(
      el.localName,
    ),
  );
  let dxfs = child(styles, "dxfs");
  for (const group of groups) {
    const node = xml(group.xml);
    if (node.localName !== "conditionalFormatting") throw new Error("Invalid formatting rule");
    if (group.extended) {
      child(node, "sqref").textContent = group.ref;
      extensionContainer(root).appendChild(node);
      continue;
    }
    node.setAttribute("sqref", group.ref);
    for (const rule of children(node, "cfRule")) {
      if (!rule.hasAttribute("dxfId")) continue;
      const source = group.styles[rule.getAttribute("dxfId")];
      if (!source) throw new Error("Missing conditional formatting style");
      if (!dxfs)
        dxfs = add(
          styles,
          "dxfs",
          {},
          children(styles).find((c) => /^(tableStyles|colors|extLst)$/.test(c.localName)),
        );
      if (!styleIds.has(source)) {
        styleIds.set(source, children(dxfs, "dxf").length);
        dxfs.appendChild(xml(source));
        dxfs.setAttribute("count", children(dxfs, "dxf").length);
      }
      rule.setAttribute("dxfId", styleIds.get(source));
    }
    root.insertBefore(node, before || null);
  }
}

function rangeFor(ref) {
  const cell = (addr) => {
    const match = /^\$?([A-Z]+)\$?(\d+)$/i.exec(addr);
    if (!match) return null;
    return {
      col: [...match[1].toUpperCase()].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0),
      row: +match[2],
    };
  };
  const [a, b = a] = ref.split(":").map(cell);
  return a && b ? { top: a.row, left: a.col, bottom: b.row, right: b.col } : null;
}

function inGroup(ranges, row, col) {
  return ranges.some((r) => r.top <= row && row <= r.bottom && r.left <= col && col <= r.right);
}

function interpolate(a, b, ratio) {
  const rgb = (s) => [1, 3, 5].map((i) => parseInt(s.slice(i, i + 2), 16));
  if (!a || !b) return a || b;
  const end = rgb(b);
  return (
    "#" +
    rgb(a)
      .map((n, i) =>
        Math.round(n + (end[i] - n) * ratio)
          .toString(16)
          .padStart(2, "0"),
      )
      .join("")
  );
}

function valueAt(sheet, sheetId, row, col) {
  const cell = sheet.cells[row + ":" + col];
  try {
    if (state.hf && sheetId != null)
      return state.hf.getCellValue({ sheet: sheetId, row: row - 1, col: col - 1 }) ?? cell?.raw;
  } catch {
    /* Fallback for values outside the calculation engine. */
  }
  return cell?.formula ? cell.cached : cell?.raw;
}

function threshold(point, values, calc) {
  const min = values[0],
    max = values.at(-1);
  if (point.type === "autoMin") return Math.min(min, 0);
  if (point.type === "autoMax") return Math.max(max, 0);
  if (point.type === "min") return min;
  if (point.type === "max") return max;
  if (point.type === "formula") return Number(calc(point.value));
  if (point.type === "percent") return min + ((max - min) * Number(point.value)) / 100;
  if (point.type === "percentile") {
    const pos = ((values.length - 1) * Number(point.value)) / 100,
      i = Math.floor(pos);
    return values[i] + (values[Math.ceil(pos)] - values[i]) * (pos - i);
  }
  return Number(point.value);
}

function comparison(rule, value, calc) {
  if (rule.type === "containsBlanks") return value == null || value === "";
  if (rule.type === "notContainsBlanks") return value != null && value !== "";
  if (rule.type === "containsErrors") return !!value?.type;
  if (rule.type === "notContainsErrors") return !value?.type;
  const [a, b] = rule.formulas.map(calc);
  if (a == null || a?.type || b?.type) return false;
  if (rule.type !== "cellIs") return a === true || (typeof a === "number" && a !== 0);
  const normal = (v) => (typeof v === "string" ? v.toUpperCase() : (v ?? 0));
  const v = normal(value),
    x = normal(a),
    y = normal(b);
  switch (rule.op) {
    case "equal":
      return v === x;
    case "notEqual":
      return v !== x;
    case "greaterThan":
      return v > x;
    case "lessThan":
      return v < x;
    case "greaterThanOrEqual":
      return v >= x;
    case "lessThanOrEqual":
      return v <= x;
    case "between":
      return v >= Math.min(x, y) && v <= Math.max(x, y);
    case "notBetween":
      return v < Math.min(x, y) || v > Math.max(x, y);
    default:
      return false;
  }
}

// Build per paint, never persist computed formats into ordinary cell styles.
// Only inspect populated cells for statistics, even for whole-column rules.
export function conditionalPainter(sheet, sheetId, visible) {
  if (!sheet.excelConditions?.length) return null;
  const active = [];
  for (const group of sheet.excelConditions) {
    const ranges = group.ref.split(/\s+/).map(rangeFor).filter(Boolean);
    if (
      !ranges.some(
        (r) =>
          !visible ||
          (r.left <= visible.right &&
            r.right >= visible.left &&
            r.top <= visible.bottom &&
            r.bottom >= visible.top),
      )
    )
      continue;
    let stats;
    const summary = () => {
      if (stats) return stats;
      const values = [],
        counts = new Map();
      for (const { row, col } of Object.values(sheet.cells)) {
        if (!inGroup(ranges, row, col)) continue;
        const v = valueAt(sheet, sheetId, row, col);
        if (Number.isFinite(v)) values.push(v);
        counts.set(v, (counts.get(v) || 0) + 1);
      }
      values.sort((a, b) => a - b);
      stats = { values, counts, mean: values.reduce((a, b) => a + b, 0) / values.length };
      return stats;
    };
    for (const rule of group.rules) if (!rule.fallbackOnly) active.push({ rule, ranges, summary });
  }
  if (!active.length) return null;
  active.sort((a, b) => a.rule.priority - b.rule.priority);
  return (cell, row, col) => {
    const value = valueAt(sheet, sheetId, row, col);
    const css = {},
      effects = {};
    for (const { rule, ranges, summary } of active) {
      if (!inGroup(ranges, row, col)) continue;
      const calc = (expr) => {
        if (/^-?\d+(\.\d+)?$/.test(expr)) return Number(expr);
        try {
          const raw = "=" + expr.replace(/^=/, "");
          return state.hf.calculateFormula(
            shiftFormulaReferences(raw, row - ranges[0].top, col - ranges[0].left),
            sheetId,
          );
        } catch {
          return null;
        }
      };
      const type = rule.type;
      if (type === "duplicateValues" || type === "uniqueValues") {
        if (summary().counts.get(value) > 1 !== (type === "duplicateValues")) continue;
      } else if (["top10", "aboveAverage", "dataBar", "colorScale", "iconSet"].includes(type)) {
        if (!Number.isFinite(value)) continue;
        const { values, mean } = summary();
        if (!values.length) continue;
        const cuts = rule.points.map((p) => threshold(p, values, calc));
        if (type === "top10") {
          const n = Math.min(
            values.length,
            rule.percent ? Math.ceil((values.length * rule.rank) / 100) : rule.rank,
          );
          if (rule.bottom ? value > values[n - 1] : value < values[values.length - n]) continue;
        } else if (type === "aboveAverage") {
          if (rule.above ? value <= mean : value >= mean) continue;
        } else if (type === "dataBar") {
          effects.quickAnalysisBar ??= dataBar(rule, value, cuts);
        } else if (type === "colorScale" && cuts.length >= 2) {
          const i = cuts.length > 2 && value > cuts[1] ? 1 : 0;
          const ratio = Math.max(0, Math.min(1, (value - cuts[i]) / (cuts[i + 1] - cuts[i] || 1)));
          css.backgroundColor ??= interpolate(rule.colors[i], rule.colors[i + 1], ratio);
        } else if (type === "iconSet") {
          let index = cuts
            .slice(1)
            .filter((v, i) => (rule.points[i + 1].strict ? value > v : value >= v)).length;
          if (rule.reverse) index = cuts.length - 1 - index;
          const ratio = index / (cuts.length - 1 || 1);
          effects.quickAnalysisIcon ??=
            ratio < 0.34
              ? { shape: "down", color: "#cc3737" }
              : ratio > 0.66
                ? { shape: "up", color: "#29934d" }
                : { shape: "same", color: "#efac12" };
        }
        if (rule.hide) effects.hideConditionalValue = true;
      } else if (!comparison(rule, value, calc)) continue;
      for (const [key, val] of Object.entries(rule.css)) css[key] ??= val;
      if (rule.stop) break;
    }
    return {
      ...cell,
      ...effects,
      css: { ...cell.css, ...css },
      hasFill: !!css.backgroundColor || cell.hasFill,
    };
  };
}

export function addQuickCondition(sheet, ref, type) {
  const groups = sheet.excelConditions || [];
  const rules = {
    dataBar: '<dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF5B9BD5"/></dataBar>',
    colorScale:
      '<colorScale><cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/><color rgb="FFF8696B"/><color rgb="FFFFEB84"/><color rgb="FF63BE7B"/></colorScale>',
    iconSet:
      '<iconSet iconSet="3Arrows"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet>',
    aboveAverage: "",
    duplicateValues: "",
  };
  const ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
  const priority = 1 + groups.reduce((max, g) => g.rules.reduce((n, r) => Math.max(n, r.priority), max), 0);
  const [font, fill] = type === "aboveAverage" ? ["FF006100", "FFC6EFCE"] : ["FF9C0006", "FFFFC7CE"];
  const style =
    '<dxf xmlns="' +
    ns +
    '"><font><color rgb="' +
    font +
    '"/></font><fill><patternFill><bgColor rgb="' +
    fill +
    '"/></patternFill></fill></dxf>';
  const source =
    '<worksheet xmlns="' +
    ns +
    '"><conditionalFormatting sqref="' +
    ref +
    '"><cfRule type="' +
    type +
    '" priority="' +
    priority +
    '"' +
    (rules[type] ? "" : ' dxfId="0"') +
    ">" +
    rules[type] +
    "</cfRule></conditionalFormatting></worksheet>";
  const [group] = readConditions(xml(source), [xml(style)]);
  group.quick = true;
  sheet.excelConditions = groups.filter((g) => !g.quick || g.ref !== ref).concat(group);
}

export function shiftConditionReferences(sheet, context, sheetIndex, shiftRange, shiftFormula) {
  if (!sheet.excelConditions?.length) return false;
  let changed = false;
  sheet.excelConditions = sheet.excelConditions.filter((group) => {
    if (sheetIndex === context.targetSheetIndex) {
      const moved = group.ref
        .split(/\s+/)
        .map((ref) => shiftRange(ref, context))
        .filter((ref) => ref && ref !== "#REF!")
        .join(" ");
      if (moved !== group.ref) {
        group.ref = moved;
        changed = true;
      }
      if (!moved) return false;
    }
    let dirty = false;
    for (const rule of group.rules) {
      for (const p of rule.points || [])
        if (p.type === "formula" && p.value) {
          const next = shiftFormula("=" + p.value, context, sheetIndex).slice(1);
          if (next !== p.value) dirty = true;
          p.value = next;
        }
      rule.formulas = rule.formulas.map((f) => {
        const next = shiftFormula("=" + f, context, sheetIndex).slice(1);
        if (next !== f) dirty = true;
        return next;
      });
    }
    if (dirty) {
      const node = xml(group.xml);
      children(node, "cfRule").forEach((r, i) => {
        children(r, group.extended ? "f" : "formula").forEach((f, j) => {
          f.textContent = group.rules[i].formulas[j];
        });
        descendants(r, "cfvo").forEach((item, j) => {
          const p = group.rules[i].points[j];
          if (p?.type !== "formula") return;
          if (child(item, "f")) child(item, "f").textContent = p.value;
          else item.setAttribute("val", p.value);
        });
      });
      group.xml = serialize(node);
      changed = true;
    }
    return true;
  });
  return changed;
}
