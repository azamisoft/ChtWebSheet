import { child, children, descendants, escapeXml as esc, xml, serialize } from "./excel-xml.js";
import {
  chartLevelsForReference,
  chartNumericValuesForReference,
  chartTextValuesForReference,
} from "../editing/autofill.js";

function points(values, numeric) {
  return (
    '<c:ptCount val="' +
    values.length +
    '"/>' +
    values
      .map((v, i) =>
        v == null || (numeric && !Number.isFinite(Number(v)))
          ? ""
          : '<c:pt idx="' + i + '"><c:v>' + esc(numeric ? Number(v) : v) + "</c:v></c:pt>",
      )
      .join("")
  );
}

function source(values, formula, numeric = false) {
  const kind = numeric ? "num" : "str";
  const body = (numeric ? "<c:formatCode>General</c:formatCode>" : "") + points(values, numeric);
  if (!formula) return `<c:${kind}Lit>${body}</c:${kind}Lit>`;
  return `<c:${kind}Ref><c:f>${esc(formula.replace(/^=/, ""))}</c:f><c:${kind}Cache>${body}</c:${kind}Cache></c:${kind}Ref>`;
}

// Preserve original chart layout, axes, series styling and extensions. Only update
// individual references whose current values differ from the stored point cache.
export function chartBindings(chart) {
  if (!chart) return null;
  return [
    chart.labelsRef,
    chart.titleRef,
    ...(chart.series || []).flatMap((s) => [s.nameRef, s.valuesRef, s.xValuesRef, s.yValuesRef]),
    // Preserve the positions of legacy bindings in standalone workbooks.
    ...(chart.series || []).map(s => s.bubbleSizesRef),
    ...(chart.series || []).flatMap(s => (s.errorBars || []).flatMap(b => [b.plusRef, b.minusRef])),
  ];
}

export function refreshChartPart(sourceXml, sheetIndex, bindings, chart) {
  const root = xml(sourceXml);
  if (root.localName !== "chartSpace") throw new Error("Invalid chart");
  let changed = false;
  const next = chartBindings(chart);
  if (bindings && next) {
    const replacements = new Map();
    bindings.forEach((old, i) => {
      if (old && next[i] && old !== next[i]) replacements.set(old, next[i]);
    });
    for (const f of descendants(root, "f")) {
      const value = replacements.get(f.textContent);
      if (value) {
        f.textContent = value;
        changed = true;
      }
    }
  }
  for (const kind of ["num", "str"]) {
    for (const dim of descendants(root, kind + "Dim")) {
      const formula = child(dim, "f")?.textContent,
        levels = children(dim, "lvl");
      if (!formula || !levels.length || (kind === "num" && levels.length !== 1)) continue;
      const rows =
        kind === "num"
          ? [chartNumericValuesForReference(formula, sheetIndex)]
          : chartLevelsForReference(formula, sheetIndex, levels.length);
      for (const [index, level] of levels.entries()) {
        const values = rows?.[index];
        if (!values?.length) continue;
        const pts = children(level, "pt");
        const old = new Map(pts.map((p) => [+p.getAttribute("idx"), p.textContent]));
        if (
          +level.getAttribute("ptCount") === values.length &&
          values.every((v, i) => String(v ?? "") === String(old.get(i) ?? ""))
        )
          continue;
        changed = true;
        level.setAttribute("ptCount", String(values.length));
        pts.forEach((p) => p.remove());
        values.forEach((v, i) => {
          if (v == null) return;
          const p = level.ownerDocument.createElementNS(level.namespaceURI, "cx:pt");
          p.setAttribute("idx", String(i));
          p.textContent = String(v);
          level.insertBefore(p, child(level, "extLst") || null);
        });
      }
    }
    for (const ref of descendants(root, kind + "Ref")) {
      const formula = child(ref, "f")?.textContent;
      const cache = child(ref, kind + "Cache");
      if (!cache || !formula) continue;
      const values =
        kind === "num"
          ? chartNumericValuesForReference(formula, sheetIndex)
          : chartTextValuesForReference(formula, sheetIndex);
      if (!values?.length) continue;
      const previous = new Map(
        children(cache, "pt").map((pt) => [+pt.getAttribute("idx"), child(pt, "v")?.textContent]),
      );
      if (
        Number(child(cache, "ptCount")?.getAttribute("val")) === values.length &&
        values.every((v, i) => String(v ?? "") === String(previous.get(i) ?? ""))
      )
        continue;
      changed = true;
      const old = children(cache, "pt");
      const count = child(cache, "ptCount");
      count?.setAttribute("val", values.length);
      const before = child(cache, "extLst") || null;
      for (const pt of old) pt.remove();
      values.forEach((value, i) => {
        if (value == null || (kind === "num" && !Number.isFinite(value))) return;
        const pt = cache.ownerDocument.createElementNS(cache.namespaceURI, "pt");
        pt.setAttribute("idx", i);
        const v = cache.ownerDocument.createElementNS(cache.namespaceURI, "v");
        v.textContent = String(value);
        pt.appendChild(v);
        cache.insertBefore(pt, before);
      });
    }
  }
  return changed ? serialize(root) : sourceXml;
}

// Share the standard series writer and keep one axis pair per scale.
function combinationChart(chart) {
  const groups = new Map(),
    axes = new Map();
  let result, area;
  chart.series.forEach((s, i) => {
    const type = s.plotType || (i ? "line" : "column"),
      secondary = s.secondary ?? i > 0;
    const config = {
      ...chart,
      type,
      grouping: s.grouping || chart.grouping,
      axes: { ...chart.axes, value: secondary ? chart.axes?.secondary : chart.axes?.value },
    };
    const part = xml(nativeChart({ ...config, series: [s] }));
    const plot = descendants(part, "plotArea")[0];
    const node = children(plot).find((n) => n.localName.endsWith("Chart"));
    const key = type + secondary + config.grouping;
    if (!result) {
      result = part;
      area = plot;
      children(area)
        .filter((n) => n.localName !== "layout")
        .forEach((n) => n.remove());
    }
    const series = child(node, "ser");
    for (const tag of ["idx", "order"]) child(series, tag).setAttribute("val", String(i));
    if (groups.has(key)) {
      const group = groups.get(key);
      group.insertBefore(series, child(group, "axId") || null);
      return;
    }
    groups.set(key, node);
    if (secondary)
      children(node, "axId").forEach((id) => id.setAttribute("val", String(+id.getAttribute("val") + 2)));
    if (axes.has(secondary)) return;
    // Generate the axes independently of the series node moved into the plot.
    const pair = descendants(xml(nativeChart({ ...config, series: [] })), "plotArea")[0];
    const list = children(pair).filter((n) => /Ax$/.test(n.localName));
    if (secondary)
      list.forEach((axis, j) => {
        for (const tag of ["axId", "crossAx"]) {
          const id = child(axis, tag);
          id.setAttribute("val", String(+id.getAttribute("val") + 2));
        }
        child(axis, "axPos").setAttribute("val", j ? "r" : "t");
        if (!j) child(axis, "delete").setAttribute("val", "1");
        child(axis, "crosses").setAttribute("val", "max");
      });
    axes.set(secondary, list);
  });
  for (const node of groups.values()) area.appendChild(node);
  for (const pair of axes.values()) for (const axis of pair) area.appendChild(axis);
  return serialize(result);
}

export function nativeChart(chart) {
  if (chart.type === "combo") return combinationChart(chart);
  const type = chart.type || "column";
  const pie = type === "pie" || type === "doughnut",
    scatter = type === "scatter" || type === "bubble",
    area = type === "area",
    line = type === "line";
  const horizontal = type === "bar";
  const plot = ["radar","doughnut","bubble","stock"].includes(type) ? type + "Chart" : pie
    ? "pieChart"
    : scatter
      ? "scatterChart"
      : line
        ? "lineChart"
        : area
          ? "areaChart"
          : "barChart";
  const grouping = ["stacked", "percentStacked"].includes(chart.grouping)
    ? chart.grouping
    : line || area
      ? "standard"
      : "clustered";
  const config = type === "stock" || type === "bubble" ? "" :
    type === "radar" ? '<c:radarStyle val="'+(["marker","filled"].includes(chart.radarStyle)?chart.radarStyle:"standard")+'"/>' : pie
    ? '<c:varyColors val="1"/>'
    : scatter
      ? '<c:scatterStyle val="lineMarker"/>'
      : (line || area ? "" : `<c:barDir val="${horizontal ? "bar" : "col"}"/>`) +
        `<c:grouping val="${grouping}"/>`;
  const series = chart.series
    .map((s, i) => {
      const name = s.nameRef
        ? source([s.name], s.nameRef)
        : "<c:v>" + esc(s.name || "Series " + (i + 1)) + "</c:v>";
      const y = scatter ? s.yValues || s.values : s.values;
      const labels = chart.labels || y.map((_, k) => String(k + 1));
      const cat = scatter
        ? source(
            s.xValues || (type === "bubble" ? s.values : null) || labels.map((x, k) => (Number.isFinite(+x) ? +x : k + 1)),
            s.xValuesRef || (type === "bubble" ? s.valuesRef : null) || (labels.every((x) => Number.isFinite(+x)) ? chart.labelsRef : null),
            true,
          )
        : source(labels, chart.labelsRef);
      const val = source(y, s.yValuesRef || s.valuesRef, true);
      const sizes = type === "bubble" ? "<c:bubbleSize>"+source(s.bubbleSizes || [],s.bubbleSizesRef,true)+"</c:bubbleSize>" : "";
      const data = scatter
        ? `<c:xVal>${cat}</c:xVal><c:yVal>${val}</c:yVal>`
        : `<c:cat>${cat}</c:cat><c:val>${val}</c:val>`;
      const color = /^#[a-f\d]{6}$/i.test(s.color)
        ? '<a:solidFill><a:srgbClr val="' + s.color.slice(1) + '"/></a:solidFill>'
        : "";
      const style = color
        ? "<c:spPr>" + (line || scatter ? "<a:ln>" + color + "</a:ln>" : color) + "</c:spPr>"
        : "";
      return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx>${name}</c:tx>${style}${data}${sizes}</c:ser>`;
    })
    .join("");
  function scaling(axis = {}) {
    const limits = ["logBase", "orientation", "max", "min"].map((key) => {
      if (key === "orientation")
        return '<c:orientation val="' + (axis.reversed ? "maxMin" : "minMax") + '"/>';
      return Number.isFinite(axis[key]) ? "<c:" + key + ' val="' + axis[key] + '"/>' : "";
    });
    return "<c:scaling>" + limits.join("") + "</c:scaling>";
  }
  const axis = (kind, id, other, pos) =>
    `<c:${kind}><c:axId val="${id}"/>${scaling(id === 2 ? chart.axes?.value : chart.axes?.category)}<c:delete val="0"/><c:axPos val="${pos}"/><c:tickLblPos val="nextTo"/><c:crossAx val="${other}"/><c:crosses val="autoZero"/></c:${kind}>`;
  const axes = pie
    ? ""
    : axis(scatter ? "valAx" : "catAx", 1, 2, horizontal ? "l" : "b") +
      axis("valAx", 2, 1, horizontal ? "b" : "l");
  const title = chart.title
    ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${esc(chart.title)}</a:t></a:r></a:p></c:rich></c:tx></c:title>`
    : "";
  const legend = chart.legend?.visible === false ? "" : '<c:legend><c:legendPos val="r"/></c:legend>';
  const options = type === "doughnut" ? '<c:firstSliceAng val="'+Math.min(360,Math.max(0,Math.round(chart.firstSliceAng)||0))+'"/><c:holeSize val="'+Math.min(90,Math.max(10,Math.round(chart.holeSize)||50))+'"/>' :
    type === "stock" ? '<c:hiLowLines/>' + (chart.series.length === 4 ? '<c:upDownBars><c:gapWidth val="150"/><c:upBars/><c:downBars/></c:upDownBars>' : "") : "";
  return `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart>${title}<c:plotArea><c:layout/><c:${plot}>${config}${series}${options}${pie ? "" : '<c:axId val="1"/><c:axId val="2"/>'}</c:${plot}>${axes}</c:plotArea>${legend}<c:plotVisOnly val="1"/>${["gap", "span", "zero"].includes(chart.blankMode) ? '<c:dispBlanksAs val="' + chart.blankMode + '"/>' : ""}</c:chart></c:chartSpace>`;
}
