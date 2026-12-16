import { child, children, descendants, escapeXml as esc, xml, serialize } from "./excel-xml.js";
import { chartNumericValuesForReference, chartTextValuesForReference } from "../editing/autofill.js";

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
export function refreshChartPart(sourceXml, sheetIndex) {
  const root = xml(sourceXml);
  if (root.localName !== "chartSpace") throw new Error("Invalid chart");
  let changed = false;
  for (const kind of ["num", "str"]) {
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

export function nativeChart(chart) {
  const type = chart.type || "column";
  const pie = type === "pie",
    scatter = type === "scatter",
    line = type === "line";
  const horizontal = type === "bar";
  const plot = pie ? "pieChart" : scatter ? "scatterChart" : line ? "lineChart" : "barChart";
  const grouping = ["stacked", "percentStacked"].includes(chart.grouping)
    ? chart.grouping
    : line
      ? "standard"
      : "clustered";
  const config = pie
    ? '<c:varyColors val="1"/>'
    : scatter
      ? '<c:scatterStyle val="lineMarker"/>'
      : (line ? "" : `<c:barDir val="${horizontal ? "bar" : "col"}"/>`) + `<c:grouping val="${grouping}"/>`;
  const series = chart.series
    .map((s, i) => {
      const name = s.nameRef
        ? source([s.name], s.nameRef)
        : "<c:v>" + esc(s.name || "Series " + (i + 1)) + "</c:v>";
      const y = scatter ? s.yValues || s.values : s.values;
      const labels = chart.labels || y.map((_, k) => String(k + 1));
      const cat = scatter
        ? source(
            s.xValues || labels.map((x, k) => (Number.isFinite(+x) ? +x : k + 1)),
            s.xValuesRef || (labels.every((x) => Number.isFinite(+x)) ? chart.labelsRef : null),
            true,
          )
        : source(labels, chart.labelsRef);
      const val = source(y, s.yValuesRef || s.valuesRef, true);
      const data = scatter
        ? `<c:xVal>${cat}</c:xVal><c:yVal>${val}</c:yVal>`
        : `<c:cat>${cat}</c:cat><c:val>${val}</c:val>`;
      const color = /^#[a-f\d]{6}$/i.test(s.color)
        ? '<a:solidFill><a:srgbClr val="' + s.color.slice(1) + '"/></a:solidFill>'
        : "";
      const style = color
        ? "<c:spPr>" + (line || scatter ? "<a:ln>" + color + "</a:ln>" : color) + "</c:spPr>"
        : "";
      return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx>${name}</c:tx>${style}${data}</c:ser>`;
    })
    .join("");
  const axis = (kind, id, other, pos) =>
    `<c:${kind}><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${pos}"/><c:tickLblPos val="nextTo"/><c:crossAx val="${other}"/><c:crosses val="autoZero"/></c:${kind}>`;
  const axes = pie
    ? ""
    : axis(scatter ? "valAx" : "catAx", 1, 2, horizontal ? "l" : "b") +
      axis("valAx", 2, 1, horizontal ? "b" : "l");
  const title = chart.title
    ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${esc(chart.title)}</a:t></a:r></a:p></c:rich></c:tx></c:title>`
    : "";
  const legend = chart.legend?.visible === false ? "" : '<c:legend><c:legendPos val="r"/></c:legend>';
  return `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart>${title}<c:plotArea><c:layout/><c:${plot}>${config}${series}${pie ? "" : '<c:axId val="1"/><c:axId val="2"/>'}</c:${plot}>${axes}</c:plotArea>${legend}<c:plotVisOnly val="1"/></c:chart></c:chartSpace>`;
}
