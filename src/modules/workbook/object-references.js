// Bound references follow the same token mapper as formulas. Keep labels,
// external URIs, defined names and textual lookalikes out of the mapper.
const address = /^(?:(?:'(?:[^']|'')+'|[^'!:[\]]+)!)?\$?[a-z]{1,3}\$?\d+(?::\$?[a-z]{1,3}\$?\d+)?$/i;
export function internalTarget(link) {
  if (typeof link !== "string" || !link.startsWith("#")) return "";
  try {
    return decodeURIComponent(link.slice(1));
  } catch {
    return link.slice(1);
  }
}

export function mapObjectReferences(object, rewrite, touch) {
  const target = internalTarget(object.hyperlink);
  const map = (ref) => rewrite("=" + ref).replace(/^=/, "");
  if (target && address.test(target)) {
    const next = map(target);
    if (next !== target) {
      touch();
      if (object.excelLink?.target === object.hyperlink)
        object.excelLink = { ...object.excelLink, target: "#" + next };
      object.hyperlink = "#" + next;
    }
  }
  const line = object.sparkline;
  const source = line?.excelSource || line?.sourceRange;
  if (!source) return;
  const next = map(source);
  if (next === source) return;
  touch();
  const range = next.includes("#REF!") ? "#REF!" : next.slice(next.lastIndexOf("!") + 1);
  object.sparkline = { ...line, excelSource: next, sourceRange: range };
}

export function sparkSource(sheet, line) {
  if (line.excelSource?.includes("#REF!")) return line.excelSource;
  if (line.excelSource?.includes("!")) return line.excelSource;
  return "'" + sheet.name.replaceAll("'", "''") + "'!" + line.sourceRange;
}

// range remains the primary selection for existing single-area commands.
export function printRanges(area) {
  return area?.range ? [area.range, ...(area.additional || [])] : [];
}
export function printArea(ranges, label) {
  if (!ranges.length) return null;
  const [range, ...additional] = ranges.map((r) => ({ ...r }));
  return { range, ...(additional.length && { additional }), label: ranges.map((r) => label(r)).join(",") };
}

export function shiftPrintLayout(layout, context, shift, shiftIndex, label) {
  if (!layout || context.band || context.move) return;
  const { start, amount, action, axis } = context;
  const key = axis === "row" ? "rows" : "cols";
  const move = (r) => ((axis === "row" ? r.fullColumn : r.fullRow) ? r : shift(r, start, amount, action));
  if (layout.printArea)
    layout.printArea = printArea(printRanges(layout.printArea).map(move).filter(Boolean), label);
  if (layout.printTitles?.[key]) {
    const title = move(layout.printTitles[key]);
    if (title) title.label = label(title);
    layout.printTitles[key] = title;
  }
  // The model stores the first index on the following page (OOXML id + 1).
  if (layout.pageBreaks?.[key])
    layout.pageBreaks[key] = layout.pageBreaks[key]
      .map((i) => shiftIndex(i, start, amount, action))
      .filter((i) => i > 1);
}
