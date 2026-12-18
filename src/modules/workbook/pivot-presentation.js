// Ancestor data fields carry the standard display settings. Excel 2010
// extensions add rank and repeated labels without changing source fields.
const x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const ext = (uri, node) =>
  '<extLst><ext uri="{' + uri + '}" xmlns:x14="' + x14 + '">' + node + "</ext></extLst>";
export const repeatLabels = () =>
  ext("2946ED86-A175-432A-8AC1-64E0C546D7DE", '<x14:pivotField fillDownLabels="1"/>');
const display = {
  index: "index",
  totalPct: "percentOfTotal",
  rowPct: "percentOfRow",
  columnPct: "percentOfCol",
  difference: "difference",
  changePct: "percentDiff",
  running: "runTotal",
};
const extended = {
  rank: "rankDescending",
  rankAsc: "rankAscending",
  runningPct: "percentOfRunningTotal",
  parentRowPct: "percentOfParentRow",
  parentColumnPct: "percentOfParentCol",
};
const previous = 1048828;
export function dataPresentation(value, layout, native) {
  const { show } = value;
  if (!show || show === "normal") return "/>";
  const relative = ["difference", "changePct", "running", "runningPct", "rank", "rankAsc"].includes(show);
  const id = value.base ?? layout.rows.at(-1) ?? layout.columns.at(-1);
  const base = [...native.rows, ...native.columnsAxis].findLast((i) => native.columns[i].source === id);
  const attrs =
    (display[show] ? ' showDataAs="' + display[show] + '"' : "") +
    (relative ? ' baseField="' + base + '"' : "") +
    (["difference", "changePct"].includes(show) ? ' baseItem="' + previous + '"' : "") +
    (show.endsWith("Pct") ? ' numFmtId="10"' : "");
  return (
    attrs +
    (extended[show]
      ? ">" +
        ext("E15A36E0-9728-4E99-A89B-3F7291B0FE68", '<x14:dataField pivotShowAs="' + extended[show] + '"/>') +
        "</dataField>"
      : "/>")
  );
}
export function readPresentation(node) {
  const raw = node.getAttribute("showDataAs");
  const rank = node.getElementsByTagNameNS(x14, "dataField")[0]?.getAttribute("pivotShowAs");
  if (!rank && (!raw || raw === "normal")) return {};
  const show = Object.keys(rank ? extended : display).find((k) =>
    rank ? extended[k] === rank : display[k] === raw,
  );
  if (
    !show ||
    (["difference", "changePct"].includes(show) && Number(node.getAttribute("baseItem")) !== previous)
  )
    throw Error("Unsupported reference member");
  return {
    show,
    ...(["difference", "changePct", "running", "runningPct", "rank", "rankAsc"].includes(show)
      ? { base: Number(node.getAttribute("baseField")) }
      : {}),
  };
}
