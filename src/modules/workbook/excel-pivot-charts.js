import { xml, child, descendants, serialize, add } from "./excel-xml.js";
const ns = "http://schemas.microsoft.com/office/drawing/2007/8/2/chart";
const flags = ["dropZoneFilter", "dropZoneCategories", "dropZoneData", "dropZoneSeries", "dropZonesVisible"];

// Reserve the final report name before either chart or table XML is written.
export async function prepareChartNames(zip, plans) {
  if (!plans?.length) return;
  const names = new Set();
  for (const f of zip.file(/^xl\/pivotTables\/pivotTable\d+\.xml$/))
    names.add(
      xml(await f.async("text"))
        .getAttribute("name")
        ?.toLowerCase(),
    );
  for (const p of plans)
    if (p.preferredName && !names.has(p.preferredName.toLowerCase())) {
      names.add(p.preferredName.toLowerCase());
      p.nativeName = p.preferredName;
    }
  let n = 0;
  for (const p of plans)
    if (!p.nativeName) {
      do {
        p.nativeName = "PivotTable" + ++n;
      } while (names.has(p.nativeName.toLowerCase()));
      names.add(p.nativeName.toLowerCase());
    }
}

export function connectChart(source, sheet, chart, plans) {
  if (!chart?.pivotId) return source;
  const t = sheet.tables?.find((t) => t.pivotSource && t.id === chart.pivotId);
  if (!t) return source;
  const plan = plans?.find((p) => p.destination === sheet.name && p.tableId === t.id);
  const name = plan?.nativeName || (!t.pivotLayout && t.pivotNative ? t.name : null);
  if (!name) return source;
  const book = plan?.workbookName;
  const prefix = book && /^[^\[\]\\/]+\.xls[mx]$/i.test(book) ? book : "0";
  const refName = "[" + prefix + "]" + sheet.name + "!" + name;
  const root = xml(source);
  const original = child(root, "pivotSource");
  if (original) {
    const ref = child(original, "name");
    if (!ref || ref.textContent.replace(/^\[.*?\]/, "") === sheet.name + "!" + name) return source;
    ref.textContent = refName;
    return serialize(root);
  }
  const binding = add(root, "c:pivotSource", {}, child(root, "chart"));
  add(binding, "c:name").textContent = refName;
  add(binding, "c:fmtId", { val: plan ? (plan.chartCount = (plan.chartCount || 0) + 1) : 1 });
  const ext = add(child(root, "extLst") || add(root, "c:extLst"), "c:ext", {
    uri: "{781A3756-C4B2-4CAC-9D66-4F8BD8637D16}",
  });
  const opts = ext.appendChild(root.ownerDocument.createElementNS(ns, "c14:pivotOptions"));
  for (const k of flags) add(opts, "c14:" + k, { val: chart.pivotButtons?.[k] === false ? 0 : 1 });
  return serialize(root);
}

// Excel can strip a custom worksheet extension when saving. Rebind by the
// native chart source, independent of the drawing order and workbook name.
export function readPivotCharts(sheet) {
  for (const original of sheet.excelAnchors || []) {
    if (!original.chartXml) continue;
    const root = xml(original.chartXml);
    const source = child(child(root, "pivotSource"), "name")?.textContent;
    if (!source) continue;
    const local = source.replace(/^\[.*?\]/, "");
    const table = sheet.tables?.find((t) => t.pivotNative && local === sheet.name + "!" + t.name);
    if (!table) continue;
    const options = descendants(root, "pivotOptions")[0];
    for (const m of original.members) {
      const chart = sheet.images.find((i) => i.id === m.id)?.chart;
      if (!chart) continue;
      chart.pivotId = table.id;
      if (options)
        chart.pivotButtons = Object.fromEntries(
          flags.map((k) => [k, ["1", "true"].includes(child(options, k)?.getAttribute("val"))]),
        );
    }
  }
}
