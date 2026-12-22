import { hostCalls } from "../formula/function-spelling.js";
import { boundService } from "../formula/excel-data-functions.js";
import { xml, descendants } from "./excel-xml.js";

const runs = new WeakMap();
export function recordMacro(model, macro, context) {
  if (!model || !macro) return;
  const history = runs.get(model) || new Map();
  history.set(macro.name, {
    name: macro.name,
    at: new Date().toISOString(),
    status: !context
      ? "skipped"
      : context.rolledBack
        ? "rolledBack"
        : context.unsupported?.length
          ? "failed"
          : "executed",
    writes: context?.writeCount || 0,
    issues: context?.unsupported?.length || 0,
  });
  runs.set(model, history);
}
export function macroRecords(model) {
  return [...(runs.get(model)?.values() || [])];
}

export async function readHostState(zip, model) {
  for (const sheet of model.sheets) {
    for (const cell of Object.values(sheet.cells)) {
      if (!cell.formula) continue;
      const names = hostCalls(cell.formula);
      if (names.length) cell.hostFormula = { names, formula: cell.formula, value: cell.cached };
    }
  }
  const connections = await zip.file("xl/connections.xml")?.async("text");
  const records = [];
  if (connections) {
    for (const item of descendants(xml(connections), "connection")) {
      // Connection strings and commands can contain credentials. Only list
      // display names, ids and connector kinds in the capability dialog.
      const provider = Array.from(item.children).find((n) => n.localName.endsWith("Pr"))?.localName;
      records.push({
        name: item.getAttribute("name") || item.getAttribute("id"),
        provider: provider || "Excel",
      });
    }
  }
  const caches = [];
  for (const f of zip.file(/^xl\/pivotCache\/pivotCacheDefinition\d*\.xml$/i)) {
    const root = xml(await f.async("text"));
    const src = descendants(root, "cacheSource")[0];
    if (src?.getAttribute("type") !== "external") continue;
    const serial = Number(root.getAttribute("refreshedDate"));
    const date =
      serial > 0 && serial < 2958466 ? new Date((serial - 25569) * 86400000).toISOString().slice(0, 19) : "";
    caches.push({
      name: f.name.split("/").pop(),
      date: root.getAttribute("refreshedDateIso") || date,
      rows: root.getAttribute("recordCount"),
      connection: src.getAttribute("connectionId"),
    });
  }
  if (records.length || caches.length) model.hostState = { connections: records, caches };
}
export function offlineFormula(cell, model) {
  const source = cell?.hostFormula;
  if (!source || source.formula !== cell.formula || !Array.isArray(source.names)) return;
  if (source.names.some((name) => !boundService(name, model))) return source;
}
