import JSZip from "jszip";
import { exportUnits, coverageOf, unitsToMarkdown } from "./units.js";
import { ragMessage } from "./messages.js";

export function ragBaseName(value = "workbook") {
  return String(value).split(/[\\/]/).at(-1).replace(/(?:\.rag\.zip|\.units\.(?:jsonl|md)|\.(?:html?|xlsx?|xlsm|zip))$/i, "")
    .replace(/[<>:"/\\|?*\u0000-\u001f]/g, "_").replace(/^[.\s]+|[.\s]+$/g, "").slice(0, 120) || "workbook";
}

// Pure model -> files, also used by the worker and future CLI / batch callers.
// Never edits the source workbook or changes its current save target.
export function createRagExport(model, options = {}) {
  const name = ragBaseName(options.baseName || model.sourceName);
  const { units, report } = exportUnits(model, { ...options, doc: name });
  const coverage = coverageOf(model, units, options);
  const summary = {
    units: units.length,
    struck: report.sheets.reduce((n, sheet) => n + sheet.struck, 0),
    lines: report.sheets.reduce((n, sheet) => n + sheet.looseLines, 0),
    images: units.reduce((n, unit) => n + (unit.meta.needs_vision ? 1 : 0) + (unit.meta.unread_pictures || 0), 0),
    cells: coverage.reduce((n, sheet) => n + sheet.missing.length, 0),
    regions: report.sheets.reduce((n, sheet) => n + (sheet.uncertainRegions || 0), 0),
  };
  // Keep unresolved line ids and sheet names with the document unit so omissions are
  // visible to both a human reader and a downstream retrieval pipeline.
  const diagnostics = report.sheets.filter((sheet) => sheet.looseLines).map((sheet) => ({ sheet: sheet.sheet, objects: sheet.looseLineIds }));
  let markdown = unitsToMarkdown(units);
  const uncertain = report.sheets.flatMap((sheet) => (sheet.recognition || []).filter((r) => r.status === "uncertain").map((r) => ({ sheet: sheet.sheet, ...r })));
  if (uncertain.length && units[0]) {
    units[0].meta.uncertain_regions = uncertain;
    markdown += `\n---\n\n${ragMessage(options.language, "uncertain")}\n\n${uncertain.map((r) => `- ${r.sheet}: R${r.range.top}C${r.range.left}–R${r.range.bottom}C${r.range.right}`).join("\n")}\n`;
  }
  if (diagnostics.length) {
    units[0].meta.unresolved_lines = diagnostics;
    markdown += `\n---\n\n${ragMessage(options.language, "unresolved")}\n\n${diagnostics.map((item) => `- ${item.sheet}: ${item.objects.join(", ")}`).join("\n")}\n`;
  }
  return { name, report, coverage, summary, files: [
    { name: `${name}.units.jsonl`, content: units.map((unit) => JSON.stringify(unit)).join("\n") + "\n" },
    { name: `${name}.units.md`, content: markdown },
  ] };
}

// One or many workbooks use the same archive builder. In batch mode names are
// made unique; callers may feed an async iterable rather than load all books.
export async function createRagArchive(inputs, options = {}) {
  const zip = new JSZip(), reports = [], names = new Set();
  for await (const input of inputs) {
    options.signal?.throwIfAborted();
    const base = ragBaseName(input.baseName || input.model.sourceName);
    let name = base, suffix = 2;
    while (names.has(name.toLowerCase())) name = `${base} (${suffix++})`;
    names.add(name.toLowerCase());
    const result = createRagExport(input.model, { ...options, ...input.options, baseName: name });
    for (const file of result.files) zip.file(file.name, file.content);
    reports.push({ name, summary: result.summary, report: result.report, coverage: result.coverage });
    options.onProgress?.({ completed: reports.length });
  }
  options.signal?.throwIfAborted();
  const buffer = await zip.generateAsync({ type: "arraybuffer", compression: "DEFLATE" });
  return { buffer, reports };
}
