import { verifyNoteShapes } from "./excel-note-shapes.js";
import { child, children, descendants, typesOf, xml } from "./excel-xml.js";
import { documentProperties } from "./excel-document-properties.js";
import { verifyMargins } from "./excel-margin-images.js";
import { internalTarget, printRanges, sparkSource } from "./object-references.js";
import { addressOf } from "./excel-cell-objects.js";
import { splitFormulaReferenceList } from "./import-model.js";

export const areaName = "_xlnm.Print_Area",
  titleName = "_xlnm.Print_Titles";
export function layoutNames(sheet, column) {
  const prefix = "'" + sheet.name.replaceAll("'", "''") + "'!";
  const { rows, cols } = sheet.pageLayout?.printTitles || {};
  const refs = printRanges(sheet.pageLayout?.printArea).map((r) => {
    if (r.fullColumn) return prefix + "$" + column(r.left) + ":$" + column(r.right);
    if (r.fullRow) return prefix + "$" + r.top + ":$" + r.bottom;
    return prefix + "$" + column(r.left) + "$" + r.top + ":$" + column(r.right) + "$" + r.bottom;
  });
  const titles = [];
  if (cols) titles.push(prefix + "$" + column(cols.left) + ":$" + column(cols.right));
  if (rows) titles.push(prefix + "$" + rows.top + ":$" + rows.bottom);
  return { [areaName]: refs.join(","), [titleName]: titles.join(",") };
}

function binding(ref, owner) {
  const index = ref.lastIndexOf("!");
  const tab = index < 0 ? owner : ref.slice(0, index).replace(/^'|'$/g, "").replaceAll("''", "'");
  const range = ref
    .slice(index + 1)
    .replace(/\$/g, "")
    .toUpperCase()
    .replace(/^([A-Z]+\d+):\1$/, "$1");
  return [tab.toLowerCase(), range];
}

function checkNames(sheet, index, names, column, loss) {
  for (const [key, expected] of Object.entries(layoutNames(sheet, column))) {
    const actual = names.filter(
      (n) => n.getAttribute("name") === key && n.getAttribute("localSheetId") === String(index),
    );
    const normalize = (text) => {
      const ranges = splitFormulaReferenceList(text).map((ref) => binding(ref, sheet.name));
      return JSON.stringify(key === titleName ? ranges.sort() : ranges);
    };
    if (!expected && !actual.length) continue;
    // Keep unsupported original expressions opaque instead of substituting a range.
    if (
      !expected &&
      actual.length === 1 &&
      sheet.excelPrint?.names?.some((source) => {
        const n = xml(source);
        return n.getAttribute("name") === key && n.textContent === actual[0].textContent;
      })
    )
      continue;
    if (actual.length !== 1 || normalize(expected) !== normalize(actual[0].textContent)) loss(key);
  }
}

function checkSheetObjects(root, sheet, cells, sheets, loss) {
  for (const [tag, axis] of [
    ["rowBreaks", "rows"],
    ["colBreaks", "cols"],
  ]) {
    const expected = sheet.pageLayout?.pageBreaks?.[axis] || [];
    const actual = children(child(root, tag), "brk")
      .filter((n) => /^(true|1)$/.test(n.getAttribute("man")))
      .map((n) => Number(n.getAttribute("id")) + 1);
    const normalized = (list) => JSON.stringify([...new Set(list)].sort((a, b) => a - b));
    if (normalized(actual) !== normalized(expected)) loss(tag);
  }
  const links = new Map(
    children(child(root, "hyperlinks"), "hyperlink").map((n) => [
      n.getAttribute("ref"),
      n.getAttribute("location"),
    ]),
  );
  const sparks = new Map(
    descendants(root, "sparkline").map((n) => [child(n, "sqref")?.textContent, child(n, "f")?.textContent]),
  );
  function compare(ref, kind, expected, actual) {
    const target = binding(expected, sheet.name);
    if (
      !actual ||
      expected.includes("#REF!") ||
      (expected.includes("!") && !expected.includes("[") && !sheets.has(target[0])) ||
      JSON.stringify(target) !== JSON.stringify(binding(actual, sheet.name))
    )
      loss(ref + " / " + kind + " / " + expected);
  }
  for (const cell of cells) {
    const to = internalTarget(cell.hyperlink);
    if (to) compare(addressOf(cell), "hyperlink", to, links.get(addressOf(cell)));
    if (cell.sparkline?.sourceRange)
      compare(addressOf(cell), "sparkline", sparkSource(sheet, cell.sparkline), sparks.get(addressOf(cell)));
  }
  if (sheet.excelPrint?.pictures) {
    const hf = child(root, "headerFooter");
    for (const key of ["oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter"]) {
      const section = sheet.headerFooter?.[key];
      const actual = child(hf, key)?.textContent || "";
      const active = new Set();
      let position = "center";
      for (const [token] of actual.matchAll(/&(?:&|"[^"]*"|[LCRG])/g)) {
        if (token === "&G") active.add(position);
        else if (/^&[LCR]$/.test(token)) position = { L: "left", C: "center", R: "right" }[token[1]];
      }
      for (const pos of ["left", "center", "right"])
        if (active.has(pos) !== /&G/.test(section?.[pos] || "")) loss(key + " / " + pos);
    }
  }
}

// Inspect the final package, after every writer. Compare anchors and targets,
// not just counts: moving a link to a different record is also data loss.
export async function verifyObjects(zip, model, report, column) {
  await documentProperties(zip, model, report, true);
  const names = children(
    child(xml(await zip.file("xl/workbook.xml").async("text")), "definedNames"),
    "definedName",
  );
  const sheets = new Set(model.sheets.map((s) => s.name.toLowerCase()));
  const mime = typesOf(xml(await zip.file("[Content_Types].xml").async("text")));
  for (const [index, sheet] of model.sheets.entries()) {
    const loss = (detail) => report("loss", sheet.name + " / " + detail);
    try {
      if (sheet.excelPrint?.invalidArea) loss(areaName);
      checkNames(sheet, index, names, column, loss);
      const cells = Object.values(sheet.cells).filter((c) => c?.sparkline || c?.hyperlink);
      const breaks = sheet.pageLayout?.pageBreaks;
      if (
        !cells.length &&
        !breaks?.rows?.length &&
        !breaks?.cols?.length &&
        !sheet.excelPrint?.pictures &&
        !sheet.excelPrint?.missingPictures &&
        !sheet.excelLegacy &&
        !sheet.excelPrint?.rowBreaks &&
        !sheet.excelPrint?.colBreaks
      )
        continue;
      const path = "xl/worksheets/sheet" + (index + 1) + ".xml";
      const text = await zip.file(path).async("text");
      const root = xml(text.replace(/<sheetData\b[^>]*>[\s\S]*?<\/sheetData>/, ""));
      checkSheetObjects(root, sheet, cells, sheets, loss);
      if (sheet.excelLegacy) await verifyNoteShapes(zip, sheet, path, root, loss);
      await verifyMargins(zip, sheet, path, root, mime, loss);
    } catch {
      loss("worksheet objects");
    }
  }
}
