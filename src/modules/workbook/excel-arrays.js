import { matrixFormula, scalarArrayFormula } from "../formula/array-context.js";
import { hasArrayResults } from "../formula/excel-arrays.js";
import { relationships, relation, relsPath, contentType, serialize } from "./excel-xml.js";

// Excel distinguishes dynamic array masters from legacy CSE arrays through
// the cell metadata index. All of our dynamic masters share a single record.
export async function markDynamicArrays(zip, model, types, arrayFormula) {
  let any = false;
  for (let i = 0; i < model.sheets.length; i++) {
    const sheet = model.sheets[i];
    if (!hasArrayResults(sheet) && !Object.values(sheet.cells || {}).some(
      cell => cell?.formula && ((arrayFormula?.(cell.formula, i) ?? scalarArrayFormula(cell.formula)) || matrixFormula(cell.formula))
    )) continue;
    const path = "xl/worksheets/sheet" + (i + 1) + ".xml";
    const source = await zip.file(path).async("text");
    if (!source.includes('t="array"')) continue;
    const marked = source.replace(/<c\b([^>]*[^/])>(<f\b[^>]*\bt="array"[^>]*>)/g, (_, attr, formula) => {
      any = true;
      return "<c" + attr + ' cm="1">' + formula;
    });
    zip.file(path, marked);
  }
  if (!any) return;
  const book = "xl/workbook.xml";
  const rels = await relationships(zip, book);
  relation(rels, "sheetMetadata", "metadata.xml");
  zip.file(relsPath(book), serialize(rels));
  contentType(
    types,
    "xl/metadata.xml",
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml",
  );
  zip.file(
    "xl/metadata.xml",
    '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">' +
      '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>' +
      '<futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>' +
      '<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>',
  );
}
