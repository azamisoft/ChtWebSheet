import { add, child, children } from "./excel-xml.js";

const uri = "{6C43A23C-2C28-4EE5-987C-250F07943A36}";
const namespace = "urn:chtec:cws:row-visibility:1";

// A row excluded by a filter may also have been hidden manually or by an
// outline. Excel's one hidden bit cannot distinguish these combinations.
export function overlappingHiddenRows(sheet) {
  const rows = [];
  for (const [i, row] of sheet.rows.entries()) {
    if (!row?.hidden || !row.filterHidden) continue;
    if (row.manualHidden || row.outlineLevel) rows.push([i + 1, !!row.manualHidden, !!row.outlineHidden]);
  }
  return rows;
}
export function writeHiddenRows(root, rows) {
  if (!rows.length) return;
  const ext = add(child(root, "extLst") || add(root, "extLst"), "ext", { uri });
  const node = root.ownerDocument.createElementNS(namespace, "cws:hiddenRows");
  node.textContent = JSON.stringify(rows);
  ext.appendChild(node);
}
export function readHiddenRows(root, sheet) {
  const ext = children(child(root, "extLst"), "ext").find((n) => n.getAttribute("uri") === uri);
  const node = child(ext, "hiddenRows");
  if (node?.namespaceURI !== namespace) return;
  let rows;
  try {
    rows = JSON.parse(node.textContent);
  } catch {
    return;
  }
  if (!Array.isArray(rows)) return;
  for (const entry of rows) {
    if (!Array.isArray(entry)) continue;
    const [index, manual, outline] = entry;
    if (!Number.isSafeInteger(index) || typeof manual !== "boolean" || typeof outline !== "boolean") continue;
    const row = sheet.rows[index - 1];
    if (!row?.hidden) continue;
    row.manualHidden = manual;
    row.outlineHidden = outline && !!row.outlineLevel;
    row.filterHidden = true;
  }
}
