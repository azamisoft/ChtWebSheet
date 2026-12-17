// The compact model omits formula:null as well as redundant caches.
// Only an explicit formula is executable. Legacy hfData is converted
// at migration time, before the compact cells reach any of these paths.
export function storedFormula(cell) {
  return typeof cell?.formula === "string" ? cell.formula : "";
}

// HyperFormula accepts apostrophe-escaped literals. The escape belongs
// only to the engine input, never to raw, cached, clipboard or OOXML data.
export function engineLiteral(value) {
  return typeof value === "string" && value !== "" ? "'" + value : value;
}
