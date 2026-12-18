// The compact model omits formula:null as well as redundant caches.
// Only an explicit formula is executable. Legacy hfData is converted
// at migration time, before the compact cells reach any of these paths.
export function storedFormula(cell) {
  return typeof cell?.formula === "string" ? cell.formula : "";
}

// An Excel error cell and text containing the same characters have the
// same editor text. Only a matching typed scalar carries error semantics.
// Content writes replace both raw and cached, including literal overwrites.
export function storedScalar(cell) {
  if (cell?.cached?.error && cell.cached.error === cell.raw) return cell.cached;
  return cell?.raw;
}

// HyperFormula accepts apostrophe-escaped literals. The escape belongs
// only to the engine input, never to raw, cached, clipboard or OOXML data.
export function engineLiteral(value) {
  if (value?.error === "#NULL!" || value?.error === "#CALC!") return "=" + engineError(value.error);
  if (typeof value?.error === "string") return value.error;
  return typeof value === "string" && value !== "" ? "'" + value : value;
}

// These Excel errors do not have native HyperFormula tokens. The
// internal call is never stored in a cell or serialized as Excel source.
export function engineError(code) {
  return code === "#NULL!" ? "CWSNULLERROR()" : "CWSCALCERROR()";
}
