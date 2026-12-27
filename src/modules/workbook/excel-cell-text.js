// ST_Xstring is a second encoding layer inside a cell's XML text. Never
// apply it to a formula, a URL, or the text entered into the editor.
const escapeToken = /_x([0-9A-Fa-f]{4})_/g;

export function decodeCellText(text) {
  // A literal _x000D_ arrives as _x005F_x000D_. Decode only once, and
  // independently for every <t> so adjacent runs cannot create an escape.
  return text.replace(escapeToken, (_, hex) => String.fromCharCode(parseInt(hex, 16)));
}

export function encodeCellText(text) {
  // ExcelJS removes invalid XML characters and DEL. XML itself normalizes
  // CR/CRLF on read. Preserve tabs and line feeds as ordinary character data.
  // An underscore may both end and start a token. A control character also
  // becomes a leading underscore, so "_x005F" + CR needs protection too.
  return text.replace(
    /_(?=x[0-9A-Fa-f]{4}[_\x00-\x08\x0b-\x1f\x7f\ufffe\uffff])|[\x00-\x08\x0b-\x1f\x7f\ufffe\uffff]/g,
    (ch) => "_x" + ch.charCodeAt(0).toString(16).toUpperCase().padStart(4, "0") + "_",
  );
}

// ExcelJS decodes shared strings itself, but only with uppercase hex.
// Canonicalize actual escapes on the reader copy, leaving protected text alone.
export function readerSharedStrings(source) {
  if (!source || !/_x[0-9a-fA-F]{0,3}[a-f][0-9a-fA-F]{0,3}_/.test(source)) return source;
  return source.replace(
    /(<((?:[\w.-]+:)?t)\b[^>]*>)([^<]*)(<\/\2\s*>)/g,
    (_, start, name, text, end) =>
      start + text.replace(escapeToken, (_, hex) => "_x" + hex.toUpperCase() + "_") + end,
  );
}
