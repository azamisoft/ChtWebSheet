// CWS HTML workbook -> retrieval units.
//
// A CWS HTML file (Cht WebSheet) keeps a workbook as plain JSON in <script id="websheet-model">: cells by "row:col",
// merged ranges, styles, and the drawing objects with their texts and connections. This module turns that model into
// "units": one step of a description with its small tables, one large table, or one diagram each, with
//
//   body    what is handed to the reader (a language model): Markdown, a Mermaid block for a diagram
//   search  the lines to index for retrieval: self-describing sentences (a table row with its column names,
//           an edge of a diagram as "A から B へ", a paragraph with the headings above it)
//   anchor  where it is in the workbook (sheet, cell range, object ids), to go back to the original
//
// The units are the chunks: nothing downstream should cut them again by length.
// No dependencies, no DOM: runs in Node and in a browser.
// Based on RAGTuning/tools/cws_export/cws-units.mjs; CWS owns this copy so the
// installed app and future batch exports do not depend on a local tools folder.

import { normalizeSemantic, recognizeSequences, recognizeTables, recognizedTableData, sequenceMermaid } from "./recognition.js";
import { ragMessage } from "./messages.js";

const EMU_PER_PX = 9525;

export const DEFAULTS = {
  maxChars: 3000,          // a unit's body above this is cut at a structural boundary (headings, rows of a table, blank lines)
  targetChars: 1500,       // short neighbours under one heading are put into one unit until it is about this long
  inlineTableChars: 900,   // a table whose Markdown is shorter stays inside its section; a longer one is a unit of its own
  lineChars: 320,          // the text under a heading is indexed in lines of about this length: one paragraph or bullet each
  includeHidden: false,    // hidden sheets, rows and columns
  includeStruck: false,    // text with a strike-through (in Japanese design documents: deleted)
  joinWrappedLines: false, // row width alone cannot prove two cells are one sentence
  snapPx: 18,              // an unconnected line end this close to a shape counts as attached to it
  labelPx: 64,             // a short text without a frame this close to the run of a line can be that line's label
};

// ---------------------------------------------------------------- reading the file

/** The workbook model of a CWS HTML text (the file mentions the script tag in a comment first: take the one that parses). */
export function modelFromHtml(html) {
  const re = /<script\b[^>]*\bid="websheet-model"[^>]*>/g;
  for (let m = re.exec(html); m; m = re.exec(html)) {
    const end = html.indexOf("</script>", re.lastIndex);
    if (end < 0) continue;
    try {
      const model = JSON.parse(html.slice(re.lastIndex, end));
      if (model && Array.isArray(model.sheets)) return model;
    } catch { /* a mention inside a comment or an instruction text */ }
  }
  throw new Error("no CWS workbook model (script#websheet-model with plain JSON) in this file");
}

// ---------------------------------------------------------------- text helpers

const WIDE = /[ᄀ-ᅟ⺀-꓏가-힣豈-﫿︰-﹏＀-｠￠-￦]/;
export const width = (s) => { let n = 0; for (const ch of String(s)) n += WIDE.test(ch) ? 2 : 1; return n; };
const DIGITS = "0-9０-９";
const half = (s) => String(s).replace(/[０-９]/g, (d) => String.fromCharCode(d.charCodeAt(0) - 0xFEE0));
const isNumeric = (t) => new RegExp(`^[-+−]?[${DIGITS},，.．]+%?$`).test(String(t).replace(/\s+/g, ""));
const BULLET = /^[・･‧●○■□◆◇▼▽－\-—]$/;
const MARKER = new RegExp(
  `^(?:[・･‧●○■□◆◇▼▽－\\-—＊*]|[※＊*]\\s*[${DIGITS}]+|[①-⑳]|[（(]\\s*[${DIGITS}a-zA-Zａ-ｚＡ-Ｚ]{1,3}\\s*[）)]|[${DIGITS}a-zａ-ｚ]{1,3}\\s*[）)]|[${DIGITS}]{1,3}[\\.．])$`);
const NOTE_MARK = new RegExp(`^[※＊*]\\s*[${DIGITS}]+`);
const STARTS_ITEM = new RegExp(`^(?:[・･●○■□◆◇▼▽※＊→]|[①-⑳]|[${DIGITS}]{1,3}\\s*[:：.．）)])`);
const wrapsInto = (tail, next) => !/[。．]$/.test(tail) && !STARTS_ITEM.test(next);
const HEADINGS = [
  ["chapter", new RegExp(`^第[${DIGITS}一二三四五六七八九十]+[章節編]`)],
  ["bracket", new RegExp(`^[［\\[]\\s*[${DIGITS}]+\\s*[］\\]]`)],
  ["dotted", new RegExp(`^[${DIGITS}]{1,2}(?:[\\.．][${DIGITS}]{1,2})*[\\.．]?[\\s　]+\\S|^[${DIGITS}]{1,2}[\\.．](?![${DIGITS}])\\S`)],
  ["paren", new RegExp(`^[${DIGITS}]{1,2}\\s*[）)]`)],
  ["fullparen", new RegExp(`^[（(]\\s*[${DIGITS}]{1,2}\\s*[）)]`)],
  ["circled", /^[①-⑳]/],
  ["angle", /^(?:＜.+＞|<[^<>]+>|【.+】|[■◆●□▼][\s　]*\S.*)$/],
];
const BRACKETED = /（[^（）]*）|\([^()]*\)/g;
/** The kind of heading a line is by the way it starts, or null. A heading is short, but what it adds in brackets (a list of names, say) is not counted. */
export function headingClass(text) {
  if (!text || /[。､、,]$/.test(text) || text.replace(BRACKETED, "").length > 80) return null;
  for (const [name, re] of HEADINGS) if (re.test(text)) return name;
  return null;
}
/** The numbers a heading starts with: "8." is [8], "8.1 ..." is [8, 1], "(3)" is [3]; none where it has no number in digits. */
export function headingNumbers(cls, text) {
  const t = half(String(text || ""));
  if (cls === "dotted") return ((t.match(/^\d{1,2}(?:[.．]\d{1,2})*/) || [""])[0]).split(/[.．]/).filter(Boolean).map(Number);
  if (cls === "circled") return [t.codePointAt(0) - 0x2460 + 1];
  if (cls === "chapter" || cls === "bracket" || cls === "paren" || cls === "fullparen") { const n = t.match(/\d+/); return n ? [Number(n[0])] : []; }
  return [];
}
/**
 * The form of a text and the names in it. A literal is a colour code or a number that stands by itself; a digit
 * inside a name ("灰色1", "10件", "2024年") is part of the name. The form says which kinds of thing the text holds,
 * whatever they say and however many there are: "gray-1 灰色1 #2a2a2a、gray-2 灰色2 #353535" is one item of the
 * form "name, colour code" given twice. The names are the words left when the literals are taken out.
 */
const COLOUR = "\u0001", NUMBER = "\u0002";
const NAME = /[\p{L}\p{N}_][\p{L}\p{N}_.\-]*/gu;
const literals = (text) => half(String(text))
  .replace(/#(?:[0-9A-Fa-f]{8}|[0-9A-Fa-f]{6}|[0-9A-Fa-f]{3})(?![\p{L}\p{N}])/gu, ` ${COLOUR} `)
  .replace(/(?<![\p{L}\p{N}_.\-])[-+−]?\d+(?:[.,]\d+)*%?(?![\p{L}\p{N}_\-])/gu, ` ${NUMBER} `);
export function formOf(text) {
  const one = (part) => literals(part).replace(NAME, "w").replace(/\s+/g, "").replace(/w+/g, "w");
  return [...new Set(String(text).split(/[、，,;；／/\n]+/).map(one).filter(Boolean))].sort().join("|");
}
export const namesOf = (text) => [...new Set(literals(text).match(NAME) || [])].sort().join(" ");
/**
 * A table whose every cell is an item of its own: all cells have one form, a name with a literal value, and no two
 * of them are about the same names. A colour chart, or a list laid out over several columns to save rows. Its first
 * row is a row like the others; a header would name what stands under it, not be one more of the same.
 * ("10 月 | 11 月" over "5 件 | 6 件" is not such a table: the cells of a row share their name.)
 */
function gridOfItems(rows) {
  const texts = rows.flatMap((r) => r.cells.map((c) => c.text)).filter((t) => String(t).trim());
  if (rows.length < 2 || rows[0].cells.length < 2 || texts.length < 4) return false;
  const forms = new Set(texts.map(formOf));
  const form = [...forms][0];
  return forms.size === 1 && form.includes("w") && (form.includes(COLOUR) || form.includes(NUMBER)) && new Set(texts.map(namesOf)).size === texts.length;
}
const glue = (a, b) => (/[A-Za-z0-9,.;:]$/.test(a) && /^[A-Za-z0-9]/.test(b) ? `${a} ${b}` : a + b);
const flat = (s) => String(s).replace(/\s+/g, " ");
const mdCell = (s) => String(s ?? "").replace(/\|/g, "\\|").replace(/\r?\n/g, "<br>");
const colName = (n) => { let s = ""; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + ((n - 1) % 26)) + s; return s; };
const a1 = (r1, c1, r2, c2) => `${colName(c1)}${r1}:${colName(c2)}${r2}`;

/** An Excel serial number as an ISO date, when the number format says the cell is a date. */
export function formatValue(value, numFmt) {
  if (typeof value !== "number" || !numFmt) return value == null ? "" : String(value);
  const fmt = String(numFmt).replace(/"[^"]*"|\[[^\]]*\]|\\./g, "");
  if (!/[ymd]/i.test(fmt) || /^(general|@)$/i.test(fmt.trim()) || value < 1 || value > 2958465) return String(value);
  if (!/[yd]/i.test(fmt) && /[hs]/i.test(fmt)) return String(value);            // a time of day only
  const d = new Date(Math.round((value - 25569) * 86400 * 1000));
  if (Number.isNaN(d.getTime())) return String(value);
  return d.toISOString().slice(0, 10) + (/[hs]/i.test(fmt) && value % 1 ? ` ${d.toISOString().slice(11, 16)}` : "");
}

/** Packs things that must stay whole (anything with a length) into as few parts under the limit as it takes, the parts about equally long. */
function pack(blocks, limit, overhead = 0) {
  if (!blocks.length) return [[]];
  const room = Math.max(200, limit - overhead);
  const sizes = blocks.map((b) => b.length + 2);
  const total = sizes.reduce((a, b) => a + b, 0);
  for (let n = Math.max(1, Math.ceil(total / room)); ; n++) {
    const parts = Array.from({ length: n }, () => []);
    const fill = new Array(n).fill(0);
    let before = 0;
    blocks.forEach((b, i) => {          // a block goes to the part its middle falls in
      const k = Math.min(n - 1, Math.floor((before + sizes[i] / 2) / (total / n)));
      parts[k].push(b); fill[k] += sizes[i]; before += sizes[i];
    });
    if (n >= blocks.length || fill.every((f, k) => f <= room || parts[k].length <= 1)) return parts.filter((part) => part.length);
  }
}

// ---------------------------------------------------------------- one sheet as a grid of texts

function styleOf(sheet, cell, row, col) {
  const s = sheet.styleTable?.[cell.styleId] || {};
  const css = {}, borders = {};
  for (const range of sheet.styleRanges || []) {
    if (row < range.top || row > range.bottom || col < range.left || col > range.right) continue;
    const shared = sheet.styleTable?.[range.styleId] || {};
    Object.assign(css, shared.css, range.css);
    Object.assign(borders, shared.borders, range.borders);
  }
  return { css: { ...css, ...s.css, ...cell.css }, borders: { ...borders, ...s.borders, ...cell.borders } };
}
const hasSide = (b) => !!b && (typeof b !== "object" || (b.style && b.style !== "none") || b.width || b.weight);
const struck = (css) => /line-through/.test(String(css?.textDecorationLine ?? css?.textDecoration ?? ""));
const shadedCss = (css) => !!css.backgroundColor && !/^(#fff(fff)?|white|transparent|none)$/i.test(String(css.backgroundColor));

function cellText(cell, css, opts, report) {
  if (!opts.includeStruck && struck(css)) { report.struck += 1; return ""; }
  if (Array.isArray(cell.richText) && cell.richText.length) {
    const kept = cell.richText.filter((run) => opts.includeStruck || !struck(run.css));
    if (kept.length !== cell.richText.length) report.struck += 1;
    return kept.map((run) => run.text || "").join("").trim();
  }
  const v = cell.formula ? cell.cached : cell.raw;
  if (v == null || v === "") return cell.display && !cell.formula ? String(cell.display).trim() : "";
  return formatValue(v, cell.numFmt || cell.numberFormat).trim();
}

/** Rows of placed texts: {row, cells: [{col, right, bottom, text, box, fill}], rev}, the columns that are not content taken out. */
export function gridOf(sheet, opts, report) {
  const hiddenRow = (r) => !opts.includeHidden && sheet.rows && sheet.rows[r - 1] && sheet.rows[r - 1].hidden;
  const hiddenCol = (c) => !opts.includeHidden && sheet.columns && sheet.columns[c - 1] && sheet.columns[c - 1].hidden;
  const merges = new Map();
  const covered = new Set();
  for (const m of sheet.merges || []) {
    merges.set(`${m.top}:${m.left}`, m);
    for (let r = m.top; r <= m.bottom; r++) for (let c = m.left; c <= m.right; c++) if (r !== m.top || c !== m.left) covered.add(`${r}:${c}`);
  }
  const byRow = new Map();
  const byCol = new Map();
  for (const [key, cell] of Object.entries(sheet.cells || {})) {
    const [r, c] = cell.row && cell.col ? [cell.row, cell.col] : key.split(":").map(Number);
    if (covered.has(`${r}:${c}`)) continue;
    if (hiddenRow(r) || hiddenCol(c)) { report.hidden += 1; continue; }
    const st = styleOf(sheet, cell, r, c);
    const text = cellText(cell, st.css, opts, report);
    if (!text) continue;
    const m = merges.get(`${r}:${c}`);
    const item = { row: r, col: c, right: m ? m.right : c, bottom: m ? m.bottom : r, text,
      box: hasSide(st.borders.left) || hasSide(st.borders.right), fill: shadedCss(st.css), bold: /bold|[7-9]00/.test(String(st.css.fontWeight || "")), rowFormula: /\bROW\s*\(/i.test(String(cell.formula || "")) };
    if (!byRow.has(r)) byRow.set(r, []);
    byRow.get(r).push(item);
    if (!byCol.has(c)) byCol.set(c, []);
    byCol.get(c).push(item);
  }
  // A column of running line numbers down the whole sheet (1, 2, 3 ... starting again at each page) and a column of
  // change marks (*5, ↓, ↑) are not content. A "No." column of a table is: its cells have borders and gaps.
  const used = byRow.size;
  const drop = new Set();
  const marks = new Map();   // row -> number of the change
  for (const [c, items] of byCol) {
    items.sort((x, y) => x.row - y.row);
    const nums = items.map((i) => (/^\d{1,5}$/.test(i.text) ? Number(i.text) : null));
    const span = items[items.length - 1].row - items[0].row + 1;
    if (items.length >= 20 && items.length >= used * 0.5 && items.length >= span * 0.85 && nums.filter((n) => n != null).length >= items.length * 0.95
        && (items.filter((i) => !i.box).length >= items.length * 0.8 || items.filter((i) => i.rowFormula).length >= items.length * 0.8)) {
      let steps = 0;
      for (let i = 1; i < nums.length; i++) if (nums[i] === nums[i - 1] + 1 || nums[i] === 1) steps += 1;
      if (steps >= (nums.length - 1) * 0.9) { drop.add(c); report.lineNumberColumns.push(c); continue; }
    }
    const isMark = (t) => /^[*＊]\s*[0-9０-９]+$/.test(t) || /^[↓↑〃]$/.test(t);
    if (items.length >= 3 && items.filter((i) => isMark(i.text)).length >= items.length * 0.9 && items.some((i) => /[0-9０-９]/.test(i.text))) {
      drop.add(c); report.revisionColumns.push(c);
      const num = items.map((i) => { const n = i.text.match(/[0-9０-９]+/); return n ? Number(half(n[0])) : null; });
      items.forEach((i, k) => {       // an arrow up belongs to the mark below it, an arrow down to the one above
        let n = num[k];
        if (n == null && i.text === "↑") { for (let j = k + 1; j < items.length && n == null; j++) n = num[j]; }
        else if (n == null) { for (let j = k - 1; j >= 0 && n == null; j--) n = num[j]; }
        if (n != null) marks.set(i.row, n);
      });
    }
  }
  const rows = [];
  for (const r of [...byRow.keys()].sort((x, y) => x - y)) {
    const cells = byRow.get(r).filter((i) => !drop.has(i.col)).sort((x, y) => x.col - y.col);
    report.dropped += byRow.get(r).length - cells.length;
    if (cells.length) rows.push({ row: r, cells, rev: marks.get(r) });
  }
  return rows;
}

// ---------------------------------------------------------------- blocks: tables and lines of text

const isTableRow = (row) => row.cells.filter((c) => c.box).length >= 2;

/** Splits the rows of a sheet into runs: {kind: "table", rows} and {kind: "text", rows}. */
export function blocksOf(rows) {
  const out = [];
  let i = 0;
  while (i < rows.length) {
    if (isTableRow(rows[i])) {
      const starts = new Set(rows[i].cells.map((c) => c.col));
      let j = i + 1;
      // a table goes on over rows that follow without a gap and are table rows themselves, or continue a record:
      // every cell starts where a column of the first row starts and at least one cell has a border
      while (j < rows.length && rows[j].row === rows[j - 1].row + 1
        && (isTableRow(rows[j]) || (rows[j].cells.some((c) => c.box) && rows[j].cells.every((c) => starts.has(c.col))))) j += 1;
      if (j - i >= 2) { out.push({ kind: "table", rows: rows.slice(i, j) }); i = j; continue; }
    }
    const last = out[out.length - 1];
    if (last && last.kind === "text") last.rows.push(rows[i]); else out.push({ kind: "text", rows: [rows[i]] });
    i += 1;
  }
  return out;
}

/**
 * A table run as {columns, records, headerRows}. Header cells merged to the right give the column ranges, a second
 * header row gives "group > column" names, cells merged downwards hold for the rows below, and a row without a value
 * in the first column that fills few columns continues the record above.
 */
export function parseTable(rows, opts = DEFAULTS) {
  const head = rows[0];
  const depth = Math.max(...head.cells.map((c) => c.bottom)) - head.row + 1;
  const second = rows[1] && rows[1].row === head.row + 1 ? rows[1] : null;
  const isLabel = (c) => !isNumeric(c.text) && width(c.text) <= 30;
  const shaded = (r) => r.cells.filter((c) => c.fill).length * 2 >= r.cells.length;
  const maxCol = Math.max(...rows.flatMap((r) => r.cells.map((c) => c.right)));
  // a first row with numbers or long texts in it, and not set apart by a fill: the table has no header
  // every row starts with a cell set apart (bold or filled) and holds nothing else that is: the headings run down the side
  const strong = (c) => c.bold || c.fill;
  const sideways = rows.length >= 2 && rows.every((r) => r.cells.length >= 2 && strong(r.cells[0]) && !r.cells.slice(1).some(strong));
  // a first row that nothing sets apart (no fill, no bold of its own) in a table of items: a row like the others
  const apart = !!second && ((shaded(head) && !shaded(second)) || (head.cells.every((c) => c.bold) && !second.cells.some((c) => c.bold)));
  const headerless = sideways || (depth === 1 && !(shaded(head) && second && !shaded(second)) && head.cells.some((c) => isNumeric(c.text) || width(c.text) > 60))
    || (depth === 1 && !apart && gridOfItems(rows));
  let headerRows = [head];
  if (headerless) headerRows = [];
  else if (depth > 1) headerRows = rows.filter((r) => r.row < head.row + depth);
  else if (second && second.cells.every(isLabel) && head.cells.some((h) => second.cells.filter((c) => c.col >= h.col && c.col <= h.right).length >= 2)) headerRows = [head, second];
  const body = rows.filter((r) => !headerRows.includes(r));
  let columns;
  if (headerless) {
    const starts = [...new Set(rows.flatMap((r) => r.cells.map((c) => c.col)))].sort((a, b) => a - b);
    columns = starts.map((s, k) => ({ label: starts.length === 2 ? ["項目", "内容"][k] : `${colName(s)}列`, left: s, right: s }));
  } else {
    columns = head.cells.map((c) => ({ label: c.text, left: c.col, right: c.right }));
    for (const sub of headerRows.slice(1)) {
      const next = [];
      const taken = new Set();
      for (const col of columns) {
        const kids = sub.cells.filter((c) => c.col >= col.left && c.col <= col.right);
        if (!kids.length) { next.push(col); continue; }
        for (const k of kids) { taken.add(k); next.push({ label: `${col.label} > ${k.text}`, left: k.col, right: k.right }); }
      }
      for (const c of sub.cells) if (!taken.has(c)) next.push({ label: c.text, left: c.col, right: c.right });   // under no group
      columns = next.sort((a, b) => a.left - b.left);
    }
  }
  columns.forEach((c, k) => { c.right = k + 1 < columns.length ? Math.max(c.right, columns[k + 1].left - 1) : Math.max(c.right, maxCol); });
  const at = (col) => {
    let k = columns.findIndex((c) => col >= c.left && col <= c.right);
    if (k < 0) k = columns.reduce((best, c, n) => (Math.abs(c.left - col) < Math.abs(columns[best].left - col) ? n : best), 0);
    return k;
  };
  const reach = columns.map(() => 0);      // the longest single cell of a column: a cell that long was wrapped by hand
  for (const row of body) for (const c of row.cells) reach[at(c.col)] = Math.max(reach[at(c.col)], width(c.text));
  const records = [];
  let down = [];             // values of cells merged downwards
  for (const row of body) {
    const values = columns.map(() => "");
    down = down.filter((d) => row.row <= d.until);
    for (const c of row.cells) {
      const k = at(c.col);
      values[k] = values[k] ? `${values[k]} ${c.text}` : c.text;
      if (c.bottom > c.row) down.push({ k, until: c.bottom, text: c.text });
    }
    const own = values.filter(Boolean).length;
    for (const d of down) if (!values[d.k]) values[d.k] = d.text;
    const prev = records[records.length - 1];
    if (prev && !values[0] && own <= Math.max(1, Math.floor(columns.length / 2))) {       // the record above goes on
      values.forEach((v, k) => {
        if (!v) return;
        const full = opts.joinWrappedLines && prev.tail[k] && width(prev.tail[k]) >= Math.max(20, reach[k] * 0.86) && wrapsInto(prev.tail[k], v);
        prev.values[k] = !prev.values[k] ? v : full && own === 1 ? glue(prev.values[k], v) : `${prev.values[k]}\n${v}`;
        prev.tail[k] = v;
      });
      prev.rows[1] = row.row;
      if (row.rev != null) prev.revs.add(row.rev);
      continue;
    }
    values.forEach((v, k) => { if (/^(〃|同上)$/.test(v) && prev) values[k] = prev.values[k]; });
    records.push({ values, tail: [...values], rows: [row.row, row.row], revs: new Set(row.rev != null ? [row.rev] : []) });
  }
  return { columns, records, headerRows, headerless };
}

const BARE_NUMBER = new RegExp(`^([${DIGITS}]{1,2})[\\s　]+\\S`);
/**
 * The bare numbers that lines outside tables start with ("1 概要", but also "3 つのモード"), per column.
 * A number with nothing after it but a space may count things instead of numbering a heading: it is taken as a
 * heading number only where the column holds the number before it or the one after it as well, or in the first line
 * of the sheet (the title of a chapter that has the sheet to itself).
 */
export function bareNumbersOf(rows) {
  const out = new Map();
  for (const row of rows) {
    const first = row.cells[0], bare = row.cells.length <= 2 && !isTableRow(row) && first.text.match(BARE_NUMBER);
    if (!bare) continue;
    if (!out.has(first.col)) out.set(first.col, new Set());
    out.get(first.col).add(Number(half(bare[1])));
  }
  return out;
}

/** Lines of running text out of rows: a marker cell and its text, lines wrapped by hand joined again. */
export function linesOf(rows, opts = DEFAULTS) {
  const numbers = opts.bareNumbers || bareNumbersOf(rows);
  const firstRow = opts.firstRow ?? rows[0]?.row;
  const inSeries = (text, col, row) => {
    const bare = text.match(BARE_NUMBER);
    if (!bare || row === firstRow) return true;
    const n = Number(half(bare[1])), series = numbers.get(col);
    return !!series && (series.has(n - 1) || series.has(n + 1));
  };
  const raw = rows.map((row) => {
    const [first, ...rest] = row.cells;
    const marker = rest.length && MARKER.test(first.text) ? first.text : "";
    const cells = marker ? rest : row.cells;
    return { row: row.row, last: row.row, indent: first.col, marker, textCol: cells[0].col, text: cells.map((c) => c.text).join(" "),
      cols: [first.col, Math.max(...row.cells.map((c) => c.right))], rev: row.rev, n: row.cells.length, cells: row.cells.length };
  });
  const reach = new Map();     // how far a full line reaches, per starting column: a line that long was wrapped
  for (const l of raw) reach.set(l.textCol, Math.max(reach.get(l.textCol) || 0, width(l.text)));
  const lines = [];
  for (const l of raw) {
    const prev = lines[lines.length - 1];
    if (prev && !prev.heading && l.row === prev.last + 1 && !l.marker && l.n === 1 && l.textCol === prev.textCol && !headingClass(l.text)) {
      const full = opts.joinWrappedLines && width(prev.tail) >= Math.max(40, (reach.get(prev.textCol) || 0) * 0.86) && wrapsInto(prev.tail, l.text);
      if (full || prev.marker) {          // a wrapped line, or the next line of a list item
        prev.text = full ? glue(prev.text, l.text) : `${prev.text}\n${l.text}`;
        prev.tail = l.text; prev.last = l.row; prev.cells += 1;
        prev.cols[1] = Math.max(prev.cols[1], l.cols[1]);
        if (l.rev != null) prev.revs.add(l.rev);
        continue;
      }
    }
    const title = l.marker ? `${l.marker} ${l.text}` : l.text;
    let heading = l.n <= 2 && (!l.marker || width(l.text) <= 60) ? headingClass(title) : null;
    if (heading === "dotted" && !inSeries(title, l.indent, l.row)) heading = null;
    lines.push({ ...l, tail: l.text, heading, revs: new Set(l.rev != null ? [l.rev] : []) });
  }
  return lines;
}

// ---------------------------------------------------------------- drawings

const LINE_TYPES = new Set(["line", "arrow", "doubleArrow", "elbowConnector", "curvedConnector", "freeform"]);
const isLineShape = (s) => !!s && (LINE_TYPES.has(s.type) || (!!s.points && !s.text && /Connector|line/i.test(s.sourcePreset || "")));
const none = (v) => v == null || v === "" || /^(none|transparent)$/i.test(String(v));

function axis(sizes, fallback) {
  const acc = [0];
  const at = (index) => {
    index = Math.max(0, Number(index) || 0);
    if (!Number.isInteger(index)) { const whole = Math.floor(index); return at(whole) + (at(whole + 1) - at(whole)) * (index - whole); }
    while (acc.length <= index) { const s = sizes[acc.length - 1]; acc.push(acc[acc.length - 1] + (Number.isFinite(s) ? s : fallback)); }
    return acc[Math.max(0, index)];
  };
  at.index = (v, max) => { let i = 0; while (i < max && at(i + 1) <= v) i += 1; return i; };   // the cell a position falls in, from 0
  return at;
}

/** Pixel boxes of the drawing objects of a sheet. */
export function objectsOf(sheet, opts = DEFAULTS) {
  const size = (list, key) => (list || []).map((x) => (x ? (x.hidden ? 0 : Number(x[key])) : NaN));
  const colX = axis(size(sheet.columns, "width"), Number(sheet.defaultColumnWidth) || 64);
  const rowY = axis(size(sheet.rows, "height"), Number(sheet.defaultRowHeight) || 20);
  const list = [];
  for (const key of ["images", "shapes", "drawingObjects"]) {
    for (const o of sheet[key] || []) {
      if (!o || !o.id || (!opts.includeHidden && o.hidden) || opts.excludeObjectIds?.has(o.id)) continue;
      let x; let y; let w; let h;
      if (o.tl) {
        x = colX(o.tl.nativeCol ?? o.tl.col ?? 0) + (o.tl.nativeColOff || 0) / EMU_PER_PX;
        y = rowY(o.tl.nativeRow ?? o.tl.row ?? 0) + (o.tl.nativeRowOff || 0) / EMU_PER_PX;
        w = o.ext ? Number(o.ext.width) : 0; h = o.ext ? Number(o.ext.height) : 0;
      } else if (Number.isFinite(o.left) && Number.isFinite(o.top)) {
        x = o.left; y = o.top; w = Number(o.width) || 0; h = Number(o.height) || 0;
      } else continue;
      if ((!w || !h) && o.br) {
        w = colX(o.br.nativeCol ?? o.br.col ?? 0) + (o.br.nativeColOff || 0) / EMU_PER_PX - x;
        h = rowY(o.br.nativeRow ?? o.br.row ?? 0) + (o.br.nativeRowOff || 0) / EMU_PER_PX - y;
      }
      const shape = o.shape || null;
      list.push({ id: o.id, name: o.name || "", x, y, w, h, shape, picture: !shape && (o.assetId || o.src) ? (o.assetId || true) : null, group: o.groupId || "", ...(o.semantic ? { semantic: o.semantic } : {}) });
    }
  }
  return { list, colX, rowY };
}

const gap = (a, b) => Math.hypot(Math.max(b.x - (a.x + a.w), 0, a.x - (b.x + b.w)), Math.max(b.y - (a.y + a.h), 0, a.y - (b.y + b.h)));
const gapPoint = (px, py, b) => gap({ x: px, y: py, w: 0, h: 0 }, b);
const pointToRun = (px, py, [ax, ay], [bx, by]) => {
  const dx = bx - ax, dy = by - ay, len = dx * dx + dy * dy;
  const t = len ? Math.max(0, Math.min(1, ((px - ax) * dx + (py - ay) * dy) / len)) : 0;
  return Math.hypot(px - ax - t * dx, py - ay - t * dy);
};
const turn = (a, b, c) => Math.sign((b[0] - a[0]) * (c[1] - a[1]) - (b[1] - a[1]) * (c[0] - a[0]));
const runsCross = (a, b, c, d) => turn(a, b, c) !== turn(a, b, d) && turn(c, d, a) !== turn(c, d, b);
/** Whether a box stands beside the run between two points: at least half of it (or of the run, if that is shorter) lies along the run. */
function besideRun(box, [a, b]) {
  const dx = b[0] - a[0], dy = b[1] - a[1], len = Math.hypot(dx, dy);
  if (!len) return false;
  const at = [[box.x, box.y], [box.x + box.w, box.y], [box.x, box.y + box.h], [box.x + box.w, box.y + box.h]].map(([x, y]) => ((x - a[0]) * dx + (y - a[1]) * dy) / len);
  const [lo, hi] = [Math.min(...at), Math.max(...at)];
  return Math.min(len, hi) - Math.max(0, lo) >= Math.min(len, hi - lo) / 2;
}
/** How far a box is from the straight run between two points: 0 when the run touches or passes through it. */
function gapRun(a, b, box) {
  const corners = [[box.x, box.y], [box.x + box.w, box.y], [box.x + box.w, box.y + box.h], [box.x, box.y + box.h]];
  const ends = [gapPoint(a[0], a[1], box), gapPoint(b[0], b[1], box)];
  if (!ends[0] || !ends[1] || corners.some((c, i) => runsCross(a, b, c, corners[(i + 1) % 4]))) return 0;
  return Math.min(...ends, ...corners.map((c) => pointToRun(c[0], c[1], a, b)));
}
const textOf = (n) => (n.shape && String(n.shape.text || "").trim()) || "";
const nodeLabel = (n) => n.label || textOf(n) || (n.picture ? `${n.name || "画像"}（画像）` : n.name || "図形");
const shapeKind = (n) => `${(n.shape && n.shape.sourcePreset) || ""} ${(n.shape && n.shape.type) || ""}`;

/**
 * Diagrams of a sheet: shapes that hang together through lines, through a box drawn around others, or through a group.
 * Returns {diagrams: [{nodes, edges, parent, vertical, rows, cols}], texts, pictures, lines, looseLines}.
 */
export function diagramsOf(sheet, opts) {
  opts = { ...DEFAULTS, ...opts };
  const { list, colX, rowY } = objectsOf(sheet, opts);
  const lines = list.filter((o) => isLineShape(o.shape));
  let nodes = list.filter((o) => !isLineShape(o.shape));
  const frameless = (n) => !!textOf(n) && (/^text/i.test(n.shape.type || "") || (none(n.shape.fillColor) && none(n.shape.outlineColor)));
  // a text without a frame right next to a picture is that picture's name
  const alias = new Map();
  // Excel often stores a decision's text in a separate transparent rectangle
  // exactly over the diamond. Keep its text with that node, not as a second box.
  for (const t of nodes.filter(frameless)) {
    const holders = nodes.filter((n) => n !== t && n.shape && !frameless(n) && !textOf(n)
      && t.x >= n.x - 2 && t.y >= n.y - 2 && t.x + t.w <= n.x + n.w + 2 && t.y + t.h <= n.y + n.h + 2
      && t.w * t.h >= n.w * n.h * 0.35).sort((a, b) => a.w * a.h - b.w * b.h);
    if (holders.length) { holders[0].label = flat(textOf(t)); alias.set(t, holders[0]); }
  }
  for (const t of nodes.filter(frameless)) {
    if (alias.has(t)) continue;
    const p = nodes.filter((n) => n.picture && !n.label).map((n) => ({ n, d: gap(t, n) })).sort((a, b) => a.d - b.d)[0];
    if (p && p.d <= 14) { p.n.label = flat(textOf(t)); alias.set(t, p.n); }
  }
  nodes = nodes.filter((n) => !alias.has(n));
  const byId = new Map(list.map((n) => [n.id, alias.get(n) || n]));
  const endpoints = new Map(lines.map((line) => {
    const p = line.shape.points || { x1: 0, y1: 0, x2: 1, y2: 1 };
    return [line, [[line.x + p.x1 * line.w, line.y + p.y1 * line.h], [line.x + p.x2 * line.w, line.y + p.y2 * line.h]]];
  }));
  const lineById = new Map(lines.map((line) => [line.id, line]));
  const connection = (line, side) => line.shape.connections?.[side ? "end" : "start"];
  const connectionId = (c) => c?.imageId || c?.id || c?.objectId;
  const namedNode = (line, side) => {
    const node = byId.get(connectionId(connection(line, side)));
    return node && !isLineShape(node.shape) ? node : null;
  };
  const semanticNodes = nodes.filter((node) => !frameless(node));
  const inside = (a, b) => b.x >= a.x - 2 && b.y >= a.y - 2 && b.x + b.w <= a.x + a.w + 2 && b.y + b.h <= a.y + a.h + 2 && a.w * a.h > b.w * b.h * 1.2;
  const holders = new Set(semanticNodes.filter((a) => a.shape && semanticNodes.some((b) => b !== a && inside(a, b))));
  // Follow explicit links to other lines and precisely touching endpoints.
  // A crossing alone is not a connection. Ambiguous branches remain unresolved.
  const resolveEnd = (line, side, seen = new Set(), excluded = null, budget = { remaining: 512 }) => {
    if (--budget.remaining < 0 || seen.has(line) || seen.size > 64) return null;
    const visited = new Set([...seen, line]);
    const direct = namedNode(line, side);
    if (direct) return { node: direct, how: "connected", via: [line.id] };
    const c = connection(line, side), target = lineById.get(connectionId(c));
    if (target && !visited.has(target)) {
      const site = Number(String(c.site || "").replace("connection-", ""));
      if (site === 0 || site === 1) {
        const found = resolveEnd(target, 1 - site, visited, excluded, budget);
        if (found) return { ...found, via: [line.id, ...found.via] };
      }
    }
    const [px, py] = endpoints.get(line)[side];
    // An end that lies on or in one shape ends at that shape, also where other lines end at the same point: arrows
    // that arrive at one point of a box, or leave from one, are not pieces of one line. A shape drawn around others
    // is no such end, since lines meet in the open space inside it.
    const on = semanticNodes.filter((node) => node !== excluded && !holders.has(node) && gapPoint(px, py, node) <= 2);
    if (on.length === 1) return { node: on[0], how: "near", via: [line.id] };
    const nextLines = [];
    for (const other of lines) {
      if (visited.has(other)) continue;
      for (const end of [0, 1]) {
        const link = connection(other, end);
        const explicit = connectionId(link) === line.id && link.site === `connection-${side}`;
        const point = endpoints.get(other)[end];
        if (explicit || Math.hypot(px - point[0], py - point[1]) <= 2) {
          const found = resolveEnd(other, 1 - end, visited, excluded, budget);
          if (found && found.node !== excluded) nextLines.push({ ...found, how: explicit ? found.how : "near", via: [line.id, ...found.via] });
        }
      }
    }
    if (budget.remaining < 0) return null;
    const targets = new Set(nextLines.map((found) => found.node));
    if (targets.size === 1) return nextLines[0];
    if (targets.size > 1) return null;
    const near = semanticNodes.filter((node) => node !== excluded).map((node) => ({ node, d: gapPoint(px, py, node) }))
      .filter((found) => found.d <= opts.snapPx).sort((a, b) => a.d - b.d);
    if (near.length > 1 && Math.abs(near[0].d - near[1].d) < 1) return null;
    return near.length ? { node: near[0].node, how: "near", via: [line.id] } : null;
  };
  const edges = [], chainEdges = new Map();
  for (const line of lines) {
    const s = line.shape, ends = endpoints.get(line);
    const found = [resolveEnd(line, 0, new Set(), namedNode(line, 1)), resolveEnd(line, 1, new Set(), namedNode(line, 0))];
    if (!found[0] || !found[1] || found[0].node === found[1].node) continue;
    const flags = s.lineStartArrow != null || s.lineEndArrow != null;
    const startArrow = flags ? !!s.lineStartArrow : s.type === "doubleArrow";
    const endArrow = flags ? !!s.lineEndArrow : /arrow/i.test(s.type || "");
    let [a, b] = [found[0].node, found[1].node];
    if (startArrow && !endArrow) [a, b] = [b, a];
    const objectIds = [...new Set(found.flatMap((end) => end.via))].sort();
    const edge = { a, b, kind: startArrow && endArrow ? "both" : startArrow || endArrow ? "to" : "none", label: flat(textOf(line)),
      guessed: found.some((end) => end.how === "near"), id: line.id, objectIds,
      runs: objectIds.map((id) => endpoints.get(lineById.get(id))),
      mid: [(ends[0][0] + ends[1][0]) / 2, (ends[0][1] + ends[1][1]) / 2],
      dx: ends[1][0] - ends[0][0], dy: ends[1][1] - ends[0][1] };
    const key = [a.id, b.id].sort().join("|") + ":" + objectIds.join("|");
    const previous = chainEdges.get(key);
    if (!previous) { chainEdges.set(key, edge); edges.push(edge); }
    else if (edge.kind !== "none") {
      if (previous.kind === "to" && previous.a !== a) previous.kind = "both";
      else if (previous.kind !== "both") Object.assign(previous, { a, b, kind: edge.kind });
    }
  }
  const attached = new Set(edges.flatMap((edge) => edge.objectIds));
  const looseIds = lines.filter((line) => !attached.has(line.id)).map((line) => line.id);
  // A short text without a frame beside a line is that line's label: a line has one label, and a text goes to the line
  // it stands nearest to. Each text offers itself to the nearest line that has no label yet; where two texts offer
  // themselves to one line, the nearer one is taken, and of two equally near the one nearer the middle of the line.
  // What cannot be told apart (by half the snap distance) is left as it is: a wrong label is worse than none.
  const labelOf = new Map();
  // A text that says which line it labels: CWS writes this marker (role "edge-label", with the names of the two
  // shapes the line joins) on a label the Agent placed for one line and checked beside it. A marker is evidence, to
  // be checked against the drawing as it is now: the two names are still one shape each, one line joins them and
  // has no text of its own, and the text still stands by that line. Then the marker settles whose label the text
  // is, also where another line passes nearer to it, which the place alone would get wrong. A marker the drawing
  // no longer fits (a shape renamed or removed, the text moved away to another line) is left aside, and the text
  // is read by its place like any other.
  for (const t of nodes) {
    const tag = normalizeSemantic(t.semantic);
    if (tag?.role !== "edge-label" || !tag.from || !tag.to || !textOf(t) || edges.some((e) => e.a === t || e.b === t)) continue;
    const [from, to] = [tag.from, tag.to].map((name) => semanticNodes.filter((n) => n !== t && n.name === name));
    if (from.length !== 1 || to.length !== 1) continue;
    const own = edges.filter((e) => (e.a === from[0] && e.b === to[0]) || (e.a === to[0] && e.b === from[0]));
    if (own.length !== 1 || own[0].label || Math.min(...own[0].runs.map(([a, b]) => gapRun(a, b, t))) > opts.labelPx) continue;
    own[0].label = flat(textOf(t)); own[0].declared = true; labelOf.set(t, own[0]);
  }
  const apart = opts.snapPx / 2;
  const nearer = (p, q) => (Math.abs(p.d - q.d) >= apart ? p.d - q.d : Math.abs(p.m - q.m) >= apart ? p.m - q.m : 0);
  const clearest = (list) => list.find((p) => list.every((q) => q === p || nearer(p, q) < 0));
  const beside = [];
  const short = nodes.filter((n) => frameless(n) && width(textOf(n)) <= 40 && !edges.some((e) => e.a === n || e.b === n));
  for (const t of short) {
    for (const e of edges.filter((x) => !x.label)) {
      const d = Math.min(...e.runs.map(([a, b]) => gapRun(a, b, t)));
      if (d <= opts.labelPx) beside.push({ t, e, d, m: gapPoint(e.mid[0], e.mid[1], t) });
    }
  }
  for (let again = true; again;) {
    again = false;
    const offers = new Map();
    for (const t of new Set(beside.map((p) => p.t))) {
      if (labelOf.has(t)) continue;
      const pick = clearest(beside.filter((p) => p.t === t && !p.e.label));
      if (pick) offers.set(pick.e, [...(offers.get(pick.e) || []), pick]);
    }
    for (const [e, list] of offers) {
      const pick = clearest(list);
      if (pick) { e.label = flat(textOf(pick.t)); labelOf.set(pick.t, e); again = true; }
    }
  }
  // The ways out of a decision are labelled as a set ("Yes" and "No"). Where every way out but one has its label and
  // one short text is left standing at the decision, beside that last way out, the text is its label: on a grid such
  // a text is often put a whole column past the decision, further from its own line than from the next.
  const lastWays = [];
  for (const node of semanticNodes.filter((n) => /Decision|diamond/i.test(shapeKind(n)))) {
    const ways = edges.filter((e) => e.kind === "to" && e.a === node);
    const bare = ways.filter((e) => !e.label);
    if (ways.length < 2 || bare.length !== 1) continue;
    const left = short.filter((t) => !labelOf.has(t) && gap(t, node) <= opts.snapPx && bare[0].runs.some((run) => besideRun(t, run)));
    if (left.length === 1) lastWays.push({ e: bare[0], t: left[0] });
  }
  for (const { e, t } of lastWays) {
    if (lastWays.filter((way) => way.t === t).length === 1) { e.label = flat(textOf(t)); labelOf.set(t, e); }
  }
  nodes = nodes.filter((n) => !labelOf.has(n));
  // a shape drawn around others holds them
  const parent = new Map();
  for (const b of nodes) {
    const holder = nodes.filter((a) => a !== b && a.shape && inside(a, b)).sort((p, q) => p.w * p.h - q.w * q.h)[0];
    if (holder) parent.set(b, holder);
  }
  // what hangs together is one diagram
  const set = new Map(nodes.map((n) => [n, n]));
  const root = (n) => { while (set.get(n) !== n) { set.set(n, set.get(set.get(n))); n = set.get(n); } return n; };
  const join = (a, b) => set.set(root(a), root(b));
  for (const e of edges) join(e.a, e.b);
  for (const [b, a] of parent) join(a, b);
  const groups = new Map();
  for (const n of nodes) if (n.group) { if (groups.has(n.group)) join(groups.get(n.group), n); else groups.set(n.group, n); }
  const parts = new Map();
  for (const n of nodes) { const r = root(n); if (!parts.has(r)) parts.set(r, []); parts.get(r).push(n); }
  const diagrams = [];
  const used = new Set();
  for (const ns of parts.values()) {
    const es = edges.filter((e) => root(e.a) === root(ns[0]));
    const held = ns.some((n) => parent.has(n));
    if (!es.length && !held && ns.filter((n) => textOf(n) || n.label).length < 2) continue;
    ns.sort((p, q) => p.y - q.y || p.x - q.x).forEach((n) => used.add(n));
    const box = { x: Math.min(...ns.map((n) => n.x)), y: Math.min(...ns.map((n) => n.y)), r: Math.max(...ns.map((n) => n.x + n.w)), b: Math.max(...ns.map((n) => n.y + n.h)) };
    diagrams.push({ nodes: ns, edges: es.sort((p, q) => p.a.y - q.a.y || p.a.x - q.a.x), parent, box,
      vertical: es.reduce((s, e) => s + Math.abs(e.dy), 0) >= es.reduce((s, e) => s + Math.abs(e.dx), 0),
      rows: [rowY.index(box.y, sheet.rowCount || 1e6) + 1, rowY.index(box.b, sheet.rowCount || 1e6) + 1],
      cols: [colX.index(box.x, sheet.colCount || 1e4) + 1, colX.index(box.r, sheet.colCount || 1e4) + 1] });
  }
  diagrams.sort((p, q) => p.box.y - q.box.y || p.box.x - q.box.x);
  const rest = nodes.filter((n) => !used.has(n));
  const place = (n) => ({ row: rowY.index(n.y, sheet.rowCount || 1e6) + 1, col: colX.index(n.x, sheet.colCount || 1e4) + 1 });
  return { diagrams, texts: rest.filter((n) => textOf(n)), pictures: rest.filter((n) => n.picture).map((n) => ({ ...n, ...place(n) })), looseLines: looseIds.length, looseLineIds: looseIds, lines: lines.length };
}

const mm = (s) => String(s).replace(/&/g, "#38;").replace(/"/g, "#quot;").replace(/</g, "#60;").replace(/>/g, "#62;").replace(/\|/g, "#124;").replace(/`/g, "#96;").replace(/\r?\n/g, "<br/>");
function nodeMermaid(n, id) {
  const label = mm(nodeLabel(n));
  const kind = shapeKind(n);
  if (/Decision|diamond/i.test(kind)) return `${id}{"${label}"}`;
  if (/Terminator|ellipse|oval/i.test(kind)) return `${id}(["${label}"])`;
  if (/MagneticDisk|MagneticDrum|\bcan\b|database|cylinder/i.test(kind)) return `${id}[("${label}")]`;
  if (/InputOutput|flowData|parallelogram/i.test(kind)) return `${id}[/"${label}"/]`;
  if (/PredefinedProcess/i.test(kind)) return `${id}[["${label}"]]`;
  if (/Alternate|roundRect|round\d/i.test(kind)) return `${id}("${label}")`;
  return `${id}["${label}"]`;
}

/** A diagram as a Mermaid flowchart: shapes by their kind, a shape around others as a subgraph. */
export function mermaidOf(d) {
  const ids = new Map(d.nodes.map((n, i) => [n, `n${i + 1}`]));
  const kids = (p) => d.nodes.filter((n) => d.parent.get(n) === p);
  const out = [`flowchart ${d.vertical ? "TD" : "LR"}`];
  const put = (n, pad) => {
    const own = kids(n);
    if (!own.length) { out.push(`${pad}${nodeMermaid(n, ids.get(n))}`); return; }
    out.push(`${pad}subgraph ${ids.get(n)}["${mm(nodeLabel(n))}"]`);
    for (const k of own) put(k, `${pad}  `);
    out.push(`${pad}end`);
  };
  for (const n of d.nodes) if (!d.nodes.includes(d.parent.get(n))) put(n, "  ");
  for (const e of d.edges) {
    const arrow = e.kind === "both" ? "<-->" : e.kind === "to" ? "-->" : "---";
    out.push(`  ${ids.get(e.a)} ${arrow}${e.label ? `|"${mm(e.label)}"|` : ""} ${ids.get(e.b)}`);
  }
  return out.join("\n");
}

const edgeSentence = (e) => {
  const [a, b] = [flat(nodeLabel(e.a)), flat(nodeLabel(e.b))];
  const tail = e.label ? `（${e.label}）` : "";
  return e.kind === "both" ? `${a} と ${b} は双方向${tail}` : e.kind === "to" ? `${a} から ${b} へ${tail}` : `${a} と ${b} が接続${tail}`;
};

// ---------------------------------------------------------------- units

/** All units of a workbook model. Returns {units, report}. */
export function exportUnits(model, options = {}) {
  const opts = { ...DEFAULTS, ...options };
  const doc = String(options.doc || model.sourceName || "workbook").replace(/\.(html?|xlsx|xlsm|xls)$/i, "");
  const units = [];
  const report = { doc, sheets: [], units: 0 };
  const toc = [];

  model.sheets.forEach((sheet, si) => {
    const rep = { sheet: sheet.name, struck: 0, hidden: 0, dropped: 0, lineNumberColumns: [], revisionColumns: [], cells: 0,
      tables: 0, inlineTables: 0, sections: 0, diagrams: 0, images: 0, lines: 0, looseLines: 0, emptyHeadings: [], skipped: "" };
    report.sheets.push(rep);
    if (!opts.includeHidden && sheet.state && sheet.state !== "visible") { rep.skipped = `sheet is ${sheet.state}`; return; }
    if (opts.sheets && !opts.sheets.includes(sheet.name)) { rep.skipped = "not asked for"; return; }
    const rows = gridOf(sheet, opts, rep);
    rep.cells = rows.reduce((n, r) => n + r.cells.length, 0);
    const layout = objectsOf(sheet, opts);
    const sequences = recognizeSequences(sheet, { rows, ...layout, isLine: isLineShape, options: opts });
    const sequenceRanges = sequences.regions.map((r) => r.range);
    const tables = recognizeTables(sheet, rows, sequenceRanges);
    const withinSequence = (c) => sequenceRanges.some((r) => c.row >= r.top && c.row <= r.bottom && c.col >= r.left && c.col <= r.right);
    const remainingRows = rows.map((r) => ({ ...r, cells: r.cells.filter((c) => !tables.claimed.has(`${c.row}:${c.col}`)).map((c) => withinSequence(c) ? { ...c, box: false } : c) })).filter((r) => r.cells.length);
    // text that goes on past a recognized table is two runs: what stands above the table and what stands below it
    const blocks = blocksOf(remainingRows).flatMap((block) => {
      if (block.kind !== "text") return [block];
      const runs = [[]];
      for (const row of block.rows) {
        const above = runs[runs.length - 1][runs[runs.length - 1].length - 1];
        if (above && tables.regions.some((r) => r.range.top > above.row && r.range.bottom < row.row)) runs.push([]);
        runs[runs.length - 1].push(row);
      }
      return runs.map((run) => ({ kind: "text", rows: run }));
    });
    const lineOpts = { ...opts, bareNumbers: bareNumbersOf(remainingRows), firstRow: rows[0]?.row };
    for (const region of tables.regions) {
      const rowNumbers = [...new Set(region.cells.map((c) => c.row))].sort((a, b) => a - b);
      blocks.push({ kind: "table", recognition: region, rows: rowNumbers.map((row) => ({ row, cells: region.cells.filter((c) => c.row === row), rev: rows.find((r) => r.row === row)?.rev })) });
    }
    blocks.sort((a, b) => a.rows[0].row - b.rows[0].row);
    rep.recognition = [...sequences.regions.map(({ kind, status, reasons, evidence, range }) => ({ kind, status, reasons, evidence, range })), ...tables.regions.map(({ kind, status, evidence, range }) => ({ kind, status, evidence, range })), ...tables.uncertain, ...sequences.warnings];
    rep.sequences = sequences.regions.filter((r) => r.status === "recognized").length;
    rep.uncertainRegions = rep.recognition.filter((r) => r.status === "uncertain").length;
    const crumb = (path) => [doc, sheet.name, ...path].join(" ＞ ");
    const near = (path) => [sheet.name, ...path.slice(-2)].join(" ＞ ");
    const uid = (type, n) => `${doc}#${si + 1}:${type}:${n}`;
    const anchor = (r1, c1, r2, c2, extra = {}) => ({ sheet_index: si, sheet: sheet.name, rows: [r1, r2], cols: [c1, c2], range: a1(r1, c1, r2, c2), ...extra });
    const mine = [];
    const push = (u) => { u.meta.chars = u.body.length; mine.push(u); };

    // the title block: a run with borders at the very top whose cells are merged over rows (system, document, title, written by)
    let header = "";
    const b0 = blocks[0];
    if (b0 && !b0.recognition && b0.kind === "table" && b0.rows[0].row <= 2 && b0.rows.length <= 3 && b0.rows[0].cells.some((c) => c.bottom > c.row)) {
      header = blocks.shift().rows.map((r) => r.cells.map((c) => c.text).join(" ")).join(" / ");
    }

    // ---- the sheet in reading order: lines, tables, figures
    const items = [];
    blocks.forEach((block, bi) => {
      if (block.kind !== "table") { for (const l of block.lines || linesOf(block.rows, lineOpts)) items.push({ t: "line", ...l }); return; }
      const first = block.rows[0].row;
      let last = block.rows[block.rows.length - 1].row;
      let row = first;
      let caption = "";
      // the line right above is the caption; with an empty row between them only if the line stands alone, not as the
      // last line of what is above it (a source or a remark under the table before)
      const prev = items[items.length - 1];
      const alone = (l) => l.last === first - 1 || !rows.some((r) => r.row === l.row - 1);
      if (prev && prev.t === "line" && !prev.heading && !prev.marker && prev.n <= 2 && prev.last >= first - 2 && prev.last < first && alone(prev) && prev.text.length <= 120 && !isNumeric(prev.text)
        && (!block.recognition || (prev.cols[1] >= block.recognition.range.left && prev.cols[0] <= block.recognition.range.right))) {
        caption = flat(prev.text); row = prev.row; items.pop();
      }
      const notes = [];                            // "※1 ..." lines right below are its notes
      const next = blocks[bi + 1];
      if (next && next.kind === "text" && next.rows[0].row > last && next.rows[0].row <= last + 2) {
        const ls = linesOf(next.rows, lineOpts);
        let k = 0;
        for (; k < ls.length; k++) {
          const l = ls[k];
          const mark = NOTE_MARK.test(l.marker) ? l.marker : (l.text.match(NOTE_MARK) || [""])[0];
          if (mark && !l.heading) notes.push({ mark: mark.replace(/\s+/g, ""), text: l.marker ? l.text : l.text.replace(NOTE_MARK, "").trim(), indent: l.indent, last: l.last });
          else if (notes.length && !l.marker && !l.heading && l.row === notes[notes.length - 1].last + 1 && l.indent > notes[0].indent) {
            const n = notes[notes.length - 1]; n.text += `\n${l.text}`; n.last = l.last;
          } else break;
        }
        if (notes.length) last = notes[notes.length - 1].last;
        next.lines = ls.slice(k);
      }
      items.push({ t: "table", row, first, last, caption, notes, recognition: block.recognition, table: block.recognition ? recognizedTableData(block.recognition) : parseTable(block.rows, opts),
        cols: [Math.min(...block.rows.flatMap((r) => r.cells.map((c) => c.col))), Math.max(...block.rows.flatMap((r) => r.cells.map((c) => c.right)))] });
    });
    const excluded = new Set(sequences.regions.flatMap((r) => r.objectIds));
    const drawn = diagramsOf(sheet, { ...opts, excludeObjectIds: excluded });
    rep.lines = drawn.lines; rep.looseLines = drawn.looseLines; rep.looseLineIds = drawn.looseLineIds;
    const figs = drawn.diagrams.map((d, n) => ({ t: "fig", n: n + 1, d, row: d.rows[0], last: d.rows[1], path: [] }));
    sequences.regions.forEach((recognition) => figs.push({ t: "fig", n: figs.length + 1, recognition, row: recognition.range.top, last: recognition.range.bottom, path: [] }));
    const ordered = [...items, ...figs].sort((a, b) => a.row - b.row || (a.t === "fig") - (b.t === "fig"));

    // ---- the outline: a heading holds what follows it, down to the next heading of its level
    const top = { t: "node", title: "", items: [], col: 0, cls: "" };
    const stack = [top];
    const seen = new Map();      // per column: the kinds of heading in the order they first came
    const outline = [];
    const nodes = [];
    const titleOf = (it) => flat(it.marker ? `${it.marker} ${it.text}` : it.text);
    const headings = ordered.filter((it) => it.t === "line" && it.heading);
    // Headings of one kind in one column are of one level, with two exceptions the numbers show. A number that goes
    // deeper ("8.1" after "8.") stands under the shorter one. And the heading in the first line of a sheet is the
    // title of the sheet, holding the rest, where the next heading of its kind does not go on from its number: a
    // chapter "8. ..." that has the sheet to itself, with its sections "1. ...", "2. ..." written the same way.
    const under = (open, it, numbers) => open.cls === it.heading && open.numbers.length > 0 && (open.numbers.length < numbers.length || open.sheetTitle);
    for (const it of ordered) {
      if (nodes.length && nodes[nodes.length - 1].gap == null) nodes[nodes.length - 1].gap = it.row - nodes[nodes.length - 1].last - 1;
      if (it.t !== "line" || !it.heading) { stack[stack.length - 1].items.push(it); continue; }
      if (!seen.has(it.indent)) seen.set(it.indent, []);
      const order = seen.get(it.indent);
      if (!order.includes(it.heading)) order.push(it.heading);
      const numbers = headingNumbers(it.heading, titleOf(it));
      while (stack.length > 1) {
        const open = stack[stack.length - 1];
        if (open.col > it.indent || (open.col === it.indent && order.indexOf(open.cls) >= order.indexOf(it.heading) && !under(open, it, numbers))) stack.pop(); else break;
      }
      const next = headings.find((h) => h.row > it.row && h.heading === it.heading && h.indent === it.indent);
      const nextNumbers = next ? headingNumbers(next.heading, titleOf(next)) : [];
      const sheetTitle = it === headings[0] && it.row === rows[0]?.row && numbers.length === 1 && nextNumbers.length === 1 && nextNumbers[0] !== numbers[0] + 1;
      const node = { t: "node", title: titleOf(it), col: it.indent, cls: it.heading, numbers, sheetTitle, row: it.row, last: it.last, cols: it.cols, revs: it.revs, items: [] };
      if (stack.length <= 2) outline.push({ depth: stack.length - 1, title: node.title });
      stack[stack.length - 1].items.push(node);
      stack.push(node);
      nodes.push(node);
    }
    for (const node of nodes) {
      if (node.items.length || !(node.gap >= 5)) continue;
      rep.emptyHeadings.push({ title: node.title, row: node.row, emptyRows: node.gap });
      node.items.push({ t: "note", row: node.last + 1, last: node.last + node.gap, cols: node.cols, revs: new Set(),
        text: `（この見出しの下 ${node.gap} 行には文字がありません。図など、取り込まれていない内容があった可能性があります。）` });
    }
    toc.push({ sheet: sheet.name, header, outline });

    // ---- tables: how each reads, and the large ones as units of their own
    let nTable = 0;
    const tableUnit = (it, path) => {
      // a part stands at the rows of its own records; the first one starts at the caption, the last one ends with the notes
      const rowsOf = (r) => r.rows || [r.row, r.last];
      const partRows = (recs, k, n) => [k === 0 || !recs.length ? it.row : rowsOf(recs[0])[0], it.cols[0], k === n - 1 || !recs.length ? it.last : rowsOf(recs[recs.length - 1])[1]];
      const noteText = it.notes.length ? `\n\n${it.notes.map((n) => `${n.mark} ${n.text}`).join("\n")}` : "";
      const head = `${crumb(path)}\n\n`;
      const parts = pack(it.rowLines, opts.maxChars, head.length + it.title.length + 12 + it.headLine.length + noteText.length);
      let offset = 0;
      parts.forEach((part, k) => {
        nTable += 1; rep.tables += 1;
        const recs = it.table.records.slice(offset, offset + part.length); offset += part.length;
        const name = parts.length > 1 ? `${it.title}（${k + 1}/${parts.length}）` : it.title;
        const values = it.labels.map((_, c) => recs.map((r) => r.values[c]).filter(Boolean));
        const keys = values.map((v, c) => ({ c, n: new Set(v).size })).filter((x) => x.n >= Math.max(2, recs.length * 0.6) && !/^(no\.?|ｎｏ\.?|#|項番|番号|変更記号)$/i.test(it.labels[x.c])).slice(0, 2);
        const summary = `${path[path.length - 1] === it.title ? near(path) + name.slice(it.title.length) : `${near(path)} ＞ ${name}`}：列は ${it.labels.join("、")}（${recs.length} 行）。${keys.map((x) => `${it.labels[x.c]}: ${values[x.c].map(flat).join("、")}`).join("。")}`.slice(0, 1200);
        push({ id: uid("table", nTable), type: "table", doc, sheet: sheet.name, path, title: name,
          body: `${head}${path[path.length - 1] === it.title && parts.length === 1 ? "" : `**${name}**\n\n`}${it.headLine}\n${part.join("\n")}${noteText}`,
          search: [summary, ...recs.map((r) => it.sentence(r))],
          anchor: anchor(...partRows(recs, k, parts.length), it.cols[1]),
          meta: { recognition: it.recognition ? { evidence: it.recognition.evidence, status: "recognized" } : undefined, part: parts.length > 1 ? [k + 1, parts.length] : undefined, rows: recs.length, columns: it.labels, notes: it.notes.length || undefined,
            revisions: [...new Set(recs.flatMap((r) => [...r.revs]))].sort((a, b) => a - b), header: header || undefined } });
      });
    };
    const prepare = (node, path) => {
      for (const it of node.items) {
        if (it.t === "node") prepare(it, [...path, it.title]);
        else if (it.t === "fig") it.path = path;
        else if (it.t === "table") {
          const t = it.table;
          // a table nothing names is called after the heading it stands under, and counted where it is not the only one there
          const nth = node.items.filter((x) => x.t === "table").indexOf(it) + 1;
          it.title = it.caption || (node.items[0] === it && node.title) || `${node.title || sheet.name} 表${nth > 1 ? ` ${nth}` : ""}`;
          it.labels = t.columns.map((c) => c.label);
          // a table whose rows each carry a change mark of their own (the change history): the mark is a column
          const marked = t.records.filter((r) => r.revs.size === 1);
          if (t.records.length >= 3 && marked.length >= t.records.length * 0.8 && new Set(marked.map((r) => [...r.revs][0])).size >= marked.length * 0.8) {
            it.labels.push("変更記号");
            for (const r of t.records) r.values.push([...r.revs].map((n) => `*${n}`).join(" "));
          }
          const noteOf = new Map(it.notes.map((n) => [half(n.mark), flat(n.text)]));
          const refs = (v) => (v.match(new RegExp(`[※＊*]\\s*[${DIGITS}]+`, "g")) || []).map((x) => noteOf.get(half(x.replace(/\s+/g, "")))).filter(Boolean);
          it.sentence = (r) => {
            const pairs = r.values.map((v, c) => (v ? `${it.labels[c]}: ${flat(v)}` : "")).filter(Boolean).join("｜");
            const extra = [...new Set(r.values.flatMap(refs))].join(" ");
            return `${it.title}｜${pairs}${extra ? `｜注: ${extra}` : ""}`;
          };
          it.headLine = `| ${it.labels.map(mdCell).join(" | ")} |\n|${it.labels.map(() => "---").join("|")}|`;
          it.rowLines = t.records.map((r) => `| ${r.values.map(mdCell).join(" | ")} |`);
          it.md = `${it.headLine}\n${it.rowLines.join("\n")}`;
          it.big = it.md.length > opts.inlineTableChars;
          it.revs = new Set(t.records.flatMap((r) => [...r.revs]));
          if (it.big) tableUnit(it, path); else rep.inlineTables += 1;
        }
      }
    };
    prepare(top, []);

    // ---- text: the blocks of a node, and nodes packed into units
    const block = (kind, text, it, extra = {}) => ({ kind, text, r1: it.row, r2: it.last ?? it.row, c1: it.cols ? it.cols[0] : null, c2: it.cols ? it.cols[1] : null, revs: it.revs || new Set(), real: 0, ...extra });
    const paragraphs = (lines) => {
      const steps = [...new Set(lines.map((l) => l.indent))].sort((a, b) => a - b);
      const out = [];
      let cur = null;
      for (const l of lines) {
        const depth = steps.indexOf(l.indent);
        const pad = l.marker ? "  ".repeat(Math.min(4, depth)) : depth ? "  " : "";
        const mark = l.marker ? `${BULLET.test(l.marker) ? "-" : l.marker} ` : "";
        const text = pad + mark + l.text.replace(/\n/g, `\n${pad}${mark ? "  " : ""}`);
        if (cur && cur.text.length + text.length > opts.maxChars * 0.6) { out.push(cur); cur = null; }
        if (!cur) cur = block("text", text, l, { revs: new Set(l.revs), real: l.text.length });
        else { cur.text += `\n${text}`; cur.r2 = l.last; cur.real += l.text.length; cur.c1 = Math.min(cur.c1, l.cols[0]); cur.c2 = Math.max(cur.c2, l.cols[1]); for (const r of l.revs) cur.revs.add(r); }
      }
      if (cur) out.push(cur);
      return out;
    };
    // a heading with nothing at all under it is a statement of its own ("10) ... する"): `bare`
    const headBlock = (node, level) => block("head", `${"#".repeat(Math.min(6, level + 2))} ${node.title}`, node, { level, title: node.title, bare: !node.items.length });
    const render = (list, level) => {
      const out = [];
      let para = [];
      const end = () => { if (para.length) out.push(...paragraphs(para)); para = []; };
      for (const it of list) {
        if (it.t === "line") { if (para.length && it.row > para[para.length - 1].last + 1) end(); para.push(it); continue; }
        end();
        if (it.t === "node") out.push(headBlock(it, level + 1), ...render(it.items, level + 1));
        else if (it.t === "note") out.push(block("text", it.text, it));
        else if (it.t === "fig") out.push(block("ref", `（図 ${it.n} は別ユニット）`, it));
        else if (it.big) out.push(block("ref", `（表「${it.title}」は別ユニット）`, it));
        else {
          const notes = it.notes.length ? `\n\n${it.notes.map((n) => `${n.mark} ${n.text}`).join("\n")}` : "";
          out.push(block("table", `${it.caption ? `**${it.caption}**\n\n` : ""}${it.md}${notes}`, it,
            { search: it.table.records.map((r) => it.sentence(r)).join("\n"), real: it.md.length }));
        }
      }
      end();
      return out;
    };
    const sizeOf = (bs) => bs.reduce((n, b) => n + b.text.length + 2, 0);
    const pending = [];
    const section = (path, node, bs, withHeading) => {
      if (!bs.some((x) => x.kind === "text" || x.kind === "table" || x.bare)) return;      // nothing but headings and pointers to other units
      pack(bs.map((b, i) => ({ length: b.text.length, i })), opts.maxChars, crumb(path).length + 12).forEach((part, k) => {
        const own = part.map((p) => bs[p.i]);
        const atHeading = withHeading && k === 0;       // of a text in several parts, the first one starts at the heading's row
        const spot = [...own, ...(atHeading && node.row ? [{ r1: node.row, r2: node.last, c1: node.cols[0], c2: node.cols[1] }] : [])].filter((b) => b.c1 != null);
        // search lines: what stands under one heading, with the headings above it
        const search = [];
        const local = [];
        let buf = [];
        const flush = () => {
          if (!buf.length) return;
          const lead = [near(path), ...local.map((h) => h.title)].join(" ＞ ");
          for (const piece of pack(buf, opts.lineChars)) search.push(`${lead}\n${piece.join("\n")}`);
          buf = [];
        };
        for (const b of own) {
          if (b.kind === "head") { flush(); while (local.length && local[local.length - 1].level >= b.level) local.pop(); local.push(b); if (b.bare) buf.push(b.title); }
          else if (b.kind !== "ref") buf.push(...(b.search || b.text).split("\n"));
        }
        flush();
        if (!search.length) search.push([near(path), ...local.map((h) => h.title)].join(" ＞ "));
        pending.push({ path, text: own.map((b) => b.text).join("\n\n"), search,
          rows: [Math.min(...spot.map((b) => b.r1)), Math.max(...spot.map((b) => b.r2))], cols: [Math.min(...spot.map((b) => b.c1)), Math.max(...spot.map((b) => b.c2))],
          revs: [...new Set([...own.flatMap((b) => [...b.revs]), ...(atHeading && node.revs ? [...node.revs] : [])])].sort((a, b) => a - b) });
      });
    };
    const emit = (node, path) => {
      // one heading and nothing beside it: the unit is that heading's, and says so in its first line
      if (node.items.length === 1 && node.items[0].t === "node" && node.items[0].items.length) { emit(node.items[0], [...path, node.items[0].title]); return; }
      const all = render(node.items, 0);
      const head = crumb(path).length + 12;
      if (head + sizeOf(all) <= opts.maxChars || !node.items.some((x) => x.t === "node")) { section(path, node, all, true); return; }
      // too long for one unit: its own text and its children, the small ones side by side, the long ones on their own
      const segs = [];
      for (const it of node.items) {
        if (it.t === "node") segs.push({ node: it });
        else if (segs.length && segs[segs.length - 1].own) segs[segs.length - 1].own.push(it);
        else segs.push({ own: [it] });
      }
      for (const s of segs) s.blocks = s.node ? [headBlock(s.node, 1), ...render(s.node.items, 1)] : render(s.own, 0);
      const groups = [[]];
      let size = head;
      for (const s of segs) {
        const sz = sizeOf(s.blocks);
        const alone = s.node && head + sz > opts.maxChars;
        if (groups[groups.length - 1].length && (alone || size + sz > opts.maxChars || size - head >= opts.targetChars)) { groups.push([]); size = head; }
        groups[groups.length - 1].push(s); size += sz;
        if (alone) { groups.push([]); size = head; }
      }
      groups.filter((g) => g.length).forEach((g, k) => {
        if (g.length === 1 && g[0].node && g[0].node.items.length) emit(g[0].node, [...path, g[0].node.title]);
        else section(path, node, g.flatMap((s) => s.blocks), k === 0);
      });
    };
    emit(top, []);
    // units of one heading that came out in several pieces say so
    const pieces = new Map();
    for (const p of pending) { const key = p.path.join("\u0001"); pieces.set(key, (pieces.get(key) || 0) + 1); }
    const at = new Map();
    pending.forEach((p, n) => {
      const key = p.path.join("\u0001");
      at.set(key, (at.get(key) || 0) + 1);
      const part = pieces.get(key) > 1 ? [at.get(key), pieces.get(key)] : undefined;
      const mark = part ? `（${part[0]}/${part[1]}）` : "";
      rep.sections += 1;
      push({ id: uid("section", n + 1), type: "section", doc, sheet: sheet.name, path: p.path, title: (p.path[p.path.length - 1] || sheet.name) + mark,
        body: `${crumb(p.path)}${mark}\n\n${p.text}`, search: p.search,
        anchor: anchor(p.rows[0], p.cols[0], p.rows[1], p.cols[1]), meta: { part, revisions: p.revs, header: header || undefined } });
    });

    // ---- diagrams, then what the drawing layer holds besides them
    for (const f of figs) {
      if (f.recognition) {
        const r = f.recognition, name = `図 ${f.n}`, source = r.range, recognized = r.status === "recognized";
        const sourceTexts = [...r.raw.cells.map((c) => c.text), ...r.raw.objects.map((o) => o.text).filter(Boolean)];
        const labels = new Set([...(r.participants || []).map((p) => p.label), ...(r.messages || []).map((m) => m.label)]);
        const annotations = [...new Set(sourceTexts.filter((t) => !labels.has(t.trim())))];
        const body = `${crumb(f.path)}\n\n**${name}**\n\n` + (recognized
          ? `\`\`\`mermaid\n${sequenceMermaid(r)}\n\`\`\`${annotations.length ? `\n\n${annotations.join("\n\n")}` : ""}`
          : `${ragMessage(opts.language, "sourcePreserved")}\n\n${sourceTexts.join("\n\n")}\n\n${r.objectIds.map((id) => `- ${id}`).join("\n")}`);
        push({ id: uid(recognized ? "sequence" : "source-region", f.n), type: recognized ? "diagram" : "source-region", doc, sheet: sheet.name, path: f.path, title: name, body,
          search: recognized ? [...r.messages.map((m) => `${r.participants.find((p) => p.id === m.from).label} → ${r.participants.find((p) => p.id === m.to).label}: ${m.label}`), ...annotations] : sourceTexts,
          anchor: anchor(source.top, source.left, source.bottom, source.right, { objects: r.objectIds }),
          meta: { diagram_type: recognized ? "sequence" : undefined, recognition: { kind: r.kind, status: r.status, evidence: r.evidence, reasons: r.reasons },
            participants: r.participants, messages: r.messages, source: r.raw } });
        if (recognized) rep.diagrams++;
        continue;
      }
      const d = f.d;
      rep.diagrams += 1;
      const name = `図 ${f.n}`;
      const guessed = d.edges.filter((e) => e.guessed).length;
      const holders = d.nodes.filter((n) => d.nodes.some((k) => d.parent.get(k) === n));
      const unnamed = d.nodes.filter((n) => n.picture && !n.label).length;
      const body = `${crumb(f.path)}\n\n**${name}**（図形 ${d.nodes.length}、接続 ${d.edges.length}）\n\n\`\`\`mermaid\n${mermaidOf(d)}\n\`\`\``
        + (guessed ? `\n\n注: 接続 ${guessed} 本は線の端の位置から推定しました。` : "")
        + (unnamed ? `\n\n注: 画像 ${unnamed} 点は内容を解析していません（名前のみ）。` : "");
      push({ id: uid("diagram", f.n), type: "diagram", doc, sheet: sheet.name, path: f.path, title: name, body,
        search: [`${near(f.path)} ＞ ${name}：${d.nodes.map((n) => flat(nodeLabel(n))).join("、")}`,
          ...d.edges.map((e) => `${name}｜${edgeSentence(e)}`),
          ...holders.map((h) => `${name}｜${flat(nodeLabel(h))} の中: ${d.nodes.filter((k) => d.parent.get(k) === h).map((k) => flat(nodeLabel(k))).join("、")}`)],
        anchor: anchor(d.rows[0], d.cols[0], d.rows[1], d.cols[1], { objects: [...d.nodes.map((n) => n.id), ...d.edges.flatMap((e) => e.objectIds || [e.id])] }),
        meta: { nodes: d.nodes.length, edges: d.edges.length, guessed_edges: guessed || undefined, declared_labels: d.edges.filter((e) => e.declared).length || undefined, unread_pictures: unnamed || undefined, header: header || undefined } });
    }
    mine.sort((a, b) => a.anchor.rows[0] - b.anchor.rows[0]);          // in reading order
    if (drawn.texts.length) {
      const body = `${crumb([])}\n\n**図形内のテキスト**\n\n${drawn.texts.map((n) => `- ${textOf(n).replace(/\n/g, " / ")}`).join("\n")}`;
      push({ id: uid("shapes", 1), type: "shape-text", doc, sheet: sheet.name, path: [], title: "図形内のテキスト", body,
        search: [`${sheet.name} ＞ 図形内のテキスト\n${drawn.texts.map((n) => flat(textOf(n))).join("\n")}`],
        anchor: anchor(1, 1, sheet.rowCount || 1, sheet.colCount || 1, { objects: drawn.texts.map((n) => n.id) }), meta: { shapes: drawn.texts.length } });
    }
    drawn.pictures.forEach((n, k) => {
      rep.images += 1;
      push({ id: uid("image", k + 1), type: "image", doc, sheet: sheet.name, path: [], title: n.label || n.name || `画像 ${k + 1}`,
        body: `${crumb([])}\n\n**${n.label || n.name || "画像"}**（画像 ${Math.round(n.w)}×${Math.round(n.h)}、内容は未解析）`, search: [],
        anchor: anchor(n.row, n.col, n.row, n.col, { objects: [n.id], asset: typeof n.picture === "string" ? n.picture : undefined }),
        meta: { needs_vision: true } });
    });
    units.push(...mine);
  });

  // ---- the document itself: what it is and what is in it
  if (toc.length) {
    const lines = (deep) => toc.flatMap((t) => [`- ${t.sheet}${t.header ? `（${t.header}）` : ""}`, ...t.outline.filter((o) => o.depth <= deep).map((o) => `${"  ".repeat(o.depth + 1)}- ${o.title}`)]);
    let list = lines(1);
    if (list.join("\n").length > opts.maxChars) list = lines(0);
    let text = list.join("\n");
    if (text.length > opts.maxChars) text = `${text.slice(0, opts.maxChars)}\n…`;
    const body = `${doc}\n\n**構成**\n\n${text}`;
    units.unshift({ id: `${doc}#0:document:1`, type: "document", doc, sheet: "", path: [], title: doc, body,
      // a sheet under one title (a chapter that has the sheet to itself) is found by the headings under that title too
      search: pack(toc.map((t) => { const heads = t.outline.filter((o) => o.depth <= (t.outline.filter((x) => x.depth === 0).length === 1 ? 1 : 0)).map((o) => o.title).join("、"); return `${t.sheet}${t.header ? `（${t.header}）` : ""}${heads ? `：${heads}` : ""}`.slice(0, 300); }), 700)
        .map((piece) => `${doc} ＞ ${piece.join(" ／ ")}`),
      anchor: { sheet_index: -1, sheet: "", rows: [1, 3], cols: [1, 1], range: "" }, meta: { sheets: toc.length, chars: body.length } });
  }
  assignUnitKeys(units);
  report.units = units.length;
  return { units, report };
}

/**
 * Gives every unit its key: where it stands in the document by its names (the sheet, the headings above it, its
 * kind and its title). The id counts sheets and units, so a sheet or a table added before a unit gives it another
 * id although nothing in it changed. The key stays, and tells one unit in two versions of a workbook from a new one
 * (compare.js). Units with the same names are told apart by their order: " #2", " #3".
 */
export function assignUnitKeys(units) {
  const seen = new Map();
  units.forEach((unit, i) => {
    const names = unit.type === "document" ? ["document"] : [unit.sheet, ...(unit.path || []), unit.type, unit.title];
    const base = names.map((name) => String(name ?? "").replace(/\s+/g, " ").trim()).join(" ＞ ");
    const n = (seen.get(base) || 0) + 1;
    seen.set(base, n);
    const { id, ...rest } = unit;
    delete rest.key;
    units[i] = { id, key: n > 1 ? `${base} #${n}` : base, ...rest };
  });
  return units;
}

/**
 * Checks the export against the workbook: every cell text has to be found in the body of a unit that covers its row.
 * A heading whose parts became units of their own stands in their first line only, not at its row: `elsewhere`
 * counts the texts found that way, in another unit of the sheet. Returns per sheet {sheet, cells, elsewhere, missing: [{row, col, text}]}.
 */
export function coverageOf(model, units, options = {}) {
  const opts = { ...DEFAULTS, ...options };
  const norm = (s) => String(s).replace(/\\\|/g, "|").replace(/<br\/?>/g, "").replace(/\s+/g, "");
  const docBody = norm(units.filter((u) => u.type === "document").map((u) => u.body).join(""));
  const out = [];
  model.sheets.forEach((sheet, si) => {
    if (!opts.includeHidden && sheet.state && sheet.state !== "visible") return;
    if (opts.sheets && !opts.sheets.includes(sheet.name)) return;
    const rows = gridOf(sheet, opts, { struck: 0, hidden: 0, dropped: 0, lineNumberColumns: [], revisionColumns: [] });
    const byRow = new Map();
    const bodies = [];
    for (const u of units) {
      if (u.anchor.sheet_index !== si || u.type === "image") continue;
      const body = norm(u.body);
      bodies.push(body);
      for (let r = u.anchor.rows[0]; r <= u.anchor.rows[1]; r++) { if (!byRow.has(r)) byRow.set(r, []); byRow.get(r).push(body); }
    }
    const missing = [];
    let cells = 0;
    let elsewhere = 0;
    for (const row of rows) {
      for (const c of row.cells) {
        cells += 1;
        if (BULLET.test(c.text) || /^(〃|同上)$/.test(c.text)) continue;
        const want = norm(c.text);
        if ((byRow.get(row.row) || []).some((b) => b.includes(want)) || (row.row <= 3 && docBody.includes(want))) continue;
        if (bodies.some((b) => b.includes(want))) { elsewhere += 1; continue; }
        missing.push({ row: row.row, col: c.col, text: c.text.slice(0, 60) });
      }
    }
    out.push({ sheet: sheet.name, cells, elsewhere, missing });
  });
  return out;
}

/** The units as one Markdown text, for reading and for systems that only take a file: units are separated by `separator`. */
export function unitsToMarkdown(units, separator = "\n\n<!-- cws-unit -->\n\n") {
  return units.filter((u) => u.type !== "image").map((u) => u.body).join(separator) + "\n";
}
