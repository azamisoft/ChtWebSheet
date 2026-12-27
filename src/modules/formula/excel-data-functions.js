import { CellError, EmptyValue } from "hyperformula";

// Service formulas are never allowed to send a workbook to a remote URL
// on open. An explicit local table supplies the records for offline use.
// Compile a real structured reference so edits, refreshes and inserts
// invalidate dependents through the same graph as ordinary formulas.
const sources = new Map([
  ["STOCKHISTORY", "CWS_StockHistory"],
  ["TRANSLATE", "CWS_Translations"],
  ["DETECTLANGUAGE", "CWS_Translations"],
  ["RTD", "CWS_RTD"],
]);
export function boundService(name, model) {
  const table = sources.get(name);
  if (!table) return;
  if (
    model.sheets.some((sheet) =>
      sheet.tables?.some((t) => (t.displayName || t.name)?.toUpperCase() === table.toUpperCase()),
    )
  )
    return "CWS" + name + "(" + table + "[#All],";
}
const empty = (v) => v === EmptyValue || v == null || v === "";
const plain = (v) => (empty(v) ? "" : (v.val ?? v));
const key = (v) => String(plain(v)).trim().toUpperCase();
const day = 86400000;

function stock(rows, args, api) {
  const date1904 = api.model()?.workbookProperties?.date1904;
  const offset = date1904 ? 24107 : 25569;
  const serial = (value) => {
    const raw = plain(value);
    if (typeof raw === "number") return Math.floor(raw);
    if (!/^\d{4}-\d\d-\d\d$/.test(raw)) return NaN;
    const ms = Date.parse(raw);
    if (!Number.isFinite(ms) || new Date(ms).toISOString().slice(0, 10) !== raw) return NaN;
    return ms / day + offset - (!date1904 && raw < "1900-03-01" ? 1 : 0);
  };
  const [symbol, start, end, step, heading, ...fields] = args;
  const first = serial(start),
    last = empty(end) ? first : serial(end);
  const interval = empty(step) ? 0 : Number(step),
    headers = empty(heading) ? 1 : Number(heading);
  if (
    !key(symbol) ||
    !Number.isFinite(first) ||
    !Number.isFinite(last) ||
    last < first ||
    ![0, 1, 2].includes(interval) ||
    ![0, 1, 2].includes(headers)
  )
    return api.valueError();
  const names = ["Date", "Close", "Open", "High", "Low", "Volume"];
  const cols = fields.length ? fields.map((v) => (empty(v) ? NaN : Number(plain(v)))) : [0, 1];
  if (cols.some((n) => !Number.isInteger(n) || !names[n])) return api.valueError();
  const groups = new Map();
  for (const row of rows) {
    if (key(row.SYMBOL) !== key(symbol)) continue;
    const date = serial(row.DATE);
    if (!Number.isFinite(date) || date < first || date > last) continue;
    const d = new Date((date - offset + (!date1904 && date < 60 ? 1 : 0)) * day);
    const period =
      interval === 2 ? date - d.getUTCDate() + 1 : interval === 1 ? date - ((d.getUTCDay() + 6) % 7) : date;
    const bucket = groups.get(period) || new Map();
    if (bucket.has(date)) return api.valueError();
    bucket.set(date, row);
    groups.set(period, bucket);
  }
  if (!groups.size) return api.notFound();
  const output = [];
  if (headers === 2) output.push(cols.map((_, i) => (i ? "" : String(symbol))));
  if (headers) output.push(cols.map((n) => names[n]));
  for (const [period, bucket] of [...groups].sort(([a], [b]) => a - b)) {
    const days = [...bucket.keys()].sort((a, b) => a - b);
    output.push(
      cols.map((n) => {
        if (!n) return interval === 2 ? period : days[0];
        const data = days.map((d) => plain(bucket.get(d)[names[n].toUpperCase()]));
        const error = data.find((v) => v instanceof CellError);
        if (error) return error;
        if (!data.every(Number.isFinite)) return api.notFound();
        if (n === 1) return data.at(-1);
        if (n === 2) return data[0];
        if (n === 3) return Math.max(...data);
        if (n === 4) return Math.min(...data);
        return data.reduce((a, b) => a + b, 0);
      }),
    );
  }
  return output;
}

export function registerDataFunctions(add, api) {
  for (const name of sources.keys()) {
    add(
      "CWS" + name,
      [api.rangeType, api.any],
      ([input, ...args]) => {
        const [header, ...data] = input.data;
        const keys = header.map(key);
        if (new Set(keys).size !== keys.length) return api.valueError();
        const rows = data.map((values) => Object.fromEntries(keys.map((k, i) => [k, values[i]])));
        const error = args.find((v) => v instanceof CellError);
        if (error) return error;
        if (name === "STOCKHISTORY") return stock(rows, args, api);
        const [text, source, language] = args;
        if (name === "RTD") {
          if (args.length < 3) return api.valueError();
          const matches = rows.filter(
            (row) =>
              key(row.PROGID) === key(text) &&
              key(row.SERVER) === key(source) &&
              args.slice(2).every((v, i) => plain(row["TOPIC" + (i + 1)]) === plain(v)) &&
              !keys.some((k) => /^TOPIC\d+$/.test(k) && +k.slice(5) > args.length - 2 && !empty(row[k])),
          );
          return matches.length === 1 && !empty(matches[0].VALUE) ? plain(matches[0].VALUE) : api.notFound();
        }
        if (args.length > (name === "DETECTLANGUAGE" ? 1 : 3)) return api.valueError();
        const target = key(language) || key(globalThis.document?.documentElement?.lang).split("-")[0];
        const detect = name === "DETECTLANGUAGE";
        const matches = rows.filter(
          (row) =>
            plain(row.TEXT) === plain(text) &&
            (detect || ((empty(source) || key(source) === key(row.SOURCE)) && key(row.TARGET) === target)),
        );
        const values = new Set(matches.map((row) => plain(detect ? row.SOURCE : row.TRANSLATION)));
        return values.size === 1 && !values.has("") ? [...values][0] : api.notFound();
      },
      { repeatLastArgs: 1, vectorizationForbidden: true },
    );
  }
}
