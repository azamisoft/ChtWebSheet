// Independent checks for the synthetic 9e0bab1 workbooks. Do not import
// production formula code or learn any expectations from saved results.
import { column } from "./excel-editor.mjs";

const sum = (xs) => xs.reduce((s, x) => s + x, 0);
const copies = (cols, values) => Object.assign({}, ...[...cols].map((c) => column(c, values)));
const numbers = (n) => Array.from({ length: n }, (_, i) => i + 1);

function aggregate(value, compact) {
  const a = [10, 90];
  if (typeof value === "number") a.push(value);
  const n = a.length,
    total = sum(a),
    mean = total / n;
  const product = a.reduce((s, x) => s * x, 1);
  const squares = sum(a.map((x) => x * x));
  const dev = sum(a.map((x) => (x - mean) ** 2));
  const variance = dev / (n - 1);
  const median = n === 2 ? mean : 90;
  const geo = product ** (1 / n);
  const maximum = Math.max(...a);
  if (compact)
    return [total, squares, mean, dev, Math.sqrt(variance), geo, n, 10, maximum, product, median, variance];
  return [
    total,
    mean,
    n,
    squares,
    product,
    maximum,
    median,
    Math.sqrt(variance),
    10,
    geo,
    variance,
    dev,
    value === null ? 2 : 3,
    true,
  ];
}

function named(name, pass) {
  if (name === "named") {
    // J is a literal numeric string, E:I are references to text. Entering
    // the same text in the editor is a no-op on the imported text cell.
    return { ...copies("EFGHI", aggregate("400", true)), ...column("J", aggregate(400, true)) };
  }
  const original = { text: "400", bool: true, label: "Header", empty: null, numeric: 400 }[name.slice(4)];
  const v = pass ? (original === 400 ? "400" : 401) : original;
  const text = typeof v === "string",
    bool = v === true,
    numeric = typeof v === "number";
  return {
    ...copies("CDEFG", aggregate(v)),
    ...copies("HI", [
      bool ? 4 : text ? 2 : 1,
      text,
      bool,
      v === null,
      4,
      1,
      1,
      1,
      numeric ? v : 0,
      numeric ? "OVER" : "OK",
      numeric ? 100 + v : 100,
      false,
      numeric,
      +numeric,
    ]),
  };
}

function areas(name, pass) {
  const h = name.endsWith("single") ? 1 : 3;
  const w = name.endsWith("rect") ? 2 : 1;
  const count = h * w;
  if (name.startsWith("offset-")) {
    // Moving two columns right also includes E4:E6, computed by
    // ROWS, COLUMNS and SUM in this same workbook.
    const base = w === 2 ? 420 : h === 3 ? 60 : 10;
    const table = [
      [10, 110, 11, h],
      [20, 120, 22, w],
      [30, 130, 33, base],
    ];
    const rect = (x, rows, cols) => sum(table.slice(0, rows).flatMap((a) => a.slice(x, x + cols)));
    const n = 1 + pass;
    const total = rect(0, h, w);
    return copies("EF", [
      true,
      4,
      2,
      h,
      w,
      total,
      "$B$4",
      total,
      rect(n, h, w),
      rect(1, h, w),
      rect(n, n, n),
      rect(n, 1, 1),
      total,
      total,
    ]);
  }
  const first = pass ? 23 : 10;
  const total = first + (h === 3 ? 50 : 0) + (w === 2 ? 360 : 0);
  const moved = h === 3 ? 360 : 110;
  const full = first + 410;
  return {
    ...copies("DE", [
      true,
      2,
      1,
      h,
      w,
      total,
      first,
      total,
      count,
      total / count,
      moved,
      first,
      moved,
      total,
    ]),
    ...copies("GH", [
      total,
      count,
      full,
      total,
      20,
      total,
      total,
      count,
      true,
      total,
      full,
      "$A$2",
      count,
      pass || w > 1 ? "#N/A" : 1,
    ]),
  };
}

function ranks(name, pass) {
  const a = {
    rank: [10, 20, 30, 40],
    ties: [10, 10, 20, 30, 30, 40, 40],
    pct: [1, 1, 1, 2, 3, 4, 8, 11, 12, 13],
  }[name];
  const distinct = [...new Set(a)];
  const low = distinct[0],
    high = distinct.at(-1);
  const queries = [
    pass ? distinct[1] : low,
    high,
    distinct[1],
    distinct.at(-2),
    low - 1,
    high + 1,
    (low + distinct[1]) / 2,
    (high + distinct.at(-2)) / 2,
    ...distinct.slice(2, -2),
  ];
  const pct = (x, exclusive) => {
    if (x < low || x > high) return "#N/A";
    const next = a.findIndex((v) => v >= x);
    const pos = next - (x === a[next] ? 0 : (a[next] - x) / (a[next] - a[next - 1]));
    return Math.trunc((1e5 * (pos + Number(exclusive))) / (a.length + (exclusive ? 1 : -1))) / 1e5;
  };
  const exc = queries.map((x) => pct(x, true));
  return {
    ...column("E", exc),
    ...column(
      "F",
      queries.map((x) => pct(x, false)),
    ),
    ...column(
      "G",
      queries.map((x) => (a.includes(x) ? 1 + (a.indexOf(x) + a.lastIndexOf(x)) / 2 : "#N/A")),
    ),
    ...column(
      "H",
      queries.map((x) => (a.includes(x) ? 1 + a.indexOf(x) : "#N/A")),
    ),
    ...column(
      "I",
      exc.map((x) => (x === "#N/A" ? "ERR" : x)),
    ),
  };
}

// Follow the cash flows one payment at a time, independently of FV or PMT.
function schedule(rate, due) {
  const payment = -120000 / sum(numbers(12).map((i) => (1 + rate) ** (Number(due) - i)));
  let balance = 120000;
  const ip = [],
    pp = [];
  for (let i = 0; i < 12; i++) {
    const interest = due && !i ? 0 : -rate * balance;
    ip.push(interest);
    pp.push(payment - interest);
    balance += pp[i];
  }
  return { payment, ip, pp };
}

function loans(name, pass) {
  const switching = name === "switch";
  const rate = pass && !switching ? 0.02 : 0.01;
  const { payment, ip, pp } = schedule(rate, switching ? !pass : name === "loan-1");
  if (switching) return { E2: ip[1], G3: -120000, G5: -120000, G8: 0, G9: "OK" };
  const running = (a) => numbers(12).map((n) => sum(a.slice(0, n)));
  const extra = [...running(ip), ...running(pp), ...Array(12).fill(0)];
  return {
    ...column("E", [...ip, "#NUM!", "#NUM!"]),
    ...column("F", [...pp, "#NUM!", "#NUM!"]),
    ...column("G", [
      payment,
      sum(ip),
      -120000,
      sum(ip),
      -120000,
      sum(ip),
      0,
      0,
      "OK",
      -120000 * rate,
      -(120000 + payment) * rate,
      0,
      120000,
      12,
    ]),
    ...column("H", extra.slice(0, 14)),
    ...column("I", extra.slice(14, 28)),
    ...column("J", extra.slice(28)),
  };
}

function cumulative(name, pass) {
  const type = name === "cumprinc" ? "pp" : "ip";
  const a = schedule(0.01, false)[type],
    b = schedule(0.01, true)[type];
  const results = [...Array(10).fill("#NUM!"), b[0], b[1], a[0], a[1]];
  if (pass) results[0] = sum(a);
  return {
    ...column("E", results),
    ...column(
      "F",
      results.map((x) => (x === "#NUM!" ? -99 : x)),
    ),
    ...column(
      "G",
      results.map((x) => x === "#NUM!"),
    ),
  };
}

export function expected(name, pass) {
  if (name.startsWith("bond-")) return bond(name, pass);
  if (name.startsWith("cum")) return cumulative(name, pass);
  if (name.startsWith("loan") || name === "switch") return loans(name, pass);
  if (name.startsWith("area-") || name.startsWith("offset-")) return areas(name, pass);
  if (name.startsWith("ref-") || name === "named") return named(name, pass);
  return ranks(name, pass);
}

// Explicit calendars make a lost February or month-end anchor observable.
// Each entry is [settlement, previous coupon, next coupon, remaining payments].
const calendars = {
  aug: [
    [20250829, 20250228, 20250831, 5],
    [20250831, 20250831, 20260228, 4],
  ],
  month: [
    [20250502, 20250228, 20250831, 5],
    [20250830, 20250228, 20250831, 5],
  ],
  aug30: [
    [20250502, 20250228, 20250830, 5],
    [20250829, 20250228, 20250830, 5],
  ],
  feb: [
    [20250401, 20250228, 20250831, 4],
    [20250830, 20250228, 20250831, 4],
  ],
  leap: [
    [20240228, 20230831, 20240229, 4],
    [20240302, 20240229, 20240831, 3],
  ],
  quarter: [
    [20250415, 20250331, 20250630, 7],
    [20250630, 20250630, 20250930, 6],
  ],
  regular: [
    [20250415, 20241215, 20250615, 4],
    [20250615, 20250615, 20251215, 3],
  ],
  single: [
    [20260415, 20260115, 20260715, 1],
    [20260615, 20260115, 20260715, 1],
  ],
  "single-year": [
    [20260115, 20250715, 20260715, 1],
    [20260515, 20250715, 20260715, 1],
  ],
};
const serial = (d) =>
  Date.UTC(Math.trunc(d / 10000), (Math.trunc(d / 100) % 100) - 1, d % 100) / 86400000 + 25569;
export const settlement = (name, pass) => serial(calendars[name.slice(5)][pass][0]);

function bond(name, pass) {
  const [s, p, n, count] = calendars[name.slice(5)][pass];
  const frequency = name === "bond-quarter" ? 4 : name === "bond-single-year" ? 1 : 2;
  const coupon = 6 / frequency;
  const results = {};
  const day = (d) => Math.min(30, d % 100);
  // February dates in the calendars that begin a US 30/360 period are
  // always the last day of February, including the leap year.
  const startDay = (d) => (Math.trunc(d / 100) % 100 === 2 ? 30 : day(d));
  const months = (d) => 12 * Math.trunc(d / 10000) + (Math.trunc(d / 100) % 100);
  for (const [basis, c] of [..."EFGHI"].entries()) {
    const days = basis === 1 ? serial(n) - serial(p) : (basis === 3 ? 365 : 360) / frequency;
    const d360 = (a, b) =>
      30 * (months(b) - months(a)) +
      (basis === 0 ? (a === b ? 0 : (startDay(a) < 30 ? b % 100 : day(b)) - startDay(a)) : day(b) - day(a));
    const elapsed = basis === 0 || basis === 4 ? d360(p, s) : serial(s) - serial(p);
    const left = basis === 0 ? days - elapsed : basis === 4 ? d360(s, n) : serial(n) - serial(s);
    const accrued = (coupon * elapsed) / days;
    // k is measured from the previous coupon. Shift the cash flows by the
    // fraction already earned, including on Actual/360 and Actual/365.
    const flows = numbers(count).map((k) => [k - elapsed / days, coupon + (k === count ? 100 : 0)]);
    const pv = (yieldRate) => sum(flows.map(([t, cash]) => cash / (1 + yieldRate / frequency) ** t));
    const value = (yieldRate) =>
      count === 1 ? (100 + coupon) / (1 + (yieldRate / frequency) * (1 - elapsed / days)) : pv(yieldRate);
    // Solve against the independent clean quote of 99 using a numerical
    // derivative, rather than only inverting a price generated by CWS.
    let y = 0.08;
    for (let i = 0; i < 12; ++i) {
      const slope = (value(y + 1e-6) - value(y - 1e-6)) / 2e-6;
      y -= (value(y) - 99 - accrued) / slope;
    }
    const dur =
      sum(flows.map(([t, cash]) => (t * cash) / (1 + 0.08 / frequency) ** t)) / pv(0.08) / frequency;
    Object.assign(
      results,
      column(c, [
        serial(p),
        serial(n),
        count,
        elapsed,
        days,
        left,
        value(0.08) - accrued,
        y,
        dur,
        dur / (1 + 0.08 / frequency),
        p % 100,
        n % 100,
        serial(n) - serial(s) <= 3 ? "DUE" : "WAIT",
        0.08,
      ]),
    );
  }
  return results;
}
