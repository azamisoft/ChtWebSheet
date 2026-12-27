// Independent oracles for the 360fe21 workbooks. Build numeric populations
// from the known records, not from the editor's saved values or parser.
const total = (a) => a.reduce((s, v) => s + v, 0);
const mean = (a) => total(a) / a.length;
const sq = (x) => x * x;
const product = (a) => a.reduce((p, v) => p * v, 1);
const div = "#DIV/0!",
  value = "#VALUE!",
  na = "#N/A",
  num = "#NUM!";
const repeat = (a, n) => Array.from({ length: n }, () => a).flat();
export const grid = (list) =>
  Object.fromEntries(list.map((v, i) => ["EFGHIJK"[Math.floor(i / 14)] + (1 + (i % 14)), v]));

function moments(a) {
  const n = a.length,
    dev = a.map((x) => x - mean(a)),
    ss = total(dev.map(sq)),
    variance = ss / (n - 1),
    sd = Math.sqrt(variance);
  const z = dev.map((d) => d / sd);
  const skew = (total(z.map((x) => x ** 3)) * n) / ((n - 1) * (n - 2));
  const kurt =
    (total(z.map((x) => x ** 4)) * n * (n + 1)) / ((n - 1) * (n - 2) * (n - 3)) -
    (3 * sq(n - 1)) / ((n - 2) * (n - 3));
  return { sd, variance, ss, skew, kurt, pop: ss / n, abs: mean(dev.map(Math.abs)) };
}
function statistics(a, all, countA) {
  const { sd, variance, ss, skew, kurt, pop, abs } = moments(a);
  const withText = moments(all);
  const sorted = [...a].sort((x, y) => x - y);
  const mid = (a.length - 1) / 2;
  const median = (sorted[Math.floor(mid)] + sorted[Math.ceil(mid)]) / 2;
  return [
    total(a),
    Math.min(...a),
    Math.max(...a),
    a.length,
    countA,
    mean(a),
    median,
    product(a),
    sd,
    Math.sqrt(pop),
    variance,
    pop,
    product(a) ** (1 / a.length),
    1 / mean(a.map((x) => 1 / x)),
    ss,
    abs,
    kurt,
    skew,
    total(a.map(sq)),
    mean(all),
    Math.min(...all),
    Math.max(...all),
    withText.variance,
    withText.pop,
    withText.sd,
    Math.sqrt(withText.pop),
    na,
  ];
}
// Closed form least squares, with exact integer raw sums for these inputs.
function paired(y, x, target = 6) {
  const n = y.length,
    sx = total(x),
    sy = total(y),
    xx = total(x.map(sq)),
    yy = total(y.map(sq)),
    xy = total(y.map((v, i) => v * x[i]));
  const a = n * xx - sx * sx,
    b = n * yy - sy * sy,
    c = n * xy - sx * sy;
  const corr = c / Math.sqrt(a * b),
    slope = c / a,
    intercept = (sy - slope * sx) / n;
  const forecast = slope * target + intercept;
  return [
    corr,
    corr,
    c / (n * n),
    c / (n * n),
    c / (n * (n - 1)),
    slope,
    intercept,
    sq(corr),
    Math.sqrt((a * b - c * c) / (n * a * (n - 2))),
    xx + yy - 2 * xy,
    yy - xx,
    yy + xx,
    forecast,
    forecast,
  ];
}

function pairChecks(kind, phase) {
  const p = phase ? 30 : 20;
  const clean = kind === "clean",
    error = kind === "err";
  const y = clean ? [10, p, 40, 50, 90, 100] : [10, p, 50, 90, 100];
  const x = clean ? [1, 2, 3, 5, 9, 10] : [1, 2, 5, 9, 10];
  const all = clean || kind === "empty" ? y : [...y, kind === "logic" ? 1 : 0];
  const both = (l, r) => {
    if (error) return [...Array(15).fill(div), -99];
    const stats = paired(l, r);
    return [...stats, total(l.map((v, i) => v * r[i])), stats[0]];
  };
  const s = statistics(y, all, kind === "empty" ? 5 : 6);
  const extra = [3, 90, p, s[6], s[6], mean(y.slice(1, -1)), y.length, total(y), mean(y), total(y)];
  // COUNT and the positive criteria select five valid numbers. SUMSQ
  // ignores error cells in references. Arithmetic propagates the error.
  if (error) {
    s.fill(div);
    s[3] = 5;
    s[4] = 6;
    s[18] = total(y.map(sq));
    extra.fill(div, 0, 6);
    extra[9] = div;
  }
  return [...both(y, x), ...both(x, y), ...s, ...extra];
}
function scalarChecks(kind, phase) {
  const a = [10, phase ? 30 : 20, 50, 90, 100];
  const blank = kind === "blank";
  const all = blank ? a : [...a, kind === "logic" ? 1 : 0];
  return repeat(statistics(a, all, blank ? 5 : 6), 3);
}
function refChecks(kind, phase) {
  const a = [10, phase ? 36 : 20, 40, 50, 60];
  if (kind === "number") a.push(400);
  const s = statistics(a, a, a.length);
  const indexes = [0, 5, 2, 1, 6, 8, 18, 12, 13, 14, 15, 16, 17, 10];
  return repeat(
    indexes.map((i) => s[i]),
    6,
  );
}

// Use bisection for the unique positive root in each synthetic schedule.
// The app uses a Newton iteration. These examples all have one initial
// outflow and only positive later payments.
export function payments(amounts, years = amounts.map((_, i) => i)) {
  const present = (r) => total(amounts.map((v, i) => v / (1 + r) ** years[i]));
  let lo = 0,
    hi = 3;
  for (let i = 0; i < 80; i++) {
    const mid = (lo + hi) / 2;
    if (present(mid) > 0) lo = mid;
    else hi = mid;
  }
  const n = amounts.length - 1;
  const future = total(amounts.slice(1).map((v, i) => v * 1.1 ** (n - i - 1)));
  return {
    sum: total(amounts),
    pv: present(0.1),
    rate: (lo + hi) / 2,
    mirr: (future / -amounts[0]) ** (1 / n) - 1,
  };
}
function finance(kind, phase) {
  const clean = kind === "clean",
    error = kind === "err";
  const a = [-100, phase ? 65 : 55, ...(clean ? [40] : []), 60, 15, 20];
  const { sum, pv, rate, mirr } = payments(a);
  const npv = pv / 1.1,
    invalid = error ? div : value;
  return [
    sum,
    npv,
    error ? div : rate,
    error ? div : mirr,
    sum,
    npv,
    sum,
    error ? div : sum,
    a.length,
    pv,
    sum,
    clean ? pv : invalid,
    clean ? rate : invalid,
  ];
}
function dates(kind, phase) {
  const old = phase ? kind === "valid" : kind === "earlier";
  const bad = old ? num : !phase && ["text", "negative"].includes(kind) ? value : null;
  const years = [0, 1, 2, 3, 4, 5];
  if (kind === "unsorted") {
    years[1] = 2;
    if (!phase) years[2] = 1;
  }
  if (kind === "duplicate" && !phase) years[2] = 1;
  const { sum, pv, rate } = payments([-100, 55, 40, 60, 15, 20], years);
  const branch = bad ? "STOP" : "USE";
  return [
    bad ?? pv,
    bad ?? rate,
    bad ?? sum,
    num,
    num,
    num,
    num,
    bad ? -99 : pv,
    bad ? -99 : rate,
    bad ? -99 : sum,
    -99,
    -99,
    -99,
    -99,
    !!bad,
    !!bad,
    false,
    false,
    branch,
    branch,
    bad ? -99 : rate,
    bad ? -99 : pv,
  ];
}
function errors(kind, phase) {
  const points =
    kind === "full"
      ? paired([10, phase ? 36 : 20, 30, 40, 50, 60], [1, 2, 3, 4, 5, 6], 8)
      : Array(14).fill(na);
  const handled = points.map((x) => (x === na ? -99 : x));
  return [...points, ...handled, ...handled, ...points.map((x) => x === na), ...handled];
}
export function expected(name, phase) {
  if (name === "unequal") return grid(repeat([...Array(14).fill(na), value, -99], 6));
  const [family, kind] = name.split("-");
  return grid(
    { pairs: pairChecks, scalar: scalarChecks, ref: refChecks, finance, dates, errors }[family](kind, phase),
  );
}
