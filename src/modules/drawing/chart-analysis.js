// Work in data space. Only the final rendering step uses the series' axis transform.
const fmt = (v) => String(+v.toPrecision(6));
const mean = (a) => a.reduce((s, v) => s + v, 0) / a.length;
const dot = (a, b) => a.reduce((s, v, i) => s + v * b[i], 0);
function fit(xs, ys, degree, intercept) {
  // Modified Gram-Schmidt on a scaled Vandermonde matrix. An explicit
  // intercept removes the constant column, including when it is zero.
  const fixed = Number.isFinite(intercept);
  if (!Number.isInteger(degree) || degree < 1 || degree > 6 || xs.length < degree + Number(!fixed)) return;
  const origin = fixed ? 0 : mean(xs);
  const scale = xs.reduce((m, x) => Math.max(m, Math.abs(x - origin)), 0);
  if (!scale) return;
  const q = [],
    r = [],
    b = [],
    coeff = [];
  for (let i = +fixed; i <= degree; i++) {
    let col = xs.map((x) => ((x - origin) / scale) ** i);
    r[i] = [];
    for (let j = +fixed; j < i; j++) {
      r[i][j] = dot(q[j], col);
      col = col.map((v, k) => v - r[i][j] * q[j][k]);
    }
    const norm = Math.sqrt(dot(col, col));
    if (!(norm > 1e-11)) return;
    r[i][i] = norm;
    q[i] = col.map((v) => v / norm);
    b[i] = dot(q[i], fixed ? ys.map((v) => v - intercept) : ys);
  }
  for (let i = degree; i >= +fixed; i--) {
    for (let j = i + 1; j <= degree; j++) b[i] -= r[j][i] * coeff[j];
    coeff[i] = b[i] / r[i][i];
  }
  if (fixed) coeff[0] = intercept;
  const predict = (x) => coeff.reduceRight((v, c) => v * ((x - origin) / scale) + c, 0);
  let raw = [];
  for (let i = degree; i >= 0; i--) {
    const prev = raw;
    raw = Array.from(
      { length: prev.length + 1 },
      (_, j) => ((prev[j - 1] || 0) - origin * (prev[j] || 0)) / scale + (j === 0 ? coeff[i] : 0),
    );
  }
  return { predict, raw };
}
export function trend(points, spec) {
  const { type, period } = spec;
  if (points.length < 2) return;
  if (type === "movingAvg") {
    if (!Number.isInteger(period) || period < 2 || period > points.length) return;
    let sum = 0;
    const samples = [];
    points.forEach(([x, y], i) => {
      sum += y - (i >= period ? points[i - period][1] : 0);
      if (i + 1 >= period) samples.push([x, sum / period]);
    });
    return { samples };
  }
  if (!["linear", "exp", "power", "log", "poly"].includes(type)) return;
  const lx = type === "log" || type === "power",
    ly = type === "exp" || type === "power";
  const xs = points.map(([x]) => (lx ? Math.log(x) : x)),
    ys = points.map(([, y]) => (ly ? Math.log(y) : y));
  if (!xs.every(Number.isFinite) || !ys.every(Number.isFinite)) return;
  const intercept = spec.intercept;
  if (ly && intercept != null && !(intercept > 0)) return;
  const model = fit(
    xs,
    ys,
    type === "poly" ? spec.order : 1,
    ly && intercept != null ? Math.log(intercept) : intercept,
  );
  if (!model || !model.raw.every(Number.isFinite)) return;
  const { predict, raw } = model;
  const lo = points.reduce((a, p) => Math.min(a, p[0]), Infinity) - Math.max(0, spec.backward || 0);
  const hi = points.reduce((a, p) => Math.max(a, p[0]), -Infinity) + Math.max(0, spec.forward || 0);
  if (lx && lo <= 0) return;
  const samples = Array.from({ length: type === "linear" ? 2 : 81 }, (_, i) => {
    const x = lo + (i * (hi - lo)) / (type === "linear" ? 1 : 80);
    const y = predict(lx ? Math.log(x) : x);
    return [x, ly ? Math.exp(y) : y];
  });
  if (samples.some(([x, y]) => !Number.isFinite(x) || !Number.isFinite(y))) return;
  const labels = [];
  if (spec.equation) {
    const equation = ly
      ? fmt(Math.exp(raw[0])) + (lx ? "x^" : "e^(") + fmt(raw[1]) + (lx ? "" : "x)")
      : raw
          .map((v, k) =>
            Math.abs(v) < 1e-12 ? "" : fmt(v) + (k === 0 ? "" : lx ? " ln(x)" : k === 1 ? "x" : "x^" + k),
          )
          .reverse()
          .filter(Boolean)
          .join(" + ")
          .replaceAll("+ -", "− ") || "0";
    labels.push("y = " + equation);
  }
  if (spec.rSquared) {
    const avg = intercept === 0 ? 0 : mean(ys);
    const error = ys.reduce((a, y, i) => a + (y - predict(xs[i])) ** 2, 0);
    const total = ys.reduce((a, y) => a + (y - avg) ** 2, 0);
    labels.push("R² = " + (total ? fmt(1 - error / total) : "—"));
  }
  return { samples, label: labels.join("   ") };
}

export function analyzeSeries(s) {
  const trends = [],
    errors = [],
    warnings = new Set(),
    extent = [];
  const pairs = s.points
    .map((p) => [s.kind === "scatter" ? s.xValues?.[p.i] : p.i + 1, p.to])
    .filter((p) => p.every(Number.isFinite));
  for (const spec of s.trends || []) {
    const line = !s.stacked && trend(pairs, spec);
    if (!line) {
      warnings.add("Trendline");
      continue;
    }
    trends.push({ ...line, spec });
    for (const [, y] of line.samples) extent.push(y);
  }
  for (const spec of s.errorBars || []) {
    const vals = s.points.map((p) => p.v);
    const avg = mean(vals);
    const sd =
      vals.length > 1 ? Math.sqrt(vals.reduce((a, v) => a + (v - avg) ** 2, 0) / (vals.length - 1)) : NaN;
    if (spec.axis !== "y" || !["both", "plus", "minus"].includes(spec.direction)) {
      warnings.add("Error bars");
      continue;
    }
    for (const p of s.points) {
      const distance = (side) => {
        if (spec.direction !== "both" && spec.direction !== side) return 0;
        switch (spec.type) {
          case "percentage":
            return (Math.abs(p.v) * spec.value) / 100;
          case "fixedVal":
            return spec.value;
          case "stdDev":
            return sd * spec.value;
          case "stdErr":
            return sd / Math.sqrt(vals.length);
          case "cust":
            return spec[side]?.[p.i];
        }
      };
      const center = spec.type === "stdDev" ? avg : p.to;
      const low = center - distance("minus"),
        high = center + distance("plus");
      if (!Number.isFinite(low) || !Number.isFinite(high) || low > high) {
        warnings.add("Error bars");
        continue;
      }
      errors.push({ i: p.i, low, high, spec });
      extent.push(low, high);
    }
  }
  return { trends, errors, warnings, extent };
}
