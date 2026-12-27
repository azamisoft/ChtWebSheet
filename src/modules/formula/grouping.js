const blank = (v) => v == null || typeof v === "symbol";
const collator = new Intl.Collator("ja", { sensitivity: "accent", numeric: true });
const compare = (a, b) =>
  typeof a === "number" && typeof b === "number" ? a - b : collator.compare(String(a), String(b));
function key(items) {
  return JSON.stringify(items.map((x) => (typeof x === "string" ? x.toLowerCase() : x)));
}

function variance(nums, sample) {
  if (nums.length <= Number(sample)) return null;
  let mean = 0,
    ss = 0,
    index = 0;
  for (const v of nums) {
    const delta = v - mean;
    mean += delta / ++index;
    ss += delta * (v - mean);
  }
  return ss / (index - Number(sample));
}
const reducers = {
  "VAR.S": (nums) => variance(nums, true),
  "VAR.P": (nums) => variance(nums, false),
  "STDEV.S": (nums) => (nums.length > 1 ? Math.sqrt(variance(nums, true)) : null),
  "STDEV.P": (nums) => (nums.length ? Math.sqrt(variance(nums, false)) : null),
  VAR: (nums) => variance(nums, true),
  VARP: (nums) => variance(nums, false),
  STDEV: (nums) => reducers["STDEV.S"](nums),
  STDEVP: (nums) => reducers["STDEV.P"](nums),
  SUM: (nums) => nums.reduce((a, b) => a + b, 0),
  COUNT: (nums) => nums.length,
  COUNTA: (_, values) => values.filter((v) => !blank(v)).length,
  MAX: (nums) => (nums.length ? nums.reduce((a, b) => Math.max(a, b)) : 0),
  MIN: (nums) => (nums.length ? nums.reduce((a, b) => Math.min(a, b)) : 0),
  AVERAGE: (nums) => (nums.length ? reducers.SUM(nums) / nums.length : null),
  PRODUCT: (nums) => (nums.length ? nums.reduce((a, b) => a * b, 1) : 0),
  MEDIAN: (nums) => {
    nums.sort((a, b) => a - b);
    const n = nums.length;
    return n ? (nums[(n - 1) >> 1] + nums[n >> 1]) / 2 : null;
  },
};

// Row and column axes are independent. Keep references to the members of
// each parent so percentage denominators never include filtered-out records.
export function aggregate(op, values, invalid, total) {
  const error = values.find((v) => v?.type);
  if (error && !["COUNT", "COUNTA"].includes(op)) return error;
  if (typeof op?.applyGroup === "function") return op.applyGroup(values, total);
  const nums = values.filter((v) => typeof v === "number");
  if (op === "PERCENTOF") {
    const base = aggregate("SUM", total, invalid);
    return typeof base === "number" && base ? reducers.SUM(nums) / base : base || invalid;
  }
  return Object.hasOwn(reducers, op) ? (reducers[op](nums, values) ?? invalid) : invalid;
}

function vector(order, levels, count) {
  const items = Array.isArray(order) ? order.flat() : [order ?? 1];
  if (
    !items.length ||
    items.some(
      (x) => !Number.isInteger(x) || x === 0 || Math.abs(x) > (items.length > 1 ? levels : levels + count),
    ) ||
    new Set(items.map(Math.abs)).size !== items.length
  )
    return null;
  return items;
}

export function groups(data, axis, levels, depth, order, measure, flat, totals) {
  function walk(items, level, prefix, parent) {
    if (level === levels) return [{ items, labels: prefix, parent }];
    const buckets = new Map();
    for (const item of items) {
      const labels = flat ? item[axis] : [item[axis][level]];
      const id = key(labels);
      if (!buckets.has(id)) buckets.set(id, { labels, items: [] });
      buckets.get(id).items.push(item);
    }
    const list = [...buckets.values()];
    for (const e of list)
      e.keys = order.map((k) => {
        const field = Math.abs(k) - 1;
        if (field >= levels) return measure(e.items, field - levels);
        return flat ? e.labels[field] : level === field ? e.labels[0] : null;
      });
    list.sort((a, b) => {
      const custom = totals?.compare?.(level, a, b);
      if (custom != null) return custom;
      for (let i = 0; i < order.length; i++) {
        const delta = compare(a.keys[i], b.keys[i]);
        if (delta) return Math.sign(order[i]) * delta;
      }
      return compare(a.labels, b.labels);
    });
    const entries = list.flatMap((e) =>
      walk(e.items, flat ? levels : level + 1, [...prefix, ...e.labels], items),
    );
    const subtotal = level ? totals?.atLevel?.(level) : undefined;
    if (subtotal ?? (totals ? (level ? totals.subtotals : totals.grand) : level < Math.abs(depth))) {
      const total = {
        items,
        parent,
        totalLevel: level,
        labels: totals
          ? totals.labels(prefix, levels)
          : [...prefix, level ? "Total" : "Grand Total", ...Array(levels - level - 1).fill("")],
      };
      if (subtotal === "above" || depth < 0) entries.unshift(total);
      else entries.push(total);
    }
    return entries;
  }
  return walk(data, 0, [], data);
}

export function groupedMatrix(
  {
    rows,
    columns,
    values,
    operation,
    headers,
    rowDepth,
    rowSort,
    colDepth,
    colSort,
    filter,
    relationship = 0,
    relative = 0,
    vertical = false,
    measures,
    rowTotals,
    colTotals,
    onGroups,
  },
  invalid,
) {
  const h = values?.length,
    n = rows?.[0]?.length,
    m = columns?.[0]?.length ?? 0,
    w = values?.[0]?.length;
  const shaped = (data, width) => data?.length === h && data.every((r) => r.length === width);
  const ops = [].concat(operation).map((x) => (typeof x === "string" ? x.toUpperCase() : x));
  if (
    !h ||
    !w ||
    n == null ||
    n + m > 512 ||
    (!n && !measures) ||
    !shaped(rows, n) ||
    !shaped(values, w) ||
    (columns && (!m || !shaped(columns, m))) ||
    (filter && !shaped(filter, 1)) ||
    ![0, 1].includes(relationship) ||
    ![0, 1, 2, 3, 4].includes(relative)
  )
    return invalid;
  if (headers == null)
    headers =
      (typeof values[0][0] === "string" && typeof values[1]?.[0] === "number" ? 1 : 0) +
      (n > 1 || m > 1 ? 2 : 0);
  rowDepth ??= relationship ? 1 : n;
  colDepth ??= m;
  if (!measures && (!ops.length || ops.length * w > 1048576 || (!vertical && ops.length * w > 16384)))
    return invalid;
  const variants = measures
    ? [measures]
    : (vertical ? ops.map((op) => [op]) : [ops]).map((operations) =>
        Array.from({ length: w }, (_, index) => operations.map((op) => ({ index, op }))).flat(),
      );
  const fields = variants[0],
    width = fields?.length;
  if (
    !width ||
    variants.some((variant) =>
      variant.some(
        ({ op, index }) =>
          !Number.isInteger(index) ||
          index < 0 ||
          index >= w ||
          !(Object.hasOwn(reducers, op) || op === "PERCENTOF" || typeof op?.applyGroup === "function"),
      ),
    )
  )
    return invalid;
  const ro = vector(rowSort, n, width),
    co = vector(colSort, m, width);
  if (
    ![0, 1, 2, 3].includes(headers) ||
    !Number.isInteger(rowDepth) ||
    Math.abs(rowDepth) > (relationship ? 1 : n) ||
    !Number.isInteger(colDepth) ||
    Math.abs(colDepth) > m ||
    !ro ||
    !co
  )
    return invalid;
  const data = [];
  const field = (x) => (blank(x) ? "" : x);
  for (let i = headers & 1; i < h; i++) {
    if (filter) {
      const include = filter[i][0];
      if (include?.type) return include;
      if (blank(include)) continue;
      if (!["boolean", "number"].includes(typeof include)) return invalid;
      if (!include) continue;
    }
    data.push({ row: rows[i].map(field), col: columns?.[i].map(field), val: values[i] });
  }
  if (!data.length) return invalid;
  const compute = (items, { op, index }, base) =>
    aggregate(
      op,
      items.map((r) => r.val[index]),
      invalid,
      op === "PERCENTOF" || op?.binary ? base.map((r) => r.val[index]) : undefined,
    );
  const measure = (items, i) => compute(items, fields[i], data);
  const rg = groups(data, "row", n, rowDepth, ro, measure, relationship === 1, rowTotals);
  const cg = m
    ? groups(data, "col", m, colDepth, co, measure, false, colTotals)
    : [{ items: data, parent: data, labels: [] }];
  onGroups?.(rg, cg);
  const cols = n + width * cg.length;
  if (cols > 16384 || cols * (rg.length * variants.length + m + 1) > 1048576) return invalid;
  const result = [];
  const labels = headers === 3 ? rows[0] : Array.from({ length: n }, (_, i) => "Field" + (i + 1));
  const names = fields.map(({ op, index }) => {
    const name = headers === 3 ? values[0][index] : "Value" + (index + 1);
    return !measures && ops.length > 1 && !vertical ? (op.label || op) + " / " + name : name;
  });
  for (let i = 0; i < m; i++) {
    const left = i === m - 1 && headers & 2 && width === 1 ? labels : Array(n).fill("");
    result.push([...left, ...cg.flatMap((g) => [g.labels[i], ...Array(width - 1).fill("")])]);
  }
  if (headers & 2 && (!m || width > 1)) result.push([...labels, ...cg.flatMap(() => names)]);
  const intersections = new Map();
  if (m)
    cg.forEach((col, j) =>
      col.items.forEach((item) => {
        if (!intersections.has(item)) intersections.set(item, []);
        intersections.get(item).push(j);
      }),
    );
  for (const row of rg) {
    const parts = m ? cg.map(() => []) : [row.items];
    if (m) for (const item of row.items) for (const j of intersections.get(item)) parts[j].push(item);
    for (const variant of variants) {
      result.push([
        ...row.labels,
        ...parts.flatMap((items, j) => {
          const col = cg[j];
          const base =
            relative === 3
              ? col.parent
              : relative === 4
                ? row.parent
                : relative === 1
                  ? row.items
                  : relative === 2
                    ? data
                    : col.items;
          return variant.map((spec) => (items.length ? compute(items, spec, base) : ""));
        }),
      ]);
    }
  }
  return result;
}
