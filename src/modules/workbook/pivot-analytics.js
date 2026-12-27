import { groups, aggregate } from "../formula/grouping.js";
import { calculate, validCalculation, orderedItems } from "./pivot-calculations.js";
import { itemKey, summaries } from "./pivot-layout.js";

export const periods = ["year", "quarter", "month", "day"];
export const presentations = [
  "normal",
  "totalPct",
  "rowPct",
  "columnPct",
  "index",
  "parentRowPct",
  "parentColumnPct",
  "runningPct",
  "running",
  "rank",
  "rankAsc",
  "difference",
  "changePct",
  "yoy",
];
export const axisIds = (ids, l) =>
  ids.flatMap((id) => l.groups?.[id]?.levels?.map((kind) => id + "/" + kind) || [id]);
export const rowWidth = (l) =>
  l?.display === "compact" && l.rows.length ? 1 : axisIds(l?.rows || [], l).length;
export const sourceId = (id) => Number(String(id).split("/")[0]);
export function isoDay(v) {
  if (typeof v === "number") {
    const n = Math.floor(v);
    if (n < 1 || n > 2958465 || !Number.isFinite(n)) return null;
    if (n === 60) return "1900-02-29";
    return new Date((n - (n < 60 ? 25568 : 25569)) * 86400000).toISOString().slice(0, 10);
  }
  const m =
    typeof v === "string" && /^(\d{4})[-/年](\d\d?)[-/月](\d\d?)日?(?:[ T]\d\d?:\d\d.*)?$/i.exec(v.trim());
  if (!m) return null;
  const d = [m[1], m[2].padStart(2, "0"), m[3].padStart(2, "0")].join("-");
  return d === "1900-02-29" || (Number.isFinite(Date.parse(d)) && new Date(d).toISOString().startsWith(d))
    ? d
    : null;
}
export function period(day, kind) {
  if (!day) return null;
  if (kind === "quarter") return day.slice(0, 4) + " Q" + Math.ceil(Number(day.slice(5, 7)) / 3);
  return day.slice(0, kind === "month" ? 7 : kind === "year" ? 4 : 10);
}
export function matchesTime(v, t) {
  if (!t.start && !t.end) return true;
  const day = isoDay(v);
  return !!day && (!t.start || day >= t.start) && (!t.end || day <= t.end);
}
export function groupValue(v, g) {
  if (!g) return v;
  if (g.kind === "custom") return g.sets.find((s) => s.keys.includes(itemKey(v)))?.name ?? v;
  if (g.kind === "number") {
    if (!Number.isFinite(v)) return v;
    const q = (v - g.origin) / g.step;
    const k = Math.floor(q + Number.EPSILON * Math.max(1, Math.abs(q)) * 2);
    const edge = (i) => Number((g.origin + i * g.step).toPrecision(14));
    return edge(k) + " – <" + edge(k + 1);
  }
  return period(isoDay(v), g.kind) ?? v;
}

export function validOptions(l, index) {
  if (l.items)
    try {
      orderedItems(l.items);
    } catch {
      return false;
    }
  const map = (obj, test) =>
    obj === undefined ||
    (!!obj &&
      typeof obj === "object" &&
      !Array.isArray(obj) &&
      Object.entries(obj).every(([k, v]) => index(Number(k)) && String(Number(k)) === k && test(v)));
  const keys = (v) => Array.isArray(v) && v.every((s) => typeof s === "string");
  const caption = (s) => typeof s === "string" && !!s.trim();
  return (
    ["compact", "outline", "tabular", undefined].includes(l.display) &&
    map(l.filters, keys) &&
    map(
      l.timelines,
      (t) =>
        t &&
        periods.includes(t.unit) &&
        [t.start, t.end].every((v) => v === "" || (typeof v === "string" && isoDay(v) === v)) &&
        (!t.start || !t.end || t.start <= t.end),
    ) &&
    map(
      l.groups,
      (g) =>
        g &&
        ((periods.includes(g.kind) &&
          (!g.levels ||
            (Array.isArray(g.levels) &&
              g.levels.length > 1 &&
              g.levels.at(-1) === g.kind &&
              g.levels.every(
                (p, i) =>
                  periods.includes(p) && (!i || periods.indexOf(p) > periods.indexOf(g.levels[i - 1])),
              )))) ||
          (g.kind === "number" && g.step > 0 && Number.isFinite(g.step) && Number.isFinite(g.origin)) ||
          (g.kind === "custom" &&
            Array.isArray(g.sets) &&
            g.sets.every((s) => s && caption(s.name) && keys(s.keys)))),
    ) &&
    map(
      l.subtotals,
      (t) =>
        t && ["none", "above", "below"].includes(t.position) && (t.op === "auto" || summaries.includes(t.op)),
    ) &&
    map(l.slicerStyles, validStyle) &&
    l.values.every(
      (v) =>
        (v.show === undefined || presentations.includes(v.show)) &&
        (v.base === undefined || index(v.base)) &&
        (!v.calc || (caption(v.caption) && validCalculation(v.calc, index))),
    ) &&
    (l.items === undefined ||
      (Array.isArray(l.items) &&
        l.items.every(
          (it) => it && index(it.field) && caption(it.caption) && validCalculation(it.calc, caption),
        )))
  );
}
export function validStyle(s) {
  return (
    !!s &&
    ["blue", "green", "orange", "purple", "gray"].includes(s.color) &&
    [s.x, s.y, s.width, s.height].every((n) => Number.isInteger(n) && n >= 0 && n <= 4096) &&
    s.width >= 96 &&
    s.height >= 56
  );
}

export function needsAnalysis(l) {
  return !!(
    l.items?.length ||
    l.values.some((v) => v.calc || (v.show && v.show !== "normal")) ||
    Object.keys(l.groups || {}).length ||
    Object.keys(l.subtotals || {}).length ||
    (l.display && l.display !== "tabular") ||
    l.repeat === false
  );
}

function axisGroups(data, axis, ids, l, totals) {
  const levels = ids.length;
  const list = groups(
    data,
    axis,
    levels,
    0,
    ids.map((_, i) => i + 1),
    null,
    false,
    {
      ...totals,
      compare(n, a, b) {
        if (l.groups?.[ids[n]]?.kind !== "number") return;
        const v = a.items[0].val[ids[n]],
          w = b.items[0].val[ids[n]];
        if (Number.isFinite(v) && Number.isFinite(w)) return v - w;
      },
      atLevel(n) {
        const s = l.subtotals?.[sourceId(ids[n - 1])];
        return s ? s.position !== "none" && s.position : undefined;
      },
    },
  );
  for (const g of list) {
    if (g.totalLevel) g.op = l.subtotals?.[sourceId(ids[g.totalLevel - 1])]?.op;
  }
  // A calculated member belongs to one complete combination of the other
  // dimensions. Resolve dependencies against the same sibling set.
  for (const field of new Set(ids.map(sourceId))) {
    const formulas = orderedItems(l.items?.filter((it) => it.field === field));
    if (!formulas?.length) continue;
    const level = ids.findLastIndex((i) => sourceId(i) === field);
    for (const { last, members } of siblings(list, level).values()) {
      for (const f of formulas) {
        if (members.has(f.caption.toLowerCase())) throw Error("Duplicate item: " + f.caption);
        const labels = [...last.labels];
        labels[level] = f.caption;
        const calculated = { labels, calc: f.calc, members, items: [] };
        members.set(f.caption.toLowerCase(), calculated);
        (last.after ??= []).push(calculated);
      }
    }
  }
  return list.flatMap((g) => [g, ...(g.after || [])]);
}

function siblings(list, level, calendar = []) {
  const sets = new Map();
  for (const g of list) {
    if (g.totalLevel != null || g.calc) continue;
    const key = JSON.stringify(g.labels.map((v, i) => (i === level || calendar.includes(i) ? null : v)));
    if (!sets.has(key)) sets.set(key, { members: new Map() });
    const set = sets.get(key);
    set.members.set(String(g.labels[level]).toLowerCase(), g);
    set.last = g;
  }
  return sets;
}
function showSeries(list, level, spec, read, result) {
  for (const { members } of siblings(list, level, spec.calendar).values()) {
    const peers = [...members.values()];
    const values = peers.map(read);
    const sorted = spec.show.startsWith("rank")
      ? values.filter(Number.isFinite).sort((a, b) => (spec.show === "rank" ? b - a : a - b))
      : [];
    const ranks = new Map();
    sorted.forEach((v, i) => {
      if (!ranks.has(v)) ranks.set(v, i + 1);
    });
    const denominator =
      spec.show === "runningPct" ? values.reduce((sum, v) => sum + (Number.isFinite(v) ? v : 0), 0) : 1;
    let total = 0;
    peers.forEach((g, i) => {
      const value = values[i];
      if (!Number.isFinite(value)) return;
      if (spec.show === "running" || spec.show === "runningPct") {
        total += value;
        return result(g, denominator ? total / denominator : "#DIV/0!");
      }
      if (ranks.size) return result(g, ranks.get(value));
      let prev = values[i - 1];
      if (spec.show === "yoy") {
        const key = String(g.labels[level]).toLowerCase();
        const prior = key.replace(/^\d{4}(?=$|[- /年])/, (s) => String(Number(s) - 1));
        prev = prior !== key && members.has(prior) ? read(members.get(prior)) : null;
      }
      result(
        g,
        !Number.isFinite(prev)
          ? ""
          : spec.show === "difference"
            ? value - prev
            : prev
              ? (value - prev) / prev
              : "#DIV/0!",
      );
    });
  }
}

export function analyze(l, records, label, totals, labels, valueNames, uniqueNames, onGroups) {
  const rows = axisIds(l.rows, l),
    columns = axisIds(l.columns, l),
    { values } = l;
  const keys = (r, ids) =>
    ids.map(
      (i) =>
        groupValue(r[sourceId(i)], typeof i === "string" ? { kind: i.split("/")[1] } : l.groups?.[i]) ??
        label("blank"),
    );
  const data = records.map((val) => ({ val, row: keys(val, rows), col: keys(val, columns) }));
  const rg = axisGroups(data, "row", rows, l, totals(l.totals?.bottom));
  const cg = axisGroups(data, "col", columns, l, totals(l.totals?.right));
  const detailRows = [];
  const width = values.length;
  if (
    labels.length + width * cg.length > 16384 ||
    (rg.length + 1) * (labels.length + width * cg.length) > 1048576
  )
    return null;
  const grand = { items: data };
  const columnsByItem = new Map();
  for (const g of cg)
    for (const item of g.items) {
      if (!columnsByItem.has(item)) columnsByItem.set(item, []);
      columnsByItem.get(item).push(g);
    }
  const parts = new Map();
  for (const r of rg) {
    const map = new Map();
    for (const item of r.items)
      for (const col of columnsByItem.get(item)) {
        if (!map.has(col)) map.set(col, []);
        map.get(col).push(item);
      }
    parts.set(r, map);
  }
  const body = rg.map(() => Array(cg.length * width).fill(""));
  const ri = new Map(rg.map((g, i) => [g, i])),
    ci = new Map(cg.map((g, i) => [g, i]));
  // Build parent groups from raw records even when subtotals are hidden.
  // Summing visible child summaries would be wrong for averages and counts.
  const parents = new Map();
  function parentOf(g, axis) {
    if (parents.has(g)) return parents.get(g);
    const level = (g.totalLevel ?? g.labels.length) - 1;
    if (level <= 0) return grand;
    const index = new Map();
    const key = (labels) => JSON.stringify(labels.slice(0, level).map(itemKey));
    for (const item of data) {
      const k = key(item[axis]);
      if (!index.has(k)) index.set(k, { items: [], parentAxis: axis });
      index.get(k).items.push(item);
    }
    for (const entry of axis === "row" ? rg : cg)
      if ((entry.totalLevel ?? entry.labels.length) - 1 === level)
        parents.set(entry, index.get(key(entry.labels)));
    return parents.get(g);
  }
  values.forEach((v, k) => {
    const cache = new Map();
    function read(r, c) {
      if (!r || !c) return 0;
      if (!cache.has(r)) cache.set(r, new Map());
      const mem = cache.get(r);
      if (mem.has(c)) return mem.get(c);
      let items;
      if (r === grand || c === grand) items = r === grand ? c.items : r.items;
      else if (r.parentAxis || c.parentAxis) {
        const parent = r.parentAxis ? r : c,
          other = parent === r ? c : r;
        parent.members ??= new Set(parent.items);
        items = other.items.filter((item) => parent.members.has(item));
      } else items = parts.get(r)?.get(c);
      const op = [r.op, c.op].find((x) => x && x !== "auto") || v.op;
      const byField = (index) =>
        aggregate(
          op,
          items.map((t) => t.val[index]),
          "#DIV/0!",
        );
      const value = r.calc
        ? calculate(r.calc, (key) => read(r.members.get(key), c) || 0)
        : c.calc
          ? calculate(c.calc, (key) => read(r, c.members.get(key)) || 0)
          : !items?.length
            ? ""
            : v.calc
              ? calculate(v.calc, byField)
              : byField(v.field);
      mem.set(c, value);
      return value;
    }
    const write = (r, c, x) => (body[ri.get(r)][ci.get(c) * width + k] = x);
    const show = v.show || "normal";
    if (["parentRowPct", "parentColumnPct", "index"].includes(show)) {
      for (const r of rg)
        for (const c of cg) {
          const value = read(r, c);
          if (!Number.isFinite(value)) {
            write(r, c, value);
            continue;
          }
          const index = show === "index";
          const factor = index ? read(grand, grand) : 1;
          const den = index
            ? read(r, grand) * read(grand, c)
            : show === "parentRowPct"
              ? read(parentOf(r, "row"), c)
              : read(r, parentOf(c, "col"));
          write(
            r,
            c,
            Number.isFinite(factor) && Number.isFinite(den) && den ? (value * factor) / den : "#DIV/0!",
          );
        }
    } else if (["totalPct", "rowPct", "columnPct", "normal"].includes(show)) {
      for (const r of rg)
        for (const c of cg) {
          const x = read(r, c);
          const den =
            show === "normal" ? 1 : read(show === "rowPct" ? r : grand, show === "columnPct" ? c : grand);
          write(r, c, Number.isFinite(x) ? (Number.isFinite(den) && den ? x / den : "#DIV/0!") : x);
        }
    } else {
      const selected =
        v.base ??
        (show === "yoy"
          ? [...l.rows, ...l.columns].find((i) => periods.includes(l.groups?.[i]?.kind))
          : undefined) ??
        rows.at(-1) ??
        columns.at(-1);
      const base = [...rows, ...columns].findLast((i) => sourceId(i) === sourceId(selected)) ?? selected;
      // Parent date buckets change together with the leaf. Keep all independent dimensions.
      const series =
        show === "yoy"
          ? {
              ...v,
              calendar: (rows.includes(base) ? rows : columns).flatMap((id, j) =>
                sourceId(id) === sourceId(base) ? [j] : [],
              ),
            }
          : v;
      if (rows.includes(base))
        for (const c of cg)
          showSeries(
            rg,
            rows.indexOf(base),
            series,
            (r) => read(r, c),
            (r, x) => write(r, c, x),
          );
      else if (columns.includes(base))
        for (const r of rg)
          showSeries(
            cg,
            columns.indexOf(base),
            series,
            (c) => read(r, c),
            (c, x) => write(r, c, x),
          );
      else throw Error(label("invalid"));
    }
  });
  const matrix = [
    uniqueNames([
      ...labels,
      ...cg.flatMap((g) => valueNames.map((name) => [...g.labels.filter((s) => s !== ""), name].join(" · "))),
    ]),
  ];
  let prev = [];
  const visible = [];
  for (let i = 0; i < rg.length; i++) {
    const g = rg[i],
      a = g.labels;
    const shared = (j) => a.slice(0, j + 1).every((x, k) => x === prev[k]);
    const first = a.findIndex((_, j) => !shared(j));
    if ((l.display === "outline" || l.display === "compact") && g.totalLevel == null) {
      for (let j = Math.max(0, first); j < a.length - 1; j++) {
        const prevRow = rg[i - 1];
        if (prevRow?.totalLevel === j + 1 && prevRow.items.includes(g.items[0])) continue;
        const left =
          l.display === "compact" ? ["\u2003".repeat(j) + a[j]] : a.map((v, k) => (j === k ? v : ""));
        visible.push({ ...g, heading: j + 1 });
        matrix.push([...left, ...Array(width * cg.length).fill("")]);
      }
    }
    const left =
      l.display === "compact" && rows.length
        ? [
            "\u2003".repeat(Math.max(0, (g.totalLevel ?? rows.length) - 1)) +
              (g.totalLevel === 0 ? a[0] : a[(g.totalLevel ?? rows.length) - 1]),
          ]
        : a.map((v, j) =>
            ((l.repeat === false && shared(j)) || (l.display === "outline" && !l.repeat)) &&
            j < (g.totalLevel ?? a.length) - 1
              ? ""
              : v,
          );
    if (g.totalLevel == null) detailRows.push(matrix.length - 1);
    visible.push(g);
    matrix.push([...left, ...body[i]]);
    if (g.totalLevel == null) prev = a;
    if (matrix.length * matrix[0].length > 1048576) return null;
  }
  onGroups?.(visible, cg, detailRows);
  return matrix;
}
