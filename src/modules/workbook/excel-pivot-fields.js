import { escapeXml, child, children, descendants } from "./excel-xml.js";
import { itemKey } from "./pivot-layout.js";
import { groupValue, isoDay, periods } from "./pivot-analytics.js";
import { compileCalculation, excelCalculation as formula, orderedItems } from "./pivot-calculations.js";

// Cache indexes address source dictionary entries. A grouped pivot field can
// have a different index as well as a different item dictionary.
const text = (x) => escapeXml(String(x));
const quote = (name) =>
  /^[A-Za-z_][A-Za-z0-9_]*$/.test(name) && !/^[a-z]{1,3}\d+$/i.test(name)
    ? name
    : "'" + name.replaceAll("'", "''") + "'";
function distinct(values) {
  const keys = new Map();
  for (const [i, v] of values.entries()) {
    if (keys.has(itemKey(v))) return null;
    keys.set(itemKey(v), i);
  }
  return { values, keys };
}
function stringItems(values) {
  return (
    '<groupItems count="' +
    values.length +
    '">' +
    values.map((v) => '<s v="' + text(v) + '"/>').join("") +
    "</groupItems>"
  );
}
function numericBins(values, g) {
  if (!values.length || !values.every(Number.isFinite)) return;
  const lo = values.reduce((a, b) => Math.min(a, b)),
    hi = values.reduce((a, b) => Math.max(a, b));
  const first = Math.floor((lo - g.origin) / g.step + Number.EPSILON * 2);
  const end = Math.floor((hi - g.origin) / g.step + Number.EPSILON * 2) + 1;
  if (!Number.isSafeInteger(first) || !Number.isSafeInteger(end) || end <= first || end - first > 1048574)
    return;
  const edge = (i) => Number((g.origin + i * g.step).toPrecision(14));
  const names = Array.from({ length: end - first }, (_, j) => groupValue(edge(first + j), g));
  return {
    names: ["<" + edge(first), ...names, ">=" + edge(end)],
    attrs: 'startNum="' + edge(first) + '" endNum="' + edge(end) + '" groupInterval="' + g.step + '"',
  };
}
function calendarBins(days, g) {
  const low = days[0],
    high = days.at(-1);
  const year = Number(low.slice(0, 4));
  let names;
  if (g.kind === "year")
    names = Array.from({ length: Number(high.slice(0, 4)) - year + 1 }, (_, i) => String(year + i));
  else if (g.kind === "day") return;
  else if (low.slice(0, 4) === high.slice(0, 4)) {
    names = Array.from(
      { length: g.kind === "month" ? 12 : 4 },
      (_, i) => year + (g.kind === "month" ? "-" + String(i + 1).padStart(2, "0") : " Q" + (i + 1)),
    );
  } else return;
  return {
    names: ["<" + low, ...names, ">" + high],
    attrs: 'groupBy="' + g.kind + 's" startDate="' + low + 'T00:00:00" endDate="' + high + 'T00:00:00"',
  };
}
export function dateStamp(value) {
  const day = isoDay(value);
  if (!day || day === "1900-02-29" || day.startsWith("9999-") || Number(day.slice(0, 4)) < 1900) return;
  const time =
    typeof value === "number"
      ? new Date(Math.round((value - Math.floor(value)) * 86400000)).toISOString().slice(11, 19)
      : String(value).match(/[T ](\d\d:\d\d:\d\d)/i)?.[1] || "00:00:00";
  return day + "T" + time;
}
export function compileNativeFields(l, fields, dicts) {
  const names = new Set(fields.map(itemKey));
  const columns = fields.map((name, i) => ({
    name,
    source: i,
    dict: dicts[i],
    members: dicts[i],
    extras: [],
    group: "",
  }));
  const axes = fields.map((_, i) => i);
  const items = [];
  const dimensions = [...l.rows, ...l.columns];
  const activeGroups = Object.entries(l.groups || {}).filter(([k]) => dimensions.includes(+k));
  const dates = new Set(Object.keys(l.timelines || {}).map(Number));
  for (const [k, g] of activeGroups) if (periods.includes(g.kind)) dates.add(+k);
  for (const i of dates) {
    const column = columns[i];
    const stamps = column.dict.values.map(dateStamp);
    const t = l.timelines?.[i];
    if (t && ((t.start && !dateStamp(t.start)) || (t.end && !dateStamp(t.end)))) return null;
    if (!stamps.length || stamps.some((x) => !x) || new Set(stamps).size !== stamps.length) return null;
    const sorted = [...stamps].sort();
    column.dates = { stamps, first: sorted[0], last: sorted.at(-1) };
  }
  for (const [k, g] of activeGroups) {
    const i = +k,
      c = columns[i],
      raw = c.dict.values;
    if (raw.some((v) => v == null)) return null;
    const separate = l.slicers.includes(i) || !!l.filters?.[i] || g.levels?.length;
    const range =
      g.kind === "number"
        ? numericBins(raw, g)
        : c.dates && g.kind !== "custom"
          ? calendarBins([c.dates.first.slice(0, 10), c.dates.last.slice(0, 10)], g)
          : null;
    if (range && !separate) {
      const members = distinct(range.names);
      if (!members || !raw.every((v) => members.keys.has(itemKey(groupValue(v, g))))) return null;
      c.group =
        '<fieldGroup base="' +
        i +
        '"><rangePr autoStart="0" autoEnd="0" ' +
        range.attrs +
        "/>" +
        stringItems(range.names) +
        "</fieldGroup>";
      c.members = members;
    } else {
      // Month/quarter buckets spanning years are composite keys in CWS.
      // Excel's single month axis would silently merge January across years.
      const levels = g.levels || [g.kind];
      axes[i] = [];
      for (const kind of levels) {
        const grouped = raw.map((v) => String(groupValue(v, { ...g, kind })));
        const members = distinct([...new Map(grouped.map((v) => [itemKey(v), v])).values()]);
        if (!members || members.values.some((v) => v.length > 255)) return null;
        const links = grouped.map((v) => '<x v="' + members.keys.get(itemKey(v)) + '"/>').join("");
        const mode = kind === "custom" ? "Group" : kind;
        let name = c.name.slice(0, 228) + " (" + mode + ")",
          suffix = 1;
        while (names.has(itemKey(name))) name = c.name.slice(0, 228) + " (" + mode + " " + ++suffix + ")";
        names.add(itemKey(name));
        const parent = axes[i].at(-1);
        axes[i].push(columns.length);
        c.group = '<fieldGroup par="' + columns.length + '"/>';
        columns.push({
          name,
          source: i,
          members,
          group:
            "<fieldGroup " +
            (parent == null ? "" : 'par="' + parent + '" ') +
            'base="' +
            i +
            '"><discretePr count="' +
            raw.length +
            '">' +
            links +
            "</discretePr>" +
            stringItems(members.values) +
            "</fieldGroup>",
        });
      }
    }
  }
  for (const it of orderedItems(l.items)) {
    const i = it.field,
      c = columns[i];
    if (!dimensions.includes(i)) continue;
    if (
      c.group ||
      c.dates ||
      l.slicers.includes(i) ||
      it.caption.length > 255 ||
      c.members.keys.has(itemKey(it.caption))
    )
      return null;
    const labels = new Map(
      c.members.values.filter((v) => v != null).map((v) => [String(v).toLowerCase(), String(v)]),
    );
    if (labels.size !== c.members.values.filter((v) => v != null).length) return null;
    if (
      it.calc.some((t) => typeof t === "object" && (!labels.has(t.ref) || /[\[\]]/.test(labels.get(t.ref))))
    )
      return null;
    const expr = formula(it.calc, (key) => quote(fields[i]) + "[" + quote(labels.get(key)) + "]");
    if (expr.length > 8192) return null;
    const index = c.dict.values.length + c.extras.length;
    c.extras.push(it.caption);
    c.members = distinct([...c.dict.values, ...c.extras]);
    // A hierarchy expands one logical dimension into multiple native positions.
    const pos = (l.rows.includes(i) ? l.rows : l.columns).flatMap((id) => axes[id]).indexOf(i);
    if (pos < 0) return null;
    items.push(
      '<calculatedItem formula="' +
        text(expr) +
        '"><pivotArea cacheIndex="1" outline="0" fieldPosition="' +
        pos +
        '"><references count="1"><reference field="' +
        i +
        '" count="1"><x v="' +
        index +
        '"/></reference></references></pivotArea></calculatedItem>',
    );
  }
  const measures = [];
  for (const v of l.values) {
    if (!v.calc) {
      measures.push(v);
      continue;
    }
    if (v.caption.length > 255) return null;
    const expr = formula(v.calc, (i) => quote(fields[i]));
    if (expr.length > 8192) return null;
    let field = columns.findIndex((c) => c.name === v.caption && c.formula === expr);
    if (field < 0) {
      if (names.has(itemKey(v.caption))) return null;
      field = columns.length;
      names.add(itemKey(v.caption));
      columns.push({ name: v.caption, formula: expr });
    }
    measures.push({ ...v, field });
  }
  const rows = l.rows.flatMap((i) => axes[i]),
    columnsAxis = l.columns.flatMap((i) => axes[i]);
  const indexes = (ids, groups) =>
    groups.map((g) => {
      const indexes = ids.slice(0, g.heading ?? g.totalLevel ?? ids.length).map((id, j) => {
        const c = columns[id];
        if (c.group || g.calc)
          return (
            c.members.keys.get(itemKey(c.group && !c.dict ? String(g.labels[j]) : g.labels[j])) ??
            c.members.keys.get("null")
          );
        return c.dict.keys.get(itemKey(g.items[0].val[c.source]));
      });
      return { level: g.totalLevel, op: g.op, indexes };
    });
  // Field groups and calculated members are cache-wide in Excel. Sharing a
  // cache between incompatible layouts would change sibling reports on refresh.
  const signature = JSON.stringify([columns.map((c) => [c.name, c.group, c.formula, !!c.dates]), items]);
  return { columns, rows, columnsAxis, measures, items, indexes, signature };
}
export function cacheFieldXml(c, shared) {
  const name = '<cacheField name="' + text(c.name) + '" ';
  if (c.formula) return name + 'numFmtId="0" databaseField="0" formula="' + text(c.formula) + '"/>';
  if (!c.dict) return name + 'numFmtId="0" databaseField="0">' + c.group + "</cacheField>";
  let body;
  if (c.dates) {
    const { first, last, stamps } = c.dates;
    body =
      '<sharedItems containsSemiMixedTypes="0" containsNonDate="0" containsDate="1" containsString="0" minDate="' +
      first +
      '" maxDate="' +
      last +
      '" count="' +
      stamps.length +
      '">' +
      stamps.map((v) => '<d v="' + v + '"/>').join("") +
      "</sharedItems>";
  } else
    body = shared(
      c.members === c.dict || c.group ? c.dict : c.members,
      c.extras.length ? c.dict.values.length : Infinity,
    );
  return name + 'numFmtId="' + (c.dates ? 14 : 0) + '">' + body + c.group + "</cacheField>";
}

// Read arithmetic only. Unsupported Excel functions and external references
// leave the entire original cache graph in preservation mode.
function parseFormula(expr, names, memberField) {
  let at = 0,
    s = "";
  const ident = /'(?:[^']|'')+'|[\p{L}_][\p{L}\p{N}_.]*/uy;
  const scalar = /\s+|[(),^=<>+*/-]|\d*\.?\d+(?:e[-+]?\d+)?/iy;
  function take(pattern) {
    pattern.lastIndex = at;
    const match = pattern.exec(expr);
    if (match) at += match[0].length;
    return match?.[0];
  }
  function name() {
    const part = take(ident);
    if (!part) throw Error("Invalid pivot reference");
    return part.startsWith("'") ? part.slice(1, -1).replaceAll("''", "'") : part;
  }
  if (!expr || expr.length > 8192) throw Error("Invalid calculation");
  while (at < expr.length) {
    const t = take(scalar);
    if (t) {
      s += t;
      continue;
    }
    let n = name();
    if (expr.slice(at).trimStart().startsWith("(")) {
      s += n;
      continue;
    }
    if (memberField != null) {
      if (itemKey(n) !== itemKey(memberField) || expr[at++] !== "[")
        throw Error("Unsupported member reference");
      n = name();
      if (expr[at++] !== "]") throw Error("Invalid item");
    }
    s += "[" + n.replaceAll("]", "]]") + "]";
  }
  return compileCalculation(s, names, memberField != null);
}
function cached(node) {
  const v = node.getAttribute("v");
  if (node.localName === "n") return Number(v);
  if (node.localName === "b") return ["true", "1"].includes(v);
  if (node.localName === "d") return isoDay(v);
  if (node.localName === "s") return v;
  throw Error("Unsupported grouped value");
}
export function readNativeFields(cache, layout, width) {
  const fields = children(child(cache, "cacheFields"), "cacheField");
  const names = fields.slice(0, width).map((c) => c.getAttribute("name"));
  if (names.length !== width) return false;
  const active = new Set([...layout.rows, ...layout.columns]);
  for (const v of layout.values) {
    if (v.field < width) continue;
    const col = fields[v.field];
    const calc = parseFormula(col.getAttribute("formula"), names);
    Object.assign(v, {
      calc,
      caption: col.getAttribute("name"),
      field: calc.find((t) => typeof t === "object").ref,
    });
  }
  const linked = new Map();
  for (const id of active) {
    const col = fields[id];
    const group = child(col, "fieldGroup");
    if (!group) {
      if (id >= width) return false;
      continue;
    }
    const base = Number(group.getAttribute("base"));
    if (!group.hasAttribute("base") || base >= width || !fields[base]) return false;
    const r = child(group, "rangePr");
    let cfg;
    if (r) {
      if (id !== base) return false;
      const by = r.getAttribute("groupBy") || "range";
      if (by === "range") {
        if (!r.hasAttribute("startNum")) return false;
        cfg = {
          kind: "number",
          origin: Number(r.getAttribute("startNum")),
          step: Number(r.getAttribute("groupInterval") || 1),
        };
      } else {
        const kind = by.replace(/s$/, "");
        if (!periods.includes(kind)) return false;
        cfg = { kind };
      }
    } else {
      const links = children(child(group, "discretePr"), "x");
      const labels = children(child(group, "groupItems")).map(cached);
      const values = children(child(fields[base], "sharedItems")).map(cached);
      if (!links.length || links.length !== values.length) return false;
      const sets = new Map();
      let calendar = ["year", "month", "quarter", "day"];
      links.forEach((x, i) => {
        const name = labels[Number(x.getAttribute("v"))];
        if (name == null) throw Error("Missing group");
        const value = values[i];
        calendar = calendar.filter((kind) => isoDay(value) && String(groupValue(value, { kind })) === name);
        if (!sets.has(name)) sets.set(name, []);
        sets.get(name).push(itemKey(value));
      });
      const first = String(labels[0]).split(" – <").map(Number);
      const bins = { kind: "number", origin: first[0], step: Number((first[1] - first[0]).toPrecision(14)) };
      const numeric =
        first.length === 2 &&
        Number.isFinite(bins.step) &&
        bins.step > 0 &&
        values.every(
          (v, i) => Number.isFinite(v) && groupValue(v, bins) === labels[Number(links[i].getAttribute("v"))],
        );
      cfg = numeric
        ? bins
        : calendar.length
          ? { kind: calendar[0] }
          : {
              kind: "custom",
              sets: [...sets]
                .map(([name, keys]) => ({ name: String(name), keys }))
                .filter((s) => s.keys.length !== 1 || s.keys[0] !== itemKey(s.name)),
            };
    }
    if (linked.has(base)) {
      const prev = layout.groups[base];
      if (!periods.includes(prev.kind) || !periods.includes(cfg.kind)) return false;
      cfg.levels = [...(prev.levels || [prev.kind]), cfg.kind];
    }
    linked.set(base, id);
    (layout.groups ??= {})[base] = cfg;
    for (const v of layout.values) if (v.base === id) v.base = base;
    for (const axis of ["rows", "columns"])
      layout[axis] = [...new Set(layout[axis].map((i) => (i === id ? base : i)))];
  }
  for (const it of children(child(cache, "calculatedItems"), "calculatedItem")) {
    const refs = descendants(it, "reference"),
      xs = descendants(it, "x");
    if (refs.length !== 1 || xs.length !== 1) return false;
    const field = Number(refs[0].getAttribute("field"));
    if (!active.has(field)) continue;
    const values = children(child(fields[field], "sharedItems"));
    const node = values[Number(xs[0].getAttribute("v"))];
    if (!node || !["1", "true"].includes(node.getAttribute("f"))) return false;
    const calc = parseFormula(
      it.getAttribute("formula"),
      values.filter((n) => n.localName !== "m").map(cached),
      names[field],
    );
    (layout.items ??= []).push({ field, caption: node.getAttribute("v"), calc });
  }
  return true;
}
