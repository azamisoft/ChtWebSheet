// What has to change in an index so that it holds the units of an export.
//
// An index holds one record per unit: its text (the unit's body, what is handed to the reader) and its lines (the
// unit's search lines, what is searched). Nothing else is kept about a unit, so a record is told by its text: a
// record whose text is the body of a unit is that unit. No list of which record belongs to which unit is stored
// anywhere, and none is needed.
//
// The changes between two versions (compare.js) say which body became which: a record with the older body of a
// modified unit is changed in place instead of being removed and made again.

/** The lines of a unit as they are indexed: without the spaces at their ends, none empty. */
export function linesOf(unit) {
  return (unit.search || []).map((line) => String(line).trim()).filter(Boolean);
}

function countOf(list) {
  const count = new Map();
  for (const item of list) count.set(item, (count.get(item) || 0) + 1);
  return count;
}

/** What to add to and what to take from the lines a record has: {add: [text], remove: [line]} (a line: {id, text}). */
export function planLines(wanted, lines = []) {
  const need = countOf(wanted);
  const remove = [];
  for (const line of lines) {
    const left = need.get(line.text) || 0;
    if (left > 0) need.set(line.text, left - 1);
    else remove.push(line);
  }
  const add = [];
  for (const text of wanted) {
    const left = need.get(text) || 0;
    if (left > 0) { add.push(text); need.set(text, left - 1); }
  }
  return { add, remove };
}

/**
 * units: the units the index is to hold. records: what it holds, [{id, text, lines: [{id, text}]}].
 * changes: compareUnits(older, newer), when the index is known to hold the older version; optional.
 * Returns
 *   create   [unit]                       units with no record
 *   update   [{record, unit}]             a record with the older body of a modified unit: its text is replaced
 *   remove   [record]                     records that are no unit
 *   lines    [{record, unit, add, remove}] records, kept or updated, whose lines are not the unit's
 *   keep     how many records already are their unit, text and lines
 *   drift    true when the index did not hold what `changes` says it held (it is brought in line all the same)
 */
export function planSync(units, records = [], changes = null) {
  const byText = new Map();
  for (const record of records) {
    if (!byText.has(record.text)) byText.set(record.text, []);
    byText.get(record.text).push(record);
  }
  // Several records can have one text (a run stopped after it put a unit in anew and before it took the old record
  // out): the one whose lines are nearest to the unit's is the unit, and the others are removed.
  const take = (text, unit) => {
    const list = byText.get(text);
    if (!list || !list.length) return null;
    if (list.length === 1) return list.shift();
    const wanted = linesOf(unit);
    const cost = list.map((record) => { const { add, remove } = planLines(wanted, record.lines); return add.length + remove.length; });
    return list.splice(cost.indexOf(Math.min(...cost)), 1)[0];
  };
  const plan = { create: [], update: [], remove: [], lines: [], keep: 0, drift: false };
  const pending = [];
  const settle = (record, unit) => {
    const { add, remove } = planLines(linesOf(unit), record.lines);
    if (add.length || remove.length) plan.lines.push({ record, unit, add, remove });
    return add.length || remove.length;
  };
  for (const unit of units) {
    const record = take(unit.body, unit);
    if (!record) { pending.push(unit); continue; }
    if (!settle(record, unit)) plan.keep += 1;
  }
  const older = new Map((changes?.modified || []).map((change) => [change.key, change.before]));
  for (const unit of pending) {
    const before = older.get(unit.key);
    const record = before ? take(before.body, unit) : null;
    if (record) { plan.update.push({ record, unit }); settle(record, unit); }
    else plan.create.push(unit);
  }
  for (const list of byText.values()) plan.remove.push(...list);

  if (changes) {
    // A modified unit that could not be changed in place is in `create`, so the units made tell that too.
    const keys = (list) => list.map((unit) => unit.key).sort().join("\n");
    const linesOnly = changes.modified.filter((change) => !change.changed.includes("body")).map((change) => change.after);
    plan.drift = keys(plan.create) !== keys(changes.added)
      || plan.remove.length !== changes.removed.length
      || plan.remove.some((record) => !changes.removed.some((unit) => unit.body === record.text))
      || keys(plan.lines.filter((item) => !plan.update.some((u) => u.record === item.record)).map((item) => item.unit)) !== keys(linesOnly)
      || plan.lines.some((item) => plan.update.some((u) => u.record === item.record) && !changes.modified.find((c) => c.key === item.unit.key)?.changed.includes("search"));
  }
  return plan;
}
