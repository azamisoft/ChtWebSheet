// Two exports of one workbook, compared unit by unit.
//
// A unit is the same unit in both when its key is the same (units.js: the sheet, the headings above it, its kind and
// its title). What is handed to a reader and what is indexed are its body and its search lines: a unit whose body or
// search lines differ has to be indexed again; one that only stands elsewhere (other rows, a renamed object) keeps its
// index and needs its record brought up to date. The numbers that count sheets and units (the id, the anchor's
// sheet_index) say nothing about a unit: a sheet put in front changes them for every unit behind it, and none of
// those units changed.
import { assignUnitKeys } from "./units.js";

const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
const record = ({ id, anchor, ...unit }) => { const { sheet_index, ...place } = anchor || {}; return { ...unit, anchor: place }; };

function byKey(units) {
  // An export written before units had keys is given them the same way.
  const list = units.every((unit) => typeof unit.key === "string" && unit.key) ? units : assignUnitKeys(units.map((unit) => ({ ...unit })));
  const map = new Map();
  for (const unit of list) {
    if (map.has(unit.key)) throw new Error(`two units have the key ${JSON.stringify(unit.key)}`);
    map.set(unit.key, unit);
  }
  return map;
}

/**
 * before, after: the units of the older and of the newer export. Returns
 *   added      units of the newer export that the older has not
 *   removed    units of the older export that the newer has not
 *   modified   {key, changed: ["body" | "search"], before, after}: to be indexed again
 *   relocated  {key, before, after}: the same body and search lines, another place (anchor) or other meta
 *   unchanged  how many units are the same, not counting the numbers that count sheets and units
 * in the order of the newer export (removed: of the older).
 */
export function compareUnits(before = [], after = []) {
  const old = byKey(before);
  const now = byKey(after);
  const result = { added: [], removed: [], modified: [], relocated: [], unchanged: 0 };
  for (const [key, unit] of now) {
    const was = old.get(key);
    if (!was) { result.added.push(unit); continue; }
    const changed = ["body", "search"].filter((field) => !same(was[field], unit[field]));
    if (changed.length) result.modified.push({ key, changed, before: was, after: unit });
    else if (!same(record(was), record(unit))) result.relocated.push({ key, before: was, after: unit });
    else result.unchanged += 1;
  }
  for (const [key, unit] of old) if (!now.has(key)) result.removed.push(unit);
  return result;
}
