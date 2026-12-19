// Only turn complete in-grid A1 references into coordinates. Out-of-grid
// identifiers such as XFE1 can themselves be valid Excel defined names.
export function inGrid(body, maxRows, maxCols, columnNumber) {
  return body.split(":").every((part) => {
    const m = /^\$?([A-Z]{1,3})?\$?(\d+)?$/i.exec(part);
    return (
      m &&
      (m[1] || m[2]) &&
      (!m[1] || columnNumber(m[1]) <= maxCols) &&
      (!m[2] || (+m[2] > 0 && +m[2] <= maxRows))
    );
  });
}

export function offsetReference(body, dy, dx, { maxRows, maxCols, columnName, columnNumber }) {
  const result = [];
  for (const point of body.split(":")) {
    const parts = /^(?:(\$?)([a-z]{1,3}))?(?:(\$?)(\d+))?$/i.exec(point);
    if (!parts || !parts[0]) return body;
    const [, ca, c, ra, r] = parts;
    const x = c && columnNumber(c) + (ca ? 0 : dx),
      y = r && +r + (ra ? 0 : dy);
    if ((c && (x < 1 || x > maxCols)) || (r && (y < 1 || y > maxRows))) return "#REF!";
    result.push((c ? ca + columnName(x) : "") + (r ? ra + y : ""));
  }
  return result.join(":");
}

// Replacements are made against source offsets, never against text emitted
// by previous replacements. The mapper cannot consume names or literals.
export function transformReferences(formula, tokens, map) {
  let result = "",
    cursor = 0;
  for (const token of tokens) {
    const next = map(token);
    if (next === token.text) continue;
    if (token.start < cursor || formula.slice(token.start, token.end) !== token.text || !next)
      throw new Error("Invalid formula reference edit");
    result += formula.slice(cursor, token.start) + next;
    cursor = token.end;
  }
  return cursor ? result + formula.slice(cursor) : formula;
}

// A rectangular dependency moves only when all of its rows (horizontal
// edit) or all of its columns (vertical edit) participate in the shift.
export function coversBand(ctx, range) {
  if (!ctx.band) return true;
  const vertical = ctx.axis === "row";
  return (
    (vertical ? range.left : range.top) >= ctx.band.low &&
    (vertical ? range.right : range.bottom) <= ctx.band.high
  );
}

// Table totals summarize a set of records. They are not record formulas
// copied by an offset. Map the surviving endpoints, including $ anchors,
// through a stable compaction. Do not move addresses below/beside the table.
export function compactTableReference(body, { area, sources, first }, columnNumber) {
  const parts = body.split(":").map((s) => /^(\$?([A-Z]{1,3})\$?)(\d+)$/i.exec(s));
  if (
    parts.some(
      (p) =>
        !p ||
        columnNumber(p[2]) < area.left ||
        columnNumber(p[2]) > area.right ||
        +p[3] < area.top ||
        +p[3] > area.bottom,
    )
  )
    return body;
  const a = +parts[0][3],
    b = +parts.at(-1)[3];
  function countBefore(row) {
    if (row <= first) return row;
    let low = 0,
      high = sources.length;
    while (low < high) {
      const mid = (low + high) >>> 1;
      if (sources[mid] < row) low = mid + 1;
      else high = mid;
    }
    return first + low;
  }
  const top = countBefore(Math.min(a, b));
  const end = countBefore(Math.max(a, b) + 1) - 1;
  if (end < top) return "#REF!";
  const rows = a <= b ? [top, end] : [end, top];
  return parts.map((p, i) => p[1] + rows[i]).join(":");
}
