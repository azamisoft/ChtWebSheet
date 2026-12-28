export function rotatedBounds(box, degrees) {
  if (!box || !degrees || degrees % 180 === 0) return box;
  const angle = (degrees * Math.PI) / 180;
  const c = Math.abs(Math.cos(angle)),
    s = Math.abs(Math.sin(angle));
  const width = box.width * c + box.height * s,
    height = box.width * s + box.height * c;
  return {
    left: box.left + (box.width - width) / 2,
    top: box.top + (box.height - height) / 2,
    width,
    height,
  };
}

// A rectilinear visibility graph uses only lanes through endpoints and
// obstacle edges. Penalize turns to avoid unnecessary short zigzags.
// The way a line already has is left only for a box it really crosses: a branch
// label stands a few pixels beside its line, and a line that kept the margin from
// its own label ran down the side of the box it leads to (2026-12-28).
export function detour(start, end, boxes, initial, margin = 6) {
  const obstacles = boxes.map((b) => ({
    l: b.left - margin,
    r: b.left + b.width + margin,
    t: b.top - margin,
    b: b.top + b.height + margin,
  }));
  const inside = (p, b) => p.x > b.l && p.x < b.r && p.y > b.t && p.y < b.b;
  const all = obstacles.filter((b) => !inside(start, b) && !inside(end, b));
  const hits = (a, b, r) =>
    a.x === b.x
      ? a.x > r.l && a.x < r.r && Math.max(a.y, b.y) > r.t && Math.min(a.y, b.y) < r.b
      : a.y > r.t && a.y < r.b && Math.max(a.x, b.x) > r.l && Math.min(a.x, b.x) < r.r;
  const blocked = (path, r) => path.some((p, i) => i && hits(path[i - 1], p, r));
  let path = initial;
  const active = new Set();
  const near = margin - 1;
  const itself = (b) => ({ l: b.l + near, r: b.r - near, t: b.t + near, b: b.b - near });
  for (;;) {
    const added = all.filter((b) => !active.has(b) && blocked(path, path === initial ? itself(b) : b));
    if (!added.length) return active.size ? path : null;
    for (const b of added) active.add(b);
    const obstacles = [...active];
    const coords = (values) => [...new Set(values)].sort((a, b) => a - b);
    const xs = coords([start.x, end.x, ...obstacles.flatMap((b) => [b.l, b.r])]);
    const ys = coords([start.y, end.y, ...obstacles.flatMap((b) => [b.t, b.b])]);
    const open = [],
      cost = new Map();
    function push(x, y, axis, prior = null) {
      const p = { x: xs[x], y: ys[y], axis, prior, xIndex: x, yIndex: y };
      if (prior && obstacles.some((b) => hits(p, prior, b))) return;
      const g = prior
        ? prior.g +
          Math.abs(prior.x - p.x) +
          Math.abs(prior.y - p.y) +
          (prior.axis && axis !== prior.axis ? margin * 2 : 0)
        : 0;
      const key = [x, y, axis].join("/");
      if (g >= (cost.get(key) ?? Infinity)) return;
      cost.set(key, g);
      open.push({ ...p, g, key, score: g + Math.abs(end.x - p.x) + Math.abs(end.y - p.y) });
    }
    push(xs.indexOf(start.x), ys.indexOf(start.y), "");
    let found = false;
    while (open.length) {
      open.sort((a, b) => b.score - a.score);
      let p = open.pop();
      if (p.g !== cost.get(p.key)) continue;
      if (p.x === end.x && p.y === end.y) {
        path = [];
        found = true;
        while (p) {
          if (
            path.length >= 2 &&
            ((p.x === path[0].x && p.x === path[1].x) || (p.y === path[0].y && p.y === path[1].y))
          )
            path.shift();
          path.unshift({ x: p.x, y: p.y });
          p = p.prior;
        }
        break;
      }
      const x = p.xIndex,
        y = p.yIndex;
      if (x > 0) push(x - 1, y, "h", p);
      if (x + 1 < xs.length) push(x + 1, y, "h", p);
      if (y > 0) push(x, y - 1, "v", p);
      if (y + 1 < ys.length) push(x, y + 1, "v", p);
    }
    if (!found) return null;
  }
}

export function routeFrame(route) {
  const xs = route.map((p) => p.x),
    ys = route.map((p) => p.y);
  const left = Math.min(...xs) - 4,
    top = Math.min(...ys) - 4;
  const width = Math.max(...xs) - left + 4,
    height = Math.max(...ys) - top + 4;
  const points = route.map((p) => ({ x: (p.x - left) / width, y: (p.y - top) / height }));
  const last = points.at(-1);
  return {
    box: { left, top, width, height },
    route: points,
    points: { x1: points[0].x, y1: points[0].y, x2: last.x, y2: last.y },
  };
}
