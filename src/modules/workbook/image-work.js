// A separate cache per export. A source can occur at many anchors across
// sheets. Reuse the original geometry and encode once per requested size.
export function imageWork(cache, source, dimensions, compute) {
  if (!cache || !source) return compute();
  let sizes = cache.get(source);
  if (!sizes) cache.set(source, (sizes = new Map()));
  const key = dimensions
    ? String(Number(dimensions.width) || 0) + "x" + String(Number(dimensions.height) || 0)
    : "";
  if (sizes.has(key)) return sizes.get(key);
  const value = Promise.resolve(compute()).catch((error) => {
    sizes.delete(key);
    throw error;
  });
  sizes.set(key, value);
  return value;
}
