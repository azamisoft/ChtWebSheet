// Map an existing OLE Workbook stream to physical sectors. Never repack a
// compound file just to change a cell: other streams may be opaque objects.
export function compoundWriter(bytes, cfb, stream, raw) {
  const d = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const u32 = (i) => d.getUint32(i, true);
  const size = 2 ** d.getUint16(30, true),
    mini = 2 ** d.getUint16(32, true);
  if (![512, 4096].includes(size) || mini !== 64) return;
  const sector = (n) => {
    if (!Number.isInteger(n) || n < 0 || (n + 2) * size > bytes.length) throw Error("Bad OLE sector");
    return (n + 1) * size;
  };
  const fat = [],
    limit = u32(44);
  const add = (start, count) => {
    for (let i = 0; i < count && fat.length < limit; i++) fat.push(sector(u32(start + 4 * i)));
  };
  add(76, 109);
  const difat = new Set();
  for (let next = u32(68); fat.length < limit; ) {
    if (difat.size >= u32(72) || difat.has(next)) return;
    difat.add(next);
    const start = sector(next);
    add(start, size / 4 - 1);
    next = u32(start + size - 4);
  }
  function chain(first, count, map, next) {
    const blocks = [],
      seen = new Set();
    for (let n = first; blocks.length < count; n = next(n)) {
      if (seen.has(n)) throw Error("Cyclic OLE stream");
      seen.add(n);
      blocks.push(map(n));
    }
    return blocks;
  }
  const normal = (first, count) =>
    chain(first, count, sector, (n) => {
      const start = fat[Math.floor((n * 4) / size)];
      if (start === undefined) throw Error("Short FAT");
      return u32(start + ((n * 4) % size));
    });
  const small = raw.length < u32(56),
    unit = small ? mini : size,
    count = Math.ceil(raw.length / unit);
  let blocks;
  if (small) {
    const root = cfb.FileIndex[0];
    const contents = normal(root.start, Math.ceil(root.size / size)),
      table = normal(u32(60), u32(64));
    function at(list, off) {
      const pos = list[Math.floor(off / size)];
      if (pos === undefined) throw Error("Bad mini stream");
      return pos + (off % size);
    }
    blocks = chain(
      stream.start,
      count,
      (n) => at(contents, n * mini),
      (n) => u32(at(table, n * 4)),
    );
  } else blocks = normal(stream.start, count);
  // Cross-check the sector chain against the independent CFB decoder.
  for (let j = 0; j < raw.length; j++)
    if (raw[j] !== bytes[blocks[Math.floor(j / unit)] + (j % unit)]) return;
  return () => {
    blocks.forEach((start, j) => bytes.set(raw.subarray(j * unit, (j + 1) * unit), start));
    return bytes;
  };
}
