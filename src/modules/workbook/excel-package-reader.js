// Share only the immutable import package. A save always uses a fresh, writable ZIP.
// Do not keep a cache between opens or store decompressed XML in the workbook model.
const imports = new WeakMap();
export function readPackage(buffer, zipLibrary) {
  if (!buffer || typeof buffer !== "object") return zipLibrary.loadAsync(buffer);
  if (!imports.has(buffer)) {
    const pending = zipLibrary.loadAsync(buffer).then((zip) => {
      const entries = new Map();
      return {
        files: zip.files,
        file(path) {
          if (arguments.length !== 1) throw new Error("Workbook metadata is read-only");
          const part = zip.file(path);
          if (!part || typeof path !== "string" || part.dir) return part;
          if (!entries.has(path)) {
            const read = Object.create(part);
            let text;
            read.async = (kind, ...rest) => {
              if (!rest.length && (kind === "text" || kind === "string") && /\.(xml|rels)$/i.test(path))
                return (text ??= part.async("string"));
              return part.async(kind, ...rest);
            };
            entries.set(path, read);
          }
          return entries.get(path);
        },
      };
    });
    imports.set(buffer, pending);
  }
  return imports.get(buffer);
}
export function releasePackage(buffer) {
  imports.delete(buffer);
}

// All worksheet metadata except row outlines and cell-level objects lives
// outside sheetData. Avoid building a tree of every cell for each reader.
const headers = new WeakMap();
export async function sheetMetadata(zip, path) {
  if (!headers.has(zip)) headers.set(zip, new Map());
  const files = headers.get(zip);
  if (!files.has(path))
    files.set(
      path,
      zip
        .file(path)
        ?.async("text")
        .then((text) => text.replace(/<((?:[\w.-]+:)?sheetData)\b[^>]*>[\s\S]*?<\/\1\s*>/, "")),
    );
  return files.get(path);
}
