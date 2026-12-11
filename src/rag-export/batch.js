import { ragBaseName } from "./export.js";

export const RAG_FILE_ACCEPT = ".html,.htm,.xlsx,.xlsm,.xls";
export const isRagSourceFile = (name) => /\.(?:html?|xlsx?|xlsm)$/i.test(name) && !String(name).startsWith("~$");
const cancelled = (signal) => signal?.throwIfAborted();

export function sourcesFromFiles(files, { recursive = true } = {}) {
  return Array.from(files).filter((file) => isRagSourceFile(file.name) && (recursive || (file.webkitRelativePath || "").split("/").length <= 2))
    .map((file) => ({ name: file.name, path: file.webkitRelativePath || file.name, getFile: async () => file }))
    .sort((a, b) => a.path.localeCompare(b.path));
}

export async function sourcesFromDirectory(directory, { recursive = true, signal } = {}) {
  const sources = [];
  async function visit(handle, prefix) {
    cancelled(signal);
    for await (const [name, entry] of handle.entries()) {
      cancelled(signal);
      const path = `${prefix}/${name}`;
      if (entry.kind === "directory" && recursive) await visit(entry, path);
      if (entry.kind === "file" && isRagSourceFile(name)) sources.push({ name, path, getFile: () => entry.getFile() });
    }
  }
  await visit(directory, directory.name);
  return sources.sort((a, b) => a.path.localeCompare(b.path));
}

export function nextRagZipName(source, reserved) {
  const base = ragBaseName(source);
  let name = `${base}.rag.zip`, suffix = 2;
  while (reserved.has(name.toLowerCase())) name = `${base} (${suffix++}).rag.zip`;
  reserved.add(name.toLowerCase());
  return name;
}

export async function directoryDestination(directory, signal) {
  const reserved = new Set();
  for await (const [name] of directory.entries()) { cancelled(signal); reserved.add(name.toLowerCase()); }
  return {
    allocateName: (source) => nextRagZipName(source, reserved),
    async write(name, buffer) {
      // Recheck immediately before creating the file, including directories with
      // the same name. Never truncate a file that was already in the destination.
      let exists = false;
      try { await directory.getFileHandle(name); exists = true; }
      catch (error) { if (error.name === "TypeMismatchError") exists = true; else if (error.name !== "NotFoundError") throw error; }
      if (exists) throw new Error(`Output already exists: ${name}`);
      const handle = await directory.getFileHandle(name, { create: true });
      let writable;
      try {
        writable = await handle.createWritable();
        await writable.write(new Blob([buffer], { type: "application/zip" }));
        await writable.close();
      } catch (error) {
        try { await writable?.abort(); } catch { /* Preserve the original error. */ }
        try { await directory.removeEntry(name); } catch { /* A failed filesystem may also reject cleanup. */ }
        throw error;
      }
    },
  };
}

// Import, convert and write one source at a time. Callers supply their importer,
// worker/CLI converter and destination, so this is reusable outside the dialog.
export async function runRagBatch(sources, { readModel, createArchive, destination, language, signal, onUpdate = () => {} }) {
  const results = sources.map((source) => ({ source: source.path, status: "queued" }));
  let fatalError = null;
  const update = (index, patch) => { Object.assign(results[index], patch); onUpdate(index, { ...results[index] }); };
  for (const [index, source] of sources.entries()) {
    if (signal?.aborted || fatalError) { update(index, { status: "notProcessed" }); continue; }
    try {
      update(index, { status: "reading" });
      // Let the dialog paint before a potentially expensive workbook import.
      await new Promise((resolve) => setTimeout(resolve, 0));
      cancelled(signal);
      const file = await source.getFile();
      const model = await readModel(file, { signal });
      cancelled(signal);
      const name = await destination.allocateName(source.name);
      update(index, { status: "converting", output: name });
      const archive = await createArchive([{ model, baseName: ragBaseName(name) }], { signal, options: { language } });
      cancelled(signal);
      update(index, { status: "writing" });
      // Once writing starts, finish/close this ZIP before honoring Stop. Already
      // completed files remain available; the next file will not be started.
      await destination.write(name, archive.buffer);
      const summary = archive.reports[0].summary;
      update(index, { status: summary.regions || summary.lines || summary.images || summary.cells ? "review" : "done", summary });
    } catch (error) {
      if (signal?.aborted && error.name === "AbortError") update(index, { status: "notProcessed" });
      else {
        update(index, { status: "failed", error: String(error?.message || error) });
        if (["NotAllowedError", "SecurityError", "QuotaExceededError"].includes(error.name) && results[index].output) fatalError = String(error.message || error);
      }
    }
  }
  return { results, fatalError, stopped: !!signal?.aborted || !!fatalError,
    exported: results.filter((r) => ["done", "review"].includes(r.status)).length,
    failed: results.filter((r) => r.status === "failed").length,
    remaining: results.filter((r) => r.status === "notProcessed").length };
}
