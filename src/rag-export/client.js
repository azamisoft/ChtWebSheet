import RagExportWorker from "./worker.js?worker&inline";
import { ragMessage } from "./messages.js";

// Shared by single and batch export. A job owns one worker and releases it on
// completion, failure or cancellation; no workbook is retained between jobs.
export function exportRagInWorker(inputs, { signal, options, onProgress } = {}) {
  return new Promise((resolve, reject) => {
    signal?.throwIfAborted();
    const worker = new RagExportWorker();
    const finish = (callback, value) => {
      signal?.removeEventListener("abort", abort);
      worker.terminate();
      callback(value);
    };
    const abort = () => finish(reject, signal.reason || new DOMException("Cancelled", "AbortError"));
    signal?.addEventListener("abort", abort, { once: true });
    worker.onerror = () => finish(reject, new Error(ragMessage(options?.language, "workerError")));
    worker.onmessageerror = () => finish(reject, new Error(ragMessage(options?.language, "workerError")));
    worker.onmessage = ({ data }) => {
      if (data.type === "progress") onProgress?.(data);
      if (data.type === "complete") finish(resolve, data);
      if (data.type === "error") finish(reject, new Error(data.error));
    };
    try { worker.postMessage({ inputs, options }); } catch (error) { finish(reject, error); }
  });
}
