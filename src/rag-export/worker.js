import { createRagArchive } from "./export.js";

self.onmessage = async ({ data }) => {
  try {
    const result = await createRagArchive(data.inputs, { ...data.options, onProgress: (progress) => self.postMessage({ type: "progress", ...progress }) });
    self.postMessage({ type: "complete", ...result }, [result.buffer]);
  } catch (error) {
    self.postMessage({ type: "error", error: String(error?.message || error) });
  }
};
