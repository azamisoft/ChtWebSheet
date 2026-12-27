// Dify as the index of design books.
//
//   one knowledge base   per git folder of documents
//   one document         per design book (named by its path in the folder), parent-child chunks
//   one parent chunk     per unit: its body, the text handed to the reader
//   one child chunk      per search line of the unit: what is searched
//   the document's metadata `git_commit` and `exporter`: which version of the book the chunks are
//   the document's metadata `project`, `book` and `title`: the book's card (src/rag-export/book-card.js), by which a
//                        search is kept to one project or one book of a knowledge base that holds many
//
// Dify keeps a chunk's text as it is given and cuts nothing that comes in chunk by chunk, so a unit stays one chunk.
// It keeps nothing else about a chunk: a chunk is found again by its text (src/rag-export/sync-plan.js).
// Checked against Dify 1.21.0. Calls for one document go one after another: Dify refuses a change to a document
// while another change to it is being indexed.

import { CARD_FIELDS } from "../src/rag-export/book-card.js";

/** Never in a text: the marks the document's chunking rule cuts at. Only the tool's own bulk loading uses them. */
export const UNIT_MARK = "⟦unit⟧";
export const LINE_MARK = "⟦line⟧";
export const VERSION_FIELDS = ["git_commit", "exporter"];
export { CARD_FIELDS };
/**
 * How many search lines a search inside Dify takes from a knowledge base this tool makes. A workflow's knowledge
 * search - and so an application's MCP server - takes what the knowledge base itself says, whatever Top K the search
 * names; a knowledge base that says nothing gives 4 lines, which is 2 or 3 units (Dify 1.21.0; measured on a design
 * book: 2.7 units and 0.89 of the answers in them, against 5.5 units and 0.97 with 10 lines).
 */
export const SEARCH_LINES = 10;

const PLACEHOLDER = "…";
const PAGE = 100;

export class DifyError extends Error {
  constructor(message, status, code) { super(message); this.status = status; this.code = code; }
}

export class DifyIndex {
  /** base: the service API's address (…/v1). key: a knowledge-base API key. */
  constructor({ base, key, fetch = globalThis.fetch, wait = (ms) => new Promise((resolve) => setTimeout(resolve, ms)), busyTries = 40, batchLines = 60 }) {
    if (!base || !key) throw new Error("the address and the key of Dify are needed (DIFY_API_BASE, DIFY_DATASET_API_KEY)");
    Object.assign(this, { base: String(base).replace(/\/+$/, ""), key, fetch, wait, busyTries, batchLines });
  }

  async call(method, path, body) {
    for (let attempt = 1; ; attempt++) {
      const response = await this.fetch(this.base + path, {
        method,
        headers: { Authorization: `Bearer ${this.key}`, ...(body === undefined ? {} : { "Content-Type": "application/json" }) },
        body: body === undefined ? undefined : JSON.stringify(body),
      });
      const text = await response.text();
      let data = null;
      try { data = text ? JSON.parse(text) : null; } catch { /* not JSON: an error page */ }
      if (response.ok) return data;
      // A document is locked while a change to it is indexed; the change before this one may still be.
      if (response.status === 400 && data?.code === "invalid_action" && attempt < this.busyTries) { await this.wait(500); continue; }
      throw new DifyError(`Dify ${method} ${path.split("?")[0]}: ${response.status} ${data?.message || text.slice(0, 200)}`, response.status, data?.code);
    }
  }

  async pages(path, pick = (data) => data.data) {
    const all = [];
    for (let page = 1; ; page++) {
      const data = await this.call("GET", `${path}${path.includes("?") ? "&" : "?"}page=${page}&limit=${PAGE}`);
      all.push(...(pick(data) || []));
      if (!data.has_more) return all;
    }
  }

  /** The knowledge base of this name, made when there is none and `create` says so. */
  async dataset(name, { create = false } = {}) {
    const found = (await this.pages(`/datasets?keyword=${encodeURIComponent(name)}`)).find((item) => item.name === name);
    if (found || !create) return found || null;
    return this.call("POST", "/datasets", { name, description: "Documents of a git folder, kept in step with it by CWS rag-sync.", indexing_technique: "high_quality", permission: "only_me",
      retrieval_model: { search_method: "semantic_search", reranking_enable: false, top_k: SEARCH_LINES, score_threshold_enabled: false } });
  }

  /** How many search lines the knowledge base says a search inside Dify takes from it (one that says nothing shows 2 and gives 4). */
  searchLines(dataset) {
    const lines = dataset?.retrieval_model_dict?.top_k;
    return Number.isInteger(lines) ? lines : null;
  }

  /** Sets that number; the rest of the knowledge base's retrieval setting stays as it is. */
  async setSearchLines(dataset, lines) {
    const now = dataset.retrieval_model_dict || {};
    const kept = Object.fromEntries(Object.entries(now).filter(([, value]) => value !== null && value !== undefined));
    await this.call("PATCH", `/datasets/${dataset.id}`, { retrieval_model: { search_method: "semantic_search", reranking_enable: false, score_threshold_enabled: false, ...kept, top_k: lines } });
  }

  /** The document of this name: {id, name, version: {commit, exporter}}, or null. */
  async document(datasetId, name) {
    const found = (await this.pages(`/datasets/${datasetId}/documents?keyword=${encodeURIComponent(name)}`)).find((item) => item.name === name);
    if (!found) return null;
    const value = (field) => (found.doc_metadata || []).find((item) => item.name === field)?.value || null;
    return { id: found.id, name: found.name, form: found.doc_form, version: { commit: value("git_commit"), exporter: value("exporter") },
      card: Object.fromEntries(CARD_FIELDS.map((field) => [field, value(field)])) };
  }

  /** A new, empty document for a book. Its one chunk is a placeholder, which is no unit and goes with the first sync. */
  async createDocument(datasetId, name, { language = "Japanese" } = {}) {
    const made = await this.call("POST", `/datasets/${datasetId}/document/create-by-text`, {
      name, text: PLACEHOLDER, doc_form: "hierarchical_model", doc_language: language, indexing_technique: "high_quality",
      process_rule: { mode: "hierarchical", rules: {
        pre_processing_rules: [{ id: "remove_extra_spaces", enabled: false }, { id: "remove_urls_emails", enabled: false }],
        segmentation: { separator: UNIT_MARK, max_tokens: 4000 }, parent_mode: "paragraph",
        subchunk_segmentation: { separator: LINE_MARK, max_tokens: 4000 },
      } },
    });
    for (let i = 0; i < 240; i++) {
      const status = (await this.call("GET", `/datasets/${datasetId}/documents/${made.batch}/indexing-status`)).data?.[0];
      if (status?.indexing_status === "completed") return { id: made.document.id, name, form: "hierarchical_model", version: { commit: null, exporter: null } };
      if (status?.indexing_status === "error") throw new DifyError(`Dify could not index the new document: ${status.error || "no reason given"}`, 0, "indexing_error");
      await this.wait(500);
    }
    throw new DifyError("Dify did not finish indexing the new document", 0, "indexing_timeout");
  }

  /** What the document holds: [{id, text, lines: [{id, text}]}]. */
  async records(datasetId, documentId) {
    const segments = await this.pages(`/datasets/${datasetId}/documents/${documentId}/segments`);
    return segments.map((segment) => ({ id: segment.id, text: segment.content, lines: (segment.child_chunks || []).map((child) => ({ id: child.id, text: child.content })) }));
  }

  /**
   * Adds units, each as a parent chunk with its lines as child chunks. Returns the records made.
   * Dify makes the child chunks of a new chunk itself, by cutting its text at the document's line mark, and indexes
   * them together: so a unit goes in as its lines joined by that mark, and its body is put in its place right after.
   * That is several times faster than a call per line. What Dify made is returned as it is; the caller compares it
   * with the unit's lines and corrects what differs.
   */
  async addUnits(datasetId, documentId, units, linesOf) {
    const path = `/datasets/${datasetId}/documents/${documentId}/segments`;
    const made = [];
    let batch = [];
    let size = 0;
    const flush = async () => {
      if (!batch.length) return;
      const texts = batch.map((unit) => {
        const lines = linesOf(unit);
        return lines.length && lines.every((line) => !line.includes(LINE_MARK)) ? lines.join(LINE_MARK) : unit.body;
      });
      const created = (await this.call("POST", path, { segments: texts.map((content) => ({ content })) })).data || [];
      if (created.length !== batch.length) throw new DifyError(`Dify made ${created.length} chunks for ${batch.length} units`, 0, "count");
      for (const [i, segment] of created.entries()) {
        if (texts[i] !== batch[i].body) await this.setText(datasetId, documentId, segment.id, batch[i].body);
        made.push({ id: segment.id, text: batch[i].body, lines: (segment.child_chunks || []).map((child) => ({ id: child.id, text: child.content })), unit: batch[i] });
      }
      batch = [];
      size = 0;
    };
    for (const unit of units) {
      const count = Math.max(1, linesOf(unit).length);
      if (batch.length && size + count > this.batchLines) await flush();
      batch.push(unit);
      size += count;
    }
    await flush();
    return made;
  }

  /** Replaces a chunk's text. Its child chunks stay as they are. */
  async setText(datasetId, documentId, recordId, text) {
    const data = (await this.call("POST", `/datasets/${datasetId}/documents/${documentId}/segments/${recordId}`, { segment: { content: text, regenerate_child_chunks: false } })).data;
    if (data?.content !== text) throw new DifyError("Dify did not keep a chunk's text as given", 0, "text");
  }

  async removeRecord(datasetId, documentId, recordId) {
    await this.call("DELETE", `/datasets/${datasetId}/documents/${documentId}/segments/${recordId}`);
  }

  /**
   * What a reader has to know after `count` chunks were removed. Dify answers the removal at once and takes the
   * chunk's lines out of its vector index afterwards, in a background task (1.21: 103 chunks took four and a half
   * minutes). Until then a search still matches those lines, drops them because their chunk is gone, and so returns
   * fewer results than were asked for. A few chunks are gone within seconds: nothing is said of fewer than ten.
   */
  removalNote(count) {
    return count >= 10 ? `note: Dify takes the ${count} removed chunks out of its search index in the background (minutes for a hundred); until it has, a search returns fewer results` : "";
  }

  async addLine(datasetId, documentId, recordId, text) {
    await this.call("POST", `/datasets/${datasetId}/documents/${documentId}/segments/${recordId}/child_chunks`, { content: text });
  }

  async removeLine(datasetId, documentId, recordId, lineId) {
    await this.call("DELETE", `/datasets/${datasetId}/documents/${documentId}/segments/${recordId}/child_chunks/${lineId}`);
  }

  /** Writes values into the document's metadata, in one call. The fields are made in the knowledge base when missing; a field with no value is left as it is. */
  async setFields(datasetId, documentId, values) {
    const wanted = Object.entries(values).filter(([, value]) => value !== undefined && value !== null && value !== "");
    let fields = (await this.call("GET", `/datasets/${datasetId}/metadata`)).doc_metadata || [];
    for (const [name] of wanted) {
      if (!fields.some((field) => field.name === name)) fields = [...fields, await this.call("POST", `/datasets/${datasetId}/metadata`, { type: "string", name })];
    }
    const id = (name) => fields.find((field) => field.name === name).id;
    await this.call("POST", `/datasets/${datasetId}/documents/metadata`, { operation_data: [{ document_id: documentId, partial_update: true,
      metadata_list: wanted.map(([name, value]) => ({ id: id(name), name, value: String(value) })) }] });
  }

  /**
   * Writes which version of the book the document's chunks are and, with it, the book's card (src/rag-export/book-card.js):
   * the version is written last, and the card is of that version.
   */
  async setVersion(datasetId, documentId, { commit, exporter, card = {} }) {
    await this.setFields(datasetId, documentId, { ...Object.fromEntries(CARD_FIELDS.map((field) => [field, card[field]])), git_commit: commit, exporter });
  }

  /** Writes the card alone: for a book whose chunks are of the right version and were put in before books had cards. */
  async setCard(datasetId, documentId, card) {
    await this.setFields(datasetId, documentId, Object.fromEntries(CARD_FIELDS.map((field) => [field, card[field]])));
  }

  async removeDocument(datasetId, documentId) {
    await this.call("DELETE", `/datasets/${datasetId}/documents/${documentId}`);
  }

  /** The chunks a question finds: [{score, text, lines: [{score, text}]}]. */
  async search(datasetId, query, top = 4) {
    const data = await this.call("POST", `/datasets/${datasetId}/retrieve`, { query, retrieval_model: { search_method: "semantic_search", reranking_enable: false, top_k: top, score_threshold_enabled: false } });
    return (data.records || []).map((record) => ({ score: record.score, document: record.segment?.document?.name || "", text: record.segment?.content || "",
      lines: (record.child_chunks || []).map((child) => ({ score: child.score, text: child.content })) }));
  }
}
