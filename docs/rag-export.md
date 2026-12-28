# RAG export

The File menu's **Export RAG Data** command exports the current in-memory workbook,
including unsaved edits, as `<name>.rag.zip`. It does not save or rename the workbook.
The dialog supports Japanese, Chinese and English. It opens in the CWS interface
language (the language menu at the top right). A language picked in the dialog, which also
sets the language of the notes written into the output, is remembered until the interface
language changes. The File and Tools menu commands always follow the interface language.
The archive contains the existing tool's two default outputs:

- `<name>.units.jsonl`: one retrieval unit per line, with body, search text, source
  sheet/cell/object anchors and extraction metadata.
- `<name>.units.md`: readable Markdown, including Mermaid flowcharts and sequences.

Processing runs locally in a Web Worker. Nothing is uploaded, and no OCR or vision
service is invoked. The native file picker is optional; browsers without it download
the ZIP normally. Cancel terminates the export worker before writing starts.

## Reuse and batch export

The **ツール** (Tools) tab, immediately before Help, contains **Batch Export RAG Data**.
Select multiple files or a folder, choose an output folder, then click **Export**.
Folder selection includes subfolders by default; the checkbox limits it to the
selected folder when cleared. Supported inputs are CWS `.html` / `.htm` and Excel
`.xls` / `.xlsx` / `.xlsm`. Other files and Excel `~$` lock files are skipped.

Each source produces its own `<name>.rag.zip`, containing JSONL and Markdown.
Existing destination names and duplicate source names receive numbered suffixes;
existing files are not overwritten. A failed input is reported in its row and the
remaining files continue. Output permission or space errors stop the batch.
**Stop** cancels conversion; if a ZIP is already being written, that write finishes
before stopping. Completed ZIPs remain available. Rows identify exports that need
review, with extraction counts available in the output cell's tooltip.

Batch export reads saved file contents and cached formula results. It does not
recalculate formulas, execute HTML scripts, run workbook queries, or switch the
current editor workbook. The File menu's single-workbook export includes current
unsaved edits. Both dialogs support Japanese, Chinese and English. Browsers without
directory picker support accept a folder through the file input and download each
ZIP separately to the browser's configured download location.

`src/rag-export/units.js` adapts the existing
`RAGTuning/tools/cws_export/cws-units.mjs` converter into CWS. The source tool is not
modified. `export.js` separates workbook conversion and ZIP packaging from the UI:

```js
import { createRagExport, createRagArchive } from "../src/rag-export/export.js";

const result = createRagExport(model, { baseName: "design", language: "en" });
const { buffer, reports } = await createRagArchive([
  { model: firstWorkbook, baseName: "design" },
  { model: secondWorkbook, baseName: "design" },
]);
```

`createRagArchive` also accepts an async iterable and an AbortSignal. It produces
one archive, potentially containing multiple workbooks. Duplicate entry names
receive numbered suffixes, case-insensitively. Each workbook gets its own report.

The batch dialog calls the shared `client.js` worker adapter **once per source**.
`batch.js` exposes `runRagBatch(sources, { readModel, createArchive, destination,
language, signal, onUpdate })`, independently of the UI. Its source descriptors
contain `name`, `path` and a lazy `getFile()`; its destination supplies `allocateName`
and `write`. Folder discovery and collision-safe directory writes are separate
adapters. Import, conversion and output run sequentially so only one source's model
and archive are retained at a time. Each individual workbook and ZIP must still fit
in memory. `modules/workbook/import-model.js` shares the Excel import adapter with normal workbook opening,
including legacy XLS drawings and strikethrough, while isolating style intern pools
and avoiding editor state changes during batch import.

## Comparing two versions

A design book that is kept in git is brought into an index by its changes, not as a
whole. A change counts once it is committed: both versions are read from git, never
from the folder or a browser, so an edit that is only in the page or not committed
yet is not part of any version.

```sh
node scripts/rag-diff.mjs --repo <git folder> --file <path in the repo> [--from <rev>] [--to <rev>] [--language ja] [--json]
```

`--to` defaults to `HEAD`. Without `--from` (a book that is not in the index yet)
every unit is added. git cannot say which units changed, because a CWS file keeps its
workbook as one line of JSON; so both versions are exported and their units compared
(`src/rag-export/compare.js`, `compareUnits(before, after)`):

- `added`, `removed`: units only one version has.
- `modified`: the body or the search lines differ. These are indexed again.
- `relocated`: the same body and search lines at another place (other rows) or with
  other metadata. The index keeps its text.
- `unchanged`: a count.

Every unit carries a `key` next to its `id`: the sheet name, the headings above it,
its kind and its title, joined by ` ＞ ` (`document` for the document unit; units with
the same names get ` #2`, ` #3` in their order). The `id` counts sheets and units, so
a sheet or a table added in front gives every unit behind it another `id` although
nothing in it changed; the `key` stays, and it is what tells one unit in two versions
from a new one. The `id` and the anchor's `sheet_index` are therefore not compared.
Renaming a sheet or a heading gives the units under it new keys: they are removed and
added, and their bodies, which start with those names, differ anyway.

The JSON output also carries the two commits, whether the file has uncommitted
changes (a note only), and `exporter`: a hash of the files that make the units. Two
versions can be compared only when the same rules made both. An index that holds the
units of other rules has to be compared with what it holds, not with an export of its
commit made now.

## Keeping an index in step with git

`scripts/rag-sync.mjs` brings a Dify knowledge base in line with a design book as it is
committed. It is the comparison above with the writing added; it keeps no data of its own.

```sh
DIFY_API_BASE=http://127.0.0.1:8180/v1 DIFY_DATASET_API_KEY=... \
node scripts/rag-sync.mjs --repo <git folder> --file <path in the repo> [--dataset <knowledge base>] [--to <rev>] [--language ja] [--search-lines <n>] [--dry-run] [--check] [--json]
```

The file may be a ChtWebSheet workbook or a ChtWebDoc document (a CWD HTML as "Save" writes it,
or a CWD JSON). Which it is is told by what the file holds, not by its name: both products save
`.html`. The units of a document are made by ChtWebDoc's own export, `scripts/rag-units.mjs` in
the ChtWebDoc folder (`CHTWEBDOC_HOME`, by default the folder `ChtWebDoc` beside this one), and
the export rules named in the index are ChtWebDoc's. Everything after the export is the same for
both: units are compared by their keys, a chunk is found again by its text, and the commit is
written last. `scripts/rag-diff.mjs` takes such a file too.

What is where in Dify (`scripts/rag-sync-dify.mjs`, checked against Dify 1.21.0):

| In the export | In Dify |
|---|---|
| the git folder | one knowledge base, named after the folder unless `--dataset` says otherwise |
| a design book | one document, named by its path in the folder, with parent-child chunks |
| a unit's `body` | a parent chunk: the text handed to the reader |
| a unit's `search` lines | the child chunks of that parent: what is searched |
| the commit and the export rules | the document's metadata `git_commit` and `exporter` |
| the book's card | the document's metadata `project`, `book` and `title` |

The card (`src/rag-export/book-card.js`) says which book a document is and of which project:
`project` is the folder the book lies in (none for a book at the top of the git folder), `book`
its path in the folder, `title` what its units call it (the first part of their first line).
It is made from the path and the units, so there is nothing to keep by hand, and it is written
with the version; a book that was put in before books had cards gets its card on the next run,
without a chunk being touched ("its card was written"). An index that holds many books is read
by these three: ChtCortex's knowledge base plugin keeps a search to one project or one book
with them, gives every book that has something to say its share of a search, and draws its map
of a project (books, chapters, the names books share) from the units themselves. The fields
are made in the knowledge base when it has none of that name.

The only thing the index keeps about a book is that version. When it is the book's commit
(the newest commit that changed the file, so commits to other files do not count) there is
nothing to do and nothing is read. Otherwise both versions are read from git, compared, and
only the units that were added, removed or modified are written; a modified unit keeps its
chunk and gets the new text and the lines that differ.

No list of which chunk belongs to which unit is stored anywhere. Dify keeps a chunk's text
exactly as given and does not cut what comes in chunk by chunk, so a chunk is found again by
its text (`src/rag-export/sync-plan.js`, `planSync(units, records, changes)`). The same
comparison by contents is used on its own when git cannot say what changed: the index was
made by other export rules, or names a commit the folder does not have.

The version is written last, after the document was read back and holds exactly the units of
the commit. A run that stopped half-way leaves the old version in place and is finished by
running it again. `--check` compares the document with the commit even when the versions
agree, and reports when someone changed it by hand. `--dry-run` prints what would be done.
A book that is no longer in the commit has its document taken out of the knowledge base.

New units are loaded in bulk: Dify makes the child chunks of a new chunk itself by cutting
its text at the document's line mark and indexes them together, so a unit goes in as its
lines joined by that mark and its body is put in its place right after. What Dify made is
compared with the unit's lines and corrected line by line where it differs. Calls for one
document go one after another; Dify refuses a change while the previous one is being indexed.

A chunk whose lines differ is corrected a line at a time only while that takes few calls. A
line costs a call to add it and a call to take the old one out, each about 2.4 s on Dify
1.21: a book whose 945 lines had all changed (other export rules) took 75 minutes that way.
So a chunk that needs more than `REPLACE_ABOVE` (4) such calls is not corrected: its unit is
put in anew with the bulk load, and the old chunk is taken out after that (the same 945
lines: two and a half minutes). When a run stops between the two, both chunks have the
unit's text; the next run takes the one with the unit's lines as the unit and removes the
other.

Dify answers the removal of a chunk at once and takes its lines out of the vector index
afterwards, in a background task (103 chunks: four and a half minutes). Until then a search
still matches those lines, drops them because their chunk is gone, and returns fewer
results than were asked for: a measurement taken in that time is not valid. The command
says so when it removed ten chunks or more.

A knowledge base has a retrieval setting of its own, and a search made inside Dify uses it:
the knowledge retrieval node of a workflow (and so the MCP server of that workflow, which is
how a coding assistant asks) takes from each knowledge base as many search lines as the
knowledge base's own Top K says, 4 when it was never set; the Top K written on the node only
limits the merged result (Dify 1.21.0, `candidate_search.py`). The service API takes the
number from the call instead, so the two paths differ without a sign. With the same 110
questions the workflow returned 2.7 units to a question and had the right one in the first
five for 0.89 of them; the service API asking for 10 lines returned 5.5 and 0.97. So a
knowledge base this tool makes is created with `SEARCH_LINES` (10) and semantic search; with
10 the workflow gives the same results as the service API, question by question. For a
knowledge base that exists the tool changes nothing by itself: it prints the number in force
as a note, and `--search-lines <n>` sets it (only the Top K; the rest of the setting is kept).

A workflow for a coding assistant should hand back text, not the retrieval node's records:
those carry Dify's own fields (ids, positions, hit counts) and were 9,000 to 23,000
characters for one search, of which the chunks were about 60%. A template node that writes
each result as a heading with the document name, the first seven characters of `git_commit`
and the score, then the chunk, with a line of dashes between results, gave 4,000 to 14,600.
The version in the heading is what lets the assistant say which state of the book it read.

How the lines to index were chosen was measured on a real book in Dify with 110 questions
(RAGTuning, D4 in its `docs/analysis_2026-12-04.md`). In a parent-child knowledge base the
number of results asked for counts child chunks, and the children of one parent come back
as one result: of 10 asked for, 5.3 units came back on average. Rows of tables were found
(75 questions, all within the first five). Text under a heading was packed into lines of
up to 700 characters, several unrelated points to a line, and was found less well; with a
paragraph or bullet to a line (`lineChars`, 320) the 19 questions on such text were
answered by the first result more often (0.63 to 0.79), the others unchanged. The unit of
the contents had a line for every sheet, each beginning with the book's name, and took the
places of other units whenever a question named the book: its lines are packed into a few.
Putting the name of the diagram in front of each of its lines made questions on diagrams
worse and was not kept.

## Extraction rules and limits

- Hidden sheets/rows/columns/objects and struck cell text are excluded by default.
  Rich-text cells retain their unstruck runs. `includeHidden` and `includeStruck`
  are explicit core options; the dialog uses the defaults.
- Cross-row newlines are preserved. Width alone no longer causes sentence joining.
  `joinWrappedLines: true` retains the old heuristic for explicit callers. Same-cell
  line breaks stay intact. This avoids joining independent long sentences, at the
  cost of retaining some manually wrapped words.
- Flowcharts use explicit connections first, then endpoint geometry. Separate text
  over a decision diamond is treated as that node's label. Linked line fragments
  can form one edge; mere crossings and ambiguous endpoints are not junctions.
  A line end on or inside a shape ends at that shape, also where other lines end
  at the same point; a shape drawn around others is no such end. A short text
  without a frame (at most 40 half-width characters) within 64 px of a line is
  that line's label: a line has one label, the nearest text wins, and texts that
  cannot be told apart stay unattached. At a decision whose other ways out are
  labelled, the one short text left beside the last way out is its label.
  A text that carries the marker `role: "edge-label"` (below) is the label of the
  line the marker names, also where another line passes nearer, while the drawing
  still fits the marker: the two names are one shape each, one line joins them and
  has no text of its own, and the text stands within the same 64 px of that line.
  Such labels are counted in the diagram's `declared_labels`.
  Inferred edges are marked in diagram metadata and readable notes.
- Headings of one kind in one column are of one level, with two exceptions the
  numbers show. A number that goes deeper stands under the shorter one ("8.1"
  under "8."). And the heading in the first line of a sheet is the title of the
  sheet, holding the rest, where the next heading of its kind does not go on from
  its number: a chapter "8. ..." that has the sheet to itself, with its sections
  "1. ...", "2. ..." written in the same column and style. The document unit's
  search text of such a sheet lists the sections under the title too.
- The first row of a table is its header unless the table has none: a first row
  with numbers or long texts in it and no fill of its own, headings that run down
  the side, or a table of items. A table of items is one whose every cell has the
  same form, a name with a literal value (a number that stands by itself, or a
  colour code), with no two cells about the same names, and whose first row is not
  set apart by a fill or by bold: a colour chart, or a list laid out over several
  columns. Its columns are named by their letters (`A列`, ...; `項目`/`内容` for
  two). "10 月 | 11 月" over "5 件 | 6 件" is not such a table: the cells of a row
  share their name, and the first row stays the header.
- Unresolved line IDs are recorded with sheet names in JSONL and Markdown and
  counted in the completion message. A successful ZIP does not imply all drawing
  relationships have been understood.
- Images without usable labels remain placeholders with `needs_vision` or
  `unread_pictures` metadata. Standalone image placeholders remain in JSONL only,
  matching the source tool. The UI counts unread images.
- Sequence recognition combines merged/bordered cell headers with drawing headers,
  and empty cell-border segments with drawing lifelines, in actual worksheet pixel
  coordinates. Repeated shared borders are deduplicated; compact style ranges,
  shared style zero, variable row/column sizes and mixed sources are supported.
  At least two participants, connected directional messages, unambiguous labels
  and distinct time positions are required. A single unmarked message is uncertain.
- Borderless tables prefer native table ranges, then Agent-declared ranges. Plain
  cell layouts require several aligned records plus header and type/style evidence.
  Merged logical columns, neighboring tables and native headerless tables are
  respected. Alignment alone, numbered instructions and long prose are insufficient.
- Uncertain table candidates stay in the original text stream. Uncertain sequences
  become `source-region` units with original cell text, object text, geometry and
  object IDs. They are not flattened into invented Mermaid. The ZIP completion
  message, JSONL and Markdown identify regions requiring review.

## Agent metadata and remaining limits

CWS and CWS Agent store an optional versioned `semantic` property on drawings,
table objects and anchor cells. Fields are `version: 1`, `kind`, `regionId`, `role`,
and optional participant keys, message `from`/`to`/`order`, or `hasHeaders`.
A flowchart's roles are `node`, `edge` and `edge-label`. The last is written by the
CWS page itself, on a text the Agent placed as the label of one connector: `from`
and `to` are the names of the two shapes that connector joins. The Agent's
operation says so with `branchRelation`; a planned step derives it from the plan's
branches, and the tool loop takes it from the model after checking that the names
are one connector of the task in that direction. The page checks the label when
it applies the batch (exactly that connector exists, the label is within 64 px of
it, and no line runs through the label or within 4 px of it) and refuses the batch
otherwise, saying which condition failed; a label that fails keeps no marker.
Diagrams drawn before
this, and labels the model did not declare, carry no such marker and are read by
place as before.
Cell anchors also store `rowSpan`/`colSpan`; their current position, rather than an
absolute address in the marker, locates the range. Markers survive cell compaction,
preview rollback/commit, HTML export and reopen. The public workbook schema includes
the optional extension; old workbooks remain valid.

The separately built Agent attaches roles after validating its generated operations.
The inference provider's output contract is unchanged. Its current sequence compiler
uses shape headers/lifelines; the exporter also accepts imported or manually drawn
cell-based equivalents. CWS consumes cell-anchored connector endpoints and resolves
range geometry after earlier row/column sizing operations in the batch.

Markers are evidence, not an authority to override the document. Direction/order
conflicts, missing labels, tied message positions, incomplete explicit regions,
conditional fragments and activation timing remain uncertain. A labelled box centred on one lifeline,
with no message running through it, is the own work of that participant and becomes a message to itself. Complex UML is not
fully supported. Plain cell borders do not encode message direction, so they cannot
substitute for an arrow. Cell-border scanning is bounded and focuses on areas near
message arrows; very large or unconventional diagrams may remain unrecognized.
Recognition uses structural rules, not a trained classifier; a successful export
does not establish semantic accuracy for every candidate.

For image labels, use existing descriptions, captions and adjacent text first; OCR
helps when the picture contains text, and known icon libraries can provide basic
object names. A textless icon's business meaning requires context or a human label;
a vision model is an optional aid, not a guarantee of the intended meaning.

## Verification

```sh
node --test scripts/rag-batch.test.mjs scripts/rag-export.test.mjs scripts/rag-recognition.test.mjs scripts/rag-diff.test.mjs scripts/rag-sync.test.mjs scripts/legacy-xls-drawings.test.mjs
node scripts/verify-rag-export.mjs /path/to/design.xls /path/to/sketch.html
node scripts/verify-rag-batch.mjs /path/to/design.xls /path/to/sketch.html
node scripts/verify-rag-recognition.mjs /path/to/cws-agent
npm run build:app
node scripts/verify-rag-standalone.mjs
```

The browser verifier creates an XLSX fixture with plain and mixed rich-text
strikethrough, exercises all three languages, ZIP downloads, live edits, native
picker writes/cancellation, and checks workbook history/save targets. For supplied
XLS samples it checks source BIFF FONT flags against imported cells and filtered
output. It compares the browser worker's ZIP entries with the reusable core and
reports unresolved lines and uncovered cells. Artifacts stay under ignored `build/`.
Customer samples must not be checked into the repository.

The batch verifier runs the actual browser importer and worker, using isolated
browser storage directories in place of OS pickers. It covers multiple files,
recursive folders, destination writes, existing/duplicate filenames, invalid input,
cancellation, cached formulas, inactive HTML scripts, three languages, download
fallback and unchanged editor model/history. Optional local samples exercise the
same pipeline. The standalone verifier also checks batch ZIP downloads from the
production `file://` runtime.

For independent Mermaid parsing/rendering, point the verifier at a local Mermaid
installation (it is not a CWS runtime dependency):

```sh
node scripts/verify-rag-mermaid.mjs /path/to/mermaid/dist /path/to/export.units.jsonl
```

The standalone verifier installs the built runtime into an isolated `build/`
directory, restores generated download metadata, then exports from a `file://`
document. It does not replace the user's installed runtime.

The recognition verifier runs the real Agent PHP compiler/validator, JavaScript
normalizer and CWS host. It checks role persistence and preview rollback, then saves
and reopens all four cell/shape participant/lifeline combinations. Core tests also
cover mixed sources, shared borders, compact styles, varying dimensions, stale
markers, independent diagrams, uncertain fragments and borderless table boundaries.

Validation on 2026-12-11: 55 core/import checks passed, along with Agent metadata,
module-boundary, template and backend tests. Both builds passed. The three-language
ZIP dialog, HTML schema validation and production `file://` inline-worker export
passed; the offline workbook includes a mixed-source sequence and a borderless
table. Mermaid 11.17.2 parsed and rendered six sequence fixtures and 63 graphs from
the local samples. Parsing/rendering verifies syntax, not inferred business meaning.

Local regression on 2026-12-11 covered two legacy design books, an icon sketch and
a quotation workbook. All nonfiltered cell text was covered. The first design book
excluded 520 struck cells and retained five flowcharts (seven unresolved line
objects). The icon sketch resolved 20/20 lines. The second design book excluded
596 struck cells, but 354 line objects remain unresolved: these are reported, not
claimed to have been understood. None of these customer samples supplies a confirmed
positive sequence example. Positive sequence coverage is the real Agent generation
pipeline plus controlled mixed-source fixtures; a customer sequence file is still
needed to measure that category's real-world recognition accuracy.

Batch validation on 2026-12-11: 63 core/import/batch checks passed. The browser
batch test exported five valid sources (including the real design XLS and icon
HTML) while reporting one deliberately invalid HTML and continuing. Folder,
collision, stop, three-language and download fallback checks passed. The two real
samples' JSONL and Markdown were byte-for-byte identical between single and batch
export. The production build and standalone single/batch `file://` tests passed.
