# Source module map

The application and CWS Agent use explicit ES module imports. Production still builds the existing web bundle, standalone runtime, and classic Agent IIFE; there is no runtime source concatenation or `eval` loader.

## Application

- `src/main.js`: browser entry only.
- `src/app-core.js`: shared live bindings and ordered initialization. It owns writable top-level bindings, formula registration, DOM handles, and the boot call.
- `src/modules/formula/`: formula calculations, plugin class factory, autocomplete, names and dialogs.
- `src/modules/agent/`: host operation contracts, normalization and application.
- Sheet targets of agent operations: a sheet name decides, an index only when no sheet has that name (`cwsAgentNamedSheetIndex` in `src/modules/agent/normalization.js`, `cwsAiSheetForAgentOp` in `cws-agent/src/modules/operation-normalization.js`; the PHP resolvers already work this way). Tests: `scripts/tests/agent-sheet-target.test.mjs`, `cws-agent/test/replay-sheet-targets.test.mjs`.
- `src/modules/workbook/`: model import, OOXML, sheet state, macros, saving, export and text measurement.
- `src/modules/drawing/`: shapes, charts, SVG, transforms and connectors.
- `src/modules/editing/`: selection, clipboard, keyboard, undo/history, autofill and formula evaluation.
- `src/modules/rendering/`: grid and canvas rendering.
- `src/modules/data/`: queries, connections, sorting, filters, validation, analysis and forecasts.
- `src/modules/ui/`: ribbon, annotations, protection, dialogs, views and help. `locale.js` and `locales/messages.js` own the persistent Japanese/English/Simplified Chinese interface selector, dynamic control translation and user-content exclusions; `src/styles/locale.css` styles the menu.
- `src/modules/standalone/`: embedded legacy standalone helper implementation.
- `src/styles.css`: ordered CSS imports. The cascade is preserved in `src/styles/`.

Feature modules contain function declarations, imports and exports only. Shared initialization stays in the core in its original order. Import cycles through live bindings are deliberate during this migration; adding module-level initialization to a feature file can introduce temporal-dead-zone failures and is rejected by a regression test. The formula plugin class is created at its original initialization point through a factory.

This is a source-organization change, not yet a complete elimination of shared application state. Future state isolation should be performed feature by feature with behavior tests.

## CWS Agent

- `cws-agent/src/agent.js`: bundle entry.
- `cws-agent/src/agent-core.js`: shared state and registration.
- `cws-agent/src/modules/`: panel/session UI, task history/recovery, chat/application, streaming/continuation, context/inventory, shape validation and operation contracts. `quota-status.js` computes remaining percentages and coalesces event-driven balance refreshes without inference or interval polling.
- `cws-agent/api/_agent_ops.php`: operation constants and feature-library loader.
- `cws-agent/api/agent-ops/`: response JSON, artifact contracts, operation validation against the planner's contract (the keyword matchers that guessed intent from the request wording were unreachable and are gone), shape layout, normalization and value/address utilities.
- `cws-agent/api/ai/message.php`: HTTP authentication, request handling and response emission.
- `cws-agent/api/ai/message/`: content routing, planning, document patches, template contracts, semantic review, source/repair, quality checks, provider sessions and prompts.
- `cws-agent/api/ai/message/agent-loop.php` and `cws-agent/src/modules/agent-loop.js`: the model-driven tool loop. Each turn the model calls host tools (`read_sheets`, `read_range`, `find_text`, `aggregate`, `calculate`, `apply_ops`, `ask_user`, `delegate_to_pipeline`) or proposes a final result. The PHP side owns turn parsing, tool validation, read-before-write and sheet-target planning (`cws_ai_agent_loop_plan_targets`: copies, one rename per sheet, partly shown large sheets, which take cell-level operations and row heights where they were shown, keep their recorded merged ranges (`cws_ai_agent_loop_merge_overlap`), and lose only rows that `cws_ai_agent_loop_blank_rows_issue` finds blank and unreferenced on the complete record), budgets, loop state (`cws.agent_loop` task resource, or a signed token plus a durable per-operation turn count without a task store), transcript compaction (`cws_ai_agent_loop_compact`), decimal arithmetic (`cws_ai_agent_loop_calculate`, `cws_ai_agent_loop_calc_binary`, `cws_ai_agent_loop_calc_round`), the check that an answer about workbook content states only grounded numbers (`cws_ai_agent_loop_ungrounded_numbers`), the hand-off the host makes itself when its own classification of an answered request leaves the pipeline as the only way (`cws_ai_agent_loop_finalize` returns `handoff` for a look-up of registered templates, and for a workbook change that rests on attachments), the hand-off of a document request for which the provider selected a registered template, whether or not the request names one (the provider looks registered material up with every call; `cws_ai_reference_templates_selected` in `reference-outcome.php` reads its selection from the turn reply, `cws_ai_agent_loop_run` then sets the model's own attempt aside, records `cws.reference_selection` and hands over with `host_reference_template`; without a selection the loop works on and writes itself), the final review, and the return of a rendered-review rejection to the model on a resumed request (`cws_ai_agent_loop_run`; `_task_state.php` skips its own review for a result marked `_agentLoopReviewed`); the browser side only executes read-only workbook tools (`cwsAiAgentLoopAggregate` computes totals from the cells). `cws_ai_agent_dispatch` selects the loop or the document pipeline; `CWS_AI_AGENT_MODE=pipeline` disables the loop. Tests: `test/agent-loop.test.php`, `test/agent-loop.test.mjs`. `history-and-task-state.js` (`sendCwsAiChatMessage`) drives it; `test/agent-loop-stack.test.php` and `test/agent-loop-run.test.mjs` run the loop on the real server stack and the real browser send/resume code.
- Host tools and the inference runtime's own tools: the loop rules (`cws_ai_agent_loop_rules` in `cws-agent/api/ai/message/agent-loop.php`) say that a host tool exists only as an entry of `calls` in the returned JSON and that a runtime tool that is missing, disabled or failing says nothing about the host tools; the rejection of an answer-only final on a request that needs a workbook change (`cws_ai_agent_loop_finalize`) repeats how the change is sent, where the loop offers `apply_ops` (no attachments). Reason: Codex 0.180 alpha still lists an `exec` tool to the model although the provider turns the code-mode features off (`ChtCortexV2/plugins/cht.provider.codex/cws/isolation.mjs`); on 2026-12-23 a hosted model searched that tool's list for `apply_ops`, got "code-mode host is disabled", and answered three times that it could not send operations. The model's raw actions of a hosted run are in the Codex session file of the machine that ran it (`~/.codex/sessions/<date>/rollout-*-<thread id>.jsonl`; the thread id is the first part of `event_id` in the provider's `usage/cws-usage-<date>.jsonl`).
- The tool loop and what it already did, in `cws-agent/api/ai/message/agent-loop.php`: an edit to a shape the task added itself, or a second edit to an existing shape, is folded into the first operation and the browser rebuilds its preview from the rewritten list (`cws_ai_agent_loop_fold_shape_edits`); the final review rejected both as separate edits. The loop rules say how `addShape` is placed (`range`, `targetCell` with a size, connectors by their end shapes) and name `afterSheetName` / `beforeSheetName`; an `addShape` whose position was not understood is refused with the field named (`cws_ai_agent_loop_unplaced_shape_issue`), and an `addSheet` without a position is accepted with a note that the sheet went last (`cws_ai_agent_loop_added_last_note`).
- A workbook too large for the planned flow goes back to the loop: the planned flow plans from the whole content of its read scope in one request (`cws_ai_workbook_context_max_chars`, also reported by `api/ai/status.php`). The browser measures before it sends (`cwsAiWorkbookContextTooLarge` in `cws-agent/src/modules/streaming-and-continuation.js`) and takes the operation back (`cwsAiAgentLoopTakeBack` in `history-and-task-state.js`, `cws_ai_agent_loop_take_back` on the server); the loop then works in steps and is no longer offered the hand-over. A request with attachments, or a server that runs only the planned flow, is still refused.
- Facts the final review is told instead of having to see them, all counted by the host from the operation list: the operations per sheet and type (`cws_ai_review_ops_count` in `cws-agent/api/ai/message/document-patches.php`), sheets added without a position (`cws_agent_sheets_added_last`) and shapes added with no outline (`cws_agent_shapes_added_without_outline`, both in `cws-agent/api/agent-ops/operation-normalization.php`). An outline width of 0 means no outline (`cws_agent_shape_outline_width_is_none` in `values-and-addresses.php`).
- A list of operations is read once before it runs, and a sheet operation holds the place of its sheet as a number. After an earlier operation of the list has added, moved or deleted a sheet, such an operation is read again when it runs (`cwsAgentSheetOpTypeReadAtRun` in `normalizeCwsAgentOpsBatch`, `src/modules/agent/contracts.js`); before that the same `moveSheet` replayed three times moved three other sheets. Tested in `scripts/tests/agent-sheet-ops-order.test.mjs`.
- The blank sheet of a blank workbook in the planned flow: the plan says at its top level whether the request keeps it (`keepBlankSheet`, rule `cws_ai_blank_workbook_tab_planning_rule` in `cws-agent/api/ai/message/prompts.php`). What the plan said first stands through its refinements (`cws_ai_plan_from_devlune` in `sessions-and-provider.php`); when it is kept, the structure step only adds the new sheets after it (`cws_ai_normalize_blank_workbook_multi_sheet_plan` in `template-contracts.php`) instead of renaming it to the first of them.
- Node counts of a planned diagram: the host counts a text box without fill and outline as a label, never as a node (`cws_agent_is_transparent_shape_label`, counted in `cws_agent_validate_shape_contract_ops`), and the planner rules say so. A plan that counted one cannot be met by any drawing, so when the labels of a drawing can make up the missing nodes the number is put to the model once before the drawing is sent back (`cws_ai_review_diagram_node_floor` in `cws-agent/api/ai/message/wireframe-inventory.php`, called from the step loop in `stream-and-planning.php`). The answer only takes labels that are in the drawing out of `minNodes`, never below the nodes the plan's edges name; the step keeps the outcome in `_nodeFloorReview` and is not asked again. Wireframes have their own review of the count (`cws_ai_review_wireframe_floor`).
- Stops that are not content verdicts: `cws-agent/api/_quota.php` holds the typed interrupts (`CwsAgentInterrupt`, `CwsInferenceUnavailable`, `cws_ai_rethrow_interrupt`, `cws_ai_public_error`), the per-request and per-task model-call budget and the single gate in front of every paid model call, `cws_ai_inference_gate` (`cws_ai_inference_guard` for chat requests, `cws_visual_guarded_send` in `api/_visual_review.php` for the rendered review, which has its own per-request call limit and a per-task allowance, `cws_ai_visual_task_call_take`, `CWS_AI_TASK_MAX_VISUAL_MODEL_CALLS`). The gate also holds the request's hard deadline (`cws_ai_request_deadline_check`, `cws_ai_model_call_timeout`): past it no model call starts, inside a step as well as between steps, and the stop is the resumable interrupt `request_time_budget`. `cws_task_time_budget_note` in `api/_task_state.php` counts consecutive deadline stops at the same position (resource `cws.time_budget`) and ends the task as `step_time_budget_exhausted` at the limit. A request that only reads content for a running task (`mode: chunk`) runs inside `cws_task_step`, so it holds the task lease, is charged to the task's budgets and is refused once the task has a result. Its deadline stops are counted apart (`cws_task_read_budget`, resource `cws.read_time_budget`): a read moves no checkpoint, so a read that completes ends the count and the limit in a row ends the reading, without using up the attempts of the step that follows. Releasing the lease never replaces what a read returned or why it stopped. In the planned runner the draft of a step (`cws.step_draft.<n>`) is retired only after the checkpoint that contains the step is saved (`test/planned-runner.test.php`). Tests: `test/task-interrupts.test.php`, `test/request-deadline.test.php`, `test/loop-deadline.test.php`, `test/visual-guard.test.php`. Every catch-all in `api/ai/message/` rethrows interrupts first (`test/interrupt-propagation.test.php`).
- User stop and disconnects: `api/ai/task-state.php` action `interrupt` with the cancel marker in `api/_task_state.php` (`cws_task_user_interrupt`, `cws_task_cancel_requested`), and `cws_ai_stop_if_client_gone` in `api/ai/message/transport-and-content.php`. In the browser, run ownership, the abort signal and the stop button are `cwsAiLockRun`/`cwsAiRunSignal`/`cwsAiStopCurrentRun` in `src/modules/history-and-task-state.js`; the manual-edit guard starts in `src/agent-core.js`.
- One Agent operation per workbook across tabs: `cws-agent/src/modules/tab-exclusion.js` (`cwsAiAcquireTabExclusion`, `cwsAiWithTabExclusion`). A Web Lock where the browser has them, otherwise a lease row in the recovery IndexedDB store that is checked and renewed in the same transaction as every record write (`cwsAiExclusiveRecoveryWrite`). Send, resume, stop, apply/cancel, compare, dismiss and recovery import all take the hold first; a refused tab changes nothing and shows a notice until the other tab is done. Saving or clearing a recovery record outside the hold throws `tab_not_held`. A committed change leaves a marker (`cwsAiNoteWorkbookChanged`); a tab that loaded the workbook earlier is told once, before its next send, that its content is older (`cwsAiAssertWorkbookCurrent`, code `tab_changed`), and sending again continues. Scope is one browser profile. Tests: `test/tab-exclusion.test.mjs` with `test/helpers/fake-browser.mjs`.
- A run belongs to the workbook it started on. Within a page that is the host's model object, not the recovery key: `cwsAiBindRunWorkbook` / `cwsAiRunWorkbookOpen` in `cws-agent/src/agent-core.js` bind an operation to `runtime.state.model` where it is created and where a saved one is taken up again (resume, partial-result choice, after key and saved content were compared with the open workbook). A key cannot tell two workbooks apart that share it (files of one name without a document id, or every workbook while sessions are not kept per workbook) and changes under a workbook that stays open (Save As); an operation this page has not bound, read from storage after a reload, still goes by its key. When another workbook is opened in the tab while a request is being prepared, streamed, answered or resumed, the send ends (with the draft and attachments restored as long as the operation was not stored yet), and nothing is saved, rolled back, restored, previewed or applied in the other workbook (`sendCwsAiChatMessage`, `cwsAiRestoreRecordWorkbook`, `cwsAiWaitForStreamLease` in `cws-agent/src/modules/history-and-task-state.js`, `cwsAiSaveRecovery` in `agent-core.js`, `cwsAiEnsureMessagePreview`, `cwsAiPreviewMessageOpsChunk`, `cwsAiApplyMessageOps`, `cwsAiDiscardMessagePreview` in `chat-and-application.js`, `cwsAiMaybeRunWorkbookContentTask` in `streaming-and-continuation.js`). Every path that leaves a change in the saved workbook (commit, commit without its display review, a partial result left for the user's choice, the choice) writes the notice for other tabs (`cwsAiNoteWorkbookChanged`) after the workbook is saved. On the host side a preview is bound to the model object it was made on (`cwsAgentCurrentPreview` in `src/modules/agent/contracts.js`; opening a file clears it in `src/modules/workbook/import-model.js`), because an imported file may carry no document id. Tests: `cws-agent/test/workbook-switch.test.mjs`, `cws-agent/test/run-control.test.mjs`, `scripts/tests/agent-preview-structure.test.mjs`.
- The Agent's operations are shown one after another with a pause between two of them (`stepDelayMs`, 300 ms for a streamed chunk; `previewCwsAgentOpsProgressively` / `appendCwsAgentPreviewOpsProgressively` in `src/modules/agent/contracts.js`). The pause is for someone watching: `cwsAgentDelay` waits for its timer only while the page is seen. A browser slows the timers of a hidden page (measured on the live site on 2026-12-22: 1 s instead of 300 ms as soon as the page is hidden, and in one measurement one timer a minute from about ten seconds on, 12 minutes for 25 operations), which held a document run of some hundred operations a step for hours. In a hidden page the pause is one turn of the event loop through a message port (`cwsAgentEventLoopTurn`; ports are not slowed), so the stream, a stop and another workbook being opened are still handled between two operations, and a pause that is running ends on `visibilitychange` to hidden. Every operation is still rendered. A hidden page is also given less processor time (the same computation took 4 to 6 times as long there), so an operation takes 60 to 130 ms where it takes 15 ms in a page that is seen; no timer is involved in that. Tests: `scripts/tests/agent-preview-structure.test.mjs` (the real functions against a test page), `scripts/tests/agent-preview-pacing.test.mjs` (the built application in a browser; it fails on a build without this).
- The picture the Agent's display check looks at (`captureCwsAgentVisualEvidence` in `src/modules/workbook/export-model-and-measurement.js`, called by `cwsAiVerifyRenderedResult` in `cws-agent/src/modules/chat-and-application.js`) is the used range of the sheet plus 8 px, or one cell plus a margin. Text longer than its cell runs on over the empty cells to its right, on screen and in the picture alike (`textOverflowWidth`), so the picture is widened to where the farthest such text ends (`cwsAgentTextSpillRight`, within the 8192 px / 25 million pixel limits). Without that the picture cut the text at its own edge and a hosted reviewer failed a correct sheet as clipped (2026-12-23). Test in the real application: `scripts/tests/agent-visual-text-spill.test.mjs`.
- The display check of an edit does not count what was wrong before the task: `cwsAiVerifyRenderedResult` passes the workbook as it was when the task started (`baseline`, only for `visualReview.mode` `existing_edit`), and `captureCwsAgentVisualEvidence` measures that state the same way and sets aside the text findings both have (`cwsAgentEarlierTextIssues`, `cwsAgentSetAsideEarlierTextIssues`; reported as `textLayout.existing`). A sheet the task renamed is checked whole, and so is every check that is not of an edit. Tested in the real application (`scripts/tests/agent-visual-earlier-text-issues.test.mjs`).
- Deployment: `cws-agent/scripts/onamae-ftp-upload.py` is the uploader shared by `cws-agent/scripts/deploy-onamae.mjs` and the application's git-ignored `scripts/deploy-onamae.mjs`: verified FTPS, upload under a temporary name, SHA-256 read-back before the rename (a partial upload never replaces the file in place) and after it, stale files removed after the upload where a tree asks for it. Upload order: `first` (the access rules), then the PHP files in the order of `cws-agent/scripts/php-load-order.mjs` (every file after the files it loads, read from the `require`/`include` statements of the build), the rest, then `last` (`agent.js`, `version.json`). Files are replaced one by one, so the server holds new files beside old ones until a deployment has finished. Pruning removes only what a listing it can rely on shows: a directory that cannot be listed, or whose listing lacks files the build has just put there, fails the pruning instead of counting as empty. A link on the server is removed as a name and never followed (`DELE` first, the working directory compared after `CWD`). `preserve` takes plain top-level names only and anything else is refused before the first command. A file where the build has a directory (or the reverse) stops the run with a message and is never replaced automatically. `scripts/check-cws-api-build.mjs` fails unless the build is exactly the source plus the generated access rules (`cws-agent/scripts/api-access-rules.mjs`): a differing, missing or additional file, different access rules, a link, a test file, test-only code or a `cws_*` function defined in two files (found in the code itself, not in comments, strings or class bodies). The Agent deploy script runs that check on the trees it is about to upload and uploads nothing when the check is absent or fails. Tests: `cws-agent/test/deploy-order.test.mjs`, `cws-agent/test/build-check.test.mjs`.
- Account and resource limits: `cws-agent/api/_bootstrap.php` holds schema versioning (`cws_db_schema_upgrade`, table `cws_schema_meta`), the event-based rate limiter (`cws_rate_take`/`cws_rate_release`, table `cws_rate_events`), sign-in and email-code throttles, the JSON body and content-type rules and the administrator list. `api/ai/message.php` caps concurrent AI requests per user (`message_busy`). Wrong current passwords in `api/change-password.php` are counted per signed-in session and per client (`password_change_rate_limited`), so one session cannot use up the tries of the owner's other sessions. Every new AI session passes one gate, `cws_ai_session_create_claim`, whether it is asked for in `api/ai/sessions.php` or made by `cws_ai_ensure_session` because a request found none (`session_rate_limited`, `session_limit_reached`). Neither a sign-in nor a password change withdraws a pending reset code: both need only the password, and the mailbox decides who takes the account back. When the mail server fails, a password-reset request answers as usual, after the same pause as for an unknown address, keeps a code pending that nobody can enter (so the code step answers alike too) and logs `email_code_not_delivered`; a registration request fails and is not counted against the address. Entering a code while none is pending is counted for the client only. A limit setting (`cws_rate_rules`) is used whole or not at all: any unreadable part, or a window over 86400 seconds, means the built-in limits apply and the PHP error log names the setting. `cws_client_ip` treats an IPv4-mapped IPv6 address as its IPv4 address. The three functions through which the API reaches outside PHP (`cws_request_body`, `cws_db_connect`, `cws_mail_transport`) may be supplied by tests on the command line only: a web request that finds one already defined ends with `server_misconfigured`. Tests: `cws-agent/test/auth-hardening.test.php`, `cws-agent/test/resource-limits.test.php`.
- `cws-agent/src/modules/provider-settings.js` and `cws-agent/api/_personal_api.php` implement per-user CHT/OpenAI/compatible profiles. Only the Harness holds the private decryption key. Devlune routes personal inference through its separate authenticated personal-messages endpoint without reserving CHT quota. Harness runs template selection and named output contracts using the selected model.
- Failed requests in the browser go by the reason the server names, not by the HTTP status. The provider of a user's own key answers 401, 403 and 404 too, and `cws_personal_abort` passes that status on with its own code and explanation. `cwsAiErrorMessage` in `cws-agent/src/modules/context-and-inventory.js` shows the client's text for a code it knows, otherwise the server's explanation, and guesses from the status (sign in, API not found) only when the server named no reason. `cwsAiShouldTryNextApiUrl` tries the other API address only when this one did not take the request (no API there, `not_authenticated`, `bad_origin`); any other reply is the outcome of the request and is never sent a second time. `cwsAiIsUnavailableError` does not mark the service as unreachable for an answer of the provider. A failure inside a stream carries the same code (`cwsAiStreamEventError` in `streaming-and-continuation.js`). In the chat the reason is shown once, as the failure, not again as an item that did not pass. Sending the request of the workbook's unfinished work once more is its resume (`cwsAiSendResumesUnfinished`, `cwsAiResumeDurableTask` in `history-and-task-state.js`) wherever the banner offers one: not for an applied result, a pending choice, a manual edit, files or another session. Test: `cws-agent/test/provider-refusal.test.mjs`, which replays the reply the live site gave for a refused key.
- `api/ai/message/request-intent.php` handles the request-only semantic routing contract. A fenced task stores the structured route and an independent answer. Execution replays that answer through normal history and completion, and loads workbook evidence only for read/write paths. Host literal edits still use their deterministic route. The provider contract is `request_intent` in Harness and Devlune.
- `api/ai/message/reference-query.php` binds registered-template queries to current-request Graphiti receipts. The Harness distinguishes `inspect_template` from document creation: it sends read-only template definitions as `reference_materials`, never execution contracts. Missing/degraded/unverified receipts and workbook writes fail closed; final answer review uses those actual definitions. An answer may carry empty `ops`, `plan`, `steps` or `tasks` lists (`cws_ai_reference_query_answer`); anything in one of them, or any other key, refuses it. Evidence and answer come from one planning call: `cws_ai_request_plan_from_model` in `document-patches.php` asks again, three calls at most, when the answer is malformed or when the provider searched, found a candidate and its own relevance check set it aside (`cws_ai_reference_query_recall_set_aside`), and never after an outage or an empty search. The same call plans a document, and whether a registered template applies is one model's judgement that differs between calls: a plan without a template is confirmed by one more planning call (`cws_ai_reference_selection_unconfirmed`) when this call set a candidate aside and either the loop had handed the request over for a selected template, or the provider read the request as a document to build and the plan spans several sheets; a second refusal stands and the document is planned without a template. Ordinary workbook reads still exclude unrelated templates. Only the planning call carries the provider's look-up, so what the host knows about the template of a plan is passed on by the host: `cws_ai_reference_state_fact` in `reference-outcome.php` goes into the plan refinement prompt, `cws_ai_verified_reference_notes` replaces any sentence of a verified plan (reply, step goals, required notes, and those notes where they are already written) that doubts the retrieval or the compliance (`cws_ai_reference_doubt_language`, Japanese, Chinese and English), and the final whole-scope review receives the template itself, sheet names and table headers, as `verifiedTemplate` (`cws_ai_verified_template_evidence`). On a blank workbook every chapter of a template document is marked `_generatedEmptyWorkspace` (`cws_ai_template_steps_on_blank_workbook`), which is what the cross-artifact audit and the generated-workbook review go by; the planner does not repeat the template's tables, so its own steps cannot decide that. For the same reason `cws_ai_plan_refinement_reason` asks a template plan for its `outputLanguage` before the host builds the chapter steps, and a request counts as asking for a source or template note only when source and verb stand in one sentence (`cws_ai_request_asks_reference_disclosure`).
- `cws-agent/api/ai/message/cell-proof.php` verifies numeric cell citations and evaluates a single explicit arithmetic read. `formula-cell.php` binds a whole formula assignment to a one-step edit, its source values and the independent browser workbook diff. Both reuse fenced task resources. The second call checks the scoped candidate through the existing `existing_edit_review` read-only contract.
- `cws-agent/api/_quota.php`: stable inference request IDs and fail-closed quota interruptions. `api/ai/quota.php` exposes only the authenticated user’s CWS balance. The billing authority and admin configuration are in Devlune `auth-server/token-quota*.mjs`; `token-quota-periods.mjs` owns activation-based seven-day periods and the audited monthly-ledger migration.
- `cws-agent/api/_task_state.php`: fenced execution, persisted checkpoints, delivery intent (`cws.delivery_contract`) and completion gates. A confirmed workbook delivery cannot become an answer-only result; unfinished checkpoints and empty artifact results remain incomplete. The model's `_readOnlyAnswer` flag is never completion authority by itself.
- `cws-agent/api/ai/message/attachment-records.php`: independent source-region/record inventory for image-derived information lists, cached against the request, headers and image fingerprints. Source document numbers constrain deduplication; deterministic row/field and requested summary-formula checks run before semantic acceptance and again at the final delivery gate. Missing/unreadable states use task-defined display markers, never uncertain OCR fragments or empty form labels. Unverified inventory stays incomplete. `cws.plan_candidate` preserves a validated plan across downstream extraction failures without claiming execution progress. The Codex provider adds cached native OCR text/coordinates only to the source extraction phase; this is fallible evidence alongside the original images, not an authority that may override readable source content.
- `cws-agent/api/ai/message/attachment-materializer.php`: independently reviews extracted source fields, then compiles one information-list owner into native numeric cells, filters, readable widths and exact summary formulas. A separately planned summary cannot regenerate/overwrite that same table. Rejected source/review candidates remain durable diagnostic evidence; only reviewed facts may be materialized. Both OCR stages reuse the CWS session’s provider thread, and unchanged audited evidence is reused without another model call.
- `cws-agent/api/ai/message/attachment-field-audit.php`: builds a compact immutable fragment/quantity inventory; models select fragments and identify comparable quantities, while the host preserves source facts and computes explicit discrepancy notes. `attachment-consistency.php` caches these strict `source_consistency` decisions and checks column scope and explanatory arithmetic separately from OCR. It can select existing composite source fragments or repair a derived explanation, but cannot alter numeric facts, identifiers or uncertainty states. Compiled source plans bypass model re-planning and generic range expansion. Compatible unaccepted checkpoints can be recompiled while preserving progress and archiving the superseded visual evidence; final delivery reads durable source facts even if a later plan loses its metadata.

Source inventories and their independent field review use the `source_records` strict output contract. Keep the CWS `outputContract` envelope, Devlune's `auth-server/cws-codex.mjs` allowlist, and Harness `cht.provider.codex/cws/output-contracts.mjs` synchronized. Every field has a header, value and status; null is permitted for explicitly missing/unreadable evidence and normalized to the task's display marker. Tests verify PHP forwarding, Devlune forwarding and the actual Codex `turn/start.outputSchema` with low effort.

PHP feature libraries are loaded before request handling. Deploy the new libraries before replacing their loader endpoints (the deploy script sends the PHP files in load order, see Deployment above). The Agent build copies those directories recursively and bundles the frontend as a classic script, preserving hosted and standalone integration.

## Tests and size limit

- `scripts/e2e-real-upload.mjs`: CLI flags and sequential orchestration.
- `scripts/e2e/helpers/`: fixtures and feature smoke-test helpers.
- `scripts/e2e/scenarios/`: ordered integration phases sharing explicit scenario results. Original statement order is retained.
- `cws-agent/test/helpers/source.mjs`: test-only assembly for existing VM/function contract tests; production does not use it.
- `cws-agent/test/helpers/endpoint-source.php`: test-only access to endpoint functions without running HTTP/authentication/provider side effects.
- `cws-agent/test/module-boundaries.test.mjs` with `test/helpers/free-names.mjs`: every name a module of `cws-agent/src/modules` uses from another module is imported. The page tests join the modules into one scope, where a missing import does not show; in the bundle it is a `ReferenceError` on the page.

Run `npm run check:source-size`. Authored application, Agent, API, script and test source files must have fewer than 10,000 lines. The main build runs this check; the Agent build also checks its own source tree. Dependencies, generated `dist`/standalone runtime files and packaged archives are not authored source and are excluded.

`cws-agent/test/message-libraries.test.php` loads the production PHP feature entry and checks that every message library is included. Pure function tests alone cannot catch a deployed library omitted from the runtime loader.

For targeted work, search the function name under the relevant module directory and read only the matching section. Reading a file inside a local script does not itself send its contents to a model; text returned to the model becomes input context. Splitting improves navigation and limits unnecessary source reads, but does not by itself reduce CWS inference prompts, screenshot inputs or retry calls.

## Inference protocol boundary

CWS source-image observations are constrained by the Harness provider `visual_source` contract (`ChtCortexV2/plugins/cht.provider.codex/cws/output-contracts.mjs`). Keep its required fields synchronized with the JSON example and validation in `cws-agent/api/_visual_review.php`. Devlune `cws-codex.mjs` forwards the named contract; it does not define the observation fields. Update and test the provider schema before a coordinated plugin reload. Confirm the installed file matches the tested source and the bridge is ready before E2E.

## Codex session continuity

`cws-agent/api/_thread_reuse.php` binds every Codex inference phase to the authenticated `cws_ai_sessions.devlune_session_id`, including follow-up tasks, visual checks and source confirmation. Graphiti relevance classification receives that same provider session. Stage, purpose, step, prompt/schema, workbook, attachment and context-size changes never create a replacement thread. Other backends retain their existing lifecycle. Missing bindings and resume failures preserve incomplete checkpoints.

The Harness Codex provider leaves history compaction to Codex. Interruption or observed compaction invalidates only the incremental evidence dictionary and image references; a current snapshot is reintroduced into the same thread. A delta-based response spanning compaction is rejected as `codex_context_resync_required` rather than accepted with unverifiable references.

Stage instructions are appended as trusted developer items with `thread/inject_items` only when changed (or refreshed after compaction). `thread/resume.developerInstructions` alone does not update the persisted model-visible rules in the installed Codex build; do not rely on it for phase transitions.

CWS declarative requests reuse an independent Codex app-server process per authenticated owner/user/provider-session through `cht.provider.codex/cws/session-runtime.mjs`. The bounded pool defaults to four processes and a two-minute idle timeout (`cws_max_warm_sessions` / `cws_runtime_idle_ms` in the provider's own config). Failures, disconnects, capability upgrades and eviction close only the affected process; recovery resumes its persisted thread. Plugin shutdown closes all of its own leases. File-tool and unknown callers retain their one-request lifecycle. Actual skill file paths are disabled through process-local config overrides, never global desktop configuration. `CURRENT_USER_REQUEST` remains verbatim on every turn; its fixed authority explanation already lives in the declarative base protocol and is no longer repeated in each request.

Account-level unlimited quota is owned by Devlune `auth-server/token-quota.mjs` (`ai_quota_accounts.unlimited`), independently scoped per owner/app/subject. `cws-agent/src/modules/quota-status.js` displays infinity while retaining actual usage; reservations and uncertain-result guards remain active. External component-label collision repair lives in `cws-agent/api/agent-ops/shape-layout.php`: only the label’s own ancestor chain is an overlap exemption, and existing labels prefer nearby valid positions.

Existing shape edits share `src/modules/agent/existing-shape-model.js` between host and Agent. `updateShape` binds one sparse text/style/bounds update to the observed shape revision; native worksheet-pixel bounds retain IDs and layout bindings. `shapes-and-sheet-operations.js` applies native anchors and updates attached connector endpoints in the same undo record. PHP parity and parent containment live in `api/agent-ops/existing-shapes.php` and `_workbook_evidence.php`. `_task_state.php` persists accepted repaired ops and requires rendered acceptance for changed existing shapes even without new attachments; `ai/visual-review.php` uses the latest request/current content for that incremental gate. Incomplete rendered evidence cannot produce a completion receipt.

`_workbook_evidence.php` expands range writes on fully observed existing sheets into cell edits, including proposed writes into previously blank cells, so every changed value enters review and changed rows receive browser-measured, grow-only fitting. `ai/message/document-patches.php` merges targeted visual shape patches into the saved batch; omitted correct cell/text edits are preserved. Old row-clipping findings covered by pending row fitting remain subject to fresh rendered acceptance, rather than being mistaken for measurements of the new candidate. Repairs cannot introduce unrelated blank-cell targets.

Compound values in limited edits receive a focused source-fact audit when source fragments disappear. `_workbook_evidence.php` identifies candidate fragments; `ai/message/document-patches.php` asks the existing strict review contract to judge preservation or explicit authorization using only the request and affected values. Exact wording differences do not automatically reject an edit. Unavailable or malformed review stays incomplete without triggering speculative content repair; the cached acceptance key includes the gate version.

A batch that inserts or deletes rows or columns moves the coordinates of its later operations. `_workbook_evidence.php` replays those shifts: a cell write is compared with the source cell it lands on (blank in a row or column the batch inserted), a later write to the same cell under its new number follows the earlier one, and on a shifted sheet each review entry carries `sourceCell` and `finalCell`. `_existing_artifacts.php` moves the cells of the candidate workbook the same way. The review describes a host row fit only for a batch that carries one, which is a batch made of bound cell and shape edits and nothing else.

Existing-workbook planning with a confirmed workbook delivery uses `existing_edit_plan`, forwarded through Devlune to the Codex provider strict output schema. It cannot return execution operations during planning; the existing host validation and final semantic/visual/persistence gates still apply. Read-only and fresh-document planning retain their existing contracts. Hosted HTML imports await a durable snapshot before reporting ready, so an immediate reload cannot restore the previous workbook.

For a CWS Codex task, `api/ai/message/local-cell-route.php` first checks whether the entire request is a supported sheet-qualified literal assignment with only preservation or delivery clauses. Attachments, unknown workbook dependencies, ambiguous bindings and unsupported clauses use the model router. Either route can identify one qualified cell and quoted text. `api/ai/message/literal-cell-intent.php` binds the candidate to the exact request and complete single-sheet evidence. Only an empty cell outside structured tables and merged regions is materialized locally. Hints are task-scoped, do not count as progress, and are rechecked at execution; all ordinary semantic, operation, render, persistence and completion gates remain active. Other edits retain ordinary model planning and generation.

A locally parsed literal assignment on a compatible host can use `api/ai/message/literal-diff.php` for semantic acceptance. It rebinds the request, plan and original cell evidence, then compares the complete submitted and normalized operations. The browser independently reconstructs the expected workbook and measured row fit from its baseline. `api/_incremental_render.php` binds visual review to the current ready result and original request. For a proved cell, the host supplies its real pixel crop, value and bounds; an issue naming a different cell cannot authorize repair or completion.

CWS edit routing, semantic review and rendered review use one native structured-output schema in `ChtCortexV2/plugins/cht.provider.codex/cws/edit-review-wire.mjs`. The provider verifies and unwraps only the current stage before returning its original contract. The provider usage ledger records the native schema hash. Rendered review supplies actual pixels for each distinct image in the current batch, including when a previous turn saw identical pixels.

`api/_ai_backend.php` aligns only CWS Codex inference POST transport timeouts to the relay’s bounded end-to-end deadline (570 seconds plus a 30-second HTTP margin). Retrieval planning shares that upstream budget. Other applications, legacy backends and control/checkpoint calls keep their original deadlines.

`api/_quota.php` keeps the logical call ID stable and adds a claim-fence recovery token only after an uncertain-usage quota block. Devlune retains the original pending reservation and atomically funds a separate attempt; concurrent recovery cannot duplicate inference, successful attempt results replay without a new charge, and later reconciliation of the original attempt cannot replace that recovered result. The token is quota control metadata, not model context.

The Codex provider's `cws/usage.mjs` accepts a zero baseline for a recovered turn only when its first observed complete cumulative counters equal its last-request counters. This measures the new turn without assigning zero usage to an older interrupted request. Missing counters, unknown prior totals and counter resets remain partial or unavailable; audited reconciliation can replay an already saved result instead of repeating inference.

Provider isolation disables `agents.enabled` as well as legacy multi-agent feature flags in the CWS child process. The native isolation check verifies the effective configuration without model inference; the owner's desktop settings and other Codex sessions are not modified.

`history-and-task-state.js` marks resumed SSE operations that are received but deferred from the native preview. Final reconciliation in `chat-and-application.js` rebuilds such previews atomically rather than mistaking the logical operation list for applied content. `src/modules/agent/contracts.js` checks the expected operation count before committing; the Agent also verifies the host's actual applied count before saving or acknowledging completion.

Existing-edit review ignores known blank-to-blank cell writes and groups consecutive new blank-cell writes by row, retaining every exact value. Existing facts retain individual checks. Both passing and failing reviews must bind to the host-extracted operation/target coverage; malformed rejection evidence retries only the read-only review and never authorizes a content rewrite. Requested creation permits necessary presentation operations, while actual rendering and persistence remain separate completion gates. A batch from which the host extracts no change (layout operations, row removal) has nothing for a change check to bind to: the reviewer is told to return none, a list it sends anyway counts as empty, and the verdict with its missing requirements decides.

Generated connector routing rejects shared middle segments even when their directions agree. Only genuine same-port fan-out and final fan-in trunks may overlap. Fractional bend candidates follow the native renderer's interpolation and separate lanes without changing directed topology; existing user diagrams are not silently rerouted.

Partial-result decisions are in `cws-agent/src/modules/partial-results.js`. They retain
actual host snapshots after a failed/incomplete run, list failed checks, and bind
Apply/Cancel to the original user, workbook, session and content hashes. A user
choice never acknowledges completion. The same module handles hold-to-compare
(pointer, keyboard, release, cancellation and focus loss); `panel-and-sessions.js`
intercepts comparison keys before they reach worksheet shortcuts. Pending decisions
and both snapshots persist in the existing recovery store. Tests:
`cws-agent/test/partial-results.test.mjs` and `scripts/e2e-partial-result-choice.mjs`
(the latter uses the real local CWS host and deterministic failures, with no model calls).

A requested wireframe is a drawing whether its screen comes as a screenshot or only
as the request's description (`cws_ai_wireframe_planning_rule` in
`ai/message/prompts.php`, carried by the plan, retry and refine prompts): the step
gets `addShape` and `shapeContract.kind:"wireframe"` beside its tables. The rule is
not left to the prompt: on a blank workbook `cws_ai_plan_refinement_reason` sends a
plan back when the request asks for a wireframe
(`cws_ai_request_asks_drawn_wireframe`, sentence by sentence, not one it declines or
asks for in cells) and no step draws one, before anything is generated. With no image
in the plan `cws_ai_normalize_plan_for_execution` marks the step `_describedScreen`,
and its step prompt and drawing rule (`cws_ai_described_wireframe_rule`) keep the
canvas, container, absolute-offset and visible component-ID conventions of the
screenshot wireframe without a source crop; the layout validation of
`agent-ops/shape-layout.php` checks the source aspect ratio only when a source
exists. The final cross-artifact audit (`cws_ai_finalize_planned_artifacts`) repairs
its cell findings even when a drawing or record finding of the same review has no
sheet repair, and still fails on what stays open.

On a blank workbook the host prepares the tabs itself, before the first step, from the
sheet names of the plan's steps (`cws_ai_normalize_blank_workbook_multi_sheet_plan` in
`ai/message/template-contracts.php`): the blank sheet becomes the first name, the
others are added in step order, and `renameSheet` / `addSheet` are taken out of the
content steps. A step's `sheetName` is therefore the name its tab is to have
(`cws_ai_blank_workbook_tab_planning_rule` in the plan, retry and refine prompts).
A plan that names a content step by the blank sheet as it is and asks to rename it
there has the new name in its goal text alone; `cws_ai_plan_refinement_reason` sends
it back before a tab is prepared. A plan on a registered template is not asked: the
template names its tabs. Fixture: `cws-agent/test/fixtures/blank-workbook-renamed-sheet-plan.json`
(live run of 2026-12-22, first sheet left as `Sheet1`, refused by the final audit).

A plan built without a registered template says nothing in the workbook about the
search for one, unless the request asks for a note on the source or template
(`cws_ai_request_asks_reference_disclosure`). The planner is told the outcome of the
search when a plan goes back to it (`cws_ai_reference_state_fact` in
`ai/message/reference-outcome.php`), together with whether it belongs in the
document; a `requiredNotes` entry that reports on the search is taken out of the plan
where it arrives from the planner, on the first call and after each refinement
(`cws_ai_drop_unrequested_template_search_notes`). A note the request spells out
stays. The check of a finished task (`cws_ai_generated_reference_notes_valid`) reads
the notes of the saved plan as they are. Fixture:
`cws-agent/test/fixtures/blank-workbook-unrequested-template-note.json` (live run of
2026-12-22: the note on both sheets, refused by the delivery review as unrequested).

The delivery review of a generated multi-chapter document
(`cws_ai_existing_edit_result_review`) is a set of claims, not a verdict on its own.
Every round of its findings goes to the final audit as `cws.generated_scope_feedback`
(three rounds at most): what the audit confirms it repairs and the repaired workbook
is reviewed again; what it does not confirm is saved as `cws.generated_scope_refuted`
for that exact proposal and given to the next review as `settledClaims`, which may
raise such a claim again only with a cell or shape value that contradicts the
request. A review that still fails, or repeats its claims, leaves the task
incomplete. Reviewers read the chapters in the tab order of the workbook:
`cws_ai_codex_validated_artifact_state` orders its sheets by
`cws_ai_sheet_names_after_ops` (`_codex_templates.php`), because a sheet repair moves
the operations of its sheet to the end of the batch. `cws_ai_generated_shape_facts`
tells the review that shapes are editable objects drawn at the size of the drawing.
The only drawing of a document owns a review finding that names no sheet, and none
that names another chapter (`cws_ai_generated_drawing_review_issues`).

Reviewer and sheet repair are both models. When the repair of a drawing or record
finding changes nothing because it contests the finding (a `noChangeReason` with
status `disputed` and observations, `cws_ai_sheet_patch_dispute`), the non-visual
repair stops asking and reports the dispute. The step review
(`cws_ai_verify_document_meaning`) and the final audit then review the same content
once more with `cws_ai_contested_findings_note`; a finding raised again is not sent
to that sheet's repair a second time (`cws_ai_uncontested_findings`) and fails the
step or task. In the step review a finding counts as tried only by the repair it
went to: a review with drawing or record findings goes to the sheet repair, the cell
findings beside it stay new, and the cell repair gets them (alone) on the next
round. What an accepted cell repair corrected is settled for the rest of that loop
(step review and final audit alike): when a later sheet repair returns such a row
exactly as it was before the correction, `cws_ai_keep_settled_cells` keeps the
correction and logs `sheet_repair_settled_cells_kept`; a row the repair moved or
rewrote is left to the next review. Every semantic review of content with shapes carries
`cws_ai_shape_reading_facts`: anchor offsets are absolute from the target cell, for
a child of a `parentShape` too.

A drawing on a sheet that the request adds to a workbook with content is a
generated workspace like a blank workbook: `cws_ai_expand_generated_workspace`
(`ai/message/document-patches.php`) marks its step, so the host layout repairs of
`agent-ops/shape-layout.php` apply, and the step may not rename a sheet instead of
adding its own. A node that `cws_agent_repair_generated_connector_clearance` moves
keeps its relation to every outline of cell borders: the frame it is in grows with
it when it crosses the frame's line, leaves the frame or comes to lie on the line
(`cws_agent_grow_cell_frames_for_node`, together with its fill, its title strip
and the frames beside it that share its edges), or the move is not made. Group
frames are cell borders (`detail.24` in `_prompt_rules.php`); a free straight line
over a range of one column is normalised to a vertical line. A frame gives the
nodes on its first or last row or column one cell of room where it can
(`cws_agent_repair_generated_frame_margins`; both repairs resize frames through
`cws_agent_grow_cell_frames`), and `cws_agent_connector_route_score` charges a
route for every stretch that runs along a frame line or along the outline of a
node, so the port repair bends the connector elsewhere. A frame around components
with a name in one of its cells that no component covers is a group
(`cws_agent_named_group_frames`): the node floor of the plan
(`cws_agent_validate_shape_contract_ops`) counts it, because a plan may count
its layers or lanes among the nodes. Arrows may share one label text;
`cws_agent_repair_generated_branch_labels` then pairs each branch with the
nearest label of that text, as long as there is exactly one label for each, and
places it beside its own connector (`cws_agent_branch_label_state` judges one
label). The planner rule `plan.relation_labels` says what a branch label is and
that a group is not a node. A diagram title written into one cell of a row range
whose other cells are blank is merged over that range
(`cws_agent_repair_generated_diagram_title_span` in
`agent-ops/artifact-contracts.php`), so that wrapping does not break it inside
one narrow cell. When the review of
the whole request rejects such a drawing, `cws_ai_existing_edit_result_review`
sends the findings to the sheet patch repair of that drawing's own sheet and
reviews the batch again, at most twice. The list of items that did not pass
(`cwsAiPublicValidationIssue`, `cwsAiPublicReviewFindings` in
`cws-agent/src/modules/panel-and-sessions.js`) names a failed validation by kind and
code and quotes the reviewer's findings, never the repair instruction written for
the model. The cell evidence the client sends (`cwsAiWorkbookEvidenceText` in
`cws-agent/src/modules/formatting-and-registration.js`) lists the cells that hold a
value; a cell that is only formatted is left out, since the reader takes every
coordinate it is not given for blank, and the wrap style of one drawing alone
would otherwise fill the 120000 characters `ai/message.php` accepts. Tests:
`templates.test.php`, `review-evidence-integration.test.php`,
`failure-issue-text.test.mjs` and `existing-edits.test.mjs` in `cws-agent/test`,
with the saved live drafts under `cws-agent/test/fixtures/new-sheet-*.json`.

A table the Agent writes into cells that held nothing gets a cell grid by
default (`cws_agent_default_table_border_ops` in
`agent-ops/intent-and-connectors.php`); a request need not ask for it. The table
is recognised from the operations: rows in which two or more cells are written
side by side, with the rectangle of a `setRange` as the table's width; a row with
one written cell (a title, a heading, a note, a cell merged across the table) and
an empty row belong to no table. Borders the operations already set stand: a
block they touch is left alone, except that a grid (`all`) which covers only some
of its rows is continued over the rest, so `setBorders` with preset `none` is how
a table without lines is written. A sheet with a drawing, or with operations that
move rows, columns or ranges, gets none. Where it applies:
- a planned step, when its sheet had no content before the task: the workbook is
  blank or the plan adds the sheet (`cws_ai_mark_empty_sheet_steps` in
  `ai/message/document-patches.php` sets `_emptySheetTarget`, however many steps
  share the sheet; the mark survives a resume). The planner turns it off with
  `layoutContract.tableBorders=false` when the request asks for tables without
  lines (`plan.layout`); a diagram step and a content-only retry get none;
- the tool loop (`cws_ai_agent_loop_default_border_ops` in
  `ai/message/agent-loop.php`), judged on everything the task has applied plus the
  batch: on a sheet the task added or found empty, and on a sheet with content
  only for a block that neither covers nor touches a cell, merge or table object
  that was there (`cws_ai_agent_loop_cells_before` reads them from the sheet's
  baseline record). The result of `apply_ops` names the borders the host added.
The log tells the host's grid from borders the model wrote:
`stream_step_default_table_borders` (a planned step; validation reports the added
ranges as `autoRepairs` of type `defaultTableBorders` without marking the answer
as repaired) and `agent_loop_default_table_borders` (the tool loop).
Tests: `default-table-borders.test.php`, `agent-loop.test.php` and
`templates.test.php` in `cws-agent/test`.

Three rules of validation and review, each from a live run of 2026-12-23:
- Sheet of an operation (`cws_agent_apply_sheet_target_hints` in
  `agent-ops/artifact-contracts.php`). A planned step is bound to its sheet: every
  cell-level operation of it goes to that sheet, or to the sheet the step itself
  adds or activates. Without a step (the tool loop validates all accepted
  operations together) the sheet an earlier `addSheet` or `activateSheet` made
  current is only the default of operations that name no sheet. An operation that
  names its sheet, by `sheetName` (any name, also one a new sheet could not get),
  `sheetIndex` or a qualified address, keeps it. The exact-change list of the
  review resolves sheets by name only, as before: a write that gives only a
  `sheetIndex` is reviewed from the operation list, without its before value.
- Files of the request in the final review (`cws_ai_task_request_attachments` in
  `ai/message/document-patches.php`). `cws_ai_existing_edit_result_review` sends
  the attachments its caller passes; when there are none it reads the ones stored
  for the task's operation, the same files the plan and the generation steps got,
  and names them in the prompt. The local proofs and the repair path of that
  function still use what the caller passed. The store is read for
  `cws_current_user()`: a session that ended while the task ran gives the review
  no files and does not end the request.
- A cell written more than once in one result (`cws_ai_existing_text_changes` in
  `_workbook_evidence.php`). The exact changes given to the reviewer hold one
  change per cell: from the value of the source workbook to the value its last
  write leaves, under the number of that write. Earlier writes of the cell are
  returned by `cws_ai_existing_superseded_writes`, and the review prompt says that
  they are overwritten, leave nothing in the workbook and that their values are
  no source facts; where the request asks for the earlier write itself, the
  operation list is the evidence that it was made (a hosted reviewer failed a
  result on 2026-12-23 because the exact changes held only the last value). That
  holds only while every operation between the two writes is of a type known to
  leave cell values where they are (`cws_ai_ops_leave_values_in_place`: writes
  of given values, formatting, sizes, row and column shifts, shapes). After any
  other type (a sort, a sheet copy, a replace, a type added later) the first
  write stays a change of its own and the next one starts from its value. Shape
  operations are listed one by one as before.
Tests: `agent-loop.test.php`, `review-evidence-integration.test.php`,
`existing-shape-edits.test.php` and `templates.test.php` in `cws-agent/test`.
