# Capability matrix

## Engineering review

The source server exposes 58 tools. Restart the source server to load changes.
Use `pad_intelligence_plan` and inspect `engineering_review` independently of
the planner's success flag. Pass `plan.flow` to `pad_review_plan(flow, hwnd)`
for a read-only comparison with an exact title and flat visible action order.
Pass the returned snapshot token as `compare_to` on a later review. The last
32 digests are held in memory. Matching titles and visible actions cannot
prove identity across reopen, hidden parameter equality or durable persistence.
These snapshots cannot restore content.

| Phase | Source implementation | Evidence boundary |
|---|---|---|
| 3 | Preflight visible field uniqueness and compatible control kinds before assignment, then recheck each binding | Synthetic controls. Conditional message timeout checked after enabling. |
| 4–5 | Ordered FlowStep nodes use parent_id, structural_kind and expression. Use if/else, switch/case, loop/for_each/while, break/continue, try/catch and subflow. Put alternate branches inside their owner after the primary body. | Static scopes and simple %Name% references. [Nested Loop and If draft evidence](LIVE_NESTED_DRAFT.md). Other blocks remain manual. |
| 6 | Intelligence reports per-step routes, registry conflicts and missing evidence. Excel file listing retained. | Candidate plans require review. File filters and complete intent are not inferred. |
| 7 | Separate planning, schema, dataflow, structure, designer, persistence, runtime and acceptance gates. Optional expected map in pad_read_test_outputs compares known preview strings and suppresses raw results. | Preview comparisons are mocked. No binding to a run ID. Last three gates remain unobserved by plan review. |
| 8 | Repair preview maps failed or incomplete gates to suggested checks. | Advisory only. No inferred root cause or automatic changes. |
| 9 | Session comparison and JSON worker events with timestamp, session, operation, outcome and code. pad_health_check reports counts. | Returned calls do not prove successful authoring. No native backup or rollback. |

Run `python -m pytest -q`. Test with a disposable flow before relying on live
binding or output checks. Compare the inventory before and after each edit,
then verify saving, reopening, execution and acceptance separately.

## Source catalog authoring

Registry v1 projects action record format 1.0. The source inventory reports
406 partially documented, 190 uninspected and 23 blocked records. The registry
keeps unknown type, requiredness, defaults and verification results null.
The 93 conditional records document candidates only. A matching historical
version is not compatibility evidence. The five-action historical run is
documented separately in LIVE_TEST_20261215.md. No live evidence is inferred
from the inventory. See [architecture and test priorities](architecture/ENGINEERING_BASELINE.md).

Call `pad_list_authoring_actions(include_catalog=true, offset=0, limit=20)` and
advance offset by the page size. All 619 records have routes. Five use
`pad_add_action`. 396 are native draft candidates based on recorded dialogs
(295 have at least one uniquely labeled supported input). 55 need inspection
and 163 are manual because of blocked evidence or connector IDs.

Use `pad_author_catalog_action(action_id="Folder.GetFiles")` for preview.
For a native draft in an approved disposable designer, pass the exact observed
category ID, hwnd, phase="begin" and confirm=true. Inspect the returned controls.
Only if a dialog opened, repeat the same action ID and hwnd with phase="commit",
confirm=true and parameters such as {"Folder":"C:/Lab","Include subfolders:":"on"}.
Use pad_cancel_discovered_action to cancel. Begin may insert immediately.
Preview checks supplied bindings only. Requiredness and defaults are unknown.
Offline coverage and mocked dispatch do not establish live behavior or execution eligibility.

| Feature | Implementation status |
|---|---|
| PAD installation/process detection, console/designer connection | Implemented |
| UIA tree, exact selector search, stale references | Implemented |
| Scoped UI changes and screenshots | Experimental, opt-in |
| Flow creation and structured five-step authoring | Live-tested on PAD 2.75.152.26342 |
| Single-subflow action inventory and visible error validation | Live-tested |
| Console-visible flow reopening | Live verified on an exact disposable console row |
| Native console My flows navigation | Implemented; select the verified PAD console Flows tab and verify MyFlowsListGrid; unit-tested; live Windows verification not yet claimed |
| Native action dialog inspection/recovery | Read-only inspection does not require write authorization; output edit support uses documented live controls; mocked only, live output assignment and modal recovery not verified |
| Native draft authoring and Save draft | Same-session identity and action fingerprint required; zero-error inventory, no open dialog, enabled Save draft, observed Saved draft status and unchanged sequence required; draft-only and no execution authority |
| Native Save draft persistence | 12-row visible fingerprint matched after close/reopen on PAD 2.75.152.26342 |
| Protected semantic execution checkpoint + explicitly confirmed session restoration | Implemented and unit-tested with Windows DPAPI; end-to-end close/reopen/run not yet live verified. Defaults remain disabled. |
| Native execution | Run invoked and actual output values verified on a five-step flow; opt-in and same-session provenance required |
| Stop | Integrated; not live-tested |
| Native action discovery | 46 observed native categories, 448 action leaves across live batches; hidden/virtualized items and cloud connectors not certified |
| Generic native dialog insertion | Live-tested text inputs and selected nested actions. Combo/toggle/output and maximum-length coverage remain incomplete. |
| Native library navigation | Passive listing does not focus or alter controls; confirmed category scanning is separate from flow writes and never inserts actions |
| Resumable structured plans | Same-session exact parameter prefix only; current process and complete visible inventory required; appends only remaining steps and never runs |
| Full-catalog action intent resolution | Implemented for the bundled 619 indexed action records via `pad_resolve_actions`; ranked lexical discovery only, not execution authority |
| All action parameter schemas and autonomous arbitrary action authoring | 200 registry adapters; 195 non-live-verified entries pending native Windows evidence |
| Complex blocks, selector capture, subflows, native backup/restore, publish/import/export | Unsupported as semantic adapters |
| Durable execution IDs/logs/debugging | Unsupported |

See LIVE_TEST_20261215.md for actual evidence. Never interpret observed UI leaves as verified action schemas or runtime coverage. Default configuration is read-only and execution disabled. Local write rules stay in force. New authoring features have mocked regression coverage only; live Windows verification remains pending.

### Authoring evidence levels

Read-only inspection cannot mutate PAD. Confirmed library navigation can focus,
clear search and expand categories but cannot insert actions. Native draft
authoring is supervised and process-local; its verified Save draft operation
does not create an execution checkpoint. Structured semantic authoring remains
eligible only when the supported adapters and current-session parameter
evidence pass semantic checks. `passes_semantic_checks` remains separate from
`native_draft_save_available`; neither a native draft nor a visible Saved draft
status certifies persistence or execution.

Adaptive compatibility uses live UIA checks across builds. pad_check_compatibility reports visible targets, not certification. Other builds have simulated coverage only.

`pad_show_my_flows(confirm=true)` navigates the verified native `PAD.Console.Host.exe`
console to its `FlowsTab` and verifies `MyFlowsListGrid` visibility. It does not open
a flow or modify flow content. The call requires confirmation and rejects a changed
console HWND, PID or process creation time. Live grid/virtualization coverage may vary
by PAD build and console state.

## read-only diagnostics

- Call pad_tool_inventory() to compare tool effects with current flags. Set
  include_schemas=true for input schemas. Classifications never grant permission.
- Call pad_inspect_flow(hwnd) with a designer handle from pad_list_windows.
  Indentation estimates English If/Else if/Else/End nesting from visible labels.
  Review warnings and visible counts. Localized labels, other blocks and hidden rows
  can defeat the estimate. Action titles may contain user data. Do not log them.
- pad_get_accessibility_tree now reports effective limits and reasons for partial
  results. Hidden or virtualized entries may still be missing.
- Synthetic coverage only for the outline. No new execution privileges or adapters.
  Restart the source server or open the Windows package after setup.


## Offline action reference

Use pad_kb_search with a query such as "Launch Excel". Pass the returned action_id to pad_kb_get_action for observed fields and limitations. Both tools work without opening PAD. Results describe observations only and confer no execution permissions.

The knowledge_base field in pad_get_capabilities reports availability and counts. Use pad_kb_search with kind set to actions, selectors or syntax. Structured plans check parameter constraints and variable references. Save and Run require matching semantic evidence. A changed build can invalidate previous checkpoint eligibility. Keep writes and execution disabled until specifically authorized.


## PAD Intelligence progressive authoring

PAD Intelligence now classifies plan steps independently as `semantic_adapter`, `discovered_native`, `draft_pending_inspection`, or `unsupported`. The current verified semantic registry remains the five live-tested adapters; no unverified catalogue entry is promoted to semantic support. Other exact-identity actions can be handed to the existing native discovery tools, which open the real PAD dialog and report currently visible controls. Binding continues to require the existing KB-supported control mapping; unseen fields remain unresolved for manual PAD completion. Native drafts remain draft-only and do not receive execution eligibility.

The deterministic architect includes a multi-step create-folder / get-files / for-each / move-file draft recipe when the catalogue returns candidates for each operation. It represents dependencies and expected outputs but does not claim that generic block insertion is implemented. Complex flow-control structures still need native PAD block support.


## PAD Intelligence source capability

The Intelligence planner now decomposes file/folder intent into distinct requested operations (create, list/get, copy, move, delete, rename, read and archive), with conservative risk classification. It does not infer a move from the word "folder". Bulk single-file operations retain an unresolved loop node because structural block authoring is not yet verified.

The planner discovers each operation separately, retains unresolved nodes and candidate alternatives, validates dependency order/cycles, and reports readiness separately from success. The core skill manifests are packaged and their runtime handlers are invoked by the orchestrator. Capability and adapter metadata do not grant execution authorization.

The existing five semantic adapters remain the only verified structured adapters. Other exact-identity actions can be handed to the existing native discovery/dialog workflow. No new semantic adapter is claimed.

GitHub Actions run 31 passed on 2026-12-19: 154 tests passed, 2 skipped; the wheel built and installed outside the checkout, and all eight packaged core skills were discovered. This does not constitute a Windows PAD or portable executable verification.

## Phase 2 structured adapter expansion

The authoritative structured registry contains 63 entries: 33 preserved
Phase 1 entries and 30 Phase 2 entries covering Excel, CSV/text files, data
tables, text, datetime and list/folder operations. The 30 Phase 2 entries have
typed semantic schemas, catalog/native IDs and mocked execution-path coverage;
native compatibility remains pending until independently authorized Windows
testing supplies live dialog and commit evidence.

Unsupported supplied parameters and unmapped native controls fail before
mutation. Launch Excel and Close Excel do not execute actions during authoring.
No Phase 2 action is counted as native-, save/reopen- or runtime-verified.
See [Phase 2 adapter coverage](PHASE2_STRUCTURED_ADAPTERS.md).

## Phase 3 structured adapter expansion

The authoritative structured registry now contains 93 entries: 33 preserved
Phase 1 entries, 30 Phase 2 entries and 30 additional Phase 3 entries from the
bundled catalog. Phase 3 covers text, variables, file conversion, folder and
clipboard actions. Native compatibility remains pending for every Phase 3
entry until disposable Windows dialog and commit evidence is independently
observed. See [Phase 3 adapter coverage](PHASE3_STRUCTURED_ADAPTERS.md).

## Phase 4 structured adapter expansion

The authoritative structured registry now contains 123 entries: 93 preserved
Phase 1–3 entries and 30 Phase 4 entries from the bundled catalog. Phase 4
covers data-table and list reconciliation, file/folder, compression,
cryptography, PDF and XML actions. Six Phase 4 entries remain blocked by missing
native input or conditional-mapping evidence. Native verification remains
pending for all Phase 4 entries. See [Phase 4 adapter coverage](PHASE4_STRUCTURED_ADAPTERS.md).

## Phase 5 structured adapter expansion

The authoritative structured registry now contains 200 entries. The 77 Phase 5
entries cover native scripting, flow control, Azure/AWS/FTP, Outlook/Exchange,
Excel/XML, browser/UIA, cryptography and related native PAD actions. Sensitive
credential fields and unobserved controls remain fail-closed. See
[Phase 5 adapter coverage](PHASE5_STRUCTURED_ADAPTERS.md).

## 2026-12 native authoring reliability update

- Native draft binding now accepts uniquely observed editable controls in the current PAD dialog, even if a historical KB record does not list a particular field. The action identity is still resolved against the KB; live controls determine binding kind.
- Long native flows can be inventoried using a bounded UIA scroll traversal, and insertion can select a target using its global action index instead of its viewport position. Virtualized lists must still form an unambiguous complete inventory.
- Configured local operation timeout is 90 seconds to accommodate slower Windows UIA calls; the system still reports uncertain mutations rather than blindly retrying.
- These improvements are source-code and unit-test verified. Live PAD functionality and end-to-end arbitrary flow construction require testing in an interactive desktop session. Native drafts remain distinct from execution authorization.
