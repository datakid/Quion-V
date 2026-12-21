# Quion V · VBA inspector and sandbox

**Draft · V agent.** Read [Fable §§2,3,6–13](fable/PLAN.md), [Kit](SHARED.md), [audit](AUDIT.md), [trace](TRACE.md), [research](RESEARCH.md) and [identity](fable/index.html.txt). Use `engines/vba` and `apps/v`. Separate from DAX; use frozen Kit rather than duplicating it. One approved milestone per change, cited tests and real CI counts, owner demo, then stop.

## Ask the owner

Please confirm policy for projects locked for viewing **before handling those projects**. Until approved, do not inspect protected source; request an authorized unlocked export. Provide original brand pack, approved Kit tag, Excel/VBA build, OS, bitness, locale and code pages, 20 varied sanitized owner-authorized macro workbooks spanning `.xlsm`, `.xlsb`, `.xls`, `.xlam`, matching editor-visible text and exported `.bas/.cls/.frm`, reference lists, class/document modules, expected procedure inventory, mixed legacy `.quion`, and known safe synthetic function fixtures and workbook before/after snapshots. No credentials, confidential workbooks or unknown macro execution. Confirm whether form resource companions need archival preservation. Rendering forms is not included.

## Review first

A person inheriting an add-in must be able to identify its modules, entry points, references and potential effects without opening Excel or running anything. Keep extraction, analysis, language execution and workbook emulation as distinct capabilities. Browsable does not mean runnable; a clean report is not a safety guarantee. No automatic macros on import, selection, save, reopen or event discovery. All source and reports remain local.

## V0 · inspector

1. Use Kit to detect container by bytes. Verify XLSM/XLAM/XLSB package relationships for the VBA project part and legacy XLS compound storage separately. Follow MS-CFB and MS-OVBA for directory metadata, code page, module streams and source decompression. Never evaluate compiled content. Identify no project, invalid, locked, encrypted and unsupported states separately. Refuse ambiguous encoding rather than substituting characters silently.
2. Direct `.bas`, `.cls`, `.frm` open as source; preserve original encoding, line endings, attributes, form declarations and module identity apart from editor-visible lines. Maintain a raw-to-visible line map and export manifest for name collisions. A `.frm` is inspectable text, not a running interface.
3. Module tree by standard/class/document/form, procedure outline, cross-project-text search within the opened project, references inventory, source viewer and module ZIP export. Mark preliminary outline gaps until V1. Show workbook and module provenance. No need for a virtual workbook to read code.
4. Static review report links source locations to auto-run procedures, Shell, CreateObject, Declare, file, registry and network references. Distinguish candidate findings from confirmed syntax and unresolved dynamic references. Keep unparsed regions visible; do not assert absence there. Never invoke an external operation.

**Gate/demo:** compare editor-visible code from 20 varied workbooks against authorized VBA editor captures, preserving strings, comments and continuations; account for export-only attributes separately and compare raw exports. Verify module types, references and counts. Search for an entry point, navigate a finding, export all modules, reopen standalone sources. Confirm no execution and unchanged originals. Failed extraction is not an empty project or a pass.

## V1 · full language service

- Derive full grammar checklist from MS-VBAL. Preserve tokens, labels, comments, line continuations, attributes, declarations, procedure/property forms, types, named arguments, conditional compilation and error statements. Parse with explicit environment constants and retain inactive branches. Editor grammar and canonical parser share corpus tests; unsupported execution does not imply invalid syntax.
- Build case-insensitive symbol scopes, module visibility, references, definition sites and call edges. Distinguish names resolved through references from unknown late binding. Show unresolved edges, not made-up call targets. Connect diagnostics to module and precise span.
- Lint missing Option Explicit, undeclared/unused variables, implicit Variant, implicit active-sheet references, Select/Activate. Resolve comments and strings separately. Provide go-to-definition, call graph, indenter, formatting preview and symbol-aware rename with collision check and multi-file undo. Refuse unsafe ambiguous edits.

**Gate/demo:** entire approved valid corpus parses without errors. Compare normalized parse trees, binding targets, comments and golden behavior on safe fixtures before/after formatting. Rename a shadowed local; show untouched strings and other scopes. Invalid fixtures retain navigation with correct diagnostics.

## V2 · bounded interpreter and debugger

1. Interpret only bound language nodes in a worker; no host calls, dynamic JS, plug-ins or external references. Represent call frames, procedure visibility, functions and return slots, ByRef locations and ByVal copies. Model typed defaults and Variant subtypes including Empty, Null and Error, overflow and coercion. Test arrays with bounds, Collection, emulated Dictionary, classes and On Error state per frame. Cover string/date/math/conversion functions via tested catalogue. Unsupported host operations cannot be swallowed by language error handlers.
2. Preflight reachable calls and unresolved dynamic dispatch before run. Unsupported code remains readable. Runtime guards halt with exact name/span and preserve last good snapshot. Enforce stack, step, memory and time budgets and cancellation; a paused debugger cannot authorize external effects.
3. Debug protocol: bind breakpoints to executable spans, pause with frame IDs, step in/over/out, resume/stop, Locals, Watch, Immediate and call stack. Propose side-effect-free watch evaluation; confirm Immediate command scope before implementation. Tie all messages to a run revision; editing invalidates old frames.

**Gate/demo:** owner runs only trusted pure-language fixtures on real VBA. Compare structured outputs, argument mutations and expected errors. Step through nested calls, observe ByRef change, inspect a handled error, cancel a loop and verify no residual state. No supported claim for untested members.

## V3 · virtual workbook and run diff

- Build a value snapshot with original coordinates, blank rows, active sheet and typed cells, independent of the source file. Distinguish cached formula values and absent caches; no recalculation. Use cloned or copy-on-write state per explicit run. Preserve sheet-qualified references separately from active-sheet state.
- Implement tested Workbook, Worksheets, Range, Cells, Rows, Columns, CurrentRegion, End, Offset, Resize, Value, sort and selected WorksheetFunction members. Specify index bases, single vs rectangular values, bound checks, sort stability and empty region behavior from research. Do not simulate missing methods by returning generic defaults.
- Emulation report lists **every referenced member**, source, tested signature, status, limitations and affected entry points. Preflight refuses unsupported access before mutation; runtime guard for surprises. Record address, sheet, prior/new typed value and responsible span in a write journal. Collapse repeated writes for net diff while retaining history. Show zero-change, failed or cancelled status explicitly, discard uncommitted changes; never save into the input workbook.

**Gate/demo:** run approved cleanup examples end to end on virtual sheets, compare all changed and unchanged addresses to owner goldens. Show before/after, repeated writes, a no-op and cancelled run. Unsupported member must be named before start with zero committed changes.

## V4 · test bench

File-shareable unit tests for functions. Proposed fixture: module revision, entry point, typed inputs, expected value/error, target version and optional virtual sheet setup. Import inertly, run explicitly in isolated state, show typed mismatch and rerun independently. Demo export → fresh project → rebind → same pass/fail details. Confirm placement and exit criteria; Fable lists V4 but not its schedule.

## Boundaries and links

No COM, ActiveX, Shell, API Declare calls, real filesystem access by macros, form rendering, formula engine or workbook project write-back. Export source instead. Write-back is a separate high-risk stretch, not a deliverable. Optional later ideas: batch VBA-to-git extraction and workbook macro diff. Tauri Host permissions do not extend to macro code.

[Repo](https://github.com/datakid/quion-D) · [old interpreter](https://github.com/datakid/quion-D/blob/main/engine.js#L45-L61) · [old import](https://github.com/datakid/quion-D/blob/main/actions.js#L13) · [MS-OVBA](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ovba/) · [MS-CFB](https://learn.microsoft.com/en-us/openspecs/windows_protocols/ms-cfb/) · [MS-VBAL](https://learn.microsoft.com/en-us/openspecs/microsoft_general_purpose_programming_languages/ms-vbal/) · [MS-XLS](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/) · [MS-XLSB](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xlsb/) · [VBA reference](https://learn.microsoft.com/en-us/office/vba/api/overview/language-reference) · [Excel objects](https://learn.microsoft.com/en-us/office/vba/api/overview/excel/object-model) · [Range](https://learn.microsoft.com/en-us/office/vba/api/excel.range). Verify exact editions and section citations in the research ledger.