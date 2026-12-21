# Quion suite: architecture brief and roadmap

Handoff document for the implementing agents (one per app). Written by the planning consultant for the owner.

**Basis of this review.** I read both READMEs and the file listings of `quion-M` and `quion-D`. I did not read the source or run either app, so everything below is a judgement on concept and structure, not on code quality. All numeric targets are proposals for the owner to adjust.

---

## 1. Where the two prototypes stand

They are convincing UI prototypes sitting on demo-sized engines.

| | quion-M | quion-D |
|---|---|---|
| Scope | Power Query style workbench: queries, applied steps, transforms, import, export | DAX queries and worksheet VBA in one app |
| Engine size | `parser.js` 6 KB + `m.js` 10 KB | `engine.js` 12.6 KB for DAX and VBA together |
| Execution | Synchronous, on the main thread | Worker with a 15 s deadline |
| Storage | IndexedDB `quion-v1` | localStorage `quion.workspace.1` |
| Editor | Not visible in the listing I saw | CodeMirror 5 |
| Tests | README: checks "have not been executed" | Manual checks listed, none automated |

What this tells me:

- **The engines are the gap.** The vendored icon file (358 KB, identical in both repos) is about 22 times larger than the whole M engine. A faithful M implementation is a language project, not a 16 KB file.
- **The two apps have already drifted apart**: different storage, different editors, different file layout. Both call themselves "Quion" and both export a `.quion` file with incompatible JSON shapes. With three independent agents this gets worse unless a shared foundation comes first.
- **DAX and VBA do not belong in one app.** They share nothing except a worksheet grid. Splitting them into D and V is right.
- **DAX without a data model has little meaning.** The README itself says context transition and relationship propagation are not equivalent. Those are the core of DAX, so D needs a model before it needs more functions.
- **VBA limited to one argument-free Sub is a demo.** V needs a different centre of gravity than "run macros in the browser" (see section 6).

Keep the UI ideas and the README honesty. Rebuild the engines as tested libraries.

---

## 2. Suite thesis

> **Quion shows its work.** Open the workbook someone else built and understand it.

Logic hides in three places in the Excel and Power BI world: queries (M), measures (DAX) and macros (VBA). Each Quion app opens one of them.

A custom interpreter will never match Microsoft's engines on fidelity. It can do one thing theirs cannot: expose every intermediate step. That is the product.

- **M**: every step previewable, timed and diffable.
- **D**: every measure value explained by its filter context.
- **V**: every macro steppable, with a before and after diff of the workbook.

### Non-negotiable principles

1. **Never silently wrong.** A result is either produced by a tested code path or refused with a precise message and source span. No best-effort fallbacks.
2. **Coverage is data.** Each engine ships a `coverage.json` listing every function or member as `full`, `partial` (with notes) or `missing`. It drives the in-app function help, the pre-run check and the README. Nothing is claimed anywhere else.
3. **Pre-flight before run.** Static analysis lists unsupported functions or members before execution starts.
4. **Engines are headless libraries.** Pure TypeScript, no DOM, testable in Node, called only through a worker protocol.
5. **A function without tests counts as missing.**
6. **Local only.** No uploads, no accounts, no telemetry. This is a selling point for people handling company workbooks.

---

## 3. Shared foundation: Quion Kit (build this first)

One monorepo, three apps, shared packages. The M agent builds the kit while building M. The D and V agents consume it and propose changes rather than forking.

```
packages/
  kit-ui        shell, panes, tabs, command palette, data grid, status bar, design tokens
  kit-editor    CodeMirror 6 wrapper + language-service protocol (complete, hover, diagnostics, format)
  kit-io        xlsx/csv/json readers, project container, Host abstraction
  kit-runtime   worker RPC, cancellation, progress, step and memory budgets
engines/
  m  dax  vba   pure TS, zero DOM, own test suites and coverage.json
apps/
  m  d  v
```

Decisions I recommend:

- **TypeScript and a build step (Vite, Vitest).** The no-build approach was fine for prototypes. Language engines need a typed value model and tests that run in CI.
- **CodeMirror 6**, not 5 and not Monaco. It is modular, small enough for Tauri bundles, and one Lezer grammar per language serves highlighting, folding and the outline.
- **Host abstraction from day one.** A `Host` interface (`openFile`, `saveFile`, `readDir`, `watch`, `recentFiles`) with a web implementation (File System Access API where available, OPFS, download fallback) and later a Tauri one. This turns the Tauri port into a swap instead of a rewrite.
- **One `.quion` container.** A zip with `manifest.json` (`format`, `app`, `schemaVersion`, `engineVersion`), code as plain text files (`.pq`, `.dax`, `.bas`, `.cls`) and data as separate files. It diffs in git and has no localStorage size ceiling. Provide importers for both existing JSON formats so current projects are not lost.
- **Storage**: IndexedDB for project metadata, OPFS for large source files. Retire localStorage for projects.
- **One data grid.** Virtualised rows and columns, typed column headers, cell-level error rendering, copy as TSV. All three apps need it.
- **CI runs the tests** and the README reports the real pass count.

**Kit definition of done**
- [ ] An empty app shell opens, saves and reopens a `.quion` project through `Host`.
- [ ] The grid scrolls 1,000,000 × 50 synthetic cells without dropped interaction.
- [ ] A dummy engine in a worker can be started, reports progress and cancels within 200 ms.
- [ ] Both legacy project formats import.
- [ ] Light and dark themes, full keyboard navigation, command palette.

---

## 4. Quion M: Power Query workbench (flagship)

**Definition.** The editor Power Query deserves: open a workbook or `.pq` file, see every query, run it step by step on local data, and edit M with real code tooling.

M is the best-specified of the three. Microsoft publishes a formal language specification and per-function documentation with worked examples, so fidelity is measurable.

### Reliable on the web
- The full M language: `let`, functions and closures, `each`, records, lists, tables, lazy evaluation, errors as values (`try`, `otherwise`, cell-level errors), types and ascription, metadata, sections.
- A tiered standard library over local data (Table, List, Text, Number, Date and time, Record, Splitter, Combiner, `Csv.Document`, `Json.Document`, `Excel.Workbook`, `Excel.CurrentWorkbook`).
- Local files: XLSX, XLS, CSV, TSV, JSON.
- Extracting existing queries from `.xlsx` and `.xlsm` (the DataMashup part, format documented in MS-QDEFF), `.pbit`, `.pq` and `.m`. Verify the container details against the spec before building; `.pbix` is a stretch.

### Not on the web
Database and authenticated web connectors, query folding, privacy levels, fuzzy merge, column from examples, refresh against original network sources.

### Roadmap

**M0: headless engine core**
- Lexer and parser for the whole grammar, AST with source spans and preserved comments.
- Lazy evaluator, full value model (number, text, logical, null, date, time, datetime, datetimezone, duration, binary, list, record, table, function, type), culture-aware conversion.
- Runs in a worker with cancellation and budgets.
- Done when: a spec-derived suite passes in Node; every error carries a span; unknown functions are reported by pre-flight.

**M1: standard library, tier 1**
- The roughly 150 functions that dominate real queries, each with tests taken from the documentation examples. Tier 2 (the next 150 or so) follows by usage in the corpus.
- Done when: `coverage.json` is generated from the test results; a corpus of 30 real-world queries runs with output matching golden files.

**M2: workbench**
- Query list with groups, applied steps mapped losslessly to `let` bindings (UI edits must not reformat or drop the user's comments).
- Step preview with a per-step cache, formula bar, advanced editor with completion, hover, signature help and formatter.
- Column profile, error drill-down, dependency graph.
- Done when: a query can be built by UI alone, edited by code alone, and switched between the two with no text loss.

**M3: files and source mapping**
- Import data files, extract queries from workbooks, export `.pq`, per-query `.m`, results to XLSX and CSV.
- **Source mapping**: imported queries point at `C:\...` paths and SQL servers the browser cannot reach. A dialog binds each external source to a local file, a pasted sample or a stub. Without this, "import to view queries" gives queries that cannot run.
- Done when: a real workbook with five or more queries opens, its sources are remapped and all queries evaluate or report exactly what is unsupported.

**M4: hardening**
- Streaming CSV, large files via OPFS, fuzz and property tests on the parser, performance budget.
- Done when: group and join on 500,000 × 20 rows finishes within the agreed budget without freezing the UI, and cancel always works.

### Ideas worth having
- **Query tests**: assert a query's expected output and re-run on change.
- **Workbook diff**: compare the queries of two files.
- **Step timing** view to find the slow step.
- **Lint rules**: hard-coded column names after dynamic steps, missing type ascription, pointless `Table.Buffer`.
- **Documentation export**: Markdown for every query with its dependencies.
- **Explain step**: a deterministic plain-language description per step, no LLM.

---

## 5. Quion D: DAX lab

**Definition.** A small tabular model you can see through: build or import a model, write measures, and see exactly why a number is what it is.

D is the hardest to make faithful. To my knowledge DAX has no public formal specification comparable to M's, so semantics come from Microsoft's function reference and the established literature. Position D as a tool for learning, prototyping and reviewing, not as a source of truth for business numbers.

### Reliable on the web
- An in-memory model: typed tables, many-to-one relationships, active and inactive, calculated columns, measures, a marked date table.
- Query syntax: `DEFINE` (measure, var, table, column), `EVALUATE`, `ORDER BY`, `START AT`.
- Correct evaluation contexts: row context, filter context, context transition, expanded tables, `CALCULATE` with its modifiers.
- Model metadata import from `.bim`, TMDL and `.pbit` (measures and relationships, no data). Data from XLSX and CSV.

### Not on the web
Live connection to Power BI or Analysis Services, reading data out of `.pbix`, row-level security, DirectQuery, calculation groups (later).

### Roadmap

**D0: model core**
- Columnar storage, relationships, model validation, diagram data.
- Done when: a star schema with a date table loads from files and validates.

**D1: engine**
- Full query parser; evaluator built on explicit context objects rather than function-by-function special cases; blank semantics and type coercion; tier-1 functions (about 120).
- Done when: a suite of context-transition and `CALCULATE` cases, written from documented behaviour, passes; golden results from a real engine match on the reference model.

**D2: workbench**
- Model diagram, measure editor, query runner.
- **Matrix visual** with rows, columns and slicers, because measures only make sense when evaluated under changing filters.
- **Context Inspector**: click any cell and see the filter context, each `CALCULATE` step, each context transition and the intermediate tables as a trace tree. This is the reason to choose Quion D over anything else.
- Done when: every cell in the matrix can be explained by the inspector, and the trace matches the engine's actual evaluation path.

**D3: files and review tools**
- Metadata import, formatter, measure dependency graph, best-practice lint (prefer `DIVIDE`, unused measures, and similar), export as DAX script, TMDL and Markdown.
- Done when: a `.pbit` with 100 or more measures opens in browse mode with search, dependencies and lint, even with no data loaded.

**D4: depth**
- Time intelligence, bidirectional and many-to-many relationships (clearly marked partial until proven), performance.

---

## 6. Quion V: VBA inspector and sandbox

**Definition.** Read, audit, clean up and step through macros without opening Excel.

VBA is mostly the Office object model, which cannot be reproduced in a browser. So V leads with what is deterministic (reading and analysing code) and offers execution only inside a clearly bounded sandbox.

### Reliable on the web
- Extracting the VBA project from `.xlsm`, `.xlsb`, `.xls` and `.xlam` (compound file plus the compression described in MS-OVBA), and opening `.bas`, `.cls`, `.frm`.
- A full language parser (grammar documented in MS-VBAL), symbols, diagnostics, formatting, rename.
- Interpreting the language core against a virtual workbook, with a real debugger.

### Not on the web
COM and ActiveX, `Shell`, API `Declare` calls, the real file system, UserForm rendering, a formula calculation engine, and writing the project back into the workbook (stretch goal with real corruption risk; export `.bas` instead).

### Roadmap

**V0: inspector**
- Module tree, procedure outline, search across the project, references list, export all modules as a zip.
- Audit report: auto-run procedures, `Shell`, `CreateObject`, `Declare`, file, registry and network access.
- Done when: a set of 20 varied macro workbooks extracts with source identical to what the VBA editor shows.

**V1: language service**
- Diagnostics (missing `Option Explicit`, undeclared or unused variables, implicit `Variant`, implicit active-sheet references, `Select` and `Activate` patterns), indenter, rename, go to definition, call graph.
- Done when: the parser accepts the whole corpus with no errors and round-trips formatting without changing behaviour.

**V2: sandbox interpreter and debugger**
- Procedures with `ByRef` and `ByVal`, functions, `Variant` semantics, arrays, `Collection`, an emulated `Dictionary`, class modules, `On Error`, the string, date, math and conversion functions.
- Breakpoints, step in, over and out, Locals, Watch, Immediate window, call stack.
- Done when: a suite of pure-language programs matches golden output from real VBA.

**V3: virtual workbook**
- `Workbook`, `Worksheets`, `Range`, `Cells`, `Rows`, `Columns`, `CurrentRegion`, `End`, `Offset`, `Resize`, `Value`, sort, a `WorksheetFunction` subset.
- **Run diff**: every run shows which cells the macro changed.
- **Emulation report**: pre-flight lists every object member the macro uses and whether it is emulated. Unsupported access halts with the exact member name.
- Done when: typical data-cleaning macros run end to end and unsupported ones are refused before they start.

**V4: test bench**
- Unit tests for functions, shareable as files.

### Ideas worth having
- **VBA to git**: batch-extract a folder of workbooks into clean text for version control. Strong in the desktop version.
- **Macro diff** between two versions of a workbook.
- Decide a policy for projects locked for viewing before building anything around them.

---

## 7. Where the expected results come from

The agents cannot run Excel or Power BI. Fidelity needs an oracle.

- **Documentation examples**: each M and DAX function page has worked examples. Convert them to tests (check the documentation licence first).
- **Golden files from the owner**: the agents produce a fixture workbook and a script; the owner runs it once in real Excel or Power BI Desktop and commits the outputs. Budget time for this. It is the single highest-value thing the owner can contribute.
- **A "known differences" file** per engine, maintained alongside `coverage.json`.

---

## 8. Tauri phase (only after each web DoD is met)

- Same web build, `Host` swapped for the Tauri implementation. No engine rewrite in Rust at this stage; port hot paths to Rust or WASM later only if profiling demands it.
- Adds: real folder access, file associations for `.quion`, `.pq`, `.bas`, native menus, recent files, file watching, multi-window.
- Security: minimal capability allowlist, file scope limited to user-chosen paths, no remote content, strict CSP.
- Test on both webviews (WebView2 on Windows, WKWebView on macOS). They differ in worker, storage and regex support.
- Budget for code signing on Windows and notarisation on macOS before promising installers.
- Research items, not commitments: on Windows, a bridge to real Excel or a local Power BI Desktop instance to verify results against the genuine engine.

**Done when**: installers for Windows and macOS open a file by double-click, pass the same test suites as the web build, and work fully offline.

---

## 9. Suite phase

Ship three separate apps until each one is good alone. Then one shell with an app switcher and handoffs that mirror the real workflow:

**M shapes → D models → V automates.** An M query result loads into a D model table. A D or M result becomes the V sandbox workbook. Dropping one `.xlsm` or `.pbit` on the suite opens its queries, measures and macros in the right app.

The shared `.quion` container and the kit make this cheap. Without them it is a rewrite.

---

## 10. Suggested order

1. Kit plus M0 and M1 (engine and library, headless).
2. M2 and M3 (workbench and files). First releasable product.
3. V0 and V1 (inspector and language service). Quick, deterministic win that reuses the kit.
4. D0 to D2 (model, engine, inspector). Longest research effort.
5. V2 and V3, M4, D3.
6. Tauri for M, then V and D.
7. Suite shell.

If the three agents must run in parallel, freeze the kit interfaces first and let the M agent own them.

---

## 11. Rules for the implementing agents

- Read the relevant specification section before writing an evaluator rule; cite it in the test.
- Tests first; CI must run them; report real pass counts, never "not executed".
- `coverage.json` is the only place support is claimed.
- No partial implementations that return plausible values. Throw `Unsupported` with the name and span.
- UI code never imports engine internals.
- One milestone per change set, each with a short demo script the owner can follow.
- Do not copy Microsoft's icons, layouts or names. Describe the apps as "for Power Query M", "for DAX", "for VBA" and state that Quion is not affiliated.

---

## 12. Decisions the owner needs to make

1. Accept TypeScript and a build step in place of the current no-build setup?
2. Primary audience: professionals who inherit workbooks (my recommendation) or learners? It changes the priority of import and review tools versus tutorials.
3. Open source or closed, and under which licence?
4. Who produces the golden files, and on which Excel and Power BI versions?
5. Policy for VBA projects locked for viewing.

---

## 13. Visual identity

See `index.html` (identity board), `brand/tokens.css` and the SVG marks in `brand/`. Summary:

- **Idea**: instrument, not dashboard. Warm ink and paper instead of blue-grey, hard edges, monospaced data, no gradients or shadows.
- **Signature**: the cut corner. Every mark is a tile with its bottom-right corner cut away; the same cut appears on the active tab, the primary button and the selected step.
- **Pigments**: M Malachite `#2FE0A0`, D Daffodil `#FFB627`, V Violet `#6A45FF`. One accent per app; the three only appear together in the suite mark and switcher.
- **Reserved**: Cinnabar `#F0503C` for errors only, always with an icon or label.
- **Type**: Bricolage Grotesque (display), IBM Plex Sans (UI), IBM Plex Mono (code and data).
- Check text contrast for each accent on both themes before shipping; the tokens include darker and lighter text variants for that purpose.
