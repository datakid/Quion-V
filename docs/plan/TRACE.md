# Requirements traceability & approval register

**Status: draft, not signed off.** User requirements U; Fable references F by section and line of [original PLAN](fable/PLAN.md); visual details B from [board](fable/index.html.txt); source evidence P in [audit](AUDIT.md). [Original inventory](fable/README.md) · [M repository](https://github.com/datakid/quion-M) · [D/V repository](https://github.com/datakid/quion-D). Ask for original archive, versioned branches, decisions below, named approver, redacted legacy exports, native fixtures and target builds. All proof below is **required**, not claimed. Quantities are Fable proposals, not approved changes or achieved results.

## Intake and decision gates

The full text attachments were read. The original archive, exact token file, SVG originals and board CSS/JS were not available as a verified set. Supplied raster previews are not substitutes. Before implementation compare archive file list, versions and content to this baseline. For each delta log source, affected IDs, options, trade-offs, owner response/date and revised tests. No response means pending. No approval is implied by inclusion here.

### Fable §12 · owner choices

- **A1** Accept pure TypeScript, monorepo and Vite/Vitest build replacing no-build prototypes? Recommended yes. If not, stop for revised architecture. Identify destination repo and CI environment; a static preview is not that toolchain.
- **A2** Professionals inheriting workbooks or learners first? Recommend professionals. Import and inspection remain required for either audience.
- **A3** Open or closed source, licence, rights to migrate existing code, assets and examples? Block redistribution until resolved.
- **A4** Who captures Excel and Power BI results, which versions, compatibility levels and locales? Native parity gates cannot close without them.
- **A5** Locked VBA projects: recommend do not inspect; request authorized unlocked export. Decide before protected-project features.

### Conflicts and ambiguities · request explicit approval

|ID|Evidence and effect|Proposed resolution, not assumed|
|---|---|---|
|C1|M spec.json ribbon, privacy, fuzzy merge and folding vs F §§4,11,13. Existing builders, history, charts and commands not all mapped by F.|Approve Fable web boundaries and identity, inventory legacy commands individually before retiring any.|
|C2|F §3 single app manifest vs mixed D/V JSON and §9 future suite.|Preserve original; generate linked D and V copies with full shared snapshot and provenance. Decide duplication vs single multi-app manifest.|
|C3|F §3 ZIP with text is not inherently Git-diffable.|Keep ZIP, approve unpacked deterministic review workflow or specify alternative.|
|C4|U requires existing files in each product. F schedules M3/D3 after editors and V0 first.|Keep order, research file variants early, require M3/D3/V0 inspection before claiming product readiness. Moving D3 earlier needs approval.|
|C5|“Relevant existing files” could exceed F §§4–6. PBIT versions uncertain.|Confirm named formats; separately decide PBIX metadata/M stretch, Excel embedded Power Pivot models or other extensions. No PBIX data promise.|
|C6|F §10 omits D4/V4, tier two placement and precise web exit; §8 requires web DoD.|Define D4/V4 timing before respective desktop ports, M tier two priority, hardware and measurable budgets. No deletion by omission.|
|C7|B uses remote Google Fonts vs local/offline thesis, exact originals unavailable.|Approve licensed local fonts and supply source pack; verify contrast before adoption.|
|C8|F §1 summary says worker, but D startup can run directly; older M edits execute before save.|Enforce F §2 worker-only and separate import/edit from explicit run; confirm legacy demo startup changes.|

## User and shared requirements

|ID / source|Deliverable and owner|Acceptance evidence|
|---|---|---|
|U1 · archive|[Kit](SHARED.md) intake|Compare full ZIP to inventory; **blocked** pending archive.|
|U2 · repositories / F1|[Audit](AUDIT.md)|Static evidence and regression probes for both; source review delivered, no runtime certification.|
|U3 · plans and research|[Kit](SHARED.md), [M](M.md), [D](DAX.md), [V](VBA.md), [research](RESEARCH.md)|Each includes links, asks, ownership and gates. Research assignment delivered, findings pending.|
|U4 · inspect existing logic / F2|M3, D3, V0|Offline workbook queries, data-free model/measure browsing, macro extraction. Unsupported execution never hides source.|
|U5 · no silent changes / F11|All agents|Decision log, approved diff, one milestone, actual tests, demo, stop.|
|K01 · F2 L46–53|Kit runtime + engines|Preflight, precise spans, unknown/refused cases, no fallback, no network.|
|K02 · F2,7,11|Engine CI + research|Spec citations, complete generated full/partial/missing inventory, known differences, native goldens, help and README agreement.|
|K03 · F3 L57–76|Kit owner|Typed package boundaries, CM6/Lezer per language, worker-only services, Node tests.|
|K04 · F3 L77–79|Kit IO|Host web fallback, ZIP manifest round trip, both legacy migration reports with original intact, IDB/OPFS failure tests.|
|K05 · F3 L80–88|Kit UI/runtime|1M × 50 grid, typed errors, TSV, keyboard palette and themes, progress and ≤200 ms cancel.|
|K06 · F13 + B 01–05|Kit UI|Approved marks, one pigment, type, cuts, real readouts, accessibility and both theme contrast checks.|
|K07 · F11 L285|Every app|Original layouts/icons and wording, non-affiliation notice.|
|T01 · F8|Desktop per app|Same tests and offline double-click on signed Windows/macOS builds; scoped capabilities and native features. Bridges research only.|
|S01 · F9|Suite last|Mixed drop routing; M→D and M/D→V snapshot comparisons.|

## App requirements

|ID / source lines|Plan and capability|Proof to attach|
|---|---|---|
|M00 · 94–113|[M0](M.md) complete grammar, values, laziness, culture|Spec suite, spans, worker cancel and unknown-function refusal.|
|M01 · 99–101,115–117|M1 local library and tiers|~150 first tier, next ~150 ranked, 30 query goldens and coverage.|
|M02 · 42,119–123|M2 UI/code, tooling, previews, profile and graph|Lossless switching, comment checks, step timing/diff and invalidation.|
|M03 · 101–102,125–128|M3 workbook/section extraction and separate data readers|XLSX/XLSM/PBIT/PQ/M inventory; XLSX/XLS/CSV/TSV/JSON value tests.|
|M04 · 125–128|M3 remapping and export|≥5 queries, local/paste/stub, run or precise refusal; PQ/M/XLSX/CSV outputs.|
|M05 · 130–132|M4 streaming, OPFS, parser properties|500k × 20 group/join benchmark, cancel and responsiveness.|
|MX · 102–105,134–140|M boundaries and ideas|Exclusions honored; PBIX stretch and optional extras not bundled.|
|D00 · 146–163|[D0](DAX.md) typed model and relationships|Validated star from files, active/inactive edges and date table.|
|D01 · 151–153,165–167|D1 query grammar, contexts, ~120 functions|CALCULATE and transition cases, reference engine equality.|
|D02 · 169–173|D2 diagram, editor, matrix and Inspector|Every cell and total tied to real trace with intermediate tables.|
|D03 · 154,175–177|D3 BIM/TMDL/PBIT and review|≥100 measures, no data, search, dependencies, lint, formatter and DAX/TMDL/Markdown exports.|
|D04 · 179–180|D4 time, bidirectional, many-to-many, performance|Marked partial until evidence; exit decision C6.|
|DX · 148,156–157|D boundaries|No business-truth claim, live services, PBIX data, RLS or DirectQuery; calc groups later.|
|V00 · 186–203|[V0](VBA.md) extraction, search, audit and ZIP|XLSM/XLSB/XLS/XLAM/BAS/CLS/FRM; 20 source comparisons and no auto-run.|
|V01 · 192,205–207|V1 parser, symbols, diagnostics, rename and graph|Valid corpus accepted; formatting preserves behavior.|
|V02 · 209–212|V2 interpreter and debugger|Native pure-program comparisons, breakpoints, frames, watch and stepping.|
|V03 · 214–218|V3 virtual workbook and emulation|Cleanup diffs, member inventory, unsupported pre-run refusal and no mutations.|
|V04 · 220–221|V4 file-based unit tests|Portable test demo; exit decision C6.|
|VX · 195–196,223–226|V boundaries|No external execution, form rendering, formula engine or write-back. Git and diff optional. A5 lock decision.|

## Change control and release order

F §10 sequence, separated into **individual** approvals: K → M0 → M1 → M2 → M3 → V0 → V1 → D0 → D1 → D2 → V2 → V3 → M4 → D3 → desktop M then V and D → suite. D4 and V4 are retained, pending C6 placement. Parallel work only after approved interface freeze with M owner. Research is a supporting assignment, not a new product phase.

Each agent returns: gate ID, approved baseline, affected requirement IDs, changed paths and interfaces, citations, fixture IDs and hashes, actual CI command and passed/failed/skipped totals, coverage and known-difference delta, native comparison, demo steps, rollback, unresolved risks, approval name/date. If missing evidence, mark blocked, not passed. Wait for explicit acceptance before continuing. No app changes approved yet.