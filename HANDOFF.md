# Quion V · next agent handoff

Continue `datakid/Quion-V` main, not Quion-D or M. Base observed: `7b38006fb343efe14e2317760fa2756fd7df93cf`. This is a source handoff for the owner, not a release or a GitHub push. Compare against current main before applying. Start with [README](README.md) for capabilities, limits and file paths. Serve the repository root over HTTP(S); no build step, environment variables or URL parameters.

## Local plan pack

The original Quion-M `docs/plan` references were copied from main as planning material. No external reading is required to pick up the V scope. Historical links, cross-app documents and proposals in the originals do not override this handoff. The identity file is reference text, not a runnable page or a brand pack.

- [VBA.md](docs/plan/VBA.md) — detailed scope, requests to owner, gate demos and non-goals.
- [Fable plan §6](docs/plan/fable/PLAN.md#6-quion-v-vba-inspector-and-sandbox) — original V roadmap. Other sections are suite context only.
- [SHARED](docs/plan/SHARED.md) — Kit ownership, interface and design constraints. [Identity reference](docs/plan/fable/index.html.txt).
- [TRACE](docs/plan/TRACE.md) — requirement IDs and open decisions. [AUDIT](docs/plan/AUDIT.md) concerns earlier prototypes, not the current test results. [RESEARCH](docs/plan/RESEARCH.md) is a proposed research protocol, not native evidence.

## Rules for the next change

V only. Static HTML, CSS, browser ES modules and module workers. No backend, external runtime services, npm build, framework, Rust, COM or dynamic evaluation. Keep Kit and vendor distributions unchanged. No new code comments. Maintain independent extraction, static analysis, interpreter and virtual worksheet modules. Keep the violet accent, local fonts, flat borders, 2px radii and no Microsoft affiliation. The favicon is a V matching the existing text tile, not an official replacement mark.

Never inspect locked or unverified projects. Ask for authorized unlocked standalone exports. Do not decode protection fields, loosen the refusal gate, run workbook macros or write back. Findings are candidates, not a safety verdict. Use trusted synthetic standalone fixtures for explicit simulation only. No project storage or telemetry; only theme preference survives reload.

## Changes since base

- `index.html`, `favicon.svg`, `apps/v/theme.js`, `choices.js`, `style.css`, `app.js`: System default follows OS changes before first paint; Paper and Ink override it. Theme, encoding, rename and entry controls use keyboard-operable popover lists with native fallback. Updated navigation, editor gutter, dialogs, file input and responsive controls.
- `engines/vba/{worker,sandbox}.js`: explicit `preflight` RPC uses the same compile path as simulation, without creating a virtual book or interpreting statements. It lists dotted names and selected workbook tokens in the chosen procedure, including after a refusal. Hints are name-based, not proof of receiver type. A refusal is for the procedure, not a verdict on each name. Simulation still compiles independently. `analyze.js` and `extract.js` had comment-only cleanup.
- `apps/v/app.js`: typed before/after cells, repeated-write journal, no-change message, source links, paused locals, output and expandable full data. Stop is enabled while busy or paused. Switching entry cancels pending work. `tests.html`, `tests.js`: added three cases and a completion marker.

## Branch feat/sandbox-if-and-ci

Work on this branch, not main. VBA only, no M or DAX. No code comments. No native browser controls: style everything with the app CSS. Keep the kit and vendor files unchanged. Commit in large batches, run `npx eslint .`, `npx prettier --check` (paths in the CI file) and `node scripts/test.mjs` before each push and keep CI green. README lists what the sandbox supports and where it differs from Excel. The rows below predate this branch.

Next, in order, without stopping between items:

1. Break up `compile` in `compiler.js`, still one very large function, and group the op and expression chains in `operations.js` and `evaluator.js` into lookup tables.
2. Raise Integer and Long overflow inside expressions.
3. Add user-defined Type, Range.Find with explicit LookAt, Range.Sort, row insert and fixed-input date functions. Refuse anything whose Excel behavior cannot be matched.
4. Add watches and breakpoints.
5. Compare against native Excel once the owner supplies macros and their outputs.

## Remaining gates, in order

| Stage | Next work and acceptance evidence |
| --- | --- |
| V0 partial | Ask for an approved Kit tag and 20 varied authorized, sanitized inputs with editor captures, module kinds, exports, reference lists, code pages and Excel build/locale. Compare raw bytes, visible lines, attributes, endings, counts and ZIP reopen. Failures or refusals are not passes. Legacy XLS and reliable unlocked status are missing. Do not accept protected fixtures. |
| V1 partial | Start with logical lines and original span maps for continuations, comments, strings, colon statements and conditional branches. Add negative, shadowing and qualified-call fixtures. Replace heuristic resolution only behind corpus tests. Gate: approved valid corpus parses, format round-trips and rename preserves unrelated scopes and behavior. Multi-file undo not implemented. |
| V2 partial | Keep single-frame replay until binding is sound. Require reviewed pure-language goldens for functions, ByRef/ByVal, coercion, errors and nested frames. Add stack limits before calls. Breakpoints, watches, Dictionary and Immediate are not delivered. Confirm Immediate scope first. |
| V3 partial | Replace name hints with receiver-bound, span-indexed per-member entries and unsupported reasons before extending range operations. Preserve journal and zero-commit refusal behavior. Require paired typed snapshots including unchanged cells, no-op, cancellation and formula caches. No recalculation. |
| V4 proposed | Confirm scope first. Inert, shareable test definitions, explicit isolated rerun, typed mismatch and rebind after export/import. The current developer checks are not this feature. |

**Suggested next patch:** V1 logical-line mapping with synthetic tests while waiting on owner V0 materials. Preserve the raw module ZIP and visible line numbers. Do not silently extend sandbox acceptance when combining lines. Stop for owner review at the milestone boundary.

## Verification record

`/tests.html` reached `Finished` with 17 PASS messages and no FAIL messages in the headless browser. This includes the new sample preflight, unsupported `ClearContents` report and repeated-write/no-net-change cases. The capture tool also reported network still busy after page load. `/index.html` reached `#code .codeLine`; the preview logged an iframe sandbox warning and CSP correctly blocked an external Cloudflare Insights script. Do not weaken the CSP. No CI, native Excel comparison, physical-device checks, or deployment performed.

Manual UI checks still needed: change OS theme with System selected, override and reload, try all four menus using arrows/typeahead/Enter/Escape and touch, verify narrow layout and focus return. In Sandbox, preflight BuildReport, step, stop, simulate (6100, Sales!E2/F2), inspect history links, then try ClearReport (zero net changes) and RefreshReport (refusal). Reopen the sample from Open file to reset the session.
