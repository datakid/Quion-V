# Quoin V · VBA inspector and sandbox

Continue here: [Agent handoff](HANDOFF.md) · [Local V plan and acceptance gates](docs/plan/VBA.md) · [Original roadmap §6](docs/plan/fable/PLAN.md#6-quion-v-vba-inspector-and-sandbox).

V-only static preview based on `datakid/Quoin-V` main (`7b38006fb343efe14e2317760fa2756fd7df93cf`). Serve this directory over HTTP(S) and open `/index.html` in a current browser supporting module workers, structuredClone, TextDecoder and DecompressionStream (`deflate-raw`). Use JavaScript MIME types for both `.js` and `.mjs`. No build, install, remote runtime dependencies, account or backend. No deployment or public URL configured here. Independent software; not affiliated with Microsoft.

This continues the standalone V project, not the old DAX/VBA prototype. Review the diff against current main before committing. Legacy `.quion` projects and `quion.workspace.1` are not read, migrated or erased. Back up legacy work separately. The inspector holds one project and its analysis in memory only. Switching files or reloading discards the in-memory session. Files are not uploaded; downloads and clipboard copies are explicit. Only the System / Paper / Ink preference is saved locally (`quoin.v.theme`). System is the default and tracks OS changes.

## Try it

- The opening SalesReport.xlsm is a **synthetic in-memory fixture**, not the result of extracting a real workbook. Choose a module or procedure, search all raw lines with Ctrl/Cmd K, switch Source / Raw, click a bound name, or open Analysis. Line numbers are one-based in the UI. Findings are candidates, not verified effects. **No clean report guarantees safety.**
- Open file accepts a single authorized workbook or multiple `.bas`, `.cls`, `.frm` exports. Do not supply locked or encrypted projects. Use authorized unlocked exports instead. For non-ASCII source without a BOM choose an explicit encoding. Keep your originals. Export ZIP contains original module bytes and a manifest with numbered file names, module type, encoding, source path, offset, line endings, references and raw-line → visible-line map (array offset 0 = raw line 1; null = hidden).
- Sandbox → SalesReport.BuildReport → Preflight checks the selected procedure in a worker without interpreting it. The member list is a token inventory, not full object binding. Simulate should produce a typed total of 6100 and virtual changes at Sales!E2 and F2. Step uses deterministic replay in a new worker up to a statement boundary; Simulate restarts from the original snapshot. Stop terminates the worker. Try RefreshReport for a preflight refusal. No macros run on import, selection, export or event discovery. **Workbook procedures cannot be simulated.** Use only trusted, standalone synthetic code for explicit simulation. No COM, host operations, dynamic JavaScript, real file/network access from code, compiled-code evaluation, formula engine, form execution or write-back.

## Layout and scope

- `index.html`, `apps/v/app.js`, `apps/v/{style.css,theme.js,choices.js,sample.js,snapshot.js}`, `favicon.svg`: V shell, local fonts, system-aware themes, custom popover lists (select fallback on older browsers), search, project tree, outline, reference inventory, source viewer, candidate review, preview/download and sparse OOXML snapshot adapter. The document uses a text V, not a reconstructed official logo.
- `packages/kit-io/{index,container}.js`, `packages/kit-runtime/index.js`, `packages/kit-ui/kit.css`: copied unchanged from [Quoin-M main](https://github.com/datakid/Quoin-M/tree/main/packages) during preparation, not an owner-approved frozen release. Uses Kit ZIP/CRC/traversal, RPC/revision/cancel and styles. Read-only V token viewer, not an editor fork. No Kit source modifications. `brand/`: Quoin-M fonts and licenses. `vendor/`: local Lucide from M, SheetJS CFB 1.2.2 jsDelivr ESM distribution and license. Review provenance and pin shared versions before release.
- `engines/vba/extract.js` (V0): byte/container detection; common `xl/workbook.xml` / `workbook.bin` layout and internal VBA relationship checks, CFB directory, subset of MS-OVBA dir records and compressed chunks. Does not decode passwords or protection fields. **CMG, DPB or GC means locked or unverified and stops before dir or module source decompression. These fields occur even on ordinary unlocked Office files. Expect many or most real XLSM/XLAM/XLSB files to require standalone exports.** No positive discrimination of locked versus ordinary projects carrying those fields. Only minimal unprotected layouts have been exercised. No legacy XLS, control refs, ZIP64, full OPC validation, all code pages, form resources, complete reference identities or reliable editor parity. Directory names/attributes and form header hiding are preliminary. ZIP ≤8 MiB, ≤512 entries, ≤16 MiB expanded. Source limits include 4096 characters per line, 30k lines per module and 120k analysis units. Malformed inputs can produce generic failures. Use sanitized files only.
- `engines/vba/analyze.js` (V1): line tokenizer, ASCII case-insensitive names, procedure/local/module scope and simple public visibility, definition/reference spans, call candidates, unresolved members, partial lint and indentation preview. Not a complete MS-VBAL grammar. Conditional compilation, continuations, multi-statement lines, complex parameters, labels, shadowing and qualified calls may be misclassified or missed. No guarantee that all unsupported regions are flagged. Analysis lists cap at 500, search at 150. Rename checks a conservative subset of scalar local declarations and assignments in parameterless Subs; use a unique name starting with v and a letter. Preview downloads a separate UTF-8 BOM copy. No general refactoring, multi-file undo or automated reformatting.
- `engines/vba/worker.js`, `sandbox.js` (V2): Kit RPC and a restricted interpreter, split into `compiler.js`, `statements.js` with `rules/`, `parser.js`, `logical.js`, `scope.js`, `preflight.js`, `runtime.js`, `evaluator.js`, `operations.js`, `values.js`, `library.js` and `ranges.js`. See Sandbox support below.
- `engines/vba/workbook.js` (V3): sparse maps by sheet and original A1 address retain blank gaps, sheet selection and formula/cache distinction. Limited `.Value` reads/writes via literal single-cell Range or numeric Cells, optional literal Worksheets name, 1-based coordinates. Each run clones state, journals writes with spans and shows net diffs. Errors/cancellation discard changes. Snapshot view shows first 100 stored cells per sheet. No XLSB sheet reader, merged-cell/style/date-serial handling, formula recalculation, range operations, sort, worksheet functions, complete member coverage report or project persistence. Net diff and write journal show typed changes with source links (first 150 rows per table; full result in Run data).

## Checks and next gates

Serve `/tests.html` for local synthetic checks; see `tests.js`. This is not CI. Covers literal/copy decompression, generated metadata-minimal CFB/ZIP layouts, mixed endings and export, static findings and rename, worker simulation/step/limits/cancel/refusal, basic class/array/collection/error cases and sparse XML cache handling. No real protected project is a test fixture. Browser smoke checks only; no Office-generated corpus, Excel/VBA comparisons, native build or release sign-off. A clean fixture run does not establish correctness on arbitrary inputs.

Next: obtain authorized unlocked standalone exports, editor captures, approved protection-status metadata contract, frozen Kit revision and owner-sanitized paired workbooks/goldens. Validate at least 20 diverse authorized examples before claiming V0. Expand grammar and binding before extending the interpreter. Compare typed values, refusal spans and write journals to reviewed native results. Track gates against [bundled VBA plan](docs/plan/VBA.md), MS-CFB, MS-OVBA and MS-VBAL. V0–V3 remain partial.

## Test bench

Run a procedure in Sandbox, choose Save test, then Run test with that file to compare debug output, changed cells and errors. Test files contain the input cell values.

## Sandbox support

SpecialCells for constants, blanks and formulas, hidden rows, sheet protection, filters, window settings, validation and conditional formats skipped and listed, PasteSpecial pastes values only, table columns can be named by their header, and sheet copies with After or Before are supported (table definitions are not copied), and printing, saving and page setup are skipped and listed. Arabic identifiers, strings and sheet names are supported; choose windows-1256 for Arabic source exports. Entry is a parameterless Sub in a standard, sheet or ThisWorkbook module. Excel tables are supported through ListObjects, DataBodyRange, ListColumns, ListRows.Add and FormulaR1C1. Unsupported code is refused or stops the run, with nothing written to the source file. No native equivalence is claimed. Uploaded workbooks run on a virtual copy, with the active sheet picked from the grid; the file is never changed.

- Procedures: Sub and Function, scalar ByRef/ByVal, array, Worksheet and single-cell Range parameters, module-qualified calls, Optional with literal defaults, recursion to 64 frames.
- Flow: If, Select Case, For/Step, For Each, Do, While, Exit, GoTo, On Error, Resume, With.
- Data: scalars, one-dimension arrays with ReDim, two-dimension Variant arrays loaded from a range and written back to the same shape, two-dimension ReDim (1 To n), Worksheets.Add with rename, Round with digits, WorksheetFunction Round, RoundUp, RoundDown and mixed-argument totals, Collection, in-memory Scripting.Dictionary, data-only classes, user-defined Type with scalar fields, local, static and module variables, constants and Enum.
- Workbook: Range, Cells, Offset, Resize, sheet and range variables, block fill, copy and clear, Range.Copy without formulas, Find on one row or column (explicit LookAt), pause at one or more lines, InputBox and MsgBox answered from a list you supply, Err.Raise, Err.Clear and Err.Description, row delete and insert and Range.Sort (Key1, Order1, explicit Header) on data without formulas, input cells, End in four directions, CurrentRegion, whole columns inside WorksheetFunction and Find, column letters, Row, Column, Address, counts.
- Functions: text (Len, Mid, InStr, Replace, Split, Join, Like, Format, Val and others, multi-item Debug.Print, Range.Formula with relative fill and HasFormula (formulas are stored, never calculated), named arguments, UsedRange estimated from filled cells, Large, Small, Median, percent formats, With on computed ranges, For Each over Rows, Save calls skipped and listed, Offset on blocks, InStrRev, Sgn, Choose, Switch, TypeName, Erase, preflight listing up to 30 unsupported statements, multi-cell Range variables, Collection items, Item, Remove and For Each, Select, Selection, ActiveCell and sheet activation, Date and Now from a supplied day, ThisWorkbook procedures as entry points, CountIf and SumIf criteria with comparison operators, CountIfs, SumIfs, worksheet Trim, whole-sheet ClearContents and Clear (formats are not modelled), Array(), Split into a Variant, relative Address, Application.Match and VLookup with IsError, DateSerial, Year, Month, Day, Weekday, day-based DateAdd and DateDiff, StrConv, String), numeric conversion and rounding, WorksheetFunction Sum, Min, Max, Count, CountA, Average, CountIf, SumIf (plain equality), Match and VLookup (exact).
- Budgets: 8 s timeout, 100,000 instructions, 8192 declaration units, 16 MiB estimated values.

Known differences from Excel:

- Overflow inside an expression is raised for +, - and * on integer literals and typed Integer or Long values. Constants, function results and Variants promote instead.
- Format handles four numeric masks with en-US separators.
- Added sheets get the placeholder name New sheet N until renamed.
- Writing text of whole digits to a cell stores a number and empty text clears it; other text is stored as typed, so decimals and dates written as text are not converted.
- Sort orders text with English collation.
- End(xlUp) does not consider hidden rows. Formulas made of numbers, same-sheet references, + - * /, brackets and SUM are recalculated; any other formula read after a write stops the run.
- Font, fill, border, number format, size and alignment assignments, AutoFit and ClearFormats are skipped and listed. Activating a range is refused, and Selection is unknown until the macro selects something.
- MsgBox is recorded as output, and Application screen, event and alert flags are ignored.
- Not supported: other object parameters and returns, methods, class lifecycle, multiple breakpoints and watch expressions.

## Checking against Excel

Import `excel/QuoinCheck.bas` into a blank workbook saved as .xlsm and run `QuoinCheck`. It runs each case in Excel, compares the result with the sandbox answer and lists the differences on a new sheet. Regenerate the file with `node scripts/excel-check.mjs`. Format cases assume English number separators.

## Download

Installers for Windows, macOS and Linux are on the releases page. The desktop app wraps the same files as the web version; the wrapper lives in `desktop/`.

## License

MIT, see `LICENSE`. Bundled libraries and fonts keep their own licenses in `vendor/` and `brand/`.
