# xlsx-bridge

Open `.xlsx` / `.xlsm` files in [Univer](https://univer.ai) and save them back **without rebuilding the file**.

Most libraries parse a workbook into their own model and write a new file from it, so whatever they do not understand disappears. `fromUniver(original, snapshot)` patches the original instead: it rewrites only what changed and copies every other part (charts, pivots, macros, slicers, images, comments, themes…) byte for byte.

- Pure TypeScript, no DOM or Node APIs: the same module runs in the browser, in a Web Worker and in Node.
- One runtime dependency (`fflate`), about 30 KB gzip in total.
- Built for untrusted uploads: zip-bomb, path and XML limits, and structured errors only.

> **Status: 0.1, early.** Saved files have not been opened in real Excel yet; see [Testing](#testing) for what has been checked. Keep a copy of the original files.

## Install

Not on npm yet. Install a [released version](https://github.com/KietMm/xlsx-bridge/releases); the package is already built, so this works with npm, pnpm and yarn:

```sh
npm install https://github.com/KietMm/xlsx-bridge/releases/download/v0.1.1/xlsx-bridge-0.1.1.tgz
```

For the latest unreleased code, use `npm install github:KietMm/xlsx-bridge`. That builds on install, which pnpm blocks for git dependencies unless you allow it.

`@univerjs/core` is an optional peer dependency, used only for types. Tested with 1.6.3.

## Usage

```ts
import { inspect, toUniver, fromUniver, BridgeError } from 'xlsx-bridge'

const original = new Uint8Array(await file.arrayBuffer()) // keep this until you save

const report = inspect(original)
if (report.blocked) {
  // cannot be edited; report.reason says why
}

const { data, definedNames } = toUniver(original) // throws BridgeError if the file cannot be read
const workbook = univerAPI.createWorkbook(data)

// later
try {
  const bytes = fromUniver(original, workbook.save())
} catch (e) {
  if (e instanceof BridgeError) console.error(e.code, e.message)
}
```

| Function | Returns |
|---|---|
| `inspect(bytes, limits?)` | `Report`: `features` (name → `editable` / `preserved` / `blocked`), `blocked`, `reason`, `structureLocked`, `protectedSheets`, `unlockedCells`, … Never throws for a bad file. |
| `toUniver(bytes, limits?)` | `{ data, definedNames, report }` |
| `fromUniver(original, snapshot, { limits }?)` | the saved file as `Uint8Array` |

`fromUniver` compares the snapshot with the file it was loaded from. So while the same workbook stays open, keep passing the same `original`, also for the second and third save. Switch to the saved bytes only when you load them again with `toUniver`.

`toUniver` returns defined names separately. To make formulas that use them work in Univer, add them as a resource before `createWorkbook`:

```ts
data.resources = [
  ...(data.resources ?? []),
  { name: 'SHEET_DEFINED_NAME_PLUGIN', data: JSON.stringify(Object.fromEntries(definedNames.map((n) => [n.id, n]))) },
]
```

**Your UI must enforce `report.structureLocked`.** When it is true, disable inserting and deleting rows and columns. In a snapshot these look like ordinary cell edits, so `fromUniver` cannot detect them, and charts, tables or conditional formats would then point at the wrong cells. Cancelling the commands covers menus and shortcuts:

```ts
univerAPI.addEvent(univerAPI.Event.BeforeCommandExecute, (e) => {
  if (report.structureLocked && /^sheet\.command\.(insert|remove|delete|append|move)-(multi-)?(row|col|range)/.test(e.id)) e.cancel = true
})
```

Changes that Univer keeps outside the cells are not written to the file either: defined names, sheet and range protection, banded theme styles. Block `*-defined-name`, `*protection*` and `*range-theme-style` commands the same way if your users can reach them.

Run the same `inspect` on your server before accepting an upload. [`examples/app-adapter.ts`](examples/app-adapter.ts) shows a small guard that answers 422.

### Web Worker

```ts
const worker = new Worker(new URL('xlsx-bridge/worker', import.meta.url), { type: 'module' })
worker.postMessage({ id: 1, op: 'toUniver', bytes })            // or 'inspect', or 'fromUniver' with `snapshot`
worker.onmessage = (e) => e.data // { id, ok: true, result } | { id, ok: false, error: { code, message } }
```

Whether a bare package path works inside `new URL()` depends on your bundler. If it does not, create a worker file in your app containing `import 'xlsx-bridge/worker'`.

### Errors

Errors are always `BridgeError { code, message }`. Codes: `NOT_ZIP`, `ENCRYPTED`, `LEGACY_XLS`, `STRICT_OOXML`, `LIMIT_EXCEEDED`, `UNSAFE_PATH`, `XML_DTD`, `XML_MALFORMED`, `UNSUPPORTED_ZIP`, `BLOCKED`, `STRUCTURE_LOCKED`, `PROTECTED_CELL`, `INVALID_SNAPSHOT`, `MISSING_PART`, `INTERNAL`.

## What gets rewritten on save

| Part | When |
|---|---|
| `xl/worksheets/sheetN.xml` | only sheets with changes. Inside them, only the elements that changed among `sheetData`, `dimension`, `cols`, `mergeCells`, `sheetViews`, `sheetPr` are regenerated. Every other element keeps its bytes in CT_Worksheet order. Unchanged rows and cells are copied verbatim; a style-only edit changes just the cell's `s`. |
| `xl/styles.xml` | only when a new style is needed. A new record is a copy of the cell's original one with only the edited properties changed, so gradients, diagonal borders, theme colours, indent and protection survive; `dxfs`, `cellStyleXfs`, `tableStyles`, `extLst` are untouched. |
| `xl/workbook.xml` | sheet add/remove/rename/reorder/hide, or `fullCalcOnLoad="1"` after formula edits |
| `xl/metadata.xml` | created on the first new dynamic-array formula (`cm` + `XLDAPR`), so Excel doesn't show `=@` |
| `xl/calcChain.xml` | dropped (with its rel and content type) when a formula is added/changed/removed or sheets change; it is a cache Excel rebuilds, and stale entries trigger a repair prompt |
| `[Content_Types].xml`, `xl/_rels/workbook.xml.rels`, `docProps/app.xml` | only when parts are added or removed |
| `xl/pivotCache/pivotCacheDefinitionN.xml` | `refreshOnLoad="1"` is set on the root when the source sheet changed. The pivot is never recomputed. |

A save with no edits returns the original `Uint8Array` unchanged.

## Formulas
- `_xlfn.` / `_xlfn._xlws.` / `_xlpm.` prefixes are removed when reading and added when writing, via a tokenizer. The function list is in `formula.ts` (Excel 2010 → Microsoft 365).
- `A1#` ↔ `_xlfn.ANCHORARRAY(A1)`.
- Shared formulas (`si`) are expanded on read by shifting references. They stay shared on save unless their master cell changes; then they are split into one formula per cell.
- CSE arrays keep `t="array"` and `ref`. The cached value is always written next to the formula.
- Dates use serials from 1899-12-30. With `date1904`, date-formatted cells are shifted by 1462 when reading and writing.

## Feature levels (`inspect`)
- **editable**: rich-text, array-formula, dynamic-array, outline, row-col-style, style-extra
- **preserved**: defined-name (edits are not written back yet), chart, pivot, image, macro, slicer, external-link, table, comment, drawing, conditional-format, data-validation, hyperlink, page-layout, calc-settings, extension, protection, auto-filter, ole-object, form-control, query-table, custom-xml, chartsheet
- **blocked**: encrypted, legacy-xls, strict-ooxml, limits, unsafe-content, unsupported-zip, too-many-cells, unreadable

`structureLocked` is true whenever a range-referencing feature is present. In that case `fromUniver` refuses sheet add/remove/rename/reorder with `STRUCTURE_LOCKED`. On protected sheets, editing a locked cell throws `PROTECTED_CELL`; `report.unlockedCells` lists the cells that stay editable.

## Safety (untrusted uploads)
- Own zip reader: inflates in 16 KB steps with a hard output cap (never trusts declared sizes), plus total-size and ratio limits. A 300 MB bomb is rejected after reaching the cap.
- Rejects `..`, absolute, drive and backslash paths; duplicate entries; encrypted entries; zip64.
- Own XML tokenizer with **no DTD support at all**: `<!DOCTYPE` is rejected in every XML part, including parts that are only copied. Only the five predefined entities and numeric references are decoded. Nesting depth is bounded.
- Limits are in `limits.ts` (25 MB input, 500k cells for editing, 2M for viewing, …).

## Performance

Measured on one dev machine (mixed strings, numbers, formulas; Node 24, one run each):

| Cells | Read | Save |
|---|---|---|
| 100k | 157 ms | 219 ms |
| 500k | 692 ms | 1.1 s |
| 1M (above the edit limit) | 1.2 s | 2.6 s |

Server `inspect`: 1M cells took 0.8 s and about 600 MB extra memory. Bundle: about 30 KB gzip.

## Testing

`pnpm test` covers unit, round-trip, edit, safety and light fuzz tests, plus the contract with the real `@univerjs/core`.

On 2026-12-22, 1,376 files (2 generated, 1,042 from XlsxWriter, 332 from Apache POI) were also edited in two ways: cells, formulas and styles, then layout and sheets. The Open XML SDK validator reported no errors that the originals did not already have, and LibreOffice opened every saved file. This is not the same as Excel's own check, which has not been done. That corpus and its scripts are not part of this repository.

## Known limitations

- Row and column insert/delete must be blocked by your UI when `structureLocked` is true (see above).
- Changes to defined names, protection, banded theme styles, zoom and right-to-left are not saved.
- Conditional formats, data validation and comments are preserved but not passed to Univer, so users do not see them while editing.
- Pivot tables are never recomputed; Excel is told to refresh them when it opens the file.
- `.xls`, encrypted and Strict OOXML files are not supported.

## Development

```sh
pnpm install     # also builds dist/
pnpm test
pnpm typecheck
pnpm build
```

### Releasing

1. Update `version` in `package.json`, `BRIDGE_VERSION` in `src/inspect.ts`, the install URL above and `CHANGELOG.md`.
2. Commit, then `git tag vX.Y.Z && git push origin main vX.Y.Z`. The Release workflow tests, packs and publishes the GitHub release.

## License

[MIT](LICENSE)
