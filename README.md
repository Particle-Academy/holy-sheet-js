# @particle-academy/holy-sheet

[![Fancified](art/fancified.svg)](https://particle.academy)

Zero-dependency, **isomorphic** (browser + Node) `.xlsx` writer + reader +
formula linter for agentic document creation. The Node/TypeScript mirror of the
PHP [`particle-academy/holy-sheet`](https://github.com/Particle-Academy/holy-sheet)
— same schema in, same `.xlsx` out (the PHP package's `dumpJson` and `Toolkit`
are not mirrored here; `CHANGELOG.md` records which PHP releases each fix mirrors).

```ts
import { Agent } from "@particle-academy/holy-sheet";

const schema = {
  sheets: [
    {
      name: "Sales",
      columns: [
        { header: "Region", type: "string" },
        { header: "Revenue", type: "currency", currency: "USD" },
      ],
      rows: [
        ["North", 12000],
        ["South", 9800],
      ],
      totals: { Revenue: "sum" },
    },
  ],
};

// Universal — works in the browser and Node
const bytes: Uint8Array = Agent.toBytes(schema);

// Node only
await Agent.write(schema, "sales.xlsx");
```

<!-- fancy-agents-note:start -->
> **For agents.** This package is listed on the Fancy MCP catalog server at
> `https://ui.particle.academy/mcp` (streamable HTTP, no API key; MCP id `fancy-ui`),
> with install commands and docs, alongside the rest of the kit. How an agent
> installs and uses this package is in [AGENTS.md](https://github.com/Particle-Academy/holy-sheet-js/blob/main/AGENTS.md).
<!-- fancy-agents-note:end -->

## Reading user-supplied contents

For uploaded workbooks, pass bytes to this engine's readers. `fromCsv` takes
CSV text itself, never a filename. These content-only APIs do not guess local
paths; the shared guide's explicit source option concerns the PHP reader and
Python CSV reader.

## API

Small ZIP64 archives from streaming writers are supported. The same configurable
archive limits apply to their actual sizes; inconsistent metadata is refused.

Spreadsheet reads and `unzipSync` validate ZIP structure, CRC, unique safe names
and expansion before XML parsing. Unsafe ZIPs throw exported `ArchiveRefused`
with a bounded `reason`; ordinary non-spreadsheet formats retain
`UnsupportedFormatException`. Defaults are 64 MiB archive/part, 256 MiB expanded,
16,384 entries and 1000:1 ratio. `unzipSync(bytes, limits)` takes other ceilings
via `ArchiveLimits`, and `read()` / `describe()` take them in `limits` (see
[Large workbooks](#large-workbooks)). This input layer does not add lossless
editing.

`Agent` (static) mirrors the PHP surface:

- `validate(schema)` → structured errors `{path, expected, got, value, hint}[]`
- `toBytes(schema, { formulas? })` → `Uint8Array` (universal). `formulas: "explicit"` writes a bare `"=..."` string as text, so only a `{ formula }` cell is a formula; use it for text you did not author. The default, `"promote"`, makes the bare string a formula
- `write(schema, path, { formulas? })` → `{path, bytes, sheets}` (Node only)
- `validateAndRepair(schema)` → `{schema, errors, repairs}`
- `lint(schema)` → formula problems `{sheet, address, formula, error, hint}[]`
- `fromArray(rows, headers?, sheetName?, options?)` → schema
- `fromCsv(csvOrPath, options?)` → schema
- `read(bytes, { sheet?, limits? })` → schema (universal) and `describe(path, { sheet?, limits? })` → schema (Node only): the round-trip reader, for an `.xlsx` **or an `.ods`** (see [Reading](#reading-one-sheet-rows-and-read-limits))
- A read names the sheet the file opens on, `activeSheet: { index, name }`; write `activeSheet: "Summary"` to choose it
- `rows(sheet, { formulas?, maxCells? })` → a read sheet as rows of values
- `toolDefinition()` → JSON Schema for LLM tool-use
- `diff(a, b)` → the ops that turn one schema into another, `reduce(schema, opOrOps)` → a new schema, `opSchema()` → JSON Schema for one op, `equivalent(a, b)` → whether two schemas write the same workbook (see [Versions as diffs](#versions-as-diffs))
- `version()` → string

See `docs/` for the full schema reference.

### Reading: one sheet, rows, and read limits

```ts
import { Agent, ReadLimitExceeded } from "@particle-academy/holy-sheet";

// Only the sheet you name is parsed. Names match exactly; an unknown one
// throws SheetNotFoundException, whose message lists every sheet.
const schema = Agent.read(bytes, { sheet: "Contacts" });

// The sheet as rows of values in column order. A blank row in the middle is
// [], so rows[n - 1] is always row n; trailing blank rows are not padded.
// A formula gives its cached computedValue; { formulas: "formula" } gives
// "=SUM(B2:B9)". A merged region's value is at its top-left cell only.
const rows = Agent.rows(schema.sheets[0]);
```

A read is bounded by what the file expands into, not only its bytes:
`maxRows` (default 1,048,576, per sheet), `maxColumns` (16,384, per sheet),
`maxCells` (5,368,709, the workbook), `maxSharedStrings` (20,000,000) and
`maxDataValidations` (100,000, the workbook, every range a rule covers).
What a small file can multiply has limits of its own:

| Limit | Default | Counts |
|---|---|---|
| `maxRepeatedCells` | 250,000 | the whole workbook, additional cell copies; ODS hidden row/column repeats after clamping count n-1; each further use of an XLSX sheet part also counts its retained hidden-row and row-height records. Stored single rows/columns and the first use of stored XLSX row metadata are free. Hidden padding outside the occupied extent is not expanded or charged |
| `maxRepeatedTextBytes` | 268,435,456 (256 MiB), or `maxExpandedBytes` if you raise it past that | the whole workbook, UTF-8 bytes of text that cells share or repeat, once for each use: shared strings, repeated ODS text, ODS runs of spaces |
| `maxMergedRegions` | 100,000 | the whole workbook, a repeated ODS span once for each repeat |
| `maxColumnDefinitions` | 16,384, or `maxColumns` if you raise it past that | per sheet: `<col>` elements |
| `maxSheets` | 10,000 | the sheets the read is asked for |
| `maxStyles` | 50,000 | the whole workbook, every entry of its style lists. `.xlsx`: cell formats, cell style formats, named styles, fonts, fills, borders, number formats and differential formats, added up. `.ods`: the common and automatic styles. Raise it for a workbook you trust that has collected copies of its styles over the years |
| `maxStructureElements` | 500,000 | the whole workbook, every XML element that is not a cell, a string or a style: defined names, relationships, comments and their authors, hyperlinks, data validations, conditional formats, drawings, charts, rows without a cell, and elements the reader does not know, wherever they are. A part used twice counts twice. Raise it for a workbook you trust with very many comments or chart points |
| `maxElements` | 8,388,608, or 1 for 8 bytes of `maxPartBytes` if that is more | per part: XML elements, used or not |
| `maxOdsElements` | 2,500,000 | all unique parsed ODS parts together, before any XML tree, including empty cells, text paragraphs, styles and metadata; ODS templates are checked before classification too |
| `maxOdsAttributes` | 4,000,000 | all attributes in those ODS parts together, including namespace declarations; the per-element `maxAttributes` still applies |
| `maxAttributes` | 256 | per XML element, namespace declarations included |
| `maxNamespaceLookups` | 268,435,456, or 4 for each byte of `maxPartBytes`, or 1 for each byte of `maxExpandedBytes`, whichever is most | the whole file: for each XML element and attribute, the namespace declarations in scope there. An ordinary file needs up to about 2 for each byte of its XML |

The two ODS budgets are independent of XLSX and do not grow automatically when archive byte limits are raised. A parsed part counts once per read, even when template classification reads it first. Empty stored cells count too; an untyped text cell normally adds a paragraph element. Other limits (bytes, styles, rows, columns, cells and repeats) still apply, so these counts are not a promise that every workbook of that size fits. For a trusted large ODS, set `maxOdsElements` and `maxOdsAttributes` explicitly through `limits`; untrusted reads should also run with the host's own process memory and time budgets.


`maxCells` is 1 for 50 bytes of `maxExpandedBytes` when you raise that and the
result is more than the default, to 20,000,000. One sheet can never have more
than 16,777,216 cells here: a JavaScript `Map` holds no more, and the refusal
names `maxCells`.
Each is checked before what it counts is built. Override any with a positive
integer (`DEFAULT_READ_LIMITS` holds the defaults); anything else is
`ArchiveRefused` with reason `read_limits`.

```ts
try {
  Agent.read(bytes, { limits: { maxRows: 200000 } });
} catch (e) {
  if (e instanceof ReadLimitExceeded) {
    // e.limit "maxRows", e.max 200000, e.actual 250001, and e.message for people:
    // "Spreadsheet refused: a sheet has 250,001 rows, over the limit of 200,000 rows (maxRows) by 50,001."
  }
}
```

`ReadLimitExceeded` extends `ArchiveRefused` (reason `read_limit`). The archive
limits above apply first: at the defaults a worksheet part over 64 MiB is
refused, which 10 mixed columns reach at about 120,000 rows. Since 2.14 they are
set through the same `limits` option; see [Large workbooks](#large-workbooks).
The PHP and Python packages take the same options and refuse with the same
reasons and messages.

### Large workbooks

Every limit a read enforces is a setting (2.14+), in `read()` and
`describe()`'s `limits`: `maxArchiveBytes` (default 64 MiB), `maxEntries`
(16,384), `maxPartBytes` (64 MiB), `maxExpandedBytes` (256 MiB),
`maxCompressionRatio` (1,000), `maxRows` (1,048,576), `maxColumns` (16,384),
`maxCells` (5,368,709), `maxSharedStrings` (20,000,000),
`maxDataValidations` (100,000), and the ten in the table above.
`DEFAULT_ARCHIVE_LIMITS` and `DEFAULT_READ_LIMITS` hold the defaults.

```ts
Agent.read(bytes, { limits: { maxPartBytes: 160 * 1048576, maxCells: 2_500_000 } });
```

A refusal names the limit to raise (`e.limit`, `e.max`, `e.actual`). The byte
limits are checked from the zip's central directory before anything is
inflated; rows, columns, cells and shared strings are counted by scanning each
part's text before it is parsed, and the cell count stops the moment it passes
`maxCells`. Measured, 500,000 rows x 10 columns (a 275 MB sheet part): refused
at the defaults in 0.03 s at a 100 MiB process peak; with the part limits raised
and `maxCells` at 1,000,000, refused in 3.9 s at 601 MiB.

**Need less memory? Lower `maxPartBytes`.** It bounds what one sheet costs:
a sheet that fills a whole 64 MiB part takes about 1.2 GB here and about 2 GB in
PHP. The peak falls roughly in step with the limit:
`limits: { maxPartBytes: 16 * 1048576 }` for about a quarter of it. What the sheets of a
workbook come to together is held by `maxExpandedBytes`.

**This port's hard ceiling: one part of at most 536,870,888 characters.** That
is V8's longest string, and a part must be one string to be parsed, so no limit
raises it. A part past it is refused as `ArchiveRefused` (`archive_limit`,
`limit` `maxPartBytes`, `max` 536,870,888). At the measured 553 bytes per row of
10 mixed columns, that is about 970,000 rows; read anything bigger with the PHP
or Python package.

Measured, Node 24, Windows 11, one read per process, every limit raised to
admit the file (peak is the process's committed memory). PHP and Python are
the sibling packages on the same files.

| Rows x columns | Cells | Sheet part | JavaScript | PHP | Python |
|---|---|---|---|---|---|
| 100,000 x 10 | 1,100,010 | 59 MB | 7.1 s, 1.5 GB | 12.5 s, 1.6 GB | 19.6 s, 1.1 GB |
| 250,000 x 10 | 2,500,010 | 137 MB | 18.2 s, 2.9 GB | 26.4 s, 3.6 GB | 52.4 s, 2.4 GB |
| 500,000 x 10 | 5,000,010 | 275 MB | 38.6 s, 6.0 GB | 54.0 s, 7.2 GB | 98.4 s, 4.8 GB |
| 100,000 x 50 | 5,000,050 | 284 MB | 38.7 s, 6.1 GB | 59.8 s, 7.3 GB | 94.5 s, 4.9 GB |
| 1,000,000 x 10 | 10,000,010 | 553 MB | refused: too long for one string (4.7 s, 1.2 GB) | over 12 GB (stopped) | 180.8 s, 9.7 GB |
| 300,000 x 50 | 15,000,050 | 865 MB | refused: too long for one string | over 12 GB (stopped) | over 12 GB (stopped) |
| 2,000,000 x 10 (two sheets) | 20,000,020 | 2 x 553 MB | refused: too long for one string | over 12 GB (stopped) | over 12 GB (stopped) |

"Stopped" is a run killed at a 12 GB cap. The refusals at 300,000 x 50 and
2,000,000 x 10 were measured before the typed refusal landed (V8's bare `Error`
then); the 1,000,000 x 10 one is this release.

Per cell this port costs about 1,260 bytes and 7 to 8 microseconds; a sheet
part is about 55 to 58 bytes per cell, so set `maxPartBytes` at roughly 60
bytes times the cells you want to admit. It crosses 2 GB at about 1,600,000
cells and 30 s at about 4,000,000 (interpolated). Give Node
`--max-old-space-size` above the peak you expect.

**Recommended:** about **1,500,000 cells** for a read in a request. For a
**large CRM export** in a background job, up to 2,500,000 cells: `maxPartBytes`
167,772,160 (160 MiB) and `maxCells` 2,500,000, the rest at their defaults,
with `--max-old-space-size=4096`; expect about 20 seconds and 3 GB. Past that,
or near this port's string ceiling, a read in memory is the wrong tool: that is
where a streaming reader is needed, and this package does not have one.

### CSV

`Csv.toCsv(table, { escapeFormulas?, display? })` writes one portable table
(`{rows: [{cells: [{t, v, colSpan?, rowSpan?}]}]}`) as RFC 4180 CSV, byte for
byte as PHP's `Exchange\Csv::toCsv()`, and returns `{text, report}`.
Formula-injection escaping is on by default: a string or error field starting
with a formula lead, including behind invisible or control characters, gets a leading `'` and is reported
`csv-escaped`. Turn it off only from host code, never from agent input.

### Borders

Each border side is a bare hex colour, which is a thin line, or
`{ style, color }` with `style` one of `thin`, `medium`, `thick`, `dashed`,
`dotted`, `double`: `format: { borderBottom: { style: "double", color: "#111827" } }`.

### Reading OpenDocument spreadsheets

`read()` and `describe()` accept an OpenDocument spreadsheet (`.ods`) as well
as an `.xlsx`, and return the same schema for both, so a caller needs no
branch on the file type and no second library:

```ts
const schema = await Agent.describe("upload.ods"); // or upload.xlsx: same shape
```

The format is decided from the file's contents, never its name. Anything else
throws `UnsupportedFormatException` (an `Error`, with the declared `mimetype`
when there is one). What maps and what does not is listed in the PHP package's
[`docs/ReadPath.md`](https://github.com/Particle-Academy/holy-sheet/blob/main/docs/ReadPath.md#opendocument-spreadsheets-ods);
this port reads the same fixtures and is diffed against it.

### Data validation (dropdowns)

A rule on what a person may type into cells: a dropdown, or a bound on a whole
number, a decimal, a date or a text length, with an optional input prompt and
error alert. Set it on a column to cover that column's data rows, or list it on
the sheet with a `range` (the form a template uses, running past its sample
rows):

```ts
Agent.toBytes({
  sheets: [
    {
      name: "Catalog",
      columns: [
        { header: "SKU" },
        { header: "Status", validation: { type: "list", values: ["Draft", "Live", "Retired"] } },
      ],
      rows: [["A-1", "Draft"]],
      dataValidations: [
        { range: "C2:C500", type: "list", source: "'Lists'!A1:A20",
          prompt: { title: "Category", text: "Pick a category." },
          error: { style: "stop", title: "Unknown category", text: "Choose from the list." } },
        { range: "D2:D500", type: "whole", operator: "between", min: 0, max: 1000 },
        { range: "E2:E500", type: "date", operator: "greaterThanOrEqual", value: "2026-01-01" },
      ],
    },
    { name: "Lists", cells: { A1: "Tools", A2: "Parts" } },
  ],
});
```

`type` is `list`, `whole`, `decimal`, `date` (`YYYY-MM-DD`) or `textLength`. A
`list` takes `values` (inline) or `source` (a range, on this sheet or another),
never both; inline choices cannot contain a comma and must fit in 255 characters
joined by commas, Excel's limit, which `validate()` enforces. Every other type
takes `operator` (default `between`): `between` / `notBetween` take `min` and
`max`, the rest take `value`. Optional: `allowBlank` (default true),
`showDropdown` (lists, default true), `prompt: {title, text}`,
`error: {style: "stop" | "warning" | "information", title, text}`. The written
part is byte-identical to the PHP package's. `read()`
returns them the same way, one rule per range, from an
`.xlsx`. What the schema cannot say (a custom formula, a time, a computed list) is
left out.

### Excel and LibreOffice templates (.xltx, .ots)

An `.xltx` is an `.xlsx` whose workbook part is declared a template; an `.ots`
is an `.ods` whose `mimetype` (and manifest root entry) says
`spreadsheet-template`. `read()` / `describe()` read both exactly as their twins
and add `sourceKind: "template"` (also `Workbook#sourceKind` from
`readWorkbook()`). A document read has no `sourceKind` key, as before.

```ts
Agent.read(xltxBytes);                 // { ..., sourceKind: "template" }
Agent.convertTemplate(xltxBytes);      // .xlsx bytes ("document" | "template" | null = flip)
```

```
npx holy-sheet template:convert budget.xltx budget.xlsx
npx holy-sheet template:convert budget.ods budget.ots --to=template
```

Conversion rewrites only the declaration: the content-type value in
`[Content_Types].xml`, or the ODF `mimetype` entry plus the manifest's root
`media-type` (ODF 1.3 requires the two to match). Every other member is copied
as its original zip record, byte for byte; `mimetype` stays first and stored.
Refused with `OfficeTemplateRefused` (a constant `reason`): macro-enabled `.xltm`
(`macro_enabled`; an `.xlsm` is never converted either) and a package declaring
a template of another family (`family_mismatch`). The archive guards apply
first. Mirrors PHP `Agent::convertTemplate()`.

### Versions as diffs

`Agent.diff(a, b)` returns the ops that turn one schema into another, and
`Agent.reduce(schema, ops)` applies them. Keep the current workbook as a real
file and each older version as the ops that restore it:

```ts
import { Agent, type SheetOp } from "@particle-academy/holy-sheet";

const old = Agent.read(currentBytes);
const ops: SheetOp[] = Agent.diff(edited, old); // store these with the version

Agent.reduce(edited, ops); // equals old
Agent.opSchema(); // JSON Schema for one op
```

- **Exact:** `reduce(a, diff(a, b))` equals `b`, key order aside.
- **No old results:** an edit removes the stored result (`computedValue`) of every formula that reads the changed
  cell, unless the ops bring the new one. The spreadsheet program calculates it when the file is opened.
- **Small:** one changed cell is one `set_cell`, and an inserted row is one
  `insert_rows` plus that row's cells. Rows and columns are aligned by content
  before cells are compared.
- **Nothing for no change:** schemas that write the same workbook diff to `[]`,
  so `diff(s, read(toBytes(s)))` is `[]`. `Agent.equivalent()` asks that
  question directly.
- **The same ops as PHP:** this is a port of `particle-academy/holy-sheet`
  2.3.0's `Agent::diff`, checked against it op for op, so a history written by
  either runtime replays in the other.

`set_cell`, `set_range` and `set_workbook` are fancy-sheets' `SheetOp` shapes, so
stored ops can drive a live `useSheetSync` session. The other ops cover sheets,
rows, columns, merges, widths, frozen panes and meta. Granular ops address
sheets in the cell form `read()` returns; a sheet authored as columns/rows is
replaced whole when it changes. `reduce()` never modifies its input, and shares
the parts an op leaves alone with its result.

The existing `diff` exception still applies: a metadata-only difference on an
empty row can give no ops when both schemas write the same workbook, even if
later edits would reveal that difference.

## Hidden content when editing a workbook

Keep `state`, `hiddenRows` and `hiddenColumns` exactly as `read()` returned
them. Do not add them unless the user asked for something to be hidden.
`state` is `visible` (the default), `hidden` or `veryHidden`; readers omit the
default. Rows use 1-based numbers through 1048576; columns use 0-based indexes
through 16383, as `columnWidths` does. Empty hidden lists are omitted.

XLSX and ODS reads keep hidden sheets, rows and columns. ODS represents a hidden
sheet as `hidden`, without Excel's separate `veryHidden` state. Reads clamp
hidden indexes to the area occupied by cells or merges, matching PHP. Writing
keeps all valid indexes supplied by the app, including ones outside that area.
At least one sheet must be visible, and an explicit `activeSheet` must name a
visible sheet. A hidden first sheet does not become the active tab by default.

`rows()` remains a raw data view, including hidden cells. Inspect the read
metadata when deciding which content to show. A partial read of a hidden sheet
is not a whole writable workbook; merge it back into its workbook first.

## Structural edit positions

Row and column insertion/deletion moves cells and their comments, merged
regions, column widths, hidden row/column indexes, row heights, explicit chart
anchors and the target ranges of data validations. Insertion inside a target
range grows it; a partial deletion shrinks it; a wholly deleted validation
target removes its rule. Chart anchors are rectangle corners: a partial cut
leaves at least a one-cell span. If both corners are deleted, the chart keeps
its previous span at the deletion boundary, moving back when necessary to fit
inside the grid.

These operations do **not** rewrite formula text, chart source ranges,
validation sources, defined names or table references. Supply those changes
explicitly in the same edit batch. Frozen panes and unknown fields stay as
supplied. The existing stored-result invalidation still applies after the batch.

The linter accepts Unicode letters in unquoted sheet qualifiers and finite
scientific literals such as `1E5` and `1.5e-2`. Other Unicode expression syntax
is unchanged. The existing address parser guards remain 40 characters and 12
column letters; this change adds no new grid restriction.

## Agent guide

The package ships a guide for models that build workbooks,
`agent-guide/professional-workbooks.md` (also `Agent.guide()`). How an agent
uses it is in [AGENTS.md](AGENTS.md).

---

## ⭐ Star Fancy Dev Kit

If this package is useful to you, a quick ⭐ on the repo really helps us build a better kit. Thank you!
