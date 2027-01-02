# Changelog

All notable changes to `@particle-academy/holy-sheet` are documented here.
(The repository is `holy-sheet-js`; the published package has never carried the
`-js` suffix, and this line used to say it did — a name a consumer would have
typed into `npm install` and got a 404 for.)

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [2.20.3] - 2027-01-02

### Security

- The CSV formula guard now also covers cells that start with invisible or control characters.

### Fixed

- Files whose writer streams its output (small ZIP64 archives) open again.

## [2.20.2] - 2027-01-01

### Security

- A small crafted spreadsheet could use far more memory than its size. Reads
  now enforce the configured budget for metadata as well as repeated cells.
  **Consumer action:** upgrade if you read files from others. Raise a limit
  only when the application deliberately needs a larger read budget.

### Fixed

- Reading and saving a workbook no longer makes hidden or veryHidden sheets,
  hidden rows or hidden columns visible. **Consumer action:** re-hide affected
  sheets, rows and columns in files already saved by earlier versions; restore
  their visibility settings from an original file. Keep the flags `read()`
  returned when editing; add them only when the user asks to hide content.
- Readers now choose the first visible sheet when a file selects a hidden tab,
  so a read can be written back. App-supplied hidden active sheets still refuse.
  **Consumer action:** none.
- Row and column edits now keep hidden rows/columns, row heights, chart anchors
  and data-validation targets in position. Deleted validation targets remove
  their rules; charts remain, including when their anchors are deleted.
  **Consumer action:** remove manual repositioning for these fields. Continue
  supplying changes to formulas and referring ranges explicitly.
- Valid formulas using unquoted Unicode sheet names or finite scientific
  constants no longer report a syntax error. **Consumer action:** none.

## [2.20.1] - 2027-01-01

### Fixed

- **`reduce` no longer leaves old numbers in formulas.** After an edit to a cell,
  every formula that read it, directly or through other formulas, kept the result
  from before the edit, and the written file held that old number. Now `reduce`
  removes those results, and the spreadsheet program calculates them when the file
  is opened. The same goes for a sheet that is renamed, removed, added or replaced,
  and for rows and columns that are inserted or deleted. A formula whose inputs
  can't be known from its text (`INDIRECT`, `OFFSET`, `NOW`, a table, another
  workbook) loses its result on any change. Nothing is calculated here.
  **Consumer action:** none. A formula without a stored result (`computedValue`) is
  now possible after an edit, so code that reads one should expect it to be missing.
- `diff` also lists the results that changed inputs would remove, so
  `reduce(a, diff(a, b))` still equals `b`. A diff of a changed input can have one
  more `set_cell` for each formula that depends on it. Stored diffs still apply; a
  diff made by an earlier version leaves those results out.
- One edit to a very large sheet takes longer, because the formulas have to be followed: about a second more
  with 50,000 formulas.
- A long list of edits to one sheet is applied much faster: the cells were copied
  for every single edit.

## [2.20.0] - 2026-12-31

### Security

- **BREAKING (in a minor): an OpenDocument spreadsheet (`.ods`) may hold at most 2,500,000 elements and
  4,000,000 attributes.** The reader had no total for either, so a small `.ods` file from a stranger could
  use up the server's memory. Now both are counted over the whole file before anything is built, and a file
  over a limit is refused with `ReadLimitExceeded`. Upgrade if you read files from other people. **Consumer action:** trusted files above these defaults need explicit `limits.maxOdsElements` / `limits.maxOdsAttributes` overrides. XLSX defaults and the existing repeat limits are unchanged.

### Fixed

- Reading long ODS text retains bounded chunks instead of one allocation per character; text, whitespace and mixed-content order are unchanged. **Consumer action:** none.

### Changed

- Large worksheet reads use less peak memory by validating first, then releasing each cell and row as it is read. Limits, refusal messages and returned values stay the same. **Consumer action:** none.

## [2.19.0] - 2026-12-31

### Security

- **BREAKING (in a minor): a workbook may define at most 50,000 styles.** The reader
  built every style a file defines, used or not, without a limit, so a small file
  from a stranger could use up the server's memory. Now the styles are counted
  first (fonts, fills, borders, number formats, cell formats and named styles
  together), and a file over the new limit `maxStyles` is refused with
  `ReadLimitExceeded` before they are built.
  **Consumer action:** upgrade if you read files from other people; there is nothing
  to set. If a workbook you trust is refused, raise the limit for that read:
  `Agent.read(bytes, { limits: { maxStyles: 200_000 } })`.
- **BREAKING (in a minor): a workbook may hold at most 500,000 elements that are not
  cells, strings or styles.** Defined names, comments, hyperlinks, data validations,
  conditional formats, drawings, charts and content the reader does not know had no
  total, and used memory the same way. Now they are counted together, for the whole
  workbook, before they are built, and a file over the new limit
  `maxStructureElements` is refused with `ReadLimitExceeded`. Cells do not count, so
  a sheet full of data is not affected. A workbook of 50 sheets with 5,000 comments,
  10,000 hyperlinks and 20 charts of 5,000 points each reads as before.
  **Consumer action:** upgrade if you read files from other people; there is nothing
  to set. If a workbook you trust is refused, raise the limit for that read:
  `Agent.read(bytes, { limits: { maxStructureElements: 2_000_000 } })`.
- **No change here from the new `source` option of the PHP and Python packages.** It
  tells their readers whether they are given contents or a file name. `Agent.read()`
  takes only bytes, so it never guesses; the shared agent guide describes the option.
  **Consumer action:** none.

### Fixed

- `write()` now refuses malformed `mergedRegions` before writing instead of
  silently losing a merge. Validation names each invalid entry or address and
  shows the required `{"start":"A1","end":"D1"}` shape. Use a list of these
  objects with valid A1 addresses;
  `validateAndRepair()` reports ambiguous merges without guessing a repair.
  Readers omit malformed merge addresses from external files so their output
  remains writable. Empty `{}` is accepted as an empty list, as in PHP.

## [2.18.0] - 2026-12-30

### Fixed

- A comment that begins `<!-->` ends at the next `-->`, as XML says. Nothing to do.

### Security

- **BREAKING (in a minor): a file with an XML part in an encoding that spreadsheet
  files do not use is an `UnsupportedFormatException`.** Before, such a part was read
  as missing or, in some encodings, as text. UTF-8, UTF-16, ISO-8859, Windows-125x,
  KOI8 and the usual Chinese, Japanese and Korean encodings are read as before.
  **What to do:** nothing; spreadsheet programs write UTF-8.
- **A small crafted `.xlsx` or `.ods` can no longer keep a read busy.** The limit
  on the attributes of one XML element (`maxAttributes`, 256) could be avoided, and
  the namespace declarations of a file had no limit. The first now holds whatever
  the rest of the file looks like. The second is new: `maxNamespaceLookups`, in
  `limits`, counts the declarations in scope at each XML element and attribute of the
  file. It is 268,435,456, or more when you raise `maxPartBytes` or
  `maxExpandedBytes`; an ordinary file is far below it. Both hold for every part a
  read or a template conversion parses, and are checked before it does. This
  package reads such a file quickly; it refuses it so that a file gets the same
  answer here as in the PHP package, where it did not. **What to
  do:** upgrade; there is nothing to set. If a file you trust is refused, raise the
  limit the refusal names, for that read.

## [2.17.0] - 2026-12-30

### Security

- **BREAKING (in a minor): a small crafted `.xlsx` or `.ods` can no longer make a
  read take unbounded time or memory.** A few hundred bytes could ask for millions
  of cells, merged regions or characters, and each was built before anything
  counted it. Everything a file can multiply is now counted first, and a read past
  a limit is a `ReadLimitExceeded` that names it. The new limits, each an option in
  `limits`: `maxRepeatedCells` (250,000), `maxRepeatedTextBytes` (256 MiB),
  `maxMergedRegions` (100,000), `maxColumnDefinitions` (16,384 per sheet),
  `maxSheets` (10,000), `maxElements` (8,388,608 per part) and `maxAttributes` (256
  per element). The README says what each one counts. **What to do:** upgrade. If
  you read untrusted files, there is nothing to set. If a file you trust is now
  refused, raise the limit the refusal names, for that read.
- **BREAKING (in a minor): `maxCells` is 5,368,709 by default, down from
  20,000,000.** A cell takes some 500 to 700 bytes once read, so the old default
  let a file use more than 10 GB. The new one follows the bytes: 1 cell for 50 of
  `maxExpandedBytes`, to 20,000,000, so it grows when you raise that. A sheet of
  300,000 x 50 was refused at the defaults before (by `maxPartBytes`) and still
  is; its 865 MB part is longer than one JavaScript string can be, so no limit
  makes it readable here.
  **What to do:** nothing for most files. If you read workbooks of more than 5
  million cells, set `maxCells` beside the byte limits; one of very short numbers
  can have more than 1 cell for 50 bytes.
- **BREAKING (in a minor): at most 250,000 cells that a file repeats instead of
  storing (`maxRepeatedCells`).** They have a limit apart from `maxCells` because
  they cost the file nothing: 540 bytes asked for 19 million. A sheet made in
  LibreOffice with one value or one row repeated over more than 250,000 cells is
  now refused, and the refusal names the limit. The empty rows and columns that
  spreadsheet programs repeat to the end of a sheet are not cells, and read as
  before. **What to do:** if you read such sheets, pass
  `limits: { maxRepeatedCells: ... }` with the number you need.
- A part that several sheets name costs its bytes again for each, toward
  `maxExpandedBytes`, and its cells count as repeated. Nothing to do.
- **BREAKING (in a minor): a part with more than 257 elements inside each other is
  malformed**, as it already was in the PHP package. Deeper ones ended in a
  `RangeError` from the call stack. **What to do:** nothing; no spreadsheet
  program writes them.
- Reading takes time that grows with the file, not with its square, for: a long
  run of text in a tag, a namespace declared on many elements, column definitions that cover the same
  columns, column styles over many cells, chains of parent styles, number styles
  that refer to each other, one long number format used by many cell formats, and
  many merged regions in `rows()`.
  `fromCsv()` does too, for a wide header over many short rows. The results are the
  same. Nothing to do.
- One sheet of more than 16,777,216 cells is refused as `maxCells`. It used to end
  in V8's `Map maximum size exceeded`. Nothing to do.
- `rows()` counts a last row past 1,048,576 toward its `maxCells`, so one cell far down
  no longer returns millions of empty rows. Nothing to do.

## [2.16.0] - 2026-12-30

### Added

- **`read()` returns `format.formatCode`** for a number format in the file that no
  `displayFormat` describes (`0.000 "kg"`), and writing accepts it on a cell, as
  the PHP package already did. Before this the format was lost on reading.
  Nothing to do; a cell that only had such a format is now in the result.
- The JSON Schema for a cell's `format` lists `currency` and `formatCode`. Both
  were accepted and written before, but a caller held to the schema could not
  send them.

### Changed

- **BREAKING (what two ops do):** `rename_sheet` and `remove_sheet` now also
  change what refers to the sheet. See Fixed. What to do: nothing, if you apply
  an op once and keep the result. If you store op lists and replay them, a
  stored rename or removal now gives workbooks whose formulas follow, which
  the old replay did not; a later op in the list that writes the old formula
  still wins. If you corrected the formulas yourself after a rename, that code
  finds nothing left to correct.
- **BREAKING (in a minor): `read()` returns a currency only when the file names
  one.** An amount formatted with a sign that belongs to no single currency
  (`"kr"#,##0`, `"R$ "#,##0.00`), or with text that is not a currency at all
  (`"Qty "0`), used to come back as `displayFormat: "currency"` with no
  `currency`, which every consumer shows as US dollars. It now comes back as
  `formatCode`, the format exactly as the file has it, and is written back
  unchanged. **What to do:** if you look for `displayFormat === "currency"`,
  also handle a cell that has `formatCode` instead: show the value through that
  code, or as a plain number. Never fall back to dollars.
- **BREAKING (in a minor): the same for `.ods`.** A currency cell whose file
  names no currency comes back with a `formatCode` (or as a plain number when it
  has no sign at all). A `$` marked with a country reads as that country's
  dollar: New Zealand's was read as USD. **What to do:** as above.
- **BREAKING (in a minor): the value of a cell with `displayFormat: "date"` can
  carry a time.** It is `YYYY-MM-DD` for a whole day, as before, and
  `YYYY-MM-DDTHH:MM:SSZ` when the value in the file has a time of day. **What to
  do:** if you need the day alone, take the first 10 characters. If you give a
  time to a `date` cell and don't want it in the file, leave the time out: it
  used to be cut off for you.
- **BREAKING (in a minor): `read()` returns `displayFormat: "number"`,
  `"percentage"` or `"currency"` only for a format that shows a number exactly as
  they do.** `0` and `0.00` have no thousands separator, but came back as
  `number`, which has one: the year 2024 was saved again as 2,024. They come back
  as `formatCode` now, and so do codes with brackets or red for negatives
  (`#,##0;(#,##0)`, `"$"#,##0.00_);("$"#,##0.00)`), leading zeros, optional
  digits, or a percentage with a thousands separator or a space. `currency` is
  still beside the code when the code names one. The same goes for number and
  percentage formats in `.ods` files, which also lost the words around a number.
  **What to do:** where you look at `displayFormat`, handle `formatCode` too: show
  the value through the code, or as a plain number. In document exchange such a
  number has the format `{kind: "number"}` and is reported as
  `format-approximated`, as every `formatCode` is.
- **BREAKING (in a minor): Excel's built-in formats come back as what they
  are.** Ids 1, 2, 39 and 40 came back as `number` and now have a `formatCode`,
  as above. Ids 5 to 8, 11 to 13, 37, 38, 41 to 44 and 48 came back with no
  format and now have a `formatCode` too. For 5 to 8, 42 and 44, which show the
  currency of whoever opens the file, it is the same format without a sign: the
  file does not name the currency, and neither does `read()`. **What to do:** as
  above.
- **BREAKING (in a minor): `fromCsv` makes a field a number only when writing that
  number gives the field back.** `007` became 7, a twenty-digit id became
  9223372036854775807 or lost its last digits, and `+15550100` and `1e5` became
  other numbers too. They are text now, and so is a field that begins with `=`,
  which became a formula when the result was written. `3.00` is the number 3, and
  its column has `decimals: 2`. **What to do:** a cell in `rows` can be an object
  now, `{ value: "007" }` for such text; read its value if you walk the rows yourself. To
  have a formula, set one on the cell. To compute with `1e5` or `+5`, convert it
  first.
- A Chinese yuan amount is written with the number format `[$¥-804]#,##0.00`
  instead of `"¥"#,##0.00`. It looks the same in a spreadsheet application. The
  yen has the same sign, and without the mark a yuan amount was read back as yen.
  Nothing to do, unless you compare the styles of written files.
- Tests: the fancy-conformance pin moved from 0.71.0 to 0.72.0 (dev-only). No runtime change; nothing to do.
- Tests: the fancy-conformance pin moved from 0.70.0 to 0.71.0 (dev-only). No runtime change; nothing to do.
- Tests: the fancy-conformance pin moved from 0.69.0 to 0.70.0 (dev-only). No runtime change; nothing to do.
- Tests: this package now runs the shared `fancy-conformance` suites it
  implements, `exchange/csv`, `exchange/number-display` and `shared/decimal`,
  through a new dev dependency. No disagreement with PHP or Python was found.
  Test-only; nothing to do.
- Tests: the fancy-conformance pin moved from 0.72.0 to 0.75.0 (dev-only), and its
  `spreadsheet/*` suites run here. No runtime change; nothing to do.

### Fixed

- **A date keeps the layout of the file.** A date cell whose format is not the one
  this package writes (`d mmm yyyy`, `dd/mm/yyyy h:mm`, `h:mm AM/PM`) came back as
  `displayFormat: "date"` or `"datetime"` alone and was saved again as
  `yyyy-mm-dd`. It now has a `formatCode` beside the `displayFormat`, and the
  writer uses it, for `.ods` files too. Excel's two dates that follow the reader's
  own computer (formats 14 and 22) have no fixed layout, so they come back as
  `builtinFormat: 14` or `22` and are written as that. A date you give a
  `displayFormat` only is written as before. Nothing to do; to change how such a
  date is shown, replace the whole `format`.
- **Dropdowns and other data validations are read.** `read()` returns them as each
  sheet's `dataValidations`, in the shape it is written in, one rule for each range
  of cells. Until now a workbook that was read and saved had lost them. A rule this
  package has no name for (a custom formula, a time, a computed list) is left out,
  not guessed. A rule the file does not enforce comes back with
  `error: {style: "information"}`. `maxDataValidations` in `limits` sets how many
  a read accepts (100,000 by default). For `.xlsx` only. Nothing to do.
- A line break in a validation's prompt or error message is written so that a
  spreadsheet application shows it. It became a space. Nothing to do.
- **A currency written by its letters keeps its name.** A file with
  `"NZD "#,##0` came back with no currency, and the amount was then shown and
  saved again as US dollars. Every currency the writer can write now reads back:
  the letters of any currency, and `A$`, `C$` and `CHF`, which had the same
  fault. Files saved from such a reading by an earlier version do say dollars;
  read the original again if you still have it. `"CHF "#,##0.00` and `"USD "#,##0`,
  with a space, come back as `formatCode` with their `currency` beside it, because
  the writer's own format for those currencies looks different.
- **A very small number keeps its value.** `1.5e-20` was written as 0, and numbers
  below 0.005 could lose digits. Where that happened they are written with an
  exponent now, as spreadsheet applications write them. Every other number is
  written as before.
  Nothing to do.
- **`displayFormat: "text"` is written**, as the text format of a spreadsheet, so
  what is typed into that cell stays as typed. `decimals` without a
  `displayFormat` is written too (`0.00`, with no thousands separator) and comes
  back as that `formatCode`. Both were left out of the file. Nothing to do.
- A byte order mark at the start of a .csv is no longer part of the first header
  `fromCsv` gives. Nothing to do.
- `fromCsv` reads a quote inside an unquoted field (`5" pipe`) as a character. It
  swallowed the separators after it. Nothing to do.
- Text such as `"5."` and `" 12 "` given as a plain cell value becomes a number, as
  in the PHP and Python packages. It stayed text here only. Use `{ value: "5." }`
  for text that must stay as it is.
- A number format with more than 10 decimal places comes back as `formatCode`. It
  came back with a `decimals` that `validate()` refuses. Nothing to do.
- **Excel's own currency formats keep their currency.** `[$NZD] #,##0.00`,
  `[$NZ$-1409]#,##0.00`, `#,##0.00 [$€-407]` and `#,##0.00 "€"` come back as
  `formatCode`, with `currency` beside it when the format is certain about it.
- **A date cell keeps its time of day.** A number such as 1234.5 in a cell
  formatted as a date came back as `"1903-05-18"`, and a time given for such a
  cell was dropped when it was written. Both keep the time now, for a formula's
  stored result and for `.ods` files too. How the cell is shown does not change.
- **Text in a date cell stays text.** `"TBD"` or `"007"` in a cell formatted as a
  date was written as day zero, 1899-12-30.
- A number too large or too small to be a date (a date format over 1e15) comes
  back as that number. It came back as
  `NaN-NaN-NaN`.
- Elapsed time (`[h]:mm`, `[mm]:ss`) reads as `datetime`, as the other time
  formats do. It read as `date` and lost the time.
- A formula's stored text, true/false or error result is written with its type.
  It was written as if it were a number, which a spreadsheet application may
  report as damage. Nothing to do.
- A `%` inside text (`"5% "0`) no longer makes a number read as a percentage.
- `rename_sheet` left everything on the old name: `=Data!B1*2` went on asking
  for a sheet that was gone. Formulas on every sheet, chart ranges, the source
  of a dropdown, defined names and `activeSheet` now follow the new name, with
  quotes where the name needs them (`'Q1 data'!B1`). Text that mentions the
  sheet stays as it is.
- `remove_sheet` leaves `#REF!` where the sheet was read (`=#REF!B1*2`), as a
  spreadsheet application does, and drops the stored result of those cells.
  Before, a sheet added later under the same name was read in its place. A
  dropdown that took its choices from the removed sheet does not pass
  `validate()` until it has another source, as before.
- A formula with `#REF!` in it is reported by `lint()` as `#REF!`, with a hint
  that says so. It was `#NAME?`.
- A chart range on a removed sheet (`#REF!$B$1:$B$3`) is read and written as it
  is, not as a sheet called `#REF`.

### Security

- **A crafted workbook could hold a read for a long time.** A cell address, a
  defined name, a dropdown rule, a currency sign or a date with tens of thousands
  of spaces before its last character took time that grew with the square of their number: 80 KB took eight
  seconds. So did a value with as many zeros after its decimal point, when column
  types are worked out. Each is one pass over the text now. Every version up to
  2.15.0 is affected. Nothing to do beyond upgrading.
- The decimal places an `.ods` file gives a number format are limited to 10. A
  hostile file could ask for billions, and writing the result again then used
  that much memory. Nothing to do.
- A number format made of many unclosed brackets no longer takes a time that
  grows with the square of its length to read (100,000 brackets took 9
  seconds). Nothing to do.
- Patch the Vite development dependency tree for GHSA-p4f5-76q4-ffq7; dev-server only; the published package is unchanged.

## [2.15.0] - 2026-11-20

### Added

- **`Agent.read()` names the sheet the workbook opens on** (CC-fancy-0050):
  `activeSheet: {index, name}`, right after `sheets`, from the first
  `<workbookView activeTab>` (absent or not a non-negative integer: 0; past the
  last sheet: the last), or an `.ods` view's `ActiveTable`. The index counts the
  described sheets. Left out when the `sheet` option narrows the read. Mirrors
  PHP holy-sheet, from the same shared fixtures. Additive; a caller that ignores
  the key sees nothing change.
- **The writer takes `activeSheet`**, a sheet name or the object `read()`
  returns (its `name` decides), and writes `<workbookView activeTab>`. Naming the
  first sheet, or nothing, writes no `bookViews`, so existing output is
  byte-identical. The validator refuses an unknown name or a non-string with the
  usual structured error. The tool schema describes it; its hash pin moved.
- **Write option `formulas: "promote" | "explicit"`** on
  `Agent.toBytes(schema, options)`, `Agent.write(schema, path, options)` and the
  `HolySheet` class (`WriteOptions`, `FormulasMode` exported). `"promote"`, the
  default, is today's behaviour, byte-identical. Under `"explicit"` a bare string
  starting with `=` is written as text, and only a `{formula: ...}` cell writes
  `<f>`. Additive; the default is unchanged. **Use `formulas: "explicit"` for
  untrusted data**, where promotion is formula injection. An unknown option or
  mode throws before anything is written. The agent guide describes both; its
  hash pin moved.
- `scripts/php-tobytes.php` takes an optional options file, so the parity suite
  compares the written parts with PHP under each mode
  (`tests/active-sheet.test.ts`).

### Changed

- **CI: the lab-certificate gate verifies against the lab's rotated key list.**
  The lab's first signing key is retired: certificates it already issued still
  verify, and nothing new it signs ever can. Consumers do nothing.

- **Releases need a lab-run certificate.** `publish.yml` gains a read-only
  `lab-certificate` job that every publishing job needs: a tag is published only
  when the fancy-labs lab has certified that exact version and commit. Consumers
  do nothing; this changes how releases are cut, not what the package does.
- Rebranded the display name to Fancy Dev Kit (README and package description). Package names, the npm scope, URLs and the `fancy-ui` MCP id are unchanged.
- **Docs:** `AGENTS.md` is now the guide to using this package (install, its entries on the Fancy MCP catalog server, API essentials, traps), and it ships in the package. The contributor notes it held moved to `CONTRIBUTING.md`, and `CLAUDE.md` is now a symlink to it. The README points to the MCP server and to `AGENTS.md`. No code changed; nothing to do.
- CI: re-pin org third-party allowlist to 2614224

### Fixed

- **Installing from a git ref now works.** `dist/` is not committed, and npm
  builds a git dependency only through `prepare`, which this package did not
  have, so `npm install github:Particle-Academy/holy-sheet-js#<ref>` installed
  a package with no `dist/index.js` and every import failed with
  `ERR_MODULE_NOT_FOUND`. `prepare` now runs the build. Installs from npm were
  never affected; nothing to do.
- **Docs: an `.xlsm` is read; only an `.xltm` is refused.** The agent guide
  called an `.xlsm` a "macro-enabled template" that is "refused, never read".
  `read()` reads an `.xlsm` workbook's values and ignores its macros, as this
  changelog already said. The guide now also says that a text cell starting
  with `=` reads as text (only a cell with a formula is a formula) and that an
  error cell reads as its error string, e.g. `"#DIV/0!"`. Same text in all
  three engines; the guide's hash pin and `src/agent-guide.json` moved with it.
  No code changed; nothing to do.
- **Workbooks with absolute relationship targets (openpyxl, LibreOffice and
  others) now read; a missing part now raises instead of being skipped
  silently.** The reader built every worksheet path as `"xl/" + target`, so
  openpyxl's `Target="/xl/worksheets/sheet1.xml"` became
  `xl/xl/worksheets/sheet1.xml`, was not found, and `Agent.read()` returned
  ZERO sheets with no error. Every relationship target now resolves per OPC
  (ECMA-376 Part 2): against the directory of the part that owns the
  relationship, or package-absolute when it starts with `/`, with `.` and `..`
  normalised (`RelsParser.resolve`). That covers the workbook's sheets, each
  sheet's comments and drawings, and each drawing's charts. Also fixed on the
  way:
  - a sheet's rels part is found from its ACTUAL part name
    (`xl/worksheets/_rels/<name>.xml.rels`), not positionally as
    `sheet${i + 1}.xml.rels`, which handed each sheet another sheet's comments
    and charts whenever the tab order and the part names differed;
  - styles and shared strings are found through the workbook's relationships,
    falling back to `xl/styles.xml` / `xl/sharedStrings.xml` only when none is
    declared;
  - `TargetMode="External"` relationships (hyperlinks, linked files) are never
    read as parts (`RelsParser.isExternal`; `Rel` gains `TargetMode`).
- **Behaviour change: a relationship whose part is missing throws
  `MissingPartException`** (new, exported, carrying `part`, `source` and
  `relId`), as does a `<sheet>` whose `r:id` names no relationship. Before, the
  sheet, comments or chart was dropped silently. What to do: nothing for a
  well-formed file. If you read damaged packages on purpose, catch
  `MissingPartException`. A sheet left out by the `sheet` option is never
  opened, so its part is not required. The shared active-sheet cases for a
  missing sheet part moved from "fall back" to "throws". Mirrors PHP holy-sheet
  and Python, from the shared `tests/fixtures/rels-targets` fixtures.

## [2.14.2] - 2026-11-10

### Fixed

- **`Agent.lint` reads a formula with a leading `=` the way `Agent.write` does**
  (PHP holy-sheet 2.14.2). The writer always stripped it (`"=A2*2"` was written
  `<f>A2*2</f>`), but the linter parsed the raw text and reported `#NAME?`
  "Syntax error: unexpected '='", so an agent following lint, ops, reduce, lint
  wrote `"=A2*2"`, was told it was broken, and looped. The stripping now happens
  once, in `Cell` (`Cell.canonicalFormula()`), so every entry point sees the same
  text; `validate`, `validateAndRepair`, `reduce`, `diff` and `equivalent`
  already agreed and are pinned by tests. A lint issue's `formula` is now the
  canonical text (no leading `=`). Nothing to do as a consumer: a formula
  written either way writes the same bytes as before.
- `Agent.opSchema()` describes `set_cell.formula`: written without the leading
  `=`, a leading `=` accepted and stripped, byte-identical to PHP's. The agent
  guide says the same in its lint-and-fix section.
- Dev only: the ops parity suite lints a replayed `"=..."` formula in both
  engines (`scripts/php-diff.php` takes `"lint": true`) and requires both clean.

## [2.14.1] - 2026-11-10

### Changed

- **The agent guide (`Agent.guide()`) catches up with 2.10 to 2.14.** It was
  last touched at 2.9.0. New: building a large or formula-heavy workbook in
  passes, checking after each; fixing only the cells a lint issue names
  (`lint` -> ops checked against `opSchema()` -> `reduce`), with a worked
  example; `diff`, `equivalent` and `validateAndRepair`; data validation;
  border styles; reading with `sheet` and `limits`, `rows`, `convertTemplate`,
  and refusals that name the limit. Byte-identical to the PHP package's copy
  (new SHA-256 in all three repos). **What to do:** nothing; guide text only,
  a patch.
- Dev only: `tests/agent-guide-covers-the-api.test.ts` fails when a function on
  `Agent` is not named in the guide and not on its allowlist, where each entry
  carries its reason (`guide`, `version`). It failed on the 2.9.0 guide, which
  named none of 12.

## [2.14.0] - 2026-11-07

Owner decision, 2026-11-07: "all limitations need to be a config option so apps
can build to their use case." Every default stays where it was; an app can now
set every limit a read enforces. Mirrors PHP `particle-academy/holy-sheet`
2.14.0: same names, defaults, refusals and messages, pinned by the shared
`read-options/cases.json`.

### Added

- **Every limit is configurable.** `read(bytes, { limits })` and
  `describe(path, { limits })` now take the archive guard's five limits beside
  the four read limits: `maxArchiveBytes`, `maxEntries`, `maxPartBytes`,
  `maxExpandedBytes`, `maxCompressionRatio`, `maxRows`, `maxColumns`,
  `maxCells`, `maxSharedStrings` (type `AllReadLimits`). Until now only
  `unzipSync` accepted archive limits, so `read()` refused any sheet part over
  64 MiB (about 120,000 rows of 10 columns) whatever the app wanted.
  `DEFAULT_ARCHIVE_LIMITS` is now exported. `describe()` bounds the file by the
  read's `maxArchiveBytes`, not the default.
  **What to do:** nothing; every default is unchanged. To read a large export,
  raise the limits it needs; the README's "Large workbooks" section has the
  measured memory and time, and this port's hard ceiling.
- **A refusal over a limit says which one.** `ArchiveRefused` now carries
  `limit`, `max` and `actual` (null when the refusal is not about a limit), and
  an `archive_limit` message names them: `Source archive refused: archive_limit
  (maxPartBytes is 67,108,864; this file needs at least 275,497,997)`.

### Changed

- **The read limits are now counted BEFORE the part is parsed, not after.**
  The worksheet was parsed into a full node tree and counted afterwards, so
  with `maxPartBytes` raised, a 500,000-row upload grew to 6.0 GB before
  `maxCells` could refuse it. Rows, columns and cells are now counted by
  scanning the part's text (`scanXml`, no nodes), and the cell count refuses the
  moment the workbook passes `maxCells`; shared strings are counted the same
  way. Measured peak at refusal, 500,000 rows x 10 columns (a 275,497,997-byte
  sheet part):
  - at the **defaults**: refused by `maxPartBytes`, from the zip's central
    directory before anything is inflated, in 0.03 s at a **100 MiB** process
    peak (most of it Node itself);
  - with the part limits raised and `maxCells` at 1,000,000: refused by
    `maxCells` in 3.9 s at **601 MiB**, not 6.0 GB.
  **What to do:** nothing; reads that succeeded still succeed with the same
  result. The scan is a second pass over the text and measured 9 to 18% more
  time on a full read (5,000,000 cells: 38.6 s against 32.7 s).
- **A bad limit setting names itself**: `read_limits (maxRows must be a
  positive integer)`, `archive_limits (maxPartBytes must be a positive
  integer)`, `read_limits (unknown limit "maxBogus")`. The reasons are
  unchanged. **What to do:** nothing, unless you compare `message` exactly;
  compare `reason`.

### Fixed

- **A part too long for one JavaScript string is a typed refusal, not a bare
  `Error`.** V8 cannot hold a string over 536,870,888 characters, so this port
  cannot read a worksheet part past that at any limit. Measured: the
  1,000,000 x 10 workbook (a 553,315,173-byte sheet part) threw `Error: Cannot
  create a string longer than 0x1fffffe8 characters`. It is now
  `ArchiveRefused` (`archive_limit`, `limit` `maxPartBytes`, `max` 536,870,888),
  saying so, in 4.7 s at 1,183 MiB. At the measured 553 bytes per row of 10
  mixed columns, that ceiling falls at about 970,000 rows (derived from the
  part sizes, not bisected).
  **What to do:** nothing; catch `ArchiveRefused` as before. Read workbooks
  past it with the PHP or Python package.

## [2.13.0] - 2026-11-07

The port of PHP holy-sheet 2.13.0, approved in the change council as
CC-fancy-0012 and CC-fancy-0013 (owner, plus MOIC and Tynn, 2 of 2 each). The
same options, defaults, refusals and messages as PHP and Python, held to PHP's
own cases (`holy-sheet/tests/fixtures/read-options/cases.json`, run by
`tests/read-options.test.ts`).

### Added

- **Read one sheet by name: `Agent.read(bytes, { sheet: "Contacts" })`** (and
  `describe(path, { sheet })`, `HolySheet#read` / `#describe`). Only that sheet
  is parsed. Names match exactly. An unknown name throws the new
  `SheetNotFoundException` with `sheet`, `available` and a message listing every
  sheet. Works for `.ods` too.
  **What to do:** nothing; without `sheet` a read returns every sheet as before.
- **`Agent.rows(sheet, { formulas?, maxCells? })`: a read sheet as rows of
  values in column order.** A blank row in the middle is `[]`, so indexes are row
  numbers minus one; trailing blank rows are not padded. A formula gives its
  cached `computedValue` by default (null when none was cached); `formulas:
  "formula"` gives the formula with its `=`. A merged region's value is at its
  top-left only. The view refuses past `maxCells` positions (`ReadLimitExceeded`)
  before it pads anything.
  **What to do:** nothing; it is new.
- **Border styles beyond thin.** A border side is a bare colour (thin, byte for
  byte as before) or `{ style, color }`, `style` one of `thin`, `medium`,
  `thick`, `dashed`, `dotted`, `double` (thin when omitted), `color` `#RRGGBB`
  (black when omitted). `validate()` reports a bad side at its path; `read()`
  gives a thin side back as the bare colour and another style as the object.
  New `BorderInput` / `BorderStyle` types. Byte-identical to PHP (the
  `borderStyles` parity fixture). The shared JSON Schema gains a `Border`
  definition (new SHA-256 in all three repos).
  **What to do:** nothing. To use a style, give the side an object.
- **`Csv.toCsv(table, { escapeFormulas?, display? })`, a CSV writer.** This port
  had none. It writes one portable table as RFC 4180 CSV, byte for byte as PHP's
  `Exchange\Csv::toCsv()`, text and report, held to PHP call for call by
  `tests/csv-parity.test.ts` over the inputs in
  `holy-sheet/tests/fixtures/csv/tables.json`. Formula-injection escaping is on
  by default (a leading `=`, `+`, `-`, `@`, TAB or CR gets a `'`, reported
  `csv-escaped`); only host code should turn it off. Bad options throw the new
  `OptionsInvalid`. One deliberate difference: a table whose rows do not form a
  grid past the first bad row throws a `TypeError` here, where PHP reads past its
  layout with a warning and writes a garbled row.
  **What to do:** nothing; it is new. Use it rather than joining fields
  yourself, which is how formula injection gets in.
- **Read limits on rows, columns, cells and shared strings**, through
  `read(bytes, { limits })` / `describe(path, { limits })`, with
  `DEFAULT_READ_LIMITS` exported: `maxRows` 1,048,576 and `maxColumns` 16,384
  (Excel's own sheet limits, per sheet), `maxCells` 20,000,000 (the workbook)
  and `maxSharedStrings` 20,000,000. Each is checked before what it counts is
  built: a worksheet is counted from its parsed part before one cell exists, the
  shared-strings table before one string is rendered, an `.ods` repeat before it
  is expanded. A bad value or unknown key is `ArchiveRefused("read_limits")`.
  A refusal is the new `ReadLimitExceeded` (extends `ArchiveRefused`, reason
  `read_limit`) with `limit`, `max`, `actual` and a message for people:
  `Spreadsheet refused: a sheet has 1,200,000 rows, over the limit of 1,048,576
  rows (maxRows) by 151,424.` Why each default is what it is, and the
  measurements behind them (1,000,000 x 10 = 10,000,010 cells and 300,000 x 50
  = 15,000,050 cells, both admitted), are in PHP holy-sheet's 2.13.0 entry; this
  port measured 1,393 bytes per cell at peak RSS reading 1,100,010 cells in
  5.8 s.
  **Measured limits you will meet first.** Neither measured workbook can be read
  by this port today, with or without this release: the archive guard refuses
  their worksheet parts (553 MB and 865 MB) against `maxPartBytes` of 64 MiB, so
  10 mixed columns stop at about 120,000 rows. Past that, a part over about 512
  MiB cannot become a JavaScript string at all. This port's WRITER also cannot
  produce either workbook: `toBytes()` throws `RangeError: Invalid string
  length` building the 1,000,000 x 10 sheet (V8's string limit). Both are
  recorded here, not changed.
  **What to do:** nothing for an ordinary workbook. If you show refusals to
  people, catch `ReadLimitExceeded` (or keep catching `ArchiveRefused`) and show
  its message.

### Security

- **One `<col>` element could exhaust a read.** The column-width reader expanded
  `<col min="1" max="...">` one column at a time, so a 1.5 KB file with
  `max="2000000000"` drove two billion iterations. The default `maxColumns` now
  refuses it before the loop, and an `.ods` cell repeated across rows and
  columns is bounded by `maxCells`.
  **What to do:** upgrade if you read uploaded files.

## [2.12.0] - 2026-11-07

### Added

- **Data validation: dropdowns and bounds**, mirroring PHP holy-sheet 2.12.0. A
  sheet's `dataValidations` list (`{range, type, ...}`) and a column's
  `validation` (covering that column's data rows) write Excel data validation:
  `type: "list"` is a dropdown whose choices come inline from `values` or from
  cells through `source` (on this sheet or another); `whole`, `decimal`, `date`
  and `textLength` bound the entry with `operator` (`between`, `notBetween`,
  `equal`, `notEqual`, `greaterThan`, `lessThan`, `greaterThanOrEqual`,
  `lessThanOrEqual`) and `min` / `max` or `value`. `allowBlank`,
  `showDropdown`, an input `prompt` and an `error` alert (`stop`, `warning` or
  `information`) are optional. `validate()` reports a bad rule at its path in
  PHP's wording, including an inline list over Excel's 255-character limit
  (counted in characters, not UTF-16 units); `validateAndRepair()` fixes only
  the case of a type, operator or error style. The worksheet part is
  byte-identical to PHP's (new `dataValidations` parity fixture). The reader
  does not return validations yet.
  **What to do:** nothing unless you want dropdowns. Workbooks without
  validations are written byte for byte as before. To add one, see the README's
  "Data validation" section; a template's dropdown usually belongs in
  `dataValidations` with a range past the sample rows, like `"B2:B500"`.

## [2.11.5] - 2026-11-07

Mirrors `particle-academy/holy-sheet` 2.11.5.

### Security

- **A `DOCTYPE` in any XML part now refuses the file, instead of reading as an
  empty part.** 2.11.4 took nothing from such a part but read it as absent, so
  a worksheet carrying one came back as an EMPTY sheet, which a caller cannot
  tell from a sheet that holds nothing. `read()` and `describe()` of a file with
  a `DOCTYPE` in any part now throw `UnsupportedFormatException`, as one in
  `[Content_Types].xml` already did. A missing part is still just absent, and a
  part that is merely malformed, or in an encoding this port cannot decode, is
  handled exactly as before.
  **What to do:** nothing for real spreadsheets, which carry no `DOCTYPE`. If you
  read files you did not write and catch errors around a read, you already
  handle this; if you relied on such a file reading with empty sheets, it is now
  refused.

### Fixed

- **Workbooks in the 1904 date system read every date four years early.** The
  reader ignored `<workbookPr date1904="1"/>` and counted every serial from
  1899-12-30, so a date in such a file (older Mac Excel saves) came back 1462
  days too early. It now uses the 1904-01-01 epoch for that workbook.
  **What to do:** nothing. Dates in 1904-system files now read correctly; files
  in the default 1900 system read exactly as before. Writing one back produces
  the same dates in the 1900 system.
- **A rich inline string read as `null`.** A cell holding
  `<is><r><t>..</t></r></is>` lost its text. Its runs are now joined, exactly as
  a rich shared string's already were.
  **What to do:** nothing. Those cells now have their text.
- **BEHAVIOUR CHANGE: the cached value of a date-formatted formula is now an ISO
  string.** `computedValue` came back as the raw serial (`46334`) while the
  cell's own `value` was converted, so a date formula read as a number nobody
  wrote. It is now converted like `value`: `"2026-11-08"` for a date format,
  `"2026-11-08T06:00:00Z"` for a datetime one, in both xlsx and ods. Writing
  that output back turns it into the serial again, so `read()` output
  round-trips through `toBytes()`.
  **What to do:** if your code reads `computedValue` of a date-formatted formula
  as a number, read it as an ISO date string instead (parse it, or check
  `typeof v === "string"` first if you must handle both). Formulas that are not
  date-formatted are unchanged.
- **A column's `format` code was ignored.** The schema has documented
  `columns[].format`, a custom Excel number-format string that overrides the
  type-derived format, but the normalizer never read it. It is now written as a
  custom number format and applied to every cell in the column, including the
  totals row; the column `type` still decides the value (a `date` column's
  strings still become dates). A cell that sets its own `displayFormat` still
  wins. `validate()` now reports a `format` that cannot be written (not a
  string, empty, or longer than 255 bytes) at `sheets[i].columns[j].format`,
  with PHP's wording. Byte parity with PHP is pinned by a new `columnFormats`
  parity fixture.
  **What to do:** nothing, unless you set `format` on a column and relied on it
  having no effect. Remove it to keep the type-derived format.

## [2.11.4] - 2026-11-04

### Security

- **The reader now refuses a `DOCTYPE` in every XML part of an xlsx or ods**, as
  PHP and Python do. This parser never expanded entities, and no file contents
  were reachable. But it read past a `DOCTYPE`, could take the wrong content from
  a crafted one, and so could return a different result from the other engines
  for the same file.
  **What to do:** upgrade if you read files you did not write. No code changes.
  Real spreadsheets carry no `DOCTYPE`, so they read as before. A refused
  `xl/workbook.xml` or ods `content.xml` throws, and any other part is read as
  absent, as a malformed part always was.
- **A package whose `[Content_Types].xml` carries a `DOCTYPE` is now refused.**
  It was treated as declaring nothing in some encodings and read normally in
  others. Reading or converting one now throws `UnsupportedFormatException`.
  **What to do:** nothing, unless you catch `OfficeTemplateRefused` alone around
  a read.

### Fixed

- **Parts in another encoding now read.** UTF-16, and whatever else a part
  declares that the platform can decode, were decoded as UTF-8, so such a sheet
  came back empty. PHP has always read them. A part declaring an encoding that
  cannot be decoded reads as absent, and PHP can decode some of those, so such a
  file reads there and not here.
- **Text that only looks like a `DOCTYPE` no longer loses a chart.** A chart title
  whose CDATA holds an HTML page dropped the whole chart. It now reads.

## [2.11.3] - 2026-10-28

### Fixed

- **Data loss in Google Sheets for sheets wider than 26 columns.** Cells within
  a row were written in string order of the column letter (`A, AA, AB, ..., B,
  C`) instead of the ascending column order OOXML requires. Google Sheets drops
  every cell in such a row after the first out-of-order one, silently: a row
  written `A1, AA1..AE1, B1..Z1` came back from a Sheets import/export holding
  only `A1`. Cells are now written `A..Z, AA, AB, ...`, byte-identical to PHP
  holy-sheet. LibreOffice 26.2 read both orders without loss; Excel was not
  measured. Sheets of 26 columns or fewer were never affected, and their bytes
  do not change.
  **What to do:** regenerate any file wider than 26 columns that was written by
  an earlier version and may be opened in Google Sheets. Nothing else changes:
  no API, schema or reader behaviour moved.

## [2.11.2] - 2026-10-28

### Fixed

`Agent.lint()` now follows Excel's formula semantics in the places below,
ported from PHP holy-sheet 2.11.1 (plus lazy `IF`, which all three linters
gain together). What you will notice: **fewer false `#NAME?` and `#DIV/0!`
reports** on formulas Excel accepts, and **some new true positives** on
formulas Excel rejects or errors on that the linter used to pass. `lint()`'s
signature and the issue shape `{sheet, address, formula, error, hint}` are
unchanged. Nothing to do unless you assert on the exact set of issues a formula
produces. Error labels and hint texts are byte-identical to PHP and Python.

- **`IF` evaluates only the branch it takes.** `=IF(A2=0,0,1/A2)` with A2 = 0
  used to lint as `#DIV/0!`; it now lints clean, as does any error in the
  untaken branch. That branch is still parsed, so a syntax error or an unknown
  function there is still `#NAME?`. An error in the condition still propagates,
  after the whole `IF` has been parsed. `IFERROR` is not in the linter's
  vocabulary and is still `#NAME?`.
- **`%` is postfix percent.** `=50%` is 0.5 and `=A1%` is A1/100; these used to
  lint as `#NAME?`. A binary `%` such as `=10%2`, which the linter used to
  evaluate as `10/100*2`, is now reported, because Excel rejects it.
- **`^` binds tighter than `*` and `/`.** `=2*3^2` is 18, not 36. It stays
  left-associative (`=2^3^2` is 64) and below negation (`=-2^2` is 4), as in
  Excel.
- **A doubled quote inside text is one quote.** `="a""b"` is the three
  characters `a"b`; it used to lint as `#NAME?`. A text literal that never
  closes (`="abc`) is now reported instead of passing.
- **IF reads its condition as Excel does.** Text is TRUE or FALSE only when it
  spells one of them, in any case: `"false"` used to count as TRUE. Any other
  text, `""` included, is now `#VALUE!` (a new true positive; it used to pass).
  An error in the condition now propagates instead of picking a branch.
- **Comparisons follow Excel's type order.** Numeric text is text, and Excel
  sorts text above every number: `="5">9` is TRUE and `="10"=10` is FALSE (both
  used to compare as numbers). Text compares without regard to case
  (`="a"="A"` is TRUE), logicals sort above text, and a blank cell equals 0,
  `""` and FALSE. An error on either side now propagates instead of being
  compared as text. Text is ordered by code point, as PHP and Python order it.
- **A `#NAME?` hint says which kind it is.** The label is still `#NAME?`, but
  every cause used to get one hint, "references an unknown function or has a
  syntax error". A malformed formula now gets `Syntax error: <what and
  where>...`; an unknown function gets `Unknown function VLOOKUP. ...`; a
  `#NAME?` inherited from another cell names that cell; and an exception inside
  the linter itself says it is a linter defect. Match on the hint's prefix if
  you need to tell them apart.
- **An unknown function is `#NAME?` wherever it sits.** `=IF(FALSE, FOO(1), 1)`
  used to pass, because the error was a value that IF discarded. Excel resolves
  names first, so it is `#NAME?` there and now here (a new true positive).
- **`ROUND` rounds the decimal value, half away from zero.** `=ROUND(1.005,2)`
  was 1, `=ROUND(0.285,2)` 0.28 and `=ROUND(8.325,2)` 8.32, because the digits
  were shifted in binary, where 1.005 is 1.00499999.... They are now 1.01, 0.29
  and 8.33, as in Excel, PHP and Python.
- **The tokenizer uses PHP's ASCII character classes.** A no-break space, or a
  letter such as `é` outside a text literal, is now a syntax error, as it is in
  PHP; the no-break space used to be skipped as whitespace.

## [2.11.1] - 2026-10-27

### Fixed

- **An explicit `{value: <string>}` cell is now written as a string, exactly
  as given**, matching PHP holy-sheet and holy-sheet-py. Numeric-string
  coercion used to run on the object form too, so `{value: "+1"}` was written
  as the number 1, `{value: "007"}` as 7 and `{value: "1e5"}` as 100000: a
  phone prefix, zip code or part number lost its characters with no error.
  This applies in `rows` and in the sparse `cells` map, under any column type
  or number format, and to a `set_cell` op's `value`. Unchanged: a BARE string
  in a row or a `cells` entry is still coerced (`"+1"` is still 1) and a bare
  `"=..."` is still a formula; an object value that is already a number is
  still a number; and a string under a `date` / `datetime` display format is
  still converted to a date serial. `read()` returns such a cell as the same
  string.
  **What a consumer must do:** if you relied on `{value: "100"}` becoming a
  number, pass the number (`{value: 100}`) or the bare string (`"100"`).
  Otherwise nothing.

## [2.11.0] - 2026-10-27

### Added

- **Excel `.xltx` templates read, and `.ots` templates marked.** `read()` /
  `describe()` read an `.xltx` exactly as its `.xlsx` twin and add
  `sourceKind: "template"`; an `.ots` (already read, unmarked) now says so too.
  `Workbook` gains a trailing optional `sourceKind` (default `"document"`).
  Document reads are unchanged and carry no `sourceKind` key, so nothing to do
  unless you want to tell the two apart. Mirrors PHP holy-sheet.
- **`Agent.convertTemplate(bytes, to?)`** (also on `HolySheet`) and the new
  `holy-sheet` bin, `npx holy-sheet template:convert <in> <out>
  [--to=document|template] [--force]`, turn a template into its workbook twin
  and back. Only the declaration is rewritten: the workbook part's content-type
  value (OOXML), or the `mimetype` entry plus the manifest root's `media-type`
  (ODF 1.3 Part 2 section 3.3 requires them to agree). Every other zip member is
  copied as its original record, byte for byte; `mimetype` stays first and
  stored. The bin is Node-only and never imported by the isomorphic index.
- `OfficeTemplateRefused` with a constant `reason`.

### Changed

- **A macro-enabled template (`.xltm`) is now refused** with
  `OfficeTemplateRefused("macro_enabled")`; it used to be read as a workbook with
  its VBA silently ignored. So is an `.xltx` carrying a `vbaProject.bin`. An
  `.xlsm` still reads as before but is never converted.
- A package that declares a template of another family is refused with
  `family_mismatch` instead of being read as whatever its parts looked like.

## [2.10.2] - 2026-10-26

### Security

- Route XLSX/ODS and public `unzipSync` reads through bounded ZIP validation:
  coherent local/central records, safe unique member names, CRC and exact sizes,
  archive/part/total/ratio limits and bounded DEFLATE output. Reject truncated or
  invalid codes and back-references with typed `ArchiveRefused`; Node file input
  is bounded before allocation. Defaults: 64 MiB archive/part, 256 MiB expanded,
  16,384 entries and 1000:1 ratio. `unzipSync(bytes, limits)` supports lower host
  ceilings. Existing valid payload bytes and spreadsheet projections are retained.

- Update Vitest to 4.1.12 for security fixes; dev toolchain only, nothing to do.

- **Dev toolchain only — no runtime change, nothing for consumers to do.** The
  lockfile now resolves `vite` 8.3.5 (was 8.2.2), whose bundled
  `launch-editor` fixes GHSA-587h-7wmj-h5pm (HIGH, `fs.existsSync()` check
  bypassable on Windows), GHSA-698v-4r3x-3vcv (`escapeCmdArgs()` omits `%`
  escaping on Windows) and GHSA-r825-w8mm-5pxw (editor CLI flag
  misinterpretation). `vite` is only reached through the test/dev toolchain
  and the published package does not ship our lockfile, so the exposure was
  this repo's own dev server.

## [2.10.1] — 2026-10-19

### Fixed

- **A bar or column chart's value axis starts at zero** when every plotted value
  is zero or more. Left to the renderer, an axis over values like 90-97 started
  near 88, so a three-point gap read as a collapse; reviewers gated an
  agent-built deck for exactly that. A chart with a negative value, and a line
  chart, keep the renderer's own scaling. **What to do: nothing**; bar charts
  you already write now carry `<c:min val="0"/>` on the value axis.

## [2.10.0] — 2026-10-19

### Added

- **An agent guide ships with the package: `agent-guide/professional-workbooks.md`, and
  `Agent.guide()` returns it.** What makes a workbook professional and the schema
  idioms that produce it, distilled from rubric-judged agent builds in the
  Fancy document lab: every rule in it moved a measured score. Give it to a
  model together with the JSON schema; it works with any agent loop. The same
  bytes ship in the PHP, Node and Python packages (a test in each pins the
  hash). **Nothing to do**; nothing else changed.

## [2.9.0] — 2026-10-19

### Added

- **`print.fitToPage`: one page wide AND tall.** `fitToWidth` scales a sheet
  to one page wide and lets it run as many pages tall as it needs, so the page
  break fell through the chart below a board summary in three of four
  agent-built workbooks reviewed. `fitToPage: true` scales the whole sheet,
  table, notes and chart, onto one sheet of paper.
- **`charts[].series[].points`: colour single points.** `[{"index": 2,
  "color": "#C2410C"}]` colours the one bar, slice or line marker the chart is
  about (index 0-based within `values`). Reviewers marked down every comparison
  chart whose bars were all one colour, because it did not say which bar
  mattered. Written as DrawingML data points, read back by `describe()` /
  `read()`, validated with a hint per point, and published in the schema.
- **Nothing to do**: a workbook that uses neither is byte-identical to before.

## [2.8.0] — 2026-10-19

### Added

- **`charts`: native Excel charts over cell ranges.** A sheet takes
  `charts: [{type, title?, categories?, series: [{name?, values, color?}],
  position?: {from, to}, dataLabels?, legend?, format?}]`. `type` is `column`,
  `bar` (horizontal, for long labels), `line` or `pie`. Ranges are A1 ranges on
  the chart's own sheet (`"B5:B7"`) or another (`"'Q3 Revenue'!B5:B7"`).
  `position` anchors the chart between two cells and defaults to beside the
  data. `format` is an Excel number format for the axis and labels (`"$#,##0"`).
  Agent-built workbooks reviewed for a board were marked down for having no
  chart where the point was comparison, and there was no way to make one.
- These are real charts, not pictures: edit a figure and the chart follows. The
  values are cached too, so a viewer that does not recalculate still draws them.
  Styling is quiet on purpose (grey 9pt axis text, light gridlines, no tick
  marks, a bold 12pt title) so a chart reads as part of the sheet.
- Read back by `describe()` / `read()` in the same shape, validated with a hint
  per field, and published in the schema. Byte-identical across the PHP, Node
  and Python engines.
- **Nothing to do**: a workbook without `charts` is byte-identical to before. A
  sheet with comments keeps their relationship ids; the drawing takes the next.

## [2.7.0] — 2026-10-19

### Added

- **`print`** (`orientation`, `fitToWidth`, `footer` with `{page}` / `{pages}`)
  and **`rowHeights`** (pixels by 1-based row number). Read back, validated and
  published in the schema. **Nothing to do**: a workbook without them is
  byte-identical. Same as `particle-academy/holy-sheet` 2.6.0 and
  `fancy-holy-sheet` 0.6.0; parity holds (`printSetup` fixture).

## [2.6.0] — 2026-10-11

### Fixed

- **A cell value that cannot be represented is REFUSED and names the cell,
  instead of being silently stringified. In this runtime the old behaviour wrote
  `"x"` for the cell `["x"]` — the corruption looked correct.** Mirrors the PHP
  reference fix in `particle-academy/holy-sheet` 2.5.0 ([holy-sheet#9], reported
  from MOIC production); tracked here as [#2].

  `coerceValue()` ended with "not a primitive, so it must be safe to stringify":

  ```ts
  if (typeof v !== "string" && typeof v !== "number" && typeof v !== "boolean") {
    return String(v);   // an ARRAY reaches this line
  }
  ```

  An array gets there whenever a plain `rows` form is nested one level too
  deep — `rows: [[["x"]]]` instead of `rows: [["x"]]`. No object-cell syntax is
  needed, which is exactly the shape an AI-generated edit produces.

  **Why this port's version was worse than PHP's.** `Array.prototype.toString`
  joins, so a one-level nesting produced *exactly what the author meant*:

  | cell | before | PHP before its fix |
  |---|---|---|
  | `["x"]` | `"x"` | `"Array"` |
  | `["x","y"]` | `"x,y"` | `"Array"` |

  PHP wrote visible garbage, which someone files a bug about. This wrote a
  workbook that was silently, undetectably correct-looking — and for a
  two-element row it merged two cells into one with the data intact enough to
  look deliberate. A wrong answer that looks right is the expensive kind.

  The guard now accepts an object that defines its own `toString` (PHP's
  `Stringable`) and refuses everything else, with **two exclusions that are both
  load-bearing**: a function, because `Function.prototype.toString` returns the
  function's SOURCE TEXT — the old code wrote a code listing into the cell — and
  an array, because `Array.prototype.toString` is *also* "its own", so "has a
  custom toString" is true of the one value that must never pass. A symbol is
  refused too, where it previously wrote `"Symbol(x)"`.

  The refusal is a `SchemaException` whose structured error names the cell as
  `Sheet!A1`, with a hint explaining the nesting mistake. That differs from the
  `sheets[0].rows[1]` schema path used elsewhere, deliberately: this fault is
  always one cell, and the A1 location is what an operator can act on.

- **A `Date`, or any object with a `toString`, in a plain `rows` row no longer
  writes an EMPTY CELL.** Found while fixing the above, and it is the more
  ordinary bug of the two.

  The cell-spec dispatcher tested `isPlainObject(value)` — `typeof === "object"
  && !null && !Array.isArray` — which is true for **every** non-array object. So
  a `Date`, a class instance and a `Map` were all read as the `{value, format}`
  cell-spec form, `value.value` was `undefined`, and the cell came out blank: no
  error, no validation failure, just a hole where the date should be. PHP's
  equivalent guard is `is_array && !array_is_list`, and a PHP
  `DateTimeInterface` is an object rather than an array, so it fell straight
  through to the date branch and wrote the serial. **The pair's contract is
  "same bytes either backend", and the byte-parity suite never saw this because
  its fixtures carry ISO date *strings* rather than `Date` objects.**

  The dispatcher now claims only a plain object literal — which is also what
  `JSON.parse` produces for every schema arriving as JSON — and anything with
  its own prototype is treated as a value.

- **`validate()` no longer passes a schema that `normalize()` will throw on.**
  The same input returned **zero** validation errors, so `Agent.validate()` told
  a caller the workbook was fine and the write then failed — moving the failure
  to where it is hardest to attribute, in the exact validate-then-write order an
  agent uses. `Validator` now reports `sheets[0].rows[0][0]` for an array cell.

  The check is `Array.isArray`, **not** "is an object": the object cell form
  `{value, format}` has always been legal, and rejecting any object would have
  traded this bug for a far worse one — every formatted cell in every workbook.
  There is a test holding that line.

  **What you must do:** nothing, if your cells were already scalars, dates or
  cell objects. If any schema you build can nest a row one level too deep, you
  now get a `SchemaException` naming the cell where you previously got a
  workbook with the joined value in it — read `getErrors()[0].path` for the
  address. Released as a MINOR rather than a patch because that throw is
  observable to a caller whose input the validator previously accepted.

- **`CHANGELOG.md` is now in the published tarball.** `files` did not whitelist it, so npm never shipped it: a consumer who followed a link to the changelog — from the README, from npm, or from an upgrade guide — found nothing. Nothing for you to do; the file simply arrives from this release on.
- Dropped `docs` from `files`: it was declared and never existed, so the package claimed to ship it and did not.

### Security

- `source-map-js` is pinned forward to `^1.2.2` via `overrides`. Versions up to
  1.2.1 allow an event-loop denial of service through indexed source-map section
  offsets, and it arrives here transitively through the build toolchain.
  **Nothing for a consumer to do, and no runtime change**: an npm package does
  not ship a lockfile, so this governs builds OF this repo, not anything
  installed FROM it. Recorded rather than left silent because the override it
  sits beside — `shell-quote` `^1.9.0`, added for an earlier advisory — was
  carried with no note of why, and had drifted back inside the vulnerable range
  before anyone looked.

[#2]: https://github.com/Particle-Academy/holy-sheet-js/issues/2
[holy-sheet#9]: https://github.com/Particle-Academy/holy-sheet/issues/9

## [2.5.0] — 2026-10-02

### Fixed

- **A column's own `width` is honoured. It was documented and silently ignored.**

  `skills/holy-sheet.schema.json` — the tool definition handed to an LLM, shared
  byte-identically with the PHP and Python ports under a checksum test —
  describes `columns[].width` as *"Column width in pixels. Same as columnWidths
  but per-column."* Only the sheet-level `columnWidths` map was ever read, so a
  width written the way the schema documents it emitted **no `<cols>` element at
  all**: no exception, no validation error, and nothing from `validateAndRepair`.
  Silent at every layer.

  Reported against the PHP package as **holy-sheet#8** by the MOIC team, whose
  owner's complaint was "can't style spreadsheets at all". Measured, that was
  mostly this: the theme, the header fill, the banded rows and the currency
  formats all landed, but a real account name truncated and a correctly-formatted
  currency rendered as `#####` — which is what a reader actually sees. Fixed in
  PHP 2.4.0; this is the matching twin.

  **Precedence, identical to PHP: the sheet-level `columnWidths` map is applied
  LAST and wins.** It is the mechanism that already worked, so a consumer who
  moved to it to route around this bug must not then find a leftover `width`
  quietly overriding them. The two sources merge rather than replace, and `<col>`
  elements are emitted in ascending column order — merging two sources means
  insertion order is no longer column order.

  A `width` now goes through the same `ColumnWidths` rule the map already obeyed,
  so `"abc"` or `-5` is rejected rather than written, and **`validate()` reports
  it at `sheets[0].columns[0].width`**. That part matters as much as the fix: the
  original defect's real cost was that an agent composes against the schema doc,
  gets no error, and never learns the field was dropped.

  **What you must do: nothing, and do not migrate off `columnWidths`.** If you
  set `width` and saw no effect, it now works. If you moved to `columnWidths`, it
  still wins. Output bytes change for anyone who had `width` set — which is why
  this is a minor rather than a patch.

## [2.4.3] — 2026-09-14

### Fixed

- **A `columnWidths` key that is not a column index wrote a `NaN` column.** The
  normalizer read keys with `parseInt`, so `{"abc": 999}` became a width for
  column `NaN` in the written file. PHP overwrote column A with it and Python
  raised; all three follow one rule now, mirroring PHP holy-sheet 2.3.4
  (`src/schema/column-widths.ts`):
  - a **key** is a 0-based column index from 0 to 16383, as a string of digits;
  - a **width** is a non-negative finite number, or a string of digits (`"80.5"`).
  - `validate()` reports each other entry by path (`sheets[0].columnWidths.abc`),
    so `write()` and `toBytes()` refuse it.
  - `validateAndRepair()` turns a one- or two-letter key into its index (`"B"` is
    1) and drops an entry it cannot repair, and lists both.
  - The normalizer skips such an entry.

  **What you must do:** nothing, unless a schema carried a width keyed by a letter
  or by junk. `write()` now refuses it; run it through `validateAndRepair()`, or
  key widths by index.

## [2.4.2] — 2026-09-14

### Fixed

Six defects in the op code, mirroring `particle-academy/holy-sheet` 2.3.2 (five,
found by the Python port) and 2.3.3 (one), which are the reference. Each has a
test ported from PHP's `SheetOpsTest.php`, and each fails against 2.4.1 except
the second, which this port never had.

- **`Agent.opSchema()` rejected a `set_column_widths` op carrying a list.** 2.4.1
  allowed only an empty array, but PHP encodes widths keyed 0..n-1 as a list
  (`[120, 80, 140]`), and a schema read from PHP's JSON carries that list through
  this port's `diff()` into its op. `columnWidths` is now an object or an array
  of non-negative numbers, a list indexed by position. The schema matches PHP
  2.3.2's byte for byte, description included.
- **A `type` that is not an op type is skipped before anything else.** PHP's
  loose `switch` let `type: true` remove a sheet. This port's `switch` was
  always strict, so it never had that defect; `reduce()` now checks the type
  against `SheetOpSchema.TYPES` first, as PHP does.
- **A padded address wrote a key of its own.** `set_cell` stored `" a1 "` under
  `" A1 "`, and `clear_cell` could not reach A1 with it. Both now trim with PHP's
  `trim()` set (space, tab, LF, CR, NUL, vertical tab; not NBSP) before
  upper-casing.
- **A column-width key that is not a column index was read as column A** by
  `insert_columns` and `delete_columns` (`"abc"` became column 0), and could
  overwrite column A's width. It is dropped. A digit string (`"007"`) and a
  negative integer key are still indexes, as they are in PHP.
- **Two values JSON cannot hold compared as the same.** `SheetDiff.same()`, and
  so `diff()`, wrote `NaN`, `Infinity`, functions and symbols as `null`, so a
  cell going from `NaN` to `Infinity` recorded no change. It now throws a
  `TypeError` for a non-finite number, a lone UTF-16 surrogate in a string or a
  key (a JS string cannot hold invalid UTF-8, and this is its equivalent), a
  function or a symbol. Nesting deeper than PHP's `json_encode` depth of 4096
  throws too, at the same level PHP does (every object and array counts, an
  empty one included). The comparison is now a loop: the recursion it replaces
  overflowed the call stack near that depth, at a level that varied from run to
  run.
- **An op with a position or count that is not a number moved or unfroze
  things** (PHP 2.3.3). `add_sheet.index`, `move_sheet.toIndex`,
  `set_frozen.rows`/`cols` and the row and column ops' `at`/`count` were cast as
  PHP's `(int)` does, so `toIndex: "last"` moved a sheet to the front,
  `index: "end"` inserted one there, and `rows: "one"` unfroze the panes. A
  present value that is not an integer or a string of digits, `null` included,
  now skips the op; absent keys keep their defaults (`add_sheet` appends,
  `move_sheet` stays, `set_frozen` uses 0). As in PHP, the check covers every op
  that reaches a sheet, so a junk `count` on a `set_cell` skips it too. One
  divergence cannot be removed: `JSON.parse` gives `2` for `2.0`, so a position
  written `2.0` applies here, where PHP decodes a float and skips the op.

`tests/sheet-ops-parity.test.ts` gains PHP-checked reduce cases for each fix,
diff cases for a list of widths, a padded cell key and a width key that is not
an index, and `SheetDiff.same` at 4095 to 4097 levels, which the PHP helper
builds itself so the nesting never crosses JSON.

**What you must do:** nothing, unless you relied on one of the above. `diff()`
output changes only for a schema holding a padded cell key or a width key that
is not an index, where it matches PHP 2.3.3's, and `diff()` now throws on a
schema holding a value JSON cannot, which JSON input never does.

## [2.4.1] — 2026-09-14

### Fixed

- **`Agent.opSchema()` accepts a `set_column_widths` op with an empty array**, as
  PHP 2.3.1 now declares. PHP's diff emits `columnWidths: []` when every width is
  removed (its JSON for an empty map), which the schema rejected; an op stream
  written by the PHP package failed validation here. `columnWidths` may be an
  object or an empty array. The parity suite compares the schema with PHP's
  byte for byte, so the two stay one schema.

  **What you must do:** nothing.

## [2.4.0] — 2026-09-14

### Added

- **`Agent.diff()`, `Agent.reduce()`, `Agent.opSchema()` and `Agent.equivalent()`:
  a workbook's versions stored as ops** (holy-sheet [#7](https://github.com/Particle-Academy/holy-sheet/issues/7)).
  Ported from `particle-academy/holy-sheet` 2.3.0, which is the reference: the
  same algorithm, so the same two schemas give the same ops in the same order
  in both runtimes, and an op history written by one replays in the other.
  Hashing xlsx bytes cannot keep a one-cell edit small, because a zip changes
  nearly every byte, so a version history had to store a whole file per edit.
  `diff(newer, older)` is the op list that restores `older` from `newer`.
  - `reduce(a, diff(a, b))` equals `b`, key order aside. The ops are verified
    by replaying them: a sheet the granular ops cannot reproduce is replaced
    whole, and so, as a last resort, is the workbook.
  - One changed cell is one `set_cell`. Rows and columns are aligned by content
    first, so an inserted row is one `insert_rows` plus its cells rather than
    every cell below it rewritten.
  - Schemas that write the same workbook diff to `[]`, so a save without a change
    records nothing. A columns/rows sheet and the cells it becomes are the same,
    and so is the creation time the writer stamps on a schema that names none.
  - `set_cell`, `set_range` and `set_workbook` are fancy-sheets' `SheetOp` shapes
    and behave as its reducer does (a `set_cell` without a formula clears it and
    keeps the format). The rest are holy-sheet's: `clear_cell`,
    `insert_rows`/`delete_rows`, `insert_columns`/`delete_columns`,
    `add_sheet`/`remove_sheet`/`rename_sheet`/`move_sheet`/`replace_sheet`,
    `set_merged_regions`, `set_column_widths`, `set_frozen` and `set_meta`.
  - Row and column ops move cells, merged regions and column widths. They do not
    rewrite formula text; a formula that changes with an insert is its own
    `set_cell`.
- **`SheetOp`**, a discriminated union on `type` (and one interface per op),
  plus **`SheetDiff`**, **`SheetReducer`** and **`SheetOpSchema`**, exported
  beside the other building blocks.

`tests/sheet-ops-parity.test.ts` runs the PHP package's `Agent::diff` and
`Agent::reduce` on every case and requires the same ops, field for field and in
order: each edit PHP's own suite pins, both ways; seeded random cell edits;
seeded row and column inserts and deletes; moved rows and raw alignments, where
the delete-first tie-break decides the result; and the op JSON Schema, byte for
byte. Two differences cannot be removed, because JS values do not carry the
distinction:

- PHP counts `1` and `1.0` as different values, so its diff rewrites a `1` as
  `1.0` with a `set_cell` where this one records nothing.
- An emptied column-width map is emitted as `{}`, where PHP's JSON writes its
  empty array as `[]`. Both reducers read either as empty.

**What you must do:** nothing. This only adds methods.

## [2.3.1] — 2026-09-14

### Fixed

- **`Agent.lint()` accepts quoted sheet names** (holy-sheet [#6](https://github.com/Particle-Academy/holy-sheet/issues/6)).
  `=SUM('My Earnings Projection'!A2:A3)` linted as `#NAME?` because the
  tokenizer had no case for `'`, so any cross-sheet formula pointing at a sheet
  whose name contains a space failed. Excel's doubled-quote escape works too:
  `'Q3 ''Final'''!B2` is the sheet `Q3 'Final'`.
- **A reference to a sheet that does not exist is `#REF!`**, quoted or not, and
  the hint names the sheet and lists the ones that exist. It used to lint clean,
  because the missing sheet's cells read as blanks.
- **Sheet names match case-insensitively**, as in Excel.

The same fix as `particle-academy/holy-sheet` 2.2.1, with the hint text
identical in all three runtimes and pinned by a test in each.

**What you must do:** nothing, unless you relied on a formula that names a
missing sheet linting clean. It now reports `#REF!`.

## [2.3.0] — 2026-09-13

### Added

- **`Agent.read()` and `Agent.describe()` read OpenDocument spreadsheets
  (`.ods`) into the same schema as `.xlsx`.** Ported from
  `particle-academy/holy-sheet`'s new reader, which has the full list of what
  maps (values, formulas translated to A1, repeats, merges, comments, styles,
  data styles, metadata) and what does not (frozen panes, column widths,
  fonts, function-name translation). The format is sniffed from the bytes, so
  the caller's branch on the file type can go.

  Diffed against the PHP reader on the PHP repo's own fixtures, key order
  included, in `tests/ods-reader-parity.test.ts`: a LibreOffice-converted
  workbook, a hand-written native file, and a hand-built package of what
  LibreOffice rewrites on save. `tests/ported-php/OdsReaderTest.test.ts` ports
  the PHP assertions. Both load the fixtures from the PHP checkout
  (`HOLY_SHEET_PHP_SRC`, or the sibling directory), as the parity suites
  already did.

- **`UnsupportedFormatException`**, exported, thrown for bytes that are
  neither format, with the declared `mimetype` when there is one.
- **`OdsReader`** and **`FormatSniffer`**, exported beside `XlsxReader`, and
  `XlsxReader.readFiles()` for an already-unzipped package.
- **`parseXml(src, { namespaces: true })`** resolves namespaces and keeps mixed
  content in order. OpenDocument needs both; without the option the parser
  behaves exactly as before.

### Changed

- **Unreadable bytes now throw `UnsupportedFormatException` instead of a bare
  `Error`.** It extends `Error`, so **an existing `catch` keeps working: do
  nothing.** The message for bytes that are not a zip still says "not a zip
  archive"; only code matching the rest of the old text (`(no EOCD record)`,
  `missing xl/workbook.xml`) sees different wording.

### Fixed

- **The tool schema announced its own shipped features as unreleased.**
  `src/holy-sheet.schema.json` is a byte-identical copy of the PHP twin's, and
  carried the same defect: every formatting field described in the future tense
  ("Lands in 0.3.", "Lands in 0.5.") under a heading declaring a v0.2.0 that
  could not style anything, while the package shipped at 2.x with all of it
  working.

  Updated in lockstep with `particle-academy/holy-sheet`; both checksum pins
  moved together. See that package's entry for the measurement.

- **An empty `cells: []` validates.** PHP's `describe()` reports a sheet with no cells as `cells: []`, and this validator rejected any array, so a schema read in PHP and written here failed on an empty sheet. The PHP validator had the same defect and is fixed in holy-sheet 2.2.0. A non-empty list is still an error.

## 2.2.1 — 2026-09-10

### Fixed

- **`version()` reports the version this package actually ships as.** It
  returned `1.0.0` from a 2.2.x release. The constant had drifted because
  nothing compared it to the packaging metadata — the same shape as every other
  two-copies-of-one-number failure in this estate.

  `VersionIsSingleSourcedTest` / `version.test.ts` now pins it, so the class is
  closed rather than the instance fixed. `dark-slide-py` already had that
  assertion and was the only engine in the family to catch itself.

## 2.2.0 — 2026-09-10

### Added

- **A checksum test pinning `holy-sheet.schema.json` to its PHP twin.** The
  schema is a byte-identical copy of `holy-sheet/skills/holy-sheet.schema.json`,
  kept in sync by remembering to edit both. Nothing checked that — and this is
  the file handed to an LLM as the tool definition, so a one-sided edit did not
  fail a build, it changed what an agent was told the API is on one backend and
  not the other.

  To change the schema: edit both copies, run either suite, paste the new hash
  into both tests. The mild annoyance is the mechanism.

  The hash is taken over **newline-normalised** content. Neither repo has a
  `.gitattributes`, so the file is stored LF and lands CRLF on a Windows
  checkout — a raw-bytes checksum would have passed on CI and failed on the
  maintainer's own machine, which is a worse failure than the one being
  prevented.

### Fixed

- **A sheet with BOTH a table and explicit cells no longer discards the table.**
  `normalizeSheet` returned the moment `cells` was set, silently throwing away
  `columns`, `rows`, `totals` and `theme`. A four-row report with one styled
  title cell wrote a **one-cell workbook**, and `validate()` reported no errors,
  because the validator explicitly permits both shapes together.

  The PHP twin had the identical bug in the identical place. That is why no
  parity test caught it: **parity detects disagreement, and the two runtimes
  agreed.**

  **What you must do: nothing.** A sheet using only one of the two shapes
  behaves exactly as before. Explicit cells win at their address, and their
  format is merged over the table's, so a cell asking only for `bold` keeps the
  column's currency format instead of dropping to bare.

- **Bare scalar cells are written instead of silently emptied.** `{A1: 42}` read
  `.value` off a number, got `undefined`, and wrote a blank cell — no error,
  just a hole where the number should be. **This one was Node-only:** PHP has
  always had the branch, and the port dropped it.

- **A bare `"=SUM(...)"` string is promoted to a real formula**, in both cell
  maps and rows. Also Node-only: the same schema produced a working formula in
  PHP and the literal text `=SUM(...)` in Node.

- **A `comment` given as a plain string is no longer dropped** — only the object
  form was read, and the string form was accepted by the validator and lost.

## 2.1.0 — 2026-08-09

### Fixed

- **`1e300` was written to the sheet as `1e+3`.** The worst bug in this package's
  history, and it never threw. `toFixed` switches to exponential notation at
  1e21, and the trailing-zero strip then chewed the EXPONENT rather than a
  fraction:

  ```
  (1e300).toFixed(14)         === "1e+300"
  "1e+300".replace(/0+$/, "") === "1e+3"
  ```

  So a cell holding 1e300 was written holding 1000. Not a crash, not invalid
  XML — a different number, in a file someone opens later and believes.

- **`1e21` and above were written as `<v>1e+21</v>`**, which is not valid cell
  content. This had a second cause the first fix did not reach: the writer only
  called `formatFloat` for NON-integers, and `Number.isInteger(1e21)` is `true`,
  so it took a `String(v)` branch. Mirroring PHP's `is_float(...)` test leaks —
  a PHP int never stringifies exponentially, an integral JS double does.

- **Numeric strings lost their exponent.** `numericStringToNumber` used
  `parseInt` when the string had no `.`, and `parseInt` stops at the `e`:

  | input | was | now |
  |---|---|---|
  | `"1e5"` | `1` | `100000` |
  | `"1E5"` | `1` | `100000` |
  | `"2e-3"` | `2` | `0.002` |
  | `"1e21"` | `1` | `1e21` |

  It is now `Number(v)` — which is what `FormulaLinter` already used for the
  same job, so the two disagreed with each other as well as with PHP.

- **`NaN` and `Infinity` were written into cells.** Both now write `0`, matching
  the PHP twin.

### Added

- A `numericHazards` case in the cross-engine parity fixtures. The unit tables on
  both sides were green while the engines still disagreed on `1e21`; only the
  byte-for-byte diff caught it. Numbers are now a parity *case*, not a
  convention.

### Changed

- **BREAKING in effect, though the API is identical:** values listed above now
  serialize differently, because they were wrong. If you have a golden xlsx
  containing an exponent-notation string, a value ≥ 1e21, or `NaN`, regenerate
  it. Anything below 1e21 with no exponent string is byte-identical to 2.0.2.

## 2.0.2 — 2026-08-09

### Fixed

- **`scripts/php-describe.php` was missed by 2.0.1**, so the reader-parity suite
  still could not find the PHP classes outside the `.agi` envelope and CI failed
  on the 2.0.1 commit. It now honours `HOLY_SHEET_PHP_SRC` like its sibling.

  Worth saying plainly: CI caught this the very first time the parity suites
  actually ran. Under the old `skipIf` the incomplete fix would have gone green.

## 2.0.1 — 2026-08-09

### Fixed

- **The cross-engine parity suites now actually run in CI.** They are the
  strongest guarantee this pair has — every OOXML part diffed byte-for-byte
  against the PHP `holy-sheet` — and they had never executed on a runner.

  Two things combined to hide it. `describe.skipIf(!HAS_PHP)` skipped silently,
  and `ci.yml` installed Node only, so the build went green with **zero
  cross-engine coverage**. Separately, the parity helper autoloaded the PHP
  sources from a hard-coded `../../holy-sheet/src`, which only resolves inside
  the `.agi` envelope — so even with PHP present, a different layout found no
  classes.

  Now: CI installs PHP 8.4 and checks out the PHP repo; the helper takes
  `HOLY_SHEET_PHP_SRC` (falling back to the sibling path); and a missing PHP
  **throws in CI** instead of skipping. A green build that asserts nothing is
  worse than a red one, because nobody investigates green.

  **What you must do:** nothing, unless you run these suites outside the
  envelope — then set `HOLY_SHEET_PHP_SRC` to the PHP package's `src`.

## 2.0.0 — 2026-08-07

### Changed

- **BREAKING — Node 18 is no longer supported.** `engines.node` moves from `>=18` to `>=22`.

  **What you must do:** on Node 22 or newer, nothing. Note npm only *warns* on an `engines` mismatch while **pnpm fails the install**, so this surfaces differently depending on your package manager. Node 18 is end-of-life and 20 is maintenance-only.

### Why

These are the kit 0.5 platform floors, applied across every package at once so a consumer never has to resolve a mix. **No API changed, nothing was removed, nothing was renamed** — only what the package requires.

This package is past 1.0, so a floor raise takes a **major**. Most of the suite is pre-1.0 and lands the identical change in a minor — that is semver, not a difference in how much changed.

## 1.0.0 — 2026-05-30

Initial Node/TypeScript port of `particle-academy/holy-sheet` (PHP), at
**feature-parity with PHP 1.2.0**. Zero-dependency, isomorphic (browser + Node).

- Full `Agent` surface: `validate`, `toBytes`, `write` (Node), `validateAndRepair`,
  `lint`, `fromArray`, `fromCsv`, `read`/`describe`, `toolDefinition`, `version`,
  plus the `HolySheet` instance class.
- xlsx **writer** — inline-string/number/bool/date/formula cells, deduped
  styles (fonts/fills/borders/numFmts/xfs), currency/percent/date number
  formats, 4 themes, symbolic totals, merged cells, frozen panes, column
  widths, comments (+ VML), multi-sheet.
- xlsx **reader** — round-trips the above back to a schema (own + Excel-authored
  files), via a hand-rolled isomorphic ZIP (STORE write / inflate read) and a
  tiny XML parser.
- **Formula linter** — `#VALUE!/#REF!/#DIV/0!/#NAME?/#CIRC!` with off-by-one
  hints; 15+ functions.
- **Verified byte-identical** to the PHP engine across sparse, themed/totaled,
  decorated, and multi-sheet workbooks (cross-engine parity suite).
