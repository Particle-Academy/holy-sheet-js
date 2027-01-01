# Contributing to @particle-academy/holy-sheet (holy-sheet-js)

Notes for anyone, human or agent, working ON this package's code. How to USE the
package is in [AGENTS.md](./AGENTS.md); what it is, is in [README.md](./README.md).
`CLAUDE.md` is a symlink to this file, so Claude Code reads these notes when it
works in this repo.

This file describes **this repo's code**: its API, its invariants, and the traps
in it. Process rules (publishing, versioning, backports, support lifecycle) live
in the envelope's `RULES.md` and are deliberately not repeated here: a copy in a
repo is frozen on whichever branch you have checked out.

## What this is

A zero-dependency, isomorphic `.xlsx` writer, reader and formula linter,
published as **`@particle-academy/holy-sheet`** (never with a `-js` suffix). It
is a port of one contract implemented three times:

| | |
|---|---|
| `particle-academy/holy-sheet` (PHP) | the reference: semantics are decided there |
| `@particle-academy/holy-sheet` (this) | Node/TypeScript port, bytes in / bytes out |
| `fancy-holy-sheet` (`holy-sheet-py`) | Python port, which mirrors this repo's module layout |

**PHP is normative for behaviour.** Where this port and PHP disagree, this port
is wrong, and the fix is to mirror PHP rather than to pick a third answer.

## The API

`Agent` (in `src/agent.ts`) mirrors PHP's static `Agent`: `validate`,
`validateAndRepair`, `toBytes`, `write`, `read`, `describe`, `rows`, `lint`,
`fromArray`, `fromCsv`, `diff`, `reduce`, `opSchema`, `equivalent`,
`toolDefinition`, `guide`, `convertTemplate`, `version`. `HolySheet` wraps it as
a class. Lower-level classes keep their PHP names (`Validator`, `Normalizer`,
`FormulaLinter`, `XlsxWriter`, `XlsxReader`, `OdsReader`, `CellAddress`, ...)
and are exported from `src/index.ts`.

- **Universal methods are synchronous and run in a browser.** Only the
  file-touching ones (`write`, `describe` from a path) are `async` and
  Node-only, because a browser has no synchronous filesystem. Keep `node:*`
  imports out of everything else.
- **`read()` takes bytes** (`Uint8Array` or `ArrayBuffer`), and sniffs `.ods`
  as well as `.xlsx` into the same schema.
- **The input schema is a plain object and must stay one.** The declarative
  one-shot schema is the product; `Validator` is the gate and `Repairer` fixes
  the loose input a typed constructor would reject.

Not ported, deliberately: PHP's `Laravel/`, `Toolkit/` and `Schema\Dumper`.


The ODS reader enables an aggregate `OdsBudget` before template classification. It counts elements and attributes in each unique parsed part before any tree; malformed markup is scanned conservatively in linear steps. Its fixed `maxOdsElements` and `maxOdsAttributes` defaults are separate from XLSX and do not grow with archive byte limits. Keep the three counters and `reader-ods-shapes.json` in step.

## Invariants

**`VERSION` in `src/agent.ts` must equal `package.json`'s `version`.**
`tests/version.test.ts` fails otherwise.

**`src/holy-sheet.schema.json` is one of three byte-identical copies** (PHP's
`skills/holy-sheet.schema.json`, and the Python port's). Each repo pins its
SHA-256 over CRLF-normalised content (`tests/schema-sync.test.ts` here). Edit
one copy, edit all three, update all three constants. It is the file handed to
an LLM as the tool definition.

**Byte parity with PHP is the definition of done for the writer.**
`tests/parity.test.ts` runs the PHP writer and asserts byte-identical OOXML
PARTS for every fixture. It skips locally when `php` is not on `PATH` and
FAILS in CI, because a skip there would be a green build with no cross-engine
coverage. So:

- **The XML is built as strings.** Attribute order, self-closing style and the
  absence of whitespace between elements are part of the contract.
- **Cells in a row are emitted in ascending column INDEX** (`A..Z, AA, ...`),
  as OOXML requires (`src/writer/xlsx-writer.ts` sorts on
  `CellAddress.index`; PHP uses `uksort` on `CellAddress::index`). A bare
  `.sort()` is a string sort and writes `A, AA, AB, ..., B, C`, which is what
  all three engines did until 2026-10-28, and it lost data: Google Sheets
  silently drops every cell in a row after the first out-of-order one, so a
  wide holy-sheet row came back from a Sheets import/export holding only `A1`.
  Pinned by `tests/wide-row-cell-order.test.ts` and the `wide` parity fixture.
- **Never byte-compare the container.** This zip writer (`src/zip/`) pins a
  fixed 1980-01-01 DOS timestamp so its own output is reproducible; PHP writes
  through `ZipArchive` with real times. Only the parts can match.

**Every part goes through `src/reader/xml.ts`, which refuses a DOCTYPE.** A
spreadsheet part never legitimately carries one, and the hand-written parser
stops at any declaration rather than trying to skip it. Parts reach it through
`decodePart`, so the check reads what the part says in whatever encoding it uses.
**`parseXml` throws `UnsupportedFormatException`** (`refusedPart()`) for a
`<!DOCTYPE` before the root, from any part; until 2.11.5 it returned null, so a
worksheet with one read as an EMPTY sheet. Any other declaration (one inside the
root, an `<!ELEMENT` with no DOCTYPE) is still refused but reads as null, because
PHP's libxml and Python's expat call those malformed, and parity is on what each
engine raises. Malformed XML and an undecodable part still read as absent.
`[Content_Types].xml` is checked first with `partIsRefused`, which refuses any
declaration or undecodable encoding, and that refuses the package
(`refusedDeclaration()`). A test fails if `src/` decodes a part or looks for a
DOCTYPE anywhere else. `tests/doctype-refusal.test.ts` holds the cases.

**What would keep the parser busy is counted by `src/zip/tag-limit.ts`, before the parse.** It is the
same file in last-word and dark-slide: only the import and `refuse()` are ours, so a fix there is
copied here line for line, and the other way. The cases all of them share are in
`attribute-limit-cases.json`, one file with one content in each repo. A part that is
parsed again, for a second sheet or to tell a template from a document, is counted
again: call `ReadLimits` `elements()` or `part()` once for each. It takes the bytes
of the part, not the decoded text, because the encoding is part of what it checks.

**Read limits are counted BEFORE a part is parsed, never after.**
`ReadLimits.worksheetPart()`, `sharedStringsPart()` and `stylesPart()` run `scanXml` over the
part's text (no nodes) before `parseXml`. Don't move a count onto the parsed
tree: it is built first, and a 500,000-row sheet reached 6.0 GB before a
post-parse count could refuse it. `scanXml` tokenises exactly as `walk` does,
so keep the two in step. A part too long for one V8 string (536,870,888
characters) is refused in `decodeOrNull` as a typed `archive_limit`; no limit
raises that ceiling.

**Everything that is not a cell, a string or a style is counted by `src/reader/structure-count.ts`.**
Its tables name the elements a reader expects in each place and are the same in all
three ports; an element that is not in them, a second one where one is expected, and
anything inside those count toward `maxStructureElements`. When the reader starts to
read a new element of a sheet, a string or a style, add it to the tables in all three
ports, or an ordinary file will be charged for it. A new part goes through
`ReadLimits.part()` before it is parsed. The shared cases are `structureLimits` in the PHP
repo's `read-options/cases.json`.

**Relationship targets resolve per OPC, in one place.** `RelsParser.resolve(source,
target)`: relative to the directory of the part that OWNS the relationship, or
package-absolute when the target starts with `/` (openpyxl and LibreOffice write
those; Excel writes relative). Never build a part path by prefixing `"xl/"` or by
counting sheets: `"xl/" + target` turned openpyxl's `/xl/worksheets/sheet1.xml`
into a path that does not exist and read ZERO sheets, silently, and
`sheet${i + 1}.xml.rels` handed a sheet another sheet's comments after a tab
reorder. A sheet's rels part is `RelsParser.relsPathOf(its part)`. External
relationships are never parts. A relationship whose part is missing throws
`MissingPartException`; never `continue` past one. Shared cases:
`holy-sheet/tests/fixtures/rels-targets/cases.json`.

**Dates follow the workbook's date system.** `<workbookPr date1904="1"/>` (or
`"true"`) moves the epoch to 1904-01-01; `Workbook.date1904` carries it to
`WorkbookSchema`, which converts a date-formatted cell's value AND its formula's
cached value to ISO. The writer always writes the 1900 system, and the
normalizer's `coerceCached` turns an ISO `computedValue` back into a serial.

**A column's `format` code is `CellFormat.formatCode` with no displayFormat**,
written verbatim by `StylesRegistry` (PHP's `formatCode`). The column type still
coerces the value through the type-derived format kept beside it.

**A currency is never returned without its name.** Every consumer reads
`displayFormat: "currency"` with no `currency` as US dollars, so `NumFmtParser`
returns the triple only for a code it can name and that the writer writes the
same way. Every other code comes back verbatim as `formatCode`, with `currency`
beside it (and no `displayFormat`) when the code is certain about it. The cases
are holy-sheet's `tests/fixtures/num-fmt/cases.json`, run by all three engines.

**A date's `formatCode` beside its `displayFormat` is what is written**, when the
code is of that kind; for numbers `displayFormat` wins. Built-in formats 14 and 22
follow the reader's locale, so they have no code: `builtinFormat` carries the number.

**A data validation is returned only when the schema can say the same thing.** The
data validations parser drops the rest and must never approximate one. Rules are counted against
`maxDataValidations` before one is built. The cases are holy-sheet's
`tests/fixtures/data-validations/cases.json`, run by all three engines.

**What a file can multiply is counted before it is built, and in steps that grow
with the file.** A repeat count, a span, a shared string, a part two sheets name:
each is a few bytes that ask for any amount of work. A new one of these needs a
count in the read limits (same name, default and words in all three engines) and a
case in holy-sheet's `tests/fixtures/read-options/cases.json`. A limit does not
excuse a loop over all of one thing for each of another: the `seconds` cases there
are the ones that were slow.

**The active sheet and the `formulas` option follow PHP (CC-fancy-0050).**
`read()` puts `activeSheet: {index, name}` right after `sheets`;
`tests/active-sheet.test.ts` runs the PHP repo's shared
`tests/fixtures/active-sheet/cases.json` and compares the written parts with
PHP under each `formulas` mode (`scripts/php-tobytes.php` takes an options
file). PHP also makes the first visible sheet active when the first is hidden;
this port has no sheet `state`, so its writer emits `bookViews` only for an
`activeSheet` other than the first.

**Numbers follow PHP, not JavaScript.** `src/util.ts` holds the PHP-semantics
helpers (`isNumericString`, numeric-string coercion). `parseInt` / `parseFloat`
do not mirror PHP's casts (`parseInt("1e5")` is 1, PHP says 100000), so reach
for the helper, never the builtin, anywhere a value is coerced.

**Stored results are dropped once, after all the ops** (`src/ops/stored-results.ts`). It compares the
workbook before with the one after and follows the changes through `dependents.ts`.
What one formula reads comes from `formula-inputs.ts`: a function that is not in its table
counts as reading whatever changed, so add a function there only when its result
depends on nothing but its arguments. `diff` appends the results `reduce` would
drop. The three packages must drop the same ones: the cases are in
`formula-result-cases.json`, one file with one content in each repo, pinned by hash.

**The ops (`src/ops/`) mirror PHP array semantics** (`src/ops/php.ts`): `diff`
must return PHP's op list in PHP's order for the same input, and PHP's answer
depends on array behaviour a JS object does not have.

## The formula linter (`src/schema/formula-linter.ts`)

A line-by-line port of PHP `Schema\FormulaLinter`. Read PHP's `AGENTS.md`
section on it for the design; the port-specific traps are these.

- **It evaluates while it parses**, and lazy `IF` depends on that: `parseIf`
  parses every argument but evaluates only the condition and the selected
  branch. The untaken branch runs with `skipping > 0`, in which every operator,
  `callFunction` and `resolveRefOrRange` returns `null`. A new operator or value
  source must honour `skipping`.
- **Error labels and hint texts are byte-identical to PHP and Python**, pinned
  by literal tests in `tests/ported-php/FormulaLinterTest.test.ts`. The hints
  contain em dashes and the doubled quote `"a""b"`.
- **Three JavaScript defaults had to be overridden to match PHP**, each pinned
  by a test:
  - character classes are ASCII (`isSpace`, `isDigit`, `isAlpha`), because
    `/\s/` accepts a no-break space that PHP's `ctype_space` rejects;
  - text compares by code point (`compareCodePoints`), because `<` on strings
    compares UTF-16 code units and puts an astral character below U+E000;
  - `ROUND` shifts the shortest decimal digits (`excelRound`), because
    `Math.round(x * 100)` rounds the binary double and gives `ROUND(1.005,2)`
    as 1.
- **`LEN` is `.length`**, which already counts UTF-16 code units, as Excel does.
  Python needed a fix for this; JavaScript did not.

## The agent guide is shipped surface

`agent-guide/professional-workbooks.md`, embedded as `src/agent-guide.json`, is
what `Agent.guide()` returns and what a model builds from, so it is part of the
API. The PHP copy is canonical. Release checklist:

- [ ] guide reviewed against this release's CHANGELOG

`tests/agent-guide-covers-the-api.test.ts` fails on a function on `Agent` the
guide never names; it cannot tell whether a new option or behaviour is
described, which is what the review is for. Regenerate the JSON as
`JSON.stringify({ guide }, null, 2) + "\n"` from the LF markdown.

## Shared fixtures

`tests/conformance.test.ts` runs the `fancy-conformance` suites this package
implements, and prints the ones that name it but cover PHP's `Exchange`
namespace, which is not ported beyond the CSV writer. Port one and its suite
moves from `NOT_IMPLEMENTED` to `SUITES`. The suite version is pinned by
`PINNED_SUITE_VERSION`: move it with the devDependency.

## Testing

`npm test` (vitest) and `npm run lint` (`tsc --noEmit`). `tests/ported-php/`
holds tests ported case-for-case from the PHP suite, named after the PHP file.
