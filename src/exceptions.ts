import type { ValidationError } from "./schema/types";

/**
 * Bounded archive/security refusal; contains no document names or content.
 * Mirrors PHP `ArchiveRefused`. A refusal over a limit (`archive_limit`, and
 * `read_limit` from ReadLimitExceeded) carries `limit`, `max` and `actual`, so
 * an app can tell which one to raise; they are null for every other reason. A
 * bad limit SETTING (`archive_limits`, `read_limits`) names it in the message.
 */
export class ArchiveRefused extends Error {
  constructor(
    public readonly reason: string,
    public readonly limit: string | null = null,
    public readonly max: number | null = null,
    public readonly actual: number | null = null,
    detail: string | null = null,
  ) {
    if (detail === null && limit !== null && max !== null && actual !== null) {
      detail = `${limit} is ${grouped(max)}; this file needs at least ${grouped(actual)}`;
    }
    super(`Source archive refused: ${reason}${detail !== null ? ` (${detail})` : ""}`);
    this.name = "ArchiveRefused";
    Object.setPrototypeOf(this, ArchiveRefused.prototype);
  }

  /** One archive limit exceeded: `archive_limit`, naming it. */
  static overLimit(limit: string, max: number, actual: number): ArchiveRefused {
    return new ArchiveRefused("archive_limit", limit, max, actual);
  }

  /** A bad limit setting: `reason` is `archive_limits` or `read_limits`. */
  static badSetting(reason: string, key: string, known: boolean): ArchiveRefused {
    return new ArchiveRefused(reason, null, null, null, known ? `${key} must be a positive integer` : `unknown limit "${key}"`);
  }
}

/** Which read limit was hit, as `ReadLimitExceeded.limit` names it. */
export type ReadLimitName =
  | "maxRows"
  | "maxColumns"
  | "maxCells"
  | "maxSharedStrings"
  | "maxDataValidations"
  | "maxRepeatedCells"
  | "maxRepeatedTextBytes"
  | "maxMergedRegions"
  | "maxColumnDefinitions"
  | "maxSheets"
  | "maxStyles"
  | "maxStructureElements"
  | "maxElements"
  | "maxOdsElements"
  | "maxOdsAttributes"
  | "maxAttributes"
  | "maxNamespaceLookups";

const LIMIT_WORDS: Record<ReadLimitName, [string, string, string, string]> = {
  maxRows: ["a sheet has", "row", "rows", ""],
  maxColumns: ["a sheet has", "column", "columns", ""],
  maxCells: ["the workbook has at least", "cell", "cells", "at least "],
  maxSharedStrings: ["the workbook has", "shared string", "shared strings", ""],
  maxDataValidations: ["the workbook has at least", "data validation", "data validations", "at least "],
  maxRepeatedCells: ["the workbook repeats at least", "cell", "cells", "at least "],
  maxRepeatedTextBytes: ["the workbook repeats at least", "byte of text", "bytes of text", "at least "],
  maxMergedRegions: ["the workbook has at least", "merged region", "merged regions", "at least "],
  maxColumnDefinitions: ["a sheet has", "column definition", "column definitions", ""],
  maxSheets: ["the workbook has", "sheet", "sheets", ""],
  maxStyles: ["the workbook has at least", "style", "styles", "at least "],
  maxStructureElements: ["besides cells, strings and styles, the workbook has at least", "XML element", "XML elements", "at least "],
  maxOdsElements: ["the ODS workbook has at least", "XML element", "XML elements", "at least "],
  maxOdsAttributes: ["the ODS workbook has at least", "XML attribute", "XML attributes", "at least "],
  maxElements: ["one part has at least", "XML element", "XML elements", "at least "],
  maxAttributes: ["one XML element has", "attribute", "attributes", ""],
  maxNamespaceLookups: ["the workbook takes at least", "namespace lookup", "namespace lookups", "at least "],
};

/** 1234567 -> "1,234,567", as PHP's number_format() writes it, in any locale. */
function grouped(n: number): string {
  const digits = String(Math.abs(n));
  const out = digits.replace(/\B(?=(\d{3})+(?!\d))/g, ",");
  return n < 0 ? "-" + out : out;
}

/**
 * A read stopped because the spreadsheet is bigger than a read limit allows.
 * Mirrors PHP `ReadLimitExceeded`: `reason` is `read_limit`, `limit` names
 * which one, `max` is its value and `actual` what the file holds, and the
 * message says so in plain words for people. Extends `ArchiveRefused`, so an
 * existing catch for the archive guard still catches it.
 */
export class ReadLimitExceeded extends ArchiveRefused {
  constructor(
    public readonly limit: ReadLimitName,
    public readonly max: number,
    public readonly actual: number,
    subject: string | null = null,
  ) {
    super("read_limit", limit, max, actual);
    let [what, one, many, by] = LIMIT_WORDS[limit];
    if (subject !== null) [what, by] = [subject, ""];
    const unit = (n: number): string => (n === 1 ? one : many);
    this.message =
      `Spreadsheet refused: ${what} ${grouped(actual)} ${unit(actual)}, ` +
      `over the limit of ${grouped(max)} ${unit(max)} (${limit}) by ${by}${grouped(actual - max)}.`;
    this.name = "ReadLimitExceeded";
    Object.setPrototypeOf(this, ReadLimitExceeded.prototype);
  }
}

/**
 * `read(bytes, { sheet })` named a sheet the workbook does not have. Names
 * match exactly; the message lists every one. Mirrors PHP
 * `SheetNotFoundException`.
 */
export class SheetNotFoundException extends Error {
  constructor(
    public readonly sheet: string,
    public readonly available: string[],
  ) {
    const quote = (s: string): string => `"${s}"`;
    super(`[holy-sheet] no sheet named ${quote(sheet)}; this workbook has: ${available.map(quote).join(", ")}`);
    this.name = "SheetNotFoundException";
    Object.setPrototypeOf(this, SheetNotFoundException.prototype);
  }
}

/**
 * A relationship in the package points at a part the package does not contain,
 * or a `<sheet>` names a relationship that does not exist. The reader used to
 * skip such a part silently, so a workbook whose every sheet was unreachable
 * read as a workbook with no sheets and no error. `part` is the resolved part
 * name (null when the relationship itself is missing), `source` the part that
 * owns the relationship, `relId` its id. Mirrors PHP and Python
 * `MissingPartException`, message included.
 */
export class MissingPartException extends Error {
  constructor(
    public readonly part: string | null,
    public readonly source: string,
    public readonly relId: string,
  ) {
    super(
      part === null
        ? `[holy-sheet] ${source} names relationship ${relId}, which its rels part does not have`
        : `[holy-sheet] missing part ${part}: ${source} relationship ${relId} points to it, but the package does not contain it`,
    );
    this.name = "MissingPartException";
    Object.setPrototypeOf(this, MissingPartException.prototype);
  }
}

const TEMPLATE_MESSAGES: Record<string, string> = {
  macro_enabled: "Macro-enabled templates (.xltm) are refused: re-save it as an .xltx in Excel.",
  family_mismatch: "This package declares a template of a different kind than its contents.",
  already_template: "This package is already a template.",
  already_document: "This package is already a document.",
  not_convertible: "This package has no single content-type declaration that can be rewritten.",
  odf_mimetype: "An OpenDocument package must store its mimetype entry first and uncompressed.",
  bad_target: 'The conversion target must be "document" or "template".',
};

/**
 * An Office or LibreOffice template package refused, with a constant `reason`.
 * Mirrors PHP `OfficeTemplateRefused`:
 *
 * - `macro_enabled`   an .xltm (or a template carrying a VBA project). Never read
 *                     and never converted.
 * - `family_mismatch` it declares a template of another family, or its parts
 *                     are not the family it declares.
 * - `already_template` / `already_document`  conversion asked for what it is.
 * - `not_convertible` there is no single declaration that can be rewritten.
 * - `odf_mimetype`    an ODF package whose `mimetype` is not first and stored.
 * - `bad_target`      the conversion target is not `document` or `template`.
 *
 * Branch on `reason`; the message is for people.
 */
export class OfficeTemplateRefused extends Error {
  constructor(public readonly reason: string) {
    super(`Template refused (${reason}): ${TEMPLATE_MESSAGES[reason] ?? reason}`);
    this.name = "OfficeTemplateRefused";
    Object.setPrototypeOf(this, OfficeTemplateRefused.prototype);
  }
}

/** Thrown when a Holy Sheet schema fails validation. Mirrors PHP `SchemaException`. */
export class SchemaException extends Error {
  readonly errors: ValidationError[];

  constructor(errors: ValidationError[], message?: string) {
    super(message ?? summarize(errors));
    this.name = "SchemaException";
    this.errors = errors;
    Object.setPrototypeOf(this, SchemaException.prototype);
  }

  static fromErrors(errors: ValidationError[]): SchemaException {
    return new SchemaException(errors);
  }

  getErrors(): ValidationError[] {
    return this.errors;
  }
}

function summarize(errors: ValidationError[]): string {
  if (errors.length === 1) {
    const e = errors[0]!;
    return `[holy-sheet] schema invalid at ${e.path}: expected ${e.expected}, got ${e.got}`;
  }
  const first = errors[0]!;
  const rest = errors.length - 1;
  return `[holy-sheet] schema invalid at ${first.path}: expected ${first.expected}, got ${first.got} (+${rest} more)`;
}

/**
 * Thrown by `Agent.read()` / `Agent.describe()` for a file that is neither an
 * xlsx workbook nor an OpenDocument spreadsheet. Mirrors PHP
 * `UnsupportedFormatException`.
 *
 * It extends Error, which is what an unreadable file threw before it existed,
 * so an existing catch still catches it. `mimetype` carries what the package
 * declared about itself when it declared anything (an OpenDocument TEXT file,
 * say), so a caller can say "that is a document, not a spreadsheet".
 */
export class UnsupportedFormatException extends Error {
  readonly path: string | null;
  readonly mimetype: string | null;

  constructor(message: string, path: string | null = null, mimetype: string | null = null) {
    super(message);
    this.name = "UnsupportedFormatException";
    this.path = path;
    this.mimetype = mimetype;
    Object.setPrototypeOf(this, UnsupportedFormatException.prototype);
  }

  static notAZip(path: string | null = null): UnsupportedFormatException {
    return new UnsupportedFormatException(
      `[holy-sheet] cannot read ${path ?? "this file"}: it is not a zip archive, and xlsx and ods both are`,
      path,
    );
  }

  static refusedDeclaration(path: string | null = null): UnsupportedFormatException {
    return new UnsupportedFormatException(
      `[holy-sheet] cannot read ${path ?? "this file"}: its [Content_Types].xml carries a DOCTYPE or an unreadable encoding, which no spreadsheet package has`,
      path,
    );
  }

  /**
   * A part other than the declaration carries a DOCTYPE. It used to read as an
   * absent part, so a worksheet with one came back as an empty sheet. Mirrors
   * PHP `UnsupportedFormatException::refusedPart`.
   */
  static refusedPart(path: string | null = null): UnsupportedFormatException {
    return new UnsupportedFormatException(
      `[holy-sheet] cannot read ${path ?? "this file"}: one of its XML parts carries a DOCTYPE, which no spreadsheet part has`,
      path,
    );
  }

  /**
   * A part is in an encoding no spreadsheet program writes, so what it holds
   * cannot be counted before it is parsed. Mirrors PHP
   * `UnsupportedFormatException::unreadableEncoding`.
   */
  static unreadableEncoding(path: string | null = null): UnsupportedFormatException {
    return new UnsupportedFormatException(
      `[holy-sheet] cannot read ${path ?? "this file"}: one of its XML parts is in an encoding that spreadsheet files do not use`,
      path,
    );
  }

  static unknownPackage(path: string | null, mimetype: string | null): UnsupportedFormatException {
    const what =
      mimetype !== null && mimetype !== ""
        ? `its mimetype is ${mimetype}`
        : "it has neither xl/workbook.xml nor an OpenDocument mimetype";
    return new UnsupportedFormatException(
      `[holy-sheet] cannot read ${path ?? "this file"}: ${what}. Supported: xlsx, ods`,
      path,
      mimetype !== "" ? mimetype : null,
    );
  }
}
