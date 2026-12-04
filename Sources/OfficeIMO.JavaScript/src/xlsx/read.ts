import { checkAbort } from "../core/iteration.js";
import { captureFields } from "../internal/capture.js";
import { openZip } from "../zip/read.js";
import { readWorkbookParts } from "./read-package.js";
import type { SheetPart } from "./read-package.js";
import { readSheet } from "./read-sheet.js";
import { readCellFormats } from "./read-values.js";
import type { XlsxCellFormats } from "./read-values.js";
import type { XlsxReadLimits, XlsxReadOptions, XlsxReadRow, XlsxReadWorkbook } from "./read-types.js";

const defaults: Required<XlsxReadLimits> = {
  maxInputBytes: 64 * 1024 * 1024, maxEntries: 4096, maxDirectoryBytes: 4 * 1024 * 1024,
  maxEntryBytes: 64 * 1024 * 1024, maxInflatedBytes: 128 * 1024 * 1024, maxSheets: 1024,
  maxRows: 1000000, maxColumns: 16384, maxCells: 10000000, maxCellCharacters: 32767,
  maxTextCharacters: 64 * 1024 * 1024, maxSharedStrings: 1000000, maxStyles: 65536
};

/** Open a local XLSX source for worksheet selection and value-only row iteration. */
export async function openXlsx(source: Blob | Uint8Array, options: XlsxReadOptions = {}): Promise<XlsxReadWorkbook> {
  if (!options || typeof options !== "object" || Array.isArray(options)) throw new TypeError("XLSX read options must be an object.");
  const { signal, limits: input = {} } = captureFields(options, ["signal", "limits"]);
  if (!input || typeof input !== "object" || Array.isArray(input)) throw new TypeError("XLSX read limits must be an object.");
  const limits = { ...defaults };
  for (const name of Object.keys(defaults) as (keyof XlsxReadLimits)[]) {
    const value = input[name];
    if (value === undefined) continue;
    if (!Number.isSafeInteger(value) || value < 0) throw new RangeError(name + " must be a nonnegative safe integer.");
    limits[name] = value;
  }
  const zip = await openZip(source, { limits, ...(signal === undefined ? {} : { signal }) });
  const parts = await readWorkbookParts(zip, limits.maxEntries, limits.maxSheets, signal);
  const sheets = Object.freeze(parts.sheets.map(({ id, name, visibility }) => Object.freeze({ id, name, visibility })));
  const byId = new Map(parts.sheets.map(sheet => [sheet.id, sheet]));
  let formats: XlsxCellFormats | undefined;
  async function* rows(sheet: SheetPart, readSignal?: AbortSignal): AsyncGenerator<XlsxReadRow> {
    checkAbort(readSignal);
    if (!formats) {
      const resolved = await readCellFormats(zip, parts, limits, readSignal);
      checkAbort(readSignal);
      formats ??= resolved;
    }
    yield* readSheet(zip, sheet.part, formats, limits, readSignal);
  }
  return Object.freeze({ sheets, rows(sheetId: string, readOptions: { readonly signal?: AbortSignal } = {}) {
    const sheet = byId.get(sheetId);
    if (!sheet) throw new RangeError("Unknown XLSX worksheet identifier.");
    const requested = readOptions.signal;
    return rows(sheet, signal && requested ? AbortSignal.any([signal, requested]) : requested ?? signal);
  } });
}
