import { OfficeIMOError } from "../core/errors.js";
import { xmlAttribute } from "../xml/read.js";
import type { ZipArchive } from "../zip/read.js";
import { spreadsheetNamespace, xlsxTokens } from "./read-package.js";
import { decodeReadCell } from "./read-values.js";
import type { XlsxCellFormats, XlsxCellInput } from "./read-values.js";
import type { XlsxReadCell, XlsxReadRow } from "./read-types.js";
import { decodeSpreadsheetText } from "./string-escapes.js";

export interface XlsxGridLimits {
  readonly maxRows: number;
  readonly maxColumns: number;
  readonly maxCells: number;
  readonly maxCellCharacters: number;
  readonly maxTextCharacters: number;
}

function bounded(count: number, limit: number, name: string): void {
  if (count > limit) throw new OfficeIMOError("RESOURCE_LIMIT", name + " exceeded.");
}

function rowCoordinate(raw: string | undefined, previous: number): number {
  const row = raw === undefined ? previous + 1 : /^[1-9][0-9]{0,6}$/.test(raw) ? Number(raw) : 0;
  if (row <= previous || row > 1048576) throw new SyntaxError("Invalid or unordered XLSX row coordinate.");
  return row;
}

function cellColumn(raw: string | undefined, row: number, previous: number): number {
  if (raw === undefined) {
    if (previous < 16384) return previous + 1;
    throw new SyntaxError("XLSX row runs past column XFD.");
  }
  const coordinate = /^([A-Z]{1,3})([1-9][0-9]{0,6})$/.exec(raw);
  if (!coordinate || Number(coordinate[2]) !== row) throw new SyntaxError("Invalid or misplaced XLSX cell coordinate.");
  let column = 0;
  for (const letter of coordinate[1]!) column = column * 26 + letter.charCodeAt(0) - 64;
  if (column <= previous || column > 16384) throw new SyntaxError("Invalid or unordered XLSX column coordinate.");
  return column;
}

/** Follow physical row elements without expanding the worksheet dimension or gaps between values. */
export async function* readSheet(zip: ZipArchive, part: string, formats: XlsxCellFormats, limits: XlsxGridLimits,
  signal?: AbortSignal): AsyncGenerator<XlsxReadRow> {
  let root = "", depth = 0, inData = false, foundData = false, rowNumber = 0, column = 0;
  let row: XlsxReadCell[] | undefined, cell: XlsxCellInput | undefined;
  let rows = 0, cells = 0, characters = 0;
  let inline = false, run = false, textDepth = 0, valueDepth = 0, fragment = "";
  for await (const token of xlsxTokens(zip, part, signal)) {
    if (token.kind === "text") {
      if (valueDepth && cell) {
        bounded((cell.cache?.length ?? 0) + token.value.length, Math.max(limits.maxCellCharacters * 7, 1024), "maxCellCharacters");
        cell.cache = (cell.cache ?? "") + token.value;
      }
      if (textDepth && cell) {
        bounded(fragment.length + token.value.length, limits.maxCellCharacters * 7, "maxCellCharacters");
        fragment += token.value;
      }
      continue;
    }
    const { namespaceUri, localName } = token.name;
    if (token.kind === "end") {
      if (valueDepth === depth) valueDepth = 0;
      if (textDepth === depth && cell) {
        const decoded = decodeSpreadsheetText(fragment);
        bounded(cell.inline.length + decoded.length, limits.maxCellCharacters, "maxCellCharacters");
        cell.inline += decoded; fragment = ""; textDepth = 0;
      }
      if (depth === 6 && namespaceUri === root && localName === "r") run = false;
      if (depth === 5 && namespaceUri === root && localName === "is") inline = false;
      if (depth === 4 && cell && row) {
        const decoded = decodeReadCell(cell, formats);
        if (typeof decoded.value === "string") {
          bounded(decoded.value.length, limits.maxCellCharacters, "maxCellCharacters");
          bounded(characters += decoded.value.length, limits.maxTextCharacters, "maxTextCharacters");
        }
        row.push(decoded); cell = undefined;
      }
      if (depth === 3 && row) {
        const completed = { rowNumber, cells: row };
        row = undefined;
        yield completed;
      }
      if (depth === 2) inData = false;
      depth--;
      continue;
    }
    depth++;
    if (depth === 1) {
      if (!spreadsheetNamespace(namespaceUri) || localName !== "worksheet") throw new SyntaxError("Invalid XLSX worksheet document.");
      root = namespaceUri;
    }
    if (valueDepth || textDepth) throw new SyntaxError("Unexpected element inside an XLSX cell value.");
    if (namespaceUri !== root) continue;
    if (depth === 2 && localName === "sheetData") {
      if (foundData) throw new SyntaxError("Duplicate XLSX worksheet data.");
      foundData = inData = true;
    }
    if (!inData) continue;
    if (depth === 3 && localName === "row") {
      bounded(++rows, limits.maxRows, "maxRows");
      rowNumber = rowCoordinate(xmlAttribute(token, "r"), rowNumber);
      column = 0; row = [];
    }
    if (!row) continue;
    if (depth === 4 && localName === "c") {
      bounded(++cells, limits.maxCells, "maxCells");
      column = cellColumn(xmlAttribute(token, "r"), rowNumber, column);
      bounded(column, limits.maxColumns, "maxColumns");
      const styleAttr = xmlAttribute(token, "s");
      const style = styleAttr !== undefined && /^[0-9]+$/.test(styleAttr) ? Number(styleAttr) : undefined;
      if (styleAttr !== undefined && (style === undefined || !Number.isSafeInteger(style) ||
          (style !== 0 && style >= formats.dateStyles.length)))
        throw new SyntaxError("Invalid XLSX cell style at row " + rowNumber + ", column " + column + ".");
      cell = { column, type: xmlAttribute(token, "t") ?? "n", ...(style === undefined ? {} : { style }), cache: undefined, inline: "", formula: false };
    }
    if (!cell) continue;
    if (depth === 5 && localName === "v") {
      if (cell.cache !== undefined) throw new SyntaxError("Duplicate XLSX cell value.");
      cell.cache = ""; valueDepth = depth;
    }
    if (depth === 5 && localName === "f") {
      if (cell.formula) throw new SyntaxError("Duplicate XLSX cell formula.");
      cell.formula = true;
    }
    if (depth === 5 && localName === "is") inline = true;
    if (inline && depth === 6 && localName === "r") run = true;
    if (inline && localName === "t" && (depth === 6 || (depth === 7 && run))) textDepth = depth;
  }
  if (!foundData) throw new SyntaxError("Missing XLSX worksheet data.");
}
