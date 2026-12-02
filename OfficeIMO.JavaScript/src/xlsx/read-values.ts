import { OfficeIMOError } from "../core/errors.js";
import { cleanXml } from "../xml/characters.js";
import { xmlAttribute } from "../xml/read.js";
import type { ZipArchive } from "../zip/read.js";
import { spreadsheetNamespace, xlsxTokens } from "./read-package.js";
import type { XlsxReadCell, XlsxReadIssue } from "./read-types.js";
import { decodeSpreadsheetText } from "./string-escapes.js";

export interface XlsxTextLimits {
  readonly maxCellCharacters: number;
  readonly maxTextCharacters: number;
  readonly maxStyles: number;
  readonly maxSharedStrings: number;
}

type CalendarStyle = boolean | ((value: number) => boolean);

export interface XlsxCellFormats {
  readonly sharedStrings: readonly string[];
  readonly dateStyles: readonly CalendarStyle[];
  readonly date1904: boolean;
}

function bounded(count: number, limit: number, name: string): void {
  if (count > limit) throw new OfficeIMOError("RESOURCE_LIMIT", name + " exceeded.");
}

function unsigned(value: string | undefined): number | undefined {
  if (value === undefined || !/^[0-9]+$/.test(value)) return undefined;
  const parsed = Number(value);
  return Number.isSafeInteger(parsed) && parsed <= 0xffffffff ? parsed : undefined;
}

async function sharedStrings(zip: ZipArchive, part: string, limits: XlsxTextLimits, signal?: AbortSignal): Promise<string[]> {
  const strings: string[] = [];
  let depth = 0, root = "", item = false, inRun = false, textDepth = 0, text = "", fragment = "", characters = 0;
  for await (const token of xlsxTokens(zip, part, signal)) {
    if (token.kind === "text") {
      if (textDepth) {
        bounded(fragment.length + token.value.length, limits.maxCellCharacters * 7, "maxCellCharacters");
        fragment += token.value;
      }
      continue;
    }
    const { namespaceUri, localName } = token.name;
    if (token.kind === "end") {
      if (depth === textDepth) {
        const decoded = decodeSpreadsheetText(fragment);
        bounded(text.length + decoded.length, limits.maxCellCharacters, "maxCellCharacters");
        text += decoded; fragment = ""; textDepth = 0;
      }
      if (depth === 3 && namespaceUri === root && localName === "r") inRun = false;
      if (depth === 2 && item) {
        bounded(characters += text.length, limits.maxTextCharacters, "maxTextCharacters");
        strings.push(text); item = false;
      }
      depth--;
      continue;
    }
    depth++;
    if (textDepth) throw new SyntaxError("Unexpected element inside an XLSX shared string.");
    if (depth === 1) {
      if (!spreadsheetNamespace(namespaceUri) || localName !== "sst") throw new SyntaxError("Invalid XLSX shared string table.");
      root = namespaceUri;
    }
    if (namespaceUri !== root) continue;
    if (depth === 2 && localName === "si") {
      bounded(strings.length + 1, limits.maxSharedStrings, "maxSharedStrings");
      item = true; text = "";
    }
    if (!item) continue;
    if (depth === 3 && localName === "r") inRun = true;
    if (localName === "t" && (depth === 3 || (depth === 4 && inRun))) textDepth = depth;
  }
  if (!root) throw new SyntaxError("Empty XLSX shared string table.");
  return strings;
}

const builtInDates = new Set([14, 15, 16, 17, 22, 27, 28, 29, 30, 31, 34, 35, 36, 50, 51, 52, 53, 54, 57, 58]);

function calendarSection(section: string): boolean {
  if (/[yd]/.test(section)) return true;
  if (/[0#?@]/.test(section.replace(/s+\.0+/g, "ss"))) return false;
  // Year codes e and ee can adjoin era or time codes. Scientific exponents have digit placeholders.
  if (/(?:^|[^a-z])[ghms]*e{1,2}[ghms]*(?=$|[^a-z])/.test(section)) return true;
  const tokens = section.match(/\[[hms]\]|m+|h+|s+/g) ?? [];
  // One or two m's next to hours or seconds denote minutes in Excel.
  return tokens.some((token, index) => token[0] === "m" &&
    (token.length >= 3 || (!tokens[index - 1]?.includes("h") && !tokens[index + 1]?.includes("s"))));
}

type FormatCondition = (value: number) => boolean;
const comparisons = {
  "<": (value: number, threshold: number) => value < threshold,
  "<=": (value: number, threshold: number) => value <= threshold,
  ">": (value: number, threshold: number) => value > threshold,
  ">=": (value: number, threshold: number) => value >= threshold,
  "=": (value: number, threshold: number) => value === threshold,
  "<>": (value: number, threshold: number) => value !== threshold,
} as const;

function formatCondition(bracket: string): FormatCondition | undefined {
  const match = /^(<=|>=|<>|<|>|=)\s*([+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?)$/.exec(bracket);
  if (!match) return undefined;
  const compare = comparisons[match[1] as keyof typeof comparisons], threshold = Number(match[2]);
  return Number.isFinite(threshold) ? value => compare(value, threshold) : undefined;
}

function calendarFormat(format: string): CalendarStyle {
  const conditions: (FormatCondition | undefined)[] = [];
  let sectionIndex = 0, invalidCondition = false;
  // Remove literals before splitting so an escaped or quoted semicolon cannot start a section.
  const codes = format.toLowerCase().replace(/"(?:[^"]|"")*"|\\[\s\S]|[_*][\s\S]|\[([^\]]*)\]|am\/pm|a\/p|;/g,
    (token, bracket: string | undefined) => {
    if (token === ";") { sectionIndex++; return token; }
    if (bracket === undefined) return "";
    const directive = bracket.trim();
    if (/^[<>=]/.test(directive)) {
      const condition = formatCondition(directive);
      if (!condition || sectionIndex > 1 || conditions[sectionIndex]) invalidCondition = true;
      else conditions[sectionIndex] = condition;
    }
    return /^(?:h+|m+|s+)$/.test(directive) ? `[${directive[0]}]` : "";
  });
  if (invalidCondition || sectionIndex > 3) return false;
  const sections = codes.split(";");
  if (sections.length === 4 || sections.at(-1)?.includes("@")) {
    sections.pop();
    conditions.length = sections.length;
  }
  const dates = sections.map(calendarSection);
  if (!dates.includes(true)) return false;
  const [first = false, second = false, third = false] = dates;
  const [firstCondition, secondCondition] = conditions;
  if (firstCondition || secondCondition) {
    // The first matching condition wins. A final unqualified section covers the remaining values.
    if (dates.length === 2 && firstCondition && !secondCondition)
      return value => firstCondition(value) ? first : second;
    return value => {
      if (firstCondition ? firstCondition(value) : dates.length === 2 ? value >= 0 : value > 0) return first;
      if (secondCondition ? secondCondition(value) : value < 0) return second;
      return third;
    };
  }
  if (dates.length === 1) return first;
  const zero = dates.length === 2 ? first : third;
  if (first === second && first === zero) return first;
  return value => value < 0 ? second : value > 0 ? first : zero;
}

async function cellStyles(zip: ZipArchive, part: string, limits: XlsxTextLimits, signal?: AbortSignal): Promise<CalendarStyle[]> {
  const formats = new Map<number, CalendarStyle>(), styles: number[] = [];
  let depth = 0, root = "", group = "";
  for await (const token of xlsxTokens(zip, part, signal)) {
    if (token.kind === "end") { if (depth-- === 2) group = ""; continue; }
    if (token.kind !== "start") continue;
    depth++;
    const { namespaceUri, localName } = token.name;
    if (depth === 1) {
      if (!spreadsheetNamespace(namespaceUri) || localName !== "styleSheet") throw new SyntaxError("Invalid XLSX style sheet.");
      root = namespaceUri;
    }
    if (namespaceUri !== root) continue;
    if (depth === 2) group = localName;
    if (depth !== 3) continue;
    if (group === "numFmts" && localName === "numFmt") {
      bounded(formats.size + 1, limits.maxStyles, "maxStyles");
      const id = unsigned(xmlAttribute(token, "numFmtId")), code = xmlAttribute(token, "formatCode");
      if (id === undefined || code === undefined || formats.has(id)) throw new SyntaxError("Malformed XLSX number format.");
      formats.set(id, calendarFormat(decodeSpreadsheetText(code)));
    }
    if (group === "cellXfs" && localName === "xf") {
      bounded(styles.length + 1, limits.maxStyles, "maxStyles");
      const id = unsigned(xmlAttribute(token, "numFmtId") ?? "0");
      if (id === undefined) throw new SyntaxError("Malformed XLSX cell style.");
      styles.push(id);
    }
  }
  if (!root) throw new SyntaxError("Empty XLSX style sheet.");
  return styles.map(id => formats.get(id) ?? builtInDates.has(id));
}

export async function readCellFormats(zip: ZipArchive, parts: {
  readonly stringsPart?: string; readonly stylesPart?: string; readonly date1904: boolean;
}, limits: XlsxTextLimits, signal?: AbortSignal): Promise<XlsxCellFormats> {
  const strings = parts.stringsPart === undefined ? [] : await sharedStrings(zip, parts.stringsPart, limits, signal);
  const styles = parts.stylesPart === undefined ? [] : await cellStyles(zip, parts.stylesPart, limits, signal);
  return { sharedStrings: strings, dateStyles: styles, date1904: parts.date1904 };
}

export interface XlsxCellInput {
  readonly column: number;
  readonly type: string;
  readonly style?: number;
  formula: boolean;
  cache: string | undefined;
  inline: string;
}

function issue(column: number, code: XlsxReadIssue["code"], message: string, value: XlsxReadCell["value"] = null): XlsxReadCell {
  return { column, value, issue: { code, message } };
}

const millisecondsPerDay = 86_400_000;

function serialDate(column: number, serial: number, date1904: boolean): XlsxReadCell {
  const day = Math.floor(serial);
  const fraction = Math.min(millisecondsPerDay - 1, Math.round((serial - day) * millisecondsPerDay));
  const epoch = date1904 ? Date.UTC(1904, 0, 1) : day < 60 ? Date.UTC(1899, 11, 31) : Date.UTC(1899, 11, 30);
  const date = new Date(epoch + day * millisecondsPerDay + fraction);
  if (!Number.isFinite(date.getTime()) || date.getUTCFullYear() < 1 || date.getUTCFullYear() > 9999)
    return issue(column, "INVALID_CELL_VALUE", "Excel date serial is outside the supported calendar.");
  if (!date1904 && day === 60)
    return issue(column, "FICTITIOUS_DATE", "Excel serial 60 is February 29, 1900. It is represented as February 28.", date);
  return { column, value: date };
}

function isoDate(raw: string): Date | undefined {
  const match = /^(\d{4}-\d{2}-\d{2})(?:T\d{2}:\d{2}(?::\d{2}(?:\.\d{1,3})?)?(?:Z|[+-]\d{2}:\d{2})?)?$/.exec(raw);
  if (!match || match[1]!.startsWith("0000")) return undefined;
  const midnight = new Date(match[1]! + "T00:00:00Z");
  if (!Number.isFinite(midnight.getTime()) || midnight.toISOString().slice(0, 10) !== match[1]) return undefined;
  const date = new Date(raw.endsWith("Z") || /[+-]\d{2}:\d{2}$/.test(raw) || !raw.includes("T") ? raw : raw + "Z");
  return Number.isFinite(date.getTime()) ? date : undefined;
}

function textCell(column: number, value: string, chargeText: (text: string) => void): XlsxReadCell {
  chargeText(value);
  if (cleanXml(value) !== value)
    return issue(column, "INVALID_CELL_VALUE", "The cell contains characters that cannot be exported.");
  return { column, value };
}

export function decodeReadCell(input: XlsxCellInput, formats: XlsxCellFormats,
  chargeText: (text: string) => void): XlsxReadCell {
  const { column, type, style, formula, cache, inline } = input;
  if (formula && cache === undefined) return issue(column, "MISSING_FORMULA_CACHE", "Formula has no saved result.");
  if (type === "inlineStr") return textCell(column, inline, chargeText);
  if (cache === undefined) return { column, value: null };
  if (type === "str") return textCell(column, decodeSpreadsheetText(cache), chargeText);
  const raw = cache.trim();
  if (type === "e") return issue(column, "EXCEL_ERROR", "Excel reports a cell error" + (/^#[A-Z\d/!?._]{1,24}$/.test(raw) ? ": " + raw : "."));
  if (type === "s") {
    const index = unsigned(raw), text = index === undefined ? undefined : formats.sharedStrings[index];
    return text === undefined ? issue(column, "INVALID_CELL_VALUE", "Missing shared string.") : textCell(column, text, chargeText);
  }
  if (type === "b" && (raw === "0" || raw === "1")) return { column, value: raw === "1" };
  if (type === "d") {
    const date = isoDate(raw);
    if (date) return { column, value: date };
  }
  if (type === "n") {
    if (!raw) return formula ? issue(column, "MISSING_FORMULA_CACHE", "Formula has no saved result.") : { column, value: null };
    const number = Number(raw);
    if (/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(raw) && Number.isFinite(number)) {
      const dateStyle = formats.dateStyles[style ?? 0];
      const calendar = typeof dateStyle === "function" ? dateStyle(number) : dateStyle;
      return calendar ? serialDate(column, number, formats.date1904) : { column, value: number };
    }
  }
  return issue(column, "INVALID_CELL_VALUE", "Invalid or unsupported spreadsheet cell value.");
}
