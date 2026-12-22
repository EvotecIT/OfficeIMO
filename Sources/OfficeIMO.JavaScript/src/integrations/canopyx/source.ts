import { ExportCell, checkAbort, inputRows } from "../../core/index.js";
import type { CellPresentation, CellValue, ExportValue } from "../../core/index.js";
import { canopyPivot, pivotNumberFormat } from "./pivot.js";
import type { CanopyPivotMapping } from "./pivot.js";
import { datetime } from "./dates.js";
import { captureFields } from "../../internal/capture.js";
import { copyColumns } from "../../internal/rows.js";
import { canopyDiagnostics } from "./diagnostics.js";
import { canopyNumberFormat, canopyXlsxWidth } from "./presentation.js";
import { canopyTones } from "./tones.js";
import type { CanopyTones } from "./tones.js";
import type { CanopyRowPaint } from "./rule-fallback.js";
import type { CanopyCapture, CanopyDiagnostic, CanopyExport, CanopyFormat, CanopySourceOptions } from "./types.js";

const columnFields = ["width", "format", "wrapText", "alignment", "rowHeader", "groups"] as const;
// Captured presentations whose cell text already carries the readable content (badge labels are appended below).
// Their visual loss is reported, never treated as an unsupported export.
const textFallbacks: ReadonlySet<string> = new Set(["relative-link", "history-series", "badges", "custom-class", "custom-renderer"]);
const badgeSeparator = " \u00b7 ";
const rawIdentities = new WeakMap<ExportCell, CellValue>();
// Appended badge labels, kept apart so later passes that re-render a cell's text (PDF numbers) can carry them over.
const badgeSuffixes = new WeakMap<ExportCell, string>();

/** @internal The text a later pass may re-render, and the badge suffix it must append back unchanged. */
export function canopyBadgeSplit(cell: ExportCell): { readonly text: string; readonly suffix: string } {
  const suffix = badgeSuffixes.get(cell), text = cell.text ?? "";
  return suffix !== undefined && text.endsWith(suffix) ? { text: text.slice(0, text.length - suffix.length), suffix } : { text, suffix: "" };
}

/** @internal Grouping uses captured identity even when a detail cell displays a relative-link label. */
export function canopyIdentityValue(value: ExportValue): CellValue {
  if (!(value instanceof ExportCell)) return value;
  const original = rawIdentities.get(value);
  return original === undefined ? value.value : original;
}

// Keep the first readable badges; a workbook with overflow preservation can store the complete label.
const maximumBadges = 64, maximumCellText = 32767;

function badgeText(input: unknown, text: string, textLimit: number): { readonly labels: string | undefined; readonly dropped: number } {
  if (!Array.isArray(input)) throw new TypeError("Canopy cell badges must be an array of { text, tone?, title? }.");
  let labels = "", kept = 0, dropped = 0;
  for (const badge of input) {
    const value = typeof badge === "string" ? badge : badge && typeof badge === "object" ? (badge as { text?: unknown }).text : undefined;
    if (typeof value !== "string") throw new TypeError("Canopy cell badges must be an array of { text, tone?, title? }.");
    const label = value.trim();
    if (!label) continue;
    const length = label.length + (labels ? labels.length + badgeSeparator.length : 0) + (text ? text.length + badgeSeparator.length : 0);
    if (kept >= maximumBadges || length > textLimit) { dropped++; continue; }
    labels = labels ? labels + badgeSeparator + label : label; kept++;
  }
  return { labels: labels || undefined, dropped };
}

/** Map an immutable CanopyX record capture to a writer without querying the grid or retaining its body. */
export function createCanopyExport(capture: CanopyCapture, format: CanopyFormat, options: CanopySourceOptions = {}): CanopyExport {
  return prepareCanopyExport(capture, format, options).source;
}

/** @internal Capture the input once before full-writer metadata mapping and asynchronous enumeration. */
export function prepareCanopyExport(capture: CanopyCapture, format: CanopyFormat, options: CanopySourceOptions = {}): {
  readonly source: CanopyExport;
  readonly request: CanopyCapture["request"];
  readonly report: (diagnostic: CanopyDiagnostic) => void;
  readonly pivot: CanopyPivotMapping | undefined;
  readonly tones: CanopyTones;
  /** Text columns whose raw scalars must not carry badge labels, because an emitted native rule reads them. */
  readonly ruleOperands: Set<string>;
  /** Set by the full writer before enumeration when captured rule results need fixed cell styles. */
  readonly rulePaint: { row?: CanopyRowPaint };
} {
  options = captureFields(options, ["tones", "toneColors", "columnOptions", "unsupportedPresentation", "datetime", "xlsx", "signal", "onDiagnostic"]);
  if (format !== "xlsx" && format !== "csv" && format !== "pdf") throw new TypeError("Canopy export format must be xlsx, csv or pdf.");
  if (!capture || typeof capture.rows !== "function" || !capture.request) throw new TypeError("A portable CanopyX capture with request and rows() is required.");
  const request = captureFields(capture.request, ["columns", "recordCount", "values", "presentation", "timeZone", "revision", "scope", "total", "matched", "selection", "query", "generatedAt", "grouping", "pivot", "formatRules", "formatContext"]);
  const pivot = canopyPivot(request);
  const signal = options.signal, values = request.values;
  if (!Array.isArray(request.columns) || !request.columns.length || (request.recordCount !== null && (!Number.isSafeInteger(request.recordCount) || request.recordCount < 0)) ||
    (values !== "raw" && values !== "display") || (request.timeZone !== "utc" && request.timeZone !== "local") || typeof request.revision !== "string")
    throw new TypeError("Invalid portable CanopyX capture metadata.");
  const dateMode = options.datetime ?? "preserve", report = canopyDiagnostics(format, options);
  // These captured presentations have a complete scalar/text projection. Report
  // their visual loss without treating an ordinary report export as unsupported.
  const fallback = canopyDiagnostics(format, { ...options, unsupportedPresentation: "text" });
  const clock = options.xlsx?.dateMode ?? request.timeZone;
  const badgeTextLimit = format === "xlsx" && options.xlsx?.oversizedText === "preserve" ? Infinity : maximumCellText;
  if (clock !== "utc" && clock !== "local") throw new TypeError("XLSX dateMode must be utc or local.");
  if (dateMode !== "preserve" && dateMode !== "typed" && dateMode !== "text") throw new TypeError("datetime must be preserve, typed or text.");
  const diagnostics = (items: readonly string[] | undefined, rowId?: string, columnId?: string): void => {
    if (items === undefined) return;
    if (!Array.isArray(items) || items.some(item => typeof item !== "string")) throw new TypeError("Canopy presentation diagnostics must be strings.");
    for (const code of items) {
      const diagnostic = { code, ...(rowId === undefined ? {} : { rowId }), ...(columnId === undefined ? {} : { columnId }) };
      (textFallbacks.has(code) ? fallback : report)(diagnostic);
    }
  };
  if (request.presentation !== "text" && request.presentation !== "semantic") throw new TypeError("Canopy captures must declare text or semantic presentation.");
  const tones = canopyTones(options.tones, options.toneColors);
  const tone = (name: string | undefined, rowId: string, columnId?: string): Readonly<CellPresentation> | undefined => {
    if (name === undefined) return undefined;
    if (typeof name !== "string") throw new TypeError("Canopy tones must be strings.");
    const style = tones.style(name);
    if (!style && name !== "neutral") fallback({ code: "UNMAPPED_TONE:" + name, rowId, ...(columnId === undefined ? {} : { columnId }) });
    return style;
  };
  // The full writer fills this with columns read by the native rules it emits, before any row is enumerated.
  const ruleOperands = new Set<string>(), rulePaint: { row?: CanopyRowPaint } = {};
  const ids = new Set<string>();
  const specs = (pivot?.columns ?? request.columns).map(input => {
    const fields = captureFields(input, ["id", "title", "kind", "width", "pinned", "format", "wrap", "alignment", "export", "diagnostics"]);
    const column = Object.freeze({ ...fields,
      ...(fields.width === undefined ? {} : { width: Object.freeze(captureFields(fields.width, ["unit", "preferred", "minimum", "maximum"])) }),
      ...(fields.format === undefined ? {} : { format: Object.freeze(captureFields(fields.format, ["minimumFractionDigits", "maximumFractionDigits", "prefix", "suffix"])) }) });
    if (!column || typeof column.id !== "string" || !column.id || ids.has(column.id) || typeof column.title !== "string" ||
      !["text", "number", "datetime"].includes(column.kind) ||
      (column.wrap !== undefined && typeof column.wrap !== "boolean") || (column.alignment !== undefined && !["left", "right"].includes(column.alignment)) ||
      (column.width !== undefined && (column.width.unit !== "css-px" || !Number.isFinite(column.width.preferred) ||
        !Number.isFinite(column.width.minimum) || column.width.minimum <= 0 || column.width.preferred < column.width.minimum ||
        column.width.maximum !== undefined && (!Number.isFinite(column.width.maximum) || column.width.maximum < column.width.preferred))) ||
      (!pivot && request.presentation === "semantic" && (column.wrap === undefined || column.alignment === undefined || column.width === undefined)))
      throw new TypeError("Invalid or duplicate Canopy export column.");
    ids.add(column.id); diagnostics(column.diagnostics, undefined, column.id);
    const selected: NonNullable<CanopySourceOptions["columnOptions"]>[string] = Object.hasOwn(options.columnOptions ?? {}, column.id) ? options.columnOptions![column.id]! : {};
    for (const key of Object.keys(selected)) if (!(columnFields as readonly string[]).includes(key)) throw new TypeError("Unsupported Canopy column option: " + key);
    const override = captureFields(selected, columnFields);
    const numericFormat = (format === "xlsx" || format === "pdf") && values === "raw" && column.kind === "number" && column.format !== undefined && override.format === undefined
      ? canopyNumberFormat(column.format, report, column.id) : undefined;
    const [captured] = copyColumns([{ ...override, key: column.id, header: column.title,
      ...(format === "xlsx" && override.width === undefined && column.width !== undefined ? { width: canopyXlsxWidth(column.width.preferred) } : {}),
      ...(override.format === undefined && numericFormat !== undefined ? { format: numericFormat } : {}),
      ...(format === "xlsx" && values === "raw" && column.kind === "datetime" && override.format === undefined ? { format: "yyyy-mm-dd hh:mm:ss.000" } : {}),
      ...(values === "raw" && column.kind === "number" ? { type: "number" as const } : {}),
      // Screen nowrap is not a promise that its CSS width will survive PDF fitting.
      // PDF defaults to lossless wrapping; an explicit writer override stays strict.
      ...(format === "pdf" ? { wrapText: override.wrapText ?? true } :
        override.wrapText === undefined && column.wrap === undefined ? {} : { wrapText: override.wrapText ?? column.wrap! }),
      ...(override.alignment === undefined && column.alignment === undefined ?
        format === "pdf" && column.kind === "number" ? { alignment: "right" as const } : {} : { alignment: override.alignment ?? column.alignment! }) }]);
    return Object.freeze({ id: column.id, kind: column.kind, input: column, nativeFormatOverride: override.format, column: Object.freeze(captured!) });
  });
  const rowCount = request.recordCount;
  const source: CanopyExport = Object.freeze({ columns: Object.freeze(specs.map(spec => spec.column)), rowCount, async *rows() {
    checkAbort(signal); let count = 0;
    for await (const row of inputRows(capture.rows(signal ? { signal } : {}), signal)) {
      checkAbort(signal);
      if (!row || typeof row.id !== "string" || !row.cells || typeof row.cells !== "object") throw new TypeError("Invalid Canopy export record.");
      pivot?.observe(row);
      diagnostics(row.diagnostics, row.id);
      const rowStyle = tone(row.tone, row.id), paintCell = rulePaint.row?.(row), result: ExportValue[] = [];
      for (const [index, spec] of specs.entries()) {
        if (!Object.hasOwn(row.cells, spec.id)) throw new TypeError("Canopy record is missing column " + spec.id + ".");
        const cell = row.cells[spec.id];
        if (!cell || typeof cell !== "object" || typeof cell.text !== "string" ||
          (cell.value !== null && !["string", "number", "boolean"].includes(typeof cell.value)) ||
          (typeof cell.value === "number" && (!Number.isFinite(cell.value) || Math.abs(cell.value) > Number.MAX_SAFE_INTEGER)))
          throw new TypeError("A portable Canopy GridExportCell with scalar value and resolved text is required.");
        diagnostics(cell.diagnostics, row.id, spec.id);
        // A relative destination is navigation metadata, not the visible label.
        // History captures already carry their frozen latest scalar (or null).
        // Columns read by an emitted native rule keep the raw scalar the rule compares, so the label goes to the text only.
        const relativeLabel = spec.kind === "text" && cell.diagnostics?.includes("relative-link") && !ruleOperands.has(spec.id);
        const badged = cell.badges === undefined ? undefined : badgeText(cell.badges, cell.text, badgeTextLimit), badges = badged?.labels;
        if (badged?.dropped) fallback({ code: "BADGES_TRUNCATED:" + badged.dropped, rowId: row.id, columnId: spec.id });
        const text = badges ? cell.text ? cell.text + badgeSeparator + badges : badges : cell.text;
        // Badges belong to the visible label, so a badged text cell exports that composed label rather than a raw/label hybrid.
        // Typed columns keep their scalar, and native rule operands keep the raw value the rule compares; both carry badges in the text only.
        // A cell whose badges were all left out still exports its captured label, as it would with the badges.
        const badgedValue = (!!badges || !!badged?.dropped) && values === "raw" && !relativeLabel && spec.kind === "text" && !ruleOperands.has(spec.id);
        let value: import("../../core/index.js").CellValue = values === "display" || relativeLabel || badgedValue ? text : cell.value;
        if (format === "xlsx" && values === "raw" && spec.kind === "datetime" && typeof value === "string") value = datetime(value, dateMode, clock);
        const capturedFormat = pivot && spec.kind === "number" && cell.value !== null ? pivotNumberFormat(cell) : undefined;
        const nativeFormat = spec.nativeFormatOverride === "" ? "General" : spec.nativeFormatOverride ?? capturedFormat;
        const summary = format === "pdf" && pivot && (row.summary || row.grandTotal);
        const cellStyle = tone(cell.tone, row.id, spec.id), fixedFormat = (format === "pdf" || (format === "xlsx" && pivot)) && values === "raw" ? nativeFormat : undefined;
        const paint = paintCell?.(index, cell, { fixed: fixedFormat, own: cellStyle?.numberFormat, base: rowStyle?.numberFormat ?? spec.column.format }, value);
        // A rule's tone takes the place of the cell's own, so a fill it does not set must not stay behind.
        const ownStyle = cellStyle && paint?.replaced?.length ? Object.fromEntries(Object.entries(cellStyle).filter(([name]) => !(paint.replaced as readonly string[]).includes(name))) : cellStyle;
        const presentation = rowStyle || cellStyle || nativeFormat || summary || paint?.row || paint?.cell ? {
          ...rowStyle, ...paint?.row, ...(summary ? { bold: true } : {}), ...ownStyle, ...paint?.cell,
          ...(fixedFormat !== undefined && !paint?.cued ? { numberFormat: fixedFormat } : {}) } : undefined;
        // CSV has no presentation or link metadata: emit its selected scalar directly.
        // This also avoids a frozen wrapper for every cell in large CSV captures.
        if (format === "csv") result.push(value);
        else {
          const exported = new ExportCell(value, { text, ...(presentation ? { presentation } : {}), ...(cell.link === undefined ? {} : { link: cell.link }) });
          if (relativeLabel || badgedValue) rawIdentities.set(exported, cell.value);
          // A badge-only label is all suffix: later passes then see the captured label as empty.
          if (badges) badgeSuffixes.set(exported, cell.text ? badgeSeparator + badges : badges);
          result.push(exported);
        }
      }
      if (rowCount !== null && count >= rowCount) throw new TypeError("Canopy capture exceeded its declared recordCount.");
      count++; yield result;
    }
    if (rowCount !== null && count !== rowCount) throw new TypeError("Canopy capture did not produce its declared recordCount.");
  } });
  return Object.freeze({ source, request: Object.freeze({ ...request, columns: Object.freeze(specs.map(spec => spec.input)) }), report, tones, pivot, ruleOperands, rulePaint });
}
