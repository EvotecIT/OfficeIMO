import type { CellPresentation, CellValue } from "../../core/index.js";
import { datetime } from "./dates.js";
import { ruleOperandMatches } from "./rule-predicates.js";
import type { OperandKind } from "./rule-predicates.js";
import { decorateNumberFormat, decoratedTextLimit, joinCues, tonePresentation } from "./rule-styles.js";
import type { CanopyRulePlan } from "./rules.js";
import { mixColors } from "./tones.js";
import type { CanopyTones } from "./tones.js";
import type { CanopyCapture, CanopyDiagnostic, CanopyExportCell, CanopyExportRow, CanopySourceOptions } from "./types.js";

/** @internal Fixed presentation of one record: the row tint goes under the cell's own tone, everything else over it. */
export interface CanopyCellPaint { readonly row?: CellPresentation; readonly cell?: CellPresentation; readonly cued?: boolean;
  /** Parts of the cell's own tone that a rule's tone replaces without a value of its own. */
  readonly replaced?: readonly (typeof toneFields)[number][]; }
const toneFields = ["background", "color", "bold", "italic"] as const;
/** Number formats the cell already has: one no tone replaces, the cell tone's own, and the one a row rule's tone may replace. */
export interface CanopyCellFormats { readonly fixed?: string | undefined; readonly own?: string | undefined; readonly base?: string | undefined; }
export type CanopyRowPaint = (row: CanopyExportRow) => (index: number, cell: CanopyExportCell, formats: CanopyCellFormats, value: CellValue) => CanopyCellPaint;

/** Paint captured rule results where no native rule covers the cell: whole columns, and single cells whose raw type a rule cannot read. */
export function canopyRulePainter(plan: CanopyRulePlan, request: CanopyCapture["request"], tones: CanopyTones,
  options: CanopySourceOptions, report: (diagnostic: CanopyDiagnostic) => void): CanopyRowPaint {
  const columns = request.columns, clock = options.xlsx?.dateMode ?? request.timeZone, mode = options.datetime ?? "preserve";
  const reported = new Set<string>();
  const once = (code: string, columnId: string): void => {
    const key = code + "\n" + columnId;
    if (!reported.has(key)) { reported.add(key); report({ code, columnId }); }
  };
  const typed = (operands: ReadonlyMap<number, OperandKind | undefined>): [number, OperandKind][] => [...operands].flatMap(([index, kind]) => kind === undefined ? [] : [[index, kind] as [number, OperandKind]]);
  const cellReads = new Map([...plan.cellOperands].map(([index, operands]) => [index, typed(operands)])), rowReads = typed(plan.rowOperands);
  const reads = new Map([...cellReads.values(), rowReads].flat());
  const paintsRow = (index: number, unreadable: ReadonlySet<number>): boolean => plan.fixedRows || plan.fixedCells.has(index) || plan.tonedColumns.has(index) || unreadable.size > 0 && rowReads.some(([column]) => unreadable.has(column));
  return row => {
    const unreadable = new Set<number>();
    for (const [index, kind] of reads) {
      const id = columns[index]!.id, raw = row.cells[id]?.value, value = kind === "date" && typeof raw === "string" ? datetime(raw, mode, clock) : raw;
      if (ruleOperandMatches(value, kind)) continue;
      unreadable.add(index); once("UNSUPPORTED_NATIVE_RULE_CELL_TYPE:" + kind, id);
    }
    const tint = row.format?.tone === undefined ? undefined : tonePresentation(tones.style(row.format.tone, true), undefined, false);
    return (index, cell, formats, value) => {
      const format = cell.format, unread = unreadable.size > 0 && !!cellReads.get(index)?.some(([column]) => unreadable.has(column));
      const mapped = format?.tone === undefined ? undefined : tones.style(format.tone, true);
      const look = tonePresentation(mapped, format?.emphasis, !!(format?.bar ?? format?.scale));
      const rowPaint: CanopyCellPaint = { ...(tint && !format?.scale && (unread || paintsRow(index, unreadable)) ? { row: tint } : {}),
        ...(mapped && cell.tone !== undefined ? { replaced: toneFields.filter(name => look[name] === undefined) } : {}) };
      if (tint && !rowPaint.row && cell.tone !== undefined && format?.tone === undefined && !format?.scale && tones.style(cell.tone)) once("RULE_ROW_TONE_OVER_CELL_TONE", columns[index]!.id);
      const fixed = plan.fixedCells.has(index) || unread, own = cell.tone === undefined ? undefined : tones.style(cell.tone);
      // The cell's style gives up what the rule replaces, so it cannot come back when an edit ends a live rule's match.
      if (!fixed && own && rowPaint.replaced?.some(name => own[name] !== undefined)) once("RULE_TONE_OVER_CELL_TONE", columns[index]!.id);
      const scale = format?.scale, from = scale && (unread || plan.fixedScales.has(index)) ? tones.scale(scale.from) : undefined, to = scale && tones.scale(scale.to);
      // A bounded number of shades keeps large reports within the workbook's style budget.
      const shade: CellPresentation = scale && from && to ? { background: mixColors(from, to, Math.round(Math.min(1, Math.max(0, scale.fraction)) * 16) / 16) } : {};
      const cues = joinCues([index === 0 ? row.format?.icon : undefined, format?.icon], index === 0 ? [row.format?.badge, row.format?.cue, format?.badge, format?.cue] : [format?.badge, format?.cue]);
      const id = columns[index]!.id, cued = !!(cues.before || cues.after);
      const base = formats.fixed ?? look.numberFormat ?? formats.own ?? rowPaint.row?.numberFormat ?? formats.base, long = cued && typeof value === "string" && value.length > decoratedTextLimit(base, cues);
      // Whatever Excel cannot show is reported here for live rules too, because it depends on each cell.
      if (cued && value === null) once("RULE_CUE_ON_BLANK_CELL", id);
      if (long) once("RULE_CUE_ON_LONG_TEXT", id);
      if (cued && format?.bar && plan.hiddenValues.has(index)) once("RULE_CUE_ON_HIDDEN_VALUE", id);
      if (mapped?.background !== undefined && !Object.keys(look).length) once("UNSUPPORTED_RULE_TONE_STYLE:" + format!.tone, id);
      if (!fixed) return from ? { ...rowPaint, cell: shade } : rowPaint;
      const written = cued && !long ? decorateNumberFormat(base, cues, columns[index]!.kind === "datetime") : undefined;
      if (cued && !long && written === undefined) once("UNSUPPORTED_RULE_CUE_FORMAT", id);
      const paint = { ...shade, ...look, ...(written === undefined ? {} : { numberFormat: written }) };
      return Object.keys(paint).length ? { ...rowPaint, cell: paint, cued: written !== undefined } : rowPaint;
    };
  };
}
