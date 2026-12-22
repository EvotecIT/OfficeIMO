import type { CellPresentation } from "../../core/index.js";
import type { ConditionalColorStop, ConditionalFormat, ConditionalThreshold } from "../../xlsx/index.js";
import { differentialXml } from "../../xlsx/differential-styles.js";
import { captureRules } from "./rule-model.js";
import type { CapturedRule } from "./rule-model.js";
import { UnsupportedRule, canopyPredicate, checkFormula, joinTerms, operandGuards, ruleColumn, ruleReference, unsupported } from "./rule-predicates.js";
import type { OperandKind, RuleCondition, RuleContext } from "./rule-predicates.js";
import { conditionalStyle, decorateNumberFormat, decoratedTextLimit, paintCues, tonePresentation } from "./rule-styles.js";
import type { RulePaint } from "./rule-styles.js";
import type { CanopyTones } from "./tones.js";
import type { CanopyCapture, CanopyDiagnostic, CanopyFormat, CanopySourceOptions } from "./types.js";

type Operands = ReadonlyMap<number, OperandKind | undefined>;
/** @internal The native rules of one worksheet, and what the row writer must paint itself. */
export interface CanopyRulePlan {
  /** Rules before the caller's own conditional formats, then bars and scales whose stop rules would end the caller's too. */
  readonly formats: readonly ConditionalFormat[];
  readonly gated: readonly ConditionalFormat[];
  /** Columns whose cell formatting is written as fixed styles, and columns whose colour scale is. */
  readonly fixedCells: ReadonlySet<number>;
  readonly fixedScales: ReadonlySet<number>;
  /** Columns whose native bar hides the value, and with it any text the number format adds. */
  readonly hiddenValues: ReadonlySet<number>;
  /** Columns that take the row tones as fixed styles, under tones of their own cells. */
  readonly tonedColumns: ReadonlySet<number>;
  /** True when row tones are written as fixed styles. */
  readonly fixedRows: boolean;
  /** Cells each column's native rules read, and those the native row tones read. */
  readonly cellOperands: ReadonlyMap<number, Operands>;
  readonly rowOperands: Operands;
  readonly active: boolean;
}
/** `number` names the column whose value alone decides the guard. */
interface Outcome { readonly guard?: string; readonly number?: number; readonly paint: RulePaint; }
interface Node { readonly order: number; readonly rule: CapturedRule; readonly condition: RuleCondition | undefined; readonly stop: boolean; readonly outcomes: readonly Outcome[]; }
interface Leaf { readonly order: number; readonly matched: readonly string[]; readonly unmatched: readonly string[]; readonly paint: RulePaint; }

const maximumLeaves = 64;
const and = (terms: readonly string[]): string => joinTerms("AND", terms);
const adds = (outcome: Outcome, paint: RulePaint): boolean => Object.keys(outcome.paint).some(key => !Object.hasOwn(paint, key));

/** Walk the rules in priority order, once for each way they can match. The results exclude each other, so Excel's
 * property-by-property precedence cannot mix two of them. Undefined means more combinations than one column may use. */
function combinations(nodes: readonly Node[]): readonly Leaf[] | undefined {
  const leaves: Leaf[] = [];
  let steps = 0;
  /** `numbers` are the columns this branch knows to hold a number (true) or not (false), which rules out impossible combinations. */
  const walk = (start: number, matched: readonly string[], unmatched: readonly string[], paint: RulePaint, order: number, numbers: ReadonlyMap<number, boolean>): boolean => {
    if (++steps > 512) return false;
    let index = start;
    const useful = (at: number): boolean => nodes[at]!.outcomes.some(outcome => adds(outcome, paint)) ||
      nodes[at]!.stop && nodes.slice(at + 1).some(node => node.outcomes.some(outcome => adds(outcome, paint)));
    while (index < nodes.length && !useful(index)) index++;
    const node = nodes[index];
    if (!node) { if (Object.keys(paint).length) leaves.push({ order, matched, unmatched, paint }); return leaves.length <= maximumLeaves; }
    const when = node.condition ? [node.condition.formula] : [], next = node.stop ? nodes.length : index + 1, first = order < 0 ? node.order : order;
    const needed = [...node.condition?.numbers ?? []], possible = !needed.some(column => numbers.get(column) === false);
    const known = new Map([...numbers, ...needed.map(column => [column, true] as const)]);
    const outcomes = node.outcomes.filter(outcome => outcome.number === undefined || known.get(outcome.number) !== false)
      .map(outcome => outcome.number !== undefined && known.get(outcome.number) ? { paint: outcome.paint } : outcome);
    const guards = outcomes.flatMap(outcome => outcome.guard ? [outcome.guard] : []), guarded = guards.length === outcomes.length, any = guards.length ? joinTerms("OR", guards) : "";
    const missing = outcomes.length === 1 && outcomes[0]!.number !== undefined ? outcomes[0]!.number : undefined;
    const without = (from: ReadonlyMap<number, boolean>): ReadonlyMap<number, boolean> => missing === undefined ? from : new Map([...from, [missing, false]]);
    if (possible) {
      for (const outcome of outcomes)
        if (!walk(next, [...matched, ...when, ...(outcome.guard ? [outcome.guard] : [])], unmatched, { ...outcome.paint, ...paint }, first,
          outcome.number === undefined ? known : new Map([...known, [outcome.number, true]]))) return false;
      // A matched rule still stops the row when its bar, scale or band has no number to paint.
      if (node.stop && guarded && !walk(nodes.length, [...matched, ...when], any ? [...unmatched, any] : unmatched, paint, order, without(known))) return false;
    }
    if (!possible || !outcomes.length && !node.stop) return walk(index + 1, matched, unmatched, paint, order, numbers);
    if (node.stop || !guarded) return !when.length || walk(index + 1, matched, [...unmatched, ...when], paint, order, numbers);
    return walk(index + 1, matched, [...unmatched, and([...when, any])], paint, order, when.length ? numbers : without(numbers));
  };
  return walk(0, [], [], {}, -1, new Map()) ? leaves : undefined;
}

/** Compile declarations into native rules. Whatever Excel cannot express is reported and left to fixed cell styles.
 * Data-column selectors let grouped writers exclude generated headings, subtotals and grand totals. */
export function canopyRules(request: CanopyCapture["request"], format: CanopyFormat, grouped: boolean, tones: CanopyTones,
  report: (diagnostic: CanopyDiagnostic) => void, options: CanopySourceOptions = {}, numberFormats: readonly (string | undefined)[] = [], maximum = 1000,
  maximumStyles = 1000, own: readonly ConditionalFormat[] = []): CanopyRulePlan {
  const none: CanopyRulePlan = { formats: [], gated: [], fixedCells: new Set(), fixedScales: new Set(), hiddenValues: new Set(), tonedColumns: new Set(), fixedRows: false, cellOperands: new Map(), rowOperands: new Map(), active: false };
  if (format === "csv") return none;
  const rules = captureRules(request), columns = request.columns;
  if (format === "pdf") for (const rule of rules) report({ code: "PDF_NATIVE_RULE_NOT_RENDERED:" + rule.id });
  if (format === "pdf" || !rules.length) return none;

  const context: RuleContext = { request, options, reference: ruleReference(grouped) }, reported = new Set<string>();
  const reject = (code: string, rule: CapturedRule | undefined, columnId = rule?.column): void => {
    const full = rule ? code + ":" + rule.id : code, key = full + "\n" + (rule ? "" : columnId ?? "");
    if (!reported.has(key)) { reported.add(key); report({ code: full, ...(columnId === undefined ? {} : { columnId }) }); }
  };
  const attempt = <T>(work: () => T): T | string => {
    try { return work(); } catch (error) { if (!(error instanceof UnsupportedRule)) throw error; return error.message; }
  };
  const compiled = rules.map(rule => attempt(() => {
    if (request.values !== "raw") return unsupported("NATIVE_RULE_REQUIRES_RAW_VALUES");
    return rule.when === undefined ? undefined : canopyPredicate(context, rule.when);
  }));
  const numericColumn = (id: string): number => {
    const index = ruleColumn(context, id);
    return columns[index]!.kind === "number" ? index : unsupported("RULE_COLUMN_NOT_NUMERIC:" + id);
  };
  const operands = (conditions: readonly (Pick<RuleCondition, "operands"> | undefined)[], extra: readonly number[] = []): Operands => {
    const result = new Map<number, OperandKind | undefined>(extra.map(index => [index, "number"]));
    for (const condition of conditions) for (const [index, kind] of condition?.operands ?? []) if (kind !== undefined || !result.has(index)) result.set(index, kind);
    return result;
  };
  for (const rule of rules) {
    if (rule.style.className !== undefined || rule.style.css !== undefined) reject("UNSUPPORTED_RULE_STYLE", rule);
    const names = [rule.style.bar ? undefined : rule.style.tone, ...rule.style.bands?.map(band => band.tone) ?? []];
    for (const name of new Set(names)) if (name !== undefined) {
      const style = tones.style(name, true);
      if (!style) reject("UNMAPPED_RULE_TONE:" + name, rule);
      else if ("alignment" in style || "wrapText" in style) reject("UNSUPPORTED_RULE_TONE_STYLE:" + name, rule);
    }
    for (const stop of rule.style.scale?.stops ?? []) if (tones.scale(stop.tone) === undefined) reject("UNMAPPED_RULE_TONE:" + stop.tone, rule);
  }

  const toned = rules.some(rule => rule.row && rule.style.tone !== undefined) ? request.formatContext?.toned ?? [] : [];
  const tonedColumns = new Set(columns.flatMap((column, index) => toned.includes(column.id) ? [index] : []));
  for (const index of tonedColumns) reject("RULE_COLUMN_HAS_CELL_TONES", undefined, columns[index]!.id);

  // ---- bars and scales: at most one stop condition per column, because a native stop ends every rule after it ----
  const plain: { order: number; format: ConditionalFormat }[] = [], gated: ConditionalFormat[] = [];
  const fixedCells = new Set<number>(), fixedScales = new Set<number>(), hiddenValues = new Set<number>(), rowInCell = new Set<number>(), cellOperands = new Map<number, Operands>();
  const color = (name: string, kind: "bar" | "scale"): string => tones[kind](name) ?? unsupported("UNMAPPED_RULE_TONE:" + name);
  const visual = (rule: CapturedRule, index: number): ConditionalFormat | undefined => {
    const id = columns[index]!.id, bounds = request.formatContext?.bounds, known = bounds !== undefined && Object.hasOwn(bounds, id) ? bounds[id] : undefined;
    if (rule.style.bar) {
      const { minimum = known === undefined ? undefined : Math.min(0, known?.minimum ?? 0), maximum: highest = known === undefined ? undefined : known?.maximum, tone = rule.style.tone ?? "info", showValue } = rule.style.bar;
      if (minimum === undefined || highest === undefined) return known === null ? undefined : unsupported("UNBOUNDED_CANOPY_BAR");
      if (highest <= minimum) return undefined; // The grid draws no bar for an empty range either.
      return { type: "dataBar", range: { column: id }, color: color(tone, "bar"), minimum: { type: "number", value: minimum }, maximum: { type: "number", value: highest },
        gradient: false, minimumLength: 0, maximumLength: 100, ...(showValue === undefined ? {} : { showValue }) };
    }
    const stops = rule.style.scale!.stops.flatMap((stop): ConditionalColorStop[] => {
      if (!["min", "max", "number", "percent"].includes(stop.type) && !(stop.type === "percentile" && known === undefined)) return unsupported("UNSUPPORTED_SCALE_THRESHOLD:" + stop.type);
      const relative = stop.type === "min" ? 0 : stop.type === "max" ? 1 : stop.type === "percent" ? stop.value! / 100 : undefined;
      if (known === null && relative !== undefined) return [];
      const threshold: ConditionalThreshold = known && relative !== undefined ? { type: "number", value: known.minimum + (known.maximum - known.minimum) * relative }
        : stop.type === "min" || stop.type === "max" ? { type: stop.type } : { type: stop.type as "number" | "percent" | "percentile", value: stop.value! };
      return [{ threshold, color: color(stop.tone, "scale") }];
    });
    const resolved = stops.length;
    if (resolved < 2) return undefined;
    // CanopyX orders the resolved bounds; the range's own ends come first and last.
    const rank = ({ threshold }: ConditionalColorStop): number => threshold.type === "min" ? -Infinity : threshold.type === "max" ? Infinity : (threshold as { value: number }).value;
    // Numbers and percentages have no common order until the range is known.
    if (new Set(stops.flatMap(({ threshold: { type } }) => type === "min" || type === "max" ? [] : [type])).size > 1) return unsupported("UNSUPPORTED_SCALE_STOPS");
    stops.sort((a, b) => rank(a) === rank(b) ? 0 : rank(a) - rank(b));
    // At equal stops CanopyX gives the number itself the second stop's tone, and larger numbers the last one.
    const tied = (at: number): boolean => at + 1 < stops.length && rank(stops[at]!) === rank(stops[at + 1]!);
    if ((tied(0) || tied(1)) && stops.some(stop => stop.threshold.type !== "number")) return unsupported("UNSUPPORTED_SCALE_STOPS");
    if (tied(0) && stops.length === 3) stops.shift();
    if (tied(stops.length - 2)) {
      const last = stops.length - 1, at = rank(stops[last]!);
      if (stops.length === 2 && resolved === 2) stops[0] = stops[1]!;
      stops[last] = { ...stops[last]!, threshold: { type: "number", value: at + Math.max(Math.abs(at), 1) * 1e-12 } };
    }
    if (stops.slice(1).some(stop => stop.threshold.type === "min") || stops.slice(0, -1).some(stop => stop.threshold.type === "max")) return unsupported("UNSUPPORTED_SCALE_STOPS");
    // Percentages of an extreme range, or the step after an extreme number, can leave the range of finite numbers.
    if (stops.some(({ threshold }) => threshold.type === "number" && !Number.isFinite(threshold.value))) return unsupported("UNSUPPORTED_SCALE_STOPS");
    return { type: "colorScale", range: { column: id }, stops: stops as [ConditionalColorStop, ConditionalColorStop] };
  };
  columns.forEach((column, index) => {
    let gate: string | undefined;
    const drawn = new Map<"bar" | "scale", boolean>(), stops: (RuleCondition | undefined | string)[] = [];
    rules.forEach((rule, order) => {
      const kind = rule.style.bar ? "bar" as const : rule.style.scale ? "scale" as const : undefined, condition = compiled[order];
      if (kind && rule.targets.includes(column.id) && drawn.get(kind) !== true) {
        const result = attempt(() => {
          if (typeof condition === "string") return unsupported(condition);
          const failed = stops.find((stop): stop is string => typeof stop === "string");
          if (failed !== undefined) return unsupported("RULE_AFTER_UNSUPPORTED_STOP");
          if (numericColumn(rule.column!) !== index) return unsupported("UNSUPPORTED_VISUAL_SOURCE:" + rule.column);
          const format = visual(rule, index), before = stops as (RuleCondition | undefined)[];
          if (!format) return undefined;
          if (before.some(stop => stop === undefined)) return undefined; // An unconditional stop came first.
          if (drawn.has(kind)) return unsupported("UNSUPPORTED_RULE_SEQUENCE");
          const conditions = [...condition ? [condition] : [], ...before as RuleCondition[]];
          if (!conditions.length) return { format };
          // A condition guards its own negations; the stops are negated here.
          const guards = operandGuards(operands(before), context.reference);
          const shown = and([...guards, ...condition ? [condition.formula] : [], ...before.length ? ["NOT(OR(" + before.map(stop => stop!.formula).join(",") + "))"] : []]);
          const formula = checkFormula("NOT(" + shown + ")");
          if (gate !== undefined && gate !== formula) return unsupported("UNSUPPORTED_RULE_SEQUENCE");
          return { format, formula, conditions };
        });
        if (typeof result === "string") { reject(result, rule, column.id); if (kind === "scale") { fixedScales.add(index); rowInCell.add(index); } drawn.set(kind, drawn.get(kind) ?? false); }
        else if (result) {
          drawn.set(kind, !result.formula);
          if (result.format.type === "dataBar" && result.format.showValue === false) hiddenValues.add(index);
          cellOperands.set(index, operands([{ operands: cellOperands.get(index) ?? new Map() }, ...result.conditions ?? []], [index]));
          // Row text colours are for the row tint; the shades of a scale need their own, and a stopped scale comes after the tint.
          if (kind === "scale") rowInCell.add(index);
          if (!result.formula) plain.push({ order, format: result.format });
          else {
            if (gate === undefined) gated.push({ type: "expression", range: { column: column.id }, formula: gate = result.formula, stopIfTrue: true });
            gated.push(result.format);
          }
        }
      }
      if (rule.stop) stops.push(condition);
    });
  });
  plain.sort((a, b) => a.order - b.order);

  // ---- tones, icons and text: one native rule for each way a cell's rules combine ----
  const rowCues = rules.some(rule => rule.row && (paintCues(rowPaint(rule, true)).before !== "" || rule.style.badge !== undefined || rule.style.cue !== undefined));
  const cells: { order: number; format: ConditionalFormat }[] = [], rows: { order: number; format: ConditionalFormat }[] = [];
  /** The rules that decide one target, with the reason they cannot all be native. */
  const channel = (outcomes: (rule: CapturedRule) => readonly Outcome[], columnId?: string): readonly Node[] | undefined => {
    const nodes: Node[] = [];
    let failed = false;
    rules.forEach((rule, order) => {
      const condition = compiled[order], painted = attempt(() => outcomes(rule));
      if (typeof painted === "string") { reject(painted, rule); failed = true; return; }
      if (painted.length || rule.stop) nodes.push({ order, rule, condition: typeof condition === "string" ? undefined : condition, stop: rule.stop, outcomes: painted });
    });
    while (nodes.length && !nodes.at(-1)!.outcomes.length) nodes.pop();
    // A bar or scale alone decides nothing else.
    if (!nodes.some(node => node.outcomes.some(outcome => Object.keys(outcome.paint).some(key => key !== "bar" && key !== "scale")))) return failed ? undefined : [];
    for (const node of nodes) {
      const code = compiled[node.order];
      if (typeof code === "string") { reject(code, node.rule, node.rule.column ?? columnId); failed = true; }
    }
    return failed ? undefined : nodes;
  };
  const emit = (nodes: readonly Node[], reads: Operands, add: (order: number, formula: string, paint: RulePaint) => void): string | undefined => {
    const leaves = combinations(nodes);
    if (!leaves) return "RULE_COMBINATION_LIMIT";
    const guards = operandGuards(reads, context.reference);
    const result = attempt(() => leaves.map(leaf => {
      const terms = [...leaf.matched, ...(leaf.unmatched.length ? ["NOT(OR(" + leaf.unmatched.join(",") + "))"] : []), ...(leaf.unmatched.length ? guards : [])];
      return checkFormula(terms.length ? and(terms) : "TRUE");
    }));
    if (typeof result === "string") return result;
    // What a caller adds to a formula can pass the limit too.
    return attempt(() => { leaves.forEach((leaf, index) => add(leaf.order, result[index]!, leaf.paint)); return undefined; });
  };
  const conditions = (nodes: readonly Node[]): readonly (RuleCondition | undefined)[] => nodes.map(node => node.condition);

  // A tone, or a pivot, can give single cells a number format of their own.
  const cellFormats = request.pivot !== undefined || Object.values(options.tones ?? {}).some(style => style?.numberFormat !== undefined);
  columns.forEach((column, index) => {
    const rowTone = rowInCell.has(index) && !tonedColumns.has(index), cues = index === 0 && rowCues;
    const nodes = channel(rule => rule.row ? rowTone || cues ? definedOutcome(rowPaint(rule, cues)) : [] : rule.targets.includes(column.id) ? cellOutcomes(rule, context, numericColumn) : [], column.id);
    const fix = (code?: string): void => { if (code) reject(code, undefined, column.id); fixedCells.add(index); };
    if (!nodes) return fix();
    if (!nodes.length) return;
    const visuals = nodes.flatMap(node => node.outcomes.some(outcome => outcome.guard) ? [numericColumn(node.rule.column!)] : []), reads = operands(conditions(nodes), visuals);
    let undrawn = false, replaced = false;
    const own: typeof cells = [];
    const failure = emit(nodes, reads, (order, formula, paint) => {
      const over = !!(paint.bar ?? paint.scale), cell = paint.tone === undefined ? {} : tonePresentation(tones.style(paint.tone, true), paint.emphasis, over);
      const row = rowTone && paint.rowTone !== undefined && !paint.scale ? tonePresentation(tones.style(paint.rowTone, true), undefined, false) : {}, text = paintCues(cues ? paint : { ...paint, rowTone: undefined });
      const look: CellPresentation = { ...row, ...cell };
      const base = look.numberFormat ?? numberFormats[index], cued = !!(text.before || text.after), numberFormat = cued ? decorateNumberFormat(base, text, column.kind === "datetime") : look.numberFormat;
      if (numberFormat === undefined && cued) undrawn = true;
      if (cued && look.numberFormat === undefined && cellFormats) replaced = true;
      const draw = (formula: string, presentation: CellPresentation): void => {
        const style = conditionalStyle(presentation);
        if (style) own.push({ order, format: { type: "expression", range: { column: column.id }, formula, style } });
      };
      // LENB counts an emoji as two characters, as the cell does; LEN counts one until Excel first recalculates the file.
      // Text too long for the added icon and labels keeps its colours: the number format gets a rule of its own.
      if (cued && numberFormat !== undefined && column.kind === "text")
        draw(checkFormula(and([...formula === "TRUE" ? [] : [formula], "LENB(" + context.reference(index) + ")<=" + decoratedTextLimit(base, text)])), { numberFormat });
      else if (numberFormat !== undefined) return draw(formula, { ...look, numberFormat });
      draw(formula, look);
    });
    // One rule has one number format, which would replace the format some of the cells have.
    if (failure || replaced) return fix(failure ?? "RULE_CUE_OVER_CELL_FORMAT");
    if (undrawn) reject("UNSUPPORTED_RULE_CUE_FORMAT", undefined, column.id);
    cells.push(...own);
    cellOperands.set(index, operands([{ operands: cellOperands.get(index) ?? new Map() }, { operands: reads }]));
  });
  let fixedRows = false, rowOperands: Operands = new Map();
  const rowNodes = channel(rule => rule.row && rule.style.tone !== undefined ? [{ paint: { rowTone: rule.style.tone } }] : []);
  if (!rowNodes) fixedRows = true;
  else if (rowNodes.length) {
    // Row tones skip columns that paint them with their own cell rules or as fixed styles.
    // A cell painted for a value its own rules cannot read takes the tint as a fixed style too, under its colours.
    const runs: { first: string; last: string; guards: readonly string[] }[] = [];
    let open: (typeof runs)[number] | undefined;
    columns.forEach((column, index) => {
      if (fixedCells.has(index) || rowInCell.has(index) || tonedColumns.has(index)) { open = undefined; return; }
      // A number column holds nothing but numbers, so only dates and text need the test.
      const guards = operandGuards(new Map([...cellOperands.get(index) ?? []].filter(([, kind]) => kind !== "number")), context.reference);
      if (open && open.guards.join() === guards.join()) open.last = column.id;
      else runs.push(open = { first: column.id, last: column.id, guards });
    });
    rowOperands = operands(conditions(rowNodes));
    const failure = emit(rowNodes, rowOperands, (order, formula, paint) => {
      const style = conditionalStyle(tonePresentation(tones.style(paint.rowTone!, true), undefined, false));
      if (style) for (const run of runs) rows.push({ order, format: { type: "expression", range: { column: run.first, through: run.last }, formula: run.guards.length ? checkFormula(and([...formula === "TRUE" ? [] : [formula], ...run.guards])) : formula, style } });
    });
    if (failure) { reject(failure, undefined); fixedRows = true; rows.length = 0; }
  }
  const byOrder = (a: { order: number }, b: { order: number }): number => a.order - b.order;
  // CanopyX paints cell formatting over the row tint, so cell rules come first in native priority.
  const formats = [...plain, ...cells.sort(byOrder), ...rows.sort(byOrder)].map(entry => entry.format);
  // The workbook writer shares one style between equal declarations, whatever their property order or colour notation.
  const styles = new Set([...own, ...formats].flatMap(format => "style" in format && format.style ? [differentialXml(format.style, "strip", () => 164)] : [])).size;
  if (formats.length + gated.length > maximum || styles > maximumStyles) {
    reject(formats.length + gated.length > maximum ? "NATIVE_RULE_LIMIT:" + maximum : "NATIVE_RULE_STYLE_LIMIT:" + maximumStyles, undefined);
    const all = new Set(columns.keys());
    return { ...none, fixedCells: all, fixedScales: all, fixedRows: true, active: true };
  }
  return { formats, gated, fixedCells, fixedScales, hiddenValues, tonedColumns, fixedRows, cellOperands, rowOperands, active: true };
}

const defined = (paint: Record<keyof RulePaint, unknown> | Partial<Record<keyof RulePaint, unknown>>): RulePaint =>
  Object.fromEntries(Object.entries(paint).filter(([, value]) => value !== undefined)) as RulePaint;
const definedOutcome = (paint: RulePaint): readonly Outcome[] => Object.keys(paint).length ? [{ paint }] : [];
function rowPaint({ style }: CapturedRule, cues: boolean): RulePaint {
  return defined({ rowTone: style.tone, ...(cues ? { rowIcon: style.icon, rowBadge: style.badge, rowCue: style.cue } : {}) });
}
/** The ways one matched rule can paint its cell: a bar, scale or band needs a number to paint at all. */
function cellOutcomes({ style, column }: CapturedRule, context: RuleContext, numericColumn: (id: string) => number): readonly Outcome[] {
  const { emphasis, icon, badge, cue } = style, text = { emphasis, badge, cue };
  if (!style.bar && !style.scale && !style.bands) return definedOutcome(defined({ tone: style.tone, icon, ...text }));
  const cell = context.reference(numericColumn(column!)), number = "ISNUMBER(" + cell + ")", source = numericColumn(column!);
  if (!style.bands) return [{ guard: number, number: source, paint: defined({ icon, ...text, [style.bar ? "bar" : "scale"]: true }) }];
  let above = "";
  return style.bands.map(band => {
    const guard = "AND(" + number + above + (band.upperBound === undefined ? "" : "," + cell + "<=" + band.upperBound) + ")";
    if (band.upperBound !== undefined) above = "," + cell + ">" + band.upperBound;
    return { guard: guard === "AND(" + number + ")" ? number : guard, ...(guard === "AND(" + number + ")" ? { number: source } : {}), paint: defined({ tone: band.tone, icon: band.icon ?? icon, ...text }) };
  });
}
