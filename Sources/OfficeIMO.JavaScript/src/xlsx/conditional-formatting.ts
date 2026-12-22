import type { ProjectionColumn } from "../internal/columns.js";
import { cleanXml, escapeXml, escapeOoxmlAttribute } from "../xml/index.js";
import type { InvalidCharacterPolicy } from "../xml/index.js";
import { cellPosition } from "./attachments.js";
import { colorArgb } from "./style-xml.js";
import { fields, optionalBoolean, differentialXml } from "./differential-styles.js";
import type { ConditionalFormat, ConditionalRange, ConditionalStyle, ConditionalThreshold } from "./conditional-types.js";
import type { StyleRegistry } from "./styles.js";
import { resolveDataColumn } from "./ranges.js";
import { dataRowReference, dataRowReferences } from "./data-row-ranges.js";
import type { DataRowRange } from "./data-row-ranges.js";

interface Target { readonly first: number; readonly last: number; readonly reference?: string; readonly bottom?: number; }
/** @internal Validated metadata, without workbook registrations. */
export interface PreparedRule { readonly target: Target; readonly type: string; readonly attributes: string; readonly body: string; readonly style?: ConditionalStyle;
  /** The Excel 2010 data bar written beside the plain rule. */
  readonly extension?: string;
  /** Thresholds read from the whole range (min, max, percent, percentile) need one rule over every detail run. */
  readonly whole?: boolean; }
function target(range: ConditionalRange, columns: readonly ProjectionColumn[]): Target {
  if (typeof range === "string") {
    const parts = range.split(":");
    if (parts.length > 2) throw new TypeError("Conditional ranges require one uppercase A1 cell or rectangle.");
    const first = cellPosition(parts[0]!), last = cellPosition(parts[1] ?? parts[0]!);
    if (last.row < first.row || last.column < first.column || last.column > columns.length) throw new RangeError("Conditional ranges require ordered cells within declared columns.");
    return { first: first.column, last: last.column, reference: range, bottom: last.row };
  }
  fields(range, ["column", "through"], "conditional data range");
  const first = resolveDataColumn(columns, range.column, "Conditional"), last = range.through === undefined ? first : resolveDataColumn(columns, range.through, "Conditional");
  if (last < first) throw new RangeError("Conditional data ranges require ordered columns.");
  return { first, last };
}
function finite(value: number): string {
  if (typeof value !== "number" || !Number.isFinite(value)) throw new TypeError("Conditional values must be finite numbers.");
  return String(value);
}
function comparisonValue(value: number | string, operator: string): string {
  if (typeof value !== "string") return finite(value);
  if (operator !== "equal" && operator !== "notEqual") throw new TypeError("Text conditional comparisons support only equal and notEqual.");
  if (value.length > 8190) throw new RangeError("Conditional comparison formulas must fit 8,192 characters including quotes.");
  cleanXml(value, "reject");
  const literal = '"' + value.replace(/"/g, '""') + '"';
  if (literal.length > 8192) throw new RangeError("Conditional comparison formulas must fit 8,192 characters including quotes.");
  return literal;
}
function formula(value: string): string {
  if (typeof value !== "string") throw new TypeError("Conditional formulas must be strings.");
  const text = value.trim().replace(/^=/, "");
  if (!text.trim() || text.length > 8192) throw new RangeError("Conditional formulas require 1 through 8,192 characters.");
  // Stripping invalid characters could change a calculation; reject them even under the text-strip policy.
  cleanXml(text, "reject"); return text;
}
/** Excel decodes _x0041_ in a conditional formula as it does in cell text, so a literal underscore there needs its own escape. */
const formulaXml = (text: string): string => escapeXml(text.replace(/_(?=x[0-9a-f]{4}_)/gi, "_x005F_"), "reject");
function threshold(value: ConditionalThreshold, position: "first" | "middle" | "last"): string {
  fields(value, value.type === "min" || value.type === "max" ? ["type"] : ["type", "value"], "conditional threshold");
  if (value.type === "min" || value.type === "max") {
    if (value.type !== (position === "first" ? "min" : position === "last" ? "max" : "")) throw new TypeError("Use min only at the start and max only at the end of a scale.");
    return '<cfvo type="' + value.type + '"/>';
  }
  if (value.type === "formula") return '<cfvo type="formula" val="' + escapeOoxmlAttribute(formula(value.value), "reject") + '"/>';
  if (!["number", "percent", "percentile"].includes(value.type)) throw new TypeError("Unsupported conditional threshold type.");
  if (!("value" in value)) throw new TypeError("A numeric threshold requires a value.");
  const number = finite(value.value);
  if (value.type !== "number" && (value.value < 0 || value.value > 100)) throw new RangeError("Conditional percent/percentile thresholds must be from 0 through 100.");
  return '<cfvo type="' + (value.type === "number" ? "num" : value.type) + '" val="' + number + '"/>';
}
/** Cells, whole columns and whole rows; the dollar signs are captured. Quoted text, function names and longer names do not count. */
const references = /(?<![\p{L}\p{N}_.$\\])(?:(\$?)[A-Z]{1,3}(\$?)\d+(?![\p{L}\p{N}_.(!])|(\$?)[A-Z]{1,3}:(\$?)[A-Z]{1,3}(?![\p{L}\p{N}_.(!$])|(\$?)\d+:(\$?)\d+(?![\p{L}\p{N}_.]))/giu;
/** The Excel 2010 form does not allow relative references, although the plain bar does. */
function absoluteFormula(value: string): string {
  const text = formula(value);
  for (const [reference, ...marks] of text.replace(/"[^"]*"/g, '""').replace(/'[^']*'/g, "''").matchAll(references))
    if (marks.includes("")) throw new TypeError("Data bars with a gradient or length setting require absolute references in threshold formulas, such as $B$2 instead of " + reference + ".");
  return text;
}
function extendedThreshold(value: ConditionalThreshold): string {
  if (!("value" in value)) return '<x14:cfvo type="' + value.type + '"/>';
  const text = value.type === "formula" ? escapeXml(absoluteFormula(value.value), "reject") : finite(value.value);
  return '<x14:cfvo type="' + (value.type === "number" ? "num" : value.type) + '"><xm:f>' + text + '</xm:f></x14:cfvo>';
}
function barLength(value: number | undefined, fallback: number, name: string): number {
  if (value === undefined) return fallback;
  if (!Number.isInteger(value) || value < 0 || value > 100) throw new RangeError("Data bar " + name + " must be an integer from 0 through 100.");
  return value;
}
const rangeThreshold = (value: ConditionalThreshold): boolean => value.type !== "number" && value.type !== "formula";
function ordered(values: readonly ConditionalThreshold[]): void {
  for (let i = 1; i < values.length; i++) {
    const before = values[i - 1]!, after = values[i]!;
    if ("value" in before && "value" in after && before.type === after.type && typeof before.value === "number" && typeof after.value === "number" && before.value > after.value)
      throw new RangeError("Conditional thresholds of the same numeric type must be ordered.");
  }
}
/** @internal Compile bounded metadata once, outside the row hot path. */
/** A relative row counts from the first cell of its block, so such a formula cannot continue in another one.
 * Names that only look like a reference count too: a clear limit is better than a rule that reads the wrong rows. */
const relativeRow = (value: string): boolean => /(?:^|[^$\w.])(?:\$?[A-Z]{1,3}\d+(?![\w(])|\d+:\$?\d)|:\d/i.test(value.replace(/"[^"]*"/g, '""'));
const relativeThreshold = (value: ConditionalThreshold): boolean => value.type === "formula" && relativeRow(value.value);
export function prepareConditionalFormats(rules: readonly ConditionalFormat[] | undefined, columns: readonly ProjectionColumn[], policy: InvalidCharacterPolicy): readonly PreparedRule[] {
  if (rules === undefined) return [];
  if (!Array.isArray(rules)) throw new TypeError("conditionalFormats must be an array.");
  return (rules as readonly ConditionalFormat[]).map(rule => {
    const common = ["type", "range"], highlighting = ["style", "stopIfTrue"];
    fields(rule, [...common, ...(rule?.type === "cellIs" ? [...highlighting, "operator", "value", "values"] : rule?.type === "expression" ? [...highlighting, "formula"] : rule?.type === "colorScale" ? ["stops"] : rule?.type === "dataBar" ? ["color", "minimum", "maximum", "showValue", "gradient", "minimumLength", "maximumLength"] : [])], "conditional rule");
    const selected = target(rule.range, columns);
    let attributes = "", body = "", style: ConditionalStyle | undefined, extension: string | undefined, whole = false;
    if (rule.type === "cellIs" || rule.type === "expression") {
      optionalBoolean(rule.stopIfTrue, "stopIfTrue");
      if (rule.style === undefined && rule.stopIfTrue !== true) throw new TypeError("A conditional rule without a style requires stopIfTrue: true.");
      if (rule.style !== undefined) differentialXml(rule.style, policy, () => 164);
      if (rule.style !== undefined) style = { ...rule.style, ...(rule.style.font ? { font: { ...rule.style.font } } : {}), ...(rule.style.fill ? { fill: { ...rule.style.fill } } : {}),
        ...(rule.style.border ? { border: Object.fromEntries(Object.entries(rule.style.border).filter(([, edge]) => edge !== undefined).map(([side, edge]) => [side, { ...edge }])) } : {}) };
      if (rule.stopIfTrue !== undefined) attributes += ' stopIfTrue="' + (rule.stopIfTrue ? 1 : 0) + '"';
      if (rule.type === "expression") whole = relativeRow(rule.formula);
      if (rule.type === "expression") body = '<formula>' + formulaXml(formula(rule.formula)) + '</formula>';
      else {
        const pair = rule.operator === "between" || rule.operator === "notBetween";
        if (!["equal", "notEqual", "greaterThan", "greaterThanOrEqual", "lessThan", "lessThanOrEqual", "between", "notBetween"].includes(rule.operator)) throw new TypeError("Unsupported conditional comparison operator.");
        if (pair) {
          if ("value" in rule || !Array.isArray(rule.values) || rule.values.length !== 2) throw new TypeError("between/notBetween require exactly two values.");
          body = rule.values.map(value => '<formula>' + finite(value) + '</formula>').join("");
          if (rule.values[0] > rule.values[1]) throw new RangeError("Conditional comparison bounds must be ordered.");
        } else {
          if ("values" in rule || !("value" in rule)) throw new TypeError("A conditional comparison requires one value.");
          body = '<formula>' + formulaXml(comparisonValue(rule.value, rule.operator)) + '</formula>';
        }
        attributes += ' operator="' + rule.operator + '"';
      }
    } else if (rule.type === "colorScale") {
      if (!Array.isArray(rule.stops) || (rule.stops.length !== 2 && rule.stops.length !== 3)) throw new TypeError("Color scales require two or three stops.");
      const colors: string[] = [], thresholds: ConditionalThreshold[] = [];
      body = '<colorScale>' + rule.stops.map((stop, i) => {
        fields(stop, ["threshold", "color"], "color stop"); colors.push(colorArgb(stop.color)); thresholds.push(stop.threshold);
        return threshold(stop.threshold, i === 0 ? "first" : i === rule.stops.length - 1 ? "last" : "middle");
      }).join("") + colors.map(color => '<color rgb="' + color + '"/>').join("") + '</colorScale>';
      ordered(thresholds); whole = thresholds.some(value => rangeThreshold(value) || relativeThreshold(value));
    } else if (rule.type === "dataBar") {
      optionalBoolean(rule.showValue, "showValue");
      const lower = rule.minimum === undefined ? { type: "min" as const } : rule.minimum, upper = rule.maximum === undefined ? { type: "max" as const } : rule.maximum;
      optionalBoolean(rule.gradient, "gradient");
      const extended = rule.gradient !== undefined || rule.minimumLength !== undefined || rule.maximumLength !== undefined;
      const shortest = barLength(rule.minimumLength, 10, "minimumLength"), longest = barLength(rule.maximumLength, 90, "maximumLength");
      if (longest <= shortest) throw new RangeError("Data bar maximumLength must exceed minimumLength.");
      const lengths = extended ? ' minLength="' + shortest + '" maxLength="' + longest + '"' : "", shown = ' showValue="' + (rule.showValue === false ? 0 : 1) + '"';
      // Excel pairs a full-width extended bar with a plain one at the default lengths.
      body = '<dataBar' + (shortest === 0 && longest === 100 ? "" : lengths) + shown + '>' + threshold(lower, "first") + threshold(upper, "last") + '<color rgb="' + colorArgb(rule.color) + '"/></dataBar>';
      ordered([lower, upper]); whole = [lower, upper].some(value => rangeThreshold(value) || relativeThreshold(value));
      if (extended) extension = '<x14:dataBar' + lengths + shown + ' gradient="' + (rule.gradient === false ? 0 : 1) +
        '" negativeBarColorSameAsPositive="1" axisPosition="none">' + extendedThreshold(lower) + extendedThreshold(upper) + '</x14:dataBar>';
    } else throw new TypeError("Unsupported conditional rule type.");
    return { target: selected, type: rule.type, attributes, body, ...(style ? { style } : {}), ...(extension === undefined ? {} : { extension }), ...(whole ? { whole } : {}) };
  });
}
const extensionNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main", formulaNamespace = "http://schemas.microsoft.com/office/excel/2006/main";
const barIdentity = (priority: number): string => "{4F494D4F-0000-4000-8000-" + priority.toString(16).toUpperCase().padStart(12, "0") + "}";
/** @internal Immutable worksheet-owned rule metadata; no cells or rows are retained. */
export class ConditionalFormats {
  private readonly rules: readonly { target: Target; type: string; attributes: string; body: string; extension?: string; whole?: boolean }[];
  private readonly extended: string[] = [];
  constructor(prepared: readonly PreparedRule[], styles: StyleRegistry) {
    const differential = styles.addDifferentials(prepared.flatMap(rule => rule.style ? [rule.style] : []));
    let styleIndex = 0;
    this.rules = prepared.map(rule => ({ target: rule.target, type: rule.type, body: rule.body,
      attributes: (rule.style ? ' dxfId="' + differential[styleIndex++] + '"' : "") + rule.attributes,
      ...(rule.extension === undefined ? {} : { extension: rule.extension }), ...(rule.whole ? { whole: true } : {}) }));
  }
  get count(): number { return this.rules.length; }
  /** `reserve` takes the blocks written beyond one for each rule, which the workbook has not counted yet. */
  *xml(headerRows: number, dataRows: number, totalRows: number, ranges?: readonly DataRowRange[], reserve?: (blocks: number) => void): Iterable<string> {
    let priority = 0;
    this.extended.length = 0;
    for (const rule of this.rules) {
      if (rule.target.bottom !== undefined && rule.target.bottom > totalRows) throw new RangeError("Conditional ranges must stay within exported rows.");
      const { first, last, reference } = rule.target;
      // Grouped reports can hold more detail runs than one reference may list. Rules that judge each cell alone continue in further blocks.
      const references = reference !== undefined ? [reference] : rule.whole
        ? [dataRowReference(first, last, headerRows, dataRows, ranges)] : dataRowReferences(first, last, headerRows, dataRows, ranges);
      // An empty data range still consumes its priority, so the remaining rules keep the numbers their declaration order gives them.
      if (!references.some(Boolean)) priority++;
      if (references.length > 1) reserve?.(references.length - 1);
      for (const range of references) {
        if (!range) continue;
        priority++;
        const identity = rule.extension === undefined ? "" : barIdentity(priority);
        yield '<conditionalFormatting sqref="' + range + '"><cfRule type="' + rule.type + '" priority="' + priority + '"' + rule.attributes + '>' + rule.body +
          (identity ? '<extLst><ext xmlns:x14="' + extensionNamespace + '" uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}"><x14:id>' + identity + '</x14:id></ext></extLst>' : "") +
          '</cfRule></conditionalFormatting>';
        if (identity) this.extended.push('<x14:conditionalFormatting xmlns:xm="' + formulaNamespace + '"><x14:cfRule type="dataBar" id="' + identity + '">' +
          rule.extension + '</x14:cfRule><xm:sqref>' + range + '</xm:sqref></x14:conditionalFormatting>');
      }
    }
  }
  /** The Excel 2010 bars of the rules `xml` just wrote, as the worksheet's closing extension list. */
  extensionXml(): string {
    return this.extended.length ? '<extLst><ext xmlns:x14="' + extensionNamespace + '" uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings>' +
      this.extended.join("") + '</x14:conditionalFormattings></ext></extLst>' : "";
  }
}
