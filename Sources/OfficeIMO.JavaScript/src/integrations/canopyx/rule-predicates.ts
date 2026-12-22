import { columnName, excelDate } from "../../xlsx/values.js";
import { captureFields } from "../../internal/capture.js";
import { datetime } from "./dates.js";
import type { CanopyCapture, CanopyRuleFilter, CanopyRulePredicate, CanopySourceOptions } from "./types.js";

/** What a cell must hold for a native condition to read it as CanopyX does. A blank cell always qualifies. */
export type OperandKind = "number" | "date" | "text";
export interface RuleCondition {
  readonly formula: string;
  /** Exported column indexes the formula reads, with the type it relies on. Undefined kinds are tested by the formula itself. */
  readonly operands: ReadonlyMap<number, OperandKind | undefined>;
  /** Columns that must hold a number or date for the formula to be true. */
  readonly numbers: ReadonlySet<number>;
}
type Test = Pick<RuleCondition, "formula" | "numbers">;
export interface RuleContext {
  readonly request: CanopyCapture["request"];
  readonly options: CanopySourceOptions;
  /** Reference to the current row's cell in an exported column. */
  readonly reference: (column: number) => string;
}
export class UnsupportedRule extends Error {}
export const unsupported = (code: string): never => { throw new UnsupportedRule(code); };

/** Rule and pattern text beyond this length is compared only by CanopyX. */
const maximumRuleText = 4096, day = 86400000, formulaLimit = 8192, literalLimit = 255, argumentLimit = 250;

/** Excel's day numbers run from 0 to the end of the year 9999. Raw epoch milliseconds in a date column lie outside them. */
const isDate = (cell: string): string => "ISNUMBER(" + cell + ")," + cell + ">=0," + cell + "<2958466";
/** Excel keeps 15 digits of a constant, too few for a day number with milliseconds, so dates are compared as whole milliseconds.
 * N keeps text from failing the whole formula: Excel evaluates every part, whatever the type tests beside it say. */
const milliseconds = (cell: string): string => "ROUND(N(" + cell + ")*86400000,0)";
const isText = (cell: string): string => "ISTEXT(" + cell + "),LEN(" + cell + ")<=" + maximumRuleText;
export function ruleReference(grouped: boolean): (column: number) => string {
  return column => { const letter = columnName(column + 1 + (grouped ? 1 : 0)); return "INDEX($" + letter + ":$" + letter + ",ROW())"; };
}
export function ruleOperandMatches(value: unknown, kind: OperandKind): boolean {
  return value == null || (kind === "number" ? typeof value === "number" && Number.isFinite(value)
    : kind === "date" ? value instanceof Date && Number.isFinite(value.getTime()) : typeof value === "string" && value.length <= maximumRuleText);
}
/** Keep a negated condition false for a cell it cannot read; the export paints such cells itself. */
export function operandGuards(operands: ReadonlyMap<number, OperandKind | undefined>, reference: (column: number) => string): readonly string[] {
  return [...operands].flatMap(([column, kind]) => {
    const cell = reference(column);
    return kind === undefined ? [] : ["OR(ISBLANK(" + cell + ")," + (kind === "text" ? "AND(" + isText(cell) + ")" : kind === "date" ? "AND(" + isDate(cell) + ")" : "ISNUMBER(" + cell + ")") + ")"];
  });
}
/** A column whose exported cell holds the raw value the grid's rules read. */
export function ruleColumn({ request }: RuleContext, id: string): number {
  const index = request.columns.findIndex(column => column.id === id);
  if (index < 0) return unsupported("RULE_COLUMN_NOT_EXPORTED:" + id);
  if (request.columns[index]!.export === "text" || request.formatContext?.labelled?.includes(id)) return unsupported("RULE_COLUMN_EXPORTS_LABELS:" + id);
  return index;
}
export function joinTerms(name: "AND" | "OR", terms: readonly string[]): string {
  if (terms.length === 1) return terms[0]!;
  if (terms.length <= argumentLimit) return name + "(" + terms.join(",") + ")";
  const groups: string[] = [];
  for (let index = 0; index < terms.length; index += argumentLimit) groups.push(joinTerms(name, terms.slice(index, index + argumentLimit)));
  return joinTerms(name, groups);
}
export function checkFormula(formula: string): string { return formula.length > formulaLimit ? unsupported("RULE_FORMULA_LIMIT") : formula; }

const comparisons: Readonly<Record<string, string>> = { eq: "=", ne: "<>", gt: ">", ge: ">=", lt: "<", le: "<=" };
function numeric(value: string | number | boolean): number {
  const number = typeof value === "number" ? value : Number(value);
  // Use platform decimal conversion; separator/culture profiles need a diagnostic, not a second parser.
  if (typeof value === "string") {
    const text = value.trim().toLowerCase();
    if (Number.parseFloat(value) !== number || ["0x", "0b", "0o"].some(prefix => text.startsWith(prefix))) return unsupported("UNSUPPORTED_NUMERIC_RULE_LITERAL");
  }
  if (!Number.isFinite(number)) throw new TypeError("Canopy rule comparison values must be finite numbers.");
  if (Math.abs(number) > Number.MAX_SAFE_INTEGER) return unsupported("UNSUPPORTED_NUMERIC_RULE_LITERAL");
  return number;
}
/** CanopyX folds one UTF-16 unit at a time; a unit whose lower case needs more than one stays as it is. */
const fold = (text: string): string => text.split("").map(unit => { const lower = unit.toLowerCase(); return lower.length === 1 ? lower : unit; }).join("");
/** Excel's LOWER leaves many capitals alone (Greek with accents, Georgian, Cherokee, Roman numerals), turns others into a different letter
 * and picks the final sigma by position. Text with letters from these blocks is compared only by CanopyX. */
const unlikeExcel = /[\u0130\u019b\u023f\u0240\u0250-\u02af\u0370-\u03ff\u0514-\u052f\u10a0-\u10ff\u13a0-\u13ff\u1c80-\u1cbf\u1d00-\u1dbf\u1e9e\u1efa-\u1fff\u2100-\u218f\u2c00-\u2dff\ua640-\ua7ff\uab30-\uabbf\ud801-\ud83a]/;
/** Rare capitals that belong to ordinary letters: the Kelvin and Angstrom signs and the capital sharp s fold in CanopyX, but not in Excel. */
const rareCapitals: readonly (readonly [letter: string, capital: string])[] = [["k", "\u212a"], ["\u00e5", "\u212b"], ["\u00df", "\u1e9e"]];
const substitute = (expression: string, from: string, to: string): string => "SUBSTITUTE(" + expression + ',"' + from + '","' + to + '")';
/** The cell's text in the case CanopyX compares, as far as the folded literal can tell. */
function foldedCell(cell: string, literal: string, pattern = false): string {
  if (unlikeExcel.test(literal)) return unsupported("UNSUPPORTED_RULE_TEXT_CASE");
  let expression = cell;
  for (const [letter, capital] of rareCapitals) if (literal.includes(letter)) expression = substitute(expression, capital, letter);
  // CanopyX keeps the dotted capital I apart from i, except in patterns, which see i and a combining dot. Excel would lower it to i.
  if (pattern) { if (/[i\u0307]/.test(literal)) expression = substitute(expression, "\u0130", "i\u0307"); }
  else if (literal.includes("i")) expression = substitute(expression, "\u0130", ["_", "|", "~", "^"].find(mark => !literal.includes(mark)) ?? unsupported("UNSUPPORTED_RULE_TEXT_CASE"));
  return "LOWER(" + expression + ")";
}
function textLiteral(text: string): string {
  if (text.length > literalLimit) return unsupported("RULE_TEXT_LIMIT");
  if (/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/.test(text)) return unsupported("UNSUPPORTED_RULE_TEXT");
  return '"' + text.replace(/"/g, '""') + '"';
}

/** Compile only comparisons whose raw types and native encodings have a faithful bounded mapping. */
export function canopyPredicate(context: RuleContext, root: CanopyRulePredicate): RuleCondition {
  const { request, options, reference } = context, operands = new Map<number, OperandKind | undefined>();
  /** The operands of the whole condition, and of each `none` group being compiled. */
  const scopes = [operands];
  let groups = 0, predicates = 0;
  const clock = options.xlsx?.dateMode ?? request.timeZone;
  const operand = (index: number, kind: OperandKind | undefined): void => {
    for (const scope of scopes) if (kind !== undefined || !scope.has(index)) scope.set(index, kind);
  };
  /** A date as the milliseconds of its Excel day number. */
  const instant = (time: number): number => {
    // Local cells hold wall times, which repeat when the clock goes back; around a change they no longer order as instants do.
    if (clock === "local" && [-day, day].some(step => new Date(time + step).getTimezoneOffset() !== new Date(time).getTimezoneOffset()))
      return unsupported("LOCAL_DATETIME_RULE_AT_CLOCK_CHANGE");
    try { return Math.round((excelDate(new Date(time), clock) ?? unsupported("UNSUPPORTED_DATETIME_RULE_LITERAL")) * day); }
    catch (error) { if (!(error instanceof RangeError)) throw error; return unsupported("UNSUPPORTED_DATETIME_RULE_LITERAL"); }
  };
  const date = (value: string | number | boolean): number => {
    if (typeof value === "boolean" || typeof value === "number" && !Number.isSafeInteger(value)) return unsupported("UNSUPPORTED_DATETIME_RULE_LITERAL");
    if (typeof value === "number") return instant(value);
    // CanopyX reads ISO dates and times without a zone as UTC.
    const zoned = /^\d{4}-\d\d-\d\d$/.test(value) ? value + "T00:00Z" : /T[\d:.]+$/.test(value) ? value + "Z" : value;
    try {
      const captured = datetime(zoned, "typed", clock);
      return captured instanceof Date ? instant(captured.getTime()) : unsupported("UNSUPPORTED_DATETIME_RULE_LITERAL");
    } catch (error) { if (!(error instanceof TypeError)) throw error; return unsupported("UNSUPPORTED_DATETIME_RULE_LITERAL"); }
  };
  const kindOf = (index: number, type: string | undefined): "number" | "date" | "text" | undefined => {
    const kind = request.columns[index]!.kind, natural = kind === "datetime" ? "date" : kind === "number" ? "number" : undefined;
    if (type !== undefined && type !== natural && !(type === "text" && natural === undefined)) return unsupported("UNSUPPORTED_RULE_TYPE:" + type);
    if (natural === "date" && options.datetime === "text") return unsupported("DATETIME_RULE_REQUIRES_TYPED_DATES");
    return natural ?? (type === "text" ? "text" : undefined);
  };
  const leaf = (input: CanopyRuleFilter): string => {
    if (++predicates > 64) return unsupported("RULE_PREDICATE_LIMIT");
    const fields = ["column", "operator", "values", "valueColumn", "type", "caseSensitive", "culture"] as const, filter = captureFields(input, fields);
    if (Object.keys(filter).some(key => !(fields as readonly string[]).includes(key))) return unsupported("UNSUPPORTED_RULE_FILTER_OPTIONS");
    const { operator } = filter, index = ruleColumn(context, filter.column), cell = reference(index), present = "NOT(ISBLANK(" + cell + "))";
    const kind = kindOf(index, filter.type), typed = kind === "number" || kind === "date";
    operand(index, kind);
    const values = filter.values ?? [];
    if (!Array.isArray(values) || values.length > 1000) throw new TypeError("Canopy rule values must be a bounded array.");
    if (values.some(value => typeof value !== "string" && typeof value !== "number" && typeof value !== "boolean")) throw new TypeError("Canopy rule values must be portable scalars.");
    if (operator === "isNull" || operator === "isNotNull") {
      if (values.length || filter.valueColumn !== undefined) return unsupported("UNSUPPORTED_NULL_RULE_OPERANDS");
      return operator === "isNull" ? "ISBLANK(" + cell + ")" : present;
    }
    const expect = (count: number): void => { if (values.length !== count) unsupported("UNSUPPORTED_RULE_FILTER:" + operator); };
    const scalar = (value: string | number | boolean): number => kind === "date" ? date(value) : numeric(value);
    // A culture matters only where text is parsed or compared by its rules.
    if (filter.culture !== undefined && (!typed || values.some(value => typeof value === "string"))) return unsupported("UNSUPPORTED_RULE_CULTURE");
    const exact = filter.caseSensitive === true, folded = (value: string, pattern?: boolean): string => exact ? cell : foldedCell(cell, fold(value), pattern);
    const literal = (value: string): string => textLiteral(exact ? value : fold(value));
    /** Text tests over two text expressions; every caller has already established that both sides are text. */
    const textTest = (operation: string, left: string, right: string, ...lengths: readonly string[]): string | undefined => {
      // Excel counts an emoji as one character while it opens a file and as two later, so a literal can have two lengths.
      const part = (name: string): string => joinTerms("OR", [...new Set(lengths)].map(length => "EXACT(" + name + "(" + left + "," + length + ")," + right + ")"));
      switch (operation) {
        case "eq": return "EXACT(" + left + "," + right + ")";
        case "ne": return "NOT(EXACT(" + left + "," + right + "))";
        case "contains": return "ISNUMBER(FIND(" + right + "," + left + "))";
        case "notContains": return "ISERROR(FIND(" + right + "," + left + "))";
        case "startsWith": return part("LEFT");
        case "endsWith": return part("RIGHT");
        default: return undefined;
      }
    };
    if (operator === "olderThan" || operator === "withinLast") {
      expect(1);
      if (kind !== "date") return unsupported("UNSUPPORTED_RELATIVE_RULE_COLUMN");
      const now = request.formatContext?.now, days = values[0];
      if (now === undefined) return unsupported("RELATIVE_RULE_REQUIRES_NOW");
      if (!Number.isFinite(now) || typeof days !== "number" || !(days >= 0)) throw new TypeError("Canopy relative dates need a captured instant and a number of days.");
      // Dates have whole milliseconds, so rounding the boundary up keeps both comparisons exact.
      const start = Math.ceil(now - days * day), bound = String((clock === "utc" ? new Date(start).getUTCFullYear() : new Date(start).getFullYear()) < 1900 ? 0 : instant(start));
      return "AND(" + present + "," + isDate(cell) + "," + (operator === "olderThan" ? milliseconds(cell) + "<" + bound : milliseconds(cell) + ">=" + bound + "," + milliseconds(cell) + "<=" + String(instant(Math.floor(now)))) + ")";
    }
    if (filter.valueColumn !== undefined) {
      expect(0);
      const other = ruleColumn(context, filter.valueColumn), right = reference(other), otherKind = kindOf(other, filter.type);
      if (kind !== otherKind || kind === "date" && clock === "local") return unsupported("UNSUPPORTED_RULE_COLUMN_COMPARISON");
      operand(other, typed ? otherKind : "text"); if (!typed) operand(index, "text");
      if (typed) {
        const operation = comparisons[operator];
        return operation ? "AND(" + (kind === "date" ? isDate(cell) + "," + isDate(right) : "ISNUMBER(" + cell + "),ISNUMBER(" + right + ")") + "," + (kind === "date" ? milliseconds(cell) + operation + milliseconds(right) : cell + operation + right) + ")" : unsupported("UNSUPPORTED_RULE_FILTER:" + operator);
      }
      // Excel cannot say whether two cells hold only letters it folds as CanopyX does.
      if (!exact) return unsupported("UNSUPPORTED_RULE_TEXT_CASE");
      const test = textTest(operator, cell, right, "LEN(" + right + ")");
      return test ? "AND(" + isText(cell) + "," + isText(right) + "," + test + ")" : unsupported("UNSUPPORTED_RULE_FILTER:" + operator);
    }
    if (typed) {
      const compare = (operation: string, value: string | number | boolean): string => (kind === "date" ? milliseconds(cell) : cell) + operation + String(scalar(value));
      const guarded = (test: string): string => "AND(" + present + "," + (kind === "date" ? isDate(cell) : "ISNUMBER(" + cell + ")") + "," + test + ")";
      if (operator === "between" || operator === "betweenExclusive") {
        expect(2);
        const strict = operator === "betweenExclusive";
        return guarded(compare(strict ? ">" : ">=", values[0]!) + "," + compare(strict ? "<" : "<=", values[1]!));
      }
      if (operator === "in" || operator === "notIn") {
        if (!values.length) expect(1);
        return guarded(operator === "in" ? joinTerms("OR", values.map(value => compare("=", value))) : joinTerms("AND", values.map(value => compare("<>", value))));
      }
      const operation = comparisons[operator];
      if (!operation) return unsupported("UNSUPPORTED_RULE_FILTER:" + operator);
      expect(1);
      return guarded(compare(operation, values[0]!));
    }
    /** Equality in a text column also compares the raw type, as CanopyX does. */
    const equality = (value: string | number | boolean, same: boolean): string => {
      if (kind === "text") value = String(value);
      const test = typeof value === "string" ? "ISTEXT" : typeof value === "boolean" ? "ISLOGICAL" : "ISNUMBER", sameType = test + "(" + cell + ")";
      const comparison = typeof value === "string" ? textTest(same ? "eq" : "ne", folded(value), literal(value), "")!
        : cell + (same ? "=" : "<>") + (typeof value === "boolean" ? value ? "TRUE" : "FALSE" : String(numeric(value)));
      if (kind === "text") return "AND(" + isText(cell) + "," + comparison + ")";
      return same ? "AND(" + present + "," + sameType + "," + comparison + ")" : "AND(" + present + ",OR(NOT(" + sameType + ")," + comparison + "))";
    };
    if (operator === "eq" || operator === "ne") { expect(1); return equality(values[0]!, operator === "eq"); }
    if (operator === "in" || operator === "notIn") {
      if (!values.length) expect(1);
      return operator === "in" ? joinTerms("OR", values.map(value => equality(value, true))) : joinTerms("AND", values.map(value => equality(value, false)));
    }
    if (comparisons[operator] || operator === "between" || operator === "betweenExclusive") return unsupported("UNSUPPORTED_TEXT_RULE_COMPARISON");
    expect(1);
    let operation = operator, value = String(values[0]);
    if (operator === "like" || operator === "notLike") {
      // A pattern with stars only at its ends is a plain text test; Excel has no case-exact wildcard for the rest.
      const body = value.replace(/^\*+/, "").replace(/\*+$/, ""), leading = value.startsWith("*"), trailing = value.endsWith("*");
      if (/[*?]/.test(body)) return unsupported("UNSUPPORTED_RULE_PATTERN");
      operation = leading && trailing ? "contains" : leading ? "endsWith" : trailing ? "startsWith" : "eq"; value = body;
    }
    const test = textTest(operation, folded(value, operator === "like" || operator === "notLike"), literal(value), String(value.length), String([...value].length));
    if (!test) return unsupported("UNSUPPORTED_RULE_FILTER:" + operator);
    operand(index, "text");
    return "AND(" + isText(cell) + "," + (operator === "notLike" ? "NOT(" + test + ")" : test) + ")";
  };
  const typedLeaf = (filter: CanopyRuleFilter): Test => {
    const formula = leaf(filter), index = request.columns.findIndex(column => column.id === filter.column);
    return { formula, numbers: new Set(filter.operator !== "isNull" && filter.operator !== "isNotNull" && request.columns[index]!.kind !== "text" ? [index] : []) };
  };
  const visit = (input: CanopyRulePredicate, depth: number): Test => {
    if (depth > 8 || ++groups > 64) return unsupported("RULE_PREDICATE_LIMIT");
    if (!input || typeof input !== "object") throw new TypeError("Canopy rule predicate must be an object.");
    const captured = captureFields(input, ["operator", "filters", "groups"]);
    if (captured.operator !== "and" && captured.operator !== "or" && captured.operator !== "none") return unsupported("UNSUPPORTED_RULE_BOOLEAN:" + captured.operator);
    const filters: readonly CanopyRuleFilter[] = captured.filters ?? [], nested: readonly CanopyRulePredicate[] = captured.groups ?? [];
    if (!Array.isArray(filters) || !Array.isArray(nested)) throw new TypeError("Canopy predicate filters and groups must be arrays.");
    const scope = captured.operator === "none" ? new Map<number, OperandKind | undefined>() : undefined;
    if (scope) scopes.push(scope);
    const tests = [...filters.map(typedLeaf), ...nested.map(group => visit(group, depth + 1))], terms = tests.map(test => test.formula);
    if (!terms.length) return unsupported("EMPTY_RULE_PREDICATE");
    if (scope) {
      scopes.pop();
      return { formula: joinTerms("AND", [...operandGuards(scope, reference), "NOT(OR(" + terms.join(",") + "))"]), numbers: new Set() };
    }
    return { formula: captured.operator.toUpperCase() + "(" + terms.join(",") + ")",
      numbers: new Set(captured.operator === "and" || tests.length === 1 ? tests.flatMap(test => [...test.numbers]) : []) };
  };
  const { formula, numbers } = visit(root, 1);
  return { formula: checkFormula(formula), operands, numbers };
}
