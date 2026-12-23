import { groupedReport } from "../../core/grouped-report.js";
import type { GroupedReportSource, GroupedReportLevel, GroupedReportTotals } from "../../core/grouped-report.js";
import type { CellValue, ExportLimits, ExportValue } from "../../core/index.js";
import { checkAbort } from "../../core/iteration.js";
import { createTotals } from "../../internal/totals.js";
import type { TotalOperation } from "../../internal/totals.js";
import { captureFields } from "../../internal/capture.js";
import { canopyInstant, datetime } from "./dates.js";
import { canopyIdentityValue } from "./source.js";
import type { CanopyCapture, CanopyDiagnostic, CanopyExport, CanopyExportGroup, CanopyFormat, CanopySourceOptions } from "./types.js";

interface Range {
  readonly offset: number;
  readonly end: number;
  readonly value: CellValue;
  readonly instant: number | string | undefined;
  readonly text: string;
}
const identity = (value: CellValue): string => value instanceof Date ? "date:" + value.getTime() : typeof value + ":" + String(value);
const scalar = canopyIdentityValue;
const instant = (value: CellValue): number | string | undefined => typeof value === "string" || value instanceof Date ? canopyInstant(value) : undefined;

/** Validate captured ranges, then use the owned grouping factory and its existing writers.
 * Only ranges, labels and captured totals are retained; no detail body is buffered. */
export function canopyGrouped(source: CanopyExport, request: CanopyCapture["request"], options: CanopySourceOptions,
  limits: ExportLimits | undefined, report: (diagnostic: CanopyDiagnostic) => void, format: CanopyFormat): GroupedReportSource | undefined {
  const input = request.grouping;
  if (input === undefined) return undefined; // query.groupBy never manufactures a group snapshot.
  if (request.values !== "raw") { report({ code: "GROUPING_REQUIRES_RAW_VALUES" }); return undefined; }
  if (source.rowCount === null) throw new TypeError("Captured grouping requires its exact scope recordCount.");
  const grouping = captureFields(input, ["levels", "aggregates", "totals", "groups"]);
  if (!Array.isArray(grouping.levels) || grouping.levels.length < 1 || grouping.levels.length > 4 || !Array.isArray(grouping.aggregates) || !Array.isArray(grouping.groups))
    throw new TypeError("Canopy grouping needs one through four levels, aggregates and ordered groups.");
  const levels = grouping.levels.map(level => Object.freeze(captureFields(level, ["column", "direction", "title", "bucket"])));
  if (levels.some(level => typeof level.column !== "string" || !level.column || level.direction !== "asc" && level.direction !== "desc") ||
      new Set(levels.map(level => level.column)).size !== levels.length) throw new TypeError("Canopy grouping levels need unique stable columns and directions.");
  if (levels.some(({ bucket }) => bucket !== undefined && (!bucket || typeof bucket !== "object" || Array.isArray(bucket))))
    throw new TypeError("Canopy group bucket metadata must be an object.");
  const levelColumns = levels.map(level => source.columns.findIndex(column => column.key === level.column));
  const levelDates = levels.map(level => request.columns.some(column => column.id === level.column && column.kind === "datetime"));
  const declarations = grouping.aggregates.map(aggregate => Object.freeze(captureFields(aggregate, ["id", "column", "operation", "label"])));
  const ids = new Set<string>(), totals: Record<string, TotalOperation> = Object.create(null);
  const operations: Readonly<Record<string, TotalOperation>> = { sum: "sum", count: "count", average: "average", minimum: "min", maximum: "max" };
  for (const aggregate of declarations) {
    if (typeof aggregate.id !== "string" || !aggregate.id || ids.has(aggregate.id)) throw new TypeError("Canopy aggregate IDs must be unique nonempty strings.");
    ids.add(aggregate.id);
    const column = source.columns.find(column => column.key === aggregate.column);
    if (!column || column.type !== "number") throw new TypeError("Canopy aggregate declarations require an exported raw numeric column.");
    if (Object.hasOwn(totals, aggregate.column)) throw new TypeError("The grouped report supports one aggregate operation per column.");
    const operation = operations[aggregate.operation];
    if (operation === undefined) { report({ code: "UNSUPPORTED_GROUP_AGGREGATE:" + aggregate.operation, columnId: aggregate.column }); return undefined; }
    totals[aggregate.column] = operation;
  }
  // Reuse the canonical operation validator rather than implementing aggregate semantics here.
  createTotals(source.columns, totals);
  const expected = (input: Readonly<Record<string, number | null>>): Readonly<Record<string, number | null>> => {
    if (!input || typeof input !== "object" || Array.isArray(input)) throw new TypeError("Canopy aggregate values must be an ID-keyed object.");
    const snapshot = { ...input };
    if (Object.keys(snapshot).some(key => !ids.has(key)) || declarations.some(aggregate => !Object.hasOwn(snapshot, aggregate.id)))
      throw new TypeError("Canopy aggregate values must reference exactly the captured declarations.");
    for (const value of Object.values(snapshot)) if (value !== null && (typeof value !== "number" || !Number.isFinite(value)))
      throw new TypeError("Canopy aggregate values must be finite numbers or null.");
    return Object.freeze(snapshot);
  };
  const grandExpected = expected(grouping.totals), byDepth: Range[][] = levels.map(() => []), labels = levels.map(() => new Map<string, string>());
  // In captured pre-order, the order in which the report opens and numbers its groups.
  const groupExpected: { readonly depth: number; readonly totals: Readonly<Record<string, number | null>> }[] = [];
  let characters = 0;
  const ranges = (inputs: readonly CanopyExportGroup[], offset: number, end: number, depth: number): void => {
    if (!Array.isArray(inputs)) throw new TypeError("Canopy groups must be ordered arrays.");
    let cursor = offset;
    const keys = new Set<string>(), values = new Set<string>();
    for (const input of inputs) {
      const group = captureFields(input, ["key", "value", "text", "offset", "count", "aggregates", "groups"]);
      if (!group || typeof group.key !== "string" || keys.has(group.key) || !Number.isSafeInteger(group.offset) || !Number.isSafeInteger(group.count) ||
          group.count <= 0 || group.offset !== cursor || group.count > end - group.offset)
        throw new TypeError("Canopy group ranges must be nonempty contiguous half-open partitions within their parent.");
      if (group.value !== null && !["string", "number", "boolean"].includes(typeof group.value) ||
          typeof group.value === "number" && !Number.isFinite(group.value))
        throw new TypeError("Canopy group values must be portable finite scalars.");
      const value = format === "xlsx" && levelDates[depth] && levels[depth]!.bucket === undefined && typeof group.value === "string"
        ? datetime(group.value, options.datetime ?? "preserve", options.xlsx?.dateMode ?? request.timeZone) : group.value;
      const key = identity(value), text = group.text ?? String(group.value ?? "");
      if (typeof text !== "string" || values.has(key)) throw new TypeError("A Canopy group key cannot recur within the same parent.");
      const previousLabel = labels[depth]!.get(key);
      if (previousLabel !== undefined && previousLabel !== text) throw new TypeError("The same grouping value needs consistent captured text at one level.");
      labels[depth]!.set(key, text); keys.add(group.key); values.add(key);
      if (groupExpected.push({ depth, totals: expected(group.aggregates) }) > 1000 || (characters += group.key.length + key.length + text.length) > 1000000)
        throw new RangeError("Canopy group metadata exceeds the existing bounded report profile.");
      const next = group.offset + group.count;
      byDepth[depth]!.push(Object.freeze({ offset: group.offset, end: next, value, text,
        instant: levelDates[depth] && levels[depth]!.bucket === undefined ? instant(value) : undefined }));
      if (depth + 1 < levels.length) ranges(group.groups ?? [], group.offset, next, depth + 1);
      else if (group.groups !== undefined && group.groups.length) throw new TypeError("Canopy nested groups exceed their declared levels.");
      cursor = next;
    }
    if (cursor !== end) throw new TypeError("Canopy grouping does not cover its complete exported detail range.");
  };
  ranges(grouping.groups, 0, source.rowCount, 0);
  const indexes = levels.map(() => 0);
  const at = (depth: number, row: number): Range => {
    const list = byDepth[depth]!;
    while (list[indexes[depth]!] && list[indexes[depth]!]!.end <= row) indexes[depth] = indexes[depth]! + 1;
    const range = list[indexes[depth]!]!;
    if (!range || row < range.offset || row >= range.end) throw new TypeError("A detail row is outside its captured Canopy grouping.");
    return range;
  };
  const positions = declarations.map(declaration => source.columns.findIndex(column => column.key === declaration.column));
  // The grid shows the captured totals, so every writer reports them; the consumed rows only confirm that they belong to them.
  // Inline summaries add exactly as the report does. A hosted summary may add in a store's order and arithmetic.
  // It may also combine the grand average from the first level's averages, so those groups' sums are kept.
  const firstLevel = declarations.map(() => ({ groups: 0, sums: 0 }));
  const verifiedTotals: GroupedReportTotals = (aggregates, groupIndex) => {
    const group = groupIndex === undefined ? undefined : groupExpected[groupIndex]!, expected = group?.totals ?? grandExpected, verified = source.columns.map((): number | null => null);
    for (const [index, declaration] of declarations.entries()) {
      const position = positions[index]!, actual = aggregates[position]!, declared = expected[declaration.id]!;
      // Without numeric inputs a total is blank; a store's empty sum may also be zero.
      const matches = actual.count === 0 && actual.operation !== "count" ? declared === null || declared === 0 && actual.operation === "sum"
        : declared !== null && (group ? actual.matches(declared) : actual.matches(declared, firstLevel[index]!.groups, firstLevel[index]!.sums));
      if (!matches) throw new TypeError("Canopy captured aggregate differs from its consumed rows: " + declaration.id + ".");
      verified[position] = declared;
      if (group?.depth === 0 && actual.operation === "average" && actual.count) {
        firstLevel[index]!.groups++; firstLevel[index]!.sums += Math.abs(actual.value()! * actual.count);
      }
    }
    return verified;
  };
  async function* rows(): AsyncGenerator<readonly ExportValue[]> {
    let index = 0;
    for await (const values of source.rows()) {
      checkAbort(options.signal);
      for (let depth = 0; depth < levels.length; depth++) {
        const range = at(depth, index), column = levelColumns[depth]!;
        // The producer has already applied its bucket policy. A raw detail is only comparable to a nonbucket key.
        if (column >= 0 && levels[depth]!.bucket === undefined) {
          const value = scalar(values[column]);
          if (value !== range.value) {
            const time = levelDates[depth] ? instant(value) : undefined;
            if (time === undefined || time !== range.instant)
              throw new TypeError("Canopy detail value disagrees with its captured group range.");
          }
        }
      }
      index++;
      yield values;
    }
  }
  // The factory's hidden fields keep raw group identity separate from projected
  // detail labels. Never override a declared output column's value getter.
  const groupKeys = new Set([...source.columns.map(column => column.key), ...levels.map(level => level.column)]);
  const groupBy: GroupedReportLevel<readonly ExportValue[]>[] = levels.map((level, depth) => {
    const column = levelColumns[depth]!;
    let key = level.column;
    if (column >= 0) {
      do { key += "#raw"; } while (groupKeys.has(key));
      groupKeys.add(key);
    }
    return { key,
      value: (_row: readonly ExportValue[], context: { rowIndex: number }) => at(depth, context.rowIndex).value,
      label: (value: CellValue) => labels[depth]!.get(identity(value)) ?? String(value ?? "") };
  });
  const sourceLimits = limits === undefined ? undefined : {
    ...(limits.maxRows === undefined ? {} : { maxRows: limits.maxRows }),
    ...(limits.maxCells === undefined ? {} : { maxCells: limits.maxCells }),
    ...(limits.maxTextCharacters === undefined ? {} : { maxTextCharacters: limits.maxTextCharacters })
  };
  return groupedReport(rows(), { columns: source.columns, groupBy, totals,
    ...(options.signal === undefined ? {} : { signal: options.signal }), ...(sourceLimits === undefined ? {} : { limits: sourceLimits }) }, verifiedTotals);
}
