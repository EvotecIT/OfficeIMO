import { checkAbort, pause, rowsFromBatches, taskYieldDue } from "../../core/iteration.js";
import { ExportBudget } from "../../core/limits.js";
import type { Column, ExportValue } from "../../core/index.js";
import { captureFields } from "../../internal/capture.js";
import { columnOptionFields, copyColumns } from "../../internal/rows.js";
import { array, call, indexes, member } from "./api.js";
import { headings, text, value } from "./headings.js";
import type { DataTablesApi, DataTablesExport, DataTablesExportOptions, DataTablesHost, DataTablesOptions } from "./types.js";

function safeOptions(options: DataTablesExportOptions): DataTablesExportOptions {
  options = captureFields(options, ["rows", "columns", "modifier", "orthogonal", "stripHtml", "stripNewlines", "decodeEntities", "escapeExcelFormula", "trim", "format", "customizeData"]);
  const format = options.format && captureFields(options.format, ["header", "footer", "body"]), customize = options.customizeData;
  return { ...options, ...(format ? { format: {
    ...(format.header ? { header: (v: unknown, c: number, n: unknown) => value(format.header!(v, c, n)) } : {}),
    ...(format.footer ? { footer: (v: unknown, c: number, n: unknown) => value(format.footer!(v, c, n)) } : {}),
    ...(format.body ? { body: (v: unknown, r: number, c: number, n: unknown) => value(format.body!(v, r, c, n)) } : {})
  } } : {}), ...(customize ? { customizeData: (data: unknown) => {
    const result: unknown = customize(data);
    // Buttons ignores synchronous return values; only asynchronous callbacks violate this contract.
    if (typeof member(result, "then") === "function") value(result);
  } } : {}) };
}

/** Buttons builds the heading structures before customizeData runs; carry changed leaf labels into their bottom row. */
function customizedStructure(structure: unknown, before: readonly unknown[] | undefined, after: readonly unknown[], kind: string): unknown {
  if (!before || !Array.isArray(structure) || !structure.length) return structure;
  const changed = after.map((label, index) => !Object.is(label, before[index]));
  if (!changed.some(Boolean)) return structure;
  return structure.map((row: unknown, level: number) => !Array.isArray(row) ? row : row.map((cell: unknown, index: number) => {
    if (cell == null || level + (Number(member(cell, "rowspan")) || 1) !== structure.length) return cell;
    const span = Number(member(cell, "colspan")) || 1;
    if (!changed.slice(index, index + span).some(Boolean)) return cell;
    if (span !== 1) throw new TypeError("customizeData cannot change one column of a spanning " + kind + " cell.");
    return { ...(cell as object), title: after[index] };
  }));
}

/** Distinct leaf labels can move around duplicate columns that keep their original slots. */
function reorderedSources(before: readonly unknown[] | undefined, after: readonly unknown[]): number[] | undefined {
  if (!before || before.length !== after.length) return undefined;
  const indexes = new Map<unknown, number>();
  for (const [index, label] of before.entries()) indexes.set(label, indexes.has(label) ? -1 : index);
  const sources = after.map((label, index) => {
    const source = indexes.get(label);
    return source === -1 && Object.is(before[index], label) ? index : source ?? -1;
  });
  return sources.every(source => source >= 0) && new Set(sources).size === sources.length && sources.some((source, index) => source !== index) ? sources : undefined;
}

interface DuplicateRow {
  readonly index: number;
  readonly values: readonly unknown[];
  readonly order: string;
}
interface DuplicateContentGroup {
  readonly rows: DuplicateRow[];
  order: string | null;
}

/** Match copied rows independently of output order before interpreting values under duplicate headings. */
function duplicateRows(body: readonly unknown[], groups: readonly (readonly number[])[], distinct: readonly number[], signal?: AbortSignal) {
  const originalCount = body.length;
  const duplicates = groups.flat(), tokens = new Map<unknown, number>();
  const retained = new WeakMap<readonly unknown[], DuplicateRow>(), originals: (DuplicateRow | undefined)[] = [];
  const rowContents = new Map<string, DuplicateContentGroup>();
  const token = (value: unknown): number => {
    const existing = tokens.get(value);
    if (existing !== undefined) return existing;
    const next = tokens.size;
    tokens.set(value, next);
    return next;
  };
  const signatures = (row: readonly unknown[], positions?: readonly number[]) => {
    const anchor = distinct.map(source => token(row[positions?.[source] ?? source])).join(",");
    const values: unknown[] = [], ordered: string[] = [], unordered: string[] = [];
    for (const group of groups) {
      const members = group.map(column => { const value = row[column]; values.push(value); return token(value); });
      ordered.push(members.join(","));
      unordered.push(members.sort((a, b) => a - b).join(","));
    }
    return { values, order: ordered.join("|"), content: anchor + "|" + unordered.join("|") };
  };
  for (const [index, row] of body.entries()) {
    checkAbort(signal);
    if (!Array.isArray(row)) continue;
    const source = signatures(row), entry = { index, values: source.values, order: source.order };
    retained.set(row, entry); originals[index] = entry;
    const group = rowContents.get(source.content);
    if (group) {
      group.rows.push(entry);
      if (group.order !== entry.order) group.order = null;
    } else rowContents.set(source.content, { rows: [entry], order: entry.order });
  }
  return (after: readonly unknown[], order: readonly number[] | undefined, headingsChanged: boolean,
    isPermutation: (before: readonly unknown[], after: readonly unknown[]) => boolean, ambiguous: () => never): void => {
    const positions = order && new Array<number>(order.length);
    if (positions) order!.forEach((source, output) => { positions[source] = output; });
    const reserved = new Set<number>(), counts = new Map<string, number>();
    let retainsOriginalPrefix = true;
    const copied = after.map((row, index) => {
      checkAbort(signal);
      const original = Array.isArray(row) ? retained.get(row) : undefined;
      if (index < originalCount && (!original || reserved.has(original.index))) retainsOriginalPrefix = false;
      if (!Array.isArray(row)) return undefined;
      if (original) { reserved.add(original.index); return undefined; }
      const current = signatures(row, positions);
      counts.set(current.content, (counts.get(current.content) ?? 0) + 1);
      return current;
    });
    // Distinct fields are editable, so only a full content group can provide copied row evidence.
    // Retained references reserve their sources before copies are considered. If several eligible
    // rows share the content but disagree on duplicate order, an exact positional match proves nothing.
    const matches = new Map<string, { readonly source: DuplicateRow; readonly indexes: ReadonlySet<number> }>();
    for (const [content, count] of counts) {
      checkAbort(signal);
      const group = rowContents.get(content);
      const eligible = group?.rows.filter(source => !reserved.has(source.index)) ?? [];
      const source = eligible[0];
      if (!source) continue;
      if (group?.order === null && eligible.some(candidate => candidate.order !== source.order)) ambiguous();
      if (count <= eligible.length) matches.set(content, { source, indexes: new Set(eligible.map(candidate => candidate.index)) });
    }
    const sameSize = after.length === originalCount;
    const canAppend = !headingsChanged && after.length > originalCount && retainsOriginalPrefix;
    const samePositions = !headingsChanged && sameSize && after.every((row, index) => {
      if (!Array.isArray(row)) return true;
      const original = retained.get(row), copy = copied[index];
      return original ? original.index === index : !copy || (matches.get(copy.content)?.indexes.has(index) ?? true);
    });
    for (const [index, row] of after.entries()) {
      checkAbort(signal);
      if (!Array.isArray(row)) continue;
      const copy = copied[index], original = retained.get(row) ?? (copy && matches.get(copy.content)?.source) ??
        (samePositions && !reserved.has(index) ? originals[index] : undefined);
      if (original) {
        const values = copy?.values ?? duplicates.map(column => row[column]);
        if (values.some((value, position) => !Object.is(value, original.values[position])) &&
          isPermutation(original.values, values)) ambiguous();
      } else if (copy) {
        // A surplus copy needs a known common order. New positional rows are safe only after
        // every original row is present by reference under the unchanged headings.
        const group = rowContents.get(copy.content);
        const verified = group ? group.order === copy.order : canAppend && index >= originalCount;
        if (!verified || (headingsChanged && order === undefined)) ambiguous();
      }
    }
  };
}

/** Equal headings cannot identify a permutation. Detect observable moves while allowing ordinary positional edits. */
function customizeWithSourceColumns(input: unknown, header: readonly unknown[], customize: (data: unknown) => void,
  metadata: readonly ("headerStructure" | "footer" | "footerStructure")[], signal: AbortSignal | undefined): void {
  const positions = new Map<unknown, number[]>();
  for (const [index, label] of header.entries()) {
    const group = positions.get(label);
    if (group) group.push(index);
    else positions.set(label, [index]);
  }
  const groups = [...positions.values()].filter(group => group.length > 1), duplicates = groups.flat();
  if (!duplicates.length) { customize(input); return; }
  const ambiguous = (): never => {
    throw new TypeError("customizeData cannot verify the order of duplicate headings; use unique headings or reorder the table's columns.");
  };
  const values = (name: typeof metadata[number]): readonly (readonly unknown[])[] => {
    const source = member(input, name);
    if (!Array.isArray(source)) return [];
    if (name === "footer") return [duplicates.map(index => source[index])];
    return source.map(row => duplicates.map(index => {
      const cell = Array.isArray(row) ? row[index] : undefined;
      return cell == null ? null : JSON.stringify([member(cell, "colspan"), member(cell, "rowspan"), text(member(cell, "title"))]);
    }));
  };
  const reordered = (before: readonly unknown[], after: readonly unknown[] | undefined): boolean => {
    if (!after) return false;
    if (isReordered(before, after)) return true;
    if (groups.length === 1) return false;
    // Detect a permutation in one set of equal headings even if another set was edited.
    let start = 0;
    for (const group of groups) {
      const end = start + group.length;
      if (isReordered(before.slice(start, end), after.slice(start, end))) return true;
      start = end;
    }
    return false;
  };
  const previousMetadata = metadata.map(values);
  const distinct = [...positions.values()].flatMap(group => group.length === 1 ? group : []);
  const verifyBody = duplicateRows(array(member(input, "body")), groups, distinct, signal);
  customize(input);
  const afterHeader = array(member(input, "header"));
  const headingsChanged = header.length !== afterHeader.length || header.some((label, index) => !Object.is(label, afterHeader[index]));
  if (duplicates.some(index => !Object.is(header[index], afterHeader[index])) && isReordered(header, afterHeader)) ambiguous();
  verifyBody(array(member(input, "body")), reorderedSources(header, afterHeader), headingsChanged, reordered, ambiguous);
  for (const [index, name] of metadata.entries()) {
    if (name === "footerStructure" && member(input, "footer") == null) continue;
    const after = values(name);
    if (previousMetadata[index]!.some((row, level) => reordered(row, after[level]))) ambiguous();
  }
}

/** A changed permutation is ambiguous even when it could have been authored as a set of value edits. */
function isReordered(before: readonly unknown[], after: readonly unknown[]): boolean {
  if (after.length !== before.length || after.every((value, index) => Object.is(value, before[index]))) return false;
  const counts = new Map<unknown, number>();
  for (const value of before) counts.set(value, (counts.get(value) ?? 0) + 1);
  for (const value of after) {
    const count = counts.get(value) ?? 0;
    if (!count) return false;
    counts.set(value, count - 1);
  }
  return true;
}

/** Capture export scope and headings, then produce values in bounded batches using public DataTables APIs. */
export function createDataTablesExport(host: DataTablesHost, table: DataTablesApi, options: DataTablesOptions = {}): DataTablesExport {
  return captureDataTablesExport(host, table, options);
}

/** @internal Writers omit source structures only when their output explicitly suppresses or replaces them. */
export function captureDataTablesExport(host: DataTablesHost, table: DataTablesApi, options: DataTablesOptions = {},
  omitted?: { readonly header?: boolean; readonly footer?: boolean }): DataTablesExport {
  options = captureFields(options, ["mode", "exportOptions", "batchRows", "maxBatchCells", "headings", "includeFooter", "serverSide", "columnOptions", "project", "signal", "limits", "onProgress"]);
  if (options.columnOptions !== undefined) {
    const columnOptions = Object.fromEntries(Object.entries(options.columnOptions).map(([index, column]) => [index,
      captureFields(column, columnOptionFields as readonly (keyof typeof column)[])]));
    options = { ...options, columnOptions };
  }
  for (const column of Object.values(options.columnOptions ?? {}))
    if ((column as { style?: unknown }).style !== undefined) throw new TypeError("Workbook-local column styles require the advanced Workbook API; use portable ExportCell presentation.");
  const mode = options.mode ?? "batched", headingMode = options.headings ?? "grouped";
  if (!["batched", "compatibility"].includes(mode)) throw new TypeError("Unknown DataTables export mode.");
  if (!["grouped", "leaf", "structured"].includes(headingMode)) throw new TypeError("Unknown DataTables heading mode.");
  if (options.serverSide !== undefined && !["reject", "loaded"].includes(options.serverSide)) throw new TypeError("Unknown server-side export policy.");
  const batchRows = options.batchRows ?? 4096, maxBatchCells = options.maxBatchCells ?? 65536;
  if (!Number.isInteger(batchRows) || batchRows < 1 || batchRows > 4096) throw new RangeError("batchRows must be between 1 and 4,096.");
  if (!Number.isSafeInteger(maxBatchCells) || maxBatchCells < 1) throw new RangeError("maxBatchCells must be a positive safe integer.");
  const signal = options.signal, projectValue = options.project, budget = new ExportBudget(options.limits);
  checkAbort(signal);
  if (member(call(table.page, "info"), "serverSide") && options.serverSide !== "loaded")
    throw new TypeError("Server-side DataTables exports require a separate full-data source or explicit serverSide: 'loaded'.");
  const config = safeOptions(options.exportOptions ?? {});
  const stripOptions = { stripHtml: true, stripNewlines: true, decodeEntities: true, trim: true, ...config };
  const stripOwner = host.Buttons, strip = member(stripOwner, "stripData");
  const stripData = typeof strip === "function" ? (strip as (input: unknown, options: unknown) => unknown).bind(stripOwner) : undefined;
  if (mode === "batched" && !config.format?.body && typeof strip !== "function")
    throw new TypeError("DataTables API requires stripData().");
  if (mode === "batched" && config.customizeData) throw new TypeError("customizeData requires compatibility mode.");
  if (config.customizeData && options.project) throw new TypeError("project cannot identify source indexes after customizeData.");
  const modifier = { search: "applied", order: "applied", ...config.modifier };
  if (member(modifier, "selected") === undefined && typeof member(member(table, "select"), "info") === "function"
    && Number(call(call(table, "rows", config.rows ?? null, { ...modifier, selected: true }), "count")) > 0)
    Object.assign(modifier, { selected: true });
  const rowIndexes = indexes(call(table, "rows", config.rows ?? null, modifier));
  const columnIndexes = indexes(call(table, "columns", config.columns ?? ""));
  if (columnIndexes.length > maxBatchCells) throw new RangeError("A selected row exceeds maxBatchCells.");
  if (new Set(rowIndexes).size !== rowIndexes.length || new Set(columnIndexes).size !== columnIndexes.length)
    throw new TypeError("DataTables export indexes must be unique.");
  let before: { header: unknown[]; footer: unknown[] | undefined } | undefined;
  const customize = config.customizeData;
  const sourceColumnOptions = columnIndexes.some(index => options.columnOptions?.[index] !== undefined);
  const data = call(table.buttons, "exportData", { ...config, modifier, ...(mode === "batched" ? { rows: [] } : {}),
    ...(customize ? { customizeData: (input: unknown) => {
      const footer = member(input, "footer");
      before = { header: [...array(member(input, "header"))], footer: footer == null ? undefined : [...array(footer)] };
      const metadata: ("headerStructure" | "footer" | "footerStructure")[] = [];
      if (!omitted?.header && headingMode !== "leaf") metadata.push("headerStructure");
      if (!omitted?.footer && options.includeFooter !== false) {
        metadata.push("footer");
        if (headingMode === "structured") metadata.push("footerStructure");
      }
      customizeWithSourceColumns(input, before.header, customize, metadata, signal);
    } } : {}) });
  const leaf = array(member(data, "header"));
  if (leaf.length !== columnIndexes.length) throw new TypeError("Export header must match the selected columns.");
  // Only structured output reaches the source structures' bottom row; leaf and grouped headings take the leaf labels.
  const structured = headingMode === "structured" && !omitted?.header;
  const sourceStructure = omitted?.header ? undefined : member(data, "headerStructure");
  const heading = headings(structured ? customizedStructure(sourceStructure, before?.header, leaf, "header") : sourceStructure,
    leaf, omitted?.header ? "leaf" : headingMode);
  const reordered = reorderedSources(before?.header, leaf);
  if (reordered && heading.rows.length > 1)
    throw new TypeError("customizeData cannot reorder columns under grouped headings; select headings: 'leaf' or reorder the table's columns.");
  // Column options and keys follow each column to its new position after a customizeData reorder. Any other heading
  // change (a rename, or a reorder with a rename) leaves no reliable source mapping for column options.
  if (before && !reordered && before.header.some((label, index) => !Object.is(label, leaf[index])) &&
    sourceColumnOptions)
    throw new TypeError("customizeData changed column headings, so columnOptions cannot be matched to columns; rename columns with columnOptions header instead.");
  const sourceColumns = reordered ? reordered.map(source => columnIndexes[source]!) : columnIndexes;
  for (const index of columnIndexes) if (member(options.columnOptions?.[index], "value") !== undefined)
    throw new TypeError("DataTables columnOptions describes columns; resolve values with project.");
  const columns: readonly Column<readonly ExportValue[]>[] = Object.freeze(copyColumns(leaf.map((label, index) => ({
    header: text(label), key: "dt:" + sourceColumns[index]!, ...options.columnOptions?.[sourceColumns[index]!],
    ...(heading.groups[index]!.length ? { groups: Object.freeze(heading.groups[index]!) } : {})
  }))).map(column => Object.freeze(column)));
  // Explicit heading overrides also apply to CSV's leaf heading.
  if (!heading.structure) heading.rows[heading.rows.length - 1] = columns.map(column => column.header);
  const headerStructure = heading.structure?.map((row, level) => Object.freeze(row.map((cell, index) => {
    if (!cell || level + (cell.rowSpan ?? 1) !== heading.structure!.length) return cell;
    const override = options.columnOptions?.[sourceColumns[index]!] ?.header;
    if ((cell.columnSpan ?? 1) > 1 && sourceColumns.slice(index, index + (cell.columnSpan ?? 1)).some(c => options.columnOptions?.[c]?.header !== undefined))
      throw new TypeError("A spanning leaf heading cannot have per-column header overrides.");
    return override === undefined ? cell : Object.freeze({ ...cell, value: override });
  })));
  const includeSourceFooter = options.includeFooter !== false && omitted?.footer !== true;
  const footerStructure = includeSourceFooter ? member(data, "footerStructure") : undefined;
  if (headingMode !== "structured" && includeSourceFooter && Array.isArray(footerStructure) && footerStructure.length > 1)
    throw new TypeError("Only a single footer row is supported; select includeFooter: false to omit it explicitly.");
  const rawFooter = includeSourceFooter ? member(data, "footer") : undefined;
  const footer = rawFooter == null ? undefined : array(rawFooter).map(value);
  if (footer && footer.length !== columns.length) throw new TypeError("Export footer must match the selected columns.");
  const footerHeading = footer && Array.isArray(footerStructure) && footerStructure.length
    ? headings(headingMode === "structured" ? customizedStructure(footerStructure, before?.footer, array(rawFooter), "footer") : footerStructure,
      footer, headingMode === "structured" ? "structured" : "grouped") : undefined;
  const body = mode === "compatibility" ? array(member(data, "body")) : undefined;
  const count = columns.length ? body?.length ?? rowIndexes.length : 0;
  budget.check("maxRows", count);
  const batchSize = columns.length ? Math.min(batchRows, Math.floor(maxBatchCells / columns.length)) : batchRows;
  const columnPositions = new Map(columnIndexes.map((index, ordinal) => [index, ordinal]));
  // Keep the public cell API context without selecting or traversing the table's rows.
  const emptyCells = mode === "batched" && count ? call(table, "cells", [], []) : undefined;
  if (emptyCells) {
    let tables = 0;
    call(emptyCells, "iterator", "table", () => { tables++; });
    if (tables !== 1) throw new TypeError("A batched export requires exactly one DataTables table.");
  }
  const rows = rowsFromBatches<readonly ExportValue[]>({ [Symbol.asyncIterator]: () => iterate() });
  async function* iterate(): AsyncGenerator<readonly (readonly ExportValue[])[]> {
    for (let first = 0; first < count; first += batchSize) {
      checkAbort(signal);
      let batch: ExportValue[][];
      if (body) {
        batch = body.slice(first, first + batchSize).map((row, ordinal) => {
          if (!Array.isArray(row) || row.length !== columns.length) throw new TypeError("Export body row must match the selected columns.");
          return row.map((cell, index) => project(cell, rowIndexes[first + ordinal] ?? first + ordinal, index, first + ordinal));
        });
      } else {
        const selectedRows = rowIndexes.slice(first, first + batchSize);
        // Public result-set operations replace the bounded cell indexes. Row selectors would
        // rescan the complete table on every batch, even with constant-time membership.
        const requested = new Array<{ row: number; column: number }>(selectedRows.length * columns.length);
        for (let row = 0, cell = 0; row < selectedRows.length; row++)
          for (const column of columnIndexes) requested[cell++] = { row: selectedRows[row]!, column };
        call(emptyCells, "pop");
        call(emptyCells, "push", requested);
        const cells = emptyCells;
        const rendered = array(call(cells, "render", config.orthogonal ?? "display"));
        const positions = array(call(cells, "indexes"));
        const nodes = config.format?.body ? array(call(cells, "nodes")) : undefined;
        if (rendered.length !== selectedRows.length * columns.length || positions.length !== rendered.length || nodes && nodes.length > rendered.length)
          throw new TypeError("The table changed or returned an incomplete export batch.");
        batch = selectedRows.map(() => new Array<ExportValue>(columns.length));
        // Validate coordinates while formatting instead of scanning every cell twice.
        // The usual ordered result needs no mapping or duplicate set. On the first
        // reordered cell, include the already accepted ordered prefix in that set.
        let rowPositions: Map<number, number> | undefined, seen: Set<number> | undefined;
        let ordinalRow = 0, ordinalColumn = 0;
        for (let cell = 0; cell < rendered.length; cell++) {
          checkAbort(signal);
          const rowIndex = member(positions[cell], "row"), columnIndex = member(positions[cell], "column");
          if (!seen && (rowIndex !== requested[cell]!.row || columnIndex !== requested[cell]!.column)) {
            rowPositions = new Map(selectedRows.map((index, ordinal) => [index, ordinal]));
            seen = new Set<number>();
            for (let accepted = 0; accepted < cell; accepted++) seen.add(accepted);
          }
          const row = seen ? rowPositions!.get(rowIndex as number) : ordinalRow;
          const column = seen ? columnPositions.get(columnIndex as number) : ordinalColumn;
          if (row === undefined || column === undefined || seen?.has(row * columns.length + column)) throw new TypeError("Invalid DataTables cell indexes.");
          seen?.add(row * columns.length + column);
          let node = nodes?.[cell];
          if (nodes && nodes.length !== rendered.length) {
            // nodes() omits deferred cells without DOM nodes. Resolve each coordinate
            // through the same bounded result set so compacted nodes cannot shift rows.
            call(cells, "pop");
            call(cells, "push", [{ row: rowIndex, column: columnIndex }]);
            const exact = array(call(cells, "nodes"));
            if (exact.length > 1) throw new TypeError("Invalid DataTables cell nodes.");
            node = exact[0];
          }
          const formatted = config.format?.body ? config.format.body(rendered[cell], rowIndex as number, columnIndex as number, node)
            : stripData!(rendered[cell], stripOptions);
          batch[row]![column] = project(formatted, rowIndex as number, column, first + row);
          if (++ordinalColumn === columns.length) { ordinalColumn = 0; ordinalRow++; }
          if ((cell & 127) === 127 && taskYieldDue()) { await pause(); checkAbort(signal); }
        }
      }
      checkAbort(signal); yield batch;
      if (taskYieldDue()) { await pause(); checkAbort(signal); }
    }
  }
  function project(input: unknown, rowIndex: number, column: number, rowOrdinal: number): ExportValue {
    checkAbort(signal);
    const scalar = value(input);
    return projectValue ? value(projectValue(scalar, { sourceRowIndex: rowIndex, sourceColumnIndex: columnIndexes[column]!, rowIndex: rowOrdinal, columnIndex: column })) : scalar;
  }
  return Object.freeze({ columns, headers: Object.freeze(heading.rows.map(row => Object.freeze(row))),
    footer: footer ? Object.freeze(footer) : undefined,
    ...(headerStructure ? { headerStructure: Object.freeze(headerStructure) } : {}),
    ...(footerHeading?.structure ? { footerStructure: footerHeading.structure } : {}), rowCount: count, rows });
}
