import { checkAbort, consumeRows, inputRows, pause, taskYieldDue } from "../core/iteration.js";
import { ChunkedTextSink, BlobByteSink } from "../core/sinks.js";
import { OfficeIMOError } from "../core/errors.js";
import { notifyProgress, notifySynchronously } from "../core/progress.js";
import type { CellValue } from "../core/index.js";
import { copyColumns, createRowProjector } from "../internal/rows.js";
import { EntryWriter } from "../zip/entry.js";
import type { ZipEntry } from "../zip/index.js";
import type { PreparedEntry } from "../zip/entry.js";
import { xmlDeclaration } from "../xml/index.js";
import { officeRelationshipsNamespace } from "../opc/index.js";
import { Cell, cellText, columnName, inlineText, excelDate, copyValue } from "./values.js";
import { spreadsheetNamespace, colorArgb, validateStylePatch, copyStylePatch } from "./styles.js";
import type { Workbook } from "./workbook.js";
import type { SheetOptions, XlsxRows, XlsxColumn } from "./types.js";
import type { RowStyleContext, RowOutline } from "./types.js";
import type { CellStyle } from "./styles.js";
import type { TableDefinition } from "./table.js";
import { copyHyperlink, copyImage, hyperlinksXml, cellPosition } from "./attachments.js";
import type { Hyperlink, WorksheetImage } from "./attachments.js";
import { ExportCell, assertScalar } from "../core/presentation.js";
import type { ExportValue } from "../core/presentation.js";
import { ReportLayout, ComputedTotal, printXml } from "./layout.js";
import { cleanXml } from "../xml/index.js";
import { ConditionalFormats, prepareConditionalFormats } from "./conditional-formatting.js";
import type { PreparedRule } from "./conditional-formatting.js";
import { isDate } from "../core/dates.js";
import type { WorksheetChart } from "./chart-types.js";
import type { RegisteredChart } from "./charts.js";
import type { MergeRegions } from "./regions.js";
import { FormulaCell, formulaXml, isSubtotalFormula } from "./formula.js";
import { prepareDataValidations, dataValidationsXml } from "./validation.js";
import type { PreparedValidations } from "./validation.js";
import { qualifiedCell, qualifiedColumnRange, resolveDataColumn } from "./ranges.js";
import type { PreparedChartBinding } from "./chart-bindings.js";
import { dataRowRanges, dataRowCount } from "./data-row-ranges.js";

import { captureColumnOutlines, columnOutlineMap, validateOutlinePositions } from "./outlines.js";

const maximumHyperlinks = 65530;
const builtInColumnTypes = new Set(["string", "number", "boolean", "date"]);
type WorksheetKind = "report" | "resolved-report" | "text-overflow" | "chart-data";
function checkHyperlinkCount(count: number): void {
  if (count > maximumHyperlinks) throw new RangeError("Excel supports at most 65,530 hyperlinks per worksheet; split the sheet.");
}

/** Worksheet rows are written once in order; the model retains compressed output rather than source data. */
export class Worksheet<T = never> {
  private readonly columns: readonly XlsxColumn[];
  private readonly project: ReturnType<typeof createRowProjector>;
  /** Final unique workbook name, captured before row projection begins. */
  readonly name: string;
  private readonly declared: { column: XlsxColumn; letter: string; style: number; dateStyle: number; headerStyle: number }[];
  private readonly options: SheetOptions;
  private entry: EntryWriter | ZipEntry | undefined;
  private completion: Promise<void> | undefined;
  private prepared: PreparedEntry | undefined;
  private buffer: ChunkedTextSink | undefined;
  private readonly output = new BlobByteSink();
  private started = false;
  private busy = false;
  private failed = false;
  private error: unknown;
  private count = 0;
  private readonly headerRows: number;
  private readonly layout: ReportLayout;
  private completedRegions: MergeRegions | undefined;
  private readonly titleStyle: number;
  private pending: string[][] = [];
  private pendingCharacters = 0;
  private reservedLayout = false;
  private readonly internalLinks: { cell: string; location: string }[] = [];
  // Evicted entries become holes and are compacted in one pass when the links are read, keeping eviction O(1).
  private links: (Hyperlink | undefined)[] = [];
  private evictedLinks = 0;
  private readonly linkedCells = new Set<string>();
  /** Indexes in `links` of data-cell links that `hyperlinkOverflow: "drop"` may give up, in row order. */
  private droppable: number[] = [];
  private readonly droppableLinks = new WeakSet<Hyperlink>();
  private droppedLinks = 0;
  private readonly pictures: WorksheetImage[] = [];
  private readonly nativeCharts: RegisteredChart[] = [];
  private readonly conditional: ConditionalFormats;
  private completed = false;
  private readonly chartSources: PreparedChartBinding[] = [];
  private constructor(private readonly book: Workbook, name: string | (() => string), options: SheetOptions, private readonly table?: TableDefinition, private readonly kind: WorksheetKind = "report", conditional: readonly PreparedRule[] = [], private readonly validations: PreparedValidations = { rules: [], count: 0, textCharacters: 0 }) {
    this.columns = copyColumns(options.columns ?? [], true).map(c => Object.freeze(c));
    const alternate = options.alternatingRowStyle;
    this.options = { ...options, ...(options.autoSize ? { autoSize: { ...options.autoSize } } : {}),
      ...(options.mergedCells ? { mergedCells: [...options.mergedCells] } : {}),
      ...(options.title ? { title: { ...options.title, ...(options.title.style ? { style: copyStylePatch(options.title.style) } : {}) } } : {}),
      ...(options.print ? { print: { ...options.print, ...(options.print.margins ? { margins: { ...options.print.margins } } : {}) } } : {}),
      ...(options.footer ? { footer: { ...options.footer, ...(options.footer.values ? { values: options.footer.values.map(copyValue) as NonNullable<SheetOptions["footer"]>["values"] & {} } : {}), ...(options.footer.totals ? { totals: { ...options.footer.totals } } : {}), ...(options.footer.style ? { style: copyStylePatch(options.footer.style) } : {}) } } : {}),
      ...(alternate ? { alternatingRowStyle: copyStylePatch(alternate) } : {}) };
    this.layout = new ReportLayout(this.columns, this.options, book.settings.invalidCharacterPolicy, book.settings.limits?.maxMergedRanges ?? 10000, book.settings.limits?.maxBufferedCells ?? 100000);
    this.headerRows = this.layout.headerRows;
    for (const link of options.hyperlinks ?? []) {
      const copied = copyHyperlink(link, book.settings.invalidCharacterPolicy);
      this.links.push(copied); this.linkedCells.add(copied.cell);
    }
    book.checkLinks(this.links.length);
    // Application getters may allocate an overflow sheet while metadata is captured.
    // Resolve the name only after those callbacks, before binding any row context.
    this.name = typeof name === "function" ? name() : name;
    this.project = createRowProjector(this.columns, { sheetName: this.name, firstDataRow: this.headerRows + 1 }, book.settings.signal, book.valueValidator);
    const styles = book.styles, { title, footer, alternatingRowStyle, headerStyle, headerWrap, boldHeader, headerFill, headerBorder } = this.options;
    const registered = styles.registerWorksheetStyles(() => {
      const titleStyle = title ? styles.compose(styles.compose(0, { font: { bold: true, size: 18 } }), title.style ?? {}) : 0;
      if (footer?.style) styles.compose(0, footer.style);
      if (alternatingRowStyle !== undefined) styles.compose(0, alternatingRowStyle);
      const declared = this.columns.map((column, i) => ({ column, letter: columnName(i + 1),
        style: styles.forColumn(column), dateStyle: styles.forColumn(column, false, undefined, true),
        headerStyle: this.headerRows ? headerStyle ?? styles.forColumn({ header: column.header,
          ...((headerWrap ?? column.wrapText) === undefined ? {} : { wrapText: headerWrap ?? column.wrapText }),
          ...(column.alignment === undefined ? {} : { alignment: column.alignment }) }, boldHeader !== false, headerFill, false, headerBorder) : 0
      }));
      // Differential registration preflights its entire batch and runs after all ordinary styles.
      return { titleStyle, declared, conditional: new ConditionalFormats(conditional, styles) };
    });
    this.titleStyle = registered.titleStyle;
    this.declared = registered.declared;
    this.conditional = registered.conditional;
    book.retainLink(this.links.length);
  }
  /** @internal */
  static create(book: Workbook, name: string | (() => string), options: SheetOptions, table?: TableDefinition, kind?: Exclude<WorksheetKind, "chart-data">, conditional?: readonly PreparedRule[], validations?: PreparedValidations): Worksheet {
    return new Worksheet(book, name, options, table, kind, conditional, validations);
  }
  /** @internal Generated source cells use the normal worksheet serializer and budgets. */
  static createChartData(book: Workbook, chart: RegisteredChart): Worksheet {
    return new Worksheet(book, chart.dataSheetName, { columns: [{ header: "Category" }, ...chart.data.series.map(series => ({ header: series.name, type: "number" }))] }, undefined, "chart-data");
  }
  /** @internal Validate before allocating native compressor resources or registering the sheet name. */
  static validate(book: Workbook, options: SheetOptions, requireCustomWriters: boolean): { conditional: readonly PreparedRule[]; validations: PreparedValidations } {
    const columns = copyColumns(options.columns ?? [], true);
    const validations = prepareDataValidations(options.dataValidation, columns, book.availableDataValidations, book.availableValidationTextCharacters, book.settings.signal);
    book.checkConditionalFormats(options.conditionalFormats?.length ?? 0);
    const conditional = prepareConditionalFormats(options.conditionalFormats, columns, book.settings.invalidCharacterPolicy);
    book.styles.checkDifferentials(conditional.flatMap(rule => rule.style ? [rule.style] : []));
    const layout = new ReportLayout(columns, options, book.settings.invalidCharacterPolicy, book.settings.limits?.maxMergedRanges ?? 10000, book.settings.limits?.maxBufferedCells ?? 100000);
    book.checkMerges(layout.mergeCount);
    if (options.hyperlinks !== undefined) {
      if (!Array.isArray(options.hyperlinks)) throw new TypeError("Hyperlinks must be an array.");
      checkHyperlinkCount(options.hyperlinks.length);
      const seen = new Set<string>();
      for (const requested of options.hyperlinks) {
        const link = copyHyperlink(requested, book.settings.invalidCharacterPolicy);
        const position = cellPosition(link.cell);
        if (layout.regions.covered(position.column, position.row)) throw new TypeError("Hyperlinks cannot address a covered merged cell.");
        if (seen.has(link.cell)) throw new TypeError("Duplicate hyperlink cell: " + link.cell);
        seen.add(link.cell);
      }
    }
    if (columns.length > 16384) throw new RangeError("Excel supports at most 16,384 columns.");
    if (options.includeHeader === false && (options.freezeHeader || options.autoFilter)) throw new TypeError("A frozen header or autofilter requires a header row.");
    if (options.headerFill !== undefined) colorArgb(options.headerFill);
    if (options.headerWrap !== undefined && typeof options.headerWrap !== "boolean") throw new TypeError("headerWrap must be boolean.");
    if (options.headerStyle !== undefined) book.styles.validateStyle(options.headerStyle);
    for (const callback of [options.rowStyle, options.cellStyle, options.rowOutline]) if (callback !== undefined && typeof callback !== "function") throw new TypeError("Row and style callbacks must be functions.");
    if (options.maxOutlineLevel !== undefined && (!Number.isInteger(options.maxOutlineLevel) || options.maxOutlineLevel < 0 || options.maxOutlineLevel > 7)) throw new RangeError("Maximum outline level must be an integer from zero through seven.");
    validateOutlinePositions(options);
    captureColumnOutlines(options.columnOutlines, columns.length);
    if (options.rowOutline && options.maxOutlineLevel === undefined) throw new TypeError("A row outline callback requires maxOutlineLevel before streamed rows are written.");
    if (!options.rowOutline && options.maxOutlineLevel !== undefined) throw new TypeError("maxOutlineLevel requires a row outline callback.");
    for (const height of [options.rowHeight, options.headerHeight])
      if (height !== undefined && (!Number.isFinite(height) || height <= 0 || height > 409)) throw new RangeError("Row height must be positive and at most 409 points.");
    if (options.freezeColumns !== undefined && (!Number.isInteger(options.freezeColumns) || options.freezeColumns < 0 || options.freezeColumns > columns.length || options.freezeColumns >= 16384)) throw new RangeError("Frozen columns must be within the declared columns and leave a valid scrollable column.");
    if (options.table && options.includeHeader === false) throw new TypeError("Excel tables require a header row.");
    if (options.defaultColumnWidth !== undefined && (!Number.isFinite(options.defaultColumnWidth) || options.defaultColumnWidth < 0 || options.defaultColumnWidth > 255)) throw new RangeError("Default column width must be from 0 through 255 characters.");
    for (const c of columns) {
      if (c.width !== undefined && (!Number.isFinite(c.width) || c.width < 0 || c.width > 255)) throw new RangeError("Column width must be from 0 through 255 characters.");
      if (c.type !== undefined && typeof c.type !== "string") throw new TypeError("Column type must be a string.");
      if (requireCustomWriters && c.type !== undefined && !builtInColumnTypes.has(c.type) && !book.writerFor(c.type))
        throw new TypeError("Invalid column type: " + c.type);
      if (c.alignment !== undefined && !["left", "center", "right", "fill", "justify", "distributed"].includes(c.alignment)) throw new TypeError("Invalid horizontal alignment.");
      cellText(c.header, book.settings.invalidCharacterPolicy);
      if (c.style !== undefined) book.styles.validateStyle(c.style);
      if (c.format !== undefined && (typeof c.format !== "string" || c.format.length > 255)) throw new TypeError("Column format must be a string of at most 255 characters.");
    }
    return { conditional, validations };
  }
  private cell(value: unknown, i: number, row: number, header = false, rowStyle?: CellStyle, context?: RowStyleContext, rowStyles?: Map<number, number>, footer = false, title = false, visible = true): string {
    const col = this.declared[i]!;
    const total = value instanceof ComputedTotal ? value : undefined;
    if (total) value = total.value;
    let formula = value instanceof FormulaCell ? value : undefined;
    if (formula) value = formula.cachedValue;
    let presentation = value instanceof ExportCell ? value.presentation : undefined;
    let link = value instanceof ExportCell ? value.link : undefined;
    if (value instanceof ExportCell) value = value.value;
    const suppliedStyle = formula?.style ?? (value instanceof Cell ? value.style : undefined);
    const covered = (this.completedRegions ?? this.layout.regions).covered(i + 1, row);
    const input = value instanceof Cell ? value.value : value, emptyCovered = covered && (input == null || input === "");
    const columnType = col.column.type;
    const writer = !header && !footer && this.kind === "report" && columnType ? this.book.writerFor(columnType) : undefined;
    if (writer && !emptyCovered) {
      if (formula) throw new TypeError("An explicit FormulaCell cannot also pass through a custom cell value writer; return it from the writer instead.");
      value = writer(value instanceof Cell ? value.value : value as CellValue,
        { column: col.column, rowIndex: row - this.headerRows - 1, worksheetRow: row, columnIndex: i, sheetName: this.name });
    }
    if (value instanceof FormulaCell) { formula = value; value = formula.cachedValue; }
    if (value instanceof ExportCell) { presentation = value.presentation; link = value.link; value = value.value; }
    const explicitStyle = formula?.style ?? (value instanceof Cell ? value.style ?? suppliedStyle : suppliedStyle);
    if (value instanceof Cell) value = value.value;
    assertScalar(value);
    if (covered) {
      if (link) throw new TypeError("Hyperlinks cannot address a covered merged cell.");
      if (formula || total || (value != null && value !== "")) throw new TypeError("A merged range would hide the value at " + col.letter + row + "; covered cells must be empty.");
      value = undefined; // An empty string in a covered typed column is an empty cell, not a type mismatch.
    }
    const type = isDate(value) ? "date" : typeof value;
    // On resolved sheets, a custom type is metadata for an already projected scalar.
    if (!header && !footer && value != null && columnType && !writer && columnType !== type &&
        (this.kind !== "resolved-report" || builtInColumnTypes.has(columnType)))
      throw new TypeError("Cell " + col.letter + row + " does not match column type " + columnType + ".");
    let style = explicitStyle === undefined ? header ? col.headerStyle : total?.operation === "count" ? 0 : type === "date" ? col.dateStyle : col.style : this.book.styles.validateStyle(explicitStyle);
    if (header && type === "date" && explicitStyle === undefined && this.options.headerStyle === undefined)
      style = this.book.styles.dateHeader(style, col.dateStyle);
    if (title) style = this.titleStyle;
    if (!header && !footer) {
      if (explicitStyle === undefined) {
        const base = style, cached = rowStyles?.get(base);
        if (cached !== undefined) style = cached;
        else {
          if ((row - this.headerRows) % 2 === 0 && this.options.alternatingRowStyle) style = this.book.styles.compose(style, this.options.alternatingRowStyle);
          if (rowStyle !== undefined) style = this.book.styles.compose(style, rowStyle);
          rowStyles?.set(base, style);
        }
      }
      const patch = context && this.options.cellStyle?.({ ...context, value: value as CellValue, column: col.column, columnIndex: i });
      if (patch !== undefined) style = this.book.styles.compose(style, patch);
    }
    if (footer && this.options.footer?.style && explicitStyle === undefined) style = this.book.styles.compose(style, this.options.footer.style);
    if (presentation && explicitStyle === undefined) style = this.book.styles.compose(style, {
      ...(presentation.background === undefined ? {} : { fill: { color: presentation.background } }),
      ...(presentation.color === undefined && presentation.bold === undefined && presentation.italic === undefined ? {} : { font: {
        ...(presentation.color === undefined ? {} : { color: presentation.color }), ...(presentation.bold === undefined ? {} : { bold: presentation.bold }), ...(presentation.italic === undefined ? {} : { italic: presentation.italic }) } }),
      ...(presentation.wrapText === undefined ? {} : { wrapText: presentation.wrapText }), ...(presentation.alignment === undefined ? {} : { alignment: presentation.alignment }),
      ...(presentation.numberFormat === undefined ? {} : { numberFormat: presentation.numberFormat })
    });
    const originalCharacters = typeof value === "string" ? value.length : 0;
    let reservedCharacters = this.kind === "text-overflow" || header || footer ? originalCharacters : undefined;
    // Cleaning removes characters; ordinary strings cannot cross Excel's limit.
    if (type === "string" && originalCharacters > 32767 && cleanXml(value, this.book.settings.invalidCharacterPolicy).length > 32767) {
      const cell = col.letter + row;
      if (link || this.linkedCells.has(cell)) throw new TypeError("A text-preservation cell cannot also have an external hyperlink.");
      this.makeLinkRoom();
      checkHyperlinkCount(this.linkCount + 1);
      this.book.checkLinks(1);
      // Replace a generated cell's original reservation with its preview and overflow records.
      if (reservedCharacters !== undefined) { this.book.budget.release(1, reservedCharacters); reservedCharacters = undefined; }
      const preserved = this.book.preserveText(this.name, cell, value as string);
      this.book.retainLink(); this.internalLinks.push({ cell, location: preserved.location }); this.linkedCells.add(cell); value = preserved.preview;
    }
    if (link) this.appendHyperlink({ cell: col.letter + row, ...link }, !header && !footer && !title && this.book.settings.hyperlinkOverflow === "drop");
    if (type === "date") value = excelDate(value as Date, this.book.settings.dateMode);
    if (!header && !footer && visible && (!formula || !isSubtotalFormula(formula))) this.layout.accept(i, value as CellValue);
    if (!header && !footer && this.chartSources.length)
      for (const binding of this.chartSources) binding.observe(row - this.headerRows - 1, i + 1, value);
    const prefix = '<c r="' + col.letter + row + '" s="' + style + '"';
    if (formula) this.book.retainFormula(formula.formula.length);
    this.book.budget.cell(formula ? formula.formula : value, reservedCharacters);
    if (formula) return prefix + (value === null ? ' t="str"' : "") + '>' + formulaXml(formula) + '</c>';
    if (total) return prefix + (value === null ? ' t="str"' : "") + '><f>' + total.formula.replace(/"/g, "&quot;") + '</f><v>' + (value ?? "") + '</v></c>';
    if (value == null || (type === "number" && !Number.isFinite(value))) return prefix + '/>';
    if (value == null) return prefix + '/>';
    if (type === "string") return prefix + ' t="inlineStr"><is>' + inlineText(value, this.book.settings.invalidCharacterPolicy) + '</is></c>';
    if (type === "boolean") return prefix + ' t="b"><v>' + (value ? 1 : 0) + '</v></c>';
    if (type !== "number" && type !== "date") throw new TypeError("Excel cells must be strings, numbers, booleans, Dates or null.");
    return prefix + '><v>' + value + '</v></c>';
  }
  private *rowXml(values: readonly unknown[], number: number, header: boolean, footer = false, title = false): Generator<string> {
    const height = title ? this.options.title?.height ?? 28 : header ? this.options.headerHeight : this.options.rowHeight;
    const context = !header && !footer && (this.options.rowStyle || this.options.cellStyle || this.options.rowOutline) ? Object.freeze({ rowIndex: number - this.headerRows - 1, worksheetRow: number, sheetName: this.name,
      values: Object.freeze(this.columns.map((_, i) => values[i] instanceof FormulaCell ? (values[i] as FormulaCell).cachedValue : values[i] instanceof Cell || values[i] instanceof ExportCell ? (values[i] as Cell | ExportCell).value : values[i])) as readonly CellValue[] }) : undefined;
    const rowStyle = context && this.options.rowStyle?.(context);
    if (rowStyle !== undefined) validateStylePatch(rowStyle);
    const outline = this.outline(context);
    const rowStyles = !header && (rowStyle || this.options.alternatingRowStyle) ? new Map<number, number>() : undefined;
    yield '<row r="' + number + '"' + (height === undefined ? "" : ' ht="' + height + '" customHeight="1"') +
      (outline?.level ? ' outlineLevel="' + outline.level + '"' : "") + (outline?.hidden ? ' hidden="1"' : "") + (outline?.collapsed ? ' collapsed="1"' : "") + '>';
    for (let i = 0; i < this.columns.length; i++) yield this.cell(values[i], i, number, header, rowStyle, context, rowStyles, footer, title, outline?.hidden !== true);
    yield '</row>';
  }
  private outline(context: RowStyleContext | undefined): RowOutline | undefined {
    if (!context || !this.options.rowOutline) return undefined;
    const requested = this.options.rowOutline(context);
    if (requested === undefined) return undefined;
    if (requested === null || typeof requested !== "object" || Array.isArray(requested)) throw new TypeError("Row outline callbacks must return metadata or undefined.");
    if (typeof (requested as { then?: unknown }).then === "function") {
      void Promise.resolve(requested).catch(() => {});
      throw new TypeError("Row outline callbacks must return synchronous metadata.");
    }
    const { level: requestedLevel, hidden, collapsed } = requested, level = requestedLevel ?? 0;
    if (!Number.isInteger(level) || level < 0 || level > this.options.maxOutlineLevel!) throw new RangeError("Row outline level exceeds the declared maximum.");
    for (const value of [hidden, collapsed]) if (value !== undefined && typeof value !== "boolean") throw new TypeError("Row outline flags must be booleans.");
    return Object.freeze({ level, ...(hidden === undefined ? {} : { hidden }), ...(collapsed === undefined ? {} : { collapsed }) });
  }
  private writeRow(values: readonly unknown[], number: number, header: boolean, footer = false, title = false): void | Promise<void> {
    const chunks = this.rowXml(values, number, header, footer, title);
    const append = (): void | Promise<void> => {
      while (true) {
        const next = chunks.next();
        if (next.done) return;
        if (this.buffer!.append(next.value)) return this.buffer!.flush().then(append);
      }
    };
    return append();
  }
  private async sampleRow(values: readonly unknown[]): Promise<void> {
    if ((this.pending.length + 1) * this.columns.length > (this.book.settings.limits?.maxBufferedCells ?? 100000)) throw new OfficeIMOError("RESOURCE_LIMIT", "Width sampling cell limit exceeded; reduce sampleRows or raise its bounded limit.");
    const encoded: string[] = [];
    let chunks = 0;
    for (const chunk of this.rowXml(values, this.count + this.headerRows + 1, false)) {
      if (!this.started && this.pendingCharacters + chunk.length > (this.book.settings.limits?.maxBufferedCharacters ?? 1000000)) {
        if (this.options.autoSize?.sampleRows !== undefined) throw new OfficeIMOError("RESOURCE_LIMIT", "Width sampling text limit exceeded; reduce sampleRows or raise its bounded limit.");
        // Resume this serialized row so callbacks, totals and links run only once.
        this.layout.sample(values);
        await this.start();
        for (const retained of encoded) if (this.buffer!.append(retained)) await this.buffer!.flush();
        encoded.length = 0;
      }
      if (this.started) { if (this.buffer!.append(chunk)) await this.buffer!.flush(); }
      else { this.pendingCharacters += chunk.length; encoded.push(chunk); }
      if (!this.started && (++chunks & 127) === 0 && taskYieldDue()) {
        await pause(); checkAbort(this.book.settings.signal);
      }
    }
    if (!this.started) { this.layout.sample(values); this.pending.push(encoded); }
  }
  private reserveLayout(): void {
    if (this.reservedLayout) return;
    if (this.kind !== "text-overflow") {
      let characters = 0;
      if (this.options.title) characters += this.options.title.text.length;
      if (this.layout.firstHeaderRow) {
        for (const heading of this.layout.headings) for (const value of heading) {
          const raw = value instanceof ExportCell || value instanceof Cell ? value.value : value;
          if (typeof raw === "string") characters += raw.length;
        }
      }
      if (this.layout.structuredFooter) {
        for (const row of this.layout.structuredFooter.values) for (const value of row) {
          const raw = value instanceof ExportCell ? value.value : value;
          if (typeof raw === "string") characters += raw.length;
        }
      } else if (this.options.footer) for (let i = 0; i < this.columns.length; i++) {
        const column = this.columns[i]!, totals = this.options.footer.totals;
        if (totals && Object.prototype.hasOwnProperty.call(totals, column.key ?? column.header)) continue;
        const value = this.options.footer.values?.[i], raw = value instanceof ExportCell || value instanceof Cell ? value.value : value;
        if (typeof raw === "string") characters += raw.length;
      }
      this.book.budget.reserve(this.columns.length * (this.headerRows + this.layout.footerRows), characters);
    }
    this.reservedLayout = true;
  }
  private async start(): Promise<void> {
    if (this.started) return;
    this.reserveLayout();
    this.started = true;
    this.entry = this.book.settings.sink ? await this.book.openSheet(this) : new EntryWriter(this.book.settings.compression, { write: bytes => { this.book.retainBufferedBytes(bytes.length); this.output.write(bytes); } }, this.book.settings.signal);
    const buffer = this.buffer = new ChunkedTextSink(this.entry, this.book.settings.signal), opts = this.options;
    const x = opts.freezeColumns ?? 0, y = opts.freezeHeader ? this.headerRows : 0;
    const pane = x && y ? "bottomRight" : x ? "topRight" : "bottomLeft", cell = columnName(x + 1) + (y + 1);
    const outlines = columnOutlineMap(opts.columnOutlines), hasOutline = !!opts.rowOutline || outlines.size > 0;
    const maxColumnLevel = Math.max(0, ...Array.from(outlines.values(), value => value.level ?? 0));
    await buffer.write(xmlDeclaration + '<worksheet xmlns="' + spreadsheetNamespace + '" xmlns:r="' + officeRelationshipsNamespace + '">' +
      (opts.print || hasOutline ? '<sheetPr>' + (hasOutline ? '<outlinePr summaryBelow="' + (opts.outlineSummaryBelow === false ? "0" : "1") + '"' + (opts.outlineSummaryRight === undefined ? "" : ' summaryRight="' + (opts.outlineSummaryRight ? "1" : "0") + '"') + ' showOutlineSymbols="1"/>' : "") + (opts.print ? '<pageSetUpPr fitToPage="1"/>' : "") + '</sheetPr>' : "") + '<sheetViews><sheetView workbookViewId="0">' +
      (x || y ? '<pane' + (x ? ' xSplit="' + x + '"' : "") + (y ? ' ySplit="' + y + '"' : "") + ' topLeftCell="' + cell + '" activePane="' + pane + '" state="frozen"/><selection pane="' + pane + '" activeCell="' + cell + '" sqref="' + cell + '"/>' : "") + '</sheetView></sheetViews>' +
      (hasOutline ? '<sheetFormatPr defaultRowHeight="15"' + (opts.rowOutline ? ' outlineLevelRow="' + opts.maxOutlineLevel + '"' : "") + (outlines.size ? ' outlineLevelCol="' + maxColumnLevel + '"' : "") + '/>' : ""));
    const defaultWidth = opts.defaultColumnWidth ?? (this.table ? 20 : undefined);
    if (this.columns.some((_, i) => this.layout.widths[i] !== undefined || defaultWidth !== undefined || outlines.has(i))) {
      await buffer.write('<cols>');
      for (let i = 0; i < this.columns.length; i++) {
        const width = this.layout.widths[i] ?? defaultWidth, outline = outlines.get(i);
        if (width !== undefined || outline) await buffer.write('<col min="' + (i + 1) + '" max="' + (i + 1) + '"' +
          (width === undefined ? "" : ' width="' + width + '" customWidth="1"') +
          (outline?.level ? ' outlineLevel="' + outline.level + '"' : "") + (outline?.hidden ? ' hidden="1"' : "") +
          (outline?.collapsed ? ' collapsed="1"' : "") + '/>');
      }
      await buffer.write('</cols>');
    }
    await buffer.write('<sheetData>');
    if (opts.title) await this.writeRow(this.columns.map((_, i) => i ? "" : opts.title!.text), 1, true, false, true);
    if (this.layout.firstHeaderRow) {
      for (let i = 0; i < this.layout.headings.length; i++) await this.writeRow(this.layout.headings[i]!, i + this.layout.firstHeaderRow, true);
    }
    for (const row of this.pending) for (const chunk of row) if (buffer.append(chunk)) await buffer.flush();
    this.pending = []; this.pendingCharacters = 0;
  }
  addRows(rows: [T] extends [never] ? XlsxRows : Iterable<T> | AsyncIterable<T>): Promise<void>;
  addRows<U extends { readonly [K in keyof U]: ExportValue | Cell | FormulaCell }>(rows: [T] extends [never] ? Iterable<U> | AsyncIterable<U> : never): Promise<void>;
  async addRows(rows: Iterable<unknown> | AsyncIterable<unknown>): Promise<void> {
    this.book.assertOpen();
    if (this.completion) throw new OfficeIMOError("INVALID_STATE", "Worksheet is closed.");
    if (this.busy) throw new OfficeIMOError("INVALID_STATE", "Await the current addRows call before writing more rows to this sheet.");
    if (this.failed) throw this.error;
    this.busy = true;
    try {
      this.reserveLayout();
      if (!this.layout.sampleRows) await this.start();
      let checkpoint = performance.now();
      const progress = () => { if (performance.now() - checkpoint >= 50) { this.progress(); checkpoint = performance.now(); } };
      const completed = (): void | Promise<void> => {
        this.count++;
        if (!this.started && this.pending.length >= this.layout.sampleRows) return this.start().then(progress);
        if (!this.started && taskYieldDue()) return pause().then(() => { checkAbort(this.book.settings.signal); progress(); });
        progress();
      };
      await consumeRows(rows, this.book.settings.signal, row => {
        if (this.count + this.headerRows + this.layout.footerRows >= 1048576) throw new RangeError("Excel supports at most 1,048,576 rows including headers and footers; split the sheet.");
        this.book.budget.row(this.count + 1);
        if (!this.columns.length) throw new RangeError("Declare columns before adding rows.");
        const values = this.project(row, this.count);
        const pending = !this.started ? this.sampleRow(values) : this.writeRow(values, this.count + this.headerRows + 1, false);
        return pending ? pending.then(completed) : completed();
      });
      if (this.buffer) await this.buffer.flush(); this.progress(); checkAbort(this.book.settings.signal);
    } catch (error) { this.failed = true; this.error = error; await this.book.discard(error); throw error; }
    finally { this.busy = false; }
  }
  private progress(): void { if (this.kind !== "text-overflow" && !this.hidden) notifyProgress(this.book.settings.onProgress, { phase: "rows", rows: this.book.rowCount, sheetRows: this.reportRowCount, sheetName: this.name }); }
  get rowCount(): number { return this.count; }
  /** A finite formula reference to a completed data column, excluding report decorations.
   * Empty data returns undefined; discontiguous grouped details require explicit detailRanges instead. */
  dataRange(column: string | number): string | undefined {
    if (this.failed) throw this.error;
    if (!this.completed) throw new OfficeIMOError("INVALID_STATE", "Close the worksheet before resolving its data range.");
    const selected = resolveDataColumn(this.columns, column);
    const ranges = dataRowRanges(this);
    if (ranges !== undefined) {
      if (ranges.length > 1) throw new OfficeIMOError("INVALID_STATE", "Grouped details are discontiguous; use the grouped result's detailRanges for explicit formula references.");
      const range = ranges[0];
      return range ? qualifiedColumnRange(this.name, selected, range.firstRow, range.lastRow - range.firstRow + 1) : undefined;
    }
    return this.count ? qualifiedColumnRange(this.name, selected, this.headerRows + 1, this.count) : undefined;
  }
  /** @internal Immutable schema plus current source timing, used only by workbook-owned chart registration. */
  get chartBindingMetadata(): { name: string; columns: readonly XlsxColumn[]; headerRows: number; rows: number; closed: boolean; headerReferences: readonly (string | undefined)[] } {
    const leaf = this.layout.headings.at(-1);
    return { name: this.name, columns: this.columns, headerRows: this.headerRows, rows: this.count, closed: this.completed || !!this.completion,
      headerReferences: this.columns.map((column, index) => {
        const cell = leaf?.[index], raw = cell instanceof ExportCell ? cell.value : cell;
        return this.layout.firstHeaderRow && raw === column.header && !this.layout.regions.covered(index + 1, this.headerRows)
          ? qualifiedCell(this.name, index + 1, this.headerRows) : undefined;
      }) };
  }
  /** @internal Only the workbook may attach a preflighted, bounded source observer. */
  retainChartBinding(binding: PreparedChartBinding): void { this.chartSources.push(binding); }
  /** @internal Preservation records are metadata, not report data rows. */
  get reportRowCount(): number { return this.kind === "text-overflow" || this.hidden ? 0 : dataRowCount(this, this.headerRows, this.count); }
  /** @internal Chart data is editable through Excel's Unhide worksheet command. */
  get hidden(): boolean { return this.kind === "chart-data"; }
  /** Capture a bounded native chart. Source cells and caches remain independent of later caller mutations. */
  addChart(chart: WorksheetChart): void {
    this.book.assertOpen();
    if (this.completion) throw new OfficeIMOError("INVALID_STATE", "Worksheet is closed.");
    if (this.failed) throw this.error;
    this.nativeCharts.push(this.book.registerChart(chart));
  }
  /** @internal */
  get charts(): readonly RegisteredChart[] { return this.nativeCharts; }
  /** @internal Completed chart parts no longer need their source snapshots. */
  releaseCharts(): void { this.nativeCharts.length = 0; }
  /** Register a PNG such as a chart; bytes are copied so the caller can reuse its buffer. */
  addImage(image: WorksheetImage): void {
    this.book.assertOpen();
    if (this.completion) throw new OfficeIMOError("INVALID_STATE", "Worksheet is closed.");
    if (this.failed) throw this.error;
    const copied = copyImage(image, this.book.settings.invalidCharacterPolicy, bytes => this.book.checkImage(bytes));
    this.book.retainImage(copied.data.length); this.pictures.push(copied);
  }
  /** Attach an external report link to a cell without changing its literal value. */
  addHyperlink(link: Hyperlink): void {
    this.book.assertOpen();
    if (this.completion) throw new OfficeIMOError("INVALID_STATE", "Worksheet is closed.");
    if (this.failed) throw this.error;
    this.appendHyperlink(link);
  }
  private appendHyperlink(link: Hyperlink, droppable = false): void {
    // Validate before any overflow decision, so a dropped link can never hide an unsafe target.
    const copied = copyHyperlink(link, this.book.settings.invalidCharacterPolicy);
    const position = cellPosition(copied.cell);
    if (this.layout.regions.covered(position.column, position.row)) throw new TypeError("Hyperlinks cannot address a covered merged cell.");
    if (this.linkedCells.has(copied.cell)) throw new TypeError("Duplicate hyperlink cell: " + copied.cell);
    if (droppable && this.linkCount >= maximumHyperlinks) { this.droppedLinks++; return; }
    if (!droppable) this.makeLinkRoom();
    checkHyperlinkCount(this.linkCount + 1);
    this.book.retainLink();
    if (droppable) { this.droppable.push(this.links.length); this.droppableLinks.add(copied); }
    this.links.push(copied); this.linkedCells.add(copied.cell);
  }
  /** Links the worksheet holds now, not counting evicted holes. */
  private get linkCount(): number { return this.links.length - this.evictedLinks + this.internalLinks.length; }
  /** A full worksheet gives up its latest data-cell link for a link that cannot be dropped. Hyperlinks are serialized after
   * the rows, so the cell keeps its written value. The entry becomes a hole, so other indexes stay valid until compaction. */
  private makeLinkRoom(): void {
    if (this.linkCount < maximumHyperlinks || !this.droppable.length) return;
    const index = this.droppable.pop()!, removed = this.links[index]!;
    this.links[index] = undefined; this.evictedLinks++;
    this.linkedCells.delete(removed.cell); this.book.releaseLink(); this.droppedLinks++;
  }
  /** One ordered pass removes evicted holes and rebuilds the droppable indexes. */
  private compactLinks(): Hyperlink[] {
    if (this.evictedLinks) {
      const kept: Hyperlink[] = [], droppable: number[] = [];
      for (const link of this.links) if (link) { if (this.droppableLinks.has(link)) droppable.push(kept.length); kept.push(link); }
      this.links = kept; this.droppable = droppable; this.evictedLinks = 0;
    }
    return this.links as Hyperlink[];
  }
  /** @internal */
  get hyperlinks(): readonly Hyperlink[] { return this.compactLinks(); }
  /** @internal */
  get images(): readonly WorksheetImage[] { return this.pictures; }
  /** @internal An empty export has no data table; it still emits the declared headers. */
  get tableDefinition(): TableDefinition | undefined { return this.count ? this.table : undefined; }
  /** @internal */
  get isBusy(): boolean { return this.busy; }
  /** @internal */
  get headerRowCount(): number { return this.headerRows; }
  /** @internal */
  get firstHeaderRow(): number { return this.layout.firstHeaderRow; }
  /** @internal */
  get mergeCount(): number { return this.layout.mergeCount; }
  /** @internal */
  get conditionalFormatCount(): number { return this.conditional.count; }
  /** @internal Captured editing metadata reserves workbook-wide limits even for empty data. */
  get dataValidations(): PreparedValidations { return this.validations; }
  /** @internal */
  get totalRows(): number { return Math.max(1, this.headerRows + this.count + this.layout.footerRows); }
  /** @internal */
  get lastColumn(): string { return columnName(Math.max(1, this.columns.length)); }
  /** @internal */
  get printSettings(): SheetOptions["print"] { return this.options.print; }
  /** @internal */
  get footerSettings(): SheetOptions["footer"] { return this.layout.structuredFooter ? undefined : this.options.footer; }
  /** Complete this worksheet. A streamed workbook can then start its next worksheet. */
  async close(): Promise<void> {
    this.book.assertOpen();
    if (this.busy) throw new OfficeIMOError("INVALID_STATE", "Await addRows before closing the worksheet.");
    try { await this.finish(); } catch (error) { await this.book.discard(error); throw error; }
  }
  /** @internal */
  finish(preservedRows?: XlsxRows): Promise<void> {
    if (this.completion) return this.completion;
    if (this.failed) throw this.error;
    return this.completion = (async () => { try {
      const regions = this.completedRegions = this.layout.finalRegions(this.count, this.book.settings.limits?.maxMergedRanges ?? 10000);
      regions.validateRows(this.totalRows);
      for (const binding of this.chartSources) binding.finish();
      this.chartSources.length = 0;
      for (const link of this.compactLinks()) {
        const position = cellPosition(link.cell);
        if (position.column > this.columns.length || position.row > this.totalRows) throw new RangeError("Hyperlinks must address cells within the exported rows and columns.");
        if (regions.covered(position.column, position.row)) throw new TypeError("Hyperlinks cannot address a covered merged cell.");
      }
      await this.start();
      if (preservedRows) for await (const row of inputRows(preservedRows, this.book.settings.signal)) {
        this.book.budget.row(this.count + 1); await this.writeRow(this.project(row, this.count), this.headerRows + this.count + 1, false); this.count++;
      }
      if (this.layout.structuredFooter) {
        for (let index = 0; index < this.layout.footerRows; index++) await this.writeRow(this.layout.structuredFooter.values[index]!, this.headerRows + this.count + index + 1, false, true);
      } else if (this.options.footer) await this.writeRow(this.layout.footer(this.count), this.headerRows + this.count + 1, false, true);
      await this.buffer!.write('</sheetData>');
      if (this.options.autoFilter && this.headerRows && !this.tableDefinition) await this.buffer!.write('<autoFilter ref="A' + this.headerRows + ':' + columnName(this.columns.length) + (this.count + this.headerRows) + '"/>');
      if (regions.references.length) await this.buffer!.write('<mergeCells count="' + regions.references.length + '">' + regions.references.map(ref => '<mergeCell ref="' + ref + '"/>').join("") + '</mergeCells>');
      const detailRanges = dataRowRanges(this);
      for (const xml of this.conditional.xml(this.headerRows, this.count, this.totalRows, detailRanges, blocks => this.book.reserveConditionalFormats(blocks))) await this.buffer!.write(xml);
      for (const xml of dataValidationsXml(this.validations, this.headerRows, this.count, detailRanges)) await this.buffer!.write(xml);
      if (this.droppedLinks) notifySynchronously("onHyperlinkOverflow", this.book.settings.onHyperlinkOverflow, Object.freeze({ sheetName: this.name, dropped: this.droppedLinks }));
      const links = this.compactLinks();
      if (links.length || this.internalLinks.length) await this.buffer!.write(hyperlinksXml(links, this.book.settings.invalidCharacterPolicy, this.internalLinks));
      await this.buffer!.write(printXml(this.options.print, this.book.settings.invalidCharacterPolicy));
      if (this.pictures.length || this.nativeCharts.length) await this.buffer!.write('<drawing r:id="drawing"/>');
      if (this.tableDefinition) await this.buffer!.write('<tableParts count="1"><tablePart r:id="table"/></tableParts>');
      await this.buffer!.write(this.conditional.extensionXml());
      await this.buffer!.write('</worksheet>'); await this.buffer!.close();
      const info = await this.entry!.close();
      if (!this.book.settings.sink && !this.failed) this.prepared = { ...info, chunks: this.output.takeChunks() };
      this.completed = true;
    } catch (error) { await this.discard(error); throw error; } })();
  }
  /** @internal */
  takePrepared(): PreparedEntry | undefined { const prepared = this.prepared; this.prepared = undefined; return prepared; }
  /** @internal */
  async discard(error: unknown): Promise<void> { this.failed = true; this.error = error; this.pending = []; this.pendingCharacters = 0; this.prepared = undefined; this.buffer = undefined; this.nativeCharts.length = 0; this.chartSources.length = 0; this.output.discard(); await this.entry?.discard(error); }
}
