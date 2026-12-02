import { assertGroupedReportSource, groupedReportOperation } from "../core/grouped-report.js";
import type { GroupedReportEvent, GroupedReportSummary } from "../core/grouped-report.js";
import { consumeRows } from "../core/iteration.js";
import { ExportCell } from "../core/presentation.js";
import type { Column, ColumnValueContext, ExportValue } from "../core/index.js";
import { captureGroupedPdfTableOptions, verifiedGroupedPdfTotals } from "./grouped-table.js";
import type { PdfGroupedTableWithTotals } from "./grouped-table.js";
import type { PdfSettings } from "./settings.js";
import { settings } from "./settings.js";
import { PdfTableLayout } from "./table-layout.js";
import type { PdfLayoutRow } from "./table-layout.js";
import type { PdfPages } from "./pages.js";
import type { PdfFontResources } from "./font-resources.js";
import { captureCaption, captureParagraph, prepareParagraph } from "./paragraph-layout.js";
import { synchronousText } from "./text.js";

type GroupStart = Extract<GroupedReportEvent, { readonly kind: "groupStart" }>;
interface GroupedPdfContext {
  readonly prepared: PdfSettings;
  readonly pages: PdfPages;
  readonly fonts: PdfFontResources;
  readonly controller: AbortController;
  readonly flushParagraphs: (minimumHeight?: number) => Promise<void>;
  /** Generated rows consume the shared output budget but do not add source rows to progress/results. */
  readonly acceptRow: (source: boolean) => void;
  readonly acceptColumns: (columns: number) => void;
}

/** @internal Render one analytical source in the existing document session. Retain one detail row and
 * at most four closing subtotals. All captions, rows, pages, bytes and fonts use the document owners. */
export async function renderGroupedPdfTable(block: PdfGroupedTableWithTotals, context: GroupedPdfContext): Promise<void> {
  const { report, [verifiedGroupedPdfTotals]: resolveTotals } = block, { pages, fonts, prepared, controller } = context;
  assertGroupedReportSource(report);
  const resolveSummary = <Event extends Extract<GroupedReportEvent, { kind: "groupEnd" | "complete" }>>(event: Event): Event => {
    if (resolveTotals === undefined) return event;
    const summary: Event = { ...event, totals: Object.freeze([...resolveTotals(event)]) };
    return Object.freeze(summary);
  };
  const semantic = prepared.options.tagged !== undefined;
  const captured = captureGroupedPdfTableOptions(block.options);
  const { labelColumn, subtotalLabel, grandTotalLabel, includeGrandTotal = true, continuationLabel, groupHeadingLevel = 2, ...input } = captured;
  const columns = Object.freeze([Object.freeze({ ...labelColumn }), ...report.columns]);
  let rowIndex = -1;
  const sourceContext = (value: ColumnValueContext): ColumnValueContext => ({ rowIndex,
    columnIndex: value.columnIndex - 1, column: report.columns[value.columnIndex - 1]! });
  const table = settings({ ...pages.settings.options, ...input, columns, includeHeader: input.includeHeader ?? true,
    ...(input.formatValue === undefined ? {} : { formatValue: (value, position) => input.formatValue!(value, sourceContext(position)) }),
    ...(input.formatRuns === undefined ? {} : { formatRuns: (value, position) => input.formatRuns!(value, sourceContext(position)) }) });
  const sharedTable = { ...table, budget: prepared.budget }, layout = new PdfTableLayout(sharedTable, fonts);
  context.acceptColumns(columns.length);
  const operation = groupedReportOperation(report, controller.signal), abort = () => controller.abort(operation.signal?.reason);
  operation.signal?.addEventListener("abort", abort, { once: true });
  if (operation.signal?.aborted) abort();
  try {
    const headings = await layout.headers(), headingHeight = await layout.blockHeight(headings);
    let path: readonly GroupStart[] = [], started = false, firstFragment = false, firstBundleOversized = false, semanticDepth = 0;
    const continuationLabels = new WeakMap<GroupStart, string>();
    let pending: PdfLayoutRow | undefined;
    const closing: PdfLayoutRow[] = [];
    const aggregatePositions = report.columns.flatMap((column, index) => Object.hasOwn(report.totals, column.key!) ? [index] : []);
    const summaryValues = (label: string, values: readonly (number | null)[], positions?: readonly number[]): readonly ExportValue[] => Object.freeze([
      new ExportCell(label, { text: label, presentation: table.options.footerPresentation! }),
      ...(positions ? positions.map(index => values[index]!) : values).map(value => new ExportCell(value, { presentation: table.options.footerPresentation! }))
    ]);
    // Independent summaries have no detail values in non-aggregate columns. Project their
    // declared operations, including zero/null results, rather than emitting label-only bands.
    // Keep callback positions in the original source model after this physical projection.
    const summaryLayouts = new Map<boolean, PdfTableLayout>();
    const summaryLayout = (grand: boolean): PdfTableLayout => {
      const existing = summaryLayouts.get(grand); if (existing) return existing;
      const positions = [0, ...aggregatePositions.map(index => index + 1)];
      const projected = positions.map(position => {
        const column = columns[position]!;
        if (!grand) return column;
        const { groups: _groups, ...leaf } = column as Column<readonly ExportValue[]>; return leaf;
      });
      const originalPosition = (position: ColumnValueContext): ColumnValueContext => {
        const columnIndex = positions[position.columnIndex]!;
        return { ...position, columnIndex, column: columns[columnIndex]! };
      };
      const wideTable = table.options.wideTable;
      const repeatColumns = positions.flatMap((position, index) => table.repeatedColumns.includes(position) ? [index] : []);
      const sourceWidths = table.options.columnWidths;
      const projectedSettings: PdfSettings = { ...sharedTable,
        repeatedColumns: Object.freeze(repeatColumns), options: { ...table.options, columns: projected,
          ...(sourceWidths === undefined ? {} : { columnWidths: positions.map(position => sourceWidths[position]!) }),
          ...(typeof wideTable !== "object" ? {} : { wideTable: { ...wideTable, repeatColumns } }),
          ...(table.options.formatValue === undefined ? {} : { formatValue: (value, position) => table.options.formatValue!(value, originalPosition(position)) }),
          ...(table.options.formatRuns === undefined ? {} : { formatRuns: (value, position) => table.options.formatRuns!(value, originalPosition(position)) })
        } };
      const detailWidths = typeof wideTable === "object" ? positions.map(position => layout.widths[position]!) : undefined;
      const projectedLayout = new PdfTableLayout(projectedSettings, fonts, detailWidths); summaryLayouts.set(grand, projectedLayout);
      return projectedLayout;
    };
    const prepareGroupContext = async () => {
      const caption = await prepareParagraph(captureCaption({ text: path.map(group => group.label).join("\n"),
        presentation: { bold: true }, spaceAfter: 4 }, pages.settings, fonts), pages.settings, fonts);
      const continuation = await prepareParagraph(captureCaption({ text: path.map(group => {
        if (continuationLabel === undefined) return group.label;
        const existing = semantic ? continuationLabels.get(group) : undefined;
        if (existing !== undefined) return existing;
        const label = synchronousText(continuationLabel(group), "continuationLabel");
        if (semantic) continuationLabels.set(group, label);
        return label;
      }).join("\n"), presentation: { bold: true }, spaceAfter: 4 }, pages.settings, fonts), pages.settings, fonts);
      return { caption, continuation };
    };
    const flushLastDetail = async (): Promise<void> => {
      if (pending) {
        if (!started) await startLeaf(pending);
        if (closing.length && !firstBundleOversized) await pages.keptRows([pending, ...closing], firstFragment);
        else if (closing.length) {
          await pages.row(pending, firstFragment);
          for (const row of closing) await pages.row(row);
        }
        else await pages.row(pending, firstFragment);
      } else for (const row of closing) await pages.row(row);
      pending = undefined; closing.length = 0; firstFragment = false; firstBundleOversized = false;
    };
    const finishLeaf = async (): Promise<void> => {
      if (!started && !pending) return;
      await flushLastDetail(); await pages.endTable(); started = false;
    };
    const startLeaf = async (row: PdfLayoutRow): Promise<void> => {
      const { caption, continuation } = await prepareGroupContext();
      const bundleHeight = row.height + closing.reduce((height, summary) => height + summary.height, 0);
      const available = table.page.height - table.margins.top - table.margins.bottom - headingHeight - Math.max(caption?.height ?? 0, continuation.height);
      firstBundleOversized = closing.length > 0 && bundleHeight > available + .001;
      const minimum = closing.length > 0 && !firstBundleOversized ? bundleHeight : layout.minimumRowHeight(row);
      // Defer new group headings until their first real row is known. The complete, at-most-four
      // heading chain stays with a meaningful first table fragment without retaining a group body.
      const groupHeadings = [];
      if (semantic) for (const group of path.slice(semanticDepth)) groupHeadings.push(await prepareParagraph(captureParagraph({
        kind: "paragraph", text: group.label.trim() ? group.label : "", headingLevel: (groupHeadingLevel + group.level) as 1 | 2 | 3 | 4 | 5 | 6,
        presentation: { bold: true }, keepTogether: true, keepWithNext: true, spaceAfter: 4,
        ...(group.label.trim() ? { bookmark: { title: group.label, level: (groupHeadingLevel + group.level) as 1 | 2 | 3 | 4 | 5 | 6 } } : {})
      }, pages.settings, fonts), pages.settings, fonts));
      const groupHeight = groupHeadings.reduce((height, heading) => height + heading.height, 0);
      // Newly opened semantic headings already paint the end of this path. Only the open
      // ancestor prefix needs an artifact here; later physical bands still paint the full path.
      const ancestorCaption = semantic && semanticDepth > 0 ? await prepareParagraph(captureCaption({
        text: path.slice(0, semanticDepth).map(group => group.label).join("\n"), presentation: { bold: true }, spaceAfter: 4
      }, pages.settings, fonts), pages.settings, fonts) : undefined;
      const openingHeight = semantic ? (ancestorCaption?.height ?? 0) + groupHeight : caption.height;
      await context.flushParagraphs(openingHeight + headingHeight + minimum);
      if (ancestorCaption) await pages.paragraphs([ancestorCaption], groupHeight + headingHeight + minimum, true, { artifact: true });
      let followingHeight = groupHeight + (semantic ? 0 : caption.height) + headingHeight + minimum;
      for (const heading of groupHeadings) {
        followingHeight -= heading.height;
        await pages.beginGroup(semanticDepth++, heading, followingHeight);
      }
      await pages.beginTable(layout, headings, minimum, caption, continuation, false, semantic, semantic);
      started = true; firstFragment = (caption?.lines.length ?? 0) > 0 || groupHeadings.some(heading => heading.lines.length > 0);
    };
    const semanticSubtotal = async (row: PdfLayoutRow | undefined, level: number, values: readonly ExportValue[]): Promise<void> => {
      if (level === report.groupBy.length - 1) {
        // A leaf's own subtotal shares its detail table and header identities. Keep the last
        // detail/summary bundle when it fits; the existing flow owns continuation and limits.
        pages.summary(row!); closing.push(row!); await finishLeaf();
        await pages.endGroup(level); semanticDepth = level; path = path.slice(0, level);
        return;
      }
      await finishLeaf();
      const { caption, continuation } = await prepareGroupContext();
      const projected = summaryLayout(false), summaryHeadings = await projected.headers();
      const summaryRow = await projected.data(values, 0, true), minimum = projected.minimumRowHeight(summaryRow);
      await context.flushParagraphs(caption.height + await projected.blockHeight(summaryHeadings) + minimum);
      // An ancestor subtotal belongs to that ancestor's section, never the final child's table.
      // Its own visible column headings keep the separate logical summary table truthful.
      await pages.beginTable(projected, summaryHeadings, minimum, caption, continuation, false, true);
      pages.summary(summaryRow); await pages.row(summaryRow, caption.lines.length > 0 || summaryHeadings.length > 0); await pages.endTable();
      await pages.endGroup(level); semanticDepth = level; path = path.slice(0, level);
    };
    const complete = async (summary: GroupedReportSummary): Promise<void> => {
      await finishLeaf();
      if (!includeGrandTotal && summary.rows !== 0) return;
      const completeLayout = summary.rows === 0 ? layout : summaryLayout(true);
      const completeHeadings = summary.rows === 0 ? headings : await completeLayout.headers();
      rowIndex = -1;
      let total: PdfLayoutRow | undefined;
      if (includeGrandTotal) {
        context.acceptRow(false);
        total = await completeLayout.data(summaryValues(synchronousText(grandTotalLabel(summary), "grandTotalLabel"), summary.totals, summary.rows === 0 ? undefined : aggregatePositions), 0, true);
      }
      if (!completeHeadings.length && !total) return;
      const minimum = total ? completeLayout.minimumRowHeight(total) : 0;
      await context.flushParagraphs(await completeLayout.blockHeight(completeHeadings) + minimum);
      await pages.beginTable(completeLayout, completeHeadings, minimum);
      if (total) { if (semantic) pages.summary(total); await pages.row(total); }
      await pages.endTable();
    };
    await consumeRows(operation.events, operation.signal, async event => {
      switch (event.kind) {
        case "groupStart":
          await finishLeaf();
          if (semantic && groupHeadingLevel + event.level > 6)
            throw new RangeError("groupHeadingLevel and the opened group depth exceed heading level 6.");
          path = Object.freeze([...path.slice(0, event.level), event]);
          break;
        case "row": {
          if (pending) await flushLastDetail();
          rowIndex = event.rowIndex; context.acceptRow(true);
          const row = await layout.data([new ExportCell("", { text: "" }), ...event.values], event.rowIndex);
          pending = row; break;
        }
        case "groupEnd": {
          rowIndex = -1; context.acceptRow(false);
          const separate = semantic && event.level !== report.groupBy.length - 1, summary = resolveSummary(event);
          const values = summaryValues(synchronousText(subtotalLabel(summary), "subtotalLabel"), summary.totals, separate ? aggregatePositions : undefined);
          const row = separate ? undefined : await layout.data(values, 0, true);
          if (semantic) await semanticSubtotal(row, event.level, values); else closing.push(row!);
          break;
        }
        case "complete": await complete(resolveSummary(event)); break;
      }
    });
  } finally {
    operation.signal?.removeEventListener("abort", abort); operation.dispose();
  }
}
