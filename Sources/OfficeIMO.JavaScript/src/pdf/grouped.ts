import { assertGroupedReportSource } from "../core/grouped-report.js";
import type { GroupedReportSource } from "../core/grouped-report.js";
import { BlobByteSink } from "../core/sinks.js";
import type { ExportResult, OutputDestination } from "../core/index.js";
import { writePdfDocumentTo } from "./document.js";
import type { PdfDocumentOptions } from "./document-types.js";
import type { GroupedPdfOptions, GroupedPdfTableOptions } from "./grouped-types.js";
import { pdfOptionFields } from "./settings.js";
import { captureFields } from "../internal/capture.js";
import { pdfGroupedTable, groupedPdfLabelFields, groupedPdfTableFields, verifiedGroupedPdfTotals } from "./grouped-table.js";
import type { ResolveGroupedPdfTotals } from "./grouped-table.js";
export { pdfGroupedTable } from "./grouped-table.js";

const groupedOptionFields = [...pdfOptionFields, ...groupedPdfLabelFields] as readonly (keyof GroupedPdfOptions)[];

/** Stream analytical groups through the composed document owner. No group body is retained. */
export async function writeGroupedPdf(report: GroupedReportSource, configuration: GroupedPdfOptions): Promise<Blob> {
  const sink = new BlobByteSink();
  try { await writeGroupedPdfTo(report, sink, configuration); return sink.toBlob("application/pdf"); }
  catch (error) { sink.discard(); throw error; }
}

/** Result/progress rows count source data. Generated subtotals and grand totals also consume maxRows.
 * Tagged output uses nested group sections and separately headed summary tables. Untagged oversized
 * detail/subtotal bundles use ordinary row pagination. */
export async function writeGroupedPdfTo(report: GroupedReportSource, destination: OutputDestination,
  configuration: GroupedPdfOptions): Promise<ExportResult> {
  return writeGroupedPdfToWithVerifiedTotals(report, destination, configuration);
}

/** @internal Render a verified host capture's static aggregates through the same grouped writer. */
export async function writeGroupedPdfToWithVerifiedTotals(report: GroupedReportSource, destination: OutputDestination,
  configuration: GroupedPdfOptions, resolveTotals?: ResolveGroupedPdfTotals): Promise<ExportResult> {
  assertGroupedReportSource(report);
  if (!configuration || typeof configuration !== "object") throw new TypeError("Grouped PDF options are required.");
  const captured = captureFields(configuration, groupedOptionFields);
  const tableOptions = Object.fromEntries(groupedPdfTableFields.filter(name => Object.hasOwn(captured, name)).map(name => [name, captured[name]])) as unknown as GroupedPdfTableOptions;
  const documentOptions = { ...captured } as Record<string, unknown>;
  for (const name of groupedPdfTableFields) delete documentOptions[name];
  delete documentOptions.columns; delete documentOptions.headerRows; delete documentOptions.footer;
  const table = pdfGroupedTable(report, tableOptions);
  const block = resolveTotals === undefined ? table : Object.freeze({ ...table, [verifiedGroupedPdfTotals]: resolveTotals });
  return writePdfDocumentTo([block], destination, documentOptions as PdfDocumentOptions);
}
