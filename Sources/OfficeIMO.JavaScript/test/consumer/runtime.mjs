import assert from "node:assert/strict";
import { readFile, writeFile } from "node:fs/promises";
import { MessageChannel } from "node:worker_threads";
import { Workbook, writeXlsx, writeXlsxTo, writePdf, preflightPdfText, core, zip, xml, opc, xlsx, csv, pdf } from "@evotecit/officeimo";
import * as coreModule from "@evotecit/officeimo/core";
import * as zipModule from "@evotecit/officeimo/zip";
import * as xmlModule from "@evotecit/officeimo/xml";
import * as opcModule from "@evotecit/officeimo/opc";
import * as xlsxModule from "@evotecit/officeimo/xlsx";
import * as csvModule from "@evotecit/officeimo/csv";
import { openXlsx, readCsv } from "@evotecit/officeimo/tabular-import";
import * as pdfModule from "@evotecit/officeimo/pdf";
import * as dataTablesModule from "@evotecit/officeimo/integrations/datatables";
import * as canopyModule from "@evotecit/officeimo/integrations/canopyx";
import { executeWorkerExport, handleWorkerExports } from "@evotecit/officeimo/execution";
import { createHarfBuzzTextShaper } from "@evotecit/officeimo/pdf/providers/harfbuzz";

for (const [namespace, module] of [[core, coreModule], [zip, zipModule], [xml, xmlModule], [opc, opcModule], [xlsx, xlsxModule], [csv, csvModule], [pdf, pdfModule]])
  for (const [key, value] of Object.entries(module)) assert.equal(namespace[key], value);
assert.equal(globalThis.document, undefined);
assert.deepEqual(await Array.fromAsync(readCsv("01;True", { delimiter: ";" })), [["01", "True"]]);
const originalGlobal = globalThis.OfficeIMO;
const tabular = await import("@evotecit/officeimo/bundles/officeimo-tabular-import.min.mjs");
assert.deepEqual(await Array.fromAsync(tabular.readCsv(Uint8Array.of(0xef, 0xbb, 0xbf, 65, 44, 66))), [["A", "B"]]);
assert.equal(globalThis.OfficeIMO, originalGlobal, "The reader module leaves any classic writer untouched");
assert.equal(typeof createHarfBuzzTextShaper, "function", "The optional provider adapter imports without loading WASM or external packages");
assert.equal(typeof dataTablesModule.createDataTablesExport, 'function');
assert.equal(dataTablesModule.ExportCell, coreModule.ExportCell);
assert.equal(canopyModule.ExportCell, coreModule.ExportCell);
const canopyCapture = { request: { columns: [{ id: "Name", title: "Name", kind: "text" }], recordCount: 1, presentation: "text", values: "raw", timeZone: "utc", revision: "packed" },
  async *rows() { yield { id: "r", cells: { Name: { value: "Packed", text: "Packed" } } }; } };
assert.equal(await (await canopyModule.exportCanopy(canopyCapture, "csv", { unsupportedPresentation: "text" })).text(), "Name\r\nPacked\r\n");
assert.equal(writeXlsx, xlsx.writeXlsx); assert.equal(writeXlsxTo, xlsx.writeXlsxTo);
assert.equal(writePdf, pdf.writePdf);
assert.equal(preflightPdfText, pdf.preflightPdfText);
assert.deepEqual(preflightPdfText("Packed\r\n\tPDF"), { supported: true });
const textIssue = pdfModule.preflightPdfText("Packed Ł");
assert.equal(textIssue.supported, false); assert.equal(textIssue.code, "embedded-font-required"); assert.equal(textIssue.index, 7);
const packedPdf = await writePdf([{name:'Packed PDF'}],{columns:[{header:'Name',key:'name'}]});
assert.equal(packedPdf.type,'application/pdf');
await writeFile('packed-consumer.pdf',new Uint8Array(await packedPdf.arrayBuffer()));
const composed = await pdf.writePdfDocument([{ kind: "paragraph", text: "Packed document" },
  pdf.pdfTable([{ name: "Packed section" }], { columns: [{ header: "Name", key: "name" }] }),
  { kind: "image", image: { format: "rgb", width: 1, height: 1, data: Uint8Array.of(0, 128, 255) }, width: 20, height: 20 }]);
assert.equal(composed.type, "application/pdf");
await writeFile("packed-document.pdf", new Uint8Array(await composed.arrayBuffer()));
const wideColumns = Array.from({ length: 12 }, (_, index) => ({ header: index === 0 ? "Service" : "Metric " + index }));
const wideRows = [["WEB-000001", ...Array.from({ length: 11 }, (_, index) => "Value-" + (index + 1))]];
const wideOptions = { columns: wideColumns, wideTable: { mode: "bands", minimumColumnWidth: 100, repeatColumns: [0] } };
const wideReport = await pdfModule.writePdfDocument([pdfModule.pdfTable(wideRows, wideOptions)],
  { pageNumbers: false, compression: false, limits: { maxTableBands: 10, maxTableWindowRows: 4 } });
const wideText = await wideReport.text();
assert.match(wideText, /\/Type \/Pages \/Count [2-9]/, "Packed wide tables create multiple readable physical bands");
await writeFile("packed-wide-report.pdf", new Uint8Array(await wideReport.arrayBuffer()));
// Independently produced Pillow RGB PNG; no DOM or canvas participates in decoding.
const png = Uint8Array.from(Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAwAAAAICAIAAABChommAAAAJklEQVR42mP8ICLCgApULqEJMDAxEAGop4hFheE6mtD1b5oD6yYA4aYFETss/rAAAAAASUVORK5CYII=", "base64"));
const richBlocks = [
  { kind: "paragraph", text: "Packed tagged report", headingLevel: 1 },
  { kind: "image", image: { format: "png", data: png }, width: 120, alternativeText: "Four colored quadrants" },
  { kind: "drawing", drawing: { version: 1, width: 120, height: 40, elements: [
    { kind: "path", fill: "008000", commands: [{ op: "move", x: 0, y: 0 }, { op: "line", x: 120, y: 40 }, { op: "line", x: 0, y: 40 }, { op: "close" }] }
  ] }, alternativeText: "Green triangle" },
  pdf.pdfTable([{ value: "Packed cell" }], { columns: [{ header: "Value", key: "value" }] })
];
const richOptions = { tagged: { language: "en-US" }, compression: false, pageNumbers: false };
const rich = await pdf.writePdfDocument(richBlocks, richOptions);
assert.equal(rich.type, "application/pdf");
assert.match(await rich.text(), /\/StructTreeRoot /);
await writeFile("packed-rich-report.pdf", new Uint8Array(await rich.arrayBuffer()));
await import("@evotecit/officeimo/pdf.js");
const classicRich = await globalThis.OfficeIMO.pdf.writePdfDocument(richBlocks, richOptions);
assert.deepEqual(Buffer.from(await classicRich.arrayBuffer()), Buffer.from(await rich.arrayBuffer()), "Packed standalone PDF script matches the ESM report");
const domainRows = [{ person: { name: "Łódź 🧪" }, ignored: { nested: true } }], columns = [{ header: "Name", value: row => row.person.name }];
const packed = await writeXlsx(domainRows, { columns, compression: "store", sheet: { name: "Packed" } });
await writeFile("packed-consumer.xlsx", new Uint8Array(await packed.arrayBuffer()));
const packedInput = await openXlsx(packed);
assert.deepEqual(packedInput.sheets.map(sheet => sheet.name), ["Packed"]);
const packedRows = await Array.fromAsync(packedInput.rows(packedInput.sheets[0].id));
assert.deepEqual(packedRows, [
  { rowNumber: 1, cells: [{ column: 1, value: "Name" }] },
  { rowNumber: 2, cells: [{ column: 1, value: "Łódź 🧪" }] }
]);
const portableWorkbook = await tabular.openXlsx(packed);
assert.deepEqual(await Array.fromAsync(portableWorkbook.rows(portableWorkbook.sheets[0].id)), packedRows);
assert.equal(await (await csv.writeCsv(domainRows, { columns })).text(), "Name\r\nŁódź 🧪\r\n");
const chunks = [], destination = new WritableStream({ write: chunk => { chunks.push(chunk); } });
const tableResult = await writeXlsxTo(domainRows, destination, { columns });
assert.deepEqual(tableResult, { rows: 1, columns: 1, bytes: new Blob(chunks).size }); assert.equal(destination.locked, false);
assert.equal(await (await csv.writeCsv([["=cmd"]], { columns: [{ header: "Name" }] })).text(), "Name\r\n'=cmd\r\n");
const sink = new core.BlobByteSink(), xmlWriter = new xml.XmlWriter(sink);
await xmlWriter.startElement("root"); await xmlWriter.text("Łódź"); await xmlWriter.endElement(); await xmlWriter.close();
const archive = new zip.ZipWriter(); await archive.add("test.xml", new Uint8Array(await sink.toBlob().arrayBuffer()));
assert.ok((await archive.toBlob()).size > 0);
const packageFile = new opc.OpcPackage(); packageFile.addPart({ uri: "/test.xml", contentType: "application/xml", data: "<test/>" });
assert.ok((await packageFile.toBlob()).size > 0);
const resolved = new core.ExportCell(12.5, { text: "=display", presentation: { background: "E2F0D9", bold: true } });
const streamedSink = new core.BlobByteSink();
const streamed = new Workbook({ sink: streamedSink, oversizedText: "preserve", dateMode: "utc", limits: { maxRows: 10, maxStyles: 32 } });
const streamedSheet = streamed.addWorksheet("Resolved", { columns: [{ header: "Amount", key: "amount", type: "number", groups: ["Metrics"], format: "0.00" }],
  conditionalFormats: [{ type: "cellIs", range: { column: "amount" }, operator: "greaterThan", value: 10, style: { fill: { color: "C6EFCE" } } }],
  autoSize: {}, footer: { totals: { amount: "sum" } }, print: { repeatHeaders: true } });
await streamedSheet.addRows([{ amount: resolved }]); await streamedSheet.close();
const streamedResult = await streamed.finish(); assert.equal(streamedResult.rows, 1);
const streamedBlob = streamedSink.toBlob(); assert.equal(streamedResult.bytes, streamedBlob.size);
await writeFile("packed-streamed.xlsx", new Uint8Array(await streamedBlob.arrayBuffer()));
assert.equal(await (await csv.writeCsv([[resolved]], { columns: [{ header: "Amount" }], valueMode: "display" })).text(), "Amount\r\n'=display\r\n");
const manifest = JSON.parse(await readFile("node_modules/@evotecit/officeimo/package.json", "utf8"));
assert.equal(manifest.dependencies, undefined);
assert.deepEqual(Object.keys(manifest.devDependencies), ["esbuild", "typescript"]);
// The optional installed entry must execute independently of a document or grid.
const { port1, port2 } = new MessageChannel(), workerSink = new core.BlobByteSink();
const handler = handleWorkerExports(port2, ({ rows, sink, signal }) => csvModule.writeCsvTo(rows, sink, {
  columns: [{ header: "Amount" }, { header: "Seen" }], signal
}));
try {
  const result = await executeWorkerExport(port1, [[new core.ExportCell(12.5, { text: "12.50 USD" }), new Date("2026-10-20T08:00:00Z")]], workerSink);
  assert.equal(result.rows, 1);
  assert.equal(await workerSink.toBlob().text(), "Amount,Seen\r\n12.5,2026-10-20T08:00:00.000Z\r\n");
  await import("@evotecit/officeimo/execution.js");
  assert.equal(typeof globalThis.OfficeIMO.executeWorkerExport, "function");
} finally { handler.dispose(); port1.close(); port2.close(); }
// Installed thin adapters resolve their writers from the shared bundle of the same archive.
await import("@evotecit/officeimo/classic.js"); await import("@evotecit/officeimo/canopyx-adapter.js");
assert.equal(typeof globalThis.OfficeIMO.exportCanopy, "function"); assert.equal(globalThis.OfficeIMO.PdfFont, globalThis.OfficeIMO.pdf.PdfFont);
await import("@evotecit/officeimo/chartforgex-adapter.js");
assert.equal(typeof globalThis.OfficeIMO.exportChartForgeX, "function");
const chartModule = await import("@evotecit/officeimo/integrations/chartforgex");
const chartPdf = await chartModule.exportChartForgeX({ version: 1, title: "Packed", x: { kind: "category" }, series: [{ id: "a", name: "A", points: [{ x: "Q1", y: 1 }] }],
  svg: '<svg width="40" height="20"><rect width="40" height="20" fill="#2A78D6"/><text x="2" y="12">Q1</text></svg>' }, "pdf");
assert.equal(chartPdf.type, "application/pdf");
const sharedModule = await import("@evotecit/officeimo/bundles/officeimo.min.mjs");
assert.equal((await import("@evotecit/officeimo/bundles/officeimo-datatables-adapter.min.mjs")).PdfFont, sharedModule.PdfFont);
// The exact installed archive must preserve grouped source ownership across public subpaths.
const groupedColumns = [{ header: "Measure", key: "amount", type: "number" }, { header: "Location", key: "site" }, { header: "Ready", key: "ready" }];
const groupedRecords = [{ amount: 2, site: "A", ready: true }, { amount: null, site: "A", ready: false }, { amount: 8, site: "B", ready: true }];
const groupedSetup = { columns: groupedColumns, groupBy: "site", totals: { amount: "average" } };
const groupedLabels = { labelColumn: { header: "Summary" }, subtotalLabel: group => "Group " + group.label,
  grandTotalLabel: summary => "All " + summary.rows + " records" };
const groupedXlsxSettings = { ...groupedLabels, compression: "store", collapseGroups: true, created: new Date("2026-10-20T00:00:00Z") };
const groupedXlsx = await xlsxModule.writeGroupedXlsx(coreModule.createGroupedReport(groupedRecords, groupedSetup), groupedXlsxSettings);
await writeFile("packed-grouped.xlsx", new Uint8Array(await groupedXlsx.arrayBuffer()));
const groupedPdfSetup = { ...groupedSetup, columns: groupedColumns.map(column => column.key === "amount" ? { ...column, groups: ["Measures"] } : column) };
const groupedPdf = await pdfModule.writeGroupedPdf(pdfModule.createGroupedReport(groupedRecords, groupedPdfSetup), { ...groupedLabels, compression: false,
  pageNumberLabels: { prefix: "Sheet ", separator: " / " }, booleanText: { true: "Yes", false: "No" } });
await writeFile("packed-grouped.pdf", new Uint8Array(await groupedPdf.arrayBuffer()));
const emptySink = new coreModule.BlobByteSink();
const emptyGrouped = await pdfModule.writeGroupedPdfTo(pdfModule.createGroupedReport([], groupedSetup), emptySink, { ...groupedLabels, includeGrandTotal: false });
assert.deepEqual(emptyGrouped, { rows: 0, columns: 4, bytes: emptySink.toBlob().size });
await import("@evotecit/officeimo/xlsx.js");
const classicGrouped = await globalThis.OfficeIMO.xlsx.writeGroupedXlsx(globalThis.OfficeIMO.createGroupedReport(groupedRecords, groupedSetup), groupedXlsxSettings);
assert.deepEqual(Buffer.from(await classicGrouped.arrayBuffer()), Buffer.from(await groupedXlsx.arrayBuffer()), "Classic grouped XLSX uses the same source contract");
const classicGroupedPdf = await globalThis.OfficeIMO.pdf.writeGroupedPdf(globalThis.OfficeIMO.createGroupedReport(groupedRecords, groupedPdfSetup), { ...groupedLabels, compression: false,
  pageNumberLabels: { prefix: "Sheet ", separator: " / " }, booleanText: { true: "Yes", false: "No" } });
assert.deepEqual(Buffer.from(await classicGroupedPdf.arrayBuffer()), Buffer.from(await groupedPdf.arrayBuffer()), "Composed classic writers share the owned grouped source");
for (const [entry, format] of [["xlsx", "xlsx"], ["pdf", "pdf"]]) {
  const module = await import(import.meta.resolve("@evotecit/officeimo/" + entry + ".js").replace(/\.js$/, ".mjs"));
  const file = await module[format === "xlsx" ? "writeGroupedXlsx" : "writeGroupedPdf"](module.createGroupedReport(groupedRecords, groupedSetup), groupedLabels);
  assert.ok(file.size > 0, "Standalone ESM entry owns both factory and writer");
}
// Exercise the installed archive's semantic/wide/grouped composition through public APIs.
const semanticRecords = [
  { id: "S0001", location: "Site-A", amount: 2, ready: true, note: "Owner packet one", owner: "Owner-A", region: "Region-A", site: "Site-A" },
  { id: "S0002", location: "Site-B", amount: 3, ready: false, note: "Owner packet two", owner: "Owner-B", region: "Region-A", site: "Site-B" },
  { id: "S0003", location: "Site-C", amount: 7, ready: true, note: "Owner packet three", owner: "Owner-C", region: "Region-B", site: "Site-C" }
].map(record => ({ ...record, private: "PACKED-PRIVATE-ONLY" }));
let semanticEnumerations = 0, semanticProduced = 0, semanticReturned = 0, semanticColumnReads = 0, semanticGroupReads = 0;
const semanticRows = { async *[Symbol.asyncIterator]() {
  semanticEnumerations++;
  try { for (const record of semanticRecords) { semanticProduced++; yield record; } }
  finally { semanticReturned++; }
} };
const semanticColumns = [
  ["Service", "id"], ["Location", "location"], ["Amount", "amount"], ["Ready", "ready"], ["Note", "note"], ["Owner", "owner"]
].map(([header, key]) => ({ header, key, ...(key === "amount" ? { type: "number" } : {}), value: row => {
  semanticColumnReads++;
  return key === "id" ? new coreModule.ExportCell(row[key], { link: { target: "https://example.org/service/" + row[key] } }) : row[key];
} }));
const semanticReport = coreModule.createGroupedReport(semanticRows, { columns: semanticColumns,
  groupBy: ["region", "site"].map(key => ({ key, value: row => { semanticGroupReads++; return row[key]; } })), totals: { amount: "sum" } });
const semanticSink = new coreModule.BlobByteSink(), semanticProgress = [];
const semanticResult = await pdfModule.writePdfDocumentTo([
  { kind: "paragraph", text: "Packed semantic inventory", headingLevel: 1 },
  { kind: "paragraph", text: [{ text: "Report documentation", link: { target: "https://officeimo.com/report-engine/" } }] },
  pdfModule.pdfGroupedTable(semanticReport, { labelColumn: { header: "Group" }, groupHeadingLevel: 2,
    subtotalLabel: group => "Subtotal " + group.label, grandTotalLabel: summary => "Grand total " + summary.rows,
    columnWidths: [80, ...semanticColumns.map(() => 90)], wideTable: { mode: "bands", repeatColumns: [0, 1] } })
], semanticSink, { tagged: { language: "en-US" }, pageSize: { width: 420, height: 360 }, margins: 24,
  booleanText: { true: "Yes", false: "No" }, pageNumbers: false, compression: false,
  onProgress: event => semanticProgress.push(event), limits: { maxTableBands: 8, maxTableWindowRows: 2 } });
const semanticBlob = semanticSink.toBlob("application/pdf");
assert.deepEqual(semanticResult, { rows: 3, columns: 7, bytes: semanticBlob.size });
assert.deepEqual([semanticEnumerations, semanticProduced, semanticReturned, semanticColumnReads, semanticGroupReads], [1, 3, 1, 18, 6]);
assert.equal(semanticProgress.at(-1).phase, "complete");
await writeFile("packed-semantic-report.pdf", new Uint8Array(await semanticBlob.arrayBuffer()));
await writeFile("packed-semantic-report.pdf.json", JSON.stringify({ language: "en-US", grouped: true,
  columns: semanticColumns.map(({ header, key }) => ({ header, key })),
  rows: semanticRecords.map(record => [record.id, record.location, String(record.amount), record.ready ? "Yes" : "No", record.note, record.owner]),
  rawRows: semanticRecords.map(record => [record.id, record.location, record.amount, record.ready, record.note, record.owner]),
  aggregates: { amount: "sum" }, repeatColumns: [0, 1],
  labels: { groupHeader: "Group", subtotal: "Subtotal ", grandTotal: "Grand total " },
  summaryLabels: [
    { path: ["Region-A", "Site-A"], text: "Subtotal Site-A" }, { path: ["Region-A", "Site-B"], text: "Subtotal Site-B" },
    { path: ["Region-A"], text: "Subtotal Region-A" }, { path: ["Region-B", "Site-C"], text: "Subtotal Site-C" },
    { path: ["Region-B"], text: "Subtotal Region-B" }, { path: [], text: "Grand total 3" }
  ],
  groupPaths: semanticRecords.map(record => [record.region, record.site]), expectedFragmentToken: "Owner packet three",
  forbidden: ["PACKED-PRIVATE-ONLY"], links: ["https://example.org/service/", "https://officeimo.com/report-engine/"] }, null, 2) + "\n");
console.log("All packed subpaths imported and executed without runtime dependencies or a DOM.");
