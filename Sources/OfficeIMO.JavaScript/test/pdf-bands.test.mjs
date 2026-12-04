import test from "node:test";
import assert from "node:assert/strict";
import { createGroupedReport, ExportCell } from "../dist/core/index.js";
import { writePdf, writePdfTo, writePdfDocument, pdfTable, pdfGroupedTable } from "../dist/pdf/index.js";
import { inspectPdf } from "./pdf-reader.mjs";

const columns = Array.from({ length: 7 }, (_, index) => ({ header: `Header-${index}`, key: `c${index}` }));
const base = { columns, columnWidths: columns.map(() => 80), wideTable: { mode: "bands", repeatColumns: [0] },
  pageSize: { width: 300, height: 360 }, margins: 20, fontSize: 9, padding: 4, pageNumbers: false, compression: false };
const data = count => Array.from({ length: count }, (_, row) => Object.fromEntries(columns.map((_, index) => [`c${index}`, index === 0 ? `ID-${row}` : `R${row}C${index}`])));
const textBaseline = (page, text) => {
  const hex = Buffer.from(text, "latin1").toString("hex");
  const match = new RegExp("1 0 [\\d.-]+ 1 [\\d.-]+ ([\\d.-]+) Tm <" + hex + "> Tj").exec(page.content);
  assert.ok(match, `Visible text has a positioned baseline: ${text}`);
  return Number(match[1]);
};
const firstColumnFrames = page => [...page.content.matchAll(/0\.4 w 20 [\d.-]+ 80 ([\d.]+) re S Q/g)].map(match => Number(match[1]));

test("horizontal bands preserve readable widths and synchronized bounded windows with one source/value/format pass", async () => {
  let reads = 0, formats = 0, opened = 0, closed = 0;
  const rows = data(5);
  function* source() { opened++; try { for (const row of rows) yield Object.fromEntries(columns.map((_, index) => [`c${index}`, { value: row[`c${index}`] }])); } finally { closed++; } }
  const access = columns.map((column, index) => ({ ...column, value(row) { reads++; return row[`c${index}`].value; } }));
  const pdf = await inspectPdf(await writePdf(source(), { ...base, columns: access, limits: { maxTableWindowRows: 2 }, formatValue(value) { formats++; return String(value); } }));
  assert.equal(opened, 1); assert.equal(closed, 1); assert.equal(reads, 35); assert.equal(formats, 35);
  assert.equal(pdf.pages.length, 9, "Three column bands for each of the three logical windows");
  for (let window = 0; window < 3; window++) {
    const expected = rows.slice(window * 2, window * 2 + 2).map(row => row.c0);
    for (let band = 0; band < 3; band++) {
      const page = pdf.pages[window * 3 + band];
      assert.deepEqual(page.lines.filter(line => /^ID-/.test(line)), expected);
      assert.ok(page.lines.includes("Header-0"));
      for (const index of [band * 2 + 1, band * 2 + 2]) {
        assert.ok(page.lines.includes(`Header-${index}`));
        for (const row of rows.slice(window * 2, window * 2 + 2)) assert.ok(page.lines.includes(row[`c${index}`]));
      }
      assert.match(page.content, /80 [\d.]+ re S/, "Declared point widths are never fit-scaled");
    }
  }
  const nonleading = await inspectPdf(await writePdf(data(1), { ...base, wideTable: { mode: "bands", repeatColumns: [2] } }));
  assert.deepEqual(nonleading.pages[0].lines.slice(0, 3), ["Header-2", "Header-0", "Header-1"], "An explicitly repeated nonleading identifier becomes the physical prefix");
  const reordered = await inspectPdf(await writePdf(data(1), { ...base, wideTable: { mode: "bands", repeatColumns: ["c2", "c0"] } }));
  assert.equal(reordered.pages.length, 5);
  for (const [index, page] of reordered.pages.entries()) {
    const metric = [1, 3, 4, 5, 6][index];
    assert.deepEqual(page.lines, ["Header-0", "Header-2", `Header-${metric}`, "ID-0", "R0C2", `R0C${metric}`],
      "Noncontiguous repeated identifiers keep captured column order before every remaining metric");
  }
});

test("structured band headings and footers repeat captured intersections and retain vertical span geometry", async () => {
  const headers = [
    [{ value: "Identity", rowSpan: 2 }, { value: "Metrics", columnSpan: 6 }, null, null, null, null, null],
    [null, ...columns.slice(1).map(column => ({ value: column.header }))]
  ];
  const footer = [[{ value: "Summary", columnSpan: 7 }, null, null, null, null, null, null]];
  const pdf = await inspectPdf(await writePdf(data(1), { ...base, headerRows: headers, footer: { rows: footer } }));
  assert.equal(pdf.pages.length, 3);
  for (const [band, page] of pdf.pages.entries()) {
    assert.ok(page.lines.includes("Identity")); assert.ok(page.lines.includes("Metrics"));
    assert.equal(page.lines.filter(line => line === "Summary").length, band === 0 ? 1 : 2, "The span repeats at identifier and separate metric intersections");
    assert.ok(page.lines.includes("ID-0"));
  }
});

test("hierarchical composed bands repeat the full captured path while counts and numeric aggregates remain logical", async () => {
  const sourceColumns = [{ header: "ID", key: "id" }, ...Array.from({ length: 5 }, (_, index) => ({ header: `Value-${index}`, key: `v${index}`, type: "number" }))];
  const rows = Array.from({ length: 3 }, (_, row) => ({ id: `Service-${row}`, ...Object.fromEntries(Array.from({ length: 5 }, (_, index) => [`v${index}`, row + 1])) }));
  let read = 0;
  function* source() { for (const row of rows) { read++; yield row; } }
  const grouped = createGroupedReport(source(), { columns: sourceColumns, groupBy: [{ key: "region", value: () => "Region" }, { key: "site", value: () => "Site" }], totals: { v4: "sum" } });
  const table = pdfGroupedTable(grouped, { labelColumn: { header: "Summary" }, subtotalLabel: group => `Total-${group.level}-${group.rows}`, grandTotalLabel: summary => `Grand-${summary.rows}`,
    columnWidths: [80, 80, 80, 80, 80, 80, 80], wideTable: { mode: "bands", repeatColumns: [0, 1] } });
  const pdf = await inspectPdf(await writePdfDocument([{ kind: "paragraph", text: "Report" }, table], { ...base, columns: undefined, limits: { maxRows: 6, maxTableWindowRows: 2 } }));
  assert.equal(read, 3);
  const detail = pdf.pages.filter(page => page.lines.some(line => /^Service-/.test(line)));
  for (const page of detail.filter(page => !page.lines.includes("Grand-3"))) { assert.ok(page.lines.includes("Region")); assert.ok(page.lines.includes("Site")); }
  assert.ok(pdf.text.includes("Grand-3")); assert.ok(pdf.text.includes("6"));
  const grandPages = pdf.pages.filter(page => page.lines.includes("Grand-3"));
  assert.equal(grandPages.length, 1, "The independent grand summary projects its label and declared aggregate onto one readable band");
  assert.ok(grandPages[0].lines.includes("Value-4"));
  assert.ok(grandPages[0].lines.includes("6"));
  assert.ok(!grandPages[0].lines.includes("Value-0"), "A separate summary does not manufacture nonaggregate metric bands");
  for (let index = 0; index < 5; index++) assert.ok(detail.some(page => page.lines.includes(`Value-${index}`)), "Detail tables retain every selected field");
});

test("grouped summaries preserve readable label bands and inferred widths", async () => {
  const selected = [{ header: "Site", key: "site" }, { header: "Amount", key: "amount", type: "number" }];
  for (const tagged of [undefined, { language: "en-US" }]) {
    const report = createGroupedReport([{ site: "West", amount: 11 }, { site: "West", amount: 13 }], {
      columns: selected, groupBy: [{ key: "region", value: () => "North" }, "site"], totals: { amount: "sum" }
    });
    const table = pdfGroupedTable(report, { labelColumn: { header: "Summary" },
      subtotalLabel: group => group.label + " total", grandTotalLabel: () => "Grand total",
      columnWidths: [120, 80, 120], wideTable: { mode: "bands" } });
    const pdf = await inspectPdf(await writePdfDocument([table], {
      pageSize: { width: 200, height: 300 }, margins: 0, pageNumbers: false, compression: false, tagged
    }));
    const lines = pdf.pages.flatMap(page => page.lines);
    for (const value of ["West total", "North total", "Grand total", "11", "13"])
      assert.equal(lines.filter(line => line === value).length, 1, value);
    assert.equal(lines.filter(line => line === "24").length, 3, "Leaf, parent and grand totals retain their metric");
    assert.ok(pdf.pages.slice(-2).some(page => page.lines.includes("Grand total")));
    assert.ok(pdf.pages.at(-1).lines.includes("Amount") && pdf.pages.at(-1).lines.includes("24"));
  }

  const metrics = createGroupedReport([{ first: 11, second: 13 }], {
    columns: [{ header: "First metric", key: "first", type: "number" }, { header: "Second metric", key: "second", type: "number" }],
    groupBy: [{ key: "site", value: () => "West" }], totals: { first: "sum", second: "sum" }
  });
  const metricTable = pdfGroupedTable(metrics, { labelColumn: { header: "Summary" },
    subtotalLabel: () => "Subtotal", grandTotalLabel: () => "Grand total",
    columnWidths: [70, 120, 120], wideTable: { mode: "bands" } });
  const repeated = await inspectPdf(await writePdfDocument([metricTable], {
    pageSize: { width: 200, height: 300 }, margins: 0, pageNumbers: false, compression: false
  }));
  const repeatedSummary = repeated.pages.filter(page => page.lines.includes("Grand total"));
  assert.deepEqual(repeatedSummary.map(page => page.lines.slice(page.lines.indexOf("Grand total") + 1)),
    [["11"], ["13"]], "Each summary band carries its own metric and the repeated summary label");

  const longLabel = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
  const inferred = createGroupedReport([{ site: "West", amount: 24 }], { columns: selected, groupBy: "site", totals: { amount: "sum" } });
  const inferredTable = pdfGroupedTable(inferred, { labelColumn: { header: "Summary" },
    subtotalLabel: () => "Subtotal", grandTotalLabel: () => longLabel, footerPresentation: { wrapText: false },
    wideTable: { mode: "bands" } });
  const natural = await inspectPdf(await writePdfDocument([inferredTable], {
    pageSize: { width: 400, height: 500 }, margins: 0, pageNumbers: false, compression: false
  }));
  assert.ok(natural.pages.at(-1).lines.includes(longLabel), "The independent summary uses its wider inferred label column");
});

test("band limits count physical repeated cells, annotations and pages, and reject unsupported geometry before source consumption", async () => {
  for (const limits of [{ maxTableBands: 2 }, { maxTableWindowRows: 0 }, { maxPages: 2 }, { maxCells: 17 }, { maxHyperlinks: 2 }]) {
    let consumed = 0;
    function* source() { consumed++; yield { ...data(1)[0], c0: new ExportCell("ID-0", { link: { target: "https://example.com/0" } }) }; }
    await assert.rejects(writePdf(source(), { ...base, limits }), { code: "RESOURCE_LIMIT" });
    if (limits.maxTableBands !== undefined || limits.maxTableWindowRows !== undefined) assert.equal(consumed, 0);
  }
  for (const wideTable of [{ mode: "bands", repeatColumns: [1, 1] }, { mode: "bands", repeatColumns: [7] }, { mode: "bands", repeatColumns: [0, 1, 2, 3] }, { mode: "bands", minimumColumnWidth: NaN }])
    await assert.rejects(writePdf(data(1), { ...base, wideTable }), /repeatColumns|Repeated|width/);
  await assert.rejects(writePdf(data(1), { ...base, wideTable: "reject" }), /widths exceed/);
  assert.equal((await inspectPdf(await writePdf(data(1), { ...base, wideTable: "fit" }))).pages.length, 1);
});

test("band budgets retain exact physical cell counts with captured absent and zero text ceilings", async () => {
  let cellReads = 0, textReads = 0;
  class Limits {
    get maxCells() { return ++cellReads === 1 ? 18 : 0; }
    get maxTextCharacters() { return ++textReads === 1 ? undefined : 0; }
  }
  const pdf = await inspectPdf(await writePdf(data(1), { ...base, limits: new Limits() }));
  assert.equal(pdf.pages.length, 3);
  assert.equal(pdf.pages.flatMap(page => page.lines).length, 18, "Nine physical headings and nine physical data cells share the exact ceiling");
  assert.equal(cellReads, 1); assert.equal(textReads, 1, "An absent text ceiling remains captured across every physical band");

  const empty = [Object.fromEntries(columns.map(column => [column.key, ""]))];
  assert.equal((await inspectPdf(await writePdf(empty, { ...base, includeHeader: false,
    limits: { maxCells: 9, maxTextCharacters: 0 } }))).pages.length, 3);
  await assert.rejects(writePdf(data(1), { ...base, includeHeader: false, limits: { maxTextCharacters: 0 } }),
    error => error.code === "RESOURCE_LIMIT" && /maxTextCharacters/.test(error.message));
});

test("band policy accessors are captured once and sink backpressure/cancellation closes the source", async () => {
  const reads = { policy: 0, mode: 0, width: 0, repeat: 0 };
  const policy = { get mode() { reads.mode++; return "bands"; }, get minimumColumnWidth() { reads.width++; return 80; }, get repeatColumns() { reads.repeat++; return [0]; } };
  let produced = 0, closed = 0, release, entered;
  const blocked = new Promise(resolve => { entered = resolve; }), hold = new Promise(resolve => { release = resolve; });
  const controller = new AbortController(), reason = new Error("cancel band window");
  async function* source() { try { for (const row of data(100)) { produced++; yield row; } } finally { closed++; } }
  const pending = writePdfTo(source(), { async write() { if (produced) { entered(); await hold; } } }, { ...base,
    get wideTable() { reads.policy++; return policy; }, signal: controller.signal, limits: { maxTableWindowRows: 2 } });
  await blocked;
  const before = produced; await Promise.resolve(); assert.equal(produced, before); assert.ok(produced <= 3, "One bounded window reaches output before the source completes");
  controller.abort(reason); release(); await assert.rejects(pending, error => error === reason); assert.equal(closed, 1);
  assert.deepEqual(reads, { policy: 1, mode: 1, width: 1, repeat: 1 });
});


test("standalone band windows finish before bottom messages, preserving title and footer order", async () => {
  const pdf = await inspectPdf(await writePdf(data(1), { ...base, title: "Before-title", messageTop: "Before-table",
    footer: { values: ["Footer", ...columns.slice(1).map(() => "")] }, messageBottom: "After-table" }));
  assert.ok(pdf.text.indexOf("Before-title") < pdf.text.indexOf("Before-table"));
  assert.ok(pdf.text.indexOf("Before-table") < pdf.text.indexOf("ID-0"));
  assert.ok(pdf.text.lastIndexOf("Footer") < pdf.text.indexOf("After-table"));
  assert.ok(pdf.text.lastIndexOf("R0C6") < pdf.text.indexOf("After-table"));
});

test("long logical rows omit exhausted continuation bands while repeating complete identifiers and preserving every detail line", async () => {
  const row = data(1)[0], lines = Array.from({ length: 50 }, (_, index) => `Line-${index}`); row.c1 = lines.join("\n");
  const pdf = await inspectPdf(await writePdf([row], base));
  assert.ok(pdf.pages.length >= 4, "All initial bands and a real vertical continuation remain visible");
  for (const page of pdf.pages.slice(3)) {
    assert.ok(page.lines.some(line => /^Line-/.test(line)), "A continuation page must carry new nonrepeated content");
    assert.ok(!page.lines.includes("Header-3"), "An exhausted short band does not repeat an identifier-only frame");
  }
  for (const page of pdf.pages) assert.ok(page.lines.includes("ID-0"), "The same identifier remains visible on every horizontal/vertical fragment");
  assert.deepEqual(pdf.pages.flatMap(page => page.lines).filter(line => /^Line-/.test(line)), lines);
});

test("later horizontal bands start at their own page top and paint only their own row height", async () => {
  const row = data(1)[0], detail = Array.from({ length: 12 }, (_, index) => `Detail-${index}`); row.c1 = detail.join("\n");
  const geometry = { pageSize: base.pageSize, margins: base.margins, fontSize: base.fontSize, padding: base.padding, pageNumbers: false, compression: false };
  const tableOptions = { columns, columnWidths: base.columnWidths, wideTable: base.wideTable };
  const fresh = await inspectPdf(await writePdf(data(1), base));
  const pdf = await inspectPdf(await writePdfDocument([
    { kind: "paragraph", text: "Preface-1\nPreface-2\nPreface-3\nPreface-4", spaceAfter: 0 }, pdfTable([row], tableOptions)
  ], geometry));
  assert.equal(pdf.pages.length, 3);
  assert.ok(textBaseline(pdf.pages[0], "Header-0") < textBaseline(fresh.pages[0], "Header-0"), "Only the existing first page retains its preceding content offset");
  for (let band = 1; band < 3; band++) {
    assert.equal(textBaseline(pdf.pages[band], "Header-0"), textBaseline(fresh.pages[band], "Header-0"), "A new physical band uses its own fresh-page top");
    assert.equal(firstColumnFrames(pdf.pages[band]).at(-1), firstColumnFrames(fresh.pages[band]).at(-1), "A short band does not inherit another band's multiline row height");
  }
  assert.ok(firstColumnFrames(pdf.pages[0]).at(-1) > firstColumnFrames(pdf.pages[1]).at(-1));
  assert.deepEqual(pdf.pages.flatMap(page => page.lines).filter(line => /^Detail-/.test(line)), detail);
});

test("new rows with empty metrics and header-only tables retain all declared bands after long-row continuations", async () => {
  const row = data(1)[0]; row.c1 = Array.from({ length: 50 }, (_, index) => `Long-${index}`).join("\n");
  const next = Object.fromEntries(columns.map((_, index) => [`c${index}`, index === 0 ? "NEXT-ID" : ""]));
  const pdf = await inspectPdf(await writePdf([row, next], { ...base, limits: { maxTableWindowRows: 1 } }));
  const nextPages = pdf.pages.filter(page => page.lines.includes("NEXT-ID"));
  assert.equal(nextPages.length, 3, "A new row remains an authored row in every band even when its metric values are empty");
  for (let band = 0; band < 3; band++) assert.ok(nextPages[band].lines.includes(`Header-${band * 2 + 1}`));
  const empty = await inspectPdf(await writePdf([], base));
  assert.equal(empty.pages.length, 3, "An empty table retains its initial band headings");
  for (let band = 0; band < 3; band++) assert.ok(empty.pages[band].lines.includes(`Header-${band * 2 + 1}`));
});

test("kept headings reserve projected span geometry for ordinary, grouped and footer-only band tables", async () => {
  const spanning = "Shared analytical heading with descriptive context repeated across narrow readable horizontal bands";
  const headerRows = [[{ value: spanning, columnSpan: 7 }, null, null, null, null, null, null], columns.map(column => ({ value: column.header }))];
  for (const profile of ["ordinary", "grouped", "footer"]) for (const precedingLines of [12, 16, 20, 24]) {
    const row = { ...data(1)[0], c0: "ROW-ID" };
    let table;
    if (profile === "grouped") {
      const report = createGroupedReport([row], { columns: columns.map(column => ({ ...column, groups: [spanning] })),
        groupBy: [{ key: "region", value: () => "REGION-CONTEXT" }] });
      table = pdfGroupedTable(report, { labelColumn: { header: "Summary" }, subtotalLabel: () => "Subtotal", grandTotalLabel: () => "Grand",
        includeGrandTotal: false, columnWidths: Array(8).fill(80), wideTable: { mode: "bands", repeatColumns: [0, 1] } });
    } else table = pdfTable(profile === "ordinary" ? [row] : [], { columns, columnWidths: columns.map(() => 80),
      wideTable: { mode: "bands", repeatColumns: [0] }, ...(profile === "ordinary" ? { headerRows } : {
        includeHeader: false, footer: { rows: [[{ value: "FOOTER-MARK " + spanning, columnSpan: 7 }, null, null, null, null, null, null]] }
      }) });
    const pdf = await inspectPdf(await writePdfDocument([
      { kind: "paragraph", text: Array.from({ length: precedingLines }, (_, index) => `Preceding-${index}`).join("\n"), spaceAfter: 0 },
      { kind: "paragraph", text: "KEPT TABLE HEADING", keepWithNext: true, keepTogether: true, spaceAfter: 4 }, table
    ], { pageSize: base.pageSize, margins: base.margins, fontSize: base.fontSize, padding: base.padding, pageNumbers: false, compression: false }));
    const headingPage = pdf.pages.findIndex(page => page.lines.includes("KEPT TABLE HEADING"));
    const bodyPage = pdf.pages.findIndex(page => page.lines.some(line => profile === "footer" ? line.startsWith("FOOTER-MARK") : line === "ROW-ID"));
    assert.ok(bodyPage >= 0, profile + " emitted its visible table body");
    assert.equal(headingPage, bodyPage, `${profile}: kept heading must share its first physical table fragment after ${precedingLines} preceding lines`);
  }
});

test("multiline repeated identifiers remain intact on short final fragments and reserve kept first fragments", async () => {
  const identifier = ["KEY-ALPHA", "KEY-BETA", "KEY-GAMMA", "KEY-DELTA"];
  const selected = [{ header: "Identifier", key: "id" }, { header: "Detail", key: "detail" }, { header: "Metric", key: "metric" }];
  const detail = Array.from({ length: 50 }, (_, index) => `Detail-${index}`);
  const row = { id: identifier.join("\n"), detail: detail.join("\n"), metric: "Metric-only" };
  const tableOptions = { columns: selected, columnWidths: [80, 100, 100], wideTable: { mode: "bands", repeatColumns: [0] } };
  const geometry = { pageSize: base.pageSize, margins: base.margins, fontSize: base.fontSize, padding: base.padding, pageNumbers: false, compression: false };
  const pdf = await inspectPdf(await writePdf([row], { ...geometry, ...tableOptions }));
  assert.ok(pdf.pages.length >= 3);
  const shortBand = pdf.pages.find(page => page.lines.includes("Metric-only"));
  const frames = firstColumnFrames(shortBand);
  assert.ok(frames.at(-1) > frames[0], "The short metric band still reserves the full multiline identifier");
  assert.ok(frames.at(-1) < firstColumnFrames(pdf.pages[0]).at(-1), "The short band does not inherit the long detail fragment's height");
  for (const page of pdf.pages.slice(2)) assert.ok(page.lines.some(line => /^Detail-/.test(line)), "An exhausted metric band is absent from later vertical windows");
  for (const page of pdf.pages) assert.deepEqual(page.lines.filter(line => /^KEY-/.test(line)), identifier, "Every band/window retains the full repeated identity");
  assert.deepEqual(pdf.pages.flatMap(page => page.lines).filter(line => /^Detail-/.test(line)), detail, "Padding a short last fragment never duplicates or skips logical detail lines");
  for (const precedingLines of [19, 22, 24]) {
    const composed = await inspectPdf(await writePdfDocument([
      { kind: "paragraph", text: Array.from({ length: precedingLines }, () => "Preceding").join("\n"), spaceAfter: 0 },
      { kind: "paragraph", text: "KEPT ID HEADING", keepWithNext: true, keepTogether: true, spaceAfter: 4 }, pdfTable([row], tableOptions)
    ], geometry));
    const headingPage = composed.pages.findIndex(page => page.lines.includes("KEPT ID HEADING"));
    const firstIdentityPage = composed.pages.findIndex(page => page.lines.includes(identifier[0]));
    assert.equal(headingPage, firstIdentityPage, "Kept content reserves the entire repeated identifier before painting");
    for (const page of composed.pages.slice(firstIdentityPage)) assert.deepEqual(page.lines.filter(line => /^KEY-/.test(line)), identifier);
  }
  const oversized = { ...row, id: Array.from({ length: 40 }, (_, index) => `ID-${index}`).join("\n") };
  await assert.rejects(writePdf([oversized], { ...geometry, ...tableOptions }), error => error instanceof RangeError && /Repeated PDF identifiers must fit intact/.test(error.message));
});

test("ordinary first band rows move intact after preceding content while kept contexts retain their first fragment", async () => {
  const selected = [{ header: "Identifier", key: "id" }, { header: "Detail", key: "detail" }, { header: "Metric", key: "metric" }];
  const geometry = { pageSize: base.pageSize, margins: base.margins, fontSize: base.fontSize, padding: base.padding, pageNumbers: false, compression: false };
  const tableOptions = { columns: selected, columnWidths: [80, 100, 100], wideTable: { mode: "bands", repeatColumns: [0] } };
  const detail = Array.from({ length: 10 }, (_, index) => `DETAIL-${index}`);
  const row = { id: "FIRST-ID", detail: detail.join("\n"), metric: "Metric-one" };
  const prefix = count => Array.from({ length: count }, (_, index) => `Preceding-${index}`).join("\n");
  for (const profile of ["title", "messageTop", "composed"]) {
    const blob = profile === "title" ? await writePdf([row], { ...geometry, ...tableOptions, title: prefix(10) }) :
      profile === "messageTop" ? await writePdf([row], { ...geometry, ...tableOptions, title: "Visible report title", messageTop: prefix(13) }) :
        await writePdfDocument([{ kind: "paragraph", text: prefix(15), spaceAfter: 0 }, pdfTable([row], tableOptions)], geometry);
    const pdf = await inspectPdf(blob), body = pdf.pages.filter(page => page.lines.some(line => /^DETAIL-/.test(line)));
    assert.equal(body.length, 1, `${profile}: the complete first row fits a fresh band window and must remain intact`);
    assert.deepEqual(body[0].lines.filter(line => /^DETAIL-/.test(line)), detail);
  }
  for (const profile of ["kept", "caption", "grouped"]) {
    const blocks = [{ kind: "paragraph", text: prefix(14), spaceAfter: 0 }];
    const label = profile === "kept" ? "KEPT HEADING" : profile === "caption" ? "TABLE CAPTION" : "GROUP CONTEXT";
    if (profile === "kept") blocks.push({ kind: "paragraph", text: label, keepWithNext: true, keepTogether: true, spaceAfter: 4 });
    if (profile === "grouped") {
      const report = createGroupedReport([row, { id: "SECOND-ID", detail: "Second detail", metric: "Metric-two" }], {
        columns: selected, groupBy: [{ key: "hidden", value: () => label }]
      });
      blocks.push(pdfGroupedTable(report, { labelColumn: { header: "Group" }, subtotalLabel: () => "Subtotal", grandTotalLabel: () => "Grand",
        includeGrandTotal: false, columnWidths: [60, 80, 100, 100], wideTable: { mode: "bands", repeatColumns: [0, 1] } }));
    } else blocks.push(profile === "caption" ? { ...pdfTable([row], tableOptions), caption: { text: label, spaceAfter: 4 },
      continuationCaption: { text: "CONTINUED CONTEXT", spaceAfter: 4 } } : pdfTable([row], tableOptions));
    const pdf = await inspectPdf(await writePdfDocument(blocks, geometry));
    const labelPage = pdf.pages.findIndex(page => page.lines.includes(label));
    const detailPage = pdf.pages.findIndex(page => page.lines.some(line => /^DETAIL-/.test(line)));
    assert.equal(labelPage, detailPage, `${profile}: an explicitly kept label stays with the first table fragment`);
    assert.deepEqual(pdf.pages.flatMap(page => page.lines).filter(line => /^DETAIL-/.test(line)), detail);
  }
});
